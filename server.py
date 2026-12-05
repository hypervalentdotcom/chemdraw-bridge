"""chemdraw-bridge: MCP stdio server that drives the ChemDraw window open on this PC.

ChemDraw is reached over COM (GetActiveObject('ChemDraw_x64.Application')); chemistry
(formula, masses, names, name -> structure) comes from ChemScript, which ships with ChemDraw.
All COM and ChemScript calls run on one dedicated thread (COM apartment), one at a time.
Results are {ok, data, errors}, like mnova-bridge.

Scratch documents: some tools (NMR prediction, reading .cdx files, file images) need a ChemDraw
document of their own. They create one with Documents.Add(), use it, and close it without saving
(Document.Close does nothing in ChemDraw 26, so the bridge clears its Modified flag and posts
WM_CLOSE to that document's own window). The user's documents are never saved, cleared or closed;
the previously active document is re-activated afterwards.
"""

from __future__ import annotations

import asyncio
import contextlib
import functools
import json
import os
import re
import sys
import time
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Any, Literal

import pythoncom
import pywintypes
import win32com.client
import win32com.client.dynamic
import win32con
import win32gui
from mcp.server.mcpserver import Image, MCPServer

HERE = Path(__file__).resolve().parent
CHEMDRAW_DIR = Path(os.environ.get(
    "CHEMDRAW_DIR", r"C:\Program Files\RevvitySignalsSoftware\ChemDrawApplications_x64"))
PROGID = os.environ.get("CHEMDRAW_PROGID", "ChemDraw_x64.Application")
EXPORTS = Path(os.environ.get("CHEMDRAW_EXPORTS", str(HERE / "exports")))
TIMEOUT_S = float(os.environ.get("CHEMDRAW_TIMEOUT", "60"))
# Folders chemdraw_read_file / reagent_table(path=...) may read (os.pathsep-separated); default: the user's home.
READ_ROOTS_ENV = os.environ.get("CHEMDRAW_READ_ROOTS", "")
MAX_FILE_BYTES = int(float(os.environ.get("CHEMDRAW_MAX_FILE_MB", "20")) * 1024 * 1024)
APPEND_GAP = 30.0  # points between the existing drawing and an appended one

ELEMENTS = set("""H He Li Be B C N O F Ne Na Mg Al Si P S Cl Ar K Ca Sc Ti V Cr Mn Fe Co Ni Cu Zn Ga Ge
As Se Br Kr Rb Sr Y Zr Nb Mo Tc Ru Rh Pd Ag Cd In Sn Sb Te I Xe Cs Ba La Ce Pr Nd Pm Sm Eu Gd Tb Dy
Ho Er Tm Yb Lu Hf Ta W Re Os Ir Pt Au Hg Tl Pb Bi Po At Rn Fr Ra Ac Th Pa U Np Pu Am Cm Bk Cf Es Fm
Md No Lr Rf Db Sg Bh Hs Mt Ds Rg Cn Nh Fl Mc Lv Ts Og D T""".split())

# ChemNMR menu commands (Structure > Predict 1H-NMR Shifts / Predict 13C-NMR Shifts).
NMR_COMMAND = {"1H": 370, "13C": 371}
# Preferences.NMRHSolvent values verified on this PC. Other values crashed ChemDraw 26.1: never use them.
NMR_SOLVENTS = {"cdcl3": 0, "dmso": 1, "dmso-d6": 1}
NMR_SOLVENTS_LABEL = {0: "CDCl3", 1: "DMSO"}


class BridgeError(Exception):
    pass


# ---------------- COM / ChemScript plumbing (runs on the worker thread) ----------------

_executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="chemdraw-com",
                               initializer=pythoncom.CoInitialize)
_cs_module = None


def _cs():
    """Import ChemScript lazily (its banner goes to stderr: the MCP transport diverts fd 1 while serving)."""
    global _cs_module
    if _cs_module is None:
        if not (CHEMDRAW_DIR / "ChemScript.py").exists():
            raise BridgeError(f"ChemScript not found in {CHEMDRAW_DIR} (set CHEMDRAW_DIR)")
        if str(CHEMDRAW_DIR) not in sys.path:
            sys.path.insert(0, str(CHEMDRAW_DIR))
        os.add_dll_directory(str(CHEMDRAW_DIR))
        with contextlib.redirect_stdout(sys.stderr):
            import ChemScript  # noqa: PLC0415
        _cs_module = ChemScript
    return _cs_module


def _app():
    try:
        ob = pythoncom.GetActiveObject(pywintypes.IID(PROGID)).QueryInterface(pythoncom.IID_IDispatch)
        # Late binding on purpose: if a makepy/gen_py cache exists for ChemDraw's type library (it does on some
        # PCs), win32com.client.GetActiveObject returns typed wrappers whose interfaces lack members the
        # object really has (e.g. Document.Name). dynamic.Dispatch resolves every name at call time instead.
        return win32com.client.dynamic.Dispatch(ob)
    except pywintypes.com_error:
        raise BridgeError("ChemDraw is not open (no running ChemDraw_x64.Application). "
                          "Ask the user to open ChemDraw, then retry.") from None


def _doc(app=None):
    app = app or _app()
    try:
        doc = app.ActiveDocument
    except pywintypes.com_error:
        doc = None
    if doc is None:
        raise BridgeError("ChemDraw is open but has no active document.")
    return doc


def _get(objs, mime: str):
    """Objects.Data(mime) property get (parameterized property)."""
    dispid = objs._oleobj_.GetIDsOfNames("Data")
    return objs._oleobj_.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYGET | pythoncom.DISPATCH_METHOD, True, mime)


def _put(objs, mime: str, value) -> None:
    """Objects.Data(mime) = value. Appends to the document."""
    dispid = objs._oleobj_.GetIDsOfNames("Data")
    objs._oleobj_.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYPUT, False, mime, value)


def _text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (bytes, bytearray, memoryview)):
        return bytes(v).decode("utf-8", errors="replace")
    return str(v)


def _bytes(v) -> bytes:
    if v is None:
        return b""
    if isinstance(v, str):
        return v.encode("utf-8")
    return bytes(v)


def _page_props(objs) -> dict:
    out = {}
    for key, prop in (("formula", "Formula"), ("molecular_weight", "MolecularWeight"), ("exact_mass", "ExactMass")):
        try:
            out[key] = getattr(objs, prop)
        except Exception:  # noqa: BLE001
            out[key] = None
    return out


def _v(x):
    """ChemScript exposes some values as properties, some as methods."""
    return x() if callable(x) else x


# ---------------- generic groups (R, R', X...) ----------------

_BRACKET = re.compile(r"\[([^\]]*)\]")


def _generic_labels(smiles: str) -> list[str]:
    """Generic atoms of a SMILES, in order, keeping R and R' (R1, R2, X...) apart."""
    labels = []
    for content in _BRACKET.findall(smiles or ""):
        c = re.sub(r"^\d+", "", content)               # isotope
        c = re.sub(r"(@+|H\d*|[+-]\d*|:\d+)+$", "", c)   # chirality / H count / charge / map
        if c == "*" or (c and c not in ELEMENTS and c.lower() not in ("c", "n", "o", "s", "p", "se", "as", "b")):
            labels.append(c or "*")
    # bare * outside brackets
    labels += ["*"] * _BRACKET.sub("", smiles or "").count("*")
    return labels


def _generic_formula(cs_formula: str, labels: list[str]) -> str:
    """'CO2R2' (ChemScript lumps R and R') -> 'CO2 R R''."""
    parts = re.findall(r"([A-Z][a-z]?|\*)(\d*)", cs_formula or "")
    real = "".join(s + n for s, n in parts if s in ELEMENTS)
    counts: dict[str, int] = {}
    for lab in labels:
        counts[lab] = counts.get(lab, 0) + 1
    gen = []
    for lab, n in counts.items():
        gen.append(lab if n == 1 else (f"{lab}{n}" if not re.search(r"\d", lab) else f"({lab}){n}"))
    return " ".join([real] + gen) if real else " ".join(gen)


def _is_generic(formula: str, smiles: str = "") -> bool:
    if _generic_labels(smiles):
        return True
    for sym in re.findall(r"[A-Z][a-z]?", formula or ""):
        if sym not in ELEMENTS:
            return True
    return "*" in (formula or "")


def _analyze(smiles: str, with_name: bool = True) -> dict:
    """Formula, masses and name of one molecule (ChemScript)."""
    res: dict[str, Any] = {"smiles": smiles}
    try:
        cs = _cs()
        m = cs.StructureData.LoadData(smiles, "smiles")
        if m is None:
            res["error"] = "ChemScript could not read this SMILES"
            return res
        formula = _v(m.Formula)
        labels = _generic_labels(smiles)
        if labels or _is_generic(formula):
            res["formula"] = _generic_formula(formula, labels) if labels else formula
            res["generic"] = True
            res["generic_groups"] = labels
            res["note"] = "contains generic groups (R, X, *...): no mass"
        else:
            res["formula"] = formula
            res["generic"] = False
            res["molecular_weight"] = round(_v(m.AverageMass), 4)
            res["exact_mass"] = round(_v(m.ExactMass), 5)
            if with_name:
                try:
                    res["name"] = _v(m.ChemicalName) or None
                except Exception:  # noqa: BLE001
                    res["name"] = None
    except BridgeError:
        raise
    except Exception as e:  # noqa: BLE001
        res["error"] = f"ChemScript: {e}"
    return res


def _split_components(smiles: str) -> dict:
    if ">" in smiles:
        parts = smiles.split(">")
        if len(parts) != 3:
            return {"molecules": [_analyze(s) for s in smiles.replace(">", ".").split(".") if s]}
        r, a, p = parts
        return {"reactants": [_analyze(s) for s in r.split(".") if s],
                "agents": [_analyze(s) for s in a.split(".") if s],
                "products": [_analyze(s) for s in p.split(".") if s]}
    return {"molecules": [_analyze(s) for s in smiles.split(".") if s]}


# ---------------- CDXML: reactions (schemes / steps) ----------------

def _xml_root(cdxml) -> ET.Element:
    raw = cdxml if isinstance(cdxml, (bytes, bytearray)) else str(cdxml).encode("utf-8")
    # The DOCTYPE points to an external DTD: ElementTree ignores it (nothing is fetched).
    try:
        return ET.fromstring(raw)
    except ET.ParseError as e:
        raise BridgeError(f"could not parse the CDXML: {e}") from None


def _t_text(t: ET.Element) -> str:
    return "".join((s.text or "") for s in t.iter("s")).strip()


def _fragment_smiles(root: ET.Element, frag: ET.Element) -> str:
    """SMILES of one fragment: wrap it alone in a CDXML document and let ChemScript read it."""
    doc = ET.Element("CDXML", root.attrib)
    for tag in ("fonttable", "colortable"):
        el = root.find(tag)
        if el is not None:
            doc.append(el)
    page = ET.SubElement(doc, "page")
    page.append(frag)
    xml = '<?xml version="1.0" encoding="UTF-8" ?>' + ET.tostring(doc, encoding="unicode")
    m = _cs().StructureData.LoadData(xml, "cdxml")
    if m is None:
        return ""
    return _text(m.WriteData("smiles")).strip()


def _parse_reactions(cdxml) -> dict:
    """Every reaction step on the page (ChemDraw <scheme>/<step>), each with its reactants, what is
    above/below the arrow (structures or text) and products; plus molecules not in any reaction."""
    root = _xml_root(cdxml)
    parent = {c: p for p in root.iter() for c in p}
    by_id: dict[str, ET.Element] = {}
    for el in root.iter():
        i = el.get("id")
        if i is not None:
            by_id[i] = el

    cache: dict[str, dict] = {}

    def frag_info(frag: ET.Element) -> dict:
        fid = frag.get("id")
        if fid in cache:
            return cache[fid]
        try:
            smi = _fragment_smiles(root, frag)
        except BridgeError:
            raise
        except Exception as e:  # noqa: BLE001
            smi = ""
            err = str(e)
        else:
            err = None
        info = {"id": fid, "kind": "structure"}
        if smi:
            info.update(_analyze(smi))
        else:
            info["error"] = "ChemScript could not read this structure" + (f" ({err})" if err else "")
        cache[fid] = info
        return info

    def expand(ids: str) -> list[dict]:
        out = []
        for i in (ids or "").split():
            el = by_id.get(i)
            if el is None:
                continue
            if el.tag == "fragment":
                out.append(frag_info(el))
            elif el.tag == "t":
                txt = _t_text(el)
                if txt:
                    out.append({"id": i, "kind": "text", "text": txt})
            elif el.tag == "group":
                for ch in el:
                    if ch.tag in ("fragment", "t", "group") and ch.get("id"):
                        out += expand(ch.get("id"))
        return out

    reactions = []
    used: set[str] = set()
    for si, scheme in enumerate(root.iter("scheme"), 1):
        for sj, step in enumerate(scheme.findall("step"), 1):
            r = expand(step.get("ReactionStepReactants"))
            p = expand(step.get("ReactionStepProducts"))
            above = expand(step.get("ReactionStepObjectsAboveArrow"))
            below = expand(step.get("ReactionStepObjectsBelowArrow"))
            for c in r + p + above + below:
                used.add(c["id"])

            def smi(lst):
                return ".".join(c.get("smiles", "") for c in lst if c["kind"] == "structure" and c.get("smiles"))
            reactions.append({
                "index": len(reactions) + 1, "scheme": si, "step": sj,
                "reactants": r, "above_arrow": above, "below_arrow": below, "products": p,
                "conditions_text": [c["text"] for c in above + below if c["kind"] == "text"],
                "reaction_smiles": f"{smi(r)}>{smi([c for c in above + below if c['kind'] == 'structure'])}>{smi(p)}",
            })
    others = []
    for frag in root.iter("fragment"):
        if parent.get(frag) is not None and parent[frag].tag == "n":
            continue  # abbreviation / nickname inside an atom
        if frag.get("id") in used:
            continue
        others.append(frag_info(frag))
    return {"reaction_count": len(reactions), "reactions": reactions, "other_molecules": others}


# ---------------- scratch documents ----------------

def _doc_names(app) -> list[str]:
    docs = app.Documents
    out = []
    for i in range(1, docs.Count + 1):
        try:
            out.append(docs.Item(i).Name)
        except Exception:  # noqa: BLE001
            pass
    return out


def _protected_names(app) -> set[str]:
    """Names of documents that are files on disk: never closed by the bridge."""
    docs = app.Documents
    out = set()
    for i in range(1, docs.Count + 1):
        try:
            d = docs.Item(i)
            if d.FullName:
                out.add(d.Name)
        except Exception:  # noqa: BLE001
            pass
    return out


def _doc_windows(title: str) -> list[int]:
    found = []
    frames = []
    win32gui.EnumWindows(lambda h, _: frames.append(h) if win32gui.GetClassName(h) == "CSWFrame" else None, None)

    def cb(h, _):
        if win32gui.GetClassName(h) == "CSWDocument":
            t = win32gui.GetWindowText(h)
            if t in (title, title + " *"):
                found.append(h)
        return True
    for f in frames:
        try:
            win32gui.EnumChildWindows(f, cb, None)
        except pywintypes.error:
            pass
    return found


def _close_scratch(app, doc) -> None:
    """Close a document the bridge created, without saving."""
    try:
        name = doc.Name
        full = doc.FullName
    except pywintypes.com_error:
        return
    if full or name in _protected_names(app):
        return  # never close a document that is a file
    with contextlib.suppress(Exception):
        doc.Modified = False
    with contextlib.suppress(Exception):
        doc.Close(False)
    if name not in _doc_names(app):
        return
    for h in _doc_windows(name):
        win32gui.PostMessage(h, win32con.WM_CLOSE, 0, 0)
    t0 = time.time()
    while name in _doc_names(app) and time.time() - t0 < 5:
        time.sleep(0.1)


@contextlib.contextmanager
def _scratch():
    """A new ChemDraw document of the bridge's own, closed unsaved afterwards; the user's
    active document is re-activated. Yields (app, doc, names_before)."""
    app = _app()
    try:
        orig = app.ActiveDocument
    except pywintypes.com_error:
        orig = None
    before = set(_doc_names(app))
    doc = app.Documents.Add()
    if doc is None:
        raise BridgeError("ChemDraw did not create a new document")
    try:
        yield app, doc, before
    finally:
        _close_scratch(app, doc)
        if orig is not None:
            with contextlib.suppress(Exception):
                orig.Activate()


# ---------------- tool bodies (worker thread) ----------------

def _get_state() -> dict:
    app = _app()
    docs = app.Documents
    data: dict[str, Any] = {"documents": _doc_names(app), "document_count": docs.Count}
    try:
        import win32api  # noqa: PLC0415
        info = win32api.GetFileVersionInfo(str(CHEMDRAW_DIR / "ChemDraw.exe"), "\\")
        ms, ls = info["FileVersionMS"], info["FileVersionLS"]
        data["chemdraw_version"] = f"{ms >> 16}.{ms & 0xFFFF}.{ls >> 16}.{ls & 0xFFFF}"
    except Exception:  # noqa: BLE001
        data["chemdraw_version"] = None
    try:
        doc = _doc(app)
        objs = doc.Objects
        smiles = _text(_get(objs, "chemical/x-smiles")) if objs.Count else ""
        try:
            n_schemes = doc.ReactionSchemes.Count
        except Exception:  # noqa: BLE001
            n_schemes = None
        try:
            n_sel = doc.Selection.Objects.Count
        except Exception:  # noqa: BLE001
            n_sel = None
        data.update({"active_document": doc.Name, "path": doc.FullName or None, "object_count": objs.Count,
                     "selected_object_count": n_sel, "reaction_scheme_count": n_schemes,
                     "is_reaction": ">" in smiles, "smiles": smiles or None})
    except BridgeError as e:
        data["active_document"] = None
        data["note"] = str(e)
    return data


def _target_objects(selection_only: bool):
    doc = _doc()
    if selection_only:
        objs = doc.Selection.Objects
        if not objs.Count:
            raise BridgeError("nothing is selected in the active ChemDraw document")
        return doc, objs
    return doc, doc.Objects


def _get_structure(include_cdxml: bool, include_molfile: bool, selection_only: bool = False) -> dict:
    doc, objs = _target_objects(selection_only)
    if not objs.Count:
        return {"active_document": doc.Name, "object_count": 0, "note": "the document is empty"}
    smiles = _text(_get(objs, "chemical/x-smiles")).strip()
    data: dict[str, Any] = {"active_document": doc.Name, "scope": "selection" if selection_only else "document",
                            "object_count": objs.Count, "smiles": smiles, "is_reaction": ">" in smiles}
    if smiles:
        data.update(_split_components(smiles))
    cdxml = _text(_get(objs, "chemical/x-cdxml"))
    try:
        rx = _parse_reactions(cdxml)
        data["reaction_count"] = rx["reaction_count"]
        data["reactions"] = rx["reactions"]
        data["other_molecules"] = rx["other_molecules"]
        if rx["reaction_count"] > 1:
            data["note"] = ("several reactions on the page: 'smiles' above is ChemDraw's own and may cover only one; "
                            "see 'reactions' for each one")
    except BridgeError as e:
        data["reactions_error"] = str(e)
    page = _page_props(objs)
    page["note"] = "ChemDraw's values for everything in scope together (generic groups ignored)"
    data["page_totals"] = page
    if include_cdxml:
        data["cdxml"] = cdxml
    if include_molfile:
        data["molfile"] = _text(_get(objs, "chemical/x-mdl-molfile"))
    return data


def _image(fmt: str, selection_only: bool = False) -> bytes:
    _doc_, objs = _target_objects(selection_only)
    if not objs.Count:
        raise BridgeError("the document is empty")
    mime = {"png": "image/png", "gif": "image/gif"}[fmt]
    b = _bytes(_get(objs, mime))
    if not b:
        raise BridgeError(f"ChemDraw returned no {fmt} data")
    return b


def _name_to_smiles(name: str) -> str:
    cs = _cs()
    m = cs.StructureData.LoadData(name, "name")
    if m is None:
        raise BridgeError(f"ChemDraw (ChemScript) did not recognize the name {name!r}")
    return _text(m.WriteData("smiles")).strip()


def _draw(smiles: str | None, name: str | None, cdxml: str | None, clear_first: bool) -> dict:
    given = [x for x in (smiles, name, cdxml) if x]
    if len(given) != 1:
        raise BridgeError("give exactly one of smiles, name or cdxml")
    doc = _doc()
    objs = doc.Objects
    used_smiles = None
    if name:
        used_smiles = _name_to_smiles(name)
    elif smiles:
        used_smiles = smiles.strip()
    before = objs.Count
    if clear_first and before:
        objs.Clear()
    existing = objs.Clone() if objs.Count else None  # what was there, to place the new drawing below it
    if existing is not None:
        old_left, old_bottom = objs.Left, objs.Bottom
    if cdxml:
        _put(objs, "chemical/x-cdxml", cdxml)
    else:
        _put(objs, "chemical/x-smiles", used_smiles)
    after = objs.Count
    if after == (0 if clear_first else before):
        raise BridgeError("ChemDraw accepted the call but nothing was added (invalid input?)")
    placed = "as given" if cdxml else "ChemDraw layout"
    if existing is not None:
        # ChemDraw drops pasted content on top of the existing drawing: move only the new objects below it.
        try:
            new = doc.Objects.Clone()
            for i in range(1, existing.Count + 1):
                new.Remove(existing.Item(i))
            new.Move(old_left - new.Left, old_bottom + APPEND_GAP - new.Top)
            placed = "below the existing drawing"
        except pywintypes.com_error as e:
            placed = f"could not move below the existing drawing ({e}); it may overlap"
    out = {"active_document": doc.Name, "objects_before": before, "objects_after": after,
           "cleared_first": bool(clear_first and before), "placement": placed}
    if used_smiles:
        out["input_smiles"] = used_smiles
    out["page_smiles"] = _text(_get(objs, "chemical/x-smiles")).strip()
    return out


def _clear() -> dict:
    doc = _doc()
    objs = doc.Objects
    n = objs.Count
    objs.Clear()
    return {"active_document": doc.Name, "objects_removed": n, "object_count": objs.Count}


_EXPORT_MIME = {
    "cdxml": ("chemical/x-cdxml", "text"),
    "cdx": ("chemical/x-cdx", "bytes"),
    "mol": ("chemical/x-mdl-molfile", "text"),
    "smi": ("chemical/x-smiles", "text"),
    "png": ("image/png", "bytes"),
    "gif": ("image/gif", "bytes"),
    "svg": ("image/svg+xml", "bytes"),
}


def _export(filename: str, overwrite: bool) -> dict:
    base = Path(filename).name  # never leave the exports folder
    ext = base.rsplit(".", 1)[-1].lower() if "." in base else ""
    if ext not in _EXPORT_MIME:
        raise BridgeError(f"unsupported extension {ext!r}; use one of {', '.join(_EXPORT_MIME)}")
    doc = _doc()
    objs = doc.Objects
    if not objs.Count:
        raise BridgeError("the document is empty")
    EXPORTS.mkdir(parents=True, exist_ok=True)
    path = EXPORTS / base
    if path.exists() and not overwrite:
        raise BridgeError(f"{path} already exists (pass overwrite=true to replace it)")
    mime, kind = _EXPORT_MIME[ext]
    raw = _get(objs, mime)
    payload = _text(raw).encode("utf-8") if kind == "text" else _bytes(raw)
    if not payload:
        raise BridgeError(f"ChemDraw returned no data for {mime}")
    path.write_bytes(payload)
    return {"path": str(path), "bytes": len(payload), "format": ext, "active_document": doc.Name}


def _convert(query: str, kind: str) -> dict:
    q = query.strip()
    if kind == "auto":
        kind = "smiles" if re.fullmatch(r"[A-Za-z0-9@+\-\[\]\(\)=#$/\\%.:*>~']+", q) and not re.fullmatch(r"[a-z][a-z\- ]+", q) else "name"
    smiles = _name_to_smiles(q) if kind == "name" else q
    out = {"query": q, "interpreted_as": kind, "smiles": smiles}
    out.update(_split_components(smiles))
    return out


# ---------------- reagent table ----------------

def _num(x, what: str) -> float | None:
    if x is None or x == "":
        return None
    try:
        return float(x)
    except (TypeError, ValueError):
        raise BridgeError(f"{what}: {x!r} is not a number") from None


def _lookup(d: dict | None, sp: dict):
    """Value for a species from a {key: value} dict; key = label (R1, A1, P1, E1), name or SMILES."""
    if not d:
        return None
    keys = {str(k).strip().lower(): v for k, v in d.items()}
    for k in (sp["label"], sp.get("name"), sp.get("smiles"), sp.get("given_name")):
        if k and str(k).strip().lower() in keys:
            return keys[str(k).strip().lower()]
    return None


def _reaction_species(reaction_index: int | None, reaction_smiles: str | None, path: str | None) -> tuple[dict, list[dict]]:
    """(reaction info, species list with labels R1.., A1.., P1..)."""
    if reaction_smiles:
        if reaction_smiles.count(">") != 2:
            raise BridgeError("reaction_smiles must be 'reactants>agents>products'")
        r, a, p = reaction_smiles.split(">")
        rx = {"source": "reaction_smiles", "reaction_smiles": reaction_smiles,
              "reactants": [_analyze(s) for s in r.split(".") if s],
              "agents": [_analyze(s) for s in a.split(".") if s],
              "products": [_analyze(s) for s in p.split(".") if s], "conditions_text": []}
    else:
        if path:
            parsed = _parse_reactions(_file_cdxml(_expand(path))[0])
            src = path
        else:
            doc = _doc()
            if not doc.Objects.Count:
                raise BridgeError("the active document is empty")
            parsed = _parse_reactions(_text(_get(doc.Objects, "chemical/x-cdxml")))
            src = doc.Name
        n = parsed["reaction_count"]
        if not n:
            raise BridgeError("no reaction (arrow scheme) found; pass reaction_smiles instead")
        idx = reaction_index or 1
        if not 1 <= idx <= n:
            raise BridgeError(f"reaction_index must be 1..{n}")
        r0 = parsed["reactions"][idx - 1]
        rx = {"source": src, "reaction_index": idx, "reaction_count": n, "reaction_smiles": r0["reaction_smiles"],
              "reactants": r0["reactants"],
              "agents": [c for c in r0["above_arrow"] + r0["below_arrow"] if c["kind"] == "structure"],
              "products": r0["products"], "conditions_text": r0["conditions_text"]}
    species = []
    for role, key, pre in (("reactant", "reactants", "R"), ("agent", "agents", "A"), ("product", "products", "P")):
        for i, c in enumerate(rx[key], 1):
            sp = dict(c)
            sp.update({"label": f"{pre}{i}", "role": role})
            species.append(sp)
    for k in ("reactants", "agents", "products"):
        rx.pop(k)
    return rx, species


def _reagent_table(reaction_index, reaction_smiles, path, limiting, amount_mmol, amount_mg, equivalents,
                   density, purity, concentration, extra) -> dict:
    if (amount_mmol is None) == (amount_mg is None):
        raise BridgeError("give exactly one of amount_mmol or amount_mg (for the limiting reagent)")
    rx, species = _reaction_species(reaction_index, reaction_smiles, path)
    for i, e in enumerate(extra or [], 1):
        if not isinstance(e, dict) or not (e.get("smiles") or e.get("name")):
            raise BridgeError("each extra species needs 'smiles' or 'name'")
        smi = e.get("smiles") or _name_to_smiles(e["name"])
        sp = _analyze(smi)
        sp.update({"label": e.get("label") or f"E{i}", "role": e.get("role", "reagent"), "kind": "structure"})
        if e.get("name"):
            sp["given_name"] = e["name"]
        for k_src, store in (("eq", "eq"), ("density", "density"), ("purity", "purity"), ("concentration", "conc")):
            if e.get(k_src) is not None:
                sp["_" + store] = _num(e[k_src], f"extra {sp['label']} {k_src}")
        species.append(sp)

    lim_key = (limiting or "R1").strip().lower()
    lim = next((s for s in species if lim_key in {str(s["label"]).lower(), str(s.get("name") or "").lower(),
                                                    str(s.get("smiles") or "").lower(),
                                                    str(s.get("given_name") or "").lower()}), None)
    if lim is None:
        raise BridgeError(f"limiting reagent {limiting!r} not found; labels are "
                          + ", ".join(f"{s['label']}={s.get('name') or s.get('smiles')}" for s in species))

    def props(sp):
        eq = sp.get("_eq", _num(_lookup(equivalents, sp), f"equivalents {sp['label']}"))
        dens = sp.get("_density", _num(_lookup(density, sp), f"density {sp['label']}"))
        pur = sp.get("_purity", _num(_lookup(purity, sp), f"purity {sp['label']}"))
        conc = sp.get("_conc", _num(_lookup(concentration, sp), f"concentration {sp['label']}"))
        return eq, dens, pur, conc

    _eq, l_dens, l_pur, l_conc = props(lim)
    l_pur = l_pur if l_pur else 100.0
    if amount_mmol is not None:
        n0 = _num(amount_mmol, "amount_mmol")
    else:
        if lim.get("generic") or not lim.get("molecular_weight"):
            raise BridgeError(f"the limiting reagent {lim['label']} ({lim.get('formula')}) has generic groups "
                              "(R, X...) or no molar mass: give amount_mmol, or a concrete structure")
        n0 = _num(amount_mg, "amount_mg") * l_pur / 100.0 / lim["molecular_weight"]
    lim_eq = _eq if _eq else 1.0
    n_unit = n0 / lim_eq  # mmol per 1.0 equivalent

    rows = []
    for sp in species:
        eq, dens, pur, conc = props(sp)
        row: dict[str, Any] = {"label": sp["label"], "role": sp["role"], "name": sp.get("given_name") or sp.get("name"),
                               "smiles": sp.get("smiles"), "formula": sp.get("formula"),
                               "mw": sp.get("molecular_weight")}
        notes = []
        if sp is lim:
            row["limiting"] = True
        if sp.get("error"):
            notes.append(sp["error"])
        if sp["role"] == "product":
            coeff = eq if eq is not None else 1.0
            row["eq"] = coeff
            row["mmol"] = round(n_unit * coeff, 4)
            if sp.get("molecular_weight"):
                row["theoretical_yield_mg"] = round(n_unit * coeff * sp["molecular_weight"], 2)
            else:
                notes.append("generic groups (R, X...): no molar mass, so no theoretical yield in mg")
            row["notes"] = notes
            rows.append(row)
            continue
        if eq is None:
            eq = 1.0 if sp["role"] == "reactant" else None
        if eq is None:
            row["eq"] = None
            notes.append("no equivalents given: no amount computed (catalyst/solvent?)")
            row["notes"] = notes
            rows.append(row)
            continue
        mmol = n_unit * eq
        row.update({"eq": eq, "mmol": round(mmol, 4)})
        mw = sp.get("molecular_weight")
        if not mw:
            notes.append("generic groups (R, X...): no molar mass, so no mass or neat volume")
        else:
            pure_mg = mmol * mw
            row["mass_mg"] = round(pure_mg, 2)
            if pur and pur != 100:
                row["purity_pct"] = pur
                row["mass_to_weigh_mg"] = round(pure_mg * 100.0 / pur, 2)
            weigh = pure_mg * 100.0 / pur if pur else pure_mg
            if dens:
                row["density_g_mL"] = dens
                row["volume_uL"] = round(weigh / dens, 1)  # mg / (g/mL) = µL
        if conc:
            row["concentration_M"] = conc
            row["solution_volume_mL"] = round(mmol / conc, 4)  # mmol / (mol/L) = mL
            row["solution_volume_uL"] = round(mmol / conc * 1000.0, 1)
        row["notes"] = notes
        rows.append(row)
    rows.sort(key=lambda r: {"reactant": 0, "agent": 1, "product": 3}.get(r["role"], 2))
    return {"reaction": rx, "limiting": lim["label"], "limiting_mmol": round(n0, 4),
            "basis": ("amounts scale on the limiting reagent: mmol = eq x (limiting mmol / limiting eq); "
                      "products: theoretical yield = product eq (default 1) x that, 100 % yield"),
            "table": rows}


# ---------------- NMR prediction (ChemNMR, through ChemDraw's own menu command) ----------------

def _menu_item(app, command_id: int):
    menus = app.MenuBars.Item(1).Menus
    fallback = None
    for m in range(1, menus.Count + 1):
        items = menus.Item(m).MenuItems
        for i in range(1, items.Count + 1):
            it = items.Item(i)
            try:
                if it.CommandID == command_id:
                    if it.Enabled:
                        return it
                    fallback = fallback or it
            except Exception:  # noqa: BLE001
                continue
    if fallback is not None:
        return fallback
    raise BridgeError(f"ChemDraw menu command {command_id} (ChemNMR) not found")


def _h_counts(frag: ET.Element) -> dict[int, int]:
    """AtomID -> attached H count, from the CDXML of ChemNMR's output (implicit H on C computed)."""
    valence = {}
    nodes = {}
    for n in frag.findall("n"):
        nodes[n.get("id")] = n
        valence[n.get("id")] = 0.0
    for b in frag.findall("b"):
        o = b.get("Order", "1")
        order = {"1.5": 1.5, "2": 2, "3": 3, "dative": 1}.get(o, 1)
        for k in (b.get("B"), b.get("E")):
            if k in valence:
                valence[k] += order
    out = {}
    for nid, n in nodes.items():
        aid = int(n.get("AtomID", "0") or 0)
        if n.get("NumHydrogens") is not None:
            out[aid] = int(n.get("NumHydrogens"))
        elif n.get("Element", "6") == "6" and n.get("NodeType") in (None, "Element"):
            charge = abs(int(n.get("Charge", "0") or 0))
            out[aid] = max(0, int(round(4 - valence[nid] - charge)))
        else:
            out[aid] = 0
    return out


_MULT = {1: "d", 2: "t", 3: "q", 4: "quint", 5: "sext", 6: "sept"}


def _parse_nmr(cdxml: str, nucleus: str) -> dict:
    root = _xml_root(cdxml)
    protocol = ""
    legend = {}
    for t in root.iter("t"):
        txt = _t_text(t)
        if txt.startswith("Protocol of the"):
            protocol = "".join((s.text or "") for s in t.iter("s"))
        if txt.startswith("Estimation quality"):
            for s in t.iter("s"):
                w = (s.text or "").strip().strip(",")
                if w in ("good", "medium", "rough"):
                    legend[s.get("color")] = w
    frag = next((f for f in root.iter("fragment")), None)
    if frag is None:
        raise BridgeError("ChemNMR produced no structure (prediction failed?)")
    hcount = _h_counts(frag)
    elements = {int(n.get("AtomID", "0") or 0): n.get("Element", "6") for n in frag.findall("n")}
    atoms = []
    for n in frag.findall("n"):
        tag = next((o for o in n.findall("objecttag") if o.get("Name") == "/CS/CD/assign"), None)
        if tag is None:
            continue
        aid = int(n.get("AtomID", "0") or 0)
        t = tag.find("t")
        label = _t_text(t) if t is not None else ""
        shifts = [float(x.replace(",", ".")) for x in re.findall(r"-?\d+(?:[.,]\d+)?", label)]
        ranges = [r for r in (tag.get("Value") or "").split(",") if r]
        color = t.get("color") if t is not None else None
        sym = {"6": "C", "7": "N", "8": "O", "16": "S", "15": "P", "14": "Si"}.get(elements.get(aid, "6"), elements.get(aid))
        atoms.append({"atom": aid, "element": sym, "nH": hcount.get(aid, 0), "shifts": shifts, "ranges": ranges,
                      "quality": legend.get(color, color)})

    # 1H couplings: "shift  atom" lines, then "partner  J  vector" lines
    couplings: dict[int, list[dict]] = {}
    if nucleus == "1H" and "Coupling Constant Prediction" in protocol:
        part = protocol.split("Coupling Constant Prediction", 1)[1]
        cur = None
        for line in part.replace("\r", "\n").split("\n"):
            m1 = re.match(r"^\s*(-?\d+[.,]\d+)\s+(\d+)\s*$", line)
            m2 = re.match(r"^\s+(\d+)\s+(-?\d+[.,]\d+)\s*(.*)$", line)
            if m1:
                cur = int(m1.group(2))
                couplings.setdefault(cur, [])
            elif m2 and cur is not None:
                couplings[cur].append({"partner_atom": int(m2.group(1)), "J_Hz": float(m2.group(2).replace(",", ".")),
                                       "path": m2.group(3).strip() or None})
    meta = {}
    m = re.search(r"Solvent=(\S+)\s+(\d+)\s*MHz", protocol)
    if m:
        meta = {"solvent": m.group(1), "frequency_MHz": int(m.group(2))}
    m = re.search(r"\(Lib=([^)\s]+)", protocol)
    if m:
        meta["library"] = m.group(1)

    for a in atoms:
        if nucleus == "1H":
            cps = couplings.get(a["atom"], [])
            a["couplings"] = cps
            groups: dict[float, int] = {}
            for c in cps:
                j = round(c["J_Hz"] * 2) / 2
                groups[j] = groups.get(j, 0) + hcount.get(c["partner_atom"], 1)
            if not groups:
                mult = "s"
            elif len(groups) > 3 or any(n > 6 for n in groups.values()):
                mult = "m"
            else:
                mult = "".join(_MULT.get(n, "m") for _j, n in sorted(groups.items(), key=lambda kv: -kv[0]))
            if a["element"] in ("O", "N", "S") and not cps:
                mult = "br s (exchangeable)"
            a["multiplicity"] = mult
            a["J_Hz"] = sorted(groups, reverse=True)
        else:
            a["type"] = {0: "C", 1: "CH", 2: "CH2", 3: "CH3"}.get(a["nH"], f"CH{a['nH']}") if a["element"] == "C" else a["element"]

    # signals: atoms with the same shift (and multiplicity) together, high ppm first
    sig: dict[tuple, dict] = {}
    for a in atoms:
        for s in a["shifts"] or [None]:
            key = (s, a.get("multiplicity") or a.get("type"))
            g = sig.setdefault(key, {"shift_ppm": s, "atoms": [], "count": 0})
            g["atoms"].append(a["atom"])
            if nucleus == "1H":
                g["count"] += a["nH"] if len(a["shifts"]) <= 1 else 1  # diastereotopic: 1 H per shift
                g["multiplicity"] = a["multiplicity"]
                g["J_Hz"] = a["J_Hz"]
            else:
                g["count"] += 1
                g["type"] = a["type"]
            g["quality"] = a["quality"]
    signals = sorted(sig.values(), key=lambda g: -(g["shift_ppm"] or -999))
    for g in signals:
        if nucleus == "1H":
            g["nH"] = g.pop("count")
        else:
            g["n_carbons"] = g.pop("count")
    return {"meta": meta, "signals": signals, "atoms": atoms, "protocol": protocol.replace("\r", "\n")}


def _predict_nmr(nucleus: str, smiles: str | None, name: str | None, selection_only: bool,
                 include_protocol: bool, solvent: str | None = None) -> dict:
    if nucleus not in NMR_COMMAND:
        raise BridgeError("nucleus must be '1H' or '13C'")
    if smiles and name:
        raise BridgeError("give smiles or name, not both")
    if name:
        target = _name_to_smiles(name)
        source = f"name {name!r}"
    elif smiles:
        target = smiles.strip()
        source = "smiles"
    else:
        doc, objs = _target_objects(selection_only)
        if not objs.Count:
            raise BridgeError("the active document is empty")
        target = _text(_get(objs, "chemical/x-smiles")).strip()
        source = ("selection of " if selection_only else "") + doc.Name
    if not target:
        raise BridgeError("no structure to predict")
    if ">" in target:
        raise BridgeError("that is a reaction: select one molecule in ChemDraw (selection_only=true) or pass smiles")
    if "." in target:
        raise BridgeError(f"{target.count('.') + 1} molecules in scope: select one molecule in ChemDraw "
                          "(selection_only=true) or pass smiles")
    if _generic_labels(target):
        raise BridgeError("the structure has generic groups (R, X, *): ChemNMR needs a concrete structure")
    if _cs().StructureData.LoadData(target, "smiles") is None:
        raise BridgeError(f"invalid SMILES {target!r}")

    solvent_value = None
    if solvent:
        key = solvent.strip().lower()
        if key not in NMR_SOLVENTS:
            raise BridgeError(f"solvent must be one of {', '.join(NMR_SOLVENTS_LABEL.values())} "
                              "(the only ChemNMR values verified on this PC)")
        solvent_value = NMR_SOLVENTS[key]
    pref_changed = None
    with _scratch() as (app, doc, before):
        prefs = app.Preferences
        old_solvent = prefs.NMRHSolvent
        if nucleus == "1H" and solvent_value is not None and old_solvent != solvent_value:
            prefs.NMRHSolvent = solvent_value  # set for this call only; restored in the finally below
            pref_changed = {"preference": "NMRHSolvent", "original": old_solvent, "used": solvent_value}
        try:
            cdxml = _run_chemnmr(app, doc, before, target, nucleus)
        finally:
            if pref_changed is not None:
                prefs.NMRHSolvent = old_solvent
                pref_changed["restored_to"] = prefs.NMRHSolvent
    res = _parse_nmr(cdxml, nucleus)
    out = {"nucleus": nucleus, "source": source, "smiles": target, **res["meta"],
           "signals": res["signals"], "atoms": res["atoms"],
           "note": ("ChemNMR (ChemDraw's additive-increment estimate). Atom numbers are the input atom order. "
                    + ("1H multiplicities are first-order n+1 patterns from ChemNMR's predicted couplings. "
                       "Without `solvent`, ChemDraw's own NMR preference is used (see 'solvent')."
                       if nucleus == "1H" else "13C shifts are solvent-independent estimates."))}
    if pref_changed is not None:
        out["preference_temporarily_changed"] = pref_changed
    if include_protocol:
        out["protocol"] = res["protocol"]
    return out


def _run_chemnmr(app, doc, before, target: str, nucleus: str) -> str:
    if True:
        doc.Activate()
        _put(doc.Objects, "chemical/x-smiles", target)
        if not doc.Objects.Count:
            raise BridgeError("ChemDraw did not accept the structure")
        doc.Objects.Select()
        item = _menu_item(app, NMR_COMMAND[nucleus])
        scratch_name = doc.Name
        item.Execute()
        out_docs = []
        t0 = time.time()
        while time.time() - t0 < 15:
            docs = app.Documents
            out_docs = [docs.Item(i) for i in range(1, docs.Count + 1)
                        if docs.Item(i).Name not in before and docs.Item(i).Name != scratch_name]
            if out_docs:
                break
            time.sleep(0.2)
        if not out_docs:
            raise BridgeError("ChemNMR produced no result window (structure not supported?)")
        try:
            return _text(_get(out_docs[0].Objects, "chemical/x-cdxml"))
        finally:
            for d in out_docs:
                _close_scratch(app, d)


# ---------------- read files from disk ----------------

def _is_network(s: str) -> bool:
    """UNC (\\\\server\\share), device (\\\\?\\, \\\\.\\) or URL-like paths. Touching a UNC path makes Windows
    authenticate to that server (NTLM hash leak), so these are refused before any filesystem call."""
    t = s.strip().replace("/", "\\")
    return t.startswith("\\\\") or "://" in s


def _read_roots() -> list[Path]:
    raw = [r.strip() for r in READ_ROOTS_ENV.split(os.pathsep) if r.strip()] or [str(Path.home())]
    return [Path(os.path.expandvars(os.path.expanduser(r))).resolve() for r in raw]


def _expand(path: str) -> Path:
    s = os.path.expandvars(os.path.expanduser(str(path)))
    if _is_network(str(path)) or _is_network(s):
        raise BridgeError("network (UNC) and device paths are refused: copy the file to a local folder first")
    return Path(s)


def _allowed(p: Path) -> Path:
    """Resolved path, if it lies inside one of the read roots (symlinks/junctions resolved first)."""
    rp = p.resolve()
    if _is_network(str(rp)):
        raise BridgeError(f"{p} resolves to a network location: refused")
    roots = _read_roots()
    if not any(rp == r or rp.is_relative_to(r) for r in roots):
        raise BridgeError(f"{p} is outside the folders the bridge may read ({'; '.join(map(str, roots))}); "
                          "the user can add folders with the CHEMDRAW_READ_ROOTS environment variable")
    return rp


def _file_cdxml(path: Path) -> tuple[str, str]:
    """(CDXML text, how) of a .cdxml or .cdx file, read-only. Never opens the file as a ChemDraw document."""
    path = _allowed(_expand(str(path)))
    if not path.is_file():
        raise BridgeError(f"no such file: {path}")
    ext = path.suffix.lower()
    if ext not in (".cdx", ".cdxml"):
        raise BridgeError(f"{path.name}: only .cdx and .cdxml are supported")
    size = path.stat().st_size
    if size > MAX_FILE_BYTES:
        raise BridgeError(f"{path.name}: {size / 1e6:.1f} MB, above the {MAX_FILE_BYTES / 1e6:.0f} MB limit "
                          "(CHEMDRAW_MAX_FILE_MB)")
    raw = path.read_bytes()
    if ext == ".cdxml":
        return raw.decode("utf-8", errors="replace"), "cdxml read directly"
    if ext != ".cdx":
        raise BridgeError(f"{path.name}: only .cdx and .cdxml are supported")
    try:
        with _scratch() as (_app_, doc, _b):
            _put(doc.Objects, "chemical/x-cdx", raw)
            if not doc.Objects.Count:
                raise BridgeError("ChemDraw could not read the .cdx data")
            return _text(_get(doc.Objects, "chemical/x-cdxml")), "cdx converted by ChemDraw in a scratch document"
    except BridgeError as e:
        if "not open" not in str(e):
            raise
    # ChemDraw closed: ChemScript conversion (keeps structures and reactions, may drop some text/graphics)
    cs = _cs()
    obj = cs.ReactionData.LoadFile(str(path)) or cs.StructureData.LoadFile(str(path))
    if obj is None:
        raise BridgeError(f"{path.name}: ChemScript could not read it")
    return _text(obj.WriteData("cdxml")), "cdx converted by ChemScript (ChemDraw not open)"


def _file_image(cdxml: str, fmt: str = "png") -> bytes:
    with _scratch() as (_app_, doc, _b):
        _put(doc.Objects, "chemical/x-cdxml", cdxml)
        if not doc.Objects.Count:
            raise BridgeError("ChemDraw could not draw this file")
        return _bytes(_get(doc.Objects, "image/" + fmt))


def _read_one(path: Path, include_cdxml: bool) -> dict:
    cdxml, how = _file_cdxml(path)
    out: dict[str, Any] = {"path": str(path), "read": how}
    rx = _parse_reactions(cdxml)
    out.update(rx)
    all_mols = [c for r in rx["reactions"] for c in r["reactants"] + r["above_arrow"] + r["below_arrow"] + r["products"]
                if c["kind"] == "structure"] + rx["other_molecules"]
    out["smiles"] = " | ".join([r["reaction_smiles"] for r in rx["reactions"]]
                               + [m.get("smiles", "") for m in rx["other_molecules"]])
    out["molecule_count"] = len(all_mols)
    if include_cdxml:
        out["cdxml"] = cdxml
    return out, cdxml


def _read_files(path: str, pattern: str, include_cdxml: bool, include_image: bool, max_files: int):
    p = _expand(path)
    if pattern and (_is_network(pattern) or ".." in pattern.replace("\\", "/").split("/")
                    or Path(pattern).is_absolute() or Path(pattern).drive):
        raise BridgeError("pattern must be relative to `path`, without '..'")
    _allowed(p if not any(ch in p.name for ch in "*?[") else p.parent)
    if p.is_dir():
        files = sorted(f for f in p.glob(pattern or "*.cdx*") if f.is_file() and f.suffix.lower() in (".cdx", ".cdxml"))
    elif any(ch in p.name for ch in "*?["):
        files = sorted(f for f in p.parent.glob(p.name) if f.is_file() and f.suffix.lower() in (".cdx", ".cdxml"))
    else:
        files = [p]
    if not files:
        raise BridgeError(f"no .cdx/.cdxml file matches {path!r}" + (f" with {pattern!r}" if p.is_dir() else ""))
    truncated = len(files) > max_files
    files = files[:max_files]
    results, images = [], []
    for f in files:
        try:
            info, cdxml = _read_one(f, include_cdxml)
            if include_image:
                try:
                    images.append((f.name, _file_image(cdxml)))
                except BridgeError as e:
                    info["image_error"] = str(e)
            results.append(info)
        except BridgeError as e:
            results.append({"path": str(f), "error": str(e)})
    data = {"file_count": len(results), "files": results}
    if truncated:
        data["note"] = f"only the first {max_files} files were read (raise max_files)"
    return data, images


# ---------------- async wrapper ----------------

async def _call(fn, *args):
    loop = asyncio.get_running_loop()
    return await asyncio.wait_for(loop.run_in_executor(_executor, functools.partial(fn, *args)), TIMEOUT_S)


def _err(e: Exception) -> dict:
    if isinstance(e, BridgeError):
        return {"ok": False, "data": {}, "errors": [str(e)]}
    if isinstance(e, asyncio.TimeoutError):
        return {"ok": False, "data": {}, "errors": [f"ChemDraw did not answer within {TIMEOUT_S:.0f} s "
                                                     "(a dialog may be open in ChemDraw)"]}
    if isinstance(e, pywintypes.com_error):
        return {"ok": False, "data": {}, "errors": [f"COM error: {e}"]}
    return {"ok": False, "data": {}, "errors": [f"{type(e).__name__}: {e}"]}


async def _run(fn, *args) -> dict:
    try:
        return {"ok": True, "data": await _call(fn, *args), "errors": []}
    except Exception as e:  # noqa: BLE001
        return _err(e)


mcp = MCPServer(
    "chemdraw-bridge",
    instructions=(
        "Drives the ChemDraw window open on this PC (Revvity ChemDraw 26). Tools act on the active "
        "ChemDraw document (or only its selection with selection_only=true). Results are {ok, data, errors}. "
        "chemdraw_draw appends to the open document and chemdraw_clear empties it, in memory only: nothing is "
        "ever saved over the user's files; chemdraw_export writes copies into the bridge's exports folder only. "
        "chemdraw_read_file reads .cdx/.cdxml files from disk read-only, without touching the open documents. "
        "chemdraw_get_structure lists every reaction on the page separately (reactions[]). "
        "chemdraw_reagent_table computes eq/mmol/mg/µL and theoretical yields for one of those reactions. "
        "chemdraw_predict_nmr runs ChemDraw's ChemNMR (1H/13C) in a scratch document that it closes again; "
        "to compare with an experimental spectrum, call mnova-bridge's tools as well. "
        "Reaction SMILES use 'reactants>agents>products'. Generic groups (R, R', X) are kept as such and get "
        "no mass. chemdraw_convert needs no open ChemDraw window (name <-> structure, formula, masses)."
    ),
)


@mcp.tool()
async def chemdraw_get_state() -> dict:
    """ChemDraw version, open documents, the active document (path, object count, how many objects are
    selected, how many reaction schemes), whether it holds a reaction, and its SMILES."""
    return await _run(_get_state)


@mcp.tool()
async def chemdraw_get_structure(include_cdxml: bool = False, include_molfile: bool = False,
                                 selection_only: bool = False) -> dict:
    """What is drawn in the active document (or, with selection_only=true, only what the user has
    selected in ChemDraw):
    - smiles: ChemDraw's own SMILES (reaction SMILES 'reactants>agents>products'), split into molecules
      with formula, molecular weight, exact mass and name;
    - reactions: EVERY reaction step on the page separately (a page with several schemes gives several
      entries), each with reactants, what is above/below the arrow (structures with formula/mass, or text
      such as conditions), products, and its own reaction_smiles; other_molecules: structures not in any
      reaction. Use reactions[] when there are several reactions: ChemDraw's 'smiles' may cover only one.
    Generic groups get formula only, with R and R' kept apart (e.g. 'CO2 R R''), and no mass.
    page_totals are ChemDraw's own Formula/MW/exact mass for everything in scope together.
    Optionally the CDXML and the MDL molfile."""
    return await _run(_get_structure, include_cdxml, include_molfile, selection_only)


async def _image_tool(fn, *args, fmt="png"):
    try:
        b = await _call(fn, *args)
    except Exception as e:  # noqa: BLE001
        return _err(e)
    return Image(data=b, format=fmt)


@mcp.tool()
async def chemdraw_get_image(format: Literal["png", "gif"] = "png", selection_only: bool = False):
    """Picture of the active document's drawing (what ChemDraw renders), to look at the structure or
    scheme. selection_only=true: only what the user has selected in ChemDraw."""
    return await _image_tool(_image, format, selection_only, fmt=format)


@mcp.tool()
async def chemdraw_draw(smiles: str | None = None, name: str | None = None, cdxml: str | None = None,
                        clear_first: bool = False) -> dict:
    """Draw into the active ChemDraw document. New content is added below what is already there
    (clear_first=true empties the document first). Give exactly one of:
    - smiles: a molecule, or a reaction 'reactants>agents>products' (ChemDraw lays it out with an arrow);
    - name: a chemical name (IUPAC or common, e.g. 'aspirin'), converted by ChemDraw;
    - cdxml: a full CDXML document, for schemes with text, generic R groups or conditions over the arrow.
      In CDXML text runs, face="64" is superscript (H+), face="32" subscript, face="1" bold; generic
      groups are nodes with NodeType="GenericNickname" GenericNickname="R" and a <t> label.
    Nothing is saved to disk."""
    return await _run(_draw, smiles, name, cdxml, clear_first)


@mcp.tool()
async def chemdraw_clear(confirm: bool = False) -> dict:
    """Remove everything from the active ChemDraw document (in memory, nothing saved; there is no
    guarantee that ChemDraw's Undo brings it back). Requires confirm=true: only do it when the user asked."""
    if not confirm:
        return {"ok": False, "data": {}, "errors": ["pass confirm=true to empty the active document"]}
    return await _run(_clear)


@mcp.tool()
async def chemdraw_export(filename: str, overwrite: bool = False) -> dict:
    """Save a copy of the active document's content into the bridge's exports folder
    (%USERPROFILE%\\Documents\\Connecteurs\\chemdraw-bridge\\exports). The extension picks the format: .cdxml, .cdx, .mol,
    .smi, .png, .gif, .svg. Only the file name is used (no other folder). Does not overwrite unless
    overwrite=true. The ChemDraw document itself is not saved or renamed."""
    return await _run(_export, filename, overwrite)


@mcp.tool()
async def chemdraw_convert(query: str, kind: Literal["auto", "name", "smiles"] = "auto") -> dict:
    """Without drawing: turn a chemical name or a SMILES (molecule or reaction) into SMILES, formula,
    molecular weight, exact mass and name, using ChemDraw's ChemScript. Works even if ChemDraw is closed."""
    return await _run(_convert, query, kind)


@mcp.tool()
async def chemdraw_reagent_table(
        amount_mmol: float | None = None, amount_mg: float | None = None, limiting: str = "R1",
        reaction_index: int | None = None, reaction_smiles: str | None = None, path: str | None = None,
        equivalents: dict[str, float] | None = None, density: dict[str, float] | None = None,
        purity: dict[str, float] | None = None, concentration: dict[str, float] | None = None,
        extra: list[dict] | None = None) -> dict:
    """Stoichiometry table for one reaction: per species eq, mmol, mass (mg), volume when a density
    (neat liquid, µL) or a solution concentration (M -> mL/µL) is given, and the theoretical yield (mg) of
    each product at 100 %.
    Reaction: reaction_index (1-based, from chemdraw_get_structure's reactions[]; default 1) in the active
    document, or in the .cdx/.cdxml file `path`; or reaction_smiles 'reactants>agents>products'.
    Species labels: R1, R2... reactants; A1... structures above/below the arrow; P1... products;
    E1... extra species. Dict keys (equivalents, density g/mL, purity wt%, concentration M) may be a label,
    a name or a SMILES, e.g. equivalents={"R2": 1.2, "A1": 0.05}, density={"R2": 0.789}.
    limiting: label/name of the limiting reagent, with exactly one of amount_mmol or amount_mg (mass weighed;
    purity is taken into account). Reactants default to 1.0 eq; arrow species get amounts only when given
    equivalents; a product's eq is its coefficient (default 1).
    extra: reagents not drawn, e.g. [{"name": "triethylamine", "eq": 1.5, "density": 0.726},
    {"smiles": "O=S(=O)(O)O", "eq": 0.1, "label": "H2SO4"}, {"name": "n-BuLi", "smiles": "[Li]CCCC",
    "eq": 1.1, "concentration": 2.5}].
    Species with generic groups (R, X...) have no molar mass: mmol only, mass/volume refused with a note."""
    return await _run(_reagent_table, reaction_index, reaction_smiles, path, limiting, amount_mmol, amount_mg,
                      equivalents, density, purity, concentration, extra)


@mcp.tool()
async def chemdraw_predict_nmr(nucleus: Literal["1H", "13C"] = "1H", smiles: str | None = None,
                               name: str | None = None, selection_only: bool = False,
                               include_protocol: bool = False,
                               solvent: Literal["CDCl3", "DMSO"] | None = None) -> dict:
    """Predicted NMR shifts from ChemDraw's ChemNMR (Structure > Predict 1H/13C-NMR Shifts), for one
    molecule: `smiles`, or `name`, or the molecule selected in ChemDraw (selection_only=true), or the active
    document if it holds exactly one molecule.
    Returns signals (high ppm first; atoms with the same shift merged): shift_ppm, nH (1H) or n_carbons and
    C/CH/CH2/CH3 type (13C), first-order multiplicity and J (Hz) from ChemNMR's coupling prediction (1H),
    estimate quality (good/medium/rough), atom numbers; plus per-atom detail, and solvent/frequency used
    (ChemDraw's NMR preferences). solvent='CDCl3' or 'DMSO' (1H only): ChemDraw's 1H solvent preference is
    set for this call and restored to its original value before returning (reported in
    preference_temporarily_changed); omit it to use ChemDraw's current setting.
    include_protocol=true adds ChemNMR's increment protocol.
    It runs in a scratch ChemDraw document that is closed unsaved afterwards (a window flashes briefly);
    the user's documents are untouched. To compare with a measured spectrum, read it with mnova-bridge."""
    return await _run(_predict_nmr, nucleus, smiles, name, selection_only, include_protocol, solvent)


@mcp.tool()
async def chemdraw_read_file(path: str, pattern: str = "*.cdx*", include_image: bool = False,
                             include_cdxml: bool = False, max_files: int = 25):
    """Read ChemDraw files from disk, read-only, without opening them in ChemDraw's window and without
    touching the open documents: `path` is a .cdx/.cdxml file, a folder (files matching `pattern`, e.g.
    '*.cdxml' or '**/*.cdx*' for subfolders) or a wildcard path. For each file: every reaction
    (reactants, above/below arrow, products, each with SMILES, formula, MW, exact mass, name; R/R' kept
    apart and without mass), molecules outside reactions, and a SMILES summary. .cdxml is parsed directly;
    .cdx is converted by ChemDraw in a scratch document closed unsaved (or by ChemScript if ChemDraw is
    closed). include_image=true adds a PNG per file (needs ChemDraw open). Nothing is ever saved.
    Only local files inside the user's home folder (or CHEMDRAW_READ_ROOTS) are read; network paths are refused."""
    try:
        data, images = await _call(_read_files, path, pattern, include_cdxml, include_image, max(1, int(max_files)))
    except Exception as e:  # noqa: BLE001
        return _err(e)
    result = {"ok": True, "data": data, "errors": []}
    if not images:
        return result
    return [json.dumps(result, ensure_ascii=False)] + [Image(data=b, format="png") for _n, b in images]


if __name__ == "__main__":
    mcp.run()
