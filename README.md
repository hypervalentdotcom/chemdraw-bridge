# chemdraw-bridge

MCP server (stdio, Python) that lets Claude read and draw in the ChemDraw window open on this PC
(Revvity ChemDraw Professional 26.1). Sister of [mnova-bridge](https://github.com/hypervalentdotcom/mnova-bridge).

- ChemDraw is driven over COM: `GetActiveObject("ChemDraw_x64.Application")` → `ActiveDocument.Objects`
  (or `ActiveDocument.Selection.Objects`), whose `Data(mime)` property reads and writes SMILES, CDXML,
  molfile, CDX and images.
- Chemistry (formula, masses, names, name → structure, CDXML fragment → SMILES) comes from ChemScript
  (`ChemScript.py` + `_ChemScriptForPy314.pyd` in the ChemDraw install folder), loaded in-process.
- All COM/ChemScript work runs on one dedicated thread, one call at a time. Results are `{ok, data, errors}`.

## Files

- `server.py` – the MCP server (SDK `mcp` 2.x, `MCPServer`).
- `test_client.py` – small MCP stdio client: `.venv\Scripts\python.exe test_client.py chemdraw_get_state "{}"`.
- `claude_desktop_config.snippet.json` – the Claude Desktop entry.
- `exports\` – the only folder `chemdraw_export` writes to.
- `examples_esterification.cdxml` – sample reaction scheme (CDXML with R groups) for `chemdraw_draw`.
- Local only, not versioned: `.venv\`, `exports\`, `tmp\`, `backup_*\`, `recovered\`.

## Install

```powershell
py -3.14 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## Claude Desktop

Add the `chemdraw-bridge` entry from `claude_desktop_config.snippet.json` under `mcpServers` in
`%APPDATA%\Claude\claude_desktop_config.json`, then fully quit and restart Claude Desktop.

## Hermes Agent

In `%LOCALAPPDATA%\hermes\config.yaml`, under `mcp_servers:`:

```yaml
  chemdraw-bridge:
    command: C:\Users\YOU\Documents\Connecteurs\chemdraw-bridge\.venv\Scripts\python.exe
    args:
      - C:\Users\YOU\Documents\Connecteurs\chemdraw-bridge\server.py
    env:
      CHEMDRAW_DIR: C:\Program Files\RevvitySignalsSoftware\ChemDrawApplications_x64
    timeout: 120
    connect_timeout: 30
    enabled: true
```

Then `/reload-mcp` (or restart the Hermes gateway).

Python must be 3.14 (or 3.13/3.10/3.9): ChemScript ships a `.pyd` only for those versions.

## Tools

| Tool | What it does |
|---|---|
| `chemdraw_get_state` | ChemDraw version, open documents, active document (path, object count, selected object count, reaction scheme count), reaction or not, SMILES |
| `chemdraw_get_structure(include_cdxml, include_molfile, selection_only)` | ChemDraw's SMILES split into molecules (formula / MW / exact mass / name) **and `reactions[]`: every reaction step on the page separately** (reactants, above/below arrow as structures or text, products, own reaction SMILES) plus `other_molecules`; generic R/X groups get formula only, R and R' kept apart (`CO2 R R'`) |
| `chemdraw_get_image(format, selection_only)` | PNG (or GIF) of the drawing or of the selection |
| `chemdraw_draw(smiles \| name \| cdxml, clear_first)` | Draws a molecule or reaction; added below the existing drawing unless `clear_first` |
| `chemdraw_clear(confirm)` | Empties the active document; needs `confirm=true` |
| `chemdraw_export(filename, overwrite)` | Writes a copy to `exports\` as .cdxml/.cdx/.mol/.smi/.png/.gif/.svg; no overwrite by default |
| `chemdraw_convert(query, kind)` | Name or SMILES → SMILES, formula, MW, exact mass, name; works with ChemDraw closed |
| `chemdraw_reagent_table(...)` | Stoichiometry for one reaction (active document by `reaction_index`, a file `path`, or `reaction_smiles`): eq, mmol, mg, µL (density), mL (concentration), purity, theoretical yield per product; `extra` reagents by name/SMILES; generic R → mmol only, mass refused with a note |
| `chemdraw_predict_nmr(nucleus, smiles \| name \| selection_only, solvent, include_protocol)` | ChemNMR 1H/13C prediction: signals (shift, nH or C/CH/CH2/CH3, first-order multiplicity + J for 1H, quality), per-atom detail |
| `chemdraw_read_file(path, pattern, include_image, include_cdxml, max_files)` | Reads .cdx/.cdxml files or a folder (glob) from disk, read-only: same reaction/molecule info as get_structure, optional PNG per file |

Species labels in `chemdraw_reagent_table`: R1.. reactants, A1.. structures above/below the arrow,
P1.. products, E1.. extra. Example:
`{"reaction_index": 3, "limiting": "R2", "amount_mg": 500, "equivalents": {"R1": 1.2}, "density": {"R1": 0.802},
"purity": {"R2": 99}, "extra": [{"name": "n-butyllithium", "smiles": "[Li]CCCC", "eq": 1.1, "concentration": 2.5}]}`.

CDXML tips for `chemdraw_draw(cdxml=...)`: text run `face="64"` = superscript (H⁺), `face="32"` = subscript,
`face="96"` = formula style; generic groups are nodes with `NodeType="GenericNickname" GenericNickname="R"`.
A `<scheme><step ReactionStepReactants=... ReactionStepProducts=... ReactionStepArrows=.../></scheme>`
makes ChemDraw treat the drawing as a reaction.

## How the new parts work

- **Several reactions**: ChemDraw's page SMILES covers only the first scheme. The bridge parses the CDXML
  `<scheme>/<step>` elements (ids of reactants, products, objects above/below the arrow) and turns each
  `<fragment>` into SMILES by wrapping it alone in a CDXML document read by ChemScript.
- **Selection**: `Document.Selection.Objects` is a normal Objects collection (Data, Formula...).
- **NMR**: ChemDraw has no NMR method in COM or ChemScript, but its menu items are scriptable
  (`MenuBars(1).Menus(..).MenuItems(..).Execute()`, CommandID 370 = Predict ¹H, 371 = Predict ¹³C). The
  bridge puts the molecule in a *scratch document*, selects it, runs the command, reads the result
  window's CDXML (per-atom tag `/CS/CD/assign` with shift range, colour = quality, protocol text with
  couplings), then closes both windows unsaved and re-activates the user's document.
  `solvent` ('CDCl3' or 'DMSO', 1H only) sets `Preferences.NMRHSolvent` (0 = CDCl3, 1 = DMSO) for the call
  and restores the original value in a `finally`; the result reports it. **Other NMRHSolvent values crashed
  ChemDraw 26.1 during testing: never use them.** No remote web service is used.
- **Files**: .cdxml is parsed directly (no ChemDraw needed); .cdx is converted to CDXML by putting its bytes
  into a scratch document (or by ChemScript if ChemDraw is closed). The file is only read; it is never
  opened as a ChemDraw document and never saved. Images come from a scratch document.
- **Scratch documents**: `Documents.Add()`; `Document.Close()` does nothing in ChemDraw 26, so the bridge
  clears `Modified` and posts WM_CLOSE to that document's own window (class `CSWDocument`, exact title).
  Documents that are files on disk are never closed.

## Limits and quirks

- ChemDraw must be open for COM tools; tools act on the active document. Nothing is ever saved over a
  document: `draw`/`clear` change it in memory only, `export` writes copies into `exports\` only.
- COM: `Objects.Data(mime)` is a parameterized property; from Python it is called through
  `_oleobj_.Invoke` (PROPERTYGET / PROPERTYPUT). Each write *appends*.
- Page `Formula` / `MolecularWeight` are for everything in scope together and ignore R groups.
- `Data("chemical/x-name")` returns nothing in ChemDraw 26; names come from ChemScript instead.
- NMR prediction and .cdx reading briefly show a scratch window; the active document's selection may be
  lost when it is re-activated. ChemNMR needs one concrete molecule (no R groups, no reaction).
- If a modal dialog opens in ChemDraw during a call, the call times out (`CHEMDRAW_TIMEOUT`).
- ChemScript prints a banner when loaded; it goes to stderr (the MCP transport diverts fd 1 while serving).

Environment variables: `CHEMDRAW_DIR` (install folder), `CHEMDRAW_PROGID` (default `ChemDraw_x64.Application`),
`CHEMDRAW_EXPORTS`, `CHEMDRAW_TIMEOUT` (seconds, default 60).
`CHEMDRAW_READ_ROOTS`: folders that `chemdraw_read_file` and `chemdraw_reagent_table(path=...)` may read,
separated by `;` (default: your user folder, e.g. `C:\Users\YOU`). Network (UNC `\\server\share`) paths are
always refused, and symlinks/junctions are resolved before the check. `CHEMDRAW_MAX_FILE_MB` (default 20).
