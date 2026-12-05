"""Small MCP stdio client to exercise chemdraw-bridge: python test_client.py tool '{"arg": 1}' [tool2 '{...}' ...]"""

import asyncio
import json
import sys
import time
from pathlib import Path

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

HERE = Path(__file__).resolve().parent


def _show(c):
    if getattr(c, "type", "") == "image":
        return f"<image {c.mime_type}, {len(c.data)} base64 chars>"
    return getattr(c, "text", str(c))


async def main(calls):
    params = StdioServerParameters(command=sys.executable, args=[str(HERE / "server.py")])
    async with stdio_client(params) as (read, write):
        async with ClientSession(read, write) as session:
            await session.initialize()
            tools = await session.list_tools()
            print("TOOLS:", [t.name for t in tools.tools])
            for name, args in calls:
                t0 = time.perf_counter()
                res = await asyncio.wait_for(session.call_tool(name, args), 90)
                dt = time.perf_counter() - t0
                payload = [_show(c) for c in res.content]
                print(f"\n=== {name} {json.dumps(args)}  ({dt:.2f} s, is_error={res.is_error})")
                print("\n".join(payload)[:3000], flush=True)


if __name__ == "__main__":
    a = sys.argv[1:]
    calls = [(a[i], json.loads(a[i + 1]) if i + 1 < len(a) else {}) for i in range(0, len(a), 2)]
    asyncio.run(main(calls))
