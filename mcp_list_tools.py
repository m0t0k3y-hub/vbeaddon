"""server.py を stdio で起動し、公開ツール一覧だけ確認する(ツールは呼ばない)。

mcp v2 の高レベル Client を使う。
"""
import asyncio
import sys

from mcp import Client, StdioServerParameters


async def main() -> None:
    server = StdioServerParameters(command=sys.executable, args=["server.py"])
    async with Client(server) as client:
        result = await client.list_tools()
        for t in result.tools:
            ann = t.annotations
            ro = ann.read_only_hint if ann else None
            print(f"- {t.name} (read_only={ro}): {t.description.splitlines()[0]}")
            print(f"    params: {list(t.input_schema.get('properties', {}).keys())}")


asyncio.run(main())
