"""server.py を stdio で起動し、公開ツール一覧だけ確認する(ツールは呼ばない)。

mcp v2 の高レベル Client を使う。
"""
import asyncio
import os
import sys

from mcp import Client, StdioServerParameters


async def main() -> None:
    # サーバーには既定で環境変数が引き継がれないので、VBE_* だけ明示的に渡す
    # (例: VBE_MODE=readonly を付けて実行すると、読み取り系だけが見える)。
    env = {k: v for k, v in os.environ.items() if k.startswith("VBE_")}
    print(f"VBE_MODE = {env.get('VBE_MODE', '(未設定: 既定の confirm)')}")
    server = StdioServerParameters(command=sys.executable, args=["server.py"], env=env or None)
    async with Client(server) as client:
        result = await client.list_tools()
        for t in result.tools:
            ann = t.annotations
            ro = ann.read_only_hint if ann else None
            print(f"- {t.name} (read_only={ro}): {t.description.splitlines()[0]}")
            print(f"    params: {list(t.input_schema.get('properties', {}).keys())}")


asyncio.run(main())
