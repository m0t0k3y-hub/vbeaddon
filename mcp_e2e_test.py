"""MCP 経由のエンドツーエンド確認(v2)。

テスト専用 Excel(DispatchEx)を起動してサンプルブックを開き、MCP サーバー経由で
ツールを複数回呼んで、ワーカースレッド上でも COM が動くことを確認する。
サーバーは GetActiveObject で接続するため、別の Excel を拾う場合もある。
その場合は「ブックが見つからない」エラーになるが、それでも COM 経由の経路は検証できる。

使い方: uv run python mcp_e2e_test.py <作業フォルダ>
"""
from __future__ import annotations

import asyncio
import gc
import subprocess
import sys
import time
from pathlib import Path

import win32com.client
import win32process
from mcp import Client, StdioServerParameters

SAMPLE = "Public Function AddTwo(ByVal a As Long, ByVal b As Long) As Long\r\n    AddTwo = a + b\r\nEnd Function\r\n"


async def run_calls() -> dict:
    out = {"calls": 0, "ok": 0, "tool_errors": 0, "texts": []}
    server = StdioServerParameters(command=sys.executable, args=["server.py"])
    async with Client(server) as client:
        # 同じ呼び出しを複数回 = 別のワーカースレッドに載る可能性がある
        for _ in range(4):
            for name, args in [
                ("list_projects", {}),
                ("list_modules", {"workbook": "smoke_e2e.xlsm"}),
                ("read_module", {"workbook": "smoke_e2e.xlsm", "module": "modE2E"}),
            ]:
                r = await client.call_tool(name, args)
                out["calls"] += 1
                text = "".join(c.text for c in r.content if hasattr(c, "text"))
                if r.is_error:
                    out["tool_errors"] += 1
                else:
                    out["ok"] += 1
                out["texts"].append((name, r.is_error, text))
    return out


def main(workdir: str) -> int:
    path = Path(workdir) / "smoke_e2e.xlsm"
    path.parent.mkdir(parents=True, exist_ok=True)
    path.unlink(missing_ok=True)

    app = win32com.client.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    wb = comp = None
    try:
        wb = app.Workbooks.Add()
        comp = wb.VBProject.VBComponents.Add(1)
        comp.Name = "modE2E"
        comp.CodeModule.AddFromString(SAMPLE)
        wb.SaveAs(str(path), 52)

        result = asyncio.run(run_calls())

        hit_isolated = any(
            n == "read_module" and not err and "AddTwo" in t for n, err, t in result["texts"]
        )
        print(f"calls={result['calls']} ok={result['ok']} tool_errors={result['tool_errors']}")
        print("接続先: テスト用 Excel" if hit_isolated else "接続先: 既存の Excel(中身は表示しない)")
        # 例外でクラッシュしていないか(COM スレッドエラー等)を確認
        crashed = [
            n for n, err, t in result["texts"]
            if err and ("CoInitialize" in t or "marshal" in t.lower() or "apartment" in t.lower())
        ]
        print("COM スレッド起因のエラー:", crashed or "なし")
        ok = not crashed and result["calls"] == 12 and (
            result["ok"] == 12 if hit_isolated else result["ok"] >= 4  # list_projects は成功するはず
        )
        print("RESULT:", "PASS" if ok else "FAIL")
        return 0 if ok else 1
    finally:
        try:
            wb.Close(SaveChanges=False)
        except Exception:
            pass
        wb = comp = None
        gc.collect()
        try:
            app.Quit()
        except Exception:
            pass
        app = None
        gc.collect()
        time.sleep(3)
        subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
