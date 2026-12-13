"""スモークテスト: テスト専用の Excel を起動してコアを検証する。

使い方: uv run python smoke_test.py <作業フォルダ>
ユーザーの Excel には触れない(DispatchEx で別プロセス)。終了時に必ず Quit する。
"""
from __future__ import annotations

import gc
import json
import subprocess
import sys
import time
from pathlib import Path

import win32com.client
import win32process

import vbe_core

SAMPLE = '''Option Explicit

Public Function AddTwo(ByVal a As Long, ByVal b As Long) As Long
    \' 日本語コメントの読み取り確認
    AddTwo = a + b
End Function
'''


def main(workdir: str) -> int:
    path = Path(workdir) / "smoke.xlsm"
    path.parent.mkdir(parents=True, exist_ok=True)
    path.unlink(missing_ok=True)

    app = win32com.client.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]  # 自分が起動した Excel の PID
    ok = True
    try:
        wb = app.Workbooks.Add()
        comp = wb.VBProject.VBComponents.Add(1)  # StdModule
        comp.Name = "modSample"
        comp.CodeModule.AddFromString(SAMPLE)
        wb.SaveAs(str(path), 52)  # xlOpenXMLWorkbookMacroEnabled

        def show(title, obj):
            print(f"## {title}\n{json.dumps(obj, ensure_ascii=False, indent=2)}\n")

        projects = vbe_core.list_projects(app)
        show("list_projects", projects)

        mods = vbe_core.list_modules(app, "smoke.xlsm")
        show("list_modules", mods)

        r = vbe_core.read_module(app, "smoke.xlsm", "modSample")
        show("read_module(全体)", r)
        ok &= "AddTwo" in r["code"] and "日本語コメント" in r["code"]

        r2 = vbe_core.read_module(app, "smoke.xlsm", "modSample", start_line=3, line_count=2)
        show("read_module(3行目から2行)", r2)
        ok &= r2["start_line"] == 3 and r2["end_line"] == 4

        try:
            vbe_core.read_module(app, "smoke.xlsm", "NoSuchModule")
            ok = False
        except ValueError as e:
            print(f"## 存在しないモジュール -> ValueError OK: {e}\n")

        try:
            vbe_core.list_modules(app, "nothing.xlsm")
            ok = False
        except ValueError as e:
            print(f"## 存在しないブック -> ValueError OK: {e}\n")

        wb.Close(SaveChanges=False)
    finally:
        # COM 参照を先に手放さないと Excel プロセスが残ることがある
        wb = comp = None
        gc.collect()
        app.Quit()
        app = None
        gc.collect()
        # それでも残る場合に備え、自分が起動した PID だけを終了する
        if pid:
            time.sleep(3)
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)

    print("RESULT:", "PASS" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
