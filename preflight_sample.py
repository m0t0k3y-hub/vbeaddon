"""サンプルブックのコピーに対して preflight を実行する(原本は変更しない)。

安全策:
  - 原本をコピーしたものだけを開く
  - 別プロセスの Excel(DispatchEx)。イベント無効(Workbook_Open 等を走らせない)
  - 読み取り専用で開く。自分が起動した PID だけを後始末する

使い方: uv run python preflight_sample.py <原本パス> <作業フォルダ>
"""
from __future__ import annotations

import gc
import json
import shutil
import subprocess
import sys
import time
from pathlib import Path

import win32com.client
import win32process

import preflight


def main(src: str, workdir: str) -> int:
    work = Path(workdir)
    work.mkdir(parents=True, exist_ok=True)
    copy = work / "sample_copy.xlsm"
    shutil.copy2(src, copy)

    app = win32com.client.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False  # Workbook_Open 等のイベントマクロを走らせない
    pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    wb = None
    try:
        wb = app.Workbooks.Open(str(copy), UpdateLinks=0, ReadOnly=True)
        report = preflight.preflight(app, copy.name)
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        wb = None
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
    sys.exit(main(sys.argv[1], sys.argv[2]))
