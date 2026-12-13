"""テスト用ユーティリティ: ユーザーの Excel に触れない別プロセスの Excel。"""
from __future__ import annotations

import gc
import subprocess
import time
from contextlib import contextmanager

import win32com.client
import win32process


@contextmanager
def isolated_excel():
    """DispatchEx で別プロセスの Excel を起動する。終了時は自分が起動した PID だけを終了する。

    イベントは無効(Workbook_Open 等を走らせない)、非表示、警告ダイアログなし。
    """
    app = win32com.client.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    try:
        yield app
    finally:
        try:
            for wb in list(app.Workbooks):
                try:
                    wb.Close(SaveChanges=False)
                except Exception:
                    pass
        except Exception:
            pass
        gc.collect()
        try:
            app.Quit()
        except Exception:
            pass
        app = None
        gc.collect()
        time.sleep(3)
        subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)


_IMAGES = {"excel": "EXCEL.EXE", "word": "WINWORD.EXE", "powerpoint": "POWERPNT.EXE", "access": "MSACCESS.EXE"}


def _pids(image: str) -> set[int]:
    out = subprocess.run(["tasklist", "/FI", f"IMAGENAME eq {image}", "/FO", "CSV", "/NH"],
                         capture_output=True, text=True, encoding="cp932", errors="replace").stdout
    res: set[int] = set()
    for line in out.splitlines():
        parts = [p.strip('"') for p in line.split('","')]
        if len(parts) > 1 and parts[0].strip('"').upper() == image.upper():
            res.add(int(parts[1]))
    return res


@contextmanager
def isolated_app(host: str):
    """Excel 以外も含む、別プロセスのアプリ。自分が起動した PID(起動前後の差分)だけを終了する。

    起動前から動いているプロセス(利用者のもの)には触らない。
    """
    from vbe_core import HOSTS

    image = _IMAGES[host]
    before = _pids(image)
    app = win32com.client.DispatchEx(HOSTS[host]["progid"])
    time.sleep(2)
    mine = _pids(image) - before
    if not mine:
        # PowerPoint などは単一インスタンスで、利用者が起動中だとそのプロセスに接続してしまう。
        # 利用者の作業に触れないよう、何もせず中止する(自分のプロセスを特定できないと後始末もできない)。
        app = None
        raise RuntimeError(
            f"{host}: テスト用の新しいプロセスを起動できませんでした(既存の {image} に接続した可能性)。"
            f"利用者の {host} を巻き込まないよう中止します。{host} をすべて閉じてから再実行してください。")
    try:
        app.Visible = False
    except Exception:
        pass
    try:
        app.DisplayAlerts = False if host != "access" else app.DisplayAlerts
    except Exception:
        pass
    try:
        yield app
    finally:
        # Access は、変更済みモジュールの「保存しますか?」ダイアログで Quit が固まることがある。
        # テスト用の使い捨てなので、Access は終了要求を出さず PID 終了だけにする。
        if host != "access":
            try:
                app.Quit()
            except Exception:
                pass
        app = None
        gc.collect()
        time.sleep(3)
        for pid in mine | (_pids(image) - before):  # 起動中に増えた子プロセスも含む(利用者のものは before にある)
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)


class Checker:
    def __init__(self):
        self.failures: list[str] = []

    def check(self, name: str, cond: bool, detail: str = "") -> bool:
        print(("PASS " if cond else "FAIL ") + name + (f"  [{detail}]" if (detail and not cond) else ""))
        if not cond:
            self.failures.append(name)
        return bool(cond)

    def raises(self, name: str, exc_type, fn, contains: str | None = None) -> bool:
        try:
            fn()
        except exc_type as e:
            ok = contains is None or contains in str(e)
            return self.check(name, ok, f"メッセージ不一致: {e}")
        except Exception as e:  # 型が違う
            return self.check(name, False, f"想定外の例外 {type(e).__name__}: {e}")
        return self.check(name, False, "例外が発生しなかった")

    def finish(self) -> int:
        print("\nRESULT:", "PASS" if not self.failures else f"FAIL {self.failures}")
        return 1 if self.failures else 0
