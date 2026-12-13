"""Excel/VBE のモーダルダイアログの検出・読み取り・安全な解除(Windows 専用)。

コンパイルエラー、実行時エラー、MsgBox などは COM 呼び出しをその場でブロックする。
別スレッドで「呼び出し開始後に現れた」ダイアログだけを監視し、内容を読み取って閉じる。

安全方針(閉じるボタンの選び方):
  1. エラーダイアログ(実行時エラー等): 「終了(End)」を押す。「デバッグ」は押さない
     (VBE が中断モードに入り、利用者の作業を妨げるため)。
  2. それ以外: 「キャンセル / いいえ」があればそれを押す(マクロの確認ダイアログに
     勝手に「はい」と答えて、データを上書き・削除しないため)。
  3. どれも無ければ「OK」、無ければ既定ボタン、無ければ最初のボタン。
呼び出し前から存在していたダイアログ(利用者自身のもの)には触らない。
"""
from __future__ import annotations

import re
import threading
import time
from dataclasses import dataclass, field

import win32con
import win32gui
import win32process

BM_CLICK = 0x00F5
BS_TYPEMASK = 0x0F
BS_DEFPUSHBUTTON = 0x01

# ボタン文字列の分類(英語/日本語。& はアクセラレータ記号なので除去して比較する)
RE_END = re.compile(r"^(end|終了)", re.I)
RE_SAFE = re.compile(r"^(cancel|no|キャンセル|いいえ)", re.I)
RE_OK = re.compile(r"^(ok|はい|yes)$|^ok", re.I)
RE_DEBUG = re.compile(r"^(debug|デバッグ)", re.I)
RE_CONTINUE = re.compile(r"^(continue|続行)", re.I)
RE_ERROR_TEXT = re.compile(r"(run-?time error|compile error|実行時エラー|コンパイル\s*エラー)", re.I)


@dataclass
class Dialog:
    hwnd: int
    title: str
    texts: list[str] = field(default_factory=list)
    buttons: list[tuple[int, str, bool]] = field(default_factory=list)  # (hwnd, text, is_default)

    @property
    def text(self) -> str:
        return "\n".join(t for t in self.texts if t.strip())

    def is_error(self) -> bool:
        return bool(RE_ERROR_TEXT.search(self.text))


def _clean(s: str) -> str:
    return s.replace("&", "").strip()


def _children(hwnd: int) -> list[int]:
    out: list[int] = []
    win32gui.EnumChildWindows(hwnd, lambda h, _: out.append(h), None)
    return out


def _read(hwnd: int) -> Dialog:
    d = Dialog(hwnd=hwnd, title=win32gui.GetWindowText(hwnd))
    for c in _children(hwnd):
        cls = win32gui.GetClassName(c)
        if cls == "Static":
            t = win32gui.GetWindowText(c)
            if t:
                d.texts.append(t)
        elif cls == "Button":
            style = win32gui.GetWindowLong(c, win32con.GWL_STYLE)
            is_def = (style & BS_TYPEMASK) == BS_DEFPUSHBUTTON
            d.buttons.append((c, _clean(win32gui.GetWindowText(c)), is_def))
    return d


def find_dialogs(pid: int, exclude: set[int] | None = None) -> list[Dialog]:
    """pid のプロセスが所有する、表示中のダイアログ(#32770)を返す。"""
    exclude = exclude or set()
    found: list[int] = []

    def cb(h, _):
        try:
            if h in exclude or not win32gui.IsWindowVisible(h):
                return
            if win32gui.GetClassName(h) != "#32770":
                return
            if win32process.GetWindowThreadProcessId(h)[1] != pid:
                return
            found.append(h)
        except Exception:
            pass

    win32gui.EnumWindows(cb, None)
    return [_read(h) for h in found]


def current_hwnds(pid: int) -> set[int]:
    return {d.hwnd for d in find_dialogs(pid)}


def choose_button(d: Dialog):
    """安全方針に従って押すボタンを返す。(hwnd, text, 理由) / ボタンが無ければ None。"""
    if not d.buttons:
        return None
    if d.is_error():
        for h, t, _ in d.buttons:
            if RE_END.match(t):
                return h, t, "エラーダイアログ: 終了を選択"
    for h, t, _ in d.buttons:
        if RE_SAFE.match(t):
            return h, t, "安全側(キャンセル/いいえ)を選択"
    for h, t, _ in d.buttons:
        if RE_OK.match(t) and not RE_DEBUG.match(t):
            return h, t, "OK を選択"
    for h, t, is_def in d.buttons:
        if is_def and not RE_DEBUG.match(t):
            return h, t, "既定ボタンを選択"
    for h, t, _ in d.buttons:
        if not RE_DEBUG.match(t):
            return h, t, "最初のボタンを選択"
    return None


def dismiss(d: Dialog) -> dict:
    """ダイアログの内容を記録して閉じる。"""
    rec = {
        "title": d.title,
        "text": d.text,
        "buttons": [t for _, t, _ in d.buttons],
        "is_error": d.is_error(),
        "clicked": None,
        "reason": None,
    }
    ch = choose_button(d)
    if ch is None:
        # ボタンが無い/デバッグしか無い場合は ESC 相当(WM_CLOSE)で閉じる
        win32gui.PostMessage(d.hwnd, win32con.WM_CLOSE, 0, 0)
        rec["clicked"], rec["reason"] = "(ウィンドウを閉じた)", "押せる安全なボタンが無いため WM_CLOSE"
    else:
        h, t, why = ch
        win32gui.PostMessage(h, BM_CLICK, 0, 0)
        rec["clicked"], rec["reason"] = t, why
    return rec


class Watcher:
    """win32gui だけを使う監視スレッド(COM は触らない)。

    delay 秒以上開きっぱなしのダイアログを閉じる安全網。delay=0 なら即座に閉じる。
    exclude は触らないダイアログ(呼び出し前から存在したもの)。
    """

    def __init__(self, pid: int, delay: float = 0.0, exclude: set[int] | None = None, poll: float = 0.2):
        self.pid, self.delay, self.poll = pid, delay, poll
        self.exclude = set(exclude or ())
        self.handled: list[dict] = []
        self._first: dict[int, float] = {}
        self._stop = threading.Event()
        self._t = threading.Thread(target=self._run, daemon=True, name="vbe-dialog-watcher")
        self._t.start()

    def _run(self):
        while not self._stop.wait(self.poll):
            try:
                now = time.time()
                for d in find_dialogs(self.pid, exclude=self.exclude):
                    t0 = self._first.setdefault(d.hwnd, now)
                    if now - t0 >= self.delay:
                        self.handled.append(dismiss(d))
                        self.exclude.add(d.hwnd)
            except Exception:
                pass

    def stop(self) -> list[dict]:
        self._stop.set()
        self._t.join(1.0)
        return self.handled


def run_watched(fn, pid: int, timeout: float, poll: float = 0.15) -> dict:
    """fn() を別スレッド(COM 初期化済み)で実行し、その間に現れたダイアログを処理する。

    戻り値: {"completed": bool, "value": ..., "error": 例外 or None, "dialogs": [記録...], "elapsed": 秒}
    timeout を超えても fn は止められない(スレッドは放置される。マクロ側が終わるまで Excel は忙しいまま)。
    """
    import pythoncom

    box: dict = {"value": None, "error": None}
    done = threading.Event()

    def worker():
        pythoncom.CoInitialize()
        try:
            box["value"] = fn()
        except BaseException as e:  # noqa: BLE001  呼び出し元へ渡す
            box["error"] = e
        finally:
            pythoncom.CoUninitialize()
            done.set()

    baseline = current_hwnds(pid)  # 呼び出し前から出ているもの(利用者のダイアログ)には触らない
    t = threading.Thread(target=worker, daemon=True, name="vbe-watched-call")
    t0 = time.time()
    t.start()

    handled: list[dict] = []
    tries: dict[int, int] = {}
    while not done.wait(poll):
        for d in find_dialogs(pid, exclude=baseline):
            n = tries.get(d.hwnd, 0)
            if n == 0:
                handled.append(dismiss(d))
            elif n % 20 == 0 and n <= 60:  # 約 3 秒ごとに再試行(閉じなかった場合)
                dismiss(d)
            tries[d.hwnd] = n + 1
        if time.time() - t0 > timeout:
            return {"completed": False, "value": None, "error": None, "dialogs": handled,
                    "elapsed": round(time.time() - t0, 2)}
    # 完了直後に出ていたダイアログがあれば取りこぼさない
    return {"completed": True, "value": box["value"], "error": box["error"], "dialogs": handled,
            "elapsed": round(time.time() - t0, 2)}
