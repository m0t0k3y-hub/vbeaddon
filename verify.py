"""Phase 3: 検証系(参照設定・コンパイル・マクロ実行)。

実機での測定結果(docs/design.md §Phase 3):
  * コンパイル(Debug ▸ VBAProject のコンパイル, CommandBar Id=578)の Execute は呼び出しが先に戻り、
    エラーダイアログはその後に出る。ダイアログが開いている間も COM は使え、
    ActiveCodePane.GetSelection() でエラー位置が取れる。エラー時は VBE ウィンドウが表示状態になる。
    コンパイル成功後はコマンドが無効(Enabled=False)になり、コード編集で有効に戻る。
  * マクロ実行(Application.Run)はダイアログ(実行時エラー・MsgBox 等)で呼び出しが止まるため、
    別スレッド実行 + ダイアログ監視(dialogs.run_watched)で処理する。
  * 空の無限ループは外から中断できない(Ctrl+Break/Esc のウィンドウメッセージは効かない)。
    タイムアウトを超えたら、利用者に Excel で Ctrl+Break を押してもらう。
"""
from __future__ import annotations

import datetime
import decimal
import re
import time

import pythoncom
import pywintypes
import win32com.client

import dialogs
import vbe_core

REF_TYPES = {0: "TypeLib", 1: "Project"}
COMPILE_CMD_ID = 578  # Debug ▸ VBAProject のコンパイル
# VBA の識別子は日本語などの文字も使える(例: 初期設定)。\w は Unicode の文字・数字・_ のみで、
# 引用符・空白・! などは通さない(マクロ名は 'ファイル'!名前 に埋め込むため、許す文字は最小限にする)。
MACRO_NAME_RE = re.compile(r"^[^\W\d]\w*(\.[^\W\d]\w*)?$")
MAX_ARGS = 30
MAX_RESULT_ITEMS = 2000
MAX_STR = 20000

RE_RUNTIME = re.compile(r"(?:実行時エラー|run-?time error)\s*['‘’]?(-?\d+)['‘’]?\s*[:：]?\s*(.*)", re.I | re.S)
RE_COMPILE = re.compile(r"(?:コンパイル\s*エラー|compile error)\s*[:：]?\s*(.*)", re.I | re.S)


def _pid(app) -> int:
    return vbe_core.host_pid(app)


def _macro_full_name(app, wb, macro: str) -> str:
    """Application.Run に渡す名前。ホストごとに文書の指定方法が違う。

    Excel / PowerPoint: 'ファイル名'!Module.Proc / Word: プロジェクト名.Module.Proc /
    Access: Module.Proc(または Proc)。
    """
    host = vbe_core.host_of(app)
    if host == "word":
        # 実測: Word は 'Module.Proc' / 'Proc' が通る。'Project.Module.Proc'・'ファイル名!…' は
        # 例外になる。文書の指定はできず、開いている文書・テンプレートから名前で探される。
        return macro
    if host == "access":
        # 実測: Access の Run は 'Module.Proc' を受け付けず(プロシージャが見つかりません)、
        # 公開プロシージャ名だけで探す。モジュール修飾は取り除く(呼び出し側で注記する)。
        return macro.split(".")[-1]
    return "'" + wb.Name.replace("'", "''") + "'!" + macro  # excel / powerpoint


# ---------------------------------------------------------------- 参照設定

def get_references(app, workbook: str) -> dict:
    """参照設定の一覧(読み取り専用)。"""
    wb = vbe_core._find_workbook(app, workbook)
    vbp = vbe_core._vbproject_of(wb)
    refs = []
    for r in vbp.References:
        item = {
            "name": r.Name, "description": None, "guid": None, "version": None,
            "builtin": bool(r.BuiltIn), "type": REF_TYPES.get(r.Type, str(r.Type)),
            "broken": False, "full_path": None,
        }
        try:
            item["broken"] = bool(r.IsBroken)
        except Exception:
            item["broken"] = True
        for key, attr in (("description", "Description"), ("guid", "Guid")):
            try:
                item[key] = getattr(r, attr)
            except Exception:
                pass
        try:
            item["version"] = f"{r.Major}.{r.Minor}"
        except Exception:
            pass
        if not item["broken"]:
            try:
                item["full_path"] = r.FullPath
            except Exception:
                pass
        refs.append(item)
    broken = [r["name"] for r in refs if r["broken"]]
    return {
        "workbook": wb.Name, "count": len(refs), "references": refs, "broken": broken,
        "notes": (["参照設定が欠落しています。コンパイルや実行は失敗する可能性があります。"] if broken else []),
    }


# ---------------------------------------------------------------- コンパイル

def _find_compile_control(vbe):
    for top in vbe.CommandBars.ActiveMenuBar.Controls:
        try:
            for c in top.Controls:
                if c.Id == COMPILE_CMD_ID:
                    return c
        except Exception:
            continue
    return None


def _error_position(vbe) -> dict | None:
    """コンパイルエラー直後に選択されている範囲(=エラー位置)を返す。"""
    try:
        pane = vbe.ActiveCodePane
        if pane is None:
            return None
        sl, sc, el, ec = pane.GetSelection()
        cm = pane.CodeModule
        src = None
        if 1 <= sl <= cm.CountOfLines:
            src = cm.Lines(sl, 1)
        return {"module": cm.Parent.Name, "line": sl, "column": sc,
                "end_line": el, "end_column": ec, "source_line": src}
    except Exception:
        return None


RPC_E_CALL_REJECTED = -2147418111  # 0x80010001
RPC_E_SERVERCALL_RETRYLATER = -2147417846  # 0x8001010A


def _compile_done(ctrl) -> bool:
    """コンパイルコマンドが無効になっていれば成功。拒否(ホストが忙しい)なら未完了として扱う。"""
    try:
        return not ctrl.Enabled
    except pywintypes.com_error as e:
        if e.hresult in (RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER):
            return False
        raise


def _parse_compile_text(text: str) -> str:
    m = RE_COMPILE.search(text)
    return (m.group(1) if m else text).strip()


def compile_project(app, workbook: str, timeout: float = 20.0) -> dict:
    """指定ブックの VBA プロジェクトをコンパイルし、最初のエラーを返す。

    コード・ブックは変更しない。VBE の表示状態(ウィンドウ・アクティブプロジェクト)は元へ戻す。
    エラー位置の選択範囲(カーソル)は、エラー箇所に残る。
    """
    wb = vbe_core._find_workbook(app, workbook)
    vbp = vbe_core._vbproject_of(wb)
    vbe = app.VBE
    pid = _pid(app)

    ctrl = _find_compile_control(vbe)
    if ctrl is None:
        raise RuntimeError("コンパイルのコマンド(デバッグ ▸ VBAProject のコンパイル)が見つかりませんでした。")

    prev_visible = None
    prev_project = None
    try:
        prev_visible = bool(vbe.MainWindow.Visible)
    except Exception:
        pass
    try:
        prev_project = vbe.ActiveVBProject
    except Exception:
        pass

    notes: list[str] = []
    baseline = dialogs.current_hwnds(pid)
    # 安全網: Execute 自体が止まった場合に備え、十分長く放置されたダイアログだけ別スレッドが閉じる
    watcher = dialogs.Watcher(pid, delay=timeout + 3.0, exclude=baseline)
    result: dict = {"workbook": wb.Name}
    try:
        vbe.ActiveVBProject = vbp  # コンパイル対象は「アクティブなプロジェクト」
        if not ctrl.Enabled:
            result.update(status="up_to_date", notes=[
                "コンパイル済みの状態のため再コンパイルは行いませんでした"
                "(コードを編集すると再度コンパイルできます。実行の中断中はコンパイルできません)。"])
            return result

        ctrl.Execute()
        t0 = time.time()
        found = None
        while time.time() - t0 < timeout:
            new = dialogs.find_dialogs(pid, exclude=baseline)
            if new:
                found = new[0]
                break
            try:
                if not ctrl.Enabled:  # 成功: コマンドが無効になる
                    break
            except pywintypes.com_error as e:
                # 実測: PowerPoint は、コンパイルエラーのダイアログが開いている間 COM 呼び出しを拒否する
                # (RPC_E_CALL_REJECTED 0x80010001)。まだ忙しい(=ダイアログが出る途中)とみなして続ける。
                if e.hresult not in (RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER):
                    raise
            time.sleep(0.1)

        if found is not None:
            # 他ホストは、ダイアログを開いたまま位置を読める。PowerPoint は COM を拒否するので、
            # 読めなければダイアログを閉じてから読む(選択範囲はエラー位置に残る)。
            pos = _error_position(vbe)
            rec = dialogs.dismiss(found)
            if pos is None:
                for _ in range(10):
                    time.sleep(0.2)
                    pos = _error_position(vbe)
                    if pos is not None:
                        break
            message = _parse_compile_text(found.text)
            result.update(status="error", error={
                "message": message, "dialog_title": found.title,
                "module": pos and pos["module"], "line": pos and pos["line"],
                "column": pos and pos["column"], "end_column": pos and pos["end_column"],
                "source_line": pos and pos["source_line"],
            })
            notes.append("コンパイルは最初のエラーで止まります。直したら再実行してください。")
            notes.append(f"エラーダイアログは自動で閉じました(押したボタン: {rec['clicked']})。")
            if pos is None:
                notes.append("エラー位置を取得できませんでした(メッセージのみ)。")
        elif _compile_done(ctrl):
            result["status"] = "ok"
        else:
            result["status"] = "timeout"
            notes.append(f"{timeout:g} 秒以内に完了を確認できませんでした。Excel/VBE の画面を確認してください。")
        result["notes"] = notes
        return result
    finally:
        watcher.stop()
        try:
            if prev_project is not None:
                vbe.ActiveVBProject = prev_project
        except Exception:
            pass
        try:
            if prev_visible is not None and bool(vbe.MainWindow.Visible) != prev_visible:
                vbe.MainWindow.Visible = prev_visible
        except Exception:
            pass


# ---------------------------------------------------------------- マクロ実行

def _to_jsonable(v, _depth=0, _count=None):
    """VBA の戻り値を JSON にできる形へ(上限つき)。"""
    if _count is None:
        _count = [0]
    _count[0] += 1
    if _count[0] > MAX_RESULT_ITEMS or _depth > 8:
        return "…(省略)"
    if v is None or isinstance(v, (bool, int, float)):
        return v
    if isinstance(v, str):
        return v if len(v) <= MAX_STR else v[:MAX_STR] + "…(省略)"
    if isinstance(v, (datetime.datetime, datetime.date, datetime.time)):
        return v.isoformat()
    if isinstance(v, decimal.Decimal):
        return str(v)
    if isinstance(v, (tuple, list)):
        return [_to_jsonable(x, _depth + 1, _count) for x in v]
    return f"<{type(v).__name__}>"  # COM オブジェクト等は中身を出さない


def _check_args(args: list | None) -> list:
    args = list(args or [])
    if len(args) > MAX_ARGS:
        raise ValueError(f"引数は最大 {MAX_ARGS} 個です(指定: {len(args)})")
    for a in args:
        if not (a is None or isinstance(a, (bool, int, float, str))):
            raise ValueError("引数に使えるのは 文字列・数値・真偽値・null のみです")
    return args


def _parse_error_dialog(text: str) -> dict:
    m = RE_RUNTIME.search(text)
    if m:
        return {"kind": "runtime", "number": int(m.group(1)), "message": m.group(2).strip()}
    m = RE_COMPILE.search(text)
    if m:
        return {"kind": "compile", "message": m.group(1).strip()}
    return {"kind": "other", "message": text.strip()}


def run_macro(app, workbook: str, macro: str, args: list | None = None, timeout: float = 30.0) -> dict:
    """マクロ(Sub/Function)を実行して、戻り値・表示されたダイアログ・エラーを返す。

    macro は 'Proc' または 'Module.Proc'。Function の戻り値を返す。ブックは保存しない。
    実行中に出たダイアログは自動で閉じる(エラーは「終了」、確認系は「キャンセル/いいえ」)ので、
    マクロが MsgBox の答えに依存する処理は意図どおりに動かないことがある。
    """
    if not MACRO_NAME_RE.match(macro or ""):
        raise ValueError(f"macro は 'Proc' か 'Module.Proc' の形式で指定してください(指定: {macro!r})")
    args = _check_args(args)
    if timeout <= 0 or timeout > 600:
        raise ValueError("timeout は 0 より大きく 600 秒以下にしてください")

    wb = vbe_core._find_workbook(app, workbook)
    full = _macro_full_name(app, wb, macro)
    pid = _pid(app)
    stream = pythoncom.CoMarshalInterThreadInterfaceInStream(pythoncom.IID_IDispatch, app._oleobj_)

    host = vbe_core.host_of(app)

    def call():
        disp = pythoncom.CoGetInterfaceAndReleaseStream(stream, pythoncom.IID_IDispatch)
        if host == "access":
            # 実測: 遅延バインディングの Run は、引数なしでも DISP_E_BADPARAMCOUNT になる。
            # 型ライブラリ(早期バインディング)なら動く。戻り値は (戻り値, 引数のエコー…) のタプル。
            a = win32com.client.gencache.EnsureDispatch(disp)
            res = a.Run(full, *args)
            return res[0] if isinstance(res, tuple) else res
        a = win32com.client.Dispatch(disp)
        return a.Run(full, *args)

    r = dialogs.run_watched(call, pid, timeout)
    out: dict = {"workbook": wb.Name, "macro": macro, "elapsed_sec": r["elapsed"],
                 "dialogs": r["dialogs"], "notes": []}
    if host == "access" and "." in macro:
        out["notes"].append(f"Access ではモジュール名を指定できないため、プロシージャ名 '{full}' だけで実行しました。")
    err = r["error"]
    if not r["completed"]:
        out["status"] = "timeout"
        out["notes"] += [
            f"{timeout:g} 秒たっても終わりません。マクロはまだ Excel 内で動き続けている可能性があります。",
            "Excel が応答しない場合は、Excel の画面で Ctrl+Break を押して中断してください"
            "(外部からの安全な中断手段はありません)。",
        ]
    elif err is None and not any(d["is_error"] for d in r["dialogs"]):
        out["status"] = "ok"
        out["result"] = _to_jsonable(r["value"])
    else:
        # 実測: Word の Run は、実行時エラーのダイアログを「終了」で閉じると例外を投げずに
        # 戻る(戻り値 None)。例外の有無だけで成否を判断すると、失敗が ok になってしまうので、
        # エラーダイアログが出ていたら失敗として扱う。
        out["status"] = "error"
        err_dialog = next((d for d in r["dialogs"] if d["is_error"]), None)
        if err_dialog:
            out["error"] = _parse_error_dialog(err_dialog["text"])
        else:
            msg = ""
            try:
                if len(err.args) > 2 and err.args[2]:
                    msg = str(err.args[2][2] or "")
                msg = msg or str(err.args[1])
            except Exception:
                msg = repr(err)
            out["error"] = {"kind": "com", "message": msg.strip()}
        out["notes"].append("エラーダイアログは自動で閉じました(「終了」を選択)。デバッグモードには入っていません。")
    if r["dialogs"] and out["status"] != "error":
        out["notes"].append("実行中にダイアログが表示され、自動で閉じました(dialogs を確認してください)。")
    return out
