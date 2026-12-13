"""Phase 3 のテスト: 参照設定・コンパイル・マクロ実行(別プロセスの Excel を使う)。

run_macro はスレッド間の COM マーシャリングを使うため、未保存ブック(Book1)でも検証する。
最後に無限ループのタイムアウトを試すため、終了時は PID を直接止める(os._exit)。
"""
from __future__ import annotations

import os
import subprocess
import sys

import win32process

import dialogs
import verify
from testutil import Checker, isolated_excel

GOOD = """Option Explicit
Public Function AddTwo(ByVal a As Long, ByVal b As Long) As Long
    AddTwo = a + b
End Function
Public Function 足し算(ByVal a As Long, ByVal b As Long) As Long
    足し算 = a + b
End Function
Public Function Greet(ByVal n As String) As String
    Greet = "Hello, " & n
End Function
Public Function Arr() As Variant
    Arr = Array(1, "two", 3.5)
End Function
Public Function Today() As Variant
    Today = DateSerial(2026, 12, 13)
End Function
Public Function NothingFn() As Variant
    NothingFn = Empty
End Function
Public Sub DivZero()
    Dim x As Long
    x = 1 / 0
End Sub
Public Sub ShowMsg()
    MsgBox "hello", vbOKCancel
End Sub
Public Function AskYesNo() As String
    If MsgBox("delete?", vbYesNo) = vbYes Then
        AskYesNo = "YES"
    Else
        AskYesNo = "NO"
    End If
End Function
Public Sub SpinForever()
    Do
        DoEvents
    Loop
End Sub
"""
BAD_UNDEF = "Option Explicit\r\nPublic Sub Broken()\r\n    Dim x As Long\r\n    x = UndefinedThing + 1\r\nEnd Sub\r\n"
BAD_SYNTAX = "Option Explicit\r\nPublic Sub Broken2()\r\n    If True Then\r\nEnd Sub\r\n"


def set_code(vbp, name, code):
    try:
        comp = vbp.VBComponents(name)
    except Exception:
        comp = vbp.VBComponents.Add(1)
        comp.Name = name
    cm = comp.CodeModule
    if cm.CountOfLines:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.InsertLines(1, code.replace("\r\n", "\n").replace("\n", "\r\n"))
    return comp


def main() -> int:
    c = Checker()
    with isolated_excel() as app:
        pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
        wb = app.Workbooks.Add()  # 未保存(Book1)のまま
        vbp = wb.VBProject
        name = wb.Name
        set_code(vbp, "modOk", GOOD)
        vbe = app.VBE

        # ---- 参照設定
        refs = verify.get_references(app, name)
        c.check("get_references: 1 件以上", refs["count"] >= 1, str(refs["count"]))
        c.check("get_references: 欠落なし", refs["broken"] == [], str(refs["broken"]))
        c.check("get_references: VBA が含まれる", any(r["name"] == "VBA" for r in refs["references"]))

        # ---- コンパイル(成功)
        vis0 = bool(vbe.MainWindow.Visible)
        r = verify.compile_project(app, name)
        c.check("compile: 正常コードは ok", r["status"] == "ok", str(r))
        r = verify.compile_project(app, name)
        c.check("compile: 2 回目は up_to_date", r["status"] == "up_to_date", str(r))

        # コード編集後は再コンパイルされる
        vbp.VBComponents("modOk").CodeModule.InsertLines(vbp.VBComponents("modOk").CodeModule.CountOfLines + 1, "' edit")
        r = verify.compile_project(app, name)
        c.check("compile: 編集後は再び ok", r["status"] == "ok", str(r))

        # ---- コンパイルエラー(未定義変数)
        set_code(vbp, "modBad", BAD_UNDEF)
        r = verify.compile_project(app, name)
        e = r.get("error") or {}
        c.check("compile: 未定義変数は error", r["status"] == "error", str(r))
        c.check("compile: エラーのメッセージあり", bool(e.get("message")), str(e))
        c.check("compile: モジュール名 modBad", e.get("module") == "modBad", str(e))
        c.check("compile: 行 4", e.get("line") == 4, str(e))
        c.check("compile: 該当行の内容", "UndefinedThing" in (e.get("source_line") or ""), str(e))
        c.check("compile: ダイアログが残っていない", dialogs.find_dialogs(pid) == [])
        c.check("compile: VBE の表示状態を戻した", bool(vbe.MainWindow.Visible) == vis0,
                f"before={vis0} after={vbe.MainWindow.Visible}")
        # 他のモジュールのコードは変わっていない
        c.check("compile: コードを変更していない",
                vbp.VBComponents("modBad").CodeModule.Lines(4, 1).strip() == "x = UndefinedThing + 1")

        # ---- コンパイルエラー(構文)
        set_code(vbp, "modBad", BAD_SYNTAX)
        r = verify.compile_project(app, name)
        e = r.get("error") or {}
        c.check("compile: 構文エラーは error", r["status"] == "error", str(r))
        c.check("compile: 構文エラーのメッセージ(End If)", "End If" in (e.get("message") or ""), str(e))
        c.check("compile: 構文エラー後もダイアログなし", dialogs.find_dialogs(pid) == [])

        # ---- 直して再コンパイル(行の編集で直す=通常の経路。編集で再コンパイル可能になる)
        set_code(vbp, "modBad", "Option Explicit\r\nPublic Sub Broken2()\r\n    If True Then\r\n    End If\r\nEnd Sub\r\n")
        r = verify.compile_project(app, name)
        c.check("compile: 編集で直したら ok", r["status"] == "ok", str(r))

        # 再びエラー → モジュールごと削除で解消。実機では削除後は「コンパイル済み」扱い(up_to_date)になる。
        # 残りのコードは過去にコンパイルが通っているので ok / up_to_date のどちらでも誤りではない。
        set_code(vbp, "modBad", BAD_UNDEF)
        c.check("compile: 再度エラー", verify.compile_project(app, name)["status"] == "error")
        vbp.VBComponents.Remove(vbp.VBComponents("modBad"))
        r = verify.compile_project(app, name)
        c.check("compile: エラーモジュール削除後は ok か up_to_date", r["status"] in ("ok", "up_to_date"), str(r))

        # ---- マクロ実行(未保存ブック = スレッド間マーシャリング)
        r = verify.run_macro(app, name, "modOk.AddTwo", [2, 3])
        c.check("run: AddTwo(2,3)=5", r["status"] == "ok" and r["result"] == 5, str(r))
        # 日本語のプロシージャ名(このサンプルは 初期設定 / 挿入処理 など日本語名が多い)。以前は名前の検証で拒否していた
        r = verify.run_macro(app, name, "modOk.足し算", [2, 3])
        c.check("run: 日本語のプロシージャ名 modOk.足し算(2,3)=5", r["status"] == "ok" and r["result"] == 5, str(r))
        r = verify.run_macro(app, name, "足し算", [4, 5])
        c.check("run: 日本語のプロシージャ名(モジュール省略)=9", r["status"] == "ok" and r["result"] == 9, str(r))
        r = verify.run_macro(app, name, "Greet", ["世界"])
        c.check("run: モジュール名なしでも実行・日本語", r["status"] == "ok" and r["result"] == "Hello, 世界", str(r))
        r = verify.run_macro(app, name, "modOk.Arr")
        c.check("run: 配列の戻り値", r.get("result") == [1, "two", 3.5], str(r))
        r = verify.run_macro(app, name, "modOk.Today")
        c.check("run: 日付は ISO 文字列", str(r.get("result", "")).startswith("2026-12-13"), str(r))
        r = verify.run_macro(app, name, "modOk.NothingFn")
        c.check("run: Empty は null", r["status"] == "ok" and r["result"] is None, str(r))

        r = verify.run_macro(app, name, "modOk.DivZero")
        e = r.get("error") or {}
        c.check("run: 実行時エラーは error", r["status"] == "error", str(r))
        c.check("run: エラー番号 11", e.get("number") == 11 and e.get("kind") == "runtime", str(e))
        c.check("run: エラー文あり", bool(e.get("message")), str(e))
        c.check("run: エラーダイアログを「終了」で閉じた",
                any((d["clicked"] or "").startswith("終了") for d in r["dialogs"]), str(r["dialogs"]))
        c.check("run: エラー後にダイアログが残らない", dialogs.find_dialogs(pid) == [])
        c.check("run: エラー後も Excel は応答する", app.Name == "Microsoft Excel")
        r2 = verify.run_macro(app, name, "modOk.AddTwo", [1, 1])
        c.check("run: エラー後も次のマクロが実行できる", r2["status"] == "ok" and r2["result"] == 2, str(r2))

        r = verify.run_macro(app, name, "modOk.ShowMsg")
        c.check("run: MsgBox(OK/キャンセル)を閉じて完了", r["status"] == "ok" and len(r["dialogs"]) == 1, str(r))
        c.check("run: キャンセル側を押した", (r["dialogs"][0]["clicked"] or "").startswith("キャンセル"), str(r["dialogs"]))
        r = verify.run_macro(app, name, "modOk.AskYesNo")
        c.check("run: Yes/No は「いいえ」", r["status"] == "ok" and r["result"] == "NO", str(r))

        c.raises("run: 存在しないマクロはエラー", Exception, lambda: _must_not_be_ok(app, name))
        c.raises("run: 不正なマクロ名を拒否(ブック指定の注入)", ValueError,
                 lambda: verify.run_macro(app, name, "A.xlsm'!X"), "macro は")
        c.raises("run: 不正な引数を拒否", ValueError,
                 lambda: verify.run_macro(app, name, "modOk.AddTwo", [{"a": 1}]), "引数")
        c.raises("run: timeout 範囲外を拒否", ValueError,
                 lambda: verify.run_macro(app, name, "modOk.AddTwo", [1, 2], timeout=0), "timeout")

        # ---- 最後: 無限ループ(DoEvents 入り)→ タイムアウト
        r = verify.run_macro(app, name, "modOk.SpinForever", timeout=2)
        c.check("run: 無限ループは timeout", r["status"] == "timeout", str(r))
        c.check("run: timeout の案内に Ctrl+Break", any("Ctrl+Break" in n for n in r["notes"]), str(r["notes"]))
        code = c.finish()
        subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)
        os._exit(code)  # 無限ループが動いたままなので、with の後始末は通らない


def _must_not_be_ok(app, name):
    r = verify.run_macro(app, name, "modOk.NoSuchMacro")
    if r["status"] == "ok":
        return
    raise RuntimeError(f"status={r['status']} error={r.get('error')}")


if __name__ == "__main__":
    sys.exit(main())
