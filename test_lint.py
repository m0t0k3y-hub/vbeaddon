"""lint_sources.py のテスト(Excel 不要)。

使い方: uv run python test_lint.py <作業フォルダ>
"""
from __future__ import annotations

import io
import json
import shutil
import sys
from contextlib import redirect_stdout
from pathlib import Path

import lint_sources as L
from testutil import Checker

C = Checker()
check = C.check


def rules(findings):
    return sorted({f["rule"] for f in findings})


def part_code():
    print("== コード行の検査")
    f = L.lint_code("m", ["Option Explicit", "Sub A()", "    Range(\"A1\").Select", "End Sub"])
    check("Select を info で検出", rules(f) == ["select_activate"] and f[0]["severity"] == "info" and f[0]["line"] == 3, str(f))
    f = L.lint_code("m", ["Option Explicit", "' x.Select は説明のコメント", "s = \"a.Select\"", "Sub A()", "End Sub"])
    check("コメント・文字列中の Select は検出しない", f == [], str(f))
    f = L.lint_code("m", ["Option Explicit", "Selection.Copy", "ws.Activate"])
    check("Selection. と .Activate を検出", [x["line"] for x in f] == [2, 3], str(f))
    f = L.lint_code("m", ["Option Explicit", "On Error Resume Next", "x = 1 ' On Error Resume Next"])
    check("On Error Resume Next(コメント内は除外)", [(x["rule"], x["line"]) for x in f] == [("on_error_resume_next", 2)], str(f))
    f = L.lint_code("m", ["Option Explicit", "On Error GoTo Err_Handler"])
    check("On Error GoTo は指摘しない", f == [], str(f))
    f = L.lint_code("m", ["Option Explicit", "Stop", "Debug.Print \"Stop\"", "    stop  "])
    check("Stop 文の置き忘れ(文字列中は除外)", [(x["rule"], x["line"]) for x in f] == [("stop_statement", 2), ("stop_statement", 4)], str(f))

    f = L.lint_code("m", ["Sub A()", "End Sub"], "modules")
    check("標準モジュールの Option Explicit 欠落", rules(f) == ["no_option_explicit"], str(f))
    f = L.lint_code("m", ["Sub A()", "End Sub"], "documents")
    check("ドキュメントモジュールは対象外", f == [], str(f))
    f = L.lint_code("m", [""], "modules")
    check("空の標準モジュールは対象外", f == [], str(f))

    body = ["Option Explicit", "Sub Big()"] + ["    x = x + 1"] * 205 + ["End Sub"]
    f = L.lint_code("m", body)
    check("長大なプロシージャ", rules(f) == ["long_procedure"] and f[0]["procedure"] == "Big" and f[0]["lines"] == 207, str(f))

    f = L.lint_code("m", ["Option Explicit", "' 絵文字 😀 を含む"])
    check("cp932 で表せない文字は error", rules(f) == ["non_cp932"] and f[0]["severity"] == "error", str(f))

    secret = "Zq9-NotARealPassword-1234"
    f = L.lint_code("m", ["Option Explicit", f'Const PASSWORD As String = "{secret}"',
                          f'cn = "Provider=SQLOLEDB;Server=s;Password={secret};"'])
    check("パスワード直書き候補は error", all(x["severity"] == "error" for x in f) and len(f) >= 2, str(f))
    check("報告に秘密の値そのものが含まれない", secret not in json.dumps(f, ensure_ascii=False))
    # 型宣言つき定数(以前は見逃していた)単独で、行 2 の password_literal として検出されること
    f = L.lint_code("m", ["Option Explicit", f'Public Const DB_PASSWORD As String = "{secret}"'])
    check("Const DB_PASSWORD As String = \"…\" を error で検出",
          [(x["rule"], x["line"], x["severity"]) for x in f] == [("password_literal", 2, "error")], str(f))
    f = L.lint_code("m", ["Option Explicit", "mail = \"taro@example.com\""])
    check("メールアドレスは warn", rules(f) == ["email"] and f[0]["severity"] == "warn", str(f))


def make_tree(root: Path):
    (root / "modules").mkdir(parents=True)
    (root / "documents").mkdir()
    (root / "forms").mkdir()
    (root / "modules" / "Good.bas").write_text(
        'Attribute VB_Name = "Good"\r\nOption Explicit\r\n\r\nPublic Sub A()\r\nEnd Sub\r\n', encoding="utf-8")
    (root / "modules" / "Warn.bas").write_text(
        'Attribute VB_Name = "Warn"\r\nSub A()\r\n    On Error Resume Next\r\nEnd Sub\r\n', encoding="utf-8")
    (root / "documents" / "Sheet1.cls").write_text("Private Sub Worksheet_Change(ByVal T As Range)\r\nEnd Sub\r\n", encoding="utf-8")
    (root / "forms" / "frmX.frm").write_text(
        'VERSION 5.00\r\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmX\r\n   Caption = "x"\r\nEnd\r\n'
        'Attribute VB_Name = "frmX"\r\nAttribute VB_GlobalNameSpace = False\r\nOption Explicit\r\n\r\nPrivate Sub UserForm_Click()\r\nEnd Sub\r\n',
        encoding="utf-8")


def part_folder(work: Path):
    print("== フォルダの検査")
    root = work / "src"
    make_tree(root)
    rep = L.lint_folder(root)
    check("4 モジュール(標準 2・ドキュメント 1・フォーム 1)を検査", rep["modules_checked"] == 4, str(rep["modules_checked"]))
    check("error なし・warn 2(Warn の Option Explicit と Resume Next)",
          rep["counts"] == {"error": 0, "warn": 2, "info": 0}, str(rep["counts"]))
    check("フォームのヘッダ(Begin〜End)はコードとして検査されない",
          not any(f["module"] == "frmX" for f in rep["findings"]), str(rep["findings"]))
    check("終了コード: error 基準なら 0", L.exit_code(rep, "error") == 0)
    check("終了コード: warn 基準なら 1", L.exit_code(rep, "warn") == 1)
    check("終了コード: never なら 0", L.exit_code(rep, "never") == 0)

    # UTF-8 として読めないファイル
    (root / "modules" / "Bad.bas").write_bytes('Attribute VB_Name = "Bad"\r\n\' 日本語\r\n'.encode("cp932"))
    rep = L.lint_folder(root)
    bad = [f for f in rep["findings"] if f["module"] == "Bad"]
    check("cp932 のまま置かれたファイルは invalid_utf8(error)",
          [f["rule"] for f in bad] == ["invalid_utf8"] and rep["counts"]["error"] == 1, str(bad))
    check("終了コード: error があれば 1", L.exit_code(rep, "error") == 1)

    # CLI
    buf = io.StringIO()
    with redirect_stdout(buf):
        rc = L.main([str(root), "--json"])
    out = json.loads(buf.getvalue())
    check("CLI --json: 出力が JSON で、終了コード 1", rc == 1 and out["counts"]["error"] == 1, buf.getvalue()[:200])
    buf = io.StringIO()
    with redirect_stdout(buf):
        rc = L.main([str(root), "--fail-on", "never", "--no-info"])
    check("CLI テキスト出力に error が出る", "[error] invalid_utf8" in buf.getvalue(), buf.getvalue()[:300])
    check("CLI --fail-on never は 0", rc == 0)
    rc = L.main([str(work / "nothing")])
    check("存在しないフォルダは終了コード 2", rc == 2)

    # 空のフォルダ
    empty = work / "empty"
    empty.mkdir()
    rep = L.lint_folder(empty)
    check("空のフォルダは 0 件・指摘なし", rep["modules_checked"] == 0 and rep["findings"] == [])


def main(workdir: str) -> int:
    work = Path(workdir)
    shutil.rmtree(work, ignore_errors=True)
    work.mkdir(parents=True)
    part_code()
    part_folder(work)
    return C.finish()


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
