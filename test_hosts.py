"""Phase 4 のテスト: Excel 以外のホスト(別プロセスで起動)。

使い方: uv run python test_hosts.py <host: access|word|powerpoint> <作業フォルダ>

Access は信頼設定なしで VBProject に触れる。Word / PowerPoint は各アプリの
「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」がオンのときだけ検証できる
(オフなら案内メッセージの確認だけ行い、残りは「未検証」と表示して終了する)。
"""
from __future__ import annotations

import json
import shutil
import sys
from pathlib import Path

import dialogs
import edits
import history
import preflight
import syncio
import vbe_core
import verify
from testutil import Checker, isolated_app

CODE = """Option Explicit

Public Function AddTwo(ByVal a As Long, ByVal b As Long) As Long
    AddTwo = a + b
End Function

Public Function Greet(ByVal n As String) As String
    Greet = "Hello, " & n
End Function

Public Sub DivZero()
    Dim x As Long
    x = 1 / 0
End Sub

Public Sub ShowMsg()
    MsgBox "hello", vbOKCancel
End Sub
"""


def make_document(host: str, app, work: Path) -> str:
    """テスト用の文書を作り、host ごとの『ブック名』(workbook 引数)を返す。"""
    if host == "access":
        path = work / "t_access.accdb"
        app.NewCurrentDatabase(str(path))
        return path.name
    if host == "word":
        doc = app.Documents.Add()
        path = work / "t_word.docm"
        doc.SaveAs2(str(path), 13)  # wdFormatXMLDocumentMacroEnabled
        return doc.Name
    if host == "powerpoint":
        pres = app.Presentations.Add(WithWindow=False)
        path = work / "t_ppt.pptm"
        pres.SaveAs(str(path), 25)  # ppSaveAsOpenXMLPresentationMacroEnabled
        return pres.Name
    raise ValueError(host)


def main(host: str, workdir: str) -> int:
    c = Checker()
    work = Path(workdir)
    shutil.rmtree(work, ignore_errors=True)
    work.mkdir(parents=True)

    with isolated_app(host) as app:
        c.check(f"{host}: ホスト判定", vbe_core.host_of(app) == host, vbe_core.host_of(app))
        W = make_document(host, app, work)
        c.check(f"{host}: documents() に出る", W in [d.Name for d in vbe_core.documents(app)])
        projects = vbe_core.list_projects(app)
        c.check(f"{host}: list_projects", len(projects) == 1 and projects[0]["workbook"] == W, str(projects))

        # VBProject に触れるか(Word / PowerPoint は信頼設定が必要)
        doc = vbe_core._find_workbook(app, W)
        try:
            vbp = doc.VBProject
            vbp.VBComponents.Count
        except Exception:
            c.raises(f"{host}: 信頼設定オフでは案内メッセージ", RuntimeError,
                     lambda: vbe_core._vbproject_of(doc), "トラスト センター")
            print(f"SKIP {host}: VBProject へのアクセスが許可されていないため、以降は未検証")
            return c.finish()

        c.raises(f"{host}: 存在しない文書は候補つきで拒否", ValueError,
                 lambda: vbe_core.list_modules(app, "nothing.x"), "開いている")

        cfg = history.HistoryConfig(backend="folder", keep=5)

        # ---- 作成(create_module): 標準モジュール
        r = edits.create_module(app, W, "modT", "standard", CODE, False, cfg)
        c.check(f"{host}: create_module", r["applied"] is True, str(r)[:200])
        mods = {m["name"]: m for m in vbe_core.list_modules(app, W)}
        c.check(f"{host}: list_modules に modT", "modT" in mods and mods["modT"]["type"] == "StdModule", str(mods))
        rd = vbe_core.read_module(app, W, "modT")
        h0 = rd["hash"]
        c.check(f"{host}: read_module の内容が一致", "AddTwo" in rd["code"] and "Option Explicit" in rd["code"])

        # ---- 編集(dry_run → 適用 → 競合拒否 → 復元)
        lines = vbe_core.lines_of(vbe_core.find_component(doc.VBProject, "modT"))
        idx = next(i for i, l in enumerate(lines, 1) if l.strip() == "AddTwo = a + b")
        r = edits.replace_lines(app, W, "modT", idx, idx, "    AddTwo = a + b + 0", h0, True, cfg)
        c.check(f"{host}: replace_lines dry_run", r["applied"] is False and "+    AddTwo = a + b + 0" in r["diff"])
        r = edits.replace_lines(app, W, "modT", idx, idx, "    AddTwo = a + b + 0", h0, False, cfg)
        c.check(f"{host}: replace_lines 適用", r["applied"] is True and r["snapshot"], str(r)[:200])
        sid = r["snapshot"]["id"]
        c.raises(f"{host}: 古い base_hash を拒否", ValueError,
                 lambda: edits.replace_lines(app, W, "modT", idx, idx, "X", h0, False, cfg), "読み直して")
        res = history.restore(doc, sid, cfg, None)
        c.check(f"{host}: restore verified", res["verified"] is True, str(res)[:200])
        c.check(f"{host}: 復元後のハッシュが元と一致", vbe_core.read_module(app, W, "modT")["hash"] == h0)

        # ---- コンパイル
        r = verify.compile_project(app, W)
        c.check(f"{host}: compile ok", r["status"] == "ok", str(r))
        h = vbe_core.read_module(app, W, "modT")["hash"]
        n = vbe_core.read_module(app, W, "modT")["total_lines"]
        edits.insert_lines(app, W, "modT", n + 1, "Public Sub Broken()\n    q = 1\nEnd Sub", h, False, cfg)
        r = verify.compile_project(app, W)
        e = r.get("error") or {}
        c.check(f"{host}: compile error を検出", r["status"] == "error" and e.get("module") == "modT", str(r))
        c.check(f"{host}: エラー行の内容", "q = 1" in (e.get("source_line") or ""), str(e))
        c.check(f"{host}: ダイアログが残っていない", dialogs.find_dialogs(vbe_core.host_pid(app)) == [])
        res = history.restore(doc, edits_last_snapshot(doc, cfg), cfg, None)
        c.check(f"{host}: 壊したコードを復元", res["verified"] is True)

        # ---- マクロ実行
        r = verify.run_macro(app, W, "AddTwo", [2, 3])
        c.check(f"{host}: run_macro(Proc 名のみ) = 5", r["status"] == "ok" and r["result"] == 5, str(r))
        r = verify.run_macro(app, W, "modT.AddTwo", [4, 5])
        c.check(f"{host}: run_macro(Module.Proc) = 9", r["status"] == "ok" and r["result"] == 9, str(r))
        r = verify.run_macro(app, W, "modT.Greet", ["世界"])
        c.check(f"{host}: 日本語の引数と戻り値", r["status"] == "ok" and r["result"] == "Hello, 世界", str(r))
        r = verify.run_macro(app, W, "modT.DivZero")
        c.check(f"{host}: 実行時エラー 11", r["status"] == "error" and r["error"].get("number") == 11, str(r))
        c.check(f"{host}: エラー後ダイアログなし", dialogs.find_dialogs(vbe_core.host_pid(app)) == [])
        r = verify.run_macro(app, W, "modT.ShowMsg")
        c.check(f"{host}: MsgBox を閉じて完了", r["status"] == "ok" and len(r["dialogs"]) == 1, str(r))

        # ---- フォルダ同期
        folder = work / "src" / "t"
        r = syncio.export_project(doc, folder, None, False)
        c.check(f"{host}: export_project", any(w["module"] == "modT" for w in r["written"]), str(r)[:200])
        st = syncio.sync_status(doc, folder, None)
        c.check(f"{host}: export 直後は全件 clean", set(st["summary"]) == {"clean"}, str(st["summary"]))
        f = folder / "modules" / "modT.bas"
        f.write_text(f.read_text(encoding="utf-8").replace("Hello, ", "Hi, "), encoding="utf-8")
        r = syncio.import_modules(doc, folder, cfg, None, False, False)
        c.check(f"{host}: import_modules 適用", r["results"][0]["action"] == "replaced_code", str(r)[:300])
        r = verify.run_macro(app, W, "modT.Greet", ["A"])
        c.check(f"{host}: 取り込みがマクロに反映", r.get("result") == "Hi, A", str(r))

        # ---- 事前チェック
        pf = preflight.preflight(app, W)
        c.check(f"{host}: preflight", pf["status"] in ("ok", "warn"), json.dumps(pf, ensure_ascii=False)[:200])

        c.check(f"{host}: get_references", verify.get_references(app, W)["count"] >= 1)
    return c.finish()


def edits_last_snapshot(doc, cfg) -> str:
    return history.list_snapshots(doc, cfg)[0]["id"]


if __name__ == "__main__":
    sys.exit(main(sys.argv[1], sys.argv[2]))
