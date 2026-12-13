"""Phase 2(syncio)のテスト。サンプルのコピー(27 モジュール・フォーム 8 件)で検証する。

使い方: uv run python test_sync.py <原本パス> <作業フォルダ>
"""
from __future__ import annotations

import hashlib
import shutil
import sys
from pathlib import Path

import edits
import history
import syncio
import vbe_core
from testutil import Checker, isolated_excel

C = Checker()
check, raises = C.check, C.raises


def sha(p: Path) -> str:
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


def pure_tests():
    print("== 純粋関数")
    t = "\r\n".join([
        "VERSION 5.00", "Begin {X} frmA", "   Caption = \"a\"", "End",
        "Attribute VB_Name = \"frmA\"", "Attribute VB_Exposed = False",
        "Attribute cmdOK.VB_VarHelpID = -1",  # VB_ で始まらない属性行もヘッダ
        "Option Explicit", "Sub A()", "End Sub", "",
    ])
    h, code = syncio.split_export(t)
    check("split_export: 属性行(VB_VarHelpID)までがヘッダ", h[-1] == "Attribute cmdOK.VB_VarHelpID = -1" and code[0] == "Option Explicit", str(h))
    check("split_export: 末尾の終端改行 1 つは取り除く", code == ["Option Explicit", "Sub A()", "End Sub"], str(code))
    h2, c2 = syncio.split_export("Attribute VB_Name = \"m\"\r\n")
    check("split_export: コード 0 行", c2 == [] and h2 == ['Attribute VB_Name = "m"'])
    h3, c3 = syncio.split_export("Attribute VB_Name = \"m\"\r\n\r\n")
    check("split_export: 空行 1 行のコード", c3 == [""])
    check("split_export: ヘッダ無しは (None, 全行)", syncio.split_export("a\nb")[0] is None)
    check("code_only_lines: 空は 0 行 / 改行のみは空行 1 行",
          syncio.code_only_lines("") == [] and syncio.code_only_lines("\r\n") == [""] and syncio.code_only_lines("a\r\nb\r\n") == ["a", "b"])
    check("split_export: メンバー属性行(Attribute x.VB_...)はコード行に含めない",
          not any(ln.startswith("Attribute") for ln in code), str(code))
    check("join_export は split_export の逆", syncio.split_export(syncio.join_export(h, code)) == (h, code))
    for args, exp in [
        (("a", "a", None), "clean"), (("a", "b", None), "conflict"), (("a", "b", "a"), "file_changed"),
        (("a", "b", "b"), "vbe_changed"), (("a", "b", "c"), "conflict"), (("a", "a", "z"), "clean"),
    ]:
        check(f"decide_status{args} = {exp}", syncio.decide_status(*args) == exp)


def main(src: str, workdir: str) -> int:
    pure_tests()
    print("\n== サンプルのコピーで同期")
    work = Path(workdir)
    shutil.rmtree(work, ignore_errors=True)
    work.mkdir(parents=True)
    copy = work / "sync_sample.xlsm"
    shutil.copy2(src, copy)
    orig_sha = sha(Path(src))
    folder = work / "repo" / "src" / "Sample"
    cfg = history.HistoryConfig(backend="folder", keep=50)
    W = copy.name

    with isolated_excel() as app:
        wb = app.Workbooks.Open(str(copy), UpdateLinks=0)
        vbp = wb.VBProject

        def status(name=None):
            r = syncio.sync_status(wb, folder)
            return r if name is None else next(m for m in r["modules"] if m["module"] == name)

        def vhash(name):
            return vbe_core.code_hash(vbe_core.read_all_code(vbp.VBComponents(name)))

        def counts():
            return status()["summary"]

        base_hashes = {c.Name: vhash(c.Name) for c in vbp.VBComponents}

        # 1. 空のフォルダ
        check("空フォルダ: 27 件すべて vbe_only", counts() == {"vbe_only": 27}, str(counts()))

        # 2. エクスポート
        r = syncio.export_project(wb, folder)
        check("export: 27 件書き出し", len(r["written"]) == 27 and not r["skipped"], str((len(r["written"]), r["skipped"])))
        check("export: フォームの .frx 8 件", len(r["frx_written"]) == 8, str(r["frx_written"]))
        check("export: modules/classes/forms/documents の配置",
              (folder / "modules" / "Common.bas").exists() and (folder / "forms" / "frmInsert.frm").exists()
              and (folder / "forms" / "frmInsert.frx").exists() and (folder / "documents" / "Sheet1.cls").exists()
              and (folder / "documents" / "ThisWorkbook.cls").exists())
        check("export: .gitattributes / .gitignore / 状態ファイルを作成",
              set(r["created_repo_files"]) == {".gitattributes", ".gitignore"} and (folder / ".vbe-sync.json").exists())
        frm = (folder / "forms" / "frmInsert.frm").read_bytes()
        check("export: .frm は UTF-8 で日本語が読める(文字化けなし)", "Caption         =   \"挿入\"" in frm.decode("utf-8"))
        check("export: ドキュメントはコードのみ(Attribute/VERSION を含まない)",
              "Attribute" not in (folder / "documents" / "Sheet1.cls").read_text(encoding="utf-8")
              and "VERSION" not in (folder / "documents" / "Sheet1.cls").read_text(encoding="utf-8"))
        check("export: BOM なし", not frm.startswith(b"\xef\xbb\xbf"))
        check("export: CRLF", b"\r\n" in frm and b"\n" not in frm.replace(b"\r\n", b""))

        # 3. 全件 clean (= ファイルのコード部分が VBE の行と完全一致)
        check("export 直後: 27 件すべて clean", counts() == {"clean": 27}, str(counts()))
        check("export 直後: design_changed なし", not any(m["design_changed"] for m in status()["modules"]))

        # 5. 再エクスポートで何も書かない / .frx を書き直さない
        frx0 = {p.name: (sha(p), p.stat().st_mtime_ns) for p in (folder / "forms").glob("*.frx")}
        r2 = syncio.export_project(wb, folder)
        frx1 = {p.name: (sha(p), p.stat().st_mtime_ns) for p in (folder / "forms").glob("*.frx")}
        check("再 export: 書き出し 0 件・変更なし 27 件", not r2["written"] and len(r2["unchanged"]) == 27, str((len(r2["written"]), len(r2["unchanged"]))))
        check("再 export: .frx を書き直さない(バイト列も更新時刻も不変)", frx0 == frx1)
        check("再 export: 既存の .gitattributes は上書きしない", r2["created_repo_files"] == [])

        # 6/7/8. フォルダ側の外部編集 → import
        cm_file = folder / "modules" / "Common.bas"
        txt = cm_file.read_text(encoding="utf-8")
        cm_file.write_text(txt.replace("Option Explicit", "Option Explicit\r\n' 外部編集テスト", 1), encoding="utf-8")
        sh_file = folder / "documents" / "Sheet3.cls"
        sh_file.write_text(sh_file.read_text(encoding="utf-8") + "' シート側テスト\r\n", encoding="utf-8")
        s = counts()
        check("外部編集後: Common・Sheet3 が file_changed、他は clean", s == {"file_changed": 2, "clean": 25}, str(s))

        h_before = vhash("Common")
        d = syncio.import_modules(wb, folder, cfg, dry_run=True)
        acts = {x["module"]: x for x in d["results"]}
        check("import dry_run: 2 件が would_replace_code・差分に外部編集が出る",
              set(acts) == {"Common", "Sheet3"} and all(x["action"] == "would_replace_code" for x in acts.values())
              and "+' 外部編集テスト" in acts["Common"]["diff"], str(acts.keys()))
        check("import dry_run: VBE 不変・スナップショットなし", vhash("Common") == h_before and d["snapshot"] is None)

        d = syncio.import_modules(wb, folder, cfg)
        acts = {x["module"]: x for x in d["results"]}
        check("import: 2 件を置き換え", all(x["action"] == "replaced_code" for x in acts.values()) and len(acts) == 2, str(acts))
        check("import: VBE に反映された", "' 外部編集テスト" in vbe_core.read_all_code(vbp.VBComponents("Common"))
              and "' シート側テスト" in vbe_core.read_all_code(vbp.VBComponents("Sheet3")))
        check("import: スナップショットが保存された", d["snapshot"] and (history.history_root(wb, cfg) / d["snapshot"]["id"] / "manifest.json").exists())
        check("import 後: 27 件すべて clean", counts() == {"clean": 27}, str(counts()))
        rr = history.restore(wb, d["snapshot"]["id"], cfg)
        check("import のスナップショットから復元 → 取り込み前のハッシュに戻る",
              rr["verified"] and vhash("Common") == base_hashes["Common"] and vhash("Sheet3") == base_hashes["Sheet3"], str(rr))
        # 復元すると VBE は「最後に同期した内容(=取り込み後)」から変わるので vbe_changed が正しい判定
        check("復元後: VBE が最後の同期から変わった扱い(vbe_changed 2 件)", counts() == {"vbe_changed": 2, "clean": 25}, str(counts()))
        d = syncio.import_modules(wb, folder, cfg, modules=["Common", "Sheet3"])
        check("vbe_changed のものは force なしでは取り込まない(VBE の変更を守る)",
              all(x["action"] == "skipped" for x in d["results"]) and len(d["results"]) == 2)
        d = syncio.import_modules(wb, folder, cfg, modules=["Common", "Sheet3"], force=True)
        check("force=true で再取り込みして揃える", all(x["action"] == "replaced_code" for x in d["results"]) and counts() == {"clean": 27}, str(counts()))

        # 9. VBE 側の変更 → export
        hm = vhash("modData")
        n = vbp.VBComponents("modData").CodeModule.CountOfLines
        edits.insert_lines(app, W, "modData", n + 1, "' VBE 側の変更", hm, False, cfg)
        check("VBE 編集後: modData が vbe_changed", status("modData")["status"] == "vbe_changed" and counts() == {"vbe_changed": 1, "clean": 26}, str(counts()))
        r = syncio.export_project(wb, folder)
        check("export: vbe_changed の 1 件だけ書き出す", [w["module"] for w in r["written"]] == ["modData"], str(r["written"]))
        check("export 後: clean", counts() == {"clean": 27})

        # 10. 衝突
        hc = vhash("Common")
        nc = vbp.VBComponents("Common").CodeModule.CountOfLines
        edits.insert_lines(app, W, "Common", nc + 1, "' VBE 側 Common", hc, False, cfg)
        cm_file.write_text(cm_file.read_text(encoding="utf-8").rstrip("\r\n") + "\r\n' ファイル側 Common\r\n", encoding="utf-8")
        check("両方変更: Common が conflict", status("Common")["status"] == "conflict")
        r = syncio.export_project(wb, folder)
        check("conflict: export は上書きせずスキップ", any(s["module"] == "Common" for s in r["skipped"]) and "ファイル側 Common" in cm_file.read_text(encoding="utf-8"))
        d = syncio.import_modules(wb, folder, cfg)
        check("conflict: import(指定なし)は報告のみで VBE を変えない",
              any(x["module"] == "Common" and x["action"] == "skipped" for x in d["results"]) and "' VBE 側 Common" in vbe_core.read_all_code(vbp.VBComponents("Common")))
        d = syncio.import_modules(wb, folder, cfg, modules=["Common"])
        check("conflict: 名指ししても force なしでは取り込まない", d["results"][0]["action"] == "skipped")
        r = syncio.export_project(wb, folder, force=True)
        check("conflict: export force=true で VBE を正として上書き", "ファイル側 Common" not in cm_file.read_text(encoding="utf-8") and counts() == {"clean": 27}, str(counts()))
        # import 側の force
        cm_file.write_text(cm_file.read_text(encoding="utf-8").rstrip("\r\n") + "\r\n' 再びファイル側\r\n", encoding="utf-8")
        edits.insert_lines(app, W, "Common", vbp.VBComponents("Common").CodeModule.CountOfLines + 1, "' 再び VBE 側", vhash("Common"), False, cfg)
        d = syncio.import_modules(wb, folder, cfg, modules=["Common"], force=True)
        code_now = vbe_core.read_all_code(vbp.VBComponents("Common"))
        check("conflict: import force=true でフォルダ側を正として取り込む", d["results"][0]["action"] == "replaced_code" and "' 再びファイル側" in code_now and "' 再び VBE 側" not in code_now)

        # 11. VBE に無いモジュール(file_only)を取り込む
        design_txt = (folder / "forms" / "frmPaste.frm").read_bytes()
        code_hash_paste = vhash("frmPaste")
        vbp.VBComponents.Remove(vbp.VBComponents("frmPaste"))
        vbp.VBComponents.Remove(vbp.VBComponents("modErrors"))
        check("削除後: frmPaste・modErrors が file_only", status("frmPaste")["status"] == "file_only" and status("modErrors")["status"] == "file_only")
        d = syncio.import_modules(wb, folder, cfg, dry_run=True)
        check("file_only: dry_run は would_create", {x["module"]: x["action"] for x in d["results"]} == {"frmPaste": "would_create", "modErrors": "would_create"}, str(d["results"]))
        d = syncio.import_modules(wb, folder, cfg)
        acts = {x["module"]: x["action"] for x in d["results"]}
        check("file_only: フォーム・標準モジュールを再作成", acts == {"frmPaste": "created", "modErrors": "created"}, str(d["results"]))
        check("再作成: コードのハッシュが元と一致", vhash("frmPaste") == code_hash_paste)
        check("再作成後: 27 件 clean", counts() == {"clean": 27}, str(counts()))
        # 再作成されたフォームを書き出し直しても、.frm(決定的)が元のファイルと同一
        tmp_chk = work / "chk"
        tmp_chk.mkdir()
        vbp.VBComponents("frmPaste").Export(str(tmp_chk / "frmPaste.frm"))
        again = (tmp_chk / "frmPaste.frm").read_bytes().decode("cp932").encode("utf-8")
        check("再作成したフォームの .frm(デザイン含む)が元と同一", again == design_txt)
        check("再作成したフォームに .frx も付いている", (tmp_chk / "frmPaste.frx").exists())

        # ドキュメントモジュールは新規作成しない
        (folder / "documents" / "Sheet99.cls").write_text("' x\r\n", encoding="utf-8")
        d = syncio.import_modules(wb, folder, cfg)
        r99 = [x for x in d["results"] if x["module"] == "Sheet99"]
        check("file_only のドキュメントは作成せずスキップ", r99 and r99[0]["action"] == "skipped" and "ドキュメント" in r99[0]["reason"], str(d["results"]))
        (folder / "documents" / "Sheet99.cls").unlink()

        # 12. 異常系
        txt = cm_file.read_text(encoding="utf-8")
        cm_file.write_text(txt.rstrip("\r\n") + "\r\n' 😀\r\n", encoding="utf-8")
        h_pre = vhash("Common")
        d = syncio.import_modules(wb, folder, cfg)
        x = [y for y in d["results"] if y["module"] == "Common"][0]
        check("絵文字を含むファイルは cp932 エラーでスキップ・VBE 不変", x["action"] == "skipped" and "cp932" in x["reason"] and vhash("Common") == h_pre, str(x))
        cm_file.write_text(txt, encoding="utf-8")  # 戻す(= 直前の import 後の状態)

        bad = folder / "modules" / "Settings.bas"
        good_text = bad.read_text(encoding="utf-8")
        bad.write_bytes(good_text.encode("cp932"))  # UTF-8 でない
        check("UTF-8 でないファイル: file_invalid", status("Settings")["status"] == "file_invalid")
        r = syncio.export_project(wb, folder)
        check("file_invalid: export は上書きせずスキップ", any(s["module"] == "Settings" for s in r["skipped"]))
        d = syncio.import_modules(wb, folder, cfg)
        check("file_invalid: import は報告のみ", any(y["module"] == "Settings" and y["action"] == "skipped" for y in d["results"]))
        r = syncio.export_project(wb, folder, force=True)
        check("file_invalid: force で VBE を正として書き直せる", status("Settings")["status"] == "clean")

        moved = folder / "classes" / "TestSettings.cls"
        moved.parent.mkdir(exist_ok=True)
        shutil.move(str(folder / "modules" / "TestSettings.bas"), str(moved))
        check("kind_mismatch: 別フォルダに置かれたファイルを検出", status("TestSettings")["status"] == "kind_mismatch")
        shutil.move(str(moved), str(folder / "modules" / "TestSettings.bas"))

        # デザイン差(ヘッダ)
        ff = folder / "forms" / "frmInsert.frm"
        ft = ff.read_text(encoding="utf-8")
        ff.write_text(ft.replace('Caption         =   "挿入"', 'Caption         =   "挿入X"'), encoding="utf-8")
        s = status("frmInsert")
        check("デザイン差: status は clean のまま design_changed=true", s["status"] == "clean" and s["design_changed"] is True, str(s))
        d = syncio.import_modules(wb, folder, cfg, modules=["frmInsert"])
        check("デザイン差: import は何もしない(clean)", d["results"][0]["action"] == "none")
        r = syncio.export_project(wb, folder)
        check("デザイン差: export は VBE を正としてヘッダと .frx を書き直す",
              [w["module"] for w in r["written"]] == ["frmInsert"] and "frmInsert" in r["frx_written"] and not status("frmInsert")["design_changed"], str(r["written"]))

        # 14. 別ブック用のフォルダ
        shutil.copy2(copy, work / "other.xlsm")
        other = app.Workbooks.Open(str(work / "other.xlsm"), UpdateLinks=0)
        raises("別ブックの状態を持つフォルダは拒否", ValueError, lambda: syncio.sync_status(other, folder), "別のブック")
        other.Close(SaveChanges=False)

        # 最終: 保存していない・原本無変更
        check("ブックは保存していない", wb.Saved is False)

    check("原本サンプルは無変更", sha(Path(src)) == orig_sha)
    return C.finish()


if __name__ == "__main__":
    sys.exit(main(sys.argv[1], sys.argv[2]))
