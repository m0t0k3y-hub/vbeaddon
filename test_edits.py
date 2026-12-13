"""書き込み系(edits / history)の統合テスト。合成ブックを別プロセスの Excel で操作する。

使い方: uv run python test_edits.py <作業フォルダ>
"""
from __future__ import annotations

import json
import shutil
import sys
from pathlib import Path

import edits
import history
import vbe_core
from testutil import Checker, isolated_excel

C = Checker()
check, raises = C.check, C.raises

ORIGINAL = [
    "Option Explicit",
    "",
    "Public Function Add(a As Long, b As Long) As Long",
    "    Add = a + b",
    "End Function",
]


def set_code(comp, lines):
    cm = comp.CodeModule
    n = cm.CountOfLines
    if n:
        cm.DeleteLines(1, n)
    cm.InsertLines(1, "\r\n".join(lines))


def snap_dirs(root: Path):
    return sorted(d.name for d in root.iterdir() if d.is_dir()) if root.exists() else []


def main(workdir: str) -> int:
    work = Path(workdir)
    shutil.rmtree(work, ignore_errors=True)
    work.mkdir(parents=True)
    path = work / "edits_test.xlsm"

    with isolated_excel() as app:
        wb = app.Workbooks.Add()
        vbp = wb.VBProject
        comp = vbp.VBComponents.Add(1)
        comp.Name = "modT"
        set_code(comp, ORIGINAL)
        wb.SaveAs(str(path), 52)

        cfg = history.HistoryConfig(backend="folder", keep=3)
        root = history.history_root(wb, cfg)
        W = "edits_test.xlsm"

        def code():
            return vbe_core.read_all_code(vbp.VBComponents("modT"))

        def h():
            return vbe_core.code_hash(code())

        h0 = h()
        r = vbe_core.read_module(app, W, "modT")
        check("read_module が全文ハッシュを返す", r["hash"] == h0)
        r = vbe_core.read_module(app, W, "modT", start_line=2, line_count=1)
        check("範囲指定でもハッシュは全文のもの", r["hash"] == h0)

        # ---- dry_run ----
        r = edits.replace_lines(app, W, "modT", 4, 4, "    Add = a + b + 0", h0, True, cfg)
        check("dry_run: applied=False", r["applied"] is False and r["dry_run"] is True)
        check("dry_run: 差分が返る", "+    Add = a + b + 0" in r["diff"] and "-    Add = a + b" in r["diff"])
        check("dry_run: コードは不変", h() == h0)
        check("dry_run: スナップショットを作らない", not root.exists() or snap_dirs(root) == [])

        # ---- 実適用 ----
        r = edits.replace_lines(app, W, "modT", 4, 4, "    Add = a + b + 0", h0, False, cfg)
        h1 = h()
        check("適用: applied=True", r["applied"] is True)
        check("適用: 想定どおりのコード", code().split("\n")[3] == "    Add = a + b + 0")
        check("適用: after_hash が現在と一致", r["after_hash"] == h1 and h1 != h0)
        sid = r["snapshot"]["id"]
        sdir = root / sid
        check("スナップショット: manifest がある", (sdir / "manifest.json").exists())
        saved = (sdir / "modT.code.txt").read_bytes().decode("utf-8")
        check("スナップショット: 変更前のコードを保存", vbe_core.code_hash(saved) == h0)
        mf = json.loads((sdir / "manifest.json").read_text(encoding="utf-8"))
        check("manifest: 全モジュールのハッシュを記録", "modT" in mf["all_module_hashes"] and "ThisWorkbook" in mf["all_module_hashes"])
        check("ブックは保存していない(Saved=False)", wb.Saved is False)

        # ---- 競合検知 ----
        n_before = len(snap_dirs(root))
        raises("競合: 古い base_hash は拒否", edits.ConflictError,
               lambda: edits.replace_lines(app, W, "modT", 4, 4, "X", h0, False, cfg), "読み直して")
        check("競合: コード不変", h() == h1)
        check("競合: スナップショットも作らない", len(snap_dirs(root)) == n_before)

        # ---- 範囲・入力検証 ----
        raises("範囲: start > end", ValueError, lambda: edits.replace_lines(app, W, "modT", 4, 3, "x", h1, False, cfg))
        raises("範囲: 0 行目", ValueError, lambda: edits.replace_lines(app, W, "modT", 0, 1, "x", h1, False, cfg))
        raises("範囲: 総行数超え", ValueError, lambda: edits.delete_lines(app, W, "modT", 1, 99, h1, False, cfg))
        raises("挿入位置: n+2", ValueError, lambda: edits.insert_lines(app, W, "modT", 99, "x", h1, False, cfg))
        raises("挿入: 空コード", ValueError, lambda: edits.insert_lines(app, W, "modT", 1, "", h1, False, cfg))
        raises("cp932: 絵文字は拒否", ValueError,
               lambda: edits.replace_lines(app, W, "modT", 4, 4, "' 😀", h1, False, cfg), "cp932")
        check("入力検証失敗ではコード不変・スナップショット無し", h() == h1 and len(snap_dirs(root)) == n_before)
        raises("存在しないモジュール", ValueError, lambda: edits.delete_lines(app, W, "nope", 1, 1, h1, False, cfg), "候補")
        raises("存在しないブック", ValueError, lambda: edits.delete_lines(app, "nothing.xlsm", "modT", 1, 1, h1, False, cfg))

        # ---- 行の意味づけ(末尾改行・空行・削除) ----
        r = edits.replace_lines(app, W, "modT", 4, 4, "    Add = a + b\n", h1, False, cfg)  # 末尾改行 1 つは無視
        check("末尾の改行 1 つは無視(行数不変)", r["lines_after"] == 5 and code() == "\n".join(ORIGINAL))
        h2 = h()
        check("元の内容に戻ればハッシュも元に戻る", h2 == h0)

        r = edits.insert_lines(app, W, "modT", 6, "' 末尾に追加", h2, False, cfg)  # n+1 = 6
        check("末尾追加", code().split("\n")[-1] == "' 末尾に追加" and r["lines_after"] == 6)
        h3 = h()
        r = edits.insert_lines(app, W, "modT", 2, "\n", h3, False, cfg)  # "\n" は空行 1 行
        check('"\\n" は空行 1 行の挿入', r["lines_after"] == 7 and code().split("\n")[1] == "")
        h4 = h()
        r = edits.replace_lines(app, W, "modT", 2, 2, "", h4, False, cfg)  # 空文字は削除
        check("空文字での置換は行削除", r["lines_after"] == 6)
        h5 = h()
        r = edits.delete_lines(app, W, "modT", 6, 6, h5, False, cfg)
        check("delete_lines", r["lines_after"] == 5 and code() == "\n".join(ORIGINAL))

        # ---- 世代管理(keep=3) ----
        check("世代管理: 最大 3 世代", len(snap_dirs(root)) <= 3, f"{snap_dirs(root)}")

        # ---- 復元 ----
        # 変更を 1 回加えてから、その直前のスナップショットへ復元する
        hc = h()
        r = edits.insert_lines(app, W, "modT", 1, "' 復元テスト用", hc, False, cfg)
        sid2 = r["snapshot"]["id"]
        check("復元前: 変更が入っている", h() != hc)
        rr = history.restore(wb, sid2, cfg)
        check("復元: ハッシュが一致(verified)", rr["verified"] is True and h() == hc, str(rr))
        check("復元: 復元前の状態も別スナップショットに保存", rr["pre_restore_snapshot"] in snap_dirs(root))
        raises("復元: 不正な ID 形式", ValueError, lambda: history.restore(wb, "../x", cfg))
        raises("復元: 存在しない ID", ValueError, lambda: history.restore(wb, "20000101-000000-000", cfg), "見つかりません")
        ls = history.list_snapshots(wb, cfg)
        check("list_snapshots: 新しい順で modT を含む", ls and "modT" in ls[0]["modules"] and ls[0]["created"] >= ls[-1]["created"])

        # ---- create_module ----
        r = edits.create_module(app, W, "modNew", "standard", "Option Explicit\nPublic Sub Hi()\nEnd Sub", True, cfg)
        check("create dry_run: 作らない", r["applied"] is False and "modNew" not in [c.Name for c in vbp.VBComponents])
        r = edits.create_module(app, W, "modNew", "standard", "Option Explicit\nPublic Sub Hi()\nEnd Sub", False, cfg)
        newcode = vbe_core.read_all_code(vbp.VBComponents("modNew"))
        check("create: 作成され Option Explicit が重複しない",
              r["applied"] and newcode.count("Option Explicit") == 1 and "Public Sub Hi()" in newcode, repr(newcode))
        raises("create: 重複名(大文字小文字無視)", ValueError, lambda: edits.create_module(app, W, "MODNEW", "standard", "", False, cfg), "既に存在")
        for bad in ("1abc", "a b", "", "x" * 32, "a-b"):
            raises(f"create: 不正な名前 {bad!r}", ValueError, lambda b=bad: edits.create_module(app, W, b, "standard", "", False, cfg))
        raises("create: 不正な kind", ValueError, lambda: edits.create_module(app, W, "modK", "form", "", False, cfg))
        raises("create: 絵文字コードは拒否", ValueError, lambda: edits.create_module(app, W, "modE", "standard", "' 😀", False, cfg))
        check("create: 失敗時に作りかけが残らない", "modE" not in [c.Name for c in vbp.VBComponents] and "modK" not in [c.Name for c in vbp.VBComponents])
        r = edits.create_module(app, W, "clsFoo", "class", "Option Explicit\nPublic X As Long", False, cfg)
        check("create: クラスモジュール", vbp.VBComponents("clsFoo").Type == 2)

        # ---- delete_module ----
        hn = vbe_core.code_hash(vbe_core.read_all_code(vbp.VBComponents("modNew")))
        raises("delete: 古い hash は拒否", edits.ConflictError, lambda: edits.delete_module(app, W, "modNew", "0" * 16, False, cfg))
        raises("delete: ドキュメントモジュールは拒否", ValueError,
               lambda: edits.delete_module(app, W, "ThisWorkbook", vbe_core.code_hash(vbe_core.read_all_code(vbp.VBComponents("ThisWorkbook"))), False, cfg), "ドキュメント")
        r = edits.delete_module(app, W, "modNew", hn, True, cfg)
        check("delete dry_run: 消さない", r["applied"] is False and "modNew" in [c.Name for c in vbp.VBComponents])
        r = edits.delete_module(app, W, "modNew", hn, False, cfg)
        check("delete: 削除された", r["applied"] and "modNew" not in [c.Name for c in vbp.VBComponents])
        sdir = root / r["snapshot"]["id"]
        check("delete: ネイティブ書き出しが保存された", (sdir / "modNew.bas").exists())
        rr = history.restore(wb, r["snapshot"]["id"], cfg)
        check("delete→restore: 再作成されハッシュ一致",
              "modNew" in [c.Name for c in vbp.VBComponents] and rr["verified"] and
              vbe_core.code_hash(vbe_core.read_all_code(vbp.VBComponents("modNew"))) == hn, str(rr))

        # ---- 履歴フォルダ名の検証(外部入力で他フォルダを消さない) ----
        # 履歴フォルダの中に、命名規則に合わないフォルダ/ファイルがあっても削除されないこと
        stray_dir = root / "keepme"
        stray_dir.mkdir()
        (stray_dir / "f.txt").write_text("x")
        (root / "note.txt").write_text("x")
        before = [d for d in snap_dirs(root) if d != "keepme"]
        removed = history._prune(root, 1)
        after = [d for d in snap_dirs(root) if d != "keepme"]
        check("prune: 規則に合うものだけ 1 世代に絞る", len(before) > 1 and len(after) == 1 and len(removed) == len(before) - 1,
              f"before={before} after={after}")
        check("prune: 残るのは最新の 1 世代", after == [max(before)])
        check("prune: 規則外のフォルダ/ファイルは削除しない", stray_dir.exists() and (root / "note.txt").exists())

    return C.finish()


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
