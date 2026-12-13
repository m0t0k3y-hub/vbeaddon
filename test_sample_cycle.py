"""サンプルブック(のコピー)で「変更 → 復元」訓練を行う。

目的: 実ブックの規模(27 モジュール・フォーム 8 件)で、
  - 標準モジュール / ドキュメントモジュール / フォームのコードを編集→復元して、全モジュールのハッシュが元に戻ること
  - フォームのデザイン(.frm のデザイン部分・.frx)がコード編集で一切変わらないこと
を確認する。原本は変更しない(コピーを使う)。

使い方: uv run python test_sample_cycle.py <原本パス> <作業フォルダ>
"""
from __future__ import annotations

import hashlib
import shutil
import sys
from pathlib import Path

import edits
import history
import vbe_core
from testutil import Checker, isolated_excel

C = Checker()
check = C.check


def sha(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def design_part(frm: Path) -> str:
    """.frm のうち、最初の Attribute 行より前(VERSION / Begin ... End のデザイン部分)。"""
    text = frm.read_bytes().decode("cp932", errors="replace")
    idx = text.find("\nAttribute VB_Name")
    return text if idx < 0 else text[:idx]


def all_hashes(vbp) -> dict:
    return {c.Name: vbe_core.code_hash(vbe_core.read_all_code(c)) for c in vbp.VBComponents}


def main(src: str, workdir: str) -> int:
    work = Path(workdir)
    shutil.rmtree(work, ignore_errors=True)
    work.mkdir(parents=True)
    copy = work / "sample_cycle.xlsm"
    shutil.copy2(src, copy)
    orig_sha = sha(Path(src))

    with isolated_excel() as app:
        wb = app.Workbooks.Open(str(copy), UpdateLinks=0)  # 書き込みテストのため読み取り専用にしない
        vbp = wb.VBProject
        W = copy.name
        cfg = history.HistoryConfig(backend="folder", keep=30)

        base = all_hashes(vbp)
        check("サンプル: 27 モジュールを認識", len(base) == 27, str(len(base)))

        # フォームのデザイン部分(.frm の Begin..End と .frx)を編集前に書き出して控える。
        # 注意: .frx は編集しなくても再エクスポートのたびにバイト列が数バイト変わる(実測)。
        # そこで「無編集で 3 回書き出して差が出る位置」をノイズとして除外して比較する。
        exp = work / "exp"
        exp.mkdir()
        form = "frmInsert"
        # (実測: 10 回の無編集エクスポートで 20 か所が変動。時刻や乱数のようなバイト。3 回では足りない)
        for sub in ("before", "mid", "after"):
            (exp / sub).mkdir()
        vbp.VBComponents(form).Export(str(exp / "before" / f"{form}.frm"))
        refs = [(exp / "before" / f"{form}.frx").read_bytes()]
        # 揺れには時刻に依存するバイトがあるらしく、数ミリ秒間隔の連続エクスポートでは小さく見えて
        # (M=3 など)、編集後(数秒以上あと)の比較で超えて失敗する、という不安定さが出た。
        # 基準側も、1.2 秒以上あけて時間経過による揺れを含めて計測する。
        import time
        for i in range(5):
            time.sleep(1.2)
            d = exp / f"n{i}"
            d.mkdir()
            vbp.VBComponents(form).Export(str(d / f"{form}.frm"))
            refs.append((d / f"{form}.frx").read_bytes())
        def ndiff(a: bytes, b: bytes) -> int:
            return sum(1 for x, y in zip(a, b) if x != y)

        # 「無編集の再エクスポートだけで生じる差分バイト数」の最大値 M。
        # ごくまれにしか変わらないフィールドもあり、位置の特定(マスク)は標本では取りこぼす
        # (実測で不安定: 同じ条件で 4 回中 1 回失敗した)。位置ではなく「差分バイト数が
        # 再エクスポートだけの揺れの範囲内か」で判定する。
        pair_diffs = [ndiff(refs[i], refs[j]) for i in range(len(refs)) for j in range(i + 1, len(refs))]
        M = max(pair_diffs)
        MARGIN = 8
        check("フォーム: 無編集でも .frx は再エクスポートごとに変わる(M>0)", M > 0)
        print(f"INFO .frx サイズ {len(refs[0])} バイト。無編集の再エクスポート同士の差分バイト数: "
              f"最大 M={M}, 中央値 {sorted(pair_diffs)[len(pair_diffs) // 2]}")

        def frx_equal_ignoring_noise(a: bytes, b: bytes) -> bool:
            """サイズ一致、かつ差分バイト数が『再エクスポートだけの揺れ』(M+余裕)以内なら同一とみなす。"""
            if len(a) != len(b):
                print(f"INFO .frx サイズ差 {len(a)} vs {len(b)}")
                return False
            d = ndiff(a, b)
            print(f"INFO .frx 差分バイト数 {d} (許容 {M + MARGIN} = M {M} + 余裕 {MARGIN})")
            return d <= M + MARGIN

        targets = [("Common", "StdModule"), ("Sheet1", "Document"), (form, "MSForm")]
        snaps = {}
        for name, kind in targets:
            comp = vbp.VBComponents(name)
            n = comp.CodeModule.CountOfLines
            h = vbe_core.code_hash(vbe_core.read_all_code(comp))
            r = edits.insert_lines(app, W, name, n + 1, "' vbe-mcp サイクルテスト(後で復元します)", h, False, cfg)
            snaps[name] = r["snapshot"]["id"]
            check(f"{kind} {name}: 編集できた", r["applied"] and r["lines_after"] == n + 1)
            check(f"{kind} {name}: 編集後ハッシュが変化", r["after_hash"] != h)

        mid = all_hashes(vbp)
        changed = sorted(k for k in base if base[k] != mid[k])
        check("編集したモジュールだけが変化(他 24 件は不変)", changed == sorted(n for n, _ in targets), str(changed))

        # コード編集後のフォーム(.frm/.frx)を書き出して比較 → デザイン部分は不変のはず
        vbp.VBComponents(form).Export(str(exp / "mid" / f"{form}.frm"))
        frx_b, frx_m = exp / "before" / f"{form}.frx", exp / "mid" / f"{form}.frx"
        check("フォーム: .frx が存在する", frx_b.exists() and frx_m.exists())
        if frx_b.exists() and frx_m.exists():
            check("フォーム: コード編集で .frx は(ノイズ位置を除き)変わらない",
                  frx_equal_ignoring_noise(frx_b.read_bytes(), frx_m.read_bytes()))
        check("フォーム: コード編集で .frm のデザイン部分は変わらない(コード部分を除く)",
              design_part(exp / "before" / f"{form}.frm") == design_part(exp / "mid" / f"{form}.frm"))

        # 復元
        for name, _ in targets:
            rr = history.restore(wb, snaps[name], cfg)
            check(f"{name}: 復元 verified", rr["verified"], str(rr))

        after = all_hashes(vbp)
        check("復元後: 27 モジュールすべてのハッシュが元と一致", after == base,
              str({k for k in base if base[k] != after.get(k)}))

        vbp.VBComponents(form).Export(str(exp / "after" / f"{form}.frm"))
        check("フォーム: 編集→復元後の .frx が元と同一(ノイズ位置を除く)",
              frx_equal_ignoring_noise((exp / "before" / f"{form}.frx").read_bytes(),
                                       (exp / "after" / f"{form}.frx").read_bytes()))
        check("フォーム: 編集→復元後の .frm が元と同一", sha(exp / "before" / f"{form}.frm") == sha(exp / "after" / f"{form}.frm"))

        check("ブックは保存していない", wb.Saved is False)

    check("原本サンプルは無変更", sha(Path(src)) == orig_sha)
    return C.finish()


if __name__ == "__main__":
    sys.exit(main(sys.argv[1], sys.argv[2]))
