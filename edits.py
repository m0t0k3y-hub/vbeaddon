"""書き込み系の操作(Phase 1b)。

どの操作も次の順で動く:
  1. 検証(ブック/モジュール存在・保護・base_hash・cp932・範囲)
  2. dry_run なら、差分だけ返して終了(何も変更しない)
  3. 事前スナップショット(失敗したら中止して何も変更しない)
  4. 適用 → 適用後検証(想定と違えば自動で元に戻す)
  5. 差分と結果を返す

ブックは保存しない(保存は利用者が行う)。
"""
from __future__ import annotations

import difflib
import re

import history
import preflight
import vbe_core

MAX_DIFF_LINES = 300
_NAME_RE = re.compile(r"^[^\W\d]\w{0,30}$")  # VBA の識別子(先頭は数字不可・最大 31 文字)
KIND_TO_TYPE = {"standard": 1, "class": 2}

REMINDER = "ファイルは保存していません。内容を確認して、必要ならアプリ側で保存してください。"


class ConflictError(ValueError):
    """base_hash が現在の内容と一致しない(読み取り後に誰かが変更した)。"""


# ---- 純粋関数 ---------------------------------------------------------


def split_new_code(text: str) -> list[str]:
    """new_code を行リストにする。空文字は 0 行。末尾の改行 1 つは無視する。"""
    t = vbe_core.normalize_newlines(text)
    if t == "":
        return []
    if t.endswith("\n"):
        t = t[:-1]
    return t.split("\n")


def make_diff(old_lines: list[str], new_lines: list[str]) -> str:
    diff = list(
        difflib.unified_diff(old_lines, new_lines, "before", "after", lineterm="", n=3)
    )
    if len(diff) > MAX_DIFF_LINES:
        extra = len(diff) - MAX_DIFF_LINES
        diff = diff[:MAX_DIFF_LINES] + [f"... (差分が長いため残り {extra} 行を省略)"]
    return "\n".join(diff)


def check_cp932(text: str) -> None:
    bad = preflight.scan_non_cp932("new_code", text)
    if bad:
        detail = ", ".join(f"{b['line']}行目 {b['chars']}" for b in bad[:5])
        raise ValueError(
            "cp932(Shift-JIS)で表現できない、または VBE との往復で別の文字に変わる文字が含まれているため書き込めません "
            "(絵文字などは ? に化け、波ダッシュ「〜」U+301C は全角チルダ「～」U+FF5E に変わります。"
            f"U+FF5E など cp932 の文字に置き換えてください): {detail}"
        )


def apply_splice(old_lines: list[str], start: int, delete_count: int, new_lines: list[str]) -> list[str]:
    return old_lines[: start - 1] + new_lines + old_lines[start - 1 + delete_count :]


# ---- COM を使う共通処理 -------------------------------------------------


def _open(app, workbook: str, module: str | None = None):
    wb = vbe_core._find_workbook(app, workbook)
    vbp = vbe_core._vbproject_of(wb)
    if vbp.Protection != 0:
        raise ValueError("VBA プロジェクトがパスワード保護されています。書き込みできません。")
    comp = vbe_core.find_component(vbp, module) if module else None
    return wb, vbp, comp


def _check_base_hash(current_code: str, base_hash: str, module: str) -> str:
    cur = vbe_core.code_hash(current_code)
    if cur != base_hash:
        raise ConflictError(
            f"モジュール '{module}' は読み取り後に変更されています "
            f"(base_hash={base_hash}, 現在={cur})。変更を適用せず中止しました。"
            "read_module で最新の内容を読み直してからやり直してください。"
        )
    return cur


def _old_lines(cm, code: str) -> list[str]:
    return [] if cm.CountOfLines == 0 else code.split("\n")


def _edit(
    app,
    workbook: str,
    module: str,
    start: int,
    delete_count: int,
    new_lines: list[str],
    base_hash: str,
    dry_run: bool,
    cfg: history.HistoryConfig,
    tool: str,
) -> dict:
    wb, vbp, comp = _open(app, workbook, module)
    cm = comp.CodeModule
    old_code = vbe_core.read_all_code(comp)
    before_hash = _check_base_hash(old_code, base_hash, module)
    old_lines = _old_lines(cm, old_code)

    expected = apply_splice(old_lines, start, delete_count, new_lines)
    diff = make_diff(old_lines, expected)
    result = {
        "module": module,
        "tool": tool,
        "dry_run": dry_run,
        "applied": False,
        "before_hash": before_hash,
        "lines_before": len(old_lines),
        "lines_after": len(expected),
        "diff": diff,
        "snapshot": None,
        "notes": [],
    }
    if dry_run:
        result["notes"].append("dry_run のため変更していません。")
        return result

    snap = history.snapshot(wb, [module], reason=f"{tool} {module}", tool=tool, cfg=cfg)
    result["snapshot"] = snap

    flags = vbe_core.splice_exact(comp, start, delete_count, new_lines, expected)
    if flags is None:
        # 想定外の差異: 全体を元の内容へ戻す(戻した結果もここで検証する)
        back = vbe_core.splice_exact(comp, 1, cm.CountOfLines, old_lines, old_lines)
        restored = back is not None and "case_adjusted" not in back
        raise RuntimeError(
            "適用後の内容が想定と一致しなかったため、元の内容に戻しました"
            + ("(元通りに戻ったことを確認済み)" if restored else "(戻した内容も完全一致ではありません。スナップショットから復元してください)")
            + f"。スナップショット: {snap['id']}"
        )
    if "fixed_extra_blank" in flags:
        result["notes"].append("VBE が挿入直後に足した余分な空行を取り除きました。")
    if "case_adjusted" in flags:
        result["notes"].append(
            "VBE が識別子の大文字小文字を自動調整したため、内容が指定と完全一致しません(英字の大小のみの差)。"
        )

    new_code = vbe_core.read_all_code(comp)
    result["applied"] = True
    result["after_hash"] = vbe_core.code_hash(new_code)
    result["lines_after"] = cm.CountOfLines
    if vbe_core.is_readonly(wb):
        result["notes"].append("このファイルは読み取り専用で開かれています(保存先を変える必要があります)。")
    result["notes"].append(REMINDER)
    return result


# ---- 公開操作(行編集) -------------------------------------------------


def replace_lines(app, workbook, module, start_line, end_line, new_code, base_hash, dry_run, cfg):
    check_cp932(new_code)
    wb, vbp, comp = _open(app, workbook, module)
    n = comp.CodeModule.CountOfLines
    if not (1 <= start_line <= end_line <= n):
        raise ValueError(f"行範囲が不正です: {start_line}〜{end_line} (有効: 1〜{n}、start <= end)")
    return _edit(
        app, workbook, module, start_line, end_line - start_line + 1,
        split_new_code(new_code), base_hash, dry_run, cfg, "replace_lines",
    )


def insert_lines(app, workbook, module, before_line, code, base_hash, dry_run, cfg):
    check_cp932(code)
    wb, vbp, comp = _open(app, workbook, module)
    n = comp.CodeModule.CountOfLines
    if not (1 <= before_line <= n + 1):
        raise ValueError(f"挿入位置が不正です: {before_line} (有効: 1〜{n + 1}。{n + 1} は末尾への追加)")
    lines = split_new_code(code)
    if not lines:
        raise ValueError("挿入するコードが空です。")
    return _edit(app, workbook, module, before_line, 0, lines, base_hash, dry_run, cfg, "insert_lines")


def delete_lines(app, workbook, module, start_line, end_line, base_hash, dry_run, cfg):
    wb, vbp, comp = _open(app, workbook, module)
    n = comp.CodeModule.CountOfLines
    if not (1 <= start_line <= end_line <= n):
        raise ValueError(f"行範囲が不正です: {start_line}〜{end_line} (有効: 1〜{n}、start <= end)")
    return _edit(
        app, workbook, module, start_line, end_line - start_line + 1,
        [], base_hash, dry_run, cfg, "delete_lines",
    )


# ---- モジュールの作成・削除 --------------------------------------------


def create_module(app, workbook, name, kind, code, dry_run, cfg):
    if kind not in KIND_TO_TYPE:
        raise ValueError(f"kind は {list(KIND_TO_TYPE)} のいずれか(指定: {kind!r})")
    if not _NAME_RE.match(name):
        raise ValueError(
            f"モジュール名 '{name}' は使えません(先頭は数字以外、英数字・_・日本語のみ、31 文字以内)。"
        )
    check_cp932(code)
    wb, vbp, _ = _open(app, workbook)
    if name.lower() in {c.Name.lower() for c in vbp.VBComponents}:
        raise ValueError(f"モジュール '{name}' は既に存在します(大文字小文字は区別されません)。")

    lines = split_new_code(code)
    result = {
        "module": name, "kind": kind, "dry_run": dry_run, "applied": False,
        "lines": len(lines), "snapshot": None, "notes": [],
    }
    if dry_run:
        result["notes"].append("dry_run のため作成していません。")
        return result

    comp = vbp.VBComponents.Add(KIND_TO_TYPE[kind])
    try:
        comp.Name = name
        cm = comp.CodeModule
        # 「変数の宣言を強制する」設定で自動挿入された Option Explicit 等は、置き換えて消す
        flags = vbe_core.splice_exact(comp, 1, cm.CountOfLines, lines, lines)
        if flags is None:
            raise RuntimeError("作成したモジュールの内容が想定と一致しませんでした。作成を取り消します。")
        if "case_adjusted" in flags:
            result["notes"].append("VBE が識別子の大文字小文字を自動調整しました(英字の大小のみの差)。")
    except Exception:
        vbp.VBComponents.Remove(comp)  # 作りかけを残さない
        raise
    result["applied"] = True
    result["after_hash"] = vbe_core.code_hash(vbe_core.read_all_code(comp))
    result["notes"] += ["新規作成のためスナップショットはありません(削除すれば元に戻ります)。", REMINDER]
    return result


def delete_module(app, workbook, module, base_hash, dry_run, cfg):
    wb, vbp, comp = _open(app, workbook, module)
    tname = vbe_core.COMPONENT_TYPES.get(comp.Type, str(comp.Type))
    if tname == "Document":
        raise ValueError(
            f"'{module}' はドキュメントモジュール(ブック/シート)のため削除できません。"
            "コードを消したい場合は delete_lines を使ってください。"
        )
    code = vbe_core.read_all_code(comp)
    before_hash = _check_base_hash(code, base_hash, module)
    result = {
        "module": module, "type": tname, "tool": "delete_module", "dry_run": dry_run,
        "applied": False, "before_hash": before_hash, "lines": comp.CodeModule.CountOfLines,
        "snapshot": None, "notes": [],
    }
    if tname == "MSForm":
        result["notes"].append(
            "フォームを削除します。デザイン(.frx)も失われますが、スナップショットにネイティブ書き出しを保存します。"
        )
    if dry_run:
        result["notes"].append("dry_run のため削除していません。")
        return result

    snap = history.snapshot(
        wb, [module], reason=f"delete_module {module}", tool="delete_module",
        cfg=cfg, native_export=True,
    )
    result["snapshot"] = snap
    # ネイティブ書き出しの実在を確認してから削除する(復元できない削除はしない)
    snap_dir = history.history_root(wb, cfg) / snap["id"]
    native = snap_dir / f"{module}{history.EXT_BY_TYPE.get(tname, '.bas')}"
    if not native.exists():
        raise RuntimeError("復元用の書き出しが作成できなかったため、削除を中止しました。")

    vbp.VBComponents.Remove(comp)
    result["applied"] = True
    result["notes"].append(REMINDER)
    return result
