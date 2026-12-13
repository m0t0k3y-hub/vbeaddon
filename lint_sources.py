"""書き出したソースフォルダ(export_project の出力)の静的チェック。Excel などのホストは不要。

用途: コミット前フック・CI・Claude へのレビュー依頼の前処理。
  uv run python lint_sources.py <ソースフォルダ> [--json] [--fail-on error|warn|never]

終了コード: 0=問題なし(または fail-on の基準未満) / 1=基準以上の指摘あり / 2=使い方の誤り。

重大度:
  error … そのままでは安全に取り込めない・漏らしてはいけないもの
          (パスワード等の直書き候補、cp932 で表せない文字、UTF-8 として読めないファイル)
  warn  … 直したほうがよいもの(Option Explicit なし、長大なプロシージャ、On Error Resume Next、
          Stop の置き忘れ、メールアドレスらしき文字列)
  info  … 方針次第のもの(Select / Activate / Selection の使用)
秘密情報の値そのものは出力しない(モジュール名・行番号・種別のみ)。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

import preflight
import syncio

# 種別 → (重大度, 説明)
RULES = {
    "invalid_utf8": ("error", "UTF-8 として読めません(ソースフォルダのファイルは UTF-8 の約束)"),
    "non_cp932": ("error", "cp932(Shift-JIS)で表せない、または往復で別の文字に変わる文字があります(VBE に取り込むと ? に化ける・波ダッシュ U+301C が U+FF5E に変わる、など)"),
    "password_literal": ("error", "パスワードらしき値の直書き候補"),
    "password_in_string": ("error", "文字列中のパスワードらしき値の直書き候補"),
    "connection_string": ("error", "接続文字列らしき直書き候補"),
    "token_literal": ("error", "トークン・キーらしき値の直書き候補"),
    "email": ("warn", "メールアドレスらしき文字列(個人情報の可能性)"),
    "no_option_explicit": ("warn", "Option Explicit がありません(未宣言変数がタイプミスを隠します)"),
    "long_procedure": ("warn", f"プロシージャが長大です({preflight.LONG_PROC_LINES} 行超)"),
    "on_error_resume_next": ("warn", "On Error Resume Next(エラーを握りつぶしていないか確認)"),
    "stop_statement": ("warn", "Stop 文が残っています(デバッグの置き忘れの可能性)"),
    "select_activate": ("info", "Select / Activate / Selection の使用(直接参照にすると速く安定します)"),
}
SEVERITY_ORDER = {"info": 0, "warn": 1, "error": 2}

# フォルダ → (ヘッダの有無)。ドキュメントモジュールはヘッダなしのコードのみ
SUBDIRS = {"modules": ("*.bas", True), "classes": ("*.cls", True), "forms": ("*.frm", True),
           "documents": ("*.cls", False)}

_RE_RESUME_NEXT = re.compile(r"(?i)\bOn\s+Error\s+Resume\s+Next\b")
_RE_STOP = re.compile(r"(?im)^\s*Stop\s*$")
_RE_SELECT = re.compile(r"(?i)(\.\s*Select\b|\.\s*Activate\b|\bSelection\s*\.)")


def strip_comment(line: str) -> str:
    """コードだけを残す: 行末コメント(文字列の外の ')と、文字列リテラルの中身を取り除く。Rem 行は空にする。

    文字列は引用符だけ残す("a.Select" → "")。VBA の "" (引用符のエスケープ)は
    開閉が 2 回起きるだけなので、そのまま扱える。
    """
    if re.match(r"(?i)^\s*Rem\b", line):
        return ""
    out = []
    in_str = False
    for ch in line:
        if ch == '"':
            in_str = not in_str
            out.append(ch)
        elif in_str:
            continue
        elif ch == "'":
            break
        else:
            out.append(ch)
    return "".join(out)


def lint_code(module: str, code_lines: list[str], kind: str = "StdModule") -> list[dict]:
    """1 モジュール分のコード行を検査する。(UTF-8 の検査は読み込み側で行う)"""
    code = "\n".join(code_lines)
    findings: list[dict] = []

    def add(rule: str, line: int | None = None, **extra):
        findings.append({"module": module, "line": line, "rule": rule,
                         "severity": RULES[rule][0], **extra})

    for f in preflight.scan_secrets(module, code):
        add(f["kind"], f["line"])
    for f in preflight.scan_non_cp932(module, code):
        add("non_cp932", f["line"], chars=f["chars"])
    # preflight_project と同じ基準: 標準モジュール・クラスモジュールだけが対象
    # (フォーム・シート・ThisWorkbook などの空のイベントハンドラまで警告すると雑音になる)
    if (kind in ("modules", "classes", "StdModule", "ClassModule")
            and any(l.strip() for l in code_lines) and not preflight.has_option_explicit(code)):
        add("no_option_explicit")
    for p in preflight.scan_procedures(module, code):
        if p["lines"] > preflight.LONG_PROC_LINES:
            add("long_procedure", p["start"], procedure=p["name"], lines=p["lines"])
    for no, line in enumerate(code_lines, start=1):
        body = strip_comment(line)
        if _RE_RESUME_NEXT.search(body):
            add("on_error_resume_next", no)
        if _RE_STOP.match(body):
            add("stop_statement", no)
        if _RE_SELECT.search(body):
            add("select_activate", no)
    return findings


def lint_folder(folder: Path) -> dict:
    folder = Path(folder)
    if not folder.is_dir():
        raise ValueError(f"フォルダが見つかりません: {folder}")
    findings: list[dict] = []
    checked: list[str] = []
    for sub, (pattern, has_header) in SUBDIRS.items():
        d = folder / sub
        if not d.is_dir():
            continue
        for path in sorted(d.glob(pattern)):
            module = path.stem
            raw = path.read_bytes()
            try:
                text = raw.decode("utf-8-sig")
            except UnicodeDecodeError:
                findings.append({"module": module, "line": None, "rule": "invalid_utf8",
                                 "severity": "error", "file": str(path)})
                checked.append(module)
                continue
            if has_header:
                _, code_lines = syncio.split_export(text)
            else:
                code_lines = syncio.code_only_lines(text)
            for f in lint_code(module, code_lines, sub):
                f["file"] = str(path)
                findings.append(f)
            checked.append(module)
    counts = {"error": 0, "warn": 0, "info": 0}
    for f in findings:
        counts[f["severity"]] += 1
    return {"folder": str(folder), "modules_checked": len(checked), "counts": counts, "findings": findings}


def render_text(report: dict, show_info: bool = True) -> str:
    out = [f"ソースチェック: {report['folder']}",
           f"  モジュール {report['modules_checked']} 件 / error {report['counts']['error']} / "
           f"warn {report['counts']['warn']} / info {report['counts']['info']}"]
    by_rule: dict[str, list[dict]] = {}
    for f in report["findings"]:
        by_rule.setdefault(f["rule"], []).append(f)
    for rule in sorted(by_rule, key=lambda r: (-SEVERITY_ORDER[RULES[r][0]], r)):
        sev, desc = RULES[rule]
        if sev == "info" and not show_info:
            continue
        items = by_rule[rule]
        out.append(f"\n[{sev}] {rule}: {desc}  ({len(items)} 件)")
        for f in items[:50]:
            loc = f"{f['module']}" + (f":{f['line']}" if f.get("line") else "")
            extra = ""
            if "procedure" in f:
                extra = f"  {f['procedure']} ({f['lines']} 行)"
            out.append(f"  - {loc}{extra}")
        if len(items) > 50:
            out.append(f"  …ほか {len(items) - 50} 件")
    if not report["findings"]:
        out.append("\n指摘はありません。")
    return "\n".join(out)


def exit_code(report: dict, fail_on: str) -> int:
    if fail_on == "never":
        return 0
    level = SEVERITY_ORDER[fail_on]
    return 1 if any(SEVERITY_ORDER[f["severity"]] >= level for f in report["findings"]) else 0


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="書き出した VBA ソースフォルダの静的チェック")
    ap.add_argument("folder", help="export_project の出力フォルダ")
    ap.add_argument("--json", action="store_true", help="JSON で出力する")
    ap.add_argument("--fail-on", choices=["error", "warn", "never"], default="error",
                    help="この重大度以上の指摘があれば終了コード 1(既定 error)")
    ap.add_argument("--no-info", action="store_true", help="info を表示しない")
    args = ap.parse_args(argv)
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except Exception:
            pass
    try:
        report = lint_folder(Path(args.folder))
    except ValueError as e:
        print(str(e), file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(render_text(report, show_info=not args.no_info))
    return exit_code(report, args.fail_on)


if __name__ == "__main__":
    sys.exit(main())
