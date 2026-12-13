"""preflight_project: 管理に入れる前の健全性チェック(読み取り専用)。

- スキャナ関数(scan_*)は文字列だけを扱う純粋関数。Excel なしでテストできる。
- preflight() が COM 経由でコードを集めてスキャナに渡す。

注意: 検出した秘密情報の「値」は結果に含めない(モジュール名・行番号・種別のみ)。
"""
from __future__ import annotations

import re

import vbe_core

MAX_FINDINGS_PER_KIND = 30  # 種別ごとの報告上限(出力肥大化の防止)
LONG_PROC_LINES = 200

# ---- 純粋なスキャナ ----------------------------------------------------

# 型宣言つきの定数・変数( Const PASSWORD As String = "..." )も対象にするため、名前と = の間の `As 型` を許す。
# (許さないと、VBA で最も典型的な書き方を見逃す)
_AS_TYPE = r"(?:\s+As\s+[\w.]+)?"
# 名前の途中に含まれる場合(DB_PASSWORD, dbPassword, strPwd)も対象にする。ただし `pass` は
# bypass / Passage のような別の語を拾うので、名前の先頭にあるときだけ。
_RE_PASSWORD_LITERAL = re.compile(
    r'(?i)\b(?:\w*(?:password|passwd|pwd)|pass)\w*' + _AS_TYPE + r'\s*=\s*"[^"]+"'
)
_RE_PASSWORD_IN_STRING = re.compile(r"(?i)\b(?:password|pwd)\s*=\s*[^;\"'\s]+")
_RE_CONN_STRING = re.compile(
    r"(?i)\b(?:provider|data source|server|driver|dsn|uid|user id)\s*="
)
_RE_EMAIL = re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]+")
_RE_TOKEN_LITERAL = re.compile(
    r'(?i)\b\w*(?:api[_-]?key|secret|token|bearer)\w*' + _AS_TYPE + r'\s*[=:]\s*"[^"]{8,}"'
)

_RE_PROC_START = re.compile(
    r"(?im)^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?"
    r"(Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)"
)
_RE_PROC_END = re.compile(r"(?im)^\s*End\s+(Sub|Function|Property)\b")


def _inside_quotes(line: str, pos: int) -> bool:
    """行内の位置 pos が文字列リテラルの中か(" の個数の偶奇で判定)。"""
    return line[:pos].count('"') % 2 == 1


def scan_secrets(module: str, code: str) -> list[dict]:
    """秘密情報・個人情報らしき直書き候補を返す(値は含めない)。"""
    findings: list[dict] = []
    for no, line in enumerate(code.splitlines(), start=1):
        kinds = []
        if _RE_PASSWORD_LITERAL.search(line):
            kinds.append("password_literal")
        else:
            for m in _RE_PASSWORD_IN_STRING.finditer(line):
                if _inside_quotes(line, m.start()):
                    kinds.append("password_in_string")
                    break
        for m in _RE_CONN_STRING.finditer(line):
            if _inside_quotes(line, m.start()):
                kinds.append("connection_string")
                break
        if _RE_TOKEN_LITERAL.search(line):
            kinds.append("token_literal")
        if _RE_EMAIL.search(line):
            kinds.append("email")
        for k in kinds:
            findings.append({"module": module, "line": no, "kind": k})
    return findings


def _cp932_roundtrips(ch: str) -> bool:
    """cp932 に変換して戻したとき、同じ文字になるか。

    Python の cp932 は、波ダッシュ U+301C を 0x8160 に変換でき、戻すと全角チルダ U+FF5E になる
    (他にも − U+2212 → U+FF0D、‖ U+2016 → U+2225 など)。エンコードは通るが、VBE との往復で
    別の文字に変わるので、「表せない文字」と同じ扱いにする。
    """
    try:
        return ch.encode("cp932").decode("cp932") == ch
    except UnicodeError:
        return False


def scan_non_cp932(module: str, code: str) -> list[dict]:
    """cp932(Shift-JIS)で表現できない、または往復すると別の文字に変わる文字の位置を返す。"""
    findings: list[dict] = []
    for no, line in enumerate(code.splitlines(), start=1):
        if all(_cp932_roundtrips(ch) for ch in set(line)):
            continue
        chars = sorted({f"U+{ord(ch):04X}" for ch in line if not _cp932_roundtrips(ch)})
        findings.append({"module": module, "line": no, "chars": chars})
    return findings


def scan_procedures(module: str, code: str) -> list[dict]:
    """プロシージャごとの行数を返す(開始〜End まで)。"""
    lines = code.splitlines()
    procs = []
    current = None
    for no, line in enumerate(lines, start=1):
        if current is None:
            m = _RE_PROC_START.match(line)
            if m:
                current = {"module": module, "name": m.group(2), "start": no}
        else:
            if _RE_PROC_END.match(line):
                current["lines"] = no - current["start"] + 1
                procs.append(current)
                current = None
    return procs


def has_option_explicit(code: str) -> bool:
    return re.search(r"(?im)^\s*Option\s+Explicit\b", code) is not None


# ---- COM を使う部分 ----------------------------------------------------


def _read_all(comp) -> str:
    cm = comp.CodeModule
    n = cm.CountOfLines
    return cm.Lines(1, n) if n > 0 else ""


def _references(vbp) -> list[dict]:
    refs = []
    for r in vbp.References:
        item = {"name": r.Name, "builtin": bool(r.BuiltIn)}
        try:
            item["broken"] = bool(r.IsBroken)
        except Exception:
            item["broken"] = True
        try:
            item["description"] = r.Description
        except Exception:
            item["description"] = None
        refs.append(item)
    return refs


def _cap(items: list, kind: str, notes: list[str]) -> list:
    if len(items) > MAX_FINDINGS_PER_KIND:
        notes.append(f"{kind}: {len(items)} 件中 {MAX_FINDINGS_PER_KIND} 件のみ表示")
        return items[:MAX_FINDINGS_PER_KIND]
    return items


def preflight(app, workbook: str) -> dict:
    wb = vbe_core._find_workbook(app, workbook)
    report: dict = {"workbook": wb.Name, "readonly_check": True}

    try:
        vbp = wb.VBProject
        protected = vbp.Protection != 0
    except Exception:
        report["status"] = "blocked"
        report["reason"] = (
            "VBProject にアクセスできません(信頼設定がオフ、または VBA プロジェクトが無いブック)。"
        )
        return report

    if protected:
        report["status"] = "blocked"
        report["reason"] = "VBA プロジェクトがパスワード保護されています。読み書きできません。"
        return report

    by_type: dict[str, int] = {}
    modules, forms = [], []
    secrets, non_cp932, no_option_explicit = [], [], []
    long_procs: list[dict] = []
    total_lines = 0

    for comp in vbp.VBComponents:
        tname = vbe_core.COMPONENT_TYPES.get(comp.Type, str(comp.Type))
        by_type[tname] = by_type.get(tname, 0) + 1
        code = _read_all(comp)
        nlines = comp.CodeModule.CountOfLines
        total_lines += nlines
        modules.append({"name": comp.Name, "type": tname, "lines": nlines})
        if tname == "MSForm":
            forms.append(comp.Name)

        secrets += scan_secrets(comp.Name, code)
        non_cp932 += scan_non_cp932(comp.Name, code)
        if tname in ("StdModule", "ClassModule") and nlines > 0 and not has_option_explicit(code):
            no_option_explicit.append(comp.Name)
        long_procs += [p for p in scan_procedures(comp.Name, code) if p["lines"] >= LONG_PROC_LINES]

    refs = _references(vbp)
    broken_refs = [r["name"] for r in refs if r["broken"]]

    notes: list[str] = []
    secrets = _cap(secrets, "secrets", notes)
    non_cp932 = _cap(non_cp932, "non_cp932", notes)

    warnings = []
    if broken_refs:
        warnings.append(f"参照設定の欠落: {broken_refs}")
    if non_cp932:
        warnings.append("cp932 で表現できない文字を含むコードがある(UTF-8⇔cp932 変換で欠落しうる)")
    if secrets:
        warnings.append("パスワード・接続文字列・メールアドレス等の直書き候補がある")
    if forms:
        warnings.append(
            f"フォーム {len(forms)} 件(.frx はバイナリのまま扱う。デザインは編集対象外)"
        )

    report.update(
        {
            "status": "warn" if warnings else "ok",
            "summary": {
                "module_count": len(modules),
                "total_lines": total_lines,
                "by_type": by_type,
            },
            "forms": forms,
            "references": refs,
            "findings": {
                "secrets": secrets,
                "non_cp932": non_cp932,
                "no_option_explicit": no_option_explicit,
                "long_procedures": long_procs,
            },
            "warnings": warnings,
            "notes": notes,
            "modules": modules,
        }
    )
    return report
