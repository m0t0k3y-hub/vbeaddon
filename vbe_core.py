"""VBE (VBIDE) 読み取り専用コア。

MCP 非依存。app (Excel.Application COM オブジェクト) を受け取って動く。
"""
from __future__ import annotations

import hashlib

import win32com.client

# vbext_ComponentType
COMPONENT_TYPES = {
    1: "StdModule",
    2: "ClassModule",
    3: "MSForm",
    11: "ActiveXDesigner",
    100: "Document",
}

MAX_LINES_DEFAULT = 500


def normalize_newlines(s: str) -> str:
    return s.replace("\r\n", "\n").replace("\r", "\n")


def code_hash(code: str) -> str:
    """モジュール全文のハッシュ(改行を \\n に正規化)。競合検知(base_hash)に使う。"""
    return hashlib.sha256(normalize_newlines(code).encode("utf-8")).hexdigest()[:16]


def read_all_code(comp) -> str:
    """CodeModule の全文(行は \\n 区切りに正規化。末尾の空行も保持)。"""
    cm = comp.CodeModule
    n = cm.CountOfLines
    return normalize_newlines(cm.Lines(1, n)) if n > 0 else ""


def lines_of(comp) -> list[str]:
    """CodeModule の行リスト(行数 0 のモジュールは空リスト)。"""
    cm = comp.CodeModule
    n = cm.CountOfLines
    return [] if n == 0 else normalize_newlines(cm.Lines(1, n)).split("\n")


def splice_exact(comp, start: int, delete_count: int, new_lines: list[str], expected: list[str]):
    """start から delete_count 行を消して new_lines を挿入し、結果が expected と一致するよう整える。

    VBE は挿入ブロックの直後に空行を 1 つ足すことがある(行継続を含むコード等で確認)。
    その場合は余分な空行だけを取り除く。戻り値:
      []                          完全一致
      ["fixed_extra_blank"]       余分な空行を取り除いて一致
      [..., "case_adjusted"]      VBE が識別子の大文字小文字を自動調整(英字の大小のみの差)
      None                        上記で説明できない不一致(呼び出し側で巻き戻すこと)
    """
    cm = comp.CodeModule
    if delete_count > 0:
        cm.DeleteLines(start, delete_count)
    if new_lines:  # InsertLines("") は空行を 1 行入れてしまうので 0 行のときは呼ばない
        cm.InsertLines(start, "\r\n".join(new_lines))

    def same(a, b):  # (完全一致, 大文字小文字を無視して一致)
        return a == b, "\n".join(a).casefold() == "\n".join(b).casefold()

    flags: list[str] = []
    actual = lines_of(comp)
    exact, ci = same(actual, expected)
    if exact:
        return flags
    p = start - 1 + len(new_lines)  # 挿入ブロックの直後(0 始まり)
    if len(actual) == len(expected) + 1 and p < len(actual) and actual[p] == "":
        trimmed = actual[:p] + actual[p + 1 :]
        t_exact, t_ci = same(trimmed, expected)
        if t_exact or t_ci:
            cm.DeleteLines(p + 1, 1)
            flags.append("fixed_extra_blank")
            actual, exact, ci = trimmed, t_exact, t_ci
            if exact:
                return flags
    if ci:
        flags.append("case_adjusted")
        return flags
    return None


def find_component(vbp, module: str):
    try:
        return vbp.VBComponents(module)
    except Exception as e:
        names = [c.Name for c in vbp.VBComponents]
        raise ValueError(f"モジュール '{module}' が見つかりません。候補: {names}") from e


# ---------------------------------------------------------------- ホスト(Office アプリ)の差

# key: ホスト名 / progid: COM のクラス名 / collection: 開いている文書の集合 /
# label: 文書の呼び方 / app_name: Application.Name(言語に依存しない英語名)
HOSTS = {
    "excel": {"progid": "Excel.Application", "collection": "Workbooks", "label": "ブック",
              "app_name": "Microsoft Excel", "display": "Excel"},
    "word": {"progid": "Word.Application", "collection": "Documents", "label": "文書",
             "app_name": "Microsoft Word", "display": "Word"},
    "powerpoint": {"progid": "PowerPoint.Application", "collection": "Presentations",
                   "label": "プレゼンテーション", "app_name": "Microsoft PowerPoint", "display": "PowerPoint"},
    "access": {"progid": "Access.Application", "collection": None, "label": "データベース",
               "app_name": "Microsoft Access", "display": "Access"},
}


def normalize_host(host: str | None) -> str:
    h = (host or "excel").strip().lower()
    if h not in HOSTS:
        raise ValueError(f"host は {' / '.join(HOSTS)} のいずれかです(指定: {host!r})")
    return h


def get_running_app(host: str = "excel"):
    """起動中の Office アプリに接続する。なければ分かりやすいエラーにする。"""
    h = HOSTS[normalize_host(host)]
    try:
        return win32com.client.GetActiveObject(h["progid"])
    except Exception as e:  # pywintypes.com_error
        raise RuntimeError(
            f"起動中の {h['display']} が見つかりません。{h['display']} を開いてから再実行してください。"
        ) from e


def get_running_excel():
    """後方互換。起動中の Excel に接続する。"""
    return get_running_app("excel")


def host_of(app) -> str:
    """接続済みアプリのホスト名を、Application.Name から判定する(言語に依存しない英語名)。"""
    try:
        name = str(app.Name)
    except Exception:
        return "excel"
    for key, h in HOSTS.items():
        if h["app_name"] in name:
            return key
    return "excel"


def host_info(app) -> dict:
    return HOSTS[host_of(app)]


def host_pid(app) -> int:
    """ホストのプロセス ID。全ホスト共通の VBE のメインウィンドウから求める
    (ホスト固有の Hwnd プロパティは Word/Access で形が違い、非表示でも確実に取れるとは限らない)。"""
    import win32process
    return win32process.GetWindowThreadProcessId(app.VBE.MainWindow.HWnd)[1]


class AccessDoc:
    """Access の「現在のデータベース」を、他ホストの文書オブジェクトと同じ形で扱うための薄い包み。

    Access には文書の集合がなく、開けるデータベースは 1 つ。
    """

    def __init__(self, app):
        self._app = app

    @property
    def Name(self):
        return self._app.CurrentProject.Name

    @property
    def FullName(self):
        return self._app.CurrentProject.FullName

    @property
    def Path(self):
        return self._app.CurrentProject.Path

    @property
    def ReadOnly(self):
        return False

    @property
    def VBProject(self):
        full = self.FullName.lower()
        projects = self._app.VBE.VBProjects
        for p in projects:
            try:
                if p.FileName.lower() == full:
                    return p
            except Exception:
                continue
        return self._app.VBE.ActiveVBProject


def documents(app) -> list:
    """開いている文書(ブック/文書/プレゼンテーション/データベース)の一覧。"""
    h = host_info(app)
    if h["collection"] is None:  # Access
        try:
            if not app.CurrentProject.Name:
                return []
        except Exception:
            return []
        return [AccessDoc(app)]
    return list(getattr(app, h["collection"]))


def is_readonly(doc) -> bool:
    try:
        return bool(doc.ReadOnly)
    except Exception:
        return False


def _vbproject_of(wb):
    try:
        return wb.VBProject
    except Exception as e:
        raise RuntimeError(
            "VBProject にアクセスできません。そのアプリの「トラスト センター > マクロの設定 > "
            "VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」をオンにしてください"
            "(Excel・Word・PowerPoint・Access ごとに別の設定です)。"
        ) from e


def _find_workbook(app, workbook: str):
    docs = documents(app)
    for wb in docs:
        if wb.Name.lower() == workbook.lower():
            return wb
    label = host_info(app)["label"]
    names = [wb.Name for wb in docs]
    raise ValueError(f"{label} '{workbook}' が見つかりません。開いている{label}: {names}")


def list_projects(app) -> list[dict]:
    result = []
    for wb in documents(app):
        info = {"workbook": wb.Name, "path": wb.FullName}
        try:
            vbp = wb.VBProject
            info["vbproject_name"] = vbp.Name
            info["protected"] = vbp.Protection != 0  # 1 = vbext_pp_locked
            info["component_count"] = vbp.VBComponents.Count
        except Exception:
            info["vbproject_name"] = None
            info["error"] = "VBProject にアクセス不可(信頼設定 or 未対応形式)"
        result.append(info)
    return result


def list_modules(app, workbook: str) -> list[dict]:
    wb = _find_workbook(app, workbook)
    vbp = _vbproject_of(wb)
    result = []
    for comp in vbp.VBComponents:
        cm = comp.CodeModule
        result.append(
            {
                "name": comp.Name,
                "type": COMPONENT_TYPES.get(comp.Type, str(comp.Type)),
                "line_count": cm.CountOfLines,
            }
        )
    return result


def read_module(
    app,
    workbook: str,
    module: str,
    start_line: int = 1,
    line_count: int | None = None,
) -> dict:
    wb = _find_workbook(app, workbook)
    vbp = _vbproject_of(wb)
    try:
        comp = vbp.VBComponents(module)
    except Exception as e:
        names = [c.Name for c in vbp.VBComponents]
        raise ValueError(f"モジュール '{module}' が見つかりません。候補: {names}") from e

    cm = comp.CodeModule
    total = cm.CountOfLines
    mod_hash = code_hash(read_all_code(comp))  # 範囲指定でも「全文」のハッシュ
    if total == 0:
        return {
            "module": module, "total_lines": 0, "start_line": 1, "end_line": 0,
            "code": "", "hash": mod_hash,
        }

    start = max(1, start_line)
    if line_count is None:
        line_count = MAX_LINES_DEFAULT
    count = max(0, min(line_count, total - start + 1))
    code = cm.Lines(start, count) if count > 0 else ""
    return {
        "module": module,
        "total_lines": total,
        "start_line": start,
        "end_line": start + count - 1,
        "truncated": (start + count - 1) < total,
        "hash": mod_hash,
        "code": code,
    }
