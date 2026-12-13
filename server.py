"""VBE MCP サーバー(mcp v2)。

起動: uv run python server.py   (stdio)

対応ホスト: 全ツールの host 引数で切り替える(既定 excel)。
  excel / word / powerpoint / access。引数 workbook は、そのホストで開いている
  ブック名・文書名・プレゼンテーション名・データベース名(Access は現在のデータベース 1 つ)。
  VBA プロジェクトへのアクセス許可はアプリごとに別設定(各アプリのトラスト センター)。

環境変数:
  VBE_MODE         readonly | confirm(既定) | auto
                    readonly: 書き込み系ツールを公開しない。
                    confirm / auto: 書き込み系を公開。承認は Claude Code の権限設定で行う
                    (ask=都度確認 / allow=自動承認)。安全装置(スナップショット・base_hash)は常に有効。
  VBE_HISTORY       auto(既定) | folder | git     … スナップショットの保存方式
  VBE_HISTORY_DIR   履歴フォルダの親(省略時はブックのフォルダ)
  VBE_HISTORY_KEEP  保持するスナップショット数(既定 30)
"""
from __future__ import annotations

import functools
import json
import os
from contextlib import contextmanager
from pathlib import Path

import pythoncom
import pywintypes
from mcp.server.mcpserver import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp.types import ToolAnnotations

import edits
import history
import preflight
import syncio
import vbe_core
import verify

MODES = ("readonly", "confirm", "auto")

READ_ONLY = ToolAnnotations(read_only_hint=True, destructive_hint=False)
WRITE_SAFE = ToolAnnotations(read_only_hint=False, destructive_hint=False)  # 追加・作成のみ
WRITE_DESTRUCTIVE = ToolAnnotations(read_only_hint=False, destructive_hint=True)  # 上書き・削除


@contextmanager
def excel_app(host: str = "excel"):
    """ツール呼び出し 1 回ごとに COM を初期化し、終わったら解放する(名前は歴史的経緯。全ホスト共通)。

    v2 では同期ツールがワーカースレッドで実行され、呼び出しごとにスレッドが
    変わりうる。COM オブジェクトはスレッドをまたいで使えないので、
    その場で取得してその場で手放す。host: excel(既定) / word / powerpoint / access。
    """
    host = vbe_core.normalize_host(host)  # 不正な値は COM 初期化の前に拒否する
    pythoncom.CoInitialize()
    app = None
    try:
        app = vbe_core.get_running_app(host)
        yield app
    finally:
        app = None
        pythoncom.CoUninitialize()


def _json(obj) -> str:
    return json.dumps(obj, ensure_ascii=False, indent=2)


def _com_message(e: pywintypes.com_error) -> str:
    """COM エラーから、利用者に有用な説明文だけを取り出す(内部のスタック等は出さない)。"""
    detail = ""
    if len(e.args) > 2 and e.args[2]:
        detail = str(e.args[2][2] or "").strip()  # excepinfo の description
    return detail or str(e.args[1] if len(e.args) > 1 else "") or f"HRESULT {e.hresult:#x}"


def tool_errors(fn):
    """想定している失敗を ToolError に変換して、案内メッセージを Claude に届ける。

    mcp v2 では ToolError 以外の例外は内部情報保護のため汎用メッセージに置き換わり、
    「base_hash が古い」「ブックが見つからない(候補一覧)」等の案内が Claude から見えなくなる。
    想定外の例外はそのまま(汎用メッセージのまま)にする。
    """

    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        try:
            return fn(*args, **kwargs)
        except (ValueError, RuntimeError) as e:  # edits.ConflictError は ValueError の派生
            raise ToolError(str(e)) from e
        except pywintypes.com_error as e:
            raise ToolError(f"Excel(COM)でエラーが発生しました: {_com_message(e)}") from e

    return wrapper


def _folder(folder: str) -> Path:
    p = Path(folder)
    if not p.is_absolute():
        raise ValueError(f"folder は絶対パスで指定してください(指定: {folder!r})")
    return p


def get_mode() -> str:
    mode = os.environ.get("VBE_MODE", "confirm").strip().lower()
    if mode not in MODES:
        raise ValueError(f"VBE_MODE は {' / '.join(MODES)} のいずれか(指定: {mode!r})")
    return mode


def build_server() -> MCPServer:
    mode = get_mode()
    cfg = history.HistoryConfig.from_env()
    mcp = MCPServer("vbe")

    # ---- 読み取り系(どのモードでも公開) ----

    @mcp.tool(annotations=READ_ONLY)
    @tool_errors
    def list_projects(host: str = "excel") -> str:
        """起動中の Office アプリ(host: excel/word/powerpoint/access。既定 excel)で開いている
        ブック・文書・プレゼンテーション・データベースと、そのVBAプロジェクトの概要を返す。"""
        with excel_app(host) as app:
            return _json(vbe_core.list_projects(app))

    @mcp.tool(annotations=READ_ONLY)
    @tool_errors
    def list_modules(workbook: str, host: str = "excel") -> str:
        """指定ブック(例: 'Book1.xlsm')のモジュール一覧(名前・種別・行数)を返す。"""
        with excel_app(host) as app:
            return _json(vbe_core.list_modules(app, workbook))

    @mcp.tool(annotations=READ_ONLY)
    @tool_errors
    def read_module(
        workbook: str, module: str, start_line: int = 1, line_count: int | None = None,
        host: str = "excel",
    ) -> str:
        """モジュールのコードを返す(読み取り専用)。

        start_line は 1 始まり。line_count 省略時は最大 500 行。
        戻り値の hash はモジュール全文のハッシュで、書き込み系ツールの base_hash に渡す。
        """
        with excel_app(host) as app:
            return _json(vbe_core.read_module(app, workbook, module, start_line, line_count))

    @mcp.tool(annotations=READ_ONLY)
    @tool_errors
    def preflight_project(workbook: str, host: str = "excel") -> str:
        """ブックを Git/Claude 管理に入れる前の事前チェック(読み取り専用)。

        モジュール構成、フォーム、参照設定の欠落、cp932 で表せない文字、
        パスワード・接続文字列等の直書き候補、Option Explicit の有無、長大なプロシージャを返す。
        秘密情報の値そのものは返さない(モジュール名・行番号・種別のみ)。
        """
        with excel_app(host) as app:
            return _json(preflight.preflight(app, workbook))

    @mcp.tool(annotations=READ_ONLY)
    @tool_errors
    def list_snapshots(workbook: str, host: str = "excel") -> str:
        """変更前スナップショットの一覧(新しい順)を返す。"""
        with excel_app(host) as app:
            wb = vbe_core._find_workbook(app, workbook)
            return _json(history.list_snapshots(wb, cfg))

    @mcp.tool(annotations=READ_ONLY)
    @tool_errors
    def sync_status(workbook: str, folder: str, modules: list[str] | None = None, host: str = "excel") -> str:
        """VBE とソースフォルダ(folder)の差異を判定する(読み取り専用)。

        各モジュールの status:
          clean=一致 / vbe_changed=VBE 側だけ変更 / file_changed=フォルダ側だけ変更 /
          conflict=両方変更(または基準不明) / vbe_only=フォルダに無い / file_only=VBE に無い /
          kind_mismatch・file_invalid・unsupported=要確認
        design_changed=true は .frm/.cls のヘッダ(デザイン・属性)が違うこと(取り込みでは反映されない)。
        folder は絶対パス(例: C:\\work\\repo\\src\\MyBook)。
        """
        with excel_app(host) as app:
            wb = vbe_core._find_workbook(app, workbook)
            return _json(syncio.sync_status(wb, _folder(folder), modules))

    @mcp.tool(annotations=READ_ONLY)
    @tool_errors
    def get_references(workbook: str, host: str = "excel") -> str:
        """VBA プロジェクトの参照設定(ライブラリ)の一覧と、欠落(broken)の有無を返す(読み取り専用)。"""
        with excel_app(host) as app:
            return _json(verify.get_references(app, workbook))

    # コンパイルはコードもブックも変更しないので readonly でも公開する
    # (ただし VBE のカーソルがエラー位置へ移り、エラー時は VBE が一時的に表示されうる)。
    @mcp.tool(annotations=WRITE_SAFE)
    @tool_errors
    def compile_project(workbook: str, timeout_sec: float = 20.0, host: str = "excel") -> str:
        """VBA プロジェクトをコンパイルし、最初のエラー(メッセージ・モジュール・行・列)を返す。

        status: ok=成功 / error=コンパイルエラー / up_to_date=コンパイル済みで再実行不要 / timeout。
        表示されたエラーダイアログは自動で閉じる。コードとブックは変更しない。
        """
        with excel_app(host) as app:
            return _json(verify.compile_project(app, workbook, timeout_sec))

    if mode == "readonly":
        return mcp

    # ---- 書き込み系(confirm / auto のみ公開) ----
    # 共通ルール: base_hash は read_module で得た hash。読み取り後に変更されていれば拒否される。
    # dry_run=true なら何も変更せず、適用した場合の差分だけを返す。
    # すべて変更前にスナップショットを保存する。ブックは保存しない。

    @mcp.tool(annotations=WRITE_DESTRUCTIVE)
    @tool_errors
    def replace_lines(
        workbook: str, module: str, start_line: int, end_line: int,
        new_code: str, base_hash: str, dry_run: bool = False,
        host: str = "excel",
    ) -> str:
        """start_line〜end_line(1 始まり・両端含む)を new_code で置き換える。

        new_code の末尾の改行 1 つは無視される。空文字を渡すと該当行を削除する。
        cp932 で表せない文字(絵文字など)を含むと拒否される。
        """
        with excel_app(host) as app:
            return _json(edits.replace_lines(
                app, workbook, module, start_line, end_line, new_code, base_hash, dry_run, cfg))

    @mcp.tool(annotations=WRITE_SAFE)
    @tool_errors
    def insert_lines(
        workbook: str, module: str, before_line: int, code: str,
        base_hash: str, dry_run: bool = False,
        host: str = "excel",
    ) -> str:
        """before_line の直前に code を挿入する。末尾に追加するときは before_line=総行数+1。"""
        with excel_app(host) as app:
            return _json(edits.insert_lines(
                app, workbook, module, before_line, code, base_hash, dry_run, cfg))

    @mcp.tool(annotations=WRITE_DESTRUCTIVE)
    @tool_errors
    def delete_lines(
        workbook: str, module: str, start_line: int, end_line: int,
        base_hash: str, dry_run: bool = False,
        host: str = "excel",
    ) -> str:
        """start_line〜end_line(1 始まり・両端含む)を削除する。"""
        with excel_app(host) as app:
            return _json(edits.delete_lines(
                app, workbook, module, start_line, end_line, base_hash, dry_run, cfg))

    @mcp.tool(annotations=WRITE_SAFE)
    @tool_errors
    def create_module(
        workbook: str, name: str, kind: str = "standard", code: str = "", dry_run: bool = False,
        host: str = "excel",
    ) -> str:
        """標準モジュール(kind='standard')またはクラスモジュール(kind='class')を新規作成する。"""
        with excel_app(host) as app:
            return _json(edits.create_module(app, workbook, name, kind, code, dry_run, cfg))

    @mcp.tool(annotations=WRITE_DESTRUCTIVE)
    @tool_errors
    def delete_module(
        workbook: str, module: str, base_hash: str, dry_run: bool = False,
        host: str = "excel",
    ) -> str:
        """モジュールを削除する(ドキュメントモジュールは不可)。復元用の書き出しを保存してから削除する。"""
        with excel_app(host) as app:
            return _json(edits.delete_module(app, workbook, module, base_hash, dry_run, cfg))

    @mcp.tool(annotations=WRITE_DESTRUCTIVE)
    @tool_errors
    def restore_snapshot(
        workbook: str, snapshot_id: str, modules: list[str] | None = None,
        host: str = "excel",
    ) -> str:
        """スナップショットの時点へ復元する(現在の内容は上書きされる)。

        復元の直前の状態も別スナップショットとして保存する。modules を省略すると
        スナップショットに含まれるすべてのモジュールを復元する。
        """
        with excel_app(host) as app:
            wb = vbe_core._find_workbook(app, workbook)
            return _json(history.restore(wb, snapshot_id, cfg, modules))

    @mcp.tool(annotations=WRITE_DESTRUCTIVE)
    @tool_errors
    def export_project(
        workbook: str, folder: str, modules: list[str] | None = None, force: bool = False,
        host: str = "excel",
    ) -> str:
        """VBE のコードをソースフォルダへ書き出す(UTF-8)。VBE は変更しない。

        フォルダ側だけが変更されているモジュール(file_changed/conflict)は上書きしない
        (force=true で上書き)。.frx は、無い・デザインが変わった・サイズが違うときだけ書き出す。
        .gitattributes / .gitignore が無ければ作る。Git の add/commit は行わない。
        """
        with excel_app(host) as app:
            wb = vbe_core._find_workbook(app, workbook)
            return _json(syncio.export_project(wb, _folder(folder), modules, force))

    @mcp.tool(annotations=WRITE_DESTRUCTIVE)
    @tool_errors
    def import_modules(
        workbook: str, folder: str, modules: list[str] | None = None,
        dry_run: bool = False, force: bool = False,
        host: str = "excel",
    ) -> str:
        """ソースフォルダの変更を VBE へ取り込む。

        既定ではフォルダ側だけが変更された(file_changed)モジュールと、VBE に無い新規モジュール
        (file_only)が対象。既存モジュールは「コード部分だけ」を置き換える(デザイン・属性は反映しない)。
        取り込み前にスナップショットを保存する。dry_run=true なら差分を返すだけ。
        両方が変更されたモジュールは、modules で名指しして force=true にしたときだけ上書きする。
        """
        with excel_app(host) as app:
            wb = vbe_core._find_workbook(app, workbook)
            return _json(syncio.import_modules(wb, _folder(folder), cfg, modules, dry_run, force))

    @mcp.tool(annotations=WRITE_DESTRUCTIVE)
    @tool_errors
    def run_macro(
        workbook: str, macro: str, args: list[str | int | float | bool | None] | None = None,
        timeout_sec: float = 30.0,
        host: str = "excel",
    ) -> str:
        """ブックのマクロ(Sub/Function)を実際に実行する。マクロの副作用(セル・ファイル等)はそのまま起きる。

        macro は 'Proc' または 'Module.Proc'。Function の戻り値(status=ok のとき result)、
        実行時エラー(error.number / message)、実行中に出て自動で閉じたダイアログ(dialogs)を返す。
        ダイアログは自動で閉じる(エラー→「終了」、確認系→「キャンセル/いいえ」)。
        timeout_sec を超えても外から中断できない。その場合は Excel で Ctrl+Break を押してもらうこと。
        ブックは保存しない。スナップショットは取らない(コードは変更しないが、データは変わりうる)。
        """
        with excel_app(host) as app:
            return _json(verify.run_macro(app, workbook, macro, args, timeout_sec))

    return mcp


mcp = build_server()

if __name__ == "__main__":
    mcp.run(transport="stdio")
