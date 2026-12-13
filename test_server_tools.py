"""MCP ツール層のテスト。

A. 承認モード(VBE_MODE)ごとの公開ツール(別プロセスのサーバーを起動して確認。Excel には触れない)
B. ツール経由の呼び出し(サーバーをプロセス内で動かし、接続先をテスト用 Excel のブックに固定する)

使い方: uv run python test_server_tools.py <作業フォルダ>
"""
from __future__ import annotations

import asyncio
import json
import os
import shutil
import sys
from pathlib import Path

import win32com.client
from mcp import Client, StdioServerParameters

from testutil import Checker, isolated_excel

C = Checker()
check = C.check

READ_TOOLS = {"list_projects", "list_modules", "read_module", "preflight_project", "list_snapshots", "sync_status",
              "get_references"}
# コードもブックも変更しないので readonly でも公開する(VBE のカーソル移動・一時表示のみ)
VERIFY_TOOLS = {"compile_project"}
WRITE_TOOLS = {"replace_lines", "insert_lines", "delete_lines", "create_module", "delete_module", "restore_snapshot",
               "export_project", "import_modules", "run_macro"}


async def list_tools_with_env(env: dict):
    server = StdioServerParameters(command=sys.executable, args=["server.py"], env=env)
    async with Client(server) as client:
        return (await client.list_tools()).tools


def part_a():
    print("== A. 承認モードごとの公開ツール")
    for mode in ("readonly", "confirm", "auto"):
        tools = asyncio.run(asyncio.wait_for(list_tools_with_env({"VBE_MODE": mode}), 60))
        names = {t.name for t in tools}
        if mode == "readonly":
            check("readonly: 読み取り系 + コンパイルのみ公開", names == READ_TOOLS | VERIFY_TOOLS, str(sorted(names)))
            check("readonly: run_macro は公開されない", "run_macro" not in names)
        else:
            check(f"{mode}: 読み取り系 + コンパイル + 書き込み系を公開",
                  names == READ_TOOLS | VERIFY_TOOLS | WRITE_TOOLS, str(sorted(names)))
    ann = {t.name: t.annotations for t in tools}
    check("注釈: 読み取り系は read_only", all(ann[n].read_only_hint for n in READ_TOOLS))
    check("注釈: 書き込み系は read_only でない", all(not ann[n].read_only_hint for n in WRITE_TOOLS))
    check("注釈: 上書き・削除系は destructive",
          all(ann[n].destructive_hint for n in ("replace_lines", "delete_lines", "delete_module", "restore_snapshot",
                                                "export_project", "import_modules", "run_macro")))
    check("注釈: compile_project は非破壊(destructive でない)", not ann["compile_project"].destructive_hint)
    check("注釈: 追加系は destructive でない", not ann["insert_lines"].destructive_hint and not ann["create_module"].destructive_hint)
    # dry_run の既定値と base_hash の必須性がスキーマに出ているか
    schema = {t.name: t.input_schema for t in tools}
    check("replace_lines: base_hash は必須、dry_run は任意",
          "base_hash" in schema["replace_lines"]["required"] and "dry_run" not in schema["replace_lines"]["required"])

    # 不正なモードでは起動に失敗する(黙って緩いモードで動かない)
    try:
        asyncio.run(asyncio.wait_for(list_tools_with_env({"VBE_MODE": "yolo"}), 60))
        check("不正な VBE_MODE は起動失敗", False, "起動できてしまった")
    except Exception:
        check("不正な VBE_MODE は起動失敗", True)


async def call(client, name, args):
    """プロトコル経由(プロセス内クライアント)で呼ぶ。ツール内の例外は is_error=True の結果になる。"""
    r = await client.call_tool(name, args)
    text = "".join(c.text for c in r.content if hasattr(c, "text"))
    return r.is_error, text


def part_b(workdir: str):
    print("== B. ツール経由の呼び出し(プロセス内サーバー)")
    work = Path(workdir)
    shutil.rmtree(work, ignore_errors=True)
    work.mkdir(parents=True)
    path = work / "tools_test.xlsm"
    W = path.name

    os.environ["VBE_MODE"] = "confirm"
    os.environ["VBE_HISTORY"] = "folder"
    import server
    import vbe_core

    with isolated_excel() as app:
        wb = app.Workbooks.Add()
        comp = wb.VBProject.VBComponents.Add(1)
        comp.Name = "modT"
        cm = comp.CodeModule
        cm.DeleteLines(1, cm.CountOfLines)
        cm.InsertLines(1, "Option Explicit\r\n\r\nPublic Sub A()\r\n    Debug.Print 1\r\nEnd Sub")
        wb.SaveAs(str(path), 52)

        # 接続先を、このテスト用ブックを持つ Excel に固定(ユーザーの Excel を拾わない)。
        # ワーカースレッドから使うので、スレッドごとに GetObject で取り直す。
        vbe_core.get_running_app = lambda host="excel": win32com.client.GetObject(str(path)).Application

        async def run():
            async with Client(server.mcp) as client:
                await run_calls(client)

        async def run_calls(client):
            ok, text = await call(client, "read_module", {"workbook": W, "module": "modT"})
            check("tool read_module", not ok and "hash" in text, text[:200])
            h = json.loads(text)["hash"]

            ok, text = await call(client, "replace_lines", {
                "workbook": W, "module": "modT", "start_line": 4, "end_line": 4,
                "new_code": "    Debug.Print 2", "base_hash": h, "dry_run": True})
            r = json.loads(text)
            check("tool replace_lines dry_run", not ok and r["applied"] is False and "+    Debug.Print 2" in r["diff"], text[:200])

            ok, text = await call(client, "replace_lines", {
                "workbook": W, "module": "modT", "start_line": 4, "end_line": 4,
                "new_code": "    Debug.Print 2", "base_hash": h})
            r = json.loads(text)
            check("tool replace_lines 適用", not ok and r["applied"] is True, text[:200])
            sid = r["snapshot"]["id"]

            ok, text = await call(client, "replace_lines", {
                "workbook": W, "module": "modT", "start_line": 4, "end_line": 4,
                "new_code": "X", "base_hash": h})  # 古い hash
            check("tool: 競合はエラーとして返る(メッセージ付き)", ok and "読み直して" in text, text[:200])

            # 案内メッセージ(v2 では ToolError にしないと汎用メッセージに置き換わる)が届くこと
            ok, text = await call(client, "read_module", {"workbook": W, "module": "nope"})
            check("tool: モジュール未発見は候補付きメッセージで届く", ok and "候補" in text and "modT" in text, text[:200])
            ok, text = await call(client, "read_module", {"workbook": "nothing.xlsm", "module": "modT"})
            check("tool: ブック未発見は開いているブック名つきで届く", ok and "開いているブック" in text, text[:200])
            ok, text = await call(client, "replace_lines", {
                "workbook": W, "module": "modT", "start_line": 9, "end_line": 1,
                "new_code": "x", "base_hash": h})
            check("tool: 範囲エラーのメッセージが届く", ok and "行範囲が不正" in text, text[:200])
            ok, text = await call(client, "replace_lines", {
                "workbook": W, "module": "modT", "start_line": 1, "end_line": 1,
                "new_code": "' 😀", "base_hash": h})
            check("tool: cp932 エラーのメッセージが届く", ok and "cp932" in text, text[:200])
            ok, text = await call(client, "replace_lines", {"workbook": W, "module": "modT"})
            check("tool: 必須引数の欠落はエラー", ok, text[:200])

            ok, text = await call(client, "list_snapshots", {"workbook": W})
            snaps = json.loads(text)
            check("tool list_snapshots", not ok and snaps and snaps[0]["id"] == sid, text[:200])

            ok, text = await call(client, "restore_snapshot", {"workbook": W, "snapshot_id": sid})
            r = json.loads(text)
            check("tool restore_snapshot: verified", not ok and r["verified"] is True, text[:300])

            ok, text = await call(client, "read_module", {"workbook": W, "module": "modT"})
            check("復元後のハッシュが元と一致", json.loads(text)["hash"] == h)

            ok, text = await call(client, "create_module", {"workbook": W, "name": "modNew", "code": "' new"})
            check("tool create_module", not ok and json.loads(text)["applied"] is True, text[:200])

            # ---- Phase 2 のツール ----
            folder = str(work / "repo" / "src" / "ToolsTest")
            ok, text = await call(client, "sync_status", {"workbook": W, "folder": folder})
            r = json.loads(text) if not ok else {}
            check("tool sync_status: 空フォルダは全件 vbe_only", not ok and set(r["summary"]) == {"vbe_only"}, text[:200])
            ok, text = await call(client, "sync_status", {"workbook": W, "folder": "relative\\path"})
            check("tool: 相対パスは案内つきで拒否", ok and "絶対パス" in text, text[:200])
            ok, text = await call(client, "export_project", {"workbook": W, "folder": folder})
            r = json.loads(text) if not ok else {}
            check("tool export_project", not ok and len(r["written"]) >= 3 and not r["skipped"], text[:200])
            ok, text = await call(client, "sync_status", {"workbook": W, "folder": folder})
            check("tool sync_status: export 後は全件 clean", not ok and set(json.loads(text)["summary"]) == {"clean"}, text[:200])
            f = Path(folder) / "modules" / "modT.bas"
            f.write_text(f.read_text(encoding="utf-8").replace("Debug.Print 1", "Debug.Print 99"), encoding="utf-8")
            ok, text = await call(client, "import_modules", {"workbook": W, "folder": folder, "dry_run": True})
            r = json.loads(text) if not ok else {}
            check("tool import_modules dry_run", not ok and r["results"][0]["action"] == "would_replace_code"
                  and "+    Debug.Print 99" in r["results"][0]["diff"], text[:300])
            ok, text = await call(client, "import_modules", {"workbook": W, "folder": folder})
            r = json.loads(text) if not ok else {}
            check("tool import_modules 適用", not ok and r["results"][0]["action"] == "replaced_code" and r["snapshot"], text[:300])
            ok, text = await call(client, "read_module", {"workbook": W, "module": "modT"})
            check("tool: 取り込みが VBE に反映された", "Debug.Print 99" in json.loads(text)["code"])
            ok, text = await call(client, "import_modules", {"workbook": W, "folder": folder, "modules": ["nope"]})
            check("tool import_modules: 未知のモジュールは案内つきエラー", ok and "見つからない" in text, text[:200])

            ok, text = await call(client, "preflight_project", {"workbook": W})
            check("tool preflight_project", not ok and json.loads(text)["status"] in ("ok", "warn"), text[:200])

            # ---- Phase 3 のツール(ワーカースレッド上で COM マーシャリング・ダイアログ監視が動くこと) ----
            ok, text = await call(client, "get_references", {"workbook": W})
            r = json.loads(text) if not ok else {}
            check("tool get_references", not ok and r["count"] >= 1 and r["broken"] == [], text[:200])
            ok, text = await call(client, "compile_project", {"workbook": W})
            check("tool compile_project: 正常は ok", not ok and json.loads(text)["status"] in ("ok", "up_to_date"), text[:300])
            ok, text = await call(client, "run_macro", {"workbook": W, "macro": "modT.A"})
            r = json.loads(text) if not ok else {}
            check("tool run_macro: Sub を実行", not ok and r["status"] == "ok", text[:300])
            ok, text = await call(client, "run_macro", {"workbook": W, "macro": "bad name!"})
            check("tool run_macro: 不正なマクロ名は案内つきエラー", ok and "macro は" in text, text[:200])
            ok, text = await call(client, "create_module", {
                "workbook": W, "name": "modBroken", "code": "Option Explicit\nSub Z()\n    q = 1\nEnd Sub"})
            ok, text = await call(client, "compile_project", {"workbook": W})
            r = json.loads(text) if not ok else {}
            check("tool compile_project: エラーの位置が届く",
                  not ok and r["status"] == "error" and r["error"]["module"] == "modBroken" and r["error"]["line"] == 3
                  and r["error"]["source_line"].strip() == "q = 1",
                  text[:400])

        asyncio.run(run())
    return


def main(workdir: str) -> int:
    part_a()
    part_b(workdir)
    return C.finish()


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))

