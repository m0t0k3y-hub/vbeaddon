"""Phase 2: VBE とフォルダ(Git 管理用ソース)の同期。

フォルダ構成:
    <folder>/
        modules/    *.bas        標準モジュール   (VBE ネイティブ書き出しを UTF-8 化したもの)
        classes/    *.cls        クラスモジュール (同上)
        forms/      *.frm *.frx  フォーム         (.frm は UTF-8、.frx はバイナリのまま)
        documents/  *.cls        ブック/シート    (コード部分のみ。ヘッダなし)
        .vbe-sync.json           最後に同期した時点のコードのハッシュ(どちら側が変わったかの判定に使う)
        .gitattributes / .gitignore (無ければ作る)

方針:
  - ファイルは UTF-8(BOM なし・CRLF)。VBE に入れるときだけ cp932 に変換する。
  - 既存モジュールの取り込みは「コード部分だけ」を CodeModule 上で置き換える
    (ヘッダの属性・フォームのデザインは反映しない。変更があれば警告する)。
  - 新規モジュール(VBE に無い)は VBComponents.Import で取り込む(フォームは .frx と一緒に)。
  - .frx は再エクスポートのたびにバイト列が変わるため、ハッシュでは比較しない。
    「ファイルが無い / .frm のデザイン部分が変わった / サイズが違う」ときだけ書き出す。
"""
from __future__ import annotations

import json
import re
import shutil
import tempfile
from datetime import datetime
from pathlib import Path

import edits
import history
import vbe_core

STATE_NAME = ".vbe-sync.json"
FOLDERS = {
    "StdModule": ("modules", ".bas"),
    "ClassModule": ("classes", ".cls"),
    "MSForm": ("forms", ".frm"),
    "Document": ("documents", ".cls"),
}
FOLDER_TO_KIND = {v[0]: k for k, v in FOLDERS.items()}
ATTR_RE = re.compile(r"^Attribute\s+\S")
# メンバー属性(例: Attribute btnOK.VB_VarHelpID = -1 / Attribute Foo.VB_Description = "...")。
# 書き出しファイルのコード部分に混ざるが、VBE が隠しているメタ情報で CodeModule の行には存在しない。
# コードとして取り込むと壊れるので、コード行からは除外する(新規作成の Import では原文のまま使う)。
MEMBER_ATTR_RE = re.compile(r"^Attribute\s+[A-Za-z_]\w*\.VB_\w+\s*=")

GITATTRIBUTES = """\
# vbe-mcp が生成。.frx はバイナリ(再エクスポートのたびにバイト列が変わるので、差分は変更の目安にならない)
*.frx binary
*.bas text eol=crlf
*.cls text eol=crlf
*.frm text eol=crlf
"""
GITIGNORE = """\
# vbe-mcp が生成
.vbe-sync.json
*_vbe_history/
"""


# ---- 純粋関数 ---------------------------------------------------------


def split_export(text: str):
    """ネイティブ書き出しのテキストを (ヘッダ行, コード行) に分ける。

    末尾の終端改行 1 つは取り除く(VBE の行数と一致させるため)。
    ヘッダが見つからなければ (None, 全行)。
    """
    t = vbe_core.normalize_newlines(text)
    if t.endswith("\n"):
        t = t[:-1]
    lines = t.split("\n")
    first = next((i for i, ln in enumerate(lines) if ln.startswith("Attribute VB_Name")), None)
    if first is None:
        return None, lines
    end = first
    while end + 1 < len(lines) and ATTR_RE.match(lines[end + 1]):
        end += 1
    code = [ln for ln in lines[end + 1 :] if not MEMBER_ATTR_RE.match(ln)]
    return lines[: end + 1], code


def code_only_lines(text: str) -> list[str]:
    """ヘッダなしのコードファイル(ドキュメントモジュール)を行リストにする。空ファイルは 0 行。"""
    t = vbe_core.normalize_newlines(text)
    if t == "":
        return []
    if t.endswith("\n"):
        t = t[:-1]
    return t.split("\n")


def join_export(header: list[str], code: list[str]) -> str:
    return "\r\n".join(header + code) + "\r\n"


def lines_hash(lines: list[str]) -> str:
    return vbe_core.code_hash("\n".join(lines))


def decide_status(vbe_hash, file_hash, base_hash) -> str:
    """両方に存在するモジュールの状態。"""
    if vbe_hash == file_hash:
        return "clean"
    if base_hash is None:
        return "conflict"  # 差異があり、最後に同期した時点が不明
    if vbe_hash == base_hash:
        return "file_changed"
    if file_hash == base_hash:
        return "vbe_changed"
    return "conflict"


# ---- 状態ファイル ------------------------------------------------------


def _read_state(folder: Path, wb_name: str) -> dict:
    p = folder / STATE_NAME
    if not p.exists():
        return {"workbook": wb_name, "modules": {}}
    st = json.loads(p.read_text(encoding="utf-8"))
    if st.get("workbook") and st["workbook"].lower() != wb_name.lower():
        raise ValueError(
            f"このフォルダは別のブック('{st['workbook']}')用の同期状態を持っています"
            f"(今回: '{wb_name}')。別のフォルダを指定してください。"
        )
    st.setdefault("modules", {})
    return st


def _write_state(folder: Path, state: dict) -> None:
    (folder / STATE_NAME).write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")


def _set_base(state: dict, name: str, h: str) -> None:
    state["modules"][name] = {"hash": h, "synced": datetime.now().isoformat(timespec="seconds")}


# ---- 解析 --------------------------------------------------------------


def _read_text(path: Path) -> str:
    try:
        return path.read_bytes().decode("utf-8-sig")
    except UnicodeDecodeError as e:
        raise ValueError(f"{path.name} は UTF-8 ではありません。") from e


def _kind_of(comp) -> str:
    return vbe_core.COMPONENT_TYPES.get(comp.Type, str(comp.Type))


def _scan_files(folder: Path) -> tuple[dict, list[str]]:
    """フォルダ内のソースファイルを {小文字名: {...}} で返す。"""
    found: dict[str, dict] = {}
    warnings: list[str] = []
    for fname, kind in FOLDER_TO_KIND.items():
        d = folder / fname
        if not d.is_dir():
            continue
        ext = FOLDERS[kind][1]
        for p in sorted(d.iterdir()):
            if not (p.is_file() and p.suffix.lower() == ext):
                continue
            if not edits._NAME_RE.match(p.stem):
                warnings.append(f"{fname}/{p.name}: モジュール名として不正なため無視しました")
                continue
            key = p.stem.lower()
            if key in found:
                warnings.append(f"{fname}/{p.name}: 同名のファイルが {found[key]['folder']}/ にもあるため無視しました")
                continue
            found[key] = {"name": p.stem, "kind": kind, "folder": fname, "path": p}
    return found, warnings


def analyze(wb, folder: Path, tmp: Path, only: set[str] | None = None) -> tuple[dict, dict, list[str]]:
    """VBE とフォルダを突き合わせる。戻り値: (モジュールごとの情報, 状態ファイル, 警告)。

    情報の `_` で始まるキーは内部用(行リスト等)。tmp にはネイティブ書き出しを置く。
    """
    vbp = wb.VBProject
    state = _read_state(folder, wb.Name)
    files, warnings = _scan_files(folder)
    infos: dict[str, dict] = {}

    for comp in vbp.VBComponents:
        name = comp.Name
        if only is not None and name.lower() not in only:
            continue
        kind = _kind_of(comp)
        if kind not in FOLDERS:  # ActiveX デザイナ等は対象外
            infos[name] = {
                "module": name, "kind": kind, "in_vbe": True, "in_folder": False,
                "status": "unsupported", "design_changed": False,
                "detail": f"種別 {kind} は同期の対象外です",
            }
            files.pop(name.lower(), None)
            continue
        vlines = vbe_core.lines_of(comp)
        info = {
            "module": name, "kind": kind, "in_vbe": True, "in_folder": False,
            "vbe_hash": lines_hash(vlines), "_vbe_lines": vlines, "_comp": comp,
            "design_changed": False, "_vbe_text": None, "_vbe_header": None,
        }
        if kind != "Document":
            p = tmp / f"{name}{FOLDERS[kind][1]}"
            comp.Export(str(p))
            text = p.read_bytes().decode("cp932")
            hdr, _ = split_export(text)
            info["_vbe_text"], info["_vbe_header"] = text, hdr
            if kind == "MSForm":
                fx = p.with_suffix(".frx")
                info["_vbe_frx"] = fx if fx.exists() else None

        f = files.pop(name.lower(), None)
        base = state["modules"].get(name, {}).get("hash")
        info["base_hash"] = base
        if f is None:
            info["status"] = "vbe_only"
        else:
            info["in_folder"] = True
            info["file"] = str(f["path"])
            if f["kind"] != kind:
                info["status"] = "kind_mismatch"
                info["detail"] = f"VBE では {kind}、フォルダでは {f['folder']}/ にあります"
            else:
                try:
                    ftext = _read_text(f["path"])
                except ValueError as e:
                    info["status"], info["detail"] = "file_invalid", str(e)
                else:
                    if kind == "Document":
                        fhdr, flines = None, code_only_lines(ftext)
                    else:
                        fhdr, flines = split_export(ftext)
                    if kind != "Document" and fhdr is None:
                        info["status"] = "file_invalid"
                        info["detail"] = "ヘッダ(Attribute VB_Name)がありません"
                    else:
                        info["_file_lines"], info["_file_header"] = flines, fhdr
                        info["_file_text"] = ftext
                        info["file_hash"] = lines_hash(flines)
                        info["status"] = decide_status(info["vbe_hash"], info["file_hash"], base)
                        if kind != "Document" and fhdr != info["_vbe_header"]:
                            info["design_changed"] = True
                        if kind == "MSForm":
                            fx = f["path"].with_suffix(".frx")
                            vfx = info.get("_vbe_frx")
                            info["frx"] = {
                                "file_exists": fx.exists(),
                                "size_in_file": fx.stat().st_size if fx.exists() else None,
                                "size_in_vbe": vfx.stat().st_size if vfx else None,
                            }
        infos[name] = info

    # フォルダにだけあるもの
    for key, f in files.items():
        if only is not None and key not in only:
            continue
        info = {
            "module": f["name"], "kind": f["kind"], "in_vbe": False, "in_folder": True,
            "file": str(f["path"]), "status": "file_only", "design_changed": False,
            "base_hash": state["modules"].get(f["name"], {}).get("hash"),
        }
        try:
            ftext = _read_text(f["path"])
            if f["kind"] == "Document":
                fhdr, flines = None, code_only_lines(ftext)
            else:
                fhdr, flines = split_export(ftext)
                if fhdr is None:
                    info["status"], info["detail"] = "file_invalid", "ヘッダ(Attribute VB_Name)がありません"
            info["_file_lines"], info["_file_header"] = flines, fhdr
            info["_file_text"] = ftext
            info["file_hash"] = lines_hash(flines)
        except ValueError as e:
            info["status"], info["detail"] = "file_invalid", str(e)
        infos[f["name"]] = info
    return infos, state, warnings


def _public(info: dict) -> dict:
    return {k: v for k, v in info.items() if not k.startswith("_")}


def sync_status(wb, folder: Path, modules: list[str] | None = None) -> dict:
    only = {m.lower() for m in modules} if modules else None
    with tempfile.TemporaryDirectory(prefix="vbe_sync_") as t:
        infos, state, warnings = analyze(wb, folder, Path(t), only)
    counts: dict[str, int] = {}
    for i in infos.values():
        counts[i["status"]] = counts.get(i["status"], 0) + 1
    hints = []
    if counts.get("conflict"):
        hints.append("conflict: 両方が変更されています。どちらを正とするか決めてください(export_project / import_modules の force=true)。")
    if counts.get("vbe_changed") or counts.get("vbe_only"):
        hints.append("VBE 側の変更があります → export_project でフォルダへ反映できます。")
    if counts.get("file_changed") or counts.get("file_only"):
        hints.append("フォルダ側の変更があります → import_modules で VBE へ反映できます。")
    if any(i["design_changed"] for i in infos.values()):
        hints.append("design_changed: .frm/.cls のヘッダ(デザイン・属性)が VBE とフォルダで違います。取り込みでは反映されません(VBE 側を正としてエクスポートされます)。")
    return {
        "workbook": wb.Name, "folder": str(folder), "summary": counts,
        "modules": [_public(i) for i in sorted(infos.values(), key=lambda x: x["module"].lower())],
        "warnings": warnings, "hints": hints,
    }


# ---- エクスポート -------------------------------------------------------


def _write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(text.encode("utf-8"))


def export_project(wb, folder: Path, modules: list[str] | None = None, force: bool = False,
                   init_repo_files: bool = True) -> dict:
    """VBE → フォルダ。フォルダ側だけが変更されているモジュール(file_changed/conflict)は上書きしない。"""
    folder.mkdir(parents=True, exist_ok=True)
    only = {m.lower() for m in modules} if modules else None
    written, unchanged, skipped, frx_written = [], [], [], []

    with tempfile.TemporaryDirectory(prefix="vbe_exp_") as t:
        infos, state, warnings = analyze(wb, folder, Path(t), only)
        for name, info in sorted(infos.items(), key=lambda kv: kv[0].lower()):
            if not info["in_vbe"]:
                continue  # フォルダにだけあるファイルは触らない(削除もしない)
            st, kind = info["status"], info["kind"]
            if st == "unsupported":
                skipped.append({"module": name, "status": st, "reason": info.get("detail", "")})
                continue
            if st in ("file_changed", "conflict", "file_invalid") and not force:
                skipped.append({"module": name, "status": st,
                                "reason": "フォルダ側の変更を上書きしないためスキップ(上書きするなら force=true)"})
                continue
            if st == "kind_mismatch":
                skipped.append({"module": name, "status": st, "reason": info.get("detail", "")})
                continue

            fname, ext = FOLDERS[kind]
            target = folder / fname / f"{name}{ext}"
            need_frx = False
            if kind == "MSForm" and info.get("_vbe_frx"):
                fx = target.with_suffix(".frx")
                need_frx = (not fx.exists()) or info["design_changed"] or st in ("vbe_only", "file_invalid") \
                    or fx.stat().st_size != info["_vbe_frx"].stat().st_size

            needs_write = st in ("vbe_only", "vbe_changed", "file_changed", "conflict", "file_invalid") \
                or info["design_changed"] or need_frx
            if not needs_write:
                unchanged.append(name)
                _set_base(state, name, info["vbe_hash"])
                continue

            if kind == "Document":
                lines = info["_vbe_lines"]
                _write_text(target, ("\r\n".join(lines) + "\r\n") if lines else "")
            else:
                _write_text(target, info["_vbe_text"])
            if need_frx:
                shutil.copyfile(info["_vbe_frx"], target.with_suffix(".frx"))
                frx_written.append(name)
            written.append({"module": name, "status_before": st, "file": str(target)})
            _set_base(state, name, info["vbe_hash"])

    state["workbook"] = wb.Name
    _write_state(folder, state)

    created = []
    if init_repo_files:
        for fn, body in ((".gitattributes", GITATTRIBUTES), (".gitignore", GITIGNORE)):
            p = folder / fn
            if not p.exists():
                p.write_text(body, encoding="utf-8")
                created.append(fn)
    return {
        "workbook": wb.Name, "folder": str(folder), "written": written,
        "frx_written": frx_written, "unchanged": unchanged, "skipped": skipped,
        "created_repo_files": created, "warnings": warnings,
        "notes": ["Git 操作(add/commit)は Claude Code 側で行ってください。"],
    }


# ---- インポート ---------------------------------------------------------


def import_modules(wb, folder: Path, cfg: history.HistoryConfig, modules: list[str] | None = None,
                   dry_run: bool = False, force: bool = False) -> dict:
    """フォルダ → VBE。既定では file_changed / file_only(新規)だけを対象にする。"""
    vbp = wb.VBProject
    if vbp.Protection != 0:
        raise ValueError("VBA プロジェクトがパスワード保護されています。書き込みできません。")
    only = {m.lower() for m in modules} if modules else None
    results: list[dict] = []
    snap = None

    with tempfile.TemporaryDirectory(prefix="vbe_imp_") as t:
        tmp = Path(t)
        infos, state, warnings = analyze(wb, folder, tmp, only)

        if modules:
            missing = [m for m in modules if m.lower() not in {k.lower() for k in infos}]
            if missing:
                raise ValueError(f"VBE にもフォルダにも見つからないモジュール: {missing}")

        plan = []
        for name, info in sorted(infos.items(), key=lambda kv: kv[0].lower()):
            st = info["status"]
            explicit = only is not None
            if st in ("file_changed", "file_only"):
                plan.append(info)
            elif st == "clean":
                if explicit:
                    results.append({"module": name, "action": "none", "reason": "すでに一致しています"})
            elif st in ("conflict", "vbe_changed") and explicit and force:
                plan.append(info)
            elif explicit or st in ("conflict", "file_invalid", "kind_mismatch", "unsupported"):
                # 明示指定されたものと、問題のあるものは必ず結果に出す(黙って落とさない)
                reason = {
                    "conflict": "両方が変更されています(force=true でフォルダ側を正として上書き)",
                    "vbe_changed": "VBE 側だけが変更されています(取り込む内容がありません。force=true で上書き)",
                    "vbe_only": "フォルダにファイルがありません",
                    "kind_mismatch": info.get("detail", ""),
                    "file_invalid": info.get("detail", ""),
                    "unsupported": info.get("detail", ""),
                }.get(st, st)
                results.append({"module": name, "action": "skipped", "status": st, "reason": reason})

        # 検証(cp932 など)と差分。ここで失敗するモジュールは対象から外す
        ready = []
        for info in plan:
            name, kind = info["module"], info["kind"]
            flines = info["_file_lines"]
            try:
                edits.check_cp932("\n".join(flines) + ("\n" + "\n".join(info["_file_header"]) if info.get("_file_header") else ""))
            except ValueError as e:
                results.append({"module": name, "action": "skipped", "status": info["status"], "reason": str(e)})
                continue
            if not info["in_vbe"]:
                if kind == "Document":
                    results.append({"module": name, "action": "skipped", "status": "file_only",
                                    "reason": "ドキュメントモジュール(ブック/シート)は新規作成できません"})
                    continue
                if kind == "MSForm" and not Path(info["file"]).with_suffix(".frx").exists():
                    results.append({"module": name, "action": "skipped", "status": "file_only",
                                    "reason": ".frx がないためフォームを作成できません"})
                    continue
            ready.append(info)

        existing = [i for i in ready if i["in_vbe"]]
        if not dry_run and existing:
            snap = history.snapshot(
                wb, [i["module"] for i in existing], reason="import_modules", tool="import_modules", cfg=cfg
            )

        for info in ready:
            name, kind = info["module"], info["kind"]
            r = {"module": name, "kind": kind, "status_before": info["status"], "notes": []}
            if info["in_vbe"]:
                old, new = info["_vbe_lines"], info["_file_lines"]
                r["diff"] = edits.make_diff(old, new)
                r["lines_before"], r["lines_after"] = len(old), len(new)
                if info["design_changed"]:
                    r["notes"].append("ヘッダ(デザイン・属性)の違いは反映していません(コード部分のみ取り込み)。")
                if dry_run:
                    r["action"] = "would_replace_code"
                else:
                    comp = info["_comp"]
                    flags = vbe_core.splice_exact(comp, 1, comp.CodeModule.CountOfLines, new, new)
                    if flags is None:
                        back = vbe_core.splice_exact(comp, 1, comp.CodeModule.CountOfLines, old, old)
                        r["action"] = "failed"
                        r["error"] = ("取り込み後の内容が想定と一致しなかったため元に戻しました"
                                      + ("(元通りを確認済み)" if back is not None and "case_adjusted" not in back else "(スナップショットから復元してください)"))
                    else:
                        if "fixed_extra_blank" in flags:
                            r["notes"].append("VBE が足した余分な空行を取り除きました。")
                        if "case_adjusted" in flags:
                            r["notes"].append("VBE が識別子の大文字小文字を自動調整しました(英字の大小のみの差)。")
                        r["action"] = "replaced_code"
                        _set_base(state, name, lines_hash(vbe_core.lines_of(comp)))
            else:
                if dry_run:
                    r["action"] = "would_create"
                    r["lines_after"] = len(info["_file_lines"])
                else:
                    r.update(_create_from_files(vbp, info, tmp, state))
            results.append(r)

    if not dry_run:
        state["workbook"] = wb.Name
        _write_state(folder, state)
    return {
        "workbook": wb.Name, "folder": str(folder), "dry_run": dry_run,
        "snapshot": snap, "results": results, "warnings": warnings,
        "notes": [] if dry_run else [edits.REMINDER],
    }


def _create_from_files(vbp, info: dict, tmp: Path, state: dict) -> dict:
    """VBE に無いモジュールを、フォルダのファイルから Import で作る(cp932 の一時ファイル経由)。"""
    name, kind = info["module"], info["kind"]
    ext = FOLDERS[kind][1]
    src = Path(info["file"])
    out = tmp / "import" / f"{name}{ext}"
    out.parent.mkdir(parents=True, exist_ok=True)
    # メンバー属性行を含む原文をそのまま使う(コード行だけから組み立て直すと属性が失われる)
    text = vbe_core.normalize_newlines(info["_file_text"])
    if not text.endswith("\n"):
        text += "\n"
    out.write_bytes(text.replace("\n", "\r\n").encode("cp932"))  # check_cp932 済み
    if kind == "MSForm":
        shutil.copyfile(src.with_suffix(".frx"), out.with_suffix(".frx"))
    before = {c.Name for c in vbp.VBComponents}
    vbp.VBComponents.Import(str(out))
    after = {c.Name for c in vbp.VBComponents}
    created = sorted(after - before)
    if name not in after:
        for c in created:  # 想定外の名前で作られた場合は片付ける
            vbp.VBComponents.Remove(vbp.VBComponents(c))
        return {"action": "failed", "error": f"取り込み後に '{name}' が作成されませんでした(作成された名前: {created})。取り消しました。"}
    comp = vbp.VBComponents(name)
    r = {"action": "created", "notes": []}
    # フォームを Import すると VBE がコード先頭に空行を 1 つ足すことがある(実測)。
    # ファイルのコード行と照合して整える(他の取り込みと同じ splice_exact)。
    want = info["_file_lines"]
    flags = vbe_core.splice_exact(comp, 1, comp.CodeModule.CountOfLines, want, want)
    if flags is None:
        r["notes"].append("作成後のコードがファイルと一致しませんでした。sync_status で確認してください。")
    else:
        if lines_hash(vbe_core.lines_of(comp)) != lines_hash(want):
            r["notes"].append("VBE が識別子の大文字小文字を自動調整しました(英字の大小のみの差)。")
        if kind == "MSForm":
            r["notes"].append("フォームの Import で VBE が足す先頭の空行を取り除きました。")
    got = lines_hash(vbe_core.lines_of(comp))
    _set_base(state, name, got)
    r["lines_after"] = comp.CodeModule.CountOfLines
    return r
