"""変更前スナップショットと復元。

保存先(フォルダ方式):
    <ブックのフォルダ>\\<ブック名>_vbe_history\\<YYYYMMDD-HHMMSS-mmm>\\
        manifest.json         ... メタ情報・全モジュールのハッシュ
        <モジュール>.code.txt  ... 対象モジュールのコード(UTF-8, 改行 \\n)
        <モジュール>.bas/.cls/.frm(+.frx) ... delete_module のときだけ(VBE ネイティブ書き出し)

ブックが未保存(パス無し)の場合は %LOCALAPPDATA%\\vbe-mcp\\history\\<ブック名> を使う。

Git は任意:
  - backend="folder": フォルダのみ
  - backend="git":    フォルダ + 履歴フォルダ(を含むリポジトリ)へコミット。リポジトリが無ければ警告
  - backend="auto":   履歴フォルダ直下に .git があれば git も使う。なければ folder のみ
"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import vbe_core

SNAPSHOT_ID_RE = re.compile(r"^\d{8}-\d{6}-\d{3}$")
EXT_BY_TYPE = {"StdModule": ".bas", "ClassModule": ".cls", "MSForm": ".frm", "Document": ".cls"}


@dataclass
class HistoryConfig:
    backend: str = "auto"  # auto | folder | git
    root_override: Path | None = None  # None なら「ブックのフォルダ横」
    keep: int = 30

    @classmethod
    def from_env(cls) -> "HistoryConfig":
        backend = os.environ.get("VBE_HISTORY", "auto").strip().lower()
        if backend not in ("auto", "folder", "git"):
            raise ValueError(f"VBE_HISTORY は auto / folder / git のいずれか(指定: {backend!r})")
        root = os.environ.get("VBE_HISTORY_DIR")
        keep = int(os.environ.get("VBE_HISTORY_KEEP", "30"))
        if keep < 1:
            raise ValueError("VBE_HISTORY_KEEP は 1 以上")
        return cls(backend=backend, root_override=Path(root) if root else None, keep=keep)


def history_root(wb, cfg: HistoryConfig) -> Path:
    base_name = Path(wb.Name).stem
    if cfg.root_override:
        return cfg.root_override / f"{base_name}_vbe_history"
    if wb.Path:
        return Path(wb.Path) / f"{base_name}_vbe_history"
    local = os.environ.get("LOCALAPPDATA") or str(Path.home())
    return Path(local) / "vbe-mcp" / "history" / base_name


def _new_id() -> str:
    return datetime.now().strftime("%Y%m%d-%H%M%S-%f")[:-3]


def _git(root: Path, *args: str) -> subprocess.CompletedProcess:
    return subprocess.run(
        ["git", "-C", str(root), *args], capture_output=True, text=True, encoding="utf-8"
    )


def _git_commit(root: Path, snap_dir: Path, message: str) -> str | None:
    """成功なら None、失敗なら警告メッセージを返す。対象はスナップショットのフォルダだけ。"""
    try:
        if _git(root, "rev-parse", "--is-inside-work-tree").returncode != 0:
            return "Git リポジトリではないためコミットしませんでした(git init してください)"
        rel = snap_dir.name
        r = _git(root, "add", "--", rel)
        if r.returncode != 0:
            return f"git add に失敗: {r.stderr.strip()}"
        r = _git(root, "commit", "-m", message, "--", rel)
        if r.returncode != 0:
            return f"git commit に失敗: {r.stderr.strip()}"
        return None
    except FileNotFoundError:
        return "git が見つかりません"


def _prune(root: Path, keep: int) -> list[str]:
    """古いスナップショットを削除(命名規則に合うフォルダのみ・root 配下のみ)。"""
    dirs = sorted(d for d in root.iterdir() if d.is_dir() and SNAPSHOT_ID_RE.match(d.name))
    removed = []
    for d in dirs[: max(0, len(dirs) - keep)]:
        if d.resolve().parent == root.resolve():
            shutil.rmtree(d)
            removed.append(d.name)
    return removed


def snapshot(
    wb,
    modules: list[str],
    reason: str,
    tool: str,
    cfg: HistoryConfig,
    native_export: bool = False,
) -> dict:
    """modules のコードを保存する。戻り値は {id, path, warnings, pruned}。"""
    vbp = wb.VBProject
    root = history_root(wb, cfg)
    root.mkdir(parents=True, exist_ok=True)

    while True:  # 同一ミリ秒の衝突に備える
        snap_id = _new_id()
        snap_dir = root / snap_id
        try:
            snap_dir.mkdir()
            break
        except FileExistsError:
            time.sleep(0.005)

    all_hashes = {}
    for comp in vbp.VBComponents:
        all_hashes[comp.Name] = vbe_core.code_hash(vbe_core.read_all_code(comp))

    mods = {}
    for name in modules:
        comp = vbe_core.find_component(vbp, name)
        tname = vbe_core.COMPONENT_TYPES.get(comp.Type, str(comp.Type))
        code = vbe_core.read_all_code(comp)
        code_file = f"{name}.code.txt"
        (snap_dir / code_file).write_bytes(code.encode("utf-8"))
        entry = {
            "type": tname,
            "hash": vbe_core.code_hash(code),
            "lines": comp.CodeModule.CountOfLines,
            "code_file": code_file,
            "native_file": None,
        }
        if native_export and tname != "Document":
            native = f"{name}{EXT_BY_TYPE.get(tname, '.bas')}"
            comp.Export(str(snap_dir / native))
            entry["native_file"] = native
        mods[name] = entry

    manifest = {
        "id": snap_id,
        "created": datetime.now().isoformat(timespec="seconds"),
        "workbook": wb.Name,
        "reason": reason,
        "tool": tool,
        "modules": mods,
        "all_module_hashes": all_hashes,
    }
    (snap_dir / "manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    warnings: list[str] = []
    use_git = cfg.backend == "git" or (cfg.backend == "auto" and (root / ".git").exists())
    if use_git:
        w = _git_commit(root, snap_dir, f"vbe snapshot {snap_id}: {reason}")
        if w:
            warnings.append(w)

    pruned = _prune(root, cfg.keep)
    return {"id": snap_id, "path": str(snap_dir), "warnings": warnings, "pruned": pruned}


def list_snapshots(wb, cfg: HistoryConfig) -> list[dict]:
    root = history_root(wb, cfg)
    if not root.exists():
        return []
    result = []
    for d in sorted(
        (d for d in root.iterdir() if d.is_dir() and SNAPSHOT_ID_RE.match(d.name)), reverse=True
    ):
        mf = d / "manifest.json"
        if not mf.exists():
            continue
        m = json.loads(mf.read_text(encoding="utf-8"))
        result.append(
            {
                "id": m["id"],
                "created": m["created"],
                "reason": m["reason"],
                "tool": m["tool"],
                "modules": sorted(m["modules"].keys()),
            }
        )
    return result


def restore(wb, snap_id: str, cfg: HistoryConfig, modules: list[str] | None = None) -> dict:
    """スナップショットへ復元する。復元前の状態も別スナップショットとして残す。"""
    if not SNAPSHOT_ID_RE.match(snap_id):
        raise ValueError(f"スナップショット ID の形式が不正です: {snap_id!r}")
    root = history_root(wb, cfg)
    snap_dir = root / snap_id
    if not (snap_dir / "manifest.json").exists():
        raise ValueError(f"スナップショット '{snap_id}' が見つかりません。list_snapshots で確認してください。")
    manifest = json.loads((snap_dir / "manifest.json").read_text(encoding="utf-8"))

    targets = modules or sorted(manifest["modules"].keys())
    unknown = [m for m in targets if m not in manifest["modules"]]
    if unknown:
        raise ValueError(f"スナップショットに含まれないモジュール: {unknown}")

    vbp = wb.VBProject
    existing = {c.Name for c in vbp.VBComponents}
    # 復元できない対象を先に検出(途中で止まらないように)
    for name in targets:
        if name not in existing and not manifest["modules"][name]["native_file"]:
            raise ValueError(
                f"モジュール '{name}' は現在存在せず、このスナップショットにはネイティブ書き出しが"
                "ないため再作成できません。"
            )

    pre = snapshot(
        wb,
        [n for n in targets if n in existing],
        reason=f"pre-restore {snap_id}",
        tool="restore_snapshot",
        cfg=cfg,
    )

    actions = []
    for name in targets:
        entry = manifest["modules"][name]
        if name in existing:
            code = (snap_dir / entry["code_file"]).read_bytes().decode("utf-8")
            comp = vbe_core.find_component(vbp, name)
            lines = [] if entry["lines"] == 0 else code.split("\n")
            flags = vbe_core.splice_exact(comp, 1, comp.CodeModule.CountOfLines, lines, lines)
            actions.append({"module": name, "action": "restored_code", "flags": flags})
        else:
            vbp.VBComponents.Import(str(snap_dir / entry["native_file"]))
            actions.append({"module": name, "action": "re-imported"})

    # 検証: 復元後のハッシュがスナップショット時点と一致するか
    mismatches = []
    for name in targets:
        comp = vbe_core.find_component(vbp, name)
        now = vbe_core.code_hash(vbe_core.read_all_code(comp))
        if now != manifest["modules"][name]["hash"]:
            mismatches.append({"module": name, "expected": manifest["modules"][name]["hash"], "actual": now})

    return {
        "snapshot": snap_id,
        "pre_restore_snapshot": pre["id"],
        "actions": actions,
        "verified": not mismatches,
        "mismatches": mismatches,
    }
