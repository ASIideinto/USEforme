"""Sync workspace sources into the offline bundle and rebuild its ZIP.

The offline bundle lives in ``output/打包/USEforme审阅工作台/`` and keeps a
few bundle-only files (``start_offline.bat``, ``_deps/``, ``内网使用说明.txt``,
its own ``requirements.txt`` / ``start.bat``).  Only the shared application
files are copied from the workspace:

    app.py, README.md, reviewhub/*.py, static/*

Usage (from the repository root):

    python scripts/sync_bundle.py            # copy changed files + rebuild ZIP
    python scripts/sync_bundle.py --check    # report drift only (exit 1 on drift)
    python scripts/sync_bundle.py --no-zip   # copy files, skip ZIP rebuild

The rebuilt ZIP is verified afterwards: every synced file must exist in it
with byte-identical content, and ``__pycache__`` / ``*.pyc`` / ``*.log`` are
excluded.
"""
from __future__ import annotations

import argparse
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BUNDLE_DIR = ROOT / "output" / "打包" / "USEforme审阅工作台"
ZIP_PATH = ROOT / "output" / "USEforme审阅工作台_内网离线版_Python3.11.zip"

ROOT_FILES = ("app.py", "README.md")
SYNC_DIRS = ("reviewhub", "static")
SKIP_DIRS = {"__pycache__"}
SKIP_SUFFIXES = {".pyc", ".pyo", ".log"}
SKIP_NAMES = {".DS_Store", "Thumbs.db"}


def source_files(repo_root: Path = ROOT) -> list[Path]:
    """Return workspace-relative paths of the files that belong in the bundle."""
    out: list[Path] = []
    for name in ROOT_FILES:
        p = repo_root / name
        if p.is_file():
            out.append(Path(name))
    for dirname in SYNC_DIRS:
        folder = repo_root / dirname
        if not folder.is_dir():
            continue
        for p in sorted(folder.iterdir()):
            if not p.is_file():
                continue
            if p.suffix in SKIP_SUFFIXES or p.name in SKIP_NAMES:
                continue
            out.append(p.relative_to(repo_root))
    return out


def build_zip_archive(bundle_dir: Path, zip_path: Path) -> dict:
    """Rebuild *zip_path* from *bundle_dir* (entries relative to bundle root)."""
    entries = 0
    tmp = zip_path.with_suffix(zip_path.suffix + ".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for p in sorted(bundle_dir.rglob("*")):
            if not p.is_file():
                continue
            rel = p.relative_to(bundle_dir)
            if any(part in SKIP_DIRS for part in rel.parts):
                continue
            if p.suffix in SKIP_SUFFIXES or p.name in SKIP_NAMES:
                continue
            z.write(p, rel.as_posix())
            entries += 1
    tmp.replace(zip_path)
    return {
        "path": str(zip_path),
        "entries": entries,
        "sizeMB": round(zip_path.stat().st_size / 1024 / 1024, 1),
    }


def sync_bundle(
    repo_root: Path = ROOT,
    bundle_dir: Path = BUNDLE_DIR,
    zip_path: Path | None = ZIP_PATH,
    *,
    check: bool = False,
    build_zip: bool = True,
) -> dict:
    """Copy changed source files into *bundle_dir* and optionally rebuild the ZIP.

    Returns ``{"copied", "up_to_date", "outdated", "drift", "zip"}`` where
    *outdated* is the pre-sync list of files that differed (or were missing),
    *drift* is ``bool(outdated)`` and *copied* lists what was actually written.
    In *check* mode nothing is written and no archive is built.
    """
    if not bundle_dir.is_dir():
        raise FileNotFoundError(f"离线包目录不存在: {bundle_dir}")
    copied: list[str] = []
    up_to_date: list[str] = []
    outdated: list[str] = []
    for rel in source_files(repo_root):
        src = repo_root / rel
        dst = bundle_dir / rel
        data = src.read_bytes()
        if dst.is_file() and dst.read_bytes() == data:
            up_to_date.append(rel.as_posix())
            continue
        outdated.append(rel.as_posix())
        if check:
            continue
        dst.parent.mkdir(parents=True, exist_ok=True)
        tmp = dst.with_name(dst.name + ".tmp")
        tmp.write_bytes(data)
        tmp.replace(dst)
        copied.append(rel.as_posix())

    result = {
        "copied": copied,
        "up_to_date": up_to_date,
        "outdated": outdated,
        "drift": bool(outdated),
        "zip": None,
    }
    if check or not build_zip:
        return result

    if zip_path is None:
        raise ValueError("zip_path 不能为空")
    zip_info = build_zip_archive(bundle_dir, zip_path)
    result["zip"] = zip_info

    mismatched: list[str] = []
    with zipfile.ZipFile(zip_path) as z:
        names = set(z.namelist())
        for rel in source_files(repo_root):
            key = rel.as_posix()
            if key not in names or z.read(key) != (repo_root / rel).read_bytes():
                mismatched.append(key)
    if mismatched:
        raise RuntimeError("ZIP 校验失败，以下文件与工作区不一致: " + ", ".join(mismatched))
    return result


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="同步工作区源码到离线包目录，并重建内网离线版 ZIP"
    )
    parser.add_argument("--check", action="store_true", help="只检查差异，不写入任何文件")
    parser.add_argument("--no-zip", action="store_true", help="只同步文件，不重建 ZIP")
    parser.add_argument("--repo-root", type=Path, default=ROOT, help="工作区根目录（默认本仓库）")
    parser.add_argument("--bundle", type=Path, default=BUNDLE_DIR, help="离线包目录")
    parser.add_argument("--zip", dest="zip_path", type=Path, default=ZIP_PATH, help="ZIP 输出路径")
    args = parser.parse_args(argv)

    try:
        res = sync_bundle(
            repo_root=args.repo_root,
            bundle_dir=args.bundle,
            zip_path=args.zip_path,
            check=args.check,
            build_zip=not args.no_zip,
        )
    except (FileNotFoundError, OSError, RuntimeError, ValueError) as exc:
        print(f"[错误] {exc}", file=sys.stderr)
        return 2

    if res["drift"]:
        if args.check:
            print(f"检测到 {len(res['outdated'])} 个文件与工作区不一致（工作区 → 离线包）:")
            for rel in res["outdated"]:
                print("  *", rel)
    else:
        print(f"离线包源码与工作区一致（{len(res['up_to_date'])} 个文件）")
    if res["copied"]:
        print(f"已复制 {len(res['copied'])} 个文件:")
        for rel in res["copied"]:
            print("  +", rel)
    if res["zip"]:
        print(
            f"已重建 ZIP: {res['zip']['path']}"
            f"（{res['zip']['entries']} 条目, {res['zip']['sizeMB']} MB，校验通过）"
        )
    if args.check and res["drift"]:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
