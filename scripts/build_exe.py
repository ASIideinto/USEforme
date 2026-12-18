"""Build a standalone Windows exe (PyInstaller onedir) for the workbench.

Usage::

    python scripts/build_exe.py              # build + zip
    python scripts/build_exe.py --no-zip     # build only
    python scripts/build_exe.py --no-samples # do not bundle demo samples
    python scripts/build_exe.py --zip-only   # re-zip an existing build

Output::

    output/exe_dist/USEforme审阅工作台/USEforme审阅工作台.exe
    output/USEforme审阅工作台_免Python绿色版_win64.zip
"""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
APP_NAME = "USEforme审阅工作台"
DIST_DIR = ROOT / "output" / "exe_dist"
BUILD_DIR = ROOT / "output" / "exe_build"
ZIP_PATH = ROOT / "output" / f"{APP_NAME}_免Python绿色版_win64.zip"

# uvicorn picks its protocol/loop implementations dynamically at runtime, so
# PyInstaller's static analysis misses them unless listed explicitly.
HIDDEN_IMPORTS = [
    "uvicorn.logging",
    "uvicorn.loops.auto",
    "uvicorn.protocols.http.auto",
    "uvicorn.protocols.websockets.auto",
    "uvicorn.lifespan.on",
    "multipart",
    "python_multipart",
    "fitz",
    "openpyxl",
    "et_xmlfile",
]

README_TEXT = """USEforme 审阅工作台（免 Python 绿色版）
========================================

启动
----
双击「USEforme审阅工作台.exe」：
  1. 会自动启动本地服务并打开默认浏览器（http://127.0.0.1:8000）
  2. 黑色命令行窗口请勿关闭，它就是服务本身；关闭窗口即停止服务
  3. 若浏览器没自动弹出，手动打开 http://127.0.0.1:8000 即可

可选参数（在命令行中运行 exe）：
  --port 8010     换一个端口
  --host 0.0.0.0  允许局域网内其他电脑访问
  --open          启动后打开浏览器（双击默认已开启）

数据位置
--------
  uploads/                  上传的文件（可自行拷贝/备份）
  output/                   导出的 Excel / 简报 / 合并后的 docx
  classifications.json      手动分类设置（首次修改分类后生成）
删除 exe 所在目录即可完整卸载，不写注册表、不改系统设置。

功能概览
--------
  - 导入 .eddx / .docx / .pdf，抽取标红、批注、修订等审阅记录
  - 多人审阅对比、合并多份 docx 的批注与修订（含冲突预览）
  - 导出 Excel 汇总、审阅简报 HTML、答复表
说明详见 README.md。
"""


def build_command(
    python: str = sys.executable,
    *,
    root: Path = ROOT,
    dist_dir: Path = DIST_DIR,
    build_dir: Path = BUILD_DIR,
    app_name: str = APP_NAME,
    with_samples: bool = True,
) -> list[str]:
    """Return the PyInstaller command line (no side effects)."""
    root = Path(root)
    cmd = [
        python, "-m", "PyInstaller",
        "--noconfirm", "--clean", "--onedir", "--console",
        "--name", app_name,
        "--distpath", str(dist_dir),
        "--workpath", str(build_dir),
        "--specpath", str(build_dir),
        "--paths", str(root),
    ]
    cmd += ["--add-data", f"{root / 'static'}{os.pathsep}static"]
    if with_samples:
        cmd += ["--add-data", f"{root / 'samples' / 'real'}{os.pathsep}samples{os.sep}real"]
    for mod in HIDDEN_IMPORTS:
        cmd += ["--hidden-import", mod]
    cmd.append(str(root / "app.py"))
    return cmd


def _skip_rel(path: Path) -> bool:
    parts = path.parts
    if "__pycache__" in parts:
        return True
    return path.suffix.lower() in {".pyc", ".pyo"}


def zip_dist(dist_folder: Path, zip_path: Path, *, top_name: str | None = None) -> dict:
    """Zip *dist_folder* (the PyInstaller onedir output) into *zip_path*.

    Returns ``{"entries": int, "size": int, "zip": str}``.  ``__pycache__`` and
    ``*.pyc`` files are excluded.
    """
    dist_folder = Path(dist_folder)
    if not dist_folder.is_dir():
        raise FileNotFoundError(f"目录不存在: {dist_folder}")
    zip_path = Path(zip_path)
    zip_path.parent.mkdir(parents=True, exist_ok=True)
    top = top_name if top_name is not None else dist_folder.name
    tmp = zip_path.with_suffix(zip_path.suffix + ".tmp")
    entries = 0
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for p in sorted(dist_folder.rglob("*")):
            if not p.is_file():
                continue
            rel = p.relative_to(dist_folder)
            if _skip_rel(rel):
                continue
            arc = f"{top}/{rel.as_posix()}" if top else rel.as_posix()
            z.write(p, arc)
            entries += 1
    tmp.replace(zip_path)
    return {"entries": entries, "size": zip_path.stat().st_size, "zip": str(zip_path)}


def write_readme(dist_folder: Path) -> Path:
    """Write a short Chinese usage note next to the exe."""
    out = Path(dist_folder) / "使用说明.txt"
    out.write_text(README_TEXT, encoding="utf-8-sig")
    return out


def _check_frozen_paths(root: Path) -> None:
    """Sanity-check that the frozen-path hook exists in app.py before building."""
    src = (Path(root) / "app.py").read_text(encoding="utf-8")
    if "_MEIPASS" not in src or "frozen" not in src:
        raise RuntimeError("app.py 缺少冻结态路径处理（sys.frozen / _MEIPASS）")


def build_exe(
    *,
    root: Path = ROOT,
    dist_dir: Path = DIST_DIR,
    build_dir: Path = BUILD_DIR,
    zip_path: Path = ZIP_PATH,
    app_name: str = APP_NAME,
    with_samples: bool = True,
    do_zip: bool = True,
    skip_build: bool = False,
    python: str = sys.executable,
) -> dict:
    """Run PyInstaller and (optionally) zip the result.  Returns a summary dict."""
    root = Path(root)
    dist_dir = Path(dist_dir)
    build_dir = Path(build_dir)
    _check_frozen_paths(root)

    exe_folder = dist_dir / app_name
    exe_path = exe_folder / f"{app_name}.exe"

    if not skip_build:
        if exe_folder.exists():
            shutil.rmtree(exe_folder)
        cmd = build_command(
            python, root=root, dist_dir=dist_dir, build_dir=build_dir,
            app_name=app_name, with_samples=with_samples,
        )
        proc = subprocess.run(cmd, cwd=str(root))
        if proc.returncode != 0:
            raise RuntimeError(f"PyInstaller 构建失败（退出码 {proc.returncode}）")
    if not exe_path.is_file():
        raise FileNotFoundError(f"未找到构建产物: {exe_path}")

    write_readme(exe_folder)
    result = {
        "exe": str(exe_path),
        "folder": str(exe_folder),
        "distSize": sum(p.stat().st_size for p in exe_folder.rglob("*") if p.is_file()),
        "zip": None,
    }
    if do_zip:
        result["zip"] = zip_dist(exe_folder, zip_path, top_name=app_name)["zip"]
        result["zipSize"] = Path(result["zip"]).stat().st_size
    return result


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="构建免 Python 绿色版 exe")
    parser.add_argument("--root", type=Path, default=ROOT, help="工作区根目录")
    parser.add_argument("--dist-dir", type=Path, default=DIST_DIR)
    parser.add_argument("--build-dir", type=Path, default=BUILD_DIR)
    parser.add_argument("--zip", dest="zip_path", type=Path, default=None)
    parser.add_argument("--name", default=APP_NAME)
    parser.add_argument("--no-samples", action="store_true", help="不打包示例文件")
    parser.add_argument("--no-zip", action="store_true", help="只构建，不压缩 ZIP")
    parser.add_argument("--zip-only", action="store_true", help="跳过构建，仅重新压缩已有产物")
    args = parser.parse_args(argv)
    zip_path = args.zip_path or (args.dist_dir.parent / f"{args.name}_免Python绿色版_win64.zip")

    try:
        res = build_exe(
            root=args.root,
            dist_dir=args.dist_dir,
            build_dir=args.build_dir,
            zip_path=zip_path,
            app_name=args.name,
            with_samples=not args.no_samples,
            do_zip=not args.no_zip,
            skip_build=args.zip_only,
        )
    except (RuntimeError, FileNotFoundError) as exc:
        print(f"构建失败: {exc}", file=sys.stderr)
        return 1

    print(f"exe: {res['exe']}")
    print(f"目录大小: {res['distSize'] / 1024 / 1024:.1f} MB")
    if res.get("zip"):
        print(f"zip: {res['zip']} ({res['zipSize'] / 1024 / 1024:.1f} MB)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
