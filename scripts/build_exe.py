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

README_TEXT = """USEforme 审阅工作台（免 Python 绿色版 · Windows 64 位）
============================================================

本程序是免安装的单文件夹绿色版：不需要安装 Python 或任何运行库，解压后双击即可使用。
所有文件只在本机处理，不上传外网。

一、启动与退出
--------------
1. 将 ZIP 完整解压到任意目录（例如 D:\\审阅工作台）。必须解压后再运行，
   不要直接在压缩包预览里双击 exe。
2. 双击「USEforme审阅工作台.exe」：
   - 会弹出黑色命令行窗口（它就是服务本体），并自动打开默认浏览器 http://127.0.0.1:8000
   - 若浏览器没有自动弹出，手动在地址栏输入 http://127.0.0.1:8000 即可
   - 若工作台已在运行，再次双击只会打开浏览器，不会重复启动
3. 使用期间请保持命令行窗口开启；关闭该窗口（或按 Ctrl+C）即停止服务。

二、命令行参数（可选）
--------------------
在 cmd / 终端中进入本目录后运行：
  USEforme审阅工作台.exe --port 8010      改用 8010 端口（8000 被占用时）
  USEforme审阅工作台.exe --host 0.0.0.0  允许局域网内其他电脑访问（默认仅本机）
  USEforme审阅工作台.exe --open          启动后自动打开浏览器
说明：双击启动（无参数）等价于自动加 --open；从命令行带参数启动时默认不打开浏览器，
需要时请加 --open。开放局域网后，其他电脑访问 http://本机IP:端口（如
http://192.168.1.20:8010），并在 Windows 防火墙弹窗中允许访问；如无必要建议保持
默认的仅本机访问。

三、目录说明
------------
  USEforme审阅工作台.exe    主程序
  _internal\\                内置依赖与页面资源（请勿修改或删除）
  使用说明.txt              本文件
  首次使用后会按需在 exe 同目录生成：
  uploads\\                  页面上传保存的文件
  output\\                   导出的 Excel / 离线 HTML / 简报 / 答复表 / 合并后的 docx
  classifications.json      .eddx 手动分类设置（修改分类后生成）
  category_templates.json   .eddx 分类模板（保存模板后生成）

四、升级 · 备份 · 迁移 · 卸载
----------------------------
- 升级：关闭程序后，只替换 exe 与 _internal\\ 即可，uploads\\、output\\ 和数据 json 均保留
- 备份/迁移：整个文件夹拷走即可（含数据）；只需备份数据时拷贝 uploads\\、output\\ 与两个 json
- 卸载：删除整个程序文件夹即可，不写注册表、不改系统设置
- 程序可放在 U 盘或共享盘运行，速度取决于介质

五、支持的格式
--------------
  .eddx  EdrawMax 文件：按图例（色块）自动分类，抽取标红文字与备注；支持手动改分类、
         分类模板、复制分类到其他 EDDX。低置信度分类（近似色 / 内置默认色表 / 共用图例
         近似匹配）会以黄色虚线描边和 ? 徽章提示人工复核
  .docx  Word 文档：抽取批注（含回复线程）、修订（插入/删除）与标红文字；支持多份
         docx 的对比审阅、合并批注·修订，以及在预览中选中文字新增批注并写回 docx
  .pdf   PDF 文件：抽取批注（高亮 / 下划线 / 便签 / 文本等）与红色文字，预览按页渲染

六、快速上手
------------
1. 左侧文件列表勾选要汇总的文件；点右上角「＋ 上传文件」可添加自己的文件
   （内置示例与上传文件会一起列出）
2. 右侧「抽取明细」列出全部记录；点击卡片可在中间预览中定位并高亮对应原文
3. 顶部筛选：全部 / 含标红 / 批注 / 相似批注 / 修订 / 备注信息 / 批注线程 /
   待处理 / 已处理 / 需复核；搜索框支持文本、批注、修订、批注人、ID
4. Word 预览顶部可切换「修订标记 / 原稿 / 终稿」三种视图
5. 批注卡片可设置处理状态（待处理 / 已处理 / 需复核）与处理说明，保存在本机浏览器中，
   面板顶部显示处理进度条；导出答复表时会带上状态与说明
6. 「相似阈值」严格 / 标准 / 宽松：控制近似批注聚类的合并程度
7. 新增批注并写回 docx：在 Word 预览（「修订标记」视图）中用鼠标选中一段文字，点浮出的
   「＋ 新增批注」，填写批注人与内容后保存；会在 uploads\\ 另存为「原名称_批注.docx」
   并在左侧列表自动打开，原文件保持不变（重名自动追加 _2、_3…）

七、导出与协作
--------------
- 导出 Excel：明细表（跳转链接、重复批注、相似批注等）+ 统计表（按文件/分类、批注重复、
  相似聚类、修订汇总）；跳转链接需工作台处于运行状态
- 导出离线 HTML：把所选文件的记录、预览与汇总打包成单个 .html，可离线打开、分发
- 导出简报：单页审阅简报（关键指标、文件概览、分类分布、按审阅人、高频相似批注、
  多人共同关注段落等）
- 导出答复表：按批注逐条列出处理状态与处理说明
- 对比审阅（至少勾选两份 .docx）：段落对齐对比，标出「多人关注」段落与文本差异
- 文本对比：两份文档的增删差异
- 合并批注·修订（至少勾选两份 .docx）：
  · 以列表中第一份勾选的 docx 为底稿，保留底稿版式、图片和原有批注/修订
  · 其余文件的批注按段落文本与锚定文字重新定位；页眉、页脚、脚注、尾注中的批注也会并入
  · 修订（插入/删除）一并并入；批注回复线程的层级与「已解决」状态保留
  · 若存在冲突（两人删除重叠文字、在他人删除处插入、同位置插入不同内容）或近似定位、
    跳过项，会先弹出预览框确认后再合并
  · 局限：不合并格式修订、移动修订与表格级修订，不合并正文改动；页眉/脚注只合并批注
  · 合并结果以 .docx 下载，可另存为需要的文件名
- 导出脱敏（右上角勾选）：输出中隐藏本地文件绝对路径
- 导出文件同时保存在 output\\ 下；同名文件不会覆盖（自动追加 _2、_3…）

八、常见问题
------------
Q1 浏览器没有自动弹出？
   A：等待 1~2 秒后手动打开 http://127.0.0.1:8000；也可用 --port 指定其他端口。
Q2 启动失败 / 提示端口被占用？
   A：8000 端口可能被其他程序占用，用 --port 8010 换端口；若工作台已在运行会直接打开。
Q3 双击没反应或窗口一闪而过？
   A：在命令行中进入本目录直接运行 exe 查看报错；常见原因是没解压完整或 _internal\\ 被删。
Q4 Windows 提示「Windows 已保护你的电脑」？
   A：这是未签名程序的系统提示，点「更多信息」→「仍要运行」。
Q5 杀毒软件报警？
   A：PyInstaller 打包程序偶有误报，可将本目录加入杀毒软件信任区。
Q6 页面样式错乱或按钮无反应？
   A：请使用较新的 Edge / Chrome 浏览器，确认 _internal\\static 完整，清理浏览器缓存后重试。
Q7 换电脑后数据怎么带走？
   A：拷贝整个程序文件夹（至少包含 uploads\\、output\\ 和两个 json 文件）到新电脑即可。
Q8 PDF 预览慢或显示空白？
   A：PDF 按页渲染，首次打开稍慢；若缩放后错位，刷新页面重试。

九、隐私说明
------------
程序默认只监听本机 127.0.0.1（除非显式使用 --host 0.0.0.0），不联网、不收集数据，
所有解析与导出均在本机完成；批注处理状态保存在本机浏览器 localStorage。

更多开发说明、接口列表与源码请见源码仓库的 README.md。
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
