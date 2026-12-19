"""Clean-environment smoke test for the standalone (no-Python) Windows exe.

What it does:

1. Extracts ``output/USEforme审阅工作台_免Python绿色版_win64.zip`` into a brand-new
   temp folder (path intentionally contains spaces and Chinese characters) and
   verifies the package layout / bundled usage note.
2. Launches the exe from that folder with a sanitized environment (no project
   PYTHONPATH etc.) on an isolated port.
3. Exercises the real HTTP API against the bundled sample files:
   health / files / extract / preview / export / export_html / brief_html /
   templates / upload (writes into ``uploads/`` next to the exe) /
   merge_preview + merge_docx.
4. Starts a second instance on the same port and checks it exits cleanly with
   the "already running" message (no duplicate server, no browser open).
5. Stops the server, checks the port is released, and (unless ``--keep``)
   deletes the temp folder.

Usage::

    python scripts/smoke_exe.py                       # full smoke test
    python scripts/smoke_exe.py --port 8021 --keep    # keep temp folder for inspection
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import time
import urllib.parse
import urllib.request
import uuid
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
APP_NAME = "USEforme审阅工作台"
DEFAULT_ZIP = ROOT / "output" / f"{APP_NAME}_免Python绿色版_win64.zip"
DEFAULT_PORT = 8017

# Files bundled in ``_internal/samples/real`` (see ``scripts/build_exe.py``).
SAMPLE_DOCX = "专业综合创新实验指导书.docx"
SAMPLE_DOCX_2 = "专业综合创新实验指导书_修订版.docx"
SAMPLE_EDDX = "飞行器启动流程图.eddx"

README_SECTIONS = (
    "一、启动与退出",
    "五、支持的格式",
    "七、导出与协作",
    "八、常见问题",
    "九、隐私说明",
)


class SmokeError(RuntimeError):
    """Raised when a smoke-test expectation fails."""


def _check(cond: bool, message: str) -> None:
    if not cond:
        raise SmokeError(message)


def check_zip_entries(zip_path: Path) -> dict:
    """Validate the ZIP layout before extraction (top folder, no caches)."""
    _check(zip_path.is_file(), f"未找到绿色版 ZIP: {zip_path}")
    with zipfile.ZipFile(zip_path) as z:
        names = z.namelist()
    _check(len(names) > 0, "ZIP 为空")
    _check(
        f"{APP_NAME}/{APP_NAME}.exe" in names,
        "ZIP 中缺少主程序 exe（或顶层目录名不符）",
    )
    _check(
        f"{APP_NAME}/使用说明.txt" in names,
        "ZIP 中缺少 使用说明.txt",
    )
    bad = [n for n in names if "__pycache__" in n or n.lower().endswith((".pyc", ".pyo"))]
    _check(not bad, f"ZIP 包含缓存文件: {bad[:3]}")
    return {"entries": len(names), "zipBytes": zip_path.stat().st_size}


def check_package(folder: Path) -> dict:
    """Validate an extracted package folder (exe, _internal, usage note)."""
    folder = Path(folder)
    exe = folder / f"{APP_NAME}.exe"
    _check(exe.is_file(), f"未找到主程序: {exe}")
    _check((folder / "_internal").is_dir(), "缺少 _internal 目录")
    _check(
        (folder / "_internal" / "static" / "index.html").is_file(),
        "缺少内置页面资源 _internal/static/index.html",
    )
    readme = folder / "使用说明.txt"
    _check(readme.is_file(), "缺少 使用说明.txt")
    raw = readme.read_bytes()
    _check(raw.startswith(b"\xef\xbb\xbf"), "使用说明.txt 应为 UTF-8 BOM 编码（记事本直接可读）")
    text = raw.decode("utf-8-sig")
    for sec in README_SECTIONS:
        _check(sec in text, f"使用说明.txt 缺少章节: {sec}")
    return {"readmeBytes": len(raw), "readmeLines": text.count("\n") + 1, "exeBytes": exe.stat().st_size}


def _api(
    base: str,
    path: str,
    *,
    data: bytes | None = None,
    headers: dict | None = None,
    method: str | None = None,
    timeout: float = 120.0,
) -> tuple[int, bytes, dict]:
    req = urllib.request.Request(base + path, data=data, headers=headers or {}, method=method)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.status, r.read(), dict(r.headers)


def _api_json(base: str, path: str, *, timeout: float = 120.0) -> tuple[int, dict]:
    status, body, _ = _api(base, path, timeout=timeout)
    return status, json.loads(body.decode("utf-8"))


def upload_file(base: str, path: Path) -> dict:
    """POST a file to /api/upload without external HTTP libraries."""
    boundary = "----smoke" + uuid.uuid4().hex
    head = (
        f"--{boundary}\r\n"
        f'Content-Disposition: form-data; name="files"; filename="{path.name}"\r\n'
        "Content-Type: application/octet-stream\r\n\r\n"
    ).encode("utf-8")
    body = head + path.read_bytes() + f"\r\n--{boundary}--\r\n".encode("utf-8")
    req = urllib.request.Request(
        base + "/api/upload",
        data=body,
        headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=120) as r:
        return json.loads(r.read().decode("utf-8"))


def _port_open(port: int, host: str = "127.0.0.1") -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.5)
        return s.connect_ex((host, port)) == 0


def _clean_env() -> dict:
    """Copy the environment but drop anything that could leak the dev workspace."""
    env = dict(os.environ)
    for key in ("PYTHONPATH", "PYTHONHOME", "PYTHONSTARTUP", "VIRTUAL_ENV", "CONDA_PREFIX"):
        env.pop(key, None)
    return env


def _wait_health(base: str, proc: subprocess.Popen, timeout: float, log_path: Path) -> None:
    deadline = time.time() + timeout
    while time.time() < deadline:
        if proc.poll() is not None:
            tail = log_path.read_text(encoding="utf-8", errors="replace")[-800:]
            raise SmokeError(f"exe 进程提前退出（exit {proc.returncode}）:\n{tail}")
        try:
            status, data = _api_json(base, "/api/health", timeout=2)
            if status == 200 and data.get("ok"):
                return
        except Exception:
            pass
        time.sleep(0.4)
    tail = log_path.read_text(encoding="utf-8", errors="replace")[-800:]
    raise SmokeError(f"等待服务超时（{timeout}s）:\n{tail}")


def _decode_output(raw: bytes) -> str:
    for enc in ("utf-8", "gbk", "mbcs" if os.name == "nt" else "latin-1"):
        try:
            return raw.decode(enc)
        except (UnicodeDecodeError, LookupError):
            continue
    return raw.decode("utf-8", errors="replace")


def smoke(
    zip_path: Path = DEFAULT_ZIP,
    *,
    port: int = DEFAULT_PORT,
    timeout: float = 90.0,
    keep: bool = False,
) -> dict:
    """Run the full clean-environment smoke test and return a result summary."""
    zip_info = check_zip_entries(zip_path)
    tmp_root = Path(tempfile.mkdtemp(prefix="usef_smoke_"))
    # Deliberately awkward path: spaces + Chinese characters.
    workdir = tmp_root / "联审 工作台 干净环境测试"
    log_path = tmp_root / "exe_smoke.log"
    result: dict = {"tmp": str(tmp_root), "port": port, "zipEntries": zip_info["entries"]}
    proc: subprocess.Popen | None = None
    try:
        with zipfile.ZipFile(zip_path) as z:
            z.extractall(workdir)
        folder = workdir / APP_NAME
        pkg = check_package(folder)
        result.update(pkg)

        # Clean env: none of the user data files should ship with the ZIP.
        for name in ("uploads", "output", "classifications.json", "category_templates.json"):
            _check(not (folder / name).exists(), f"干净环境初始不应存在 {name}")

        _check(not _port_open(port), f"测试端口 {port} 已被占用，请用 --port 换一个")

        base = f"http://127.0.0.1:{port}"
        with open(log_path, "wb") as log_fh:
            proc = subprocess.Popen(
                [str(folder / f"{APP_NAME}.exe"), "--port", str(port), "--host", "127.0.0.1"],
                cwd=str(folder),
                env=_clean_env(),
                stdout=log_fh,
                stderr=subprocess.STDOUT,
            )
            _wait_health(base, proc, timeout, log_path)
            checks: dict = {}

            # 1) bundled samples are listed and extractable
            _, files = _api_json(base, "/api/files")
            names = [f["name"] for f in files.get("files", [])]
            result["listedFiles"] = names
            _check(SAMPLE_DOCX in names, f"内置示例未出现在文件列表: {names}")

            q = "&".join("files=" + urllib.parse.quote(n) for n in (SAMPLE_DOCX, SAMPLE_DOCX_2))
            _, ext = _api_json(base, "/api/extract?" + q)
            recs = ext.get("records", [])
            _check(len(recs) > 0, "抽取结果为 0 条")
            kinds = {r.get("locatorType") for r in recs}
            _check({"comment", "revision"} & kinds, f"启用示例未抽到批注/修订: {kinds}")
            checks["extractRecords"] = len(recs)

            _, pv = _api_json(base, "/api/preview?file=" + urllib.parse.quote(SAMPLE_DOCX))
            _check(bool(pv.get("blocks")), "docx 预览无段落块")
            checks["previewBlocks"] = len(pv.get("blocks", []))

            _, eddx = _api_json(base, "/api/extract?files=" + urllib.parse.quote(SAMPLE_EDDX))
            _check(len(eddx.get("records", [])) > 0, "EDDX 示例抽取为 0 条")
            checks["eddxRecords"] = len(eddx.get("records", []))

            _, tpl = _api_json(base, "/api/templates")
            _check("templates" in tpl, "分类模板接口返回异常")

            # 2) exports land in output/ next to the exe
            status, xlsx, _ = _api(base, "/api/export?" + q)
            _check(status == 200 and xlsx[:2] == b"PK" and len(xlsx) > 5000, "Excel 导出异常")
            checks["xlsxBytes"] = len(xlsx)

            status, html, _ = _api(base, "/api/export_html?" + q)
            text = html.decode("utf-8", errors="replace").lower()
            _check(status == 200 and "<html" in text and len(html) > 5000, "离线 HTML 导出异常")
            _check("<script" in text, "离线 HTML 缺少内联脚本")
            checks["offlineHtmlBytes"] = len(html)

            status, brief, _ = _api(base, "/api/brief_html?" + q)
            _check(status == 200 and "<html" in brief.decode("utf-8", errors="replace").lower(), "简报导出异常")
            checks["briefBytes"] = len(brief)

            out_dir = folder / "output"
            _check(out_dir.is_dir(), "导出后未在 exe 同目录生成 output/")
            exported = sorted(p.name for p in out_dir.iterdir() if p.is_file())
            _check(len(exported) >= 3, f"output/ 导出文件数量异常: {exported}")
            checks["outputFiles"] = len(exported)

            # 3) upload writes into uploads/ next to the exe
            tmp_doc = tmp_root / "smoke_upload.docx"
            shutil.copyfile(ROOT / "samples" / "real" / SAMPLE_DOCX, tmp_doc)
            saved = upload_file(base, tmp_doc).get("saved", [])
            _check("smoke_upload.docx" in saved, f"上传失败: {saved}")
            _check((folder / "uploads" / "smoke_upload.docx").is_file(), "上传文件未保存到 exe 同目录 uploads/")
            _, up_ext = _api_json(base, "/api/extract?files=smoke_upload.docx")
            _check(len(up_ext.get("records", [])) > 0, "上传文件抽取为 0 条")
            checks["uploadRecords"] = len(up_ext.get("records", []))

            # 3b) add a comment and write back a copy (docx annotation channel)
            target_block, target_plain = None, ""
            for b in pv.get("blocks", []):
                plain = "".join(
                    r.get("text", "") for r in b.get("runs", [])
                    if r.get("revType") != "delete"
                )
                if len(plain.strip()) >= 4:
                    target_block, target_plain = b, plain
                    break
            _check(target_block is not None, "未找到可批注的示例段落")
            lead = len(target_plain) - len(target_plain.lstrip())
            payload = json.dumps({
                "file": "smoke_upload.docx",
                "paragraph": target_block["index"],
                "start": lead,
                "end": lead + 4,
                "note": "冒烟批注",
                "author": "冒烟测试",
            }).encode("utf-8")
            status, ann_raw, _ = _api(
                base, "/api/docx/comment", data=payload,
                headers={"Content-Type": "application/json"}, method="POST",
            )
            ann = json.loads(ann_raw.decode("utf-8"))
            _check(
                status == 200 and ann.get("ok") and ann.get("saved") == "smoke_upload_批注.docx",
                f"新增批注接口异常: {status} {ann_raw[:160]}",
            )
            _check(
                (folder / "uploads" / "smoke_upload_批注.docx").is_file(),
                "批注副本未写入 uploads/",
            )
            _, ann_ext = _api_json(
                base, "/api/extract?files=" + urllib.parse.quote("smoke_upload_批注.docx")
            )
            added = [r for r in ann_ext.get("records", []) if r.get("author") == "冒烟测试"]
            _check(
                len(added) == 1 and added[0].get("note") == "冒烟批注",
                "批注副本中未读出新增批注",
            )
            checks["commentSaved"] = ann["saved"]

            # 4) merge preview + merge docx on bundled samples
            _, mp = _api_json(base, "/api/merge_preview?" + q)
            _check("sources" in mp and "totals" in mp, f"合并预览返回异常: {list(mp)}")
            checks["mergePreviewComments"] = mp.get("totals", {}).get("comments")

            status, merged, headers = _api(base, "/api/merge_docx?" + q)
            _check(status == 200 and merged[:2] == b"PK" and len(merged) > 1000, "合并 docx 返回异常")
            _check("x-merge-summary" in {k.lower() for k in headers}, "缺少 X-Merge-Summary 响应头")
            checks["mergedBytes"] = len(merged)

            # 5) second instance on the same port exits cleanly without opening a browser
            second = subprocess.run(
                [str(folder / f"{APP_NAME}.exe"), "--port", str(port)],
                cwd=str(folder),
                env=_clean_env(),
                capture_output=True,
                timeout=30,
            )
            second_out = second.stdout + second.stderr
            second_text = _decode_output(second_out)
            _check(second.returncode == 0, f"重复启动退出码异常: {second.returncode} {second_text[:200]}")
            _check("已在运行" in second_text, f"重复启动未提示已在运行: {second_text[:200]}")
            try:
                second_out.decode("utf-8")
            except UnicodeDecodeError as exc:
                raise SmokeError(
                    "控制台输出不是 UTF-8（在 UTF-8 终端会显示乱码）: " + repr(second_out[:60])
                ) from exc
            checks["secondInstance"] = "already-running"
            checks["consoleUtf8"] = True

            # 6) bundled usage note still readable after runtime use
            result["checks"] = checks
            proc.terminate()
            try:
                proc.wait(timeout=10)
            except subprocess.TimeoutExpired:
                proc.kill()
                proc.wait(timeout=10)
            proc = None
            deadline = time.time() + 10
            while time.time() < deadline and _port_open(port):
                time.sleep(0.3)
            _check(not _port_open(port), f"服务停止后端口 {port} 仍被占用")
            result["stopped"] = True
        result["ok"] = True
        return result
    finally:
        if proc is not None and proc.poll() is None:
            proc.kill()
        if not keep:
            shutil.rmtree(tmp_root, ignore_errors=True)
            result["tmp"] = "(已清理)"
        else:
            result["log"] = str(log_path)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="免 Python 绿色版 exe 干净环境冒烟测试")
    parser.add_argument("--zip", type=Path, default=DEFAULT_ZIP, help="绿色版 ZIP 路径")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT, help="测试用端口")
    parser.add_argument("--timeout", type=float, default=90.0, help="等待服务就绪的秒数")
    parser.add_argument("--keep", action="store_true", help="保留临时目录与日志")
    args = parser.parse_args(argv)
    try:
        res = smoke(args.zip, port=args.port, timeout=args.timeout, keep=args.keep)
    except SmokeError as exc:
        print(f"冒烟测试失败: {exc}", file=sys.stderr)
        return 1
    print(json.dumps(res, ensure_ascii=False, indent=2))
    print("冒烟测试通过")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
