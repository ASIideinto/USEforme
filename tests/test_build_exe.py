"""Tests for the exe build script (scripts/build_exe.py) and frozen-path resolution."""
from __future__ import annotations

import importlib.util
import sys
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from _fixtures import TempDirCase


def _load_build_module():
    path = Path(__file__).resolve().parent.parent / "scripts" / "build_exe.py"
    spec = importlib.util.spec_from_file_location("build_exe", path)
    mod = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(mod)
    return mod


class BuildCommandCase(TempDirCase):
    def setUp(self):
        super().setUp()
        self.mod = _load_build_module()

    def test_command_has_core_flags_and_data(self):
        cmd = self.mod.build_command("python.exe")
        self.assertEqual(cmd[:3], ["python.exe", "-m", "PyInstaller"])
        for flag in ("--noconfirm", "--clean", "--onedir", "--console"):
            self.assertIn(flag, cmd)
        self.assertIn("--hidden-import", cmd)
        for mod in ("uvicorn.loops.auto", "uvicorn.protocols.http.auto", "fitz", "openpyxl"):
            self.assertIn(mod, cmd)
        # data: static dir always, samples dir by default
        data = [cmd[i + 1] for i, x in enumerate(cmd) if x == "--add-data"]
        self.assertTrue(any(d.endswith("static") for d in data))
        self.assertTrue(any("samples" in d for d in data))
        self.assertEqual(cmd[-1], str(self.mod.ROOT / "app.py"))

    def test_command_can_skip_samples(self):
        cmd = self.mod.build_command("python.exe", with_samples=False)
        data = [cmd[i + 1] for i, x in enumerate(cmd) if x == "--add-data"]
        self.assertEqual(len(data), 1)
        self.assertTrue(data[0].endswith("static"))

    def test_check_frozen_paths_accepts_project_app(self):
        self.mod._check_frozen_paths(self.mod.ROOT)

    def test_check_frozen_paths_rejects_app_without_hook(self):
        bad = self.tmp / "app.py"
        bad.write_text("print('no frozen support')\n", encoding="utf-8")
        with self.assertRaises(RuntimeError):
            self.mod._check_frozen_paths(self.tmp)


class ZipDistCase(TempDirCase):
    def setUp(self):
        super().setUp()
        self.mod = _load_build_module()
        self.folder = self.tmp / "USEforme审阅工作台"
        (self.folder / "_internal" / "__pycache__").mkdir(parents=True)
        (self.folder / "USEforme审阅工作台.exe").write_bytes(b"exe")
        (self.folder / "_internal" / "static").mkdir()
        (self.folder / "_internal" / "static" / "app.js").write_text("js", encoding="utf-8")
        (self.folder / "_internal" / "__pycache__" / "x.pyc").write_bytes(b"pyc")
        (self.folder / "_internal" / "junk.pyc").write_bytes(b"pyc")
        self.zip = self.tmp / "out.zip"

    def test_zip_keeps_top_folder_and_skips_pycache(self):
        res = self.mod.zip_dist(self.folder, self.zip, top_name="USEforme审阅工作台")
        self.assertTrue(self.zip.is_file())
        self.assertEqual(res["entries"], 2)
        with zipfile.ZipFile(self.zip) as z:
            names = set(z.namelist())
        self.assertIn("USEforme审阅工作台/USEforme审阅工作台.exe", names)
        self.assertIn("USEforme审阅工作台/_internal/static/app.js", names)
        self.assertNotIn("USEforme审阅工作台/_internal/__pycache__/x.pyc", names)
        self.assertNotIn("USEforme审阅工作台/_internal/junk.pyc", names)

    def test_zip_missing_folder_raises(self):
        with self.assertRaises(FileNotFoundError):
            self.mod.zip_dist(self.tmp / "nope", self.zip)

    def test_write_readme(self):
        out = self.mod.write_readme(self.folder)
        self.assertEqual(out.name, "使用说明.txt")
        text = out.read_text(encoding="utf-8-sig")
        self.assertIn("双击", text)
        self.assertIn("uploads", text)
        self.assertIn("--port", text)

    def test_readme_covers_full_usage_sections(self):
        text = self.mod.README_TEXT
        for heading in (
            "一、启动与退出",
            "二、命令行参数",
            "三、目录说明",
            "四、升级 · 备份 · 迁移 · 卸载",
            "五、支持的格式",
            "六、快速上手",
            "七、导出与协作",
            "八、常见问题",
            "九、隐私说明",
        ):
            self.assertIn(heading, text)
        for keyword in (
            "--host", "--open", "_internal", "output", "classifications.json",
            "category_templates.json", ".eddx", ".docx", ".pdf",
            "合并批注·修订", "导出脱敏", "对比审阅", "离线 HTML",
        ):
            self.assertIn(keyword, text)

    def test_readme_has_no_unresolved_placeholders(self):
        text = self.mod.README_TEXT
        self.assertNotIn("TODO", text)
        self.assertNotIn("待补充", text)
        # backslashes in the usage note must not be doubled in rendered text
        self.assertNotIn("\\\\", text)


class CliCase(TempDirCase):
    def setUp(self):
        super().setUp()
        self.mod = _load_build_module()
        self.dist = self.tmp / "dist"
        self.app_dir = self.dist / "DemoApp"
        self.app_dir.mkdir(parents=True)
        (self.app_dir / "DemoApp.exe").write_bytes(b"exe")
        self.zip = self.tmp / "demo.zip"

    def test_zip_only_builds_archive_without_pyinstaller(self):
        code = self.mod.main([
            "--dist-dir", str(self.dist), "--build-dir", str(self.tmp / "build"),
            "--name", "DemoApp", "--zip", str(self.zip), "--zip-only",
        ])
        self.assertEqual(code, 0)
        self.assertTrue(self.zip.is_file())
        with zipfile.ZipFile(self.zip) as z:
            self.assertIn("DemoApp/DemoApp.exe", z.namelist())
            self.assertIn("DemoApp/使用说明.txt", z.namelist())

    def test_no_zip_mode(self):
        code = self.mod.main([
            "--dist-dir", str(self.dist), "--build-dir", str(self.tmp / "build"),
            "--name", "DemoApp", "--zip", str(self.zip), "--zip-only", "--no-zip",
        ])
        self.assertEqual(code, 0)
        self.assertFalse(self.zip.exists())

    def test_missing_dist_folder_returns_error(self):
        code = self.mod.main([
            "--dist-dir", str(self.tmp / "nothing"), "--name", "DemoApp",
            "--zip", str(self.zip), "--zip-only",
        ])
        self.assertEqual(code, 1)


class FrozenDirsCase(TempDirCase):
    """app._resolve_dirs: source run vs PyInstaller frozen build."""

    def _call(self, frozen: bool, *, meipass=None, exe: str = "D:/app/DemoApp.exe"):
        import app as app_module

        attrs = {"frozen": frozen} if frozen else {}
        with patch.object(sys, "frozen", attrs.get("frozen", None), create=True):
            if frozen:
                with patch.object(sys, "_MEIPASS", meipass, create=True):
                    with patch.object(sys, "executable", exe):
                        return app_module._resolve_dirs()
            return app_module._resolve_dirs()

    def test_source_run_uses_project_folder(self):
        res, home = self._call(False)
        here = Path(__file__).resolve().parent.parent
        self.assertEqual(res, here)
        self.assertEqual(home, here)

    def test_frozen_uses_meipass_for_resources_and_exe_dir_for_data(self):
        res, home = self._call(True, meipass="D:/app/_internal")
        self.assertEqual(res, Path("D:/app/_internal"))
        self.assertEqual(home, Path("D:/app"))

    def test_frozen_without_meipass_falls_back_to_exe_dir(self):
        res, home = self._call(True, meipass=None)
        self.assertEqual(res, Path("D:/app"))
        self.assertEqual(home, Path("D:/app"))


class StdioEncodingCase(unittest.TestCase):
    """app._configure_stdio: avoid garbled Chinese console output."""

    class _FakeStream:
        def __init__(self, tty: bool, *, fail: bool = False):
            self.tty = tty
            self.fail = fail
            self.kw = None

        def isatty(self) -> bool:
            return self.tty

        def reconfigure(self, **kw):
            if self.fail:
                raise ValueError("boom")
            self.kw = kw

    class _NoReconfigStream:
        def isatty(self) -> bool:
            return False

    def _run(self, out, err, platform="win32"):
        import app as app_module

        with patch.object(sys, "stdout", out), patch.object(sys, "stderr", err):
            app_module._configure_stdio(platform)
        return out, err

    def test_redirected_streams_forced_to_utf8(self):
        out, err = self._run(self._FakeStream(False), self._FakeStream(False))
        self.assertEqual(out.kw, {"encoding": "utf-8", "errors": "replace"})
        self.assertEqual(err.kw, {"encoding": "utf-8", "errors": "replace"})

    def test_real_windows_console_left_untouched(self):
        out, err = self._run(self._FakeStream(True), self._FakeStream(True))
        self.assertIsNone(out.kw)
        self.assertIsNone(err.kw)

    def test_posix_console_still_forced_to_utf8(self):
        out, err = self._run(self._FakeStream(True), self._FakeStream(True), platform="linux")
        self.assertEqual(out.kw.get("encoding"), "utf-8")
        self.assertEqual(err.kw.get("encoding"), "utf-8")

    def test_missing_stream_or_reconfigure_is_ignored(self):
        out, err = self._run(None, self._NoReconfigStream())
        self.assertIsNone(out)
        self.assertFalse(hasattr(err, "reconfigure"))

    def test_reconfigure_failure_is_swallowed(self):
        out, err = self._run(self._FakeStream(False, fail=True), self._FakeStream(False, fail=True))
        self.assertIsNone(out.kw)
        self.assertIsNone(err.kw)


if __name__ == "__main__":
    unittest.main()
