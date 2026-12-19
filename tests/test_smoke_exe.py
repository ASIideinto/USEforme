"""Tests for scripts/smoke_exe.py helpers (no real exe launch)."""
from __future__ import annotations

import importlib.util
import os
import zipfile
from pathlib import Path
from unittest.mock import patch

from _fixtures import TempDirCase

APP = "USEforme审阅工作台"


def _load_smoke_module():
    path = Path(__file__).resolve().parent.parent / "scripts" / "smoke_exe.py"
    spec = importlib.util.spec_from_file_location("smoke_exe", path)
    mod = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(mod)
    return mod


def _make_zip(path: Path, extra: dict[str, bytes] | None = None) -> Path:
    entries = {
        f"{APP}/{APP}.exe": b"MZ-exe",
        f"{APP}/_internal/static/index.html": b"<html></html>",
        f"{APP}/使用说明.txt": b"\xef\xbb\xbf" + "\n".join(
            ("一、启动与退出", "五、支持的格式", "七、导出与协作", "八、常见问题", "九、隐私说明")
        ).encode("utf-8"),
    }
    if extra:
        entries.update(extra)
    with zipfile.ZipFile(path, "w") as z:
        for name, data in entries.items():
            z.writestr(name, data)
    return path


def _make_folder(root: Path, *, bom: bool = True, sections: bool = True, static: bool = True) -> Path:
    folder = root / APP
    (folder / "_internal" / "static").mkdir(parents=True)
    (folder / f"{APP}.exe").write_bytes(b"MZ-exe")
    if static:
        (folder / "_internal" / "static" / "index.html").write_text("<html></html>", encoding="utf-8")
    secs = "一、启动与退出\n五、支持的格式\n七、导出与协作\n八、常见问题\n九、隐私说明\n" if sections else "启动说明\n"
    raw = secs.encode("utf-8")
    if bom:
        raw = b"\xef\xbb\xbf" + raw
    (folder / "使用说明.txt").write_bytes(raw)
    return folder


class CheckZipCase(TempDirCase):
    def setUp(self):
        super().setUp()
        self.mod = _load_smoke_module()

    def test_valid_zip_passes(self):
        zp = _make_zip(self.tmp / "bundle.zip")
        info = self.mod.check_zip_entries(zp)
        self.assertEqual(info["entries"], 3)
        self.assertGreater(info["zipBytes"], 0)

    def test_missing_exe_or_readme_rejected(self):
        zp = self.tmp / "bad.zip"
        with zipfile.ZipFile(zp, "w") as z:
            z.writestr(f"{APP}/使用说明.txt", "x")
        with self.assertRaises(self.mod.SmokeError):
            self.mod.check_zip_entries(zp)

    def test_cache_files_rejected(self):
        zp = _make_zip(self.tmp / "cache.zip", {f"{APP}/_internal/junk.pyc": b"x"})
        with self.assertRaises(self.mod.SmokeError):
            self.mod.check_zip_entries(zp)

    def test_missing_file_rejected(self):
        with self.assertRaises(self.mod.SmokeError):
            self.mod.check_zip_entries(self.tmp / "nope.zip")


class CheckPackageCase(TempDirCase):
    def setUp(self):
        super().setUp()
        self.mod = _load_smoke_module()

    def test_valid_folder_passes(self):
        folder = _make_folder(self.tmp)
        info = self.mod.check_package(folder)
        self.assertEqual(info["exeBytes"], 6)
        self.assertGreater(info["readmeBytes"], 10)

    def test_missing_static_rejected(self):
        folder = _make_folder(self.tmp, static=False)
        with self.assertRaisesRegex(self.mod.SmokeError, "index.html"):
            self.mod.check_package(folder)

    def test_readme_needs_bom(self):
        folder = _make_folder(self.tmp, bom=False)
        with self.assertRaisesRegex(self.mod.SmokeError, "BOM"):
            self.mod.check_package(folder)

    def test_readme_needs_sections(self):
        folder = _make_folder(self.tmp, sections=False)
        with self.assertRaisesRegex(self.mod.SmokeError, "缺少章节"):
            self.mod.check_package(folder)


class CleanEnvCase(TempDirCase):
    def setUp(self):
        super().setUp()
        self.mod = _load_smoke_module()

    def test_clean_env_drops_python_paths(self):
        fake = {
            "PATH": "/usr/bin",
            "PYTHONPATH": "/dev/project",
            "PYTHONHOME": "/dev/py",
            "VIRTUAL_ENV": "/dev/venv",
            "CONDA_PREFIX": "/dev/conda",
            "KEEP": "yes",
        }
        with patch.dict(os.environ, fake, clear=True):
            env = self.mod._clean_env()
        self.assertEqual(env.get("KEEP"), "yes")
        self.assertEqual(env.get("PATH"), "/usr/bin")
        for key in ("PYTHONPATH", "PYTHONHOME", "VIRTUAL_ENV", "CONDA_PREFIX"):
            self.assertNotIn(key, env)

    def test_decode_output_falls_back_to_utf8(self):
        self.assertEqual(self.mod._decode_output("已在运行".encode("utf-8")), "已在运行")
        self.assertEqual(self.mod._decode_output(b"plain ascii"), "plain ascii")


if __name__ == "__main__":
    import unittest

    unittest.main()
