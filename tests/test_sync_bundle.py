"""Tests for the offline-bundle sync script (scripts/sync_bundle.py)."""
from __future__ import annotations

import importlib.util
import unittest
import zipfile
from pathlib import Path

from _fixtures import TempDirCase


def _load_sync_module():
    path = Path(__file__).resolve().parent.parent / "scripts" / "sync_bundle.py"
    spec = importlib.util.spec_from_file_location("sync_bundle", path)
    mod = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(mod)
    return mod


class SyncBundleCase(TempDirCase):
    def setUp(self):
        super().setUp()
        self.mod = _load_sync_module()
        self.repo = self.tmp / "repo"
        (self.repo / "reviewhub" / "__pycache__").mkdir(parents=True)
        (self.repo / "static").mkdir(parents=True)
        (self.repo / "app.py").write_text("app v1", encoding="utf-8")
        (self.repo / "README.md").write_text("readme", encoding="utf-8")
        (self.repo / "reviewhub" / "docx_merge.py").write_text("merge v1", encoding="utf-8")
        (self.repo / "reviewhub" / "docx_merge.pyc").write_bytes(b"pyc")
        (self.repo / "reviewhub" / "__pycache__" / "x.cpython-311.pyc").write_bytes(b"pyc")
        (self.repo / "static" / "app.js").write_text("js v1", encoding="utf-8")

        self.bundle = self.tmp / "bundle"
        (self.bundle / "reviewhub" / "__pycache__").mkdir(parents=True)
        (self.bundle / "static").mkdir(parents=True)
        (self.bundle / "app.py").write_text("app v0", encoding="utf-8")
        (self.bundle / "README.md").write_text("readme", encoding="utf-8")
        (self.bundle / "start_offline.bat").write_text("bundle only", encoding="utf-8")
        (self.bundle / "_deps" / "site-packages").mkdir(parents=True)
        (self.bundle / "_deps" / "site-packages" / "dep.py").write_text("# dep", encoding="utf-8")
        (self.bundle / "reviewhub" / "__pycache__" / "old.pyc").write_bytes(b"old")
        self.zip = self.tmp / "bundle.zip"

    def test_source_files_excludes_pycache_and_pyc(self):
        rels = [p.as_posix() for p in self.mod.source_files(self.repo)]
        self.assertEqual(
            sorted(rels),
            ["README.md", "app.py", "reviewhub/docx_merge.py", "static/app.js"],
        )

    def test_check_reports_drift_without_writing(self):
        res = self.mod.sync_bundle(self.repo, self.bundle, self.zip, check=True)
        self.assertTrue(res["drift"])
        self.assertEqual(res["copied"], [])
        self.assertIn("app.py", res["outdated"])
        self.assertNotIn("README.md", res["outdated"])
        self.assertIsNone(res["zip"])
        self.assertFalse(self.zip.exists())
        self.assertEqual((self.bundle / "app.py").read_text(encoding="utf-8"), "app v0")
        self.assertEqual((self.bundle / "README.md").read_text(encoding="utf-8"), "readme")

    def test_sync_copies_files_preserves_bundle_only_and_builds_zip(self):
        res = self.mod.sync_bundle(self.repo, self.bundle, self.zip)
        self.assertTrue(res["drift"])
        self.assertEqual(sorted(res["copied"]), sorted(res["outdated"]))
        self.assertEqual(
            sorted(res["copied"]),
            ["app.py", "reviewhub/docx_merge.py", "static/app.js"],
        )
        self.assertIn("README.md", res["up_to_date"])
        self.assertEqual((self.bundle / "app.py").read_text(encoding="utf-8"), "app v1")
        self.assertEqual(
            (self.bundle / "start_offline.bat").read_text(encoding="utf-8"), "bundle only"
        )
        self.assertTrue((self.bundle / "_deps" / "site-packages" / "dep.py").is_file())

        with zipfile.ZipFile(self.zip) as z:
            names = set(z.namelist())
            self.assertIn("start_offline.bat", names)
            self.assertIn("reviewhub/docx_merge.py", names)
            self.assertIn("_deps/site-packages/dep.py", names)
            self.assertNotIn("reviewhub/__pycache__/old.pyc", names)
            self.assertNotIn("reviewhub/__pycache__/x.cpython-311.pyc", names)
            self.assertNotIn("reviewhub/docx_merge.pyc", names)
            self.assertEqual(z.read("app.py"), b"app v1")

        again = self.mod.sync_bundle(self.repo, self.bundle, self.zip, check=True)
        self.assertFalse(again["drift"])
        self.assertEqual(again["copied"], [])

    def test_no_zip_mode_skips_archive(self):
        res = self.mod.sync_bundle(
            self.repo, self.bundle, self.zip, build_zip=False
        )
        self.assertTrue(res["drift"])
        self.assertIsNone(res["zip"])
        self.assertFalse(self.zip.exists())
        self.assertEqual((self.bundle / "app.py").read_text(encoding="utf-8"), "app v1")

    def test_missing_bundle_dir_raises(self):
        with self.assertRaises(FileNotFoundError):
            self.mod.sync_bundle(self.repo, self.tmp / "nope", self.zip)

    def test_cli_check_exit_code(self):
        base = ["--repo-root", str(self.repo), "--bundle", str(self.bundle), "--zip", str(self.zip)]
        self.assertEqual(self.mod.main(["--check", *base]), 1)
        self.mod.sync_bundle(self.repo, self.bundle, self.zip, build_zip=False)
        self.assertEqual(self.mod.main(["--check", *base]), 0)


if __name__ == "__main__":
    unittest.main()
