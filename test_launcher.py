# -*- coding: utf-8 -*-
"""Launcher zaxira zanjiri: internet -> kesh -> .exe ichidagi nusxa.

    python -m unittest test_launcher
"""
import os
import tempfile
import unittest
from unittest import mock

import launcher

GOOD = "class App: pass\nVERSION = {!r}\ndef main(): pass\n"
BROKEN = "class App: pass\ndef main(): pass\nraise RuntimeError('buzuq')\n"


class LoadModuleTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.cache = os.path.join(tmp.name, "hisobfaktura_core.py")
        self.bundled = os.path.join(tmp.name, "zaxira.py")
        self._write(self.bundled, GOOD.format("zaxira"))
        for name, value in (
            ("_cache_dir", tmp.name),
            ("_bundled_fallback_path", self.bundled),
        ):
            patcher = mock.patch.object(launcher, name, return_value=value)
            patcher.start()
            self.addCleanup(patcher.stop)

    @staticmethod
    def _write(path, text):
        with open(path, "w", encoding="utf-8") as f:
            f.write(text)

    def _load(self, downloaded):
        effect = {"side_effect": downloaded} if isinstance(downloaded, Exception) else {
            "return_value": downloaded
        }
        with mock.patch.object(launcher, "_load_from_url", **effect):
            return launcher.load_module()

    def test_new_version_runs_and_is_cached(self):
        module, status = self._load(GOOD.format("yangi"))
        self.assertEqual(module.VERSION, "yangi")
        self.assertTrue(status.startswith("✓"))
        self.assertIn("yangi", launcher._read_text(self.cache))

    def test_broken_version_keeps_the_last_working_cache(self):
        self._write(self.cache, GOOD.format("kesh"))
        module, status = self._load(BROKEN)
        self.assertEqual(module.VERSION, "kesh")
        self.assertIn("buzuq", status)
        self.assertIn("kesh", launcher._read_text(self.cache))

    def test_offline_uses_the_cache(self):
        self._write(self.cache, GOOD.format("kesh"))
        module, _ = self._load(OSError("tarmoq yo'q"))
        self.assertEqual(module.VERSION, "kesh")

    def test_offline_without_cache_uses_the_bundled_copy(self):
        module, _ = self._load(OSError("tarmoq yo'q"))
        self.assertEqual(module.VERSION, "zaxira")

    def test_broken_cache_falls_back_to_the_bundled_copy(self):
        self._write(self.cache, BROKEN)
        module, _ = self._load(OSError("tarmoq yo'q"))
        self.assertEqual(module.VERSION, "zaxira")


if __name__ == "__main__":
    unittest.main()
