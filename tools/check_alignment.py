"""Check release conventions without importing either Windows application."""
import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PARTVERA = ROOT / "Partvera"
RISKORA = ROOT / "CE_Checklist_Workbench"


class Alignment(unittest.TestCase):
    def test_offline_copies(self):
        for file in ("web/foundation.css", "setup_env.ps1"):
            with self.subTest(file=file):
                self.assertEqual((PARTVERA / file).read_text("utf-8-sig"),
                                 (RISKORA / file).read_text("utf-8-sig"))

    def test_versions_and_assets(self):
        for folder, name in ((PARTVERA, "Partvera"), (RISKORA, "Riskora")):
            with self.subTest(product=name):
                version = (folder / "VERSION").read_text("utf-8-sig").strip()
                self.assertRegex(version, r"^(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}$")
                self.assertLessEqual(max(map(int, version.split("."))), 65535)
                self.assertIn("## " + version, (folder / "CHANGELOG.md").read_text("utf-8").splitlines())
                html = (folder / "web/index.html").read_text("utf-8")
                self.assertLess(html.index("foundation.css"), html.index("style.css"))
                self.assertIn('id="app-version"', html)
                build = (folder / "build_release.ps1").read_text("utf-8-sig")
                self.assertIn(f"$product = '{name}'", build)
                for asset in ("VERSION", "web/foundation.css", "file_version_info.template"):
                    self.assertIn(asset, build)
                    self.assertTrue((folder / asset).is_file())
                self.assertIn(".venv/Scripts/python.exe", build)
                self.assertNotIn("clean_env", build)
                template = (folder / "file_version_info.template").read_text("utf-8")
                self.assertEqual(template.count("@VERSION_QUAD@"), 2)
                self.assertEqual(template.count("@VERSION_TUPLE@"), 2)
                self.assertIn(name + ".exe", template)

    def test_common_dependencies(self):
        def pins(folder):
            result = {}
            for line in (folder / "requirements.txt").read_text("utf-8").splitlines():
                if line.strip() and not line.startswith("#"):
                    package, version = line.split("==")
                    result[re.sub(r"[-_.]+", "-", package.lower())] = version
            return result

        left, right = pins(PARTVERA), pins(RISKORA)
        common = left.keys() & right.keys()
        self.assertTrue({"pyinstaller", "pywebview", "openpyxl"} <= common)
        for package in common:
            with self.subTest(package=package):
                self.assertEqual(left[package], right[package])


if __name__ == "__main__":
    unittest.main()
