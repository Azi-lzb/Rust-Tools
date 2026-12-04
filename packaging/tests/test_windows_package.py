"""Packaging-only regressions using fake files in an isolated temporary repo."""
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import unittest
import zipfile

SCRIPT = Path(__file__).resolve().parents[1] / "windows-package.ps1"


@unittest.skipUnless(os.name == "nt", "Windows PowerShell packaging")
class PackageTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="rusttools-package-test-")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        subprocess.run(["git", "init", "-b", "main", str(self.root)], check=True, capture_output=True)
        for name in ("dist/python", "archives", "staging"):
            (self.root / name).mkdir(parents=True)
        for name in ("config.xlsx", "README.md", "dist/RustTools.exe", "dist/python/runtime-marker.txt"):
            (self.root / name).write_bytes(b"synthetic packaging fixture")

    def package(self, *args):
        return subprocess.run([
            shutil.which("pwsh") or "powershell", "-NoProfile", "-File", str(SCRIPT),
            "-ProjectRoot", str(self.root), "-StageRoot", str(self.root / "staging"),
            "-ArchiveDirectory", str(self.root / "archives"), *args,
        ], capture_output=True, text=True, encoding="utf-8", errors="replace")

    def test_includes_cells_but_excludes_external_xls_converter_and_words(self):
        for folder, names in (("aspose", ("AsposeWorker.exe", "AsposeWorker.dll", "AsposeWorker.runtimeconfig.json", "Aspose.Cells.dll", "coreclr.dll", "AsposeWorker.pdb")), ("aspose-words", ("Aspose.Words.dll",))):
            worker = self.root / "dist/workers" / folder
            worker.mkdir(parents=True)
            for name in names:
                (worker / name).write_bytes(b"synthetic")
        (self.root / "dist/workers/MANIFEST.json").write_text("{}", encoding="utf-8")
        converter = self.root / "dist/workers/xls-converter/xlsx-research.exe"
        converter.parent.mkdir()
        converter.write_bytes(b"resourced independent converter")
        release = self.root / "built.exe"
        release.write_bytes(b"new release binary fixture")
        result = self.package("-ConfigWorkbook", str(self.root / "config.xlsx"),
                              "-Executable", str(release))
        self.assertEqual(result.returncode, 0, result.stderr)
        archives = list((self.root / "archives").glob("*TEST-main*.zip"))
        self.assertEqual(len(archives), 1)
        with zipfile.ZipFile(archives[0]) as archive:
            names = {name.replace("\\", "/") for name in archive.namelist()}
            self.assertEqual(archive.read("RustTools.exe"), release.read_bytes())
            self.assertIn("workers/aspose/Aspose.Cells.dll", names)
            self.assertFalse(any(name.startswith("workers/xls-converter/") for name in names))
            self.assertFalse(any(name.startswith("workers/aspose-words/") or name.endswith(".pdb") for name in names))
            self.assertNotIn("workers/MANIFEST.json", names)
            self.assertIn("config/config.xlsx", names)
            self.assertIn("python/runtime-marker.txt", names)
        self.assertEqual(list((self.root / "staging").iterdir()), [])

    def test_release_requires_acceptance_and_main(self):
        self.assertNotEqual(self.package("-PackageKind", "release").returncode, 0)
        subprocess.run(["git", "-C", str(self.root), "symbolic-ref", "HEAD", "refs/heads/feature/mock"], check=True)
        self.assertNotEqual(self.package("-PackageKind", "release", "-ReleaseAccepted").returncode, 0)
        self.assertEqual(list((self.root / "archives").iterdir()), [])


if __name__ == "__main__":
    unittest.main(verbosity=2)
