import hashlib
import shutil
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from scripts.build_release import (
    CATALOG_SOURCE, CATALOG_TARGET, RELEASE_FILES, ROOT, build_release, extract_release, verify_release,
)


class ReleaseTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def _write_checksum(self, path):
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        path.with_suffix(".zip.sha256").write_text(f"{digest}  {path.name}\n",
                                                  encoding="ascii", newline="\n")

    def _copy_source(self):
        source = self.root / "source"
        for name in RELEASE_FILES:
            target = source / name
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(ROOT / (CATALOG_SOURCE if name == CATALOG_TARGET else name), target)
        return source

    def test_package_contains_only_allowlisted_sources(self):
        source = self._copy_source()
        (source / CATALOG_TARGET).write_bytes(b"private test marker")
        for name in ("data.json", "report.docx", "local.wsbackup", "Templates/secret.docx",
                     "src/private_fixture.py", ".venv/local.py"):
            target = source / name
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text("synthetic fixture", encoding="utf-8")

        archive = build_release(source, self.root / "dist")
        version = verify_release(archive)
        self.assertEqual(archive.name, f"word-support-{version}-windows.zip")
        with ZipFile(archive) as package:
            self.assertEqual(tuple(package.namelist()), RELEASE_FILES)
            self.assertEqual(package.read(CATALOG_TARGET), (ROOT / CATALOG_SOURCE).read_bytes())
        self.assertEqual(extract_release(archive, self.root / "install"), version)
        self.assertTrue((self.root / "install" / "main.py").exists())
        self.assertFalse((self.root / "install" / "data.json").exists())

    def test_checksum_mismatch_prevents_extraction(self):
        archive = build_release(ROOT, self.root / "dist")
        with archive.open("ab") as stream:
            stream.write(b"modified")
        with self.assertRaisesRegex(ValueError, "SHA-256"):
            extract_release(archive, self.root / "install")
        self.assertFalse((self.root / "install").exists())

    def test_unlisted_file_rejected_even_with_matching_checksum(self):
        archive = build_release(ROOT, self.root / "dist")
        with ZipFile(archive, "a") as package:
            package.writestr("data.json", b"synthetic fixture")
        self._write_checksum(archive)
        with self.assertRaisesRegex(ValueError, "Danh mục"):
            extract_release(archive, self.root / "install")
        self.assertFalse((self.root / "install").exists())

    def test_rebuilding_same_source_produces_identical_bytes(self):
        output = self.root / "dist"
        first = build_release(ROOT, output)
        duplicate = build_release(ROOT, self.root / "second")
        self.assertEqual(first.read_bytes(), duplicate.read_bytes())
        self.assertEqual(build_release(ROOT, output), first)

    def test_reused_version_does_not_overwrite_published_package(self):
        source = self._copy_source()
        output = self.root / "dist"
        archive = build_release(source, output)
        original = archive.read_bytes()
        (source / "README.md").write_text("changed", encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "tăng VERSION"):
            build_release(source, output)
        self.assertEqual(archive.read_bytes(), original)
        verify_release(archive)
