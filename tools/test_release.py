"""Small offline release tests. No Office, certificate or real deployment needed."""
import json
from pathlib import Path
import subprocess
import tempfile
import unittest
from unittest.mock import patch
import zipfile

from package_legacy import ADMIN, STUDENT, allowed, check_endpoint
import release


class ReleaseTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.dist = Path(temp.name).resolve()
        self.releases = self.dist / "releases"
        self.releases.mkdir()

    def publish(self, version):
        sources = {"admin": dict.fromkeys(ADMIN, b"admin"), "student": dict.fromkeys(STUDENT, b"student")}
        for index in range(66):
            sources["student"][f"Exams/mos-2019/{index}/exam.json"] = b"{}"
        for app, count in (("word", 67), ("excel", 40), ("powerpoint", 3)):
            for number in range(1, count + 1):
                sources["student"][f"Exams/mos-2016/{app}/practice/project-{number:02}/exam.json"] = b"{}"
        folder = self.releases / version
        with tempfile.TemporaryDirectory(dir=self.dist) as scratch:
            stage = Path(scratch) / "stage"
            release.package(stage, version, sources, False)
            release.publish(stage, folder, version, None)
        release.select(self.dist, folder, version, None)
        return folder

    def test_admin_includes_score_page_and_api(self):
        for required in ("app/scores.php", "app/scoreboard.php"):
            self.assertIn(required, ADMIN)
            incomplete = {name: release.ROOT / "Webadmin" / name for name in ADMIN - {required}}
            with self.assertRaisesRegex(ValueError, "Incomplete admin package"):
                release.package(self.dist / Path(required).stem, "2.0.0", {"admin": incomplete}, False)

    def test_admin_theme_and_legacy_rollback(self):
        self.assertIn("public/theme.css", ADMIN)
        css = (release.ROOT / "Webadmin/public/admin.css").read_bytes()
        self.assertIn(b"theme.css", css)
        old = dict.fromkeys(ADMIN - {"public/theme.css", "app/scoreboard.php", "app/scores.php"}, b"legacy")
        release.package(self.dist / "old", "1.0.0", {"admin": old}, False)
        old["public/admin.css"] = css
        with self.assertRaisesRegex(ValueError, "Incomplete admin package"):
            release.package(self.dist / "missing", "2.0.0", {"admin": old}, False)

    def test_student_package_rejects_missing_2016_bank(self):
        student = dict.fromkeys(STUDENT, b"student")
        for index in range(66):
            student[f"Exams/mos-2019/{index}/exam.json"] = b"{}"
        with self.assertRaisesRegex(ValueError, "Incomplete MOS 2016 bank"):
            release.package(self.dist / "stage", "1.0.0", {"student": student}, False)

    def test_separation(self):
        for path in ["Webadmin/public/api.php", "Exams/../setup.php", "Exams/test/accounts.sqlite",
                     "Exams/test/first-admin.json", "Exams/a.key", "Exams/account-api.txt", "Exams/test.pfx",
                     "Exams/data.accdb", "Exams/admin-password.txt", r"Exams/a\..\foo.jpg"]:
            self.assertFalse(allowed("student", path), path)
        for path in ["storage/accounts.sqlite-wal", "storage/first-admin.json", "MosTrainer.exe"]:
            self.assertFalse(allowed("admin", path), path)

    def test_endpoint(self):
        for url in ["https://user:password@example.org/api.php", "http://example.org/a",
                    "https://example.org/a?key=1", "https://example.org/api\npassword"]:
            with self.assertRaises(ValueError):
                check_endpoint(url)
        self.assertEqual(check_endpoint("https://example.org/a"), b"https://example.org/a\n")

    def test_rollback(self):
        first = self.publish("1.0.0")
        second = self.publish("2.0.0")
        release.rollback(self.dist, "1.0.0")
        current = self.dist / "current.json"
        self.assertEqual(json.loads(current.read_text())["version"], "1.0.0")
        before = current.read_bytes()
        with (second / "Webadmin.zip").open("ab") as stream:
            stream.write(b"tampered")
        with self.assertRaises(ValueError):
            release.rollback(self.dist, "2.0.0")
        self.assertEqual(current.read_bytes(), before)
        with self.assertRaises(ValueError):
            release.rollback(self.dist, "../x")
        with self.assertRaises(ValueError):
            release.verify(first, "1.0.0", "A" * 40)

    def test_tampered_inventory_and_unexpected_files(self):
        folder = self.publish("1.2.3")
        manifest = folder / "manifest.json"
        data = json.loads(manifest.read_text())
        data["packages"]["student"]["files"][0]["bytes"] += 1
        release.write_json(manifest, data)
        with self.assertRaises(ValueError):
            release.verify(folder, "1.2.3")
        with zipfile.ZipFile(folder / "Webadmin.zip", "a") as archive:
            archive.writestr("Webadmin/storage/accounts.sqlite", b"secret")
        with self.assertRaises(ValueError):
            release.inventory(folder / "Webadmin.zip", "admin")

    def test_failed_tests_prevent_packaging_and_clean_work(self):
        with patch.object(release, "powershell", side_effect=[None, subprocess.CalledProcessError(1, "tests")]), \
                patch.object(release, "package") as pack:
            with self.assertRaises(subprocess.CalledProcessError):
                release.build(self.dist, "1.0.0", None, None)
            pack.assert_not_called()
        self.assertEqual(list(self.dist.iterdir()), [self.releases])

    def test_failed_publication_cleans_staging_and_preserves_pointer(self):
        first = self.publish("1.0.0")
        pointer = (self.dist / "current.json").read_bytes()
        with self.assertRaises(ValueError):
            release.publish(first, self.releases / "2.0.0", "2.0.0", None)
        self.assertEqual(list(self.releases.iterdir()), [first])
        self.assertEqual((self.dist / "current.json").read_bytes(), pointer)

    def test_failed_pointer_replace_preserves_current(self):
        first = self.publish("1.0.0")
        pointer = (self.dist / "current.json").read_bytes()
        with patch.object(Path, "replace", side_effect=PermissionError("locked")):
            with self.assertRaises(PermissionError):
                release.select(self.dist, first, "1.0.0", None)
        self.assertEqual((self.dist / "current.json").read_bytes(), pointer)
        self.assertEqual(list(self.dist.glob(".current-*")), [])


if __name__ == "__main__":
    unittest.main()
