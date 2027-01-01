import hashlib, json, tempfile, unittest, urllib.error, io
from pathlib import Path
import lxc_updater

class Response:
    def __init__(self, data): self.data, self.offset = data, 0
    def __enter__(self): return self
    def __exit__(self, *args): return False
    def read(self, size=-1):
        if size < 0: size = len(self.data) - self.offset
        chunk = self.data[self.offset:self.offset + size]; self.offset += len(chunk); return chunk

class UpdaterTests(unittest.TestCase):
    def test_version_key(self):
        self.assertEqual(lxc_updater.version_key("v0.5.10"), (0,5,10))
        self.assertGreater(lxc_updater.version_key("0.6.0"), lxc_updater.version_key("0.5.99"))
        with self.assertRaises(ValueError): lxc_updater.version_key("latest")
    def test_latest_release_metadata_and_digest(self):
        body = json.dumps({"tag_name":"v0.6.0","draft":False,"prerelease":False,"assets":[{
            "name":lxc_updater.INSTALLER_ASSET,"browser_download_url":"https://github.com/example/release/setup.exe",
            "digest":"sha256:"+"a"*64,"size":1234}]}).encode()
        result = lxc_updater.get_latest_release("0.5.4", opener=lambda *a,**k: Response(body))
        self.assertEqual(result["version"],"0.6.0"); self.assertEqual(result["sha256"],"a"*64)
    def test_no_update_when_current_is_latest(self):
        body = json.dumps({"tag_name":"v0.5.4","draft":False,"prerelease":False,"assets":[]}).encode()
        self.assertIsNone(lxc_updater.get_latest_release("0.5.4", opener=lambda *a,**k: Response(body)))

    def test_missing_github_release_is_treated_as_no_update(self):
        def missing_release(*args, **kwargs):
            raise urllib.error.HTTPError("https://api.github.com/releases/latest",404,"Not Found",{},io.BytesIO(b"{}"))
        self.assertIsNone(lxc_updater.get_latest_release("0.5.8", opener=missing_release))
    def test_download_verifies_hash_and_saves(self):
        payload=b"test installer bytes"
        release={"version":"0.6.0","url":"https://github.com/example/release/setup.exe",
                 "sha256":hashlib.sha256(payload).hexdigest(),"size":len(payload)}
        with tempfile.TemporaryDirectory() as folder:
            path=lxc_updater.download_release(release,folder,opener=lambda *a,**k:Response(payload))
            self.assertTrue(path.exists()); self.assertEqual(path.read_bytes(),payload)
            self.assertFalse(list(Path(folder).glob("*.part")))
    def test_download_rejects_hash_mismatch(self):
        release={"version":"0.6.0","url":"https://github.com/example/release/setup.exe","sha256":"0"*64,"size":5}
        with tempfile.TemporaryDirectory() as folder:
            with self.assertRaisesRegex(RuntimeError,"SHA-256"):
                lxc_updater.download_release(release,folder,opener=lambda *a,**k:Response(b"wrong"))
            self.assertFalse(list(Path(folder).glob("*.part")))

    def test_effective_app_exposes_update_command(self):
        app_source = (Path(__file__).resolve().parents[1] / "app.py").read_text(encoding="utf-8")
        self.assertIn("def check_for_updates(self, silent=False):", app_source)
        self.assertIn('label="Kiểm tra cập nhật…"', app_source)

    def test_release_without_digest_is_rejected(self):
        body = json.dumps({"tag_name":"v0.6.0","draft":False,"prerelease":False,"assets":[{
            "name":lxc_updater.INSTALLER_ASSET,
            "browser_download_url":"https://github.com/example/release/setup.exe",
            "size":100
        }]}).encode()
        with self.assertRaisesRegex(RuntimeError, "SHA-256"):
            lxc_updater.get_latest_release("0.5.7", opener=lambda *a,**k: Response(body))

    def test_rejects_non_github_download_url(self):
        release={"version":"0.6.0","url":"http://evil.invalid/setup.exe","sha256":"a"*64}
        with tempfile.TemporaryDirectory() as folder:
            with self.assertRaises(ValueError):
                lxc_updater.download_release(release,folder,opener=lambda *a,**k:Response(b"x"))


    def test_backup_installation_copies_app_and_keeps_user_files_separate(self):
        import tempfile
        with tempfile.TemporaryDirectory() as temp:
            base=Path(temp); app_dir=base/"Program Files"/"LXC"
            app_dir.mkdir(parents=True); (app_dir/"LXC.exe").write_bytes(b"app")
            user_workbook=base/"Documents"/"orders.xlsx"
            user_workbook.parent.mkdir(); user_workbook.write_bytes(b"workbook")
            backup=lxc_updater.backup_installation(app_dir,base/"Updates"/"Backups")
            self.assertEqual((backup/"LXC.exe").read_bytes(),b"app")
            self.assertTrue((backup/"lxc-backup-manifest.json").exists())
            self.assertEqual(user_workbook.read_bytes(),b"workbook")

    def test_backup_rejects_backup_inside_install_directory(self):
        import tempfile
        with tempfile.TemporaryDirectory() as temp:
            app_dir=Path(temp)/"LXC"; app_dir.mkdir()
            with self.assertRaises(ValueError):
                lxc_updater.backup_installation(app_dir,app_dir/"Backups")


    def test_release_version_is_consistent_with_installer_target(self):
        patch = (Path(__file__).resolve().parents[1] / "patch_auto_update_071.py").read_text(encoding="utf-8")
        installer = (Path(__file__).resolve().parents[1] / "installer.iss").read_text(encoding="utf-8")
        self.assertIn('APP_VERSION = "0.5.8"', patch)
        self.assertIn('#define MyAppVersion "0.5.8"', installer)

if __name__ == "__main__": unittest.main()
