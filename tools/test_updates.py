"""Offline update checks. Never run an installer or touch user preferences."""

import io
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

import downloader_app as app


class UpdateTests(unittest.TestCase):
    def setUp(self):
        self.folder = self.enterContext(tempfile.TemporaryDirectory())
        self.enterContext(patch.object(app, "app_data_dir", return_value=self.folder))
        self.enterContext(patch.object(app, "APP_VERSION", "v1.27"))
        self.enterContext(patch.object(app.threading.Thread, "start", app.threading.Thread.run))

    def test_update_from_127(self):
        assets = [
            {"name": name, "browser_download_url": "https://example.org/" + name}
            for name in ("GandalfOSINT.exe", "GandalfOSINT.dmg", "GandalfOSINT-Intel.dmg",
                         "GandalfOSINT-Intel.zip", "GandalfOSINT.zip", "GandalfOSINT-Setup.exe")
        ]
        release = {"tag_name": "v1.28", "assets": assets}
        for windows, cpu, expected in [
            (False, "arm64", "GandalfOSINT.zip"),
            (False, "x86_64", "GandalfOSINT-Intel.zip"),
            (True, "AMD64", "GandalfOSINT-Setup.exe"),
        ]:
            with self.subTest(cpu=cpu), patch.object(app, "IS_MACOS", not windows), \
                    patch.object(app, "IS_WINDOWS", windows), patch.object(app.platform, "machine", return_value=cpu):
                api = app.Api()
                api._emit = Mock()
                payload = io.BytesIO(b"update")
                payload.headers = {"Content-Length": "6"}
                responses = [io.BytesIO(json.dumps(release).encode()), payload]
                with patch.object(app.urllib.request, "urlopen", side_effect=responses) as fetch:
                    api.check_for_update()
                self.assertEqual([c.args[0].full_url for c in fetch.call_args_list],
                                 [app.RELEASE_API_URL, "https://example.org/" + expected])
                pending = app.pending_update_status()
                self.assertEqual(pending["latest_version"], "v1.28")
                self.assertEqual(pending["name"], expected)
                self.assertEqual(Path(pending["path"]).read_bytes(), b"update")
                self.assertEqual(api._emit.call_args.args[0], "update_download_done")
                api.running = True
                self.assertEqual(api.install_update_now()["state"], "busy")
                api.running = False
                installer = "start_windows_installer_update" if windows else "start_macos_zip_install"
                with patch.object(app, installer, return_value=True) as install:
                    self.assertTrue(app.install_pending_update_on_startup())
                    install.assert_called_once_with(pending["path"])
                with patch.object(app, "APP_VERSION", "v1.28"):
                    self.assertIsNone(app.pending_update_status())

    def test_missing_mac_build_does_not_switch_architecture(self):
        with patch.object(app, "IS_MACOS", True), patch.object(app, "IS_WINDOWS", False):
            for cpu, wrong_file in [("arm64", "GandalfOSINT-Intel.zip"), ("x86_64", "GandalfOSINT.zip")]:
                with patch.object(app.platform, "machine", return_value=cpu):
                    self.assertIsNone(app.select_release_asset([
                        {"name": wrong_file, "browser_download_url": "https://example.org/" + wrong_file}]))

    def test_no_downgrade_or_dev_install(self):
        self.assertTrue(app.is_newer_version("v1.100", "v1.99"))
        for candidate in ("v1.27", "v1.26", "dev"):
            self.assertFalse(app.is_newer_version(candidate, "v1.27"))
        self.assertFalse(app.is_newer_version("v1.28", "dev"))
