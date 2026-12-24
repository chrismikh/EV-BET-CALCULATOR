import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from PyQt6.QtWidgets import QApplication, QLineEdit, QMainWindow, QMessageBox

from src.dialogs import SettingsDialog
from src.result_settings import ResultSettings


# Only a deterministic stand-in for DPAPI used in tests. Production uses the
# native Windows encryption calls; none of these fake credentials are real.
def fake_protect(data):
    return b"mock-encrypted:" + bytes(value ^ 42 for value in data)


def fake_unprotect(data):
    if not data.startswith(b"mock-encrypted:"):
        raise OSError("Invalid mock protected data")
    return bytes(value ^ 42 for value in data[len(b"mock-encrypted:"):])


class ResultSettingsTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.path = Path(self.temporary.name) / "config" / "result_api_keys.dpapi"
        self.environment = {
            "CITO_API_KEY": "fake-cito-env",
            "API_SPORTS_API_KEY": "fake-sports-env",
        }

    def settings(self, **overrides):
        kwargs = dict(path=self.path, protect=fake_protect, unprotect=fake_unprotect, environ=self.environment)
        kwargs.update(overrides)
        return ResultSettings(**kwargs)

    def test_construction_and_environment_lookup_do_not_create_files(self):
        settings = self.settings()
        self.assertFalse(self.path.parent.exists())
        self.assertEqual(settings.stored_keys(), {})
        self.assertEqual(settings.keys(), {"cito": "fake-cito-env", "api_sports": "fake-sports-env"})
        self.assertFalse(self.path.parent.exists())

    def test_local_override_round_trips_as_protected_bytes(self):
        settings = self.settings()
        self.assertTrue(settings.set_keys({"cito": "fake-local-1", "oddspapi": "fake-local-2"}))
        saved = self.path.read_bytes()
        self.assertNotIn(b"fake-local-1", saved)
        self.assertNotIn(b"fake-local-2", saved)
        self.assertNotIn(b"fake-sports-env", saved)

        reopened = self.settings()
        self.assertEqual(reopened.stored_keys(), {"cito": "fake-local-1", "oddspapi": "fake-local-2"})
        self.assertEqual(reopened.keys(), {
            "cito": "fake-local-1", "oddspapi": "fake-local-2", "api_sports": "fake-sports-env",
        })

        merged = reopened.keys()
        merged["cito"] = "different-value"
        self.assertEqual(reopened.keys()["cito"], "fake-local-1")

    def test_blank_override_restores_environment_and_clear_removes_file(self):
        settings = self.settings()
        self.assertTrue(settings.set_keys({"cito": "new-value"}))
        self.assertTrue(settings.set_keys({"cito": " ", "oddspapi": "new-other"}))
        self.assertEqual(settings.keys()["cito"], "fake-cito-env")
        self.assertTrue(settings.set_keys({}))
        self.assertFalse(self.path.exists())
        self.assertEqual(settings.keys(), {"cito": "fake-cito-env", "api_sports": "fake-sports-env"})

    def test_protection_failure_falls_back_to_memory_without_creating_file(self):
        def unavailable(_):
            raise OSError("fake-local-secret should never appear in the status")

        settings = self.settings(protect=unavailable)
        self.assertFalse(settings.set_keys({"cito": "fake-local-secret"}))
        self.assertEqual(settings.keys()["cito"], "fake-local-secret")
        self.assertFalse(self.path.parent.exists())
        self.assertIn("only to this session", settings.storage_message)
        self.assertNotIn("fake-local-secret", settings.storage_message)
        self.assertEqual(self.settings().keys()["cito"], "fake-cito-env")

    def test_unreadable_file_is_not_overwritten_on_read(self):
        self.path.parent.mkdir()
        original_bytes = b"not-a-protected-file"
        self.path.write_bytes(original_bytes)
        settings = self.settings()
        self.assertEqual(settings.keys()["cito"], "fake-cito-env")
        self.assertIn("could not be opened", settings.storage_message)
        self.assertEqual(self.path.read_bytes(), original_bytes)

    @unittest.skipUnless(os.name == "nt", "DPAPI requires Windows")
    def test_native_dpapi_round_trip_with_temporary_store(self):
        settings = ResultSettings(self.path, environ={})
        if not settings.set_keys({"cito": "fake-native-test"}):
            self.skipTest("DPAPI is unavailable in this execution environment")
        self.assertNotIn(b"fake-native-test", self.path.read_bytes())
        reopened = ResultSettings(self.path, environ={})
        self.assertEqual(reopened.keys(), {"cito": "fake-native-test"})

    def test_invalid_key_type_is_rejected_without_writing(self):
        settings = self.settings()
        with self.assertRaises(ValueError):
            settings.set_keys({"cito": 17})
        self.assertFalse(self.path.exists())


class _SettingsParent(QMainWindow):
    def __init__(self, settings):
        super().__init__()
        self.result_settings = settings
        self.dark_mode = True

    def on_theme_toggled(self, checked):
        self.dark_mode = not checked


class ResultSettingsUITests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance()
        if cls.app is None:
            cls.app = QApplication([])

    def test_masked_keys_save_and_clear_without_copying_environment_keys(self):
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / "keys.dpapi"
            settings = ResultSettings(path, protect=fake_protect, unprotect=fake_unprotect,
                                      environ={"API_SPORTS_API_KEY": "fake-env-test"})
            parent = _SettingsParent(settings)
            dialog = SettingsDialog(parent)
            try:
                tabs = [dialog.tabs.tabText(i) for i in range(dialog.tabs.count())]
                self.assertEqual([name.replace("&&", "&") for name in tabs],
                                 ["General", "Result Tracking", "Import & Export", "Data Management"])
                for edit in dialog.result_api_edits.values():
                    self.assertEqual(edit.echoMode(), QLineEdit.EchoMode.Password)
                self.assertEqual(dialog.result_api_edits["api_sports"].text(), "")
                self.assertIn("environment variable", dialog.result_api_statuses["api_sports"].text())
                dialog.result_api_edits["cito"].setText("fake-user-test")
                dialog.btn_save_result_keys.click()
                self.assertEqual(settings.stored_keys(), {"cito": "fake-user-test"})
                self.assertIn("Configured locally", dialog.result_api_statuses["cito"].text())
                with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes):
                    dialog.btn_clear_result_keys.click()
                self.assertFalse(path.exists())
                self.assertEqual(settings.keys(), {"api_sports": "fake-env-test"})
                self.assertEqual(dialog.result_api_edits["cito"].text(), "")
            finally:
                dialog.close()
                parent.close()
                dialog.deleteLater()
                parent.deleteLater()
                self.app.processEvents()


if __name__ == "__main__":
    unittest.main()
