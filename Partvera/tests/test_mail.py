import json
import sys
import threading
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import MagicMock, PropertyMock, patch

from ce_mail import MailDataManager, OutlookService, SettingsStore, VENDOR_PRESET_KEY, normalize_recipients


class TestMailHelpers(unittest.TestCase):
    def test_normalize_recipients_splits_dedupes_and_preserves_order(self):
        raw = "Alice@a.com, bob@b.com;\nALICE@a.com\r\ncarol@c.com; ;"
        self.assertEqual(normalize_recipients(raw), "Alice@a.com; bob@b.com; carol@c.com")
        self.assertEqual(normalize_recipients("a@x.com；b@x.com，c@x.com、A@x.com"), "a@x.com; b@x.com; c@x.com")
        self.assertEqual(normalize_recipients(""), "")

    def test_manager_migrates_legacy_templates_and_syncs_vendor_order(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            target = root / "appdata" / "mail_templates.json"
            legacy = root / "templates.json"
            legacy.write_text(
                json.dumps({
                    "templates": [{"id": "t1", "name": "NPI", "subject": "{專案名稱}", "body": "Hi {供應商}"}],
                    "presets": {VENDOR_PRESET_KEY: ["VendorA", "VendorB"]},
                    "contacts": {"VendorB": "b@b.com", "VendorC": "c@c.com"},
                }),
                encoding="utf-8",
            )
            dm = MailDataManager(filepath=str(target), legacy_path=str(legacy))
            data = dm.get_data()
            self.assertTrue(target.is_file())
            self.assertEqual(data["presets"][VENDOR_PRESET_KEY], ["VendorA", "VendorB", "VendorC"])
            self.assertEqual(list(data["contacts"].keys()), ["VendorB", "VendorC"])

            self.assertTrue(dm.reorder_vendors(["VendorC", "VendorA", "VendorB"]))
            reloaded = MailDataManager(filepath=str(target), legacy_path=str(legacy)).get_data()
            self.assertEqual(reloaded["presets"][VENDOR_PRESET_KEY], ["VendorC", "VendorA", "VendorB"])
            self.assertEqual(list(reloaded["contacts"].keys()), ["VendorC", "VendorB"])

    def test_manager_template_crud_reorder_and_export_import(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            target = root / "mail_templates.json"
            dm = MailDataManager(filepath=str(target), legacy_path=str(root / "missing.json"))
            added = dm.save_template(None, "新範本", "主旨", "內文", "a@a.com", "b@b.com")
            self.assertTrue(added["success"])
            dup_id = dm.duplicate_template(added["id"])
            self.assertIsNotNone(dup_id)
            self.assertTrue(dm.reorder_templates([dup_id, added["id"]]))
            ids = [t["id"] for t in dm.get_data()["templates"]]
            self.assertEqual(ids[:2], [dup_id, added["id"]])

            self.assertFalse(dm.delete_preset(VENDOR_PRESET_KEY))
            self.assertTrue(dm.set_preset_options("階段", ["EVT", "DVT", "EVT"]))
            self.assertEqual(dm.get_data()["presets"]["階段"], ["EVT", "DVT"])
            self.assertTrue(dm.delete_preset("階段"))

            exported = root / "share.json"
            self.assertTrue(dm.export_json(str(exported)))
            bad = root / "bad.json"
            bad.write_text('{"other": 1}', encoding="utf-8")
            ok_bad, _ = dm.import_json(str(bad))
            self.assertFalse(ok_bad)

            dm2 = MailDataManager(filepath=str(root / "second.json"), legacy_path=str(root / "missing.json"))
            ok_good, _ = dm2.import_json(str(exported))
            self.assertTrue(ok_good)
            self.assertEqual([t["id"] for t in dm2.get_data()["templates"]][:2], [dup_id, added["id"]])

    def test_deleted_vendor_with_contact_does_not_resurrect(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            target = root / "mail_templates.json"
            dm = MailDataManager(filepath=str(target), legacy_path=str(root / "missing.json"))
            self.assertTrue(dm.set_preset_options(VENDOR_PRESET_KEY, ["KeepVendor", "DropVendor"]))
            self.assertTrue(dm.set_vendor_contact("DropVendor", "drop@vendor.com"))
            self.assertTrue(dm.set_preset_options(VENDOR_PRESET_KEY, ["KeepVendor"]))

            data = dm.get_data()
            self.assertEqual(data["presets"][VENDOR_PRESET_KEY], ["KeepVendor"])
            self.assertNotIn("DropVendor", data["contacts"])

            reloaded = MailDataManager(filepath=str(target), legacy_path=str(root / "missing.json")).get_data()
            self.assertEqual(reloaded["presets"][VENDOR_PRESET_KEY], ["KeepVendor"])
            self.assertNotIn("DropVendor", reloaded["contacts"])

    def test_corrupted_json_creates_backup_and_falls_back(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            target = root / "mail_templates.json"
            target.write_text("{corrupt-json", encoding="utf-8")
            dm = MailDataManager(filepath=str(target), legacy_path=str(root / "missing.json"))
            backups = list(root.glob("mail_templates.json.corrupt.*"))
            self.assertEqual(len(backups), 1)
            self.assertEqual(backups[0].read_text(encoding="utf-8"), "{corrupt-json")
            self.assertGreater(len(dm.get_data()["templates"]), 0)

    def test_concurrent_writes_stay_valid_json(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            target = root / "mail_templates.json"
            dm = MailDataManager(filepath=str(target), legacy_path=str(root / "missing.json"))
            errors = []

            def worker(idx):
                try:
                    dm.save_template(None, f"T{idx}", f"Sub{idx}", f"Body{idx}")
                    dm.set_vendor_contact(f"V{idx}", f"v{idx}@test.com")
                except Exception as exc:
                    errors.append(exc)

            threads = [threading.Thread(target=worker, args=(i,)) for i in range(6)]
            for t in threads:
                t.start()
            for t in threads:
                t.join()

            self.assertEqual(errors, [])
            parsed = json.loads(target.read_text(encoding="utf-8"))
            self.assertIn("templates", parsed)
            self.assertEqual(list(root.glob("*.tmp")), [])

    def test_settings_store_load_update_and_corrupt_backup(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            settings_path = root / "settings.json"
            store = SettingsStore(filepath=str(settings_path))
            self.assertEqual(store.get(), {"schema_version": 1})
            self.assertFalse(settings_path.exists())

            res = store.update({"theme": "dark", "mailDraft": {"to": "qa@x.com"}})
            self.assertTrue(res["success"])
            reloaded = SettingsStore(filepath=str(settings_path))
            self.assertEqual(reloaded.get()["theme"], "dark")
            self.assertEqual(reloaded.get()["mailDraft"]["to"], "qa@x.com")

            settings_path.write_text("[not-an-object]", encoding="utf-8")
            recovered = SettingsStore(filepath=str(settings_path))
            self.assertEqual(recovered.get(), {"schema_version": 1})
            self.assertEqual(len(list(root.glob("settings.json.corrupt.*"))), 1)


class TestOutlookService(unittest.TestCase):
    def test_create_mail_draft_attaches_files_and_preserves_signature(self):
        with TemporaryDirectory() as tmp:
            att = Path(tmp) / "report.xlsx"
            att.write_text("dummy", encoding="utf-8")

            fake_range = MagicMock()
            fake_mail = MagicMock()
            fake_mail.GetInspector.WordEditor.Range.return_value = fake_range
            fake_app = MagicMock()
            fake_app.CreateItem.return_value = fake_mail

            fake_pythoncom = SimpleNamespace(CoInitialize=MagicMock(), CoUninitialize=MagicMock())
            fake_win32_client = SimpleNamespace(
                GetActiveObject=MagicMock(return_value=fake_app),
                Dispatch=MagicMock(return_value=fake_app),
            )
            fake_win32com = SimpleNamespace(client=fake_win32_client)

            with patch.dict(sys.modules, {"pythoncom": fake_pythoncom, "win32com": fake_win32com, "win32com.client": fake_win32_client}):
                ok, _ = OutlookService.create_mail_draft(
                    subject="Test Subj",
                    body="Hello",
                    to_recipients="a@x.com,\nb@x.com; A@x.com",
                    cc_recipients="c@x.com",
                    attachments=[str(att)],
                    preserve_signature=True,
                )
            self.assertTrue(ok)
            self.assertEqual(fake_mail.To, "a@x.com; b@x.com")
            self.assertEqual(fake_mail.CC, "c@x.com")
            fake_mail.Attachments.Add.assert_called_once_with(str(att.resolve()))
            fake_mail.Display.assert_called_once_with(False)
            self.assertEqual(fake_range.Text, "Hello\r\n\r\n")
            fake_pythoncom.CoUninitialize.assert_called_once()

    def test_create_mail_draft_rejects_missing_attachment(self):
        ok, msg = OutlookService.create_mail_draft("Subj", "Body", attachments=["/nonexistent/file.xlsx"])
        self.assertFalse(ok)
        self.assertIn("找不到附件檔案", msg)

    def test_create_mail_draft_htmlbody_fallback_preserves_signature(self):
        fake_inspector = MagicMock()
        type(fake_inspector).WordEditor = PropertyMock(side_effect=RuntimeError("WordEditor unavailable"))
        fake_mail = MagicMock()
        fake_mail.GetInspector = fake_inspector
        fake_mail.HTMLBody = "<html><body><div>--Signature</div></body></html>"
        fake_app = MagicMock()
        fake_app.CreateItem.return_value = fake_mail

        fake_pythoncom = SimpleNamespace(CoInitialize=MagicMock(), CoUninitialize=MagicMock())
        fake_win32_client = SimpleNamespace(
            GetActiveObject=MagicMock(return_value=fake_app),
            Dispatch=MagicMock(return_value=fake_app),
        )
        fake_win32com = SimpleNamespace(client=fake_win32_client)

        with patch.dict(sys.modules, {"pythoncom": fake_pythoncom, "win32com": fake_win32com, "win32com.client": fake_win32_client}):
            ok, _ = OutlookService.create_mail_draft(
                subject="HTML Fallback",
                body="Line 1\n<tag>",
                preserve_signature=True,
            )

        self.assertTrue(ok)
        self.assertIn("Line 1<br>&lt;tag&gt;<br><br></div><div>--Signature</div>", fake_mail.HTMLBody)
        self.assertLess(fake_mail.HTMLBody.index("Line 1"), fake_mail.HTMLBody.index("--Signature"))
        fake_pythoncom.CoUninitialize.assert_called_once()

    def test_create_mail_draft_does_not_uninitialize_if_coinitialize_fails(self):
        fake_pythoncom = SimpleNamespace(
            CoInitialize=MagicMock(side_effect=RuntimeError("RPC_E_CHANGED_MODE")),
            CoUninitialize=MagicMock(),
        )
        fake_win32_client = SimpleNamespace(
            GetActiveObject=MagicMock(),
            Dispatch=MagicMock(),
        )
        fake_win32com = SimpleNamespace(client=fake_win32_client)

        with patch.dict(sys.modules, {"pythoncom": fake_pythoncom, "win32com": fake_win32com, "win32com.client": fake_win32_client}):
            ok, msg = OutlookService.create_mail_draft("Subj", "Body")

        self.assertFalse(ok)
        self.assertIn("RPC_E_CHANGED_MODE", msg)
        fake_pythoncom.CoUninitialize.assert_not_called()


class TestPersistenceRollbackOnWriteFailure(unittest.TestCase):
    def test_settings_store_update_does_not_mutate_memory_on_write_failure(self):
        with TemporaryDirectory() as tmp:
            settings_path = Path(tmp) / "settings.json"
            store = SettingsStore(filepath=str(settings_path))
            self.assertTrue(store.update({"theme": "light", "keep": {"a": 1}})["success"])
            before = store.get()

            with patch("ce_mail._atomic_write_json", return_value=False):
                res = store.update({"theme": "dark", "keep": {"a": 2}, "extra": True})

            self.assertFalse(res["success"])
            self.assertEqual(res["data"], before)
            self.assertEqual(store.get(), before)

    def test_mail_data_manager_mutators_do_not_mutate_memory_on_write_failure(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            target = root / "mail_templates.json"
            dm = MailDataManager(filepath=str(target), legacy_path=str(root / "missing.json"))
            self.assertTrue(dm.set_preset_options(VENDOR_PRESET_KEY, ["V1", "V2"]))
            self.assertTrue(dm.set_vendor_contact("V1", "v1@x.com"))
            self.assertTrue(dm.set_preset_options("階段", ["EVT"]))
            added = dm.save_template(None, "Keep", "Sub", "Body")
            self.assertTrue(added["success"])
            existing_id = added["id"]
            before = dm.get_data()

            import_file = root / "import.json"
            import_file.write_text(
                json.dumps({"templates": [], "presets": {VENDOR_PRESET_KEY: ["X"]}, "contacts": {}}),
                encoding="utf-8",
            )

            with patch("ce_mail._atomic_write_json", return_value=False):
                self.assertFalse(dm.save_template(existing_id, "Changed", "S", "B")["success"])
                self.assertFalse(dm.save_template(None, "New", "S", "B")["success"])
                self.assertFalse(dm.delete_template(existing_id))
                self.assertIsNone(dm.duplicate_template(existing_id))
                self.assertFalse(dm.reorder_templates([existing_id]))
                self.assertFalse(dm.set_preset_options(VENDOR_PRESET_KEY, ["V1"]))
                self.assertFalse(dm.delete_preset("階段"))
                self.assertFalse(dm.set_vendor_contact("V3", "v3@x.com"))
                self.assertFalse(dm.delete_vendor_contact("V1"))
                self.assertFalse(dm.reorder_vendors(["V2", "V1"]))
                ok_imp, _ = dm.import_json(str(import_file))
                self.assertFalse(ok_imp)

            self.assertEqual(dm.get_data(), before)
