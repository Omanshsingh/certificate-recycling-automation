"""Workbook refreshes must retire app locks and respect owner protection."""
from datetime import date
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import load_workbook
from certificate_core import read_batches
from client_intake import stage_new_client
from register_protection import _SALT64, _HASH, _SPINS, remove_issued_inward_protection
from tests.test_certificate_workflow import make_workbook
from workbook_store import WorkbookSession


class RegisterProtectionTests(unittest.TestCase):
    def setUp(self):
        self.folder = Path(self.enterContext(TemporaryDirectory()))
        self.path = self.folder / 'Plant 1.xlsx'
        make_workbook(self.path, [{'sn': '1', 'status': 'Ready'}, {'sn': '2', 'status': 'Ready'}])

    def assert_unlocked(self, data):
        book = load_workbook(BytesIO(data))
        try:
            self.assertFalse(book.active.protection.sheet)
        finally:
            book.close()

    def test_issuance_and_subsequent_edits_do_not_lock_register(self):
        with WorkbookSession(self.path, self.folder / 'Backups') as session:
            batch = read_batches(BytesIO(session.data))[0]
            session.commit(batch, '0001', date(2026, 11, 6))
            self.assert_unlocked(session.data)
            batch = read_batches(BytesIO(session.data))[0]
            session.set_issued_status('1', batch['source_sheet'], batch['source_row'], '0001', 'Generated', 'Completed')
            updated, _ = stage_new_client(session, {'supplier': 'New intake'})
            session._persist(updated)
            self.assert_unlocked(session.data)
            self.assertEqual([row['issued'] for row in read_batches(BytesIO(session.data))][:2], ['Completed', 'Ready'])

    def test_refresh_removes_only_legacy_app_protection(self):
        book = load_workbook(self.path)
        protection = book.active.protection
        protection.sheet = True
        protection.algorithmName = 'SHA-512'
        protection.saltValue = _SALT64
        protection.hashValue = _HASH
        protection.spinCount = _SPINS
        book.save(self.path)
        book.close()
        with WorkbookSession(self.path, self.folder / 'Backups') as session:
            session.ensure_alert_formatting('Inward Register')
            self.assert_unlocked(session.data)
        book = load_workbook(self.path)
        book.active.protection.set_password('workbook-owner')
        book.active.protection.hashValue = None
        book.save(self.path)
        book.close()
        before = self.path.read_bytes()
        self.assertEqual(remove_issued_inward_protection(before), before)

    def test_external_issuance_does_not_lock_register(self):
        make_workbook(self.path, [{'sn': '1', 'status': 'Generated Externally', 'cod': '0001'}])
        with WorkbookSession(self.path, self.folder / 'Backups') as session:
            session.ensure_alert_formatting('Inward Register')
            self.assert_unlocked(session.data)
