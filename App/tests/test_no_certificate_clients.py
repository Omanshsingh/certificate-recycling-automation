
"""Regression checks for the reviewed N/A client list and name suggestions."""
from contextlib import closing
from pathlib import Path
import unittest

from openpyxl import load_workbook

from certificate_core import read_batches, supplier_is_always_not_applicable, checked_recycling_status
from workbook_store import WorkbookSession
from tests.test_certificate_workflow import AutomationTestBase, AS_OF, make_workbook
import web_app


NAMES = ("Salesforce", "Service Now", "Bluestar", "Flextronics (Logitech)", "Jacobs", "Mac Station", "Pro Connect",
         "Shree Nakoda", "Snowflake", "STT Data Centre", "TJX", "TJX, NBC Fashion",
         "Reverse E - Commerce Pvt. Ltd. (Book My Junk)")


class NoCertificateClientsTests(AutomationTestBase):
    def test_both_plants_default_to_na_and_keep_issued_records(self):
        for path in self.paths:
            make_workbook(path, [dict(sn=str(i + 1), supplier=name, status='Alert' if i % 2 else 'Ready')
                                 for i, name in enumerate(NAMES)] + [
                dict(sn='92', supplier='Bluestar', status='Completed', cod='0099'),
                dict(sn='93', supplier='Bluestar Services', status='Ready'),
            ])
            with WorkbookSession(path, self.base / 'Data' / 'Workbook Backups') as session:
                session.ensure_alert_formatting('Inward Register', as_of=AS_OF)
            with closing(load_workbook(path)) as book:
                from certificate_core import register_header
                col = register_header(book.active)[1]['issued'] + 1
                self.assertEqual([book.active.cell(r, col).value for r in range(2, 2 + len(NAMES))], ['N/A'] * len(NAMES))
                self.assertEqual(book.active.cell(2 + len(NAMES), col).value, 'Completed')
            batches = read_batches(path)
            self.assertEqual(checked_recycling_status(batches[-2], AS_OF), 'completed')
        for name in NAMES:
            self.assertTrue(supplier_is_always_not_applicable(name.swapcase()))
        for name in ('Salesforce Services', 'Service Now India', 'Bluestar Services', 'Flextronics'):
            self.assertFalse(supplier_is_always_not_applicable(name))

    def test_suggestions_include_archive_and_only_connected_registers(self):
        make_workbook(self.plant1, [dict(sn='1', supplier='Archived Example', status='Archived Completed'),
                                    dict(sn='2', supplier='Current Example', status='Ready')])
        make_workbook(self.plant2, [dict(sn='1', supplier='Other Plant', status='Ready')])
        self.assertEqual(web_app.connected_client_names([self.plant1, None]), ['Archived Example', 'Current Example'])
        self.assertIn('Other Plant', web_app.connected_client_names(self.paths))
        make_workbook(self.plant1, [dict(sn='1', supplier='Updated Example', status='Ready')])
        self.assertEqual(web_app.connected_client_names([self.plant1]), ['Updated Example'])

