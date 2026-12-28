"""Real certificates, disposable Excel files and interrupted cancellation writes."""
from pathlib import Path
import shutil
import unittest
from unittest.mock import patch

import web_app
from certificate_cancellation import cancel_certificate
from certificate_core import batch_content, read_batches
from certificate_drafts import generate_draft, read_register, manual_rows, complete_draft
from certificate_inventory import scan_inventory
from destruction_certificate import request_for_inward
from issuance_safety import audit_records, latest_issuance, recover_issuances
from run_certificates import _reserved_sequences
from tests import test_destruction_certificate as fixtures
from workflow_support import load_settings, run_lock
from workspace_review import workspace_revision
from workbook_store import WorkbookSession


class CancellationTests(unittest.TestCase):
    def setUp(self):
        fixtures.DestructionTests.setUp(self)
        fixtures.write_register(self.paths[0], case_id='CLIENT1')
        shutil.copytree(Path(__file__).resolve().parents[1] / 'templates', self.root / 'App' / 'templates')
        for name, value in [
            ('ROOT', self.root),
            ('RESULTS_PATH', self.root / 'Data' / 'Reports' / 'Latest Results.json'),
            ('BACKUP_DIR', self.root / 'backups'),
            ('WORKSPACE_STATE_CACHE', None),
        ]:
            self.enterContext(patch.object(web_app, name, value))

    def issue(self, hdd=False, plant='plant1', sn='CLIENT1'):
        if hdd:
            key = request_for_inward(self.root, plant, sn)
            details = next(r['details'] for r in read_register(self.root)['records'] if r['id'] == key)
            details.update(certificate_fields=fixtures.DestructionTests.details(self)['certificate_fields'])
            result = generate_draft(
                self.root,
                plant,
                details,
                key,
                as_of=fixtures.AS_OF,
                confirmed=True,
                expected_revision=workspace_revision(self.root),
            )
            self.assertEqual(result['created'], 1)
            return self.selection('manual', key, plant)
        report = {}
        created, _, _ = web_app.run(
            self.paths,
            self.root,
            as_of=fixtures.AS_OF,
            selected=(plant, sn),
            progress=None,
            report_sink=report,
        )
        self.assertEqual(created, 1, [r['detail'] for r in report['rows']])
        return self.selection('workbook', sn, plant)

    def selection(self, source, key, plant='plant1'):
        receipt = latest_issuance(self.root, source, plant, key)
        return dict(
            source_kind=source,
            plant=plant,
            cod=receipt['cod'],
            certificate_type=receipt['after'].get('certificate_type', 'standard'),
            **{'record_id' if source == 'manual' else 'sn': key},
        )

    def review(self, choice):
        body = dict(choice, expected_revision=workspace_revision(self.root))
        result = cancel_certificate(self.root, body)
        self.assertTrue(result['requires_confirmation'])
        return dict(body, confirmed=True, review_token=result['review_token'])

    def cancel(self, choice):
        result = cancel_certificate(self.root, self.review(choice))
        self.assertTrue(result['cancelled'])
        self.assertIsNone(
            latest_issuance(
                self.root, choice['source_kind'], choice['plant'], choice.get('sn') or choice.get('record_id')
            )
        )
        receipt = next(
            r for r in audit_records(self.root) if r['cod'] == choice['cod'] and r.get('cancelled_archive')
        )
        self.assertEqual(receipt['state'], 'cancelled')
        self.assertTrue((self.root / receipt['cancelled_archive']).is_file())
        self.assertFalse((self.root / receipt['pdf_path']).exists())
        self.assertIn(
            int(choice['cod']), _reserved_sequences([], load_settings(self.root), self.root / 'Certificates')
        )

    def batch(self):
        return read_batches(self.paths[0])[0]

    def custom_review(self, choice, *, release=True, keep_pdf=False, keep_backup=False):
        body = dict(choice, expected_revision=workspace_revision(self.root))
        review = cancel_certificate(self.root, body)
        key = ''.join(str(int(value)) for value in [release, keep_pdf, keep_backup])
        return dict(body, confirmed=True, review_token=review['option_tokens'][key],
                    release_unshared_cod=release, keep_pdf=keep_pdf, keep_backup=keep_backup)

    def test_accidental_certificate_can_release_cod_without_extra_copies(self):
        recycling = self.issue()
        reviewed = self.custom_review(recycling)
        original = audit_records(self.root)[-1]
        backups = set((self.root / 'Data' / 'Workbook Backups').glob('*.xlsx'))
        result = cancel_certificate(self.root, reviewed)
        self.assertTrue(result['cancelled'])
        self.assertFalse((self.root / original['pdf_path']).exists())
        self.assertFalse(list((self.root / 'Data/Archive/Cancelled Certificates').rglob('*.pdf')))
        self.assertEqual(backups, set((self.root / 'Data' / 'Workbook Backups').glob('*.xlsx')))
        event = audit_records(self.root)[-1]
        self.assertTrue(event['cod_released'])
        self.assertIsNone(event['cancelled_archive'])
        self.assertNotIn(int(recycling['cod']), _reserved_sequences([], load_settings(self.root), self.root/'Certificates'))
        web_app.refresh(force=True)
        web_app.update_inward_status(dict(recycling, action='undo_na', expected_revision=workspace_revision(self.root)))
        self.assertEqual(self.issue()['cod'], recycling['cod'])
        self.assertIn(int(recycling['cod']), _reserved_sequences([], load_settings(self.root), self.root/'Certificates'))

    def test_release_with_archive_keeps_hdd_and_ignores_only_verified_cancelled_pdf(self):
        recycling, hdd = self.issue(), self.issue(True)
        cancel_certificate(self.root, self.custom_review(recycling, keep_pdf=True))
        self.assertEqual(self.batch()['hdd_cod_no'], hdd['cod'])
        archived = next(r for r in audit_records(self.root) if r.get('cancelled_archive'))
        path = self.root / archived['cancelled_archive']
        self.assertTrue(path.is_file())
        def reserved():
            return _reserved_sequences([], load_settings(self.root), self.root/'Certificates')
        self.assertNotIn(int(recycling['cod']), reserved())
        self.assertIn(int(hdd['cod']), reserved())
        shutil.copyfile(path, self.root / archived['pdf_path'])
        self.assertIn(int(recycling['cod']), reserved())

    def test_no_archive_still_reserves_cod_and_survives_backup_restore(self):
        from backup_service import create_backup, restore_backup
        recycling, hdd = self.issue(), self.issue(True)
        backup_dir = self.root / 'Data' / 'Custom Register Backups'
        previous = set(backup_dir.glob('*.json'))
        cancel_certificate(self.root, self.custom_review(hdd, release=False))
        self.assertEqual(set(backup_dir.glob('*.json')), previous)
        self.assertFalse(list((self.root / 'Data/Certificate Cancellations').rglob('register-before.bin')))
        backup = create_backup(self.root)
        restore_backup(self.root, backup['backup_id'], confirmed=True)
        self.assertEqual(self.batch()['cod_no'], recycling['cod'])
        self.assertFalse(self.batch()['hdd_cod_no'])
        self.assertIn(int(hdd['cod']), _reserved_sequences([], load_settings(self.root), self.root/'Certificates'))
        self.assertTrue(any(r.get('cancellation_event') for r in audit_records(self.root)))

    def test_released_hdd_is_reusable_without_affecting_recycling(self):
        recycling, hdd = self.issue(), self.issue(True)
        cancel_certificate(self.root, self.custom_review(hdd))
        self.assertEqual(self.batch()['cod_no'], recycling['cod'])
        self.assertFalse(self.batch()['hdd_cod_no'])
        self.assertNotIn(int(hdd['cod']), _reserved_sequences([], load_settings(self.root), self.root/'Certificates'))
        self.assertTrue((self.root / latest_issuance(self.root,'workbook','plant1','CLIENT1')['pdf_path']).exists())

    def test_interrupted_no_archive_cancellation_finishes_after_file_removal(self):
        from workflow_support import save_json
        recycling = self.issue()
        request = self.custom_review(recycling)
        def interrupted(path, data):
            if data.get('state') == 'complete':
                raise KeyboardInterrupt()
            save_json(path, data)
        with patch('certificate_cancellation.save_json', side_effect=interrupted), self.assertRaises(KeyboardInterrupt):
            cancel_certificate(self.root, request)
        with run_lock(self.root):
            self.assertTrue(recover_issuances(self.root))
            self.assertFalse(recover_issuances(self.root))
        self.assertEqual(self.batch()['excel_status'], 'N/A')
        self.assertFalse(list((self.root / 'Data/Archive/Cancelled Certificates').rglob('*.pdf')))
        self.assertTrue(audit_records(self.root)[-1]['cod_released'])

    def test_http_cancel_accepts_one_review_and_returns_fresh_status_and_number(self):
        from contextlib import closing
        from http.client import HTTPConnection
        from http.server import ThreadingHTTPServer
        import threading
        import json
        recycling = self.issue()
        body = dict(recycling, expected_revision=workspace_revision(self.root))
        with ThreadingHTTPServer(('127.0.0.1', 0), web_app.Handler) as server:
            thread = threading.Thread(target=server.serve_forever, args=(.02,), daemon=True)
            thread.start()
            def send(payload):
                with closing(HTTPConnection('127.0.0.1', server.server_port, timeout=30)) as connection:
                    connection.request('POST', '/api/certificates/cancel', json.dumps(payload),
                                       {'Content-Type':'application/json'})
                    response = connection.getresponse()
                    data = json.loads(response.read())
                    self.assertEqual(response.status, 200, data.get('error'))
                    return data
            try:
                review = send(body)
                self.assertEqual(len(review['option_tokens']), 8)
                result = send(dict(body, confirmed=True, review_token=review['option_tokens']['100'],
                                   keep_pdf=False, keep_backup=False, release_unshared_cod=True))
                self.assertTrue(result['cancelled'])
                self.assertTrue(result['state']['scan_complete'])
                row = next(row for row in result['state']['rows'] if row.get('sn') == 'CLIENT1')
                self.assertEqual(row['certificate_status'], 'na')
                self.assertEqual(result['state']['numbering']['next_cod'], recycling['cod'])
                self.assertFalse(row.get('certificate_no'))
            finally:
                server.shutdown()
                thread.join(3)

    def test_released_number_survives_restore_of_the_same_cancelled_state(self):
        from backup_service import create_backup, restore_backup
        recycling = self.issue()
        cancel_certificate(self.root, self.custom_review(recycling))
        scan_inventory(self.root, persist=True)
        backup = create_backup(self.root)
        restore_backup(self.root, backup['backup_id'], confirmed=True)
        self.assertNotIn(int(recycling['cod']), _reserved_sequences([], load_settings(self.root), self.root/'Certificates'))

    def test_choice_tampering_and_invalid_flags_do_not_cancel(self):
        recycling = self.issue()
        request = self.custom_review(recycling, release=False)
        self.assertTrue(cancel_certificate(self.root, dict(request, release_unshared_cod=True))['requires_confirmation'])
        with self.assertRaises(ValueError):
            cancel_certificate(self.root, dict(request, keep_pdf='false'))
        self.assertEqual(self.batch()['cod_no'], recycling['cod'])

    def test_no_backup_still_rolls_back_if_excel_write_fails(self):
        self.issue()
        hdd = self.issue(True)
        before = read_register(self.root)
        request = self.custom_review(hdd)
        with patch.object(WorkbookSession, '_persist', side_effect=OSError), self.assertRaises(OSError):
            cancel_certificate(self.root, request)
        self.assertEqual(read_register(self.root), before)
        self.assertEqual(self.batch()['hdd_cod_no'], hdd['cod'])
        self.assertTrue((self.root / audit_records(self.root)[-1]['pdf_path']).is_file())

    def test_cancel_hdd_preserves_completed_recycling_then_cancel_recycling(self):
        recycling, hdd = self.issue(), self.issue(True)
        web_app.refresh(force=True)
        web_app.complete_workbook_record(dict(recycling, expected_revision=workspace_revision(self.root)))
        before = self.batch()
        self.assertEqual(before['_recycling_status'], 'Completed')
        receipt = latest_issuance(self.root, 'workbook', 'plant1', 'CLIENT1')
        pdf = self.root / receipt['pdf_path']
        old = pdf.read_bytes()
        other = self.paths[1].read_bytes()
        self.cancel(hdd)
        self.assertEqual(other, self.paths[1].read_bytes())
        for i in range(2):
            state = web_app.refresh(force=True)
            current = self.batch()
            self.assertEqual((current['cod_no'], current['cod_date']), (before['cod_no'], before['cod_date']))
            self.assertEqual((current['hdd_cod_no'], current['excel_status']), ('', 'Completed'))
            self.assertEqual(batch_content(current), batch_content(before))
            self.assertEqual(manual_rows(self.root)[0]['certificate_status'], 'na')
            self.assertEqual(pdf.read_bytes(), old)
            self.assertEqual(web_app.target_row(state, ('plant1', 'CLIENT1'))['certificate_status'], 'completed')
        self.cancel(recycling)
        self.assertEqual(self.batch()['excel_status'], 'N/A')

    def test_cancel_recycling_preserves_hdd_then_cancel_hdd(self):
        recycling, hdd = self.issue(), self.issue(True)
        before = self.batch()
        record = read_register(self.root)['records'][0]
        pdf = self.root / 'Certificates' / record['pdf_relative_path']
        old = pdf.read_bytes()
        self.cancel(recycling)
        for i in range(2):
            state = web_app.refresh(force=True)
            current = self.batch()
            self.assertEqual(
                (current['cod_no'], current['cod_date'], current['_recycling_status']), ('', None, 'N/A')
            )
            self.assertEqual(
                (current['hdd_cod_no'], current['hdd_cod_date']), (before['hdd_cod_no'], before['hdd_cod_date'])
            )
            self.assertEqual(read_register(self.root)['records'][0], record)
            self.assertEqual(pdf.read_bytes(), old)
            self.assertEqual(web_app.target_row(state, ('plant1', 'CLIENT1'))['certificate_status'], 'na')
            self.assertEqual(manual_rows(self.root)[0]['certificate_status'], 'generated')
        self.cancel(hdd)
        self.assertEqual(self.batch()['excel_status'], 'N/A')

    def test_completed_hdd_survives_recycling_cancellation_on_its_existing_line(self):
        recycling, hdd = self.issue(), self.issue(True)
        complete_draft(self.root, hdd['record_id'], expected_revision=workspace_revision(self.root))
        self.cancel(recycling)
        self.assertEqual(self.batch()['excel_status'], 'Completed')
        web_app.refresh(force=True)
        self.assertEqual(manual_rows(self.root)[0]['certificate_status'], 'completed')
        self.assertEqual(self.batch()['hdd_cod_no'], hdd['cod'])
        self.assertFalse(self.batch().get('hdd_on_main_row'))
        self.cancel(hdd)
        self.assertEqual(self.batch()['excel_status'], 'N/A')
        self.assertFalse(self.batch()['hdd_cod_no'])

    def test_hdd_only_cancellation_clears_the_main_line(self):
        fixtures.write_register(self.paths[0], case_id='CLIENT1', status='N/A')
        hdd = self.issue(True)
        self.assertTrue(self.batch().get('hdd_on_main_row'))
        self.cancel(hdd)
        web_app.refresh(force=True)
        batch = self.batch()
        self.assertEqual(
            (batch['cod_no'], batch['cod_date'], batch['hdd_cod_no'], batch['excel_status']),
            ('', None, '', 'N/A'),
        )

    def test_hdd_cancellation_preserves_multi_material_recycling(self):
        fixtures.write_register(self.paths[0], case_id='CLIENT1', continuation=True)
        recycling, hdd = self.issue(), self.issue(True)
        before = self.batch()
        self.assertEqual(len(before['items']), 2)
        self.cancel(hdd)
        state = web_app.rebuild_history_state()
        after = self.batch()
        self.assertEqual(batch_content(after), batch_content(before))
        self.assertEqual(after['cod_no'], recycling['cod'])
        self.assertEqual(after['_recycling_status'], 'Generated')
        self.assertEqual(web_app.target_row(state, ('plant1', 'CLIENT1'))['certificate_status'], 'generated')
        self.assertEqual(
            next(r for r in state['rows'] if r.get('record_id') == hdd['record_id'])['certificate_status'], 'na'
        )
        web_app.update_inward_status(dict(hdd, action='undo_na', expected_revision=workspace_revision(self.root)))
        self.assertNotEqual(self.issue(True)['cod'], hdd['cod'])
        self.assertEqual(self.batch()['cod_no'], recycling['cod'])

    def test_cancel_reissue_then_undo_na_gets_fresh_cod(self):
        recycling = self.issue()
        source = self.batch()
        details = web_app.editor_details(source)
        details['location'] = 'Another site'
        result = web_app.create_certificate(
            dict(
                plant='plant1',
                source_sn='CLIENT1',
                source_plant='plant1',
                source_kind='workbook',
                details=details,
                edit_scope='update_excel',
                confirmed=True,
                confirmed_excel=True,
                expected_revision=workspace_revision(self.root),
            )
        )
        self.assertEqual(result['created'], 1)
        self.cancel(recycling)
        self.assertEqual([r['state'] for r in audit_records(self.root)], ['cancelled', 'cancelled'])
        web_app.refresh(force=True)
        web_app.update_inward_status(
            dict(recycling, action='undo_na', expected_revision=workspace_revision(self.root))
        )
        # An explicit COD cannot bypass the reservation if the inventory was rebuilt.
        (self.root / 'Data' / 'Certificate Inventory.json').unlink(missing_ok=True)
        created, _, _ = web_app.run(
            self.paths,
            self.root,
            as_of=fixtures.AS_OF,
            selected=('plant1', 'CLIENT1'),
            custom_cod=recycling['cod'],
            progress=None,
            report_sink={},
        )
        self.assertEqual(created, 0)
        self.assertNotEqual(self.issue()['cod'], recycling['cod'])

    def test_local_cancellation_keeps_other_register_records(self):
        details = fixtures.DestructionTests.details(self)
        details.update(case_id='Local', inward_date='2026-10-01')
        for i in range(2):
            result = generate_draft(
                self.root,
                None,
                dict(details, case_id=str(i)),
                as_of=fixtures.AS_OF,
                confirmed=True,
                expected_revision=workspace_revision(self.root),
            )
            self.assertEqual(result['created'], 1)
        other = read_register(self.root)['records'][0]
        before = [p.read_bytes() for p in self.paths]
        self.cancel(self.selection('manual', result['record_id'], None))
        self.assertEqual(other, read_register(self.root)['records'][0])
        self.assertEqual(manual_rows(self.root)[1]['certificate_status'], 'na')
        self.assertEqual(before, [p.read_bytes() for p in self.paths])

    def test_interruption_after_commit_finishes_once(self):
        recycling, hdd = self.issue(), self.issue(True)
        reviewed = self.review(hdd)
        persist = WorkbookSession._persist

        def interrupted(session, data, **kwargs):
            persist(session, data, **kwargs)
            raise KeyboardInterrupt()

        with patch.object(WorkbookSession, '_persist', interrupted), self.assertRaises(KeyboardInterrupt):
            cancel_certificate(self.root, reviewed)
        with run_lock(self.root):
            self.assertTrue(recover_issuances(self.root))
            self.assertFalse(recover_issuances(self.root))
        self.assertEqual(self.batch()['cod_no'], recycling['cod'])
        self.assertEqual(manual_rows(self.root)[0]['certificate_status'], 'na')
        self.assertEqual(sum(e['present'] for e in scan_inventory(self.root)['entries']), 1)
        with self.assertRaises(ValueError):
            cancel_certificate(self.root, reviewed)

    def test_rollback_and_recovery(self):
        self.issue()
        hdd = self.issue(True)
        before = [p.read_bytes() for p in self.paths]
        record = read_register(self.root)
        for error in (OSError, KeyboardInterrupt):
            reviewed = self.review(hdd)
            with patch.object(WorkbookSession, '_persist', side_effect=error), self.assertRaises(error):
                cancel_certificate(self.root, reviewed)
            with run_lock(self.root):
                recover_issuances(self.root)
            self.assertEqual(record, read_register(self.root))
            self.assertEqual(before, [p.read_bytes() for p in self.paths])
            self.assertEqual(manual_rows(self.root)[0]['certificate_status'], 'generated')
        self.cancel(hdd)

    def test_stale_confirmation_and_wrong_sibling_fail_closed(self):
        recycling, hdd = self.issue(), self.issue(True)
        reviewed = self.review(hdd)
        self.assertTrue(cancel_certificate(self.root, dict(reviewed, **recycling))['requires_confirmation'])
        pdf = self.root / audit_records(self.root)[-1]['pdf_path']
        pdf.write_bytes(b'changed')
        with self.assertRaises(ValueError):
            cancel_certificate(self.root, reviewed)
        self.assertEqual(self.batch()['hdd_cod_no'], hdd['cod'])
        self.assertEqual(self.batch()['cod_no'], recycling['cod'])

    def test_backup_restore_before_and_after_cancellation(self):
        from backup_service import create_backup, restore_backup

        recycling, hdd = self.issue(), self.issue(True)
        before = create_backup(self.root)
        self.cancel(hdd)
        after = create_backup(self.root)
        restore_backup(self.root, before['backup_id'], confirmed=True)
        self.assertEqual(self.batch()['hdd_cod_no'], hdd['cod'])
        self.assertEqual([r['state'] for r in audit_records(self.root)], ['complete', 'complete'])
        restore_backup(self.root, after['backup_id'], confirmed=True)
        self.assertEqual(self.batch()['cod_no'], recycling['cod'])
        self.assertFalse(self.batch()['hdd_cod_no'])
        self.assertEqual(manual_rows(self.root)[0]['certificate_status'], 'na')
        archive = next(r['cancelled_archive'] for r in audit_records(self.root) if r.get('cancelled_archive'))
        self.assertTrue((self.root / archive).is_file())

    def test_history_in_connected_workbook_mode(self):
        from workflow_support import save_json

        recycling, hdd = self.issue(), self.issue(True)
        settings = load_settings(self.root)
        settings['workbook_only'] = True
        save_json(self.root / 'settings.local.json', settings)
        self.cancel(recycling)
        web_app.refresh(force=True)
        web_app.startup_state_snapshot()
        synced = web_app.check_workbook_changes()['state']
        linked = next(row for row in synced['rows'] if row.get('record_id') == hdd['record_id'])
        self.assertEqual(linked['certificate_status'], 'generated')
        self.assertTrue(linked['cancel_verified'])
        self.cancel(hdd)
        web_app.refresh(force=True)
        activity = web_app.recent_certificate_activity(self.paths)
        self.assertEqual([r['cod'] for r in activity], [recycling['cod'], hdd['cod']])
        self.assertEqual(web_app.recent_certificate_activity([None, self.paths[1]]), [])

    def test_same_serial_across_consolidated_plants_keeps_other_plant_and_archives(self):
        from contextlib import closing
        from datetime import date
        from io import BytesIO
        from openpyxl import load_workbook
        from plant_workbook_template import plant_workbook_bytes

        for i, path in enumerate(self.paths, 1):
            with closing(load_workbook(BytesIO(plant_workbook_bytes(f'plant{i}')))) as book:
                sheet = book.active
                for col, value in {
                    'A': '1',
                    'B': date(2026, 4, 1),
                    'C': 'Old client',
                    'D': 'Pune',
                    'E': 'Monitor',
                    'H': 3,
                    'P': f'010{i}',
                    'Q': date(2026, 4, 2),
                    'R': 'Archived Completed',
                }.items():
                    sheet[f'{col}2'] = value
                sheet.append(
                    [
                        '2',
                        date(2026, 9, 1),
                        'Shared client',
                        'Pune',
                        'Servers',
                        2,
                        5,
                        10,
                        f'FORM-{i}',
                        '=SUM(H3:H4)',
                        f'REF-{i}',
                        None,
                        None,
                        None,
                        None,
                        None,
                        None,
                        'Ready',
                    ]
                )
                sheet.append([None, None, None, None, 'Cables', 1, 1, 1])
                book.save(path)

        web_app.refresh(force=True)
        first = self.issue(plant='plant1', sn='2')
        second = self.issue(plant='plant2', sn='2')
        hdd = self.issue(True, plant='plant2', sn='2')
        untouched = self.paths[0].read_bytes()
        self.cancel(second)
        self.assertEqual(read_batches(self.paths[1])[0]['hdd_cod_no'], hdd['cod'])
        self.assertEqual(self.batch()['cod_no'], first['cod'])
        self.assertEqual(self.paths[0].read_bytes(), untouched)
        self.cancel(hdd)
        self.assertEqual(self.paths[0].read_bytes(), untouched)
        web_app.refresh(force=True)
        with closing(load_workbook(self.paths[1])) as book:
            sheet = book.active
            self.assertEqual(sheet['R2'].value, 'Archived Completed')
            self.assertEqual(sheet['P2'].value, '0102')
            self.assertEqual(sheet['R3'].value, 'N/A')
            for cell in ('P3', 'Q3', 'P4', 'Q4'):
                self.assertIsNone(sheet[cell].value)
            for group in ('A3:A4', 'C3:C4'):
                self.assertIn(group, sheet.merged_cells)
