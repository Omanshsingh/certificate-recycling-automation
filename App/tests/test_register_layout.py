"""Original plant schemas, merged borders and hidden certificate settings."""
from contextlib import closing
from copy import copy
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace
import tempfile
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Side, Font, PatternFill
from openpyxl.utils.cell import get_column_letter

from certificate_core import cod_reservation_rows, read_batches
from client_intake import stage_new_client
from prepare_legacy_cod import prepare_legacy_register, restore_excel_history
from register_rows import ensure_material_capacity
from run_certificates import _reserved_sequences, run
from workbook_store import (WorkbookSession, _sheet_member, add_tracking_column, sort_register_by_inward_date,
                            stage_certificate_details)


class RegisterLayoutTests(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory()))

    def test_prepares_an_original_mis_into_one_date_ordered_worksheet(self):
        from datetime import date

        book = Workbook()
        completed = book.active
        completed.title = 'Completed COD'
        never = book.create_sheet('COD never to be shared')
        pending = book.create_sheet('Pending COD')
        headings = ['SN', 'Inward Date', 'Supplier Name', 'Location', 'Item',
                    'Weight (KG)', 'Form 6 No', 'Total Weight in KG', 'COD No', 'COD Date']
        for sheet in (completed, never, pending):
            sheet.append(headings)
        completed.append([1, date(2026, 4, 1), 'Archive Client', 'Mumbai', 'PC',
                          3, 'FORM-1', '=SUM(F2:F3)', '0250', date(2026, 4, 2)])
        completed.append([None, None, None, None, 'Monitor', 2])
        never.append([3, date(2026, 4, 2), 'Skipped Client', 'Mumbai', 'PC', 3])
        pending.append([2, date(2026, 4, 3), 'Pending Client', 'Mumbai', 'PC',
                        3, 'FORM-2', None, '2026040013'])
        source = self.root / 'Original.xlsx'
        book.save(source)
        book.close()
        original = source.read_bytes()
        prepared = prepare_legacy_register(source, self.root)
        self.assertEqual(source.read_bytes(), original)
        batches = read_batches(BytesIO(prepared))
        self.assertEqual([(row['case_id'], row['issued'], row['reference']) for row in batches],
                         [('2', 'N/A', ''), ('3', 'Ready', '2026040013')])
        self.assertEqual(batches.archived_starts, {2: '1'})
        self.assertEqual(batches.archived_rows, [2, 3])
        with closing(load_workbook(BytesIO(prepared))) as output:
            self.assertEqual(output.sheetnames, ['Plant 1'])
            self.assertEqual(output.active['C2'].value, 'Archive Client')
            self.assertEqual(output.active['R2'].value, 'Archived Completed')
            self.assertEqual(output.active['J2'].value, '=SUM(H2:H3)')
            self.assertTrue({'A2:A3', 'C2:C3'} <= {str(area) for area in output.active.merged_cells.ranges})
        with closing(load_workbook(source)) as blank_history:
            blank_history['Completed COD'].delete_rows(2, 2)
            empty = BytesIO()
            blank_history.save(empty)
        working_only = prepare_legacy_register(empty, self.root)
        restored = restore_excel_history(working_only, source)
        self.assertEqual(read_batches(BytesIO(restored)).archived_rows, [2, 3])
        with closing(load_workbook(BytesIO(restored))) as output:
            self.assertEqual(output.active['C2'].value, 'Archive Client')
            self.assertEqual(output.active['C5'].value, 'Pending Client')

    def test_plant_two_future_tab_with_an_archived_copy_and_misaligned_totals(self):
        book = Workbook()
        history = book.active
        history.title = "Completed COD"
        skipped = book.create_sheet("COD never to be shared")
        future = book.create_sheet("COD to be shared in future")
        for sheet in book:
            sheet.append(["SN", "Inward Date", "Supplier Name", "Location", "Item",
                          "Weight (KG)", "Form 6 No", "Total Weight in KG"])
        history.append([1, "01.04.2026", "Historic", "Mumbai", "PC", 4, "F1", "=SUM(F2:F3)"])
        history.append([None, None, None, None, "Cable", 2])
        skipped.append(["b", "02.04.2026", "Skipped", "Pune", "TV", 9, "F2", "=SUM(F2:F30)"])
        future.append([1, "03.04.2026", "New", "Pune", "PC", 3, "F2", 100])
        future.append([None, None, None, None, "Cable", 1])
        future.append([1, "01.04.2026", "Historic", "Mumbai", "PC", 4, "F1", "=SUM(F4:F5)"])
        future.append([None, None, None, None, "Cable", 2])
        future.append([3, "04.04.2026", "Incomplete", "Pune"])
        source = self.root / "Original.xlsx"
        book.save(source)
        book.close()
        original = source.read_bytes()
        prepared = prepare_legacy_register(source, self.root, "plant2")
        self.assertEqual(source.read_bytes(), original)
        batches = read_batches(BytesIO(prepared))
        self.assertEqual([row["case_id"] for row in batches], ["2", "3", "4"])
        self.assertEqual([row["issued"] for row in batches], ["N/A", "Alert", "Alert"])
        self.assertEqual(batches.archived_rows, [2, 3])
        with closing(load_workbook(BytesIO(prepared))) as output:
            self.assertEqual(output.sheetnames, ["Plant 2"])
            sheet = output.active
            self.assertEqual(sheet["J2"].value, "=SUM(H2:H3)")
            self.assertEqual(sheet["J4"].value, "=SUM(H4:H4)")
            self.assertIsNone(sheet["L4"].value)
            self.assertEqual(sheet["J5"].value, "=SUM(H5:H6)")
            self.assertIsNone(sheet["M5"].value)
            self.assertEqual(sheet["A2"].value, "1")
            for col in 'ABCDIJKLMNOR':
                self.assertIn(f'{col}2:{col}3', sheet.merged_cells)
                self.assertIn(f'{col}5:{col}6', sheet.merged_cells)
            for col in 'ABCDEFGHIJKLMNOPQR':
                self.assertEqual(sheet[col+'2']._style, sheet[col+'5']._style)
                self.assertEqual(sheet[col+'3']._style, sheet[col+'6']._style)
            self.assertIsNone(sheet["J7"].value)
            self.assertTrue({"A5:A6", "C5:C6"} <= {str(area) for area in sheet.merged_cells.ranges})
        register = self.root / "Plant 2.xlsx"
        register.write_bytes(prepared)
        report = {}
        run(["", register], self.root, check_only=True, read_only_preflight=True,
            progress=None, report_sink=report)
        inactive, pending, incomplete = report["rows"]
        self.assertEqual(inactive["outcome"], "not_applicable")
        self.assertFalse(inactive.get("system_alert") or inactive["warnings"] or inactive["reminder_due"])
        self.assertTrue(pending["issuance_blocked"])
        self.assertEqual(incomplete["outcome"], "needs_review")

    def test_single_sheet_mis_keeps_archived_rows_out_of_the_queue(self):
        from datetime import date

        book = Workbook()
        sheet = book.active
        sheet.append(['SN', 'Inward Date', 'Supplier Name', 'Location', 'Item', 'Weight (KG)',
                      'Form 6 No', 'Reference Number', 'COD No', 'COD Date',
                      'Certificate Issued', 'Total Weight in KG'])
        sheet.append([1, date(2026, 4, 1), 'Archived Company', 'Mumbai', 'PC', 3,
                      'FORM-1', 'REF-1', '0240', None, 'Archived Completed'])
        sheet.append([None, None, None, None, 'PC accessories', 1])
        sheet['L2'] = '=SUM(F2:F3)'
        sheet.append([7, date(2026, 4, 4), 'Pending Company', 'Mumbai', 'PC', 4,
                      'FORM-7', 'REF-7', None, None, 'Ready'])
        sheet['L4'] = '=SUM(F4:F4)'
        sheet.append([8, date(2026, 4, 3), 'Skipped Company', 'Mumbai', 'PC', 5,
                      None, None, None, None, 'N/A'])
        stream = BytesIO()
        book.save(stream)
        book.close()
        parsed = read_batches(stream)
        self.assertEqual([(row['case_id'], row['issued']) for row in parsed], [('7', 'Ready'), ('8', 'N/A')])
        self.assertEqual(parsed.archived_rows, [2, 3])
        reservations = list(cod_reservation_rows(parsed, 'plant1'))
        self.assertEqual(_reserved_sequences(reservations, {}, self.root / 'Certificates', inventory={'entries': []}),
                         set())
        self.assertEqual(parsed.row_issues, [])
        path = self.root / 'Only plant.xlsx'
        path.write_bytes(stream.getvalue())
        report = {}
        run([path, ''], self.root, as_of=date(2026, 5, 1), check_only=True,
            read_only_preflight=True, progress=None, report_sink=report)
        self.assertTrue(report['scan_complete'])
        self.assertEqual(report['observed_sources'], ['plant1'])
        self.assertEqual([row['sn'] for row in report['rows']], ['7', '8'])
        ordered = sort_register_by_inward_date(stream.getvalue())
        with closing(load_workbook(BytesIO(ordered))) as reopened:
            self.assertEqual(reopened.active['A2'].value, 1)
            self.assertEqual(reopened.active['A4'].value, 8)
            self.assertEqual(reopened.active['L2'].value, '=SUM(F2:F3)')
            self.assertEqual(reopened.active['L5'].value, '=SUM(F5:F5)')
            self.assertEqual(reopened.active['E3'].value, 'PC accessories')

    def test_refresh_restarts_each_consolidated_plant_at_one_and_preserves_archive(self):
        from workflow_support import save_json
        from issuance_safety import latest_issuance
        paths = [self.root / f'Plant {i}.xlsx' for i in (1, 2)]
        save_json(self.root / 'settings.local.json', {'workbook_paths':list(map(str, paths))})
        save_json(self.root / 'Data/Issuance History/old.json',
                  dict(version=1, id='old', source_kind='workbook', source_path=str(self.root / 'Old.xlsx'),
                       plant='plant1', key='1', cod='0088', state='complete'))
        for plant, path in enumerate(paths, 1):
            with closing(Workbook()) as book:
                sheet = book.active
                sheet.append(['SN', 'Inward Date', 'Supplier Name', 'Location', 'Item', 'Weight (KG)',
                              'Form 6 No', 'Reference Number', 'Certificate Issued'])
                sheet.append([236 if plant == 1 else None, '01.04.2026', 'Archived', 'Pune', 'PC', 3,
                              None, None, 'Archived Completed'])
                sheet.append([236, '04.04.2026', 'Later', 'Pune', 'PC', 3,
                              f'F-{plant}', 'REF', 'Ready'])
                sheet.append([None, None, None, None, 'Cable', 2])
                sheet.append([237 if plant == 1 else 'MIS-138', '03.04.2026', 'Earlier', 'Pune', 'PC', 2,
                              None, None, 'N/A'])
                book.save(path)
        for _ in range(2):
            report = {}
            run(paths, self.root, check_only=True, progress=None, report_sink=report)
            self.assertTrue(report['scan_complete'])
            self.assertFalse(any(r.get('record_identity_conflict') for r in report['rows']))
            self.assertEqual([(r['plant'],r['sn'],r['supplier']) for r in report['rows']],
                [(plant, sn, supplier) for plant in ('plant1','plant2')
                 for sn, supplier in [('2','Earlier'),('3','Later')]])
            for path in paths:
                with closing(load_workbook(path)) as book:
                    sheet = book.active
                    self.assertEqual([sheet[f'A{i}'].value for i in range(2, 6)], ['1', '2', '3', None])
                    self.assertNotIn('Source SN', [cell.value for cell in sheet[1]])
                    self.assertNotIn('Legacy COD Source', [cell.value for cell in sheet[1]])
                    self.assertEqual(sheet['E5'].value, 'Cable')
        self.assertIsNone(latest_issuance(self.root, 'workbook', 'plant1', '1'))

    def test_archive_only_then_first_working_inward(self):
        from plant_workbook_template import plant_workbook_bytes
        from inward_serials import resequence_added_inward
        from workflow_support import save_json
        path = self.root / 'Plant 1.xlsx'
        save_json(self.root / 'settings.local.json', {'workbook_paths': [str(path), '']})
        with closing(load_workbook(BytesIO(plant_workbook_bytes('plant1')))) as book:
            sheet = book.active
            for row in (2, 4):
                sheet[f'A{row}'] = 'MIS-138'
                sheet[f'C{row}'] = 'Archive'
                sheet[f'E{row}'] = 'Laptop'
                sheet[f'R{row}'] = 'Archived Completed'
            sheet['E3'] = 'Tablet'
            book.save(path)
        run([path, ''], self.root, check_only=True, progress=None)
        data = path.read_bytes()
        rows = read_batches(path)
        self.assertFalse(rows)
        self.assertEqual(rows.archived_starts, {2: '1', 4: '2'})
        def add(data, supplier, day):
            staged, added = stage_new_client(SimpleNamespace(data=data), {
                'supplier': supplier, 'location': 'Pune', 'inward_date': f'2026-09-{day:02}',
                'items': [{'item': 'Laptop', 'weight': 2}, {'item': 'Cable', 'weight': 1}]})
            return resequence_added_inward(staged, added, data, root=self.root, plant='plant1', request_id=None)[0]
        updated = add(add(data, 'Later', 8), 'Earlier', 4)
        rows = read_batches(BytesIO(updated))
        self.assertEqual(rows.archived_starts, {2: '1', 4: '2'})
        self.assertEqual([(r['case_id'], r['supplier']) for r in rows], [('3', 'Earlier'), ('4', 'Later')])
        with closing(load_workbook(BytesIO(updated))) as book:
            for col in 'ABCDIJKLMNOR':
                for first in (2, 5, 7):
                    self.assertIn(f'{col}{first}:{col}{first+1}', book.active.merged_cells)
            for col in 'PQ':
                for first in (2, 5, 7):
                    upper, lower = (book.active[f'{col}{row}'] for row in (first, first + 1))
                    self.assertIsNone(upper.border.bottom.style)
                    self.assertIsNone(lower.border.top.style)
                    for cell in (upper, lower):
                        self.assertEqual(cell.fill.patternType, 'solid')
                        self.assertEqual(cell.fill.fgColor.rgb, 'FFFFFFFF')

    def test_legacy_mis_refresh_leaves_original_historical_sheets_untouched(self):
        from datetime import date

        book = Workbook()
        pending = book.active
        pending.title = 'Pending COD'
        completed = book.create_sheet('Completed COD')
        never = book.create_sheet('COD never to be shared')
        headings = ['SN', 'Inward Date', 'Supplier Name', 'Location', 'Item', 'Weight (KG)',
                    'Form 6 No', 'Reference Number', 'Comments', 'Transporter/Vehicle Details',
                    'Docket No./Vehicle No', 'Weight Slip/Scale Weight', 'COD No', 'COD Date']
        for sheet in (completed, never, pending):
            sheet.append(headings)
        completed.append([1, date(2026, 4, 1), 'Completed Company', 'Mumbai', 'PC', '=SUM(A2)',
                          'FORM-1', 'REF-1', None, None, None, None, '0240', date(2026, 4, 2)])
        never.append([2, date(2026, 4, 2), 'Skipped Company', 'Mumbai', 'PC', 3])
        pending.cell(1, 15, 'Certificate Issued')
        pending.append([7, date(2026, 4, 3), 'Pending Company', 'Mumbai', 'PC', 3, 'FORM-7', 'REF-7'])
        pending.append([2, date(2026, 4, 2), 'Skipped Company', 'Mumbai', 'PC', 3] + [None] * 8 + ['N/A'])
        path = self.root / 'Legacy.xlsx'
        book.save(path)
        book.close()
        original = path.read_bytes()
        with WorkbookSession(path, self.root / 'backups') as session:
            session.ensure_alert_formatting('Pending COD', as_of=date(2026, 5, 1),
                                            root=self.root, plant='plant1')
        parsed = read_batches(path)
        self.assertEqual([(row['case_id'], row['issued']) for row in parsed], [('7', 'Ready'), ('2', 'N/A')])
        reservations = list(cod_reservation_rows(parsed, 'plant1'))
        self.assertEqual(_reserved_sequences(reservations, {}, self.root / 'Certificates', inventory={'entries': []}),
                         set())
        with WorkbookSession(path, self.root / 'backups') as session:
            edited, verified = stage_certificate_details(
                session, dict(parsed[0], reference='REF-UPDATED', cod_date=date(2026, 5, 1)))
        self.assertEqual(verified['reference'], 'REF-UPDATED')
        self.assertEqual(verified['cod_date'], date(2026, 5, 1))
        expanded = ensure_material_capacity(edited, '7', 2)
        self.assertEqual(read_batches(BytesIO(expanded))[1]['source_row'], 4)
        with ZipFile(BytesIO(original)) as before, ZipFile(BytesIO(expanded)) as after:
            for title in ('Completed COD', 'COD never to be shared'):
                self.assertEqual(before.read(_sheet_member(before, title)), after.read(_sheet_member(after, title)))

    def source(self, plant):
        path = self.root / f'Plant {plant}.xlsx'
        w = Workbook(); s = w.active; s.title = 'Sheet1'
        headers = ['SN','Inward Date','Supplier Name','Location','Item','Quantity in Pcs']
        if plant == 2:
            headers += ['Per Pcs Weight in (KG)']
        headers += ['Weight (KG)','Form 6 No','Total Weight in KG','Comments']
        if plant == 1:
            headers += ['Reference No.']
        headers += ['COD No','COD Date']
        s.append(headers)
        for cell in s[1]:
            cell.font = Font(name='Calibri',size=11,bold=True)
            cell.fill = PatternFill('solid',fgColor='4BC8D6')
        for r in (2,3):
            for c in range(1,len(headers)+1):
                cell = s.cell(r,c)
                cell.font = Font(name='Calibri',size=11)
                cell.border = Border(left=Side(style='medium'),right=Side(style='medium'),bottom=Side(style='medium'))
        s['A2']='1';s['B2']='01.10.2026';s['C2']='Existing';s['D2']='Pune';s['E2']='Laptop';s['E3']='CPU';s['F2']=2;s['F3']=1
        weight = 7 if plant == 1 else 8
        s.cell(2,weight,10);s.cell(3,weight,6);s.cell(2,weight+1,'FORM-OLD')
        s.cell(2,weight+2,16)
        for col in [1,2,3,4,*range(weight+1,len(headers)+1)]:
            s.merge_cells(start_row=2,end_row=3,start_column=col,end_column=col)
        # Only the lower merge edge is saved. Loading synthesizes the anchor's
        # combined border and a new style ID, the old corruption trigger.
        s['A2'].border = Border(top=Side(style='medium'),left=Side(style='medium'),right=Side(style='medium'))
        s['A3'].border = Border(bottom=Side(style='medium'))
        s.row_dimensions[2].height=25;s.row_dimensions[3].height=25
        w.save(path);w.close()
        return path, headers

    def test_each_plant_adds_only_status_and_keeps_formulas_and_complete_borders(self):
        for plant in (1,2):
            with self.subTest(plant=plant):
                path, headers = self.source(plant)
                before = path.read_bytes()
                updated,batch=stage_new_client(SimpleNamespace(data=before),{
                    'supplier':'New client','location':'Mumbai','inward_date':'2026-10-01',
                    'form6':'FORM-NEW','reference':'REF-NEW','items':[
                        {'item':'Monitor','quantity':2,'per_piece_weight':3},
                        {'item':'Printer','quantity':1,'per_piece_weight':8}]})
                w=load_workbook(BytesIO(updated));s=w.active
                final_headers = [c.value for c in s[1]]
                for heading in headers:
                    self.assertIn(heading, final_headers)
                self.assertEqual(final_headers[-3:], ['COD No', 'COD Date', 'Certificate Issued'])
                for heading in ('Comments', 'Transporter/Vehicle Details',
                                'Docket No./Vehicle No', 'Weight Slip/Weight Scale'):
                    self.assertIn(heading, final_headers)
                self.assertEqual(batch['total_weight'],14);self.assertEqual(batch['issued'],'Ready')
                self.assertEqual(batch['reference'],'REF-NEW')
                self.assertEqual(s['B4'].number_format,'dd/mm/yy')
                self.assertEqual(s['C4'].font.name,'Calibri');self.assertFalse(s['C4'].font.bold)
                self.assertIn('A4:A5',{str(a) for a in s.merged_cells.ranges})
                self.assertEqual(s['E5'].border.bottom.style,'medium')
                if plant==2:self.assertEqual(s['H4'].value,'=F4*G4')
                else:
                    per_column = next(cell.column for cell in s[1]
                                      if cell.value == 'Per Pcs Weight in (KG)')
                    weight_column = next(cell.column for cell in s[1]
                                         if cell.value == 'Weight (KG)')
                    self.assertEqual(s.cell(4, weight_column).value,
                                     f'=F4*{get_column_letter(per_column)}4')
                    self.assertEqual(s.cell(4, per_column).value, 3)
                w.close()
                with ZipFile(BytesIO(updated)) as z:
                    styles=ET.fromstring(z.read('xl/styles.xml')); ns={'x':styles.tag.split('}')[0][1:]}
                    count=len(styles.find('x:cellXfs',ns))
                    sheet=ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
                    self.assertTrue(all(int(c.get('s','0'))<count for c in sheet.findall('.//x:c',ns)))
                self.assertEqual(path.read_bytes(),before)

    def test_certificate_corrections_round_trip_without_extra_visible_columns(self):
        path,headers=self.source(2)
        with WorkbookSession(path,self.root/'backups') as session:
            updated,batch=stage_certificate_details(session,{'case_id':'1','certificate_type':'siemens',
                'certificate_fields':{'model_serial':'SERIAL-01'},'reference':'REF-01','certificate_weight':20})
            session._persist(updated)
        self.assertEqual(batch['certificate_type'],'siemens')
        self.assertEqual(batch['reference'],'REF-01');self.assertEqual(batch['display_weight'],20)
        w=load_workbook(path);final_headers=[c.value for c in w.active[1]]
        self.assertTrue(all(header in final_headers for header in headers))
        self.assertEqual(final_headers[-3:],['COD No','COD Date','Certificate Issued']);w.close()
        self.assertEqual(read_batches(path)[0]['certificate_fields'],{'model_serial':'SERIAL-01'})

    def test_tracking_setup_is_idempotent_and_reuses_the_trailing_empty_column(self):
        path,headers=self.source(1)
        w=load_workbook(path);w.active.cell(1,len(headers)+1).font=Font(name='Calibri');w.save(path);w.close()
        updated=add_tracking_column(path.read_bytes())
        self.assertEqual(add_tracking_column(updated),updated)
        w=load_workbook(BytesIO(updated));final_headers=[c.value for c in w.active[1]]
        self.assertEqual(final_headers[-3:],['COD No','COD Date','Certificate Issued'])
        self.assertTrue(all(label in final_headers for label in
                            ('Comments','Transporter/Vehicle Details','Docket No./Vehicle No','Weight Slip/Weight Scale')))
        self.assertEqual(w.active.max_column, max(cell.column for cell in w.active[1] if cell.value));w.close()

    def test_real_quantity_labels_are_supported_without_extracting_arbitrary_text(self):
        from certificate_core import number
        from excel_values import quantity_number
        self.assertEqual(quantity_number('1 Lot',number),1)
        self.assertEqual(quantity_number('12 pcs',number),12)
        self.assertIsNone(quantity_number('2 broken entries',number))
        self.assertIsNone(quantity_number('1 kg',number))

    def test_empty_formatted_template_starts_at_row_two_without_old_blank_merges(self):
        path,headers=self.source(2)
        w=load_workbook(path);s=w.active
        for row in s.iter_rows(min_row=2):
            for cell in row:
                if cell.__class__.__name__ != 'MergedCell':cell.value=None
        w.save(path);w.close()
        updated,batch=stage_new_client(SimpleNamespace(data=path.read_bytes()),{
            'supplier':'First client','location':'Pune','inward_date':'2026-10-13','form6':'F01',
            'items':[{'item':'Laptop','quantity':2,'per_piece_weight':3},
                     {'item':'CPU','quantity':1,'per_piece_weight':8}]})
        self.assertEqual(batch['source_row'],2);self.assertEqual(batch['case_id'],'1')
        w=load_workbook(BytesIO(updated));s=w.active
        self.assertEqual(s.max_row,3);self.assertEqual(len(read_batches(BytesIO(updated))),1)
        self.assertEqual(s['J2'].value,'=SUM(H2:H3)');self.assertEqual(s['H2'].value,'=F2*G2')
        self.assertIn('A2:A3',{str(a) for a in s.merged_cells.ranges});w.close()

    def test_metadata_keeps_office_package_root_namespaces_and_unicode_values(self):
        from workbook_metadata import write_details,read_details,detail_key
        path,_=self.source(2)
        updated=write_details(path.read_bytes(),'Sheet1','1',{'reference':'REF & \u0915','certificate_fields':{'note':'a < b'}})
        self.assertEqual(read_details(BytesIO(updated))[detail_key('Sheet1','1')]['reference'],'REF & \u0915')
        with ZipFile(BytesIO(updated)) as z:
            for name,tag in [('[Content_Types].xml','Types'),('_rels/.rels','Relationships'),('docProps/custom.xml','Properties')]:
                payload=z.read(name)
                self.assertIn(('<'+tag+' xmlns=').encode(),payload)
                ET.fromstring(payload)

    def test_metadata_survives_excel_custom_property_limit_for_many_clients(self):
        from workbook_metadata import write_details,read_details,detail_key,PROPERTY_V2
        from io import BytesIO
        from zipfile import ZipFile
        path,_=self.source(2)
        updated=path.read_bytes()
        expected={}
        for index in range(1,11):
            details={'reference':f'REF-{index:02d}',
                     'certificate_fields':{'note':'client field ' + ('x'*500)}}
            expected[detail_key('Sheet1',str(index))]=details
            updated=write_details(updated,'Sheet1',str(index),details)
        self.assertEqual(read_details(BytesIO(updated)),expected)
        with ZipFile(BytesIO(updated)) as archive:
            props=ET.fromstring(archive.read('docProps/custom.xml'))
            chunks=[p for p in props if p.get('name','').startswith(PROPERTY_V2)]
            self.assertGreater(len(chunks),len(expected))
            self.assertTrue(all(len(next(iter(prop)).text or '')<=180 for prop in chunks))


if __name__=='__main__':
    unittest.main()
