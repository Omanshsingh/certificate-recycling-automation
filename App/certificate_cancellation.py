"""Cancel one issuance with explicit retention choices and crash recovery."""
from contextlib import ExitStack, closing
from datetime import datetime, timezone
from io import BytesIO
from itertools import product
import getpass
import json
import os
from pathlib import Path
import re
import uuid
from zipfile import ZipFile

from certificate_core import (
    aggregate_inward_status,
    batch_content,
    parse_date,
    read_batches,
    select_register,
    status_value,
    text,
)
from certificate_drafts import (
    current_record_pdf,
    linked_hdd_statuses_by_inward,
    read_register,
    register_path,
    write_register,
)
from certificate_inventory import identity, safe_certificate_path, scan_inventory
from excel_values import excel_date
from hdd_workbook import linked_hdd_matches_workbook, records_linked_to_workbook
from issuance_safety import (
    audit_records,
    current_pdf_is_healthy,
    digest_bytes,
    file_digest,
    recover_issuances,
    _replace_snapshot,
    _write_bytes,
)
from register_protection import externally_protected
from register_reader import load_workbook
from workbook_metadata import write_details
from workbook_store import WorkbookSession, _check_batch_merge, _set_cell, _sheet_member
from workflow_support import load_settings, run_lock, save_json, workbook_slots, workbook_for_plant
from workspace_review import require_revision, reviewed_operation, review_token

ENDPOINT = '/api/certificates/cancel'
ISSUED = {'generated', 'generated_manual', 'completed'}
DEFAULT_OPTIONS = {'release_unshared_cod': False, 'keep_pdf': True, 'keep_backup': True}


def _options(body):
    options = {k: body.get(k, v) for k, v in DEFAULT_OPTIONS.items()}
    if any(type(value) is not bool for value in options.values()):
        raise ValueError('Choose the COD and backup options again.')
    return options


def _selection(root, body):
    local = body.get('source_kind') == 'manual'
    plant = body.get('plant')
    key = body.get('record_id' if local else 'sn')
    if (
        body.get('source_kind') not in {'manual', 'workbook'}
        or not isinstance(key, str)
        or not key.strip()
        or plant not in ('plant1', 'plant2', None)
        or (not local and not plant)
    ):
        raise ValueError('Select the certificate in Companies again.')
    slots = workbook_slots(load_settings(root)['workbook_paths'])
    history = audit_records(root)
    receipts = [
        r
        for r in history
        if r.get('state') == 'complete'
        and r.get('id')
        and r.get('source_path')
        and r.get('source_kind') == body['source_kind']
        and r.get('plant') == plant
        and (
            str(r['key']) == key
            if local
            else text(r['key']).casefold() == key.strip().casefold()
            and Path(r['source_path']).resolve() == workbook_for_plant(slots, plant)
        )
    ]
    if not receipts or receipts[-1].get('external_upload'):
        raise ValueError('Only certificates created in this app with a verified issue record can be cancelled.')
    receipt = receipts[-1]
    cod = receipt['cod']
    kind = receipt['after'].get('certificate_type') or 'standard'
    if (
        not cod
        or body.get('cod') != cod
        or body.get('certificate_type') != kind
        or any(identity(r['cod']) != identity(cod) for r in receipts)
    ):
        raise ValueError('The certificate number or type changed. Review the current certificate again.')
    ids = [r['id'] for r in receipts]
    if any(
        r.get('state') == 'complete'
        and r.get('id') not in ids
        and (identity(r.get('cod')) == identity(cod) or r.get('pdf_path') == receipt['pdf_path'])
        for r in history
    ):
        raise ValueError('Another certificate shares this COD or PDF. Check its ownership before cancelling.')
    relative = receipt['pdf_path'].replace('\\', '/')
    if not relative.startswith('Certificates/'):
        raise ValueError('The issued PDF location could not be confirmed.')
    pdf = safe_certificate_path(root, relative[len('Certificates/') :], expected_sha=receipt['pdf_sha256'])
    if not current_pdf_is_healthy(pdf, receipt['pdf_sha256']):
        raise ValueError(
            'The original PDF is missing or has changed. Check Saved certificates before cancelling.'
        )
    return dict(
        receipt_id=receipt['id'],
        receipt_ids=ids,
        cod=cod,
        plant=plant,
        key=key,
        source_kind=body['source_kind'],
        certificate_type=kind,
        supplier=receipt['after'].get('supplier'),
        pdf_path=pdf.relative_to(root).as_posix(),
        pdf_sha256=receipt['pdf_sha256'],
        source_path=receipt['source_path'],
        certificate_date=receipt['certificate_date'],
    )


def _inward(data, sn):
    matches = [b for b in read_batches(BytesIO(data)) if text(b['case_id']).casefold() == text(sn).casefold()]
    if len(matches) != 1 or matches[0].get('duplicate_serial_number') or matches[0].get('hdd_tracking_displaced'):
        raise ValueError('The inward or its HDD tracking line could not be identified uniquely.')
    return matches[0]


def _stage_workbook(root, data, batch, choice, records):
    """Only touch this certificate's two cells and the shared status."""
    hdd = choice['source_kind'] == 'manual'
    recycling = batch['_recycling_status'] if hdd else 'N/A'
    if not hdd and (
        status_value(batch['_recycling_status']) not in ISSUED
        or batch.get('external_pdf')
        or batch.get('hdd_on_main_row')
    ):
        raise ValueError('The selected inward no longer has an app certificate to cancel.')
    if hdd and batch.get('recycling_completed'):
        recycling = 'Completed'
    if hdd and identity(batch['cod_no']) == identity(choice['cod']):
        raise ValueError('Recycling and HDD cannot share a COD. Check this inward in Excel.')
    if not hdd and identity(batch['hdd_cod_no']) == identity(choice['cod']):
        raise ValueError('The HDD number conflicts with the selected certificate.')
    plant, sn = choice['plant'], batch['case_id']
    remaining = [r for r in records if not hdd or r['id'] != choice['key']]
    linked = records_linked_to_workbook(remaining, plant, [batch])
    if (
        not hdd
        and batch['hdd_cod_no']
        and not any(identity(r['details'].get('cod_no')) == identity(batch['hdd_cod_no']) for r in linked)
    ):
        raise ValueError('The linked HDD record could not be verified. Check its number before cancelling.')
    statuses = linked_hdd_statuses_by_inward(root, linked).get((plant, text(sn).casefold()), [])
    target = aggregate_inward_status(recycling, statuses)
    first = batch['source_row']
    row = first + int(hdd and not batch.get('hdd_on_main_row'))
    expected_date = parse_date(choice['certificate_date'])
    prefix = 'hdd_' if hdd else ''
    if (
        text(batch[prefix + 'cod_no']) != choice['cod']
        or not expected_date
        or parse_date(batch[prefix + 'cod_date']) != expected_date
    ):
        raise ValueError('The selected COD or date no longer matches Excel.')
    with closing(load_workbook(BytesIO(data), data_only=False)) as book:
        sheet, _, cols = select_register(book)
        if externally_protected(sheet) or not {'cod_no', 'cod_date', 'issued'} <= cols.keys():
            raise ValueError('The certificate tracking cells must be writable.')
        number = sheet.cell(row, cols['cod_no'] + 1)
        issued_date = sheet.cell(row, cols['cod_date'] + 1)
        status = sheet.cell(first, cols['issued'] + 1)
        for cell in (number, issued_date, status):
            _check_batch_merge(sheet, cell, first, cols)
            if cell.data_type == 'f' or cell.hyperlink:
                raise ValueError(f'{cell.coordinate} contains a formula or link. Check Excel before cancelling.')
        if (
            identity(number.value) != identity(choice['cod'])
            or excel_date(issued_date.value, book.epoch, parse_date) != expected_date
            or (row != first and text(sheet.cell(row, cols['sn'] + 1).value))
        ):
            raise ValueError('The tracking cells no longer match this certificate.')
        output = BytesIO()
        with ZipFile(BytesIO(data)) as source, ZipFile(output, 'w') as dest:
            member = _sheet_member(source, sheet.title)
            xml = source.read(member).decode('utf-8')
            for cell in (number, issued_date):
                xml = _set_cell(xml, cell.coordinate, '', 'blank')
            xml = _set_cell(xml, status.coordinate, target, 'inlineStr')
            dest.comment = source.comment
            for info in source.infolist():
                dest.writestr(info, xml.encode('utf-8') if info.filename == member else source.read(info))
    metadata = dict(_recycling_status=recycling, _aggregate_status=target, _recycling_completed=False)
    if hdd:
        metadata.update(_hdd_cod_no='', _hdd_cod_date='', _hdd_primary=False)
    else:
        metadata.update(_pdf_recovery_pending=False, _external_pdf=None)
    updated = write_details(output.getvalue(), batch['source_sheet'], sn, metadata)
    check = _inward(updated, sn)
    other = '' if hdd else 'hdd_'
    if (
        check[prefix + 'cod_no']
        or check[prefix + 'cod_date']
        or check['excel_status'] != target
        or status_value(check['_recycling_status']) != status_value(recycling)
        or any(check[other + k] != batch[other + k] for k in ('cod_no', 'cod_date'))
        or batch_content(check) != batch_content(batch)
    ):
        raise ValueError('The updated inward could not be verified. No changes were saved.')
    return updated


def _resolve(root, path, journal, session=None):
    """An atomic Excel replacement (or standalone register save) is the commit point."""
    identifier = path.stem
    if journal.get('id') != identifier or not re.fullmatch('[0-9a-f]{32}', identifier):
        raise ValueError('Invalid cancellation record. Recovery copies have been retained.')
    sheet = journal.get('workbook')
    register = register_path(root)
    if sheet:
        configured = workbook_slots(load_settings(root)['workbook_paths'])
        if journal.get('plant') not in ('plant1', 'plant2') or Path(sheet) != workbook_for_plant(
            configured, journal['plant']
        ):
            raise ValueError('Reconnect the original workbook to finish the interrupted cancellation.')
        actual = digest_bytes(session.data) if session and session.context else file_digest(sheet)
    else:
        actual = file_digest(register)
    if actual not in (journal['before'], journal['after']):
        raise ValueError('The register changed during cancellation. Recovery copies have been retained.')
    committed = actual == journal['after']
    original = (root / journal['pdf_path']).resolve()
    archive = root / 'Data' / 'Archive' / 'Cancelled Certificates' / identifier / original.name
    if (
        not original.is_relative_to(root / 'Certificates')
        or original.suffix.lower() != '.pdf'
        or archive.resolve() != archive
    ):
        raise ValueError('Invalid cancellation PDF path.')
    wanted, other = (archive, original) if committed else (original, archive)
    digest = journal['pdf_sha256']
    # A crash may occur between the requested removal and the final journal write.
    discard = committed and journal.get('keep_pdf') is False
    discarded = discard and not archive.exists() and not original.exists()
    if not discarded and file_digest(wanted) != digest:
        if wanted.exists() or file_digest(other) != digest:
            raise ValueError('The PDF changed during cancellation. Both locations have been preserved.')
        wanted.parent.mkdir(parents=True, exist_ok=True)
        os.rename(other, wanted)
    if other.exists():
        raise ValueError('A second PDF appeared during cancellation. Check both copies before continuing.')
    if sheet and journal.get('register_before'):
        current = file_digest(register)
        if not committed and current == journal['register_after']:
            _replace_snapshot(
                path.parent / identifier / 'register-before.bin',
                register,
                register.with_name('.' + identifier + '.restore'),
                journal['register_before'],
            )
        elif current != journal['register_after' if committed else 'register_before']:
            raise ValueError('The local register changed during cancellation. Its recovery copy was preserved.')
    if discard and not discarded:
        if file_digest(archive) != digest:
            raise ValueError('The staged PDF changed. It was kept for review.')
        archive.unlink()
    if discard:
        journal['archive'] = None
    journal.update(
        state='complete' if committed else 'rolled_back', completed_at=datetime.now(timezone.utc).isoformat()
    )
    save_json(path, journal)
    if journal.get('keep_backup') is False and journal.get('register_before'):
        # Only the snapshot created for this transaction can be discarded.
        snapshot = path.parent / identifier / 'register-before.bin'
        try:
            if snapshot.resolve() == snapshot and file_digest(snapshot) == journal['register_before']:
                snapshot.unlink()
        except OSError:
            pass  # Cleanup must never make a completed cancellation look unsuccessful.
    return committed


def recover_cancellations(root):
    messages = []
    for path in (root / 'Data' / 'Certificate Cancellations').glob('*.json'):
        journal = json.loads(path.read_text(encoding='utf-8'))
        if journal['state'] == 'prepared':
            committed = _resolve(root, path, journal)
            messages.append(
                ('Finished' if committed else 'Reversed') + ' interrupted cancellation of COD ' + journal['cod']
            )
    return messages


def _commit(root, choice, revision, options):
    register = read_register(root)
    records = register['records']
    local = choice['source_kind'] == 'manual'
    plant, sn = choice['plant'], choice['key']
    pdf = root / choice['pdf_path']
    cod = choice['cod']
    inventory = scan_inventory(root, force=True)
    for entry in inventory['entries']:
        if not entry['present'] or entry['path'].casefold() == choice['pdf_path'].casefold():
            continue
        if entry.get('sha256') == choice['pdf_sha256'] or any(
            identity(v) == identity(cod) for v in entry.get('current_cods', [])
        ):
            raise ValueError('Another saved PDF has this COD or content. Review both copies before cancelling.')
    before_register = after_register = None
    if local:
        record = next((r for r in records if r['id'] == choice['key']), None)
        if (
            not record
            or record['plant'] != plant
            or status_value(record['status']) not in ISSUED
            or current_record_pdf(root, record) != pdf
        ):
            raise ValueError('The selected certificate is no longer current.')
        details = record['details']
        if (
            details.get('cod_no') != cod
            or parse_date(details.get('cod_date')) != parse_date(choice['certificate_date'])
            or details.get('certificate_type') != choice['certificate_type']
        ):
            raise ValueError('The local certificate details changed. Review them again.')
        link = details.get('destruction_source') or {}
        sn = link.get('case_id') if not link.get('record_id') and not record.get('detached_inward') else None
        if sn and (link.get('plant') != plant or choice['certificate_type'] != 'destruction'):
            raise ValueError('Check the linked HDD inward before cancelling.')
        before_register = register_path(root).read_bytes()
    with ExitStack() as stack:
        session = None
        updated = None
        overrides = {}
        if sn:
            if plant not in ('plant1', 'plant2'):
                raise ValueError('The linked plant is missing.')
            sheet = workbook_for_plant(workbook_slots(load_settings(root)['workbook_paths']), plant)
            if sheet != Path(choice['source_path']).resolve():
                raise ValueError('The certificate belongs to a different workbook.')
            session = stack.enter_context(WorkbookSession(sheet, root / 'Data' / 'Workbook Backups'))
            overrides[str(sheet)] = session.data
            batch = _inward(session.data, sn)
            if local and not linked_hdd_matches_workbook(batch, details):
                raise ValueError('The linked inward changed. Check the HDD number in Excel.')
            updated = _stage_workbook(root, session.data, batch, choice, records)
        if local:
            details.update(cod_no='', cod_date='')
            record.update(status='na', updated_at=datetime.now().isoformat(), warnings=[])
            for field in ('pdf_filename', 'pdf_relative_path', 'pdf_recovery_pending', 'status_before_na'):
                record.pop(field, None)
            after_register = json.dumps(register, indent=2, ensure_ascii=False, default=str).encode('utf-8')
        require_revision(root, revision, overrides)
        identifier = uuid.uuid4().hex
        path = root / 'Data' / 'Certificate Cancellations' / (identifier + '.json')
        archive = root / 'Data' / 'Archive' / 'Cancelled Certificates' / identifier / pdf.name
        if archive.resolve() != archive or path.resolve() != path or file_digest(pdf) != choice['pdf_sha256']:
            raise ValueError('The certificate or archive path changed. Review the PDF again.')
        archive.parent.mkdir(parents=True, exist_ok=False)
        journal = dict(
            choice,
            **options,
            version=2,
            id=identifier,
            state='prepared',
            operator=getpass.getuser(),
            started_at=datetime.now(timezone.utc).isoformat(),
            archive=archive.relative_to(root).as_posix(),
            workbook=str(session.path) if session else None,
            before=digest_bytes(session.data if session else before_register),
            after=digest_bytes(updated if session else after_register),
        )
        if local:
            _write_bytes(path.parent / identifier / 'register-before.bin', before_register)
            journal.update(
                register_before=digest_bytes(before_register), register_after=digest_bytes(after_register)
            )
        save_json(path, journal)
        try:
            os.rename(pdf, archive)
            if file_digest(archive) != choice['pdf_sha256']:
                raise ValueError('The PDF changed during cancellation.')
            if local:
                if file_digest(register_path(root)) != journal['register_before']:
                    raise ValueError('The local certificate register changed during cancellation.')
                write_register(root, register, keep_backup=options['keep_backup'])
                if file_digest(register_path(root)) != journal['register_after']:
                    raise ValueError('The updated local register could not be verified.')
            if session:
                session._persist(updated, exact=True, keep_backup=options['keep_backup'])
        except Exception:
            if not _resolve(root, path, journal, session):
                raise
        else:
            _resolve(root, path, journal, session)
        return {'cancelled': True, 'cod': cod, 'status': 'N/A', **options}


def cancel_certificate(root, body):
    root = Path(root).resolve()

    options = _options(body)

    def review_or_save(request):
        if request['review_only']:
            return {'requires_confirmation': True, 'assignments': [_selection(root, request)]}
        with run_lock(root):
            recover_issuances(root)
            require_revision(root, request['expected_revision'])
            choice = _selection(root, request)
            if request['reviewed_assignments'] != [choice]:
                raise ValueError('The selected certificate changed. Review it again.')
            return _commit(root, choice, request['expected_revision'], options)

    result = reviewed_operation(root, ENDPOINT, body, review_or_save)
    if result.get('requires_confirmation') and not body.get('confirmed'):
        # Bind each possible choice to the exact reviewed receipt and revision.
        # This lets the operator choose in one dialog without a second review.
        tokens = {}
        for flags in product((False, True), repeat=len(DEFAULT_OPTIONS)):
            variant = dict(body, **dict(zip(DEFAULT_OPTIONS, flags)))
            key = ''.join('1' if flag else '0' for flag in flags)
            tokens[key] = review_token(ENDPOINT, variant, result['workspace_revision'], [], result['assignments'])
        result['option_tokens'] = tokens
    return result
