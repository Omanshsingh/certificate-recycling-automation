"""Prepare a new one-sheet plant register from a three-tab legacy COD MIS."""
from argparse import ArgumentParser
from copy import copy
from contextlib import closing
from io import BytesIO
import os
from pathlib import Path
import re
from tempfile import NamedTemporaryFile

from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.styles import PatternFill
from openpyxl.utils.cell import column_index_from_string, get_column_letter

from app_paths import DATA_ROOT
from certificate_core import batch_content, checked_recycling_status, norm, parse_date, read_batches, register_header, select_register, text
from inward_serials import reserved_workbook_serials
from certificate_drafts import read_register
from plant_workbook_template import HEADERS, WIDTHS, plant_workbook_bytes
from register_reader import load_workbook
from register_rows import shift_register_rows
from workbook_metadata import read_details
from workbook_store import repair_register_borders


TABS = ("Completed COD", "COD never to be shared", "Pending COD")
FUTURE_TAB = "COD to be shared in future"
REGISTER_FIELDS = (
    "sn", "inward_date", "supplier", "location", "item", "quantity", "per_piece_weight",
    "weight", "form6", "total_weight", "reference", "source_sn", "legacy_cod_source", "comments",
    "transporter_details", "docket_vehicle_no", "weight_slip_scale", "cod_no", "cod_date", "issued",
)
OUTPUT_COLUMNS = {key: index for index, key in enumerate(REGISTER_FIELDS, 1)}
CELL = re.compile(r"(\$?)([A-Z]{1,3})(\$?)([1-9][0-9]*)", re.I)
LEGACY_REFERENCE = re.compile(r"20[0-9]{2}(?:0[1-9]|1[0-2])[0-9]{4}")


def _mapped_formula(value, row_map, column_map):
    def map_reference(match):
        column_dollar, letters, row_dollar, row = match.groups()
        return (column_dollar + get_column_letter(column_map[column_index_from_string(letters)])
                + row_dollar + str(row_map[int(row)]))

    parts = []
    for token in Tokenizer(value).items:
        part = token.value
        if token.type == "FUNC" and token.subtype == "OPEN" and part.upper() not in {"SUM(", "ROUND("}:
            raise ValueError("A legacy formula uses a function other than SUM or ROUND.")
        if token.type == "OPERAND" and token.subtype == "RANGE":
            refs = part.split(":")
            if len(refs) > 2 or any(not CELL.fullmatch(ref) for ref in refs):
                raise ValueError("A legacy formula refers to another sheet, name, or unsupported range.")
            matches = [CELL.fullmatch(ref) for ref in refs]
            if len(matches) == 2:
                start, end = (column_index_from_string(match[2]) for match in matches)
                columns = [column_map[col] for col in range(start, end + 1)]
                if not columns or columns != list(range(columns[0], columns[-1] + 1)):
                    raise ValueError("A legacy formula spans columns that have to move separately.")
            part = ":".join(map_reference(match) for match in matches)
        parts.append(part)
    return "=" + "".join(parts)


def _identity(cell):
    value = cell.value
    if isinstance(value, (int, float)) and not isinstance(value, bool) and int(value) == value:
        digits = str(int(value))
        return digits.zfill(len(cell.number_format)) if re.fullmatch("0+", cell.number_format) else digits
    return text(value)


def _source_blocks(sheet):
    header = register_header(sheet)
    if header is None or not {"sn", "inward_date", "supplier", "item"}.issubset(header[1]):
        raise ValueError(f'Check the register headings on "{sheet.title}".')
    first, cols = header
    cols = {key: index + 1 for key, index in cols.items() if key in OUTPUT_COLUMNS}
    for cell in sheet[first]:
        if norm(cell.value) in {"totalweight", "totalweightkg", "totalweightinkg"}:
            cols["total_weight"] = cell.column
    column_map = {col: OUTPUT_COLUMNS[key] for key, col in cols.items()}
    starts = [row for row in range(first + 1, sheet.max_row + 1) if text(sheet.cell(row, cols["sn"]).value)]
    final = max((cell.row for row in sheet.iter_rows(min_row=first + 1)
                 for cell in row if cell.value is not None), default=first)
    if final > first and (not starts or starts[0] != first + 1):
        raise ValueError(f'Sheet "{sheet.title}" contains data before its first serial number.')
    for row in sheet.iter_rows(min_row=first + 1, max_row=final):
        for cell in row:
            if cell.value is not None and cell.column not in column_map:
                raise ValueError(f'Sheet "{sheet.title}" has an unsupported populated column at {cell.coordinate}.')
    for index, row in enumerate(starts):
        end = starts[index + 1] - 1 if index + 1 < len(starts) else final
        yield sheet, cols, column_map, row, end


def _block_signature(block):
    """Compare entire source entries, including formulas relative to their first row."""
    source, cols, column_map, first, end = block
    rows = {row: row - first + 1 for row in range(first, end + 1)}
    signature = []
    for row in rows:
        for col, target in sorted(column_map.items()):
            cell = source.cell(row, col)
            value = cell.value
            if cell.data_type == "f":
                try:
                    value = _mapped_formula(value, rows, column_map)
                except (KeyError, ValueError):
                    # An out-of-block formula is never evidence of a duplicate.
                    return (source.title, first)
            elif target in (1, 9, 11, 18):
                value = _identity(cell)
            signature.append((rows[row], target, cell.data_type, value))
    return tuple(signature)


def _write_block(sheet, block, destination, styles, *, material_totals=False):
    source, cols, column_map, first, end = block
    if material_totals:
        # Some MIS forms leave empty material slots below an incomplete inward.
        while end > first and all(source.cell(end, col).value is None for col in column_map):
            end -= 1
    row_map = {row: destination + row - first for row in range(first, end + 1)}
    for old, new in row_map.items():
        for col, style in enumerate(styles, 1):
            sheet.cell(new, col)._style = copy(style)
        for col, new_col in column_map.items():
            cell = source.cell(old, col)
            value = cell.value
            if value is None:
                continue
            if material_totals and new_col == OUTPUT_COLUMNS["total_weight"] and old == first:
                # A copied SUM may extend into the next client or omit items.
                # Only replace simple totals over the source weight column.
                weight = get_column_letter(cols["weight"])
                if isinstance(value, (int, float)) or (cell.data_type == "f" and re.fullmatch(
                        rf"=\+?SUM\({weight}\d+(?::{weight}\d+)?\)", value, re.I)):
                    continue
                raise ValueError(f'Check the total at "{source.title}" {cell.coordinate}.')
            if cell.data_type == "f":
                try:
                    value = _mapped_formula(value, row_map, column_map)
                except (KeyError, ValueError) as exc:
                    raise ValueError(f'Check the formula at "{source.title}" {cell.coordinate}. {exc}') from exc
            elif new_col in (1, 9, 11, 18):
                value = _identity(cell)
            elif new_col in (2, 19):
                value = parse_date(value) or value
            output = sheet.cell(new, new_col)
            output.value = value
            if new_col in (2, 19) and parse_date(value):
                output.number_format = "dd/mm/yy"
            if isinstance(value, str) and value.startswith("=") and cell.data_type != "f":
                output.data_type = "s"
    sheet.cell(destination, 12, _identity(source.cell(first, cols["sn"])))
    sheet.cell(destination, 13, source.title)
    if material_totals:
        last = row_map[end]
        weights = [sheet.cell(row, 8) for row in range(destination, last + 1)]
        if all(cell.value is not None for cell in weights):
            sheet.cell(destination, 10, f"=SUM(H{destination}:H{last})")
    return destination + len(row_map)


def _write_excel_history(sheet, history, destination, styles):
    for block in history:
        last = _write_block(sheet, block, destination, styles) - 1
        status = sheet.cell(destination, 20, "Archived Completed")
        status.fill = PatternFill("solid", fgColor="FFE4E7EB")
        for column in (1, 2, 3, 4, 9, 10, 11, 12, 13, 14, 15, 16, 17, 20):
            if last > destination and all(sheet.cell(row, column).value is None
                                          for row in range(destination + 1, last + 1)):
                sheet.merge_cells(start_row=destination, end_row=last, start_column=column, end_column=column)
        destination = last + 1
    return destination


def prepare_legacy_register(source, root, plant="plant1"):
    """Retain the source data in a new register and assign fresh working SNs."""
    with closing(load_workbook(source, rich_text=False)) as legacy, closing(
            load_workbook(BytesIO(plant_workbook_bytes(plant)))) as book:
        pending_tab = FUTURE_TAB if plant == "plant2" and FUTURE_TAB in legacy else TABS[2]
        tabs = (*TABS[:2], pending_tab)
        if set(legacy.sheetnames) != set(tabs):
            raise ValueError("Choose a workbook with the three original COD MIS tabs.")
        sheet = book.active
        sheet.title = "Plant 2" if plant == "plant2" else "Plant 1"
        sheet.insert_cols(12, 2)
        for index, (heading, width) in enumerate(zip(
                (*HEADERS[:11], "Source SN", "Legacy COD Source", *HEADERS[11:]),
                (*WIDTHS[:11], 12, 22, *WIDTHS[11:])), 1):
            cell = sheet.cell(1, index, heading)
            cell._style = sheet["A1"]._style
            sheet.column_dimensions[cell.column_letter].width = width
        if plant == "plant2":
            for letter, width in {"C": 32, "D": 23, "E": 32, "M": 30, "N": 36,
                                  "O": 32, "P": 36, "T": 25}.items():
                sheet.column_dimensions[letter].width = width
        template_styles = [sheet.cell(2, col)._style or sheet["A2"]._style
                           for col in range(1, len(REGISTER_FIELDS) + 1)]
        for validation in sheet.data_validations.dataValidation:
            validation.sqref = "T2:T10000"
        rules = [rule for group in sheet.conditional_formatting for rule in sheet.conditional_formatting[group]]
        sheet.conditional_formatting = ConditionalFormattingList()
        for rule in rules:
            rule.formula = [formula.replace("$R", "$T") for formula in rule.formula]
            sheet.conditional_formatting.add("T2:T10000", rule)

        history, skipped, pending = [list(_source_blocks(legacy[tab])) for tab in tabs]
        if plant == "plant2":
            completed = {_block_signature(block) for block in history}
            pending = [block for block in pending if _block_signature(block) not in completed]
            if any("weight" not in block[1] for block in pending + skipped):
                raise ValueError("Check the Plant 2 material weight headings.")
        reserved = reserved_workbook_serials(root, plant)
        for source_sheet, cols, _, row, _ in (*skipped, *pending):
            serial = _identity(source_sheet.cell(row, cols["sn"]))
            if re.fullmatch(r"[0-9]{1,12}", serial):
                reserved.add(int(serial))
        for record in read_register(root)["records"]:
            link = record.get("details", {}).get("destruction_source") or {}
            serial = text(link.get("case_id"))
            if link.get("plant") == plant and re.fullmatch(r"[0-9]{1,12}", serial):
                reserved.add(int(serial))
        next_sn = max(reserved, default=0) + 1

        def date_key(block):
            source_sheet, cols, _, first, _ = block
            received = parse_date(source_sheet.cell(first, cols["inward_date"]).value)
            return (received is None, received)

        destination = _write_excel_history(sheet, history, 2, template_styles)
        first_working = destination
        for block in sorted(pending + skipped, key=date_key):
            source_sheet, _, _, first, _ = block
            following = _write_block(sheet, block, destination, template_styles,
                                     material_totals=plant == "plant2")
            status_cell = sheet.cell(destination, 20)
            sheet.cell(destination, 1, str(next_sn))
            next_sn += 1
            status_cell.value = "N/A" if source_sheet.title == TABS[1] else None
            for position in range(destination, following):
                cod, cod_date = sheet.cell(position, 18), sheet.cell(position, 19)
                if not text(cod.value) and not text(cod_date.value):
                    continue
                reference = sheet.cell(position, 11)
                if (source_sheet.title == pending_tab and position == destination
                        and not text(reference.value) and not text(cod_date.value)
                        and LEGACY_REFERENCE.fullmatch(text(cod.value))):
                    reference.value, cod.value = cod.value, None
                else:
                    raise ValueError(f'Check the COD and reference fields on "{source_sheet.title}" row {first}.')
            destination = following

        intermediate = BytesIO()
        book.save(intermediate)
        parsed = read_batches(intermediate)
        if (len(parsed) != len(pending) + len(skipped)
                or parsed.archived_rows != list(range(2, first_working)) or parsed.row_issues):
            raise ValueError("The new register could not be reconciled with the source rows.")
        for row in parsed:
            status = checked_recycling_status(row)
            sheet.cell(row["source_row"], 20, {"na": "N/A", "alert": "Alert", "ready": "Ready"}[status])
        output = BytesIO()
        book.save(output)
    result = repair_register_borders(output.getvalue())
    if plant == "plant2":
        from register_presentation import normalize_register_presentation
        result = normalize_register_presentation(result, wrap_only=True, fit_register=True)
    return result


def restore_excel_history(data, original):
    """Copy the original completed rows into an existing working-only register."""
    before = read_batches(BytesIO(data))
    if not before.consolidated_mis or before.archived_rows:
        raise ValueError("Choose a prepared working-only register with its completed history removed.")
    headings = (*HEADERS[:11], "Source SN", "Legacy COD Source", *HEADERS[11:])
    with closing(load_workbook(BytesIO(data))) as book:
        sheet, header, _ = select_register(book)
        if len(book.worksheets) != 1 or any(sheet.cell(header, col).value != value
                                            for col, value in enumerate(headings, 1)):
            raise ValueError("Restore history into a register with the original consolidated column layout.")
        styles = [sheet.cell(header + 1, col)._style for col in range(1, len(headings) + 1)]
    with closing(load_workbook(original)) as source:
        if TABS[0] not in source.sheetnames:
            raise ValueError("Choose the original MIS containing the Completed COD tab.")
        history = list(_source_blocks(source[TABS[0]]))
        count = sum(last - first + 1 for _, _, _, first, last in history)
        if not count:
            return data
        shifted = shift_register_rows(data, header + 1, count)
        with closing(load_workbook(BytesIO(shifted))) as book:
            sheet, _, _ = select_register(book)
            _write_excel_history(sheet, history, header + 1, styles)
            output = BytesIO()
            book.save(output)
    restored = output.getvalue()
    after = read_batches(BytesIO(restored))
    def facts(rows):
        return [(batch_content(row), row["cod_no"], row["cod_date"], row["issued"]) for row in rows]
    if (len(after.archived_rows) != count or facts(before) != facts(after)
            or read_details(BytesIO(data)) != read_details(BytesIO(restored)) or before.row_issues or after.row_issues):
        raise ValueError("The working register could not be verified after restoring Excel history.")
    return restored


def main():
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="Original three-tab Excel workbook")
    parser.add_argument("destination", type=Path, help="New consolidated .xlsx workbook")
    parser.add_argument("--plant", choices=("plant1", "plant2"), default="plant1",
                        help="Plant whose serial numbers and saved links should be checked")
    parser.add_argument("--restore-excel-history", type=Path, metavar="ORIGINAL",
                        help="Restore the original MIS Completed COD tab to an existing working-only register")
    args = parser.parse_args()
    if args.source.suffix.casefold() != ".xlsx" or args.destination.suffix.casefold() != ".xlsx":
        parser.error("Choose .xlsx files.")
    if args.destination.exists():
        parser.error("Choose a new destination filename.")
    try:
        result = (restore_excel_history(args.source.read_bytes(), args.restore_excel_history)
                  if args.restore_excel_history
                  else prepare_legacy_register(args.source, DATA_ROOT, args.plant))
        temporary = None
        try:
            with NamedTemporaryFile(dir=args.destination.resolve().parent, suffix=".xlsx", delete=False) as output:
                temporary = Path(output.name)
                output.write(result)
                output.flush()
                os.fsync(output.fileno())
            os.rename(temporary, args.destination)
        finally:
            if temporary is not None:
                temporary.unlink(missing_ok=True)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    print(f"Prepared {args.destination.resolve()}. Select it in Settings and refresh.")


if __name__ == "__main__":
    main()
