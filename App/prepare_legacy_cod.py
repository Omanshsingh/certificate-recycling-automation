"""Prepare a new one-sheet Plant 1 register from a three-tab legacy COD MIS."""
from argparse import ArgumentParser
from contextlib import closing
from io import BytesIO
import os
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
from zipfile import ZipFile

from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils.cell import column_index_from_string, get_column_letter

from app_paths import DATA_ROOT
from certificate_core import batch_content, checked_recycling_status, norm, parse_date, read_batches, register_header, select_register, text
from inward_serials import reserved_workbook_serials
from certificate_drafts import read_register
from plant_workbook_template import HEADERS, WIDTHS, plant_workbook_bytes
from register_reader import load_workbook
from register_rows import shift_register_rows
from workbook_store import _attributes, _element, _sheet_member, repair_register_borders


TABS = ("Completed COD", "COD never to be shared", "Pending COD")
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


def prepare_legacy_register(source, root):
    """Retain the source data in a new register and assign fresh working SNs."""
    with closing(load_workbook(source, rich_text=False)) as legacy, closing(
            load_workbook(BytesIO(plant_workbook_bytes("plant1")))) as book:
        if set(legacy.sheetnames) != set(TABS):
            raise ValueError("Choose a workbook with the three original COD MIS tabs.")
        sheet = book.active
        sheet.title = "Plant 1"
        sheet.insert_cols(12, 2)
        for index, (heading, width) in enumerate(zip(
                (*HEADERS[:11], "Source SN", "Legacy COD Source", *HEADERS[11:]),
                (*WIDTHS[:11], 12, 22, *WIDTHS[11:])), 1):
            cell = sheet.cell(1, index, heading)
            cell._style = sheet["A1"]._style
            sheet.column_dimensions[cell.column_letter].width = width
        template_styles = [sheet.cell(2, col)._style or sheet["A2"]._style
                           for col in range(1, len(REGISTER_FIELDS) + 1)]
        for validation in sheet.data_validations.dataValidation:
            validation.sqref = "T2:T10000"
        rules = [rule for group in sheet.conditional_formatting for rule in sheet.conditional_formatting[group]]
        sheet.conditional_formatting = ConditionalFormattingList()
        for rule in rules:
            rule.formula = [formula.replace("$R", "$T") for formula in rule.formula]
            sheet.conditional_formatting.add("T2:T10000", rule)

        skipped, pending = [list(_source_blocks(legacy[tab])) for tab in TABS[1:]]
        reserved = reserved_workbook_serials(root, "plant1")
        for source_sheet, cols, _, row, _ in (*skipped, *pending):
            serial = _identity(source_sheet.cell(row, cols["sn"]))
            if re.fullmatch(r"[0-9]{1,12}", serial):
                reserved.add(int(serial))
        for record in read_register(root)["records"]:
            link = record.get("details", {}).get("destruction_source") or {}
            serial = text(link.get("case_id"))
            if link.get("plant") == "plant1" and re.fullmatch(r"[0-9]{1,12}", serial):
                reserved.add(int(serial))
        next_sn = max(reserved, default=0) + 1

        def date_key(block):
            source_sheet, cols, _, first, _ = block
            received = parse_date(source_sheet.cell(first, cols["inward_date"]).value)
            return (received is None, received)

        destination = 2
        for source_sheet, cols, column_map, first, end in sorted(pending + skipped, key=date_key):
            row_map = {row: destination + row - first for row in range(first, end + 1)}
            for old, new in row_map.items():
                for col, style in enumerate(template_styles, 1):
                    sheet.cell(new, col)._style = style
                for col, new_col in column_map.items():
                    cell = source_sheet.cell(old, col)
                    value = cell.value
                    if value is None:
                        continue
                    if cell.data_type == "f":
                        try:
                            value = _mapped_formula(value, row_map, column_map)
                        except (KeyError, ValueError) as exc:
                            raise ValueError(f'Check the formula at "{source_sheet.title}" {cell.coordinate}. {exc}') from exc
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
            sheet.cell(destination, 12, _identity(source_sheet.cell(first, cols["sn"])))
            sheet.cell(destination, 13, source_sheet.title)
            status_cell = sheet.cell(destination, 20)
            sheet.cell(destination, 1, str(next_sn))
            next_sn += 1
            status_cell.value = "N/A" if source_sheet.title == TABS[1] else None
            for position in row_map.values():
                cod, cod_date = sheet.cell(position, 18), sheet.cell(position, 19)
                if not text(cod.value) and not text(cod_date.value):
                    continue
                reference = sheet.cell(position, 11)
                if (source_sheet.title == TABS[2] and position == destination
                        and not text(reference.value) and not text(cod_date.value)
                        and LEGACY_REFERENCE.fullmatch(text(cod.value))):
                    reference.value, cod.value = cod.value, None
                else:
                    raise ValueError(f'Check the COD and reference fields on "{source_sheet.title}" row {first}.')
            destination += len(row_map)

        intermediate = BytesIO()
        book.save(intermediate)
        parsed = read_batches(intermediate)
        if len(parsed) != len(pending) + len(skipped) or parsed.archived_rows or parsed.row_issues:
            raise ValueError("The new register could not be reconciled with the source rows.")
        for row in parsed:
            status = checked_recycling_status(row)
            sheet.cell(row["source_row"], 20, {"na": "N/A", "alert": "Alert", "ready": "Ready"}[status])
        output = BytesIO()
        book.save(output)
    return repair_register_borders(output.getvalue())


def _prune_shared_strings(data, sheet_name):
    """Drop unreferenced strings so deleted cell text is absent from the XLSX."""
    with ZipFile(BytesIO(data)) as source:
        name = "xl/sharedStrings.xml"
        if name not in source.namelist():
            return data
        member = _sheet_member(source, sheet_name)
        sheet_xml = source.read(member).decode("utf-8")
        strings_xml = source.read(name).decode("utf-8")

        def string_value(fragment):
            if _attributes(fragment).get("t") == "s":
                return _element(fragment, "v").search(fragment)
            return None

        cells = _element(sheet_xml, "c")
        indices = [int(value.group().split(">", 1)[1].split("<", 1)[0])
                   for cell in cells.finditer(sheet_xml) if (value := string_value(cell.group()))]
        position = {old: new for new, old in enumerate(sorted(set(indices)))}
        strings = list(_element(strings_xml, "si").finditer(strings_xml))
        if len(position) == len(strings):
            return data
        table = _element(strings_xml, "sst").search(strings_xml).group()
        opening = table[:table.index(">") + 1]
        for key, count in (("count", len(indices)), ("uniqueCount", len(position))):
            opening = re.sub(rf"\b{key}=(['\"]).*?\1", f'{key}="{count}"', opening, count=1)
        # Keep any trailing extension data, and retain the order of existing strings.
        strings_xml = (strings_xml[:strings[0].start()] + "".join(strings[index].group() for index in position)
                       + strings_xml[strings[-1].end():])
        rewritten = _element(strings_xml, "sst").search(strings_xml)
        old_open_end = strings_xml.index(">", rewritten.start()) + 1
        strings_xml = strings_xml[:rewritten.start()] + opening + strings_xml[old_open_end:]

        def rewrite_cell(match):
            cell = match.group()
            if (value := string_value(cell)) is None:
                return cell
            start, end = value.group().index(">") + 1, value.group().rfind("</")
            old = int(value.group()[start:end])
            return cell[:value.start() + start] + str(position[old]) + cell[value.start() + end:]

        updated = {member: cells.sub(rewrite_cell, sheet_xml).encode("utf-8"),
                   name: strings_xml.encode("utf-8")}
        output = BytesIO()
        with ZipFile(output, "w") as target:
            for entry in source.infolist():
                target.writestr(entry, updated.get(entry.filename, source.read(entry.filename)))
        return output.getvalue()


def remove_preautomation_rows(data):
    """Clean up a consolidated sheet previously produced with completed history."""
    before = read_batches(BytesIO(data))
    if not before.consolidated_mis or not before.archived_rows:
        raise ValueError("Choose a previously prepared register that still contains completed history.")
    with closing(load_workbook(BytesIO(data))) as book:
        sheet, header, _ = select_register(book)
        if len(book.worksheets) != 1 or before.archived_rows != list(range(header + 1, header + 1 + len(before.archived_rows))):
            raise ValueError("Prepare a fresh register from the original MIS when historical rows have been moved.")
        name = sheet.title
    updated = shift_register_rows(data, header + 1, len(before.archived_rows), delete=True)
    updated = repair_register_borders(_prune_shared_strings(updated, name))
    after = read_batches(BytesIO(updated))
    def facts(rows):
        return [(batch_content(row), row["cod_no"], row["cod_date"], row["issued"]) for row in rows]
    if after.archived_rows or facts(before) != facts(after) or after.row_issues:
        raise ValueError("The working rows could not be verified after removing completed history.")
    return updated


def main():
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="Original three-tab Excel workbook")
    parser.add_argument("destination", type=Path, help="New consolidated .xlsx workbook")
    parser.add_argument("--remove-archived", action="store_true",
                        help="Copy a previously consolidated register and omit its pre-automation completed entries")
    args = parser.parse_args()
    if args.source.suffix.casefold() != ".xlsx" or args.destination.suffix.casefold() != ".xlsx":
        parser.error("Choose .xlsx files.")
    if args.destination.exists():
        parser.error("Choose a new destination filename.")
    try:
        result = (remove_preautomation_rows(args.source.read_bytes()) if args.remove_archived
                  else prepare_legacy_register(args.source, DATA_ROOT))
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
