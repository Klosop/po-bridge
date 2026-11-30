"""Shop Purchase Order report (workbook) parser."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from pathlib import Path
import json
import re
import subprocess
import sys

from .xlsxio import first_sheet
from .xml_format import (
    AccurateTemplate,
    ITEMLINE_OPERATION,
    format_decimal,
    parse_accurate_xml,
    write_template,
)


@dataclass
class ShopItem:
    source_row: int
    category: str
    item_no: str
    description: str
    quantity: str
    reorder_qty: str


@dataclass
class ShopParseResult:
    sheet_name: str
    report_date: str
    header_columns: dict[str, int]
    items: list[ShopItem]
    ignored_rows: list[list[object]]


def shop_to_template(
    shop_path: str | Path,
    reference_xml: str | Path,
    output_xlsx: str | Path,
    po_date: str | None = None,
    pono: str | None = None,
    branch_code: str | None = None,
    skip_zero_quantity: bool = True,
    quantity_source: str = "quantity",
) -> ShopParseResult:
    parse_result = parse_shop_workbook(shop_path)
    template = build_shop_template(
        parse_result,
        reference_xml,
        po_date=po_date,
        pono=pono,
        branch_code=branch_code,
        skip_zero_quantity=skip_zero_quantity,
        quantity_source=quantity_source,
    )
    write_template(template, output_xlsx)
    return parse_result


def parse_shop_workbook(shop_path: str | Path) -> ShopParseResult:
    shop_path = Path(shop_path)
    if shop_path.suffix.lower() == ".xlsx":
        sheet_name, rows = first_sheet(shop_path)
    elif shop_path.suffix.lower() == ".xls":
        sheet_name, rows = _read_xls_with_excel(shop_path)
    else:
        raise ValueError("PO Bridge supports .xls and .xlsx shop workbooks")

    header_columns, header_row_index = _detect_header(rows)
    report_date = _detect_report_date(rows)
    items, ignored = _extract_items(rows, header_columns, header_row_index + 1)

    return ShopParseResult(
        sheet_name=sheet_name,
        report_date=report_date,
        header_columns=header_columns,
        items=items,
        ignored_rows=ignored,
    )


def build_shop_template(
    parse_result: ShopParseResult,
    reference_xml: str | Path,
    po_date: str | None = None,
    pono: str | None = None,
    branch_code: str | None = None,
    skip_zero_quantity: bool = True,
    quantity_source: str = "quantity",
) -> AccurateTemplate:
    if quantity_source not in {"quantity", "reorder_qty"}:
        raise ValueError("quantity_source must be 'quantity' or 'reorder_qty'")

    template = parse_accurate_xml(reference_xml)
    selected_date = po_date or parse_result.report_date or template.header.get("PODATE", "")
    if branch_code is not None and branch_code.strip():
        template.settings["NMEXML.BranchCode"] = branch_code.strip()

    # Clear transaction identity fields from the reference export. These should
    # be manually filled or passed explicitly for a real new PO.
    for field_name in ("POID", "TRANSACTIONID", "PONO"):
        if field_name in template.header:
            template.header[field_name] = ""

    if pono is not None and "PONO" in template.header:
        template.header["PONO"] = pono
    if "PODATE" in template.header:
        template.header["PODATE"] = selected_date
    if "POAMOUNT" in template.header:
        template.header["POAMOUNT"] = "0"

    default_line = template.lines[0] if template.lines else {}
    new_lines: list[dict[str, str]] = []
    for item in parse_result.items:
        quantity = _item_quantity(item, quantity_source)
        if skip_zero_quantity and _decimal_value(quantity) <= 0:
            continue
        line = {field_name: default_line.get(field_name, "") for field_name in template.line_fields}
        line[ITEMLINE_OPERATION] = default_line.get(ITEMLINE_OPERATION, "Add") or "Add"
        _set_if_present(line, "KeyID", "0")
        _set_if_present(line, "ITEMNO", item.item_no)
        _set_if_present(line, "QUANTITY", quantity)
        _set_if_present(line, "UNITRATIO", default_line.get("UNITRATIO", "1") or "1")
        _set_if_present(line, "ITEMOVDESC", item.description)
        _set_if_present(line, "UNITPRICE", "0")
        new_lines.append(line)
    template.lines = new_lines

    if quantity_source == "reorder_qty":
        scope_note = "PO Bridge maps this shop's Reorder Qty into a repurchase Accurate PO template."
        quantity_note = "Repurchase Order mapping uses the shop's Reorder Qty column as Accurate QUANTITY."
        reorder_note = "Only rows with Reorder Qty greater than zero are exported as PO lines."
    else:
        scope_note = "PO Bridge maps this shop's PO workbook into the Accurate template."
        quantity_note = "Purchase Order mapping uses the shop's normal Quantity column as Accurate QUANTITY."
        reorder_note = "Reorder Qty is preserved in Shop_Source and can produce a separate repurchase PO."

    template.notes = [
        ["Topic", "Note"],
        ["Scope", scope_note],
        ["Quantity", quantity_note],
        [
            "Difference Calculation",
            "Future rule to confirm with the shop: Quantity may be ordered/arrived items, while Reorder Qty may be the remaining difference that needs a new PO.",
        ],
        ["Reorder Qty", reorder_note],
        ["Unit Price", "UNITPRICE defaults to 0. The template keeps the column editable for manual or future source-based prices."],
        ["Report Date", "Default PODATE comes from the report date when found, and can be overridden manually."],
        ["Branch Code", "Defaults to the reference XML BranchCode. Override it when importing into a different Accurate database/branch."],
        ["Zero Quantity", "Accurate requires PO quantities greater than zero, so non-positive PO lines are skipped for import-ready output."],
        ["Footer Rows", "Rows such as C19/H19 and C86/H86 are treated as report subtotal artifacts and ignored as items."],
    ]
    template.extra_sheets["Shop_Source"] = _shop_source_sheet(parse_result)
    template.extra_sheets["Shop_IgnoredRows"] = _ignored_rows_sheet(parse_result)
    return template


def _detect_header(rows: list[list[str]]) -> tuple[dict[str, int], int]:
    found: dict[str, tuple[int, int]] = {}
    for row_index, row in enumerate(rows):
        for col_index, value in enumerate(row):
            label = _normalize_label(value)
            if label in {"no item", "nomor item"}:
                found.setdefault("item_no", (row_index, col_index))
            elif label in {"keterangan item", "description", "deskripsi item"}:
                found.setdefault("description", (row_index, col_index))
            elif label in {"quantity", "qty"}:
                found.setdefault("quantity", (row_index, col_index))
            elif label in {"reorder qty", "reorder quantity"}:
                found.setdefault("reorder_qty", (row_index, col_index))

    required = {"item_no", "description", "quantity"}
    if not required.issubset(found):
        return {"item_no": 2, "description": 3, "quantity": 5, "reorder_qty": 7}, 5

    header_row_index = max(found[key][0] for key in found)
    return {key: col for key, (_, col) in found.items()}, header_row_index


def _extract_items(
    rows: list[list[str]],
    header_columns: dict[str, int],
    start_row: int,
) -> tuple[list[ShopItem], list[list[object]]]:
    items: list[ShopItem] = []
    ignored_rows: list[list[object]] = []
    category = ""
    category_col = 1

    for row_index in range(start_row, len(rows)):
        row = rows[row_index]
        item_no = _cell(row, header_columns["item_no"])
        description = _cell(row, header_columns["description"])
        quantity = _cell(row, header_columns["quantity"])
        reorder_qty = _cell(row, header_columns.get("reorder_qty", -1))

        if _looks_like_item_code(item_no) and description:
            items.append(
                ShopItem(
                    source_row=row_index + 1,
                    category=category,
                    item_no=item_no,
                    description=description,
                    quantity=format_decimal(quantity or "0"),
                    reorder_qty=format_decimal(reorder_qty or "0") if reorder_qty else "",
                )
            )
            continue

        possible_category = _cell(row, category_col)
        if possible_category and not item_no and not description:
            category = possible_category
            continue

        if any(str(value).strip() for value in row):
            ignored_rows.append([row_index + 1, *row])

    return items, ignored_rows


def _detect_report_date(rows: list[list[str]]) -> str:
    for row in rows[:20]:
        for value in row:
            text = str(value).strip()
            if "per tgl" not in text.lower():
                continue
            parsed = _parse_report_date(text)
            if parsed:
                return parsed
    return ""


def _parse_report_date(text: str) -> str:
    match = re.search(r"(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})", text)
    if not match:
        return ""
    day = int(match.group(1))
    month_text = match.group(2).lower()
    year = int(match.group(3))
    months = {
        "jan": 1,
        "january": 1,
        "januari": 1,
        "feb": 2,
        "february": 2,
        "februari": 2,
        "mar": 3,
        "march": 3,
        "maret": 3,
        "apr": 4,
        "april": 4,
        "may": 5,
        "mei": 5,
        "jun": 6,
        "june": 6,
        "juni": 6,
        "jul": 7,
        "july": 7,
        "juli": 7,
        "aug": 8,
        "august": 8,
        "agus": 8,
        "agustus": 8,
        "sep": 9,
        "sept": 9,
        "september": 9,
        "oct": 10,
        "october": 10,
        "okt": 10,
        "oktober": 10,
        "nov": 11,
        "november": 11,
        "dec": 12,
        "december": 12,
        "des": 12,
        "desember": 12,
    }
    month = months.get(month_text)
    if not month:
        return ""
    return date(year, month, day).isoformat()


def _read_xls_with_excel(path: Path) -> tuple[str, list[list[str]]]:
    script = _resource_root() / "scripts" / "dump_excel_used_range.ps1"
    completed = subprocess.run(
        [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(script),
            "-Path",
            str(path.resolve()),
        ],
        check=True,
        capture_output=True,
        text=True,
    )
    payload = json.loads(completed.stdout)
    return payload["sheet"], payload["rows"]


def _resource_root() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parents[1]


def _shop_source_sheet(parse_result: ShopParseResult) -> list[list[object]]:
    rows: list[list[object]] = [
        ["SourceRow", "Category", "No. Item", "Keterangan Item", "Quantity", "Reorder Qty"]
    ]
    for item in parse_result.items:
        rows.append(
            [
                item.source_row,
                item.category,
                item.item_no,
                item.description,
                item.quantity,
                item.reorder_qty,
            ]
        )
    return rows


def _ignored_rows_sheet(parse_result: ShopParseResult) -> list[list[object]]:
    rows: list[list[object]] = [["SourceRow", "Reason / Raw Cells"]]
    for ignored in parse_result.ignored_rows:
        source_row = ignored[0]
        raw_values = [str(value) for value in ignored[1:] if str(value).strip()]
        rows.append([source_row, " | ".join(raw_values)])
    return rows


def _set_if_present(line: dict[str, str], field_name: str, value: str) -> None:
    if field_name in line:
        line[field_name] = value


def _normalize_label(value: object) -> str:
    text = str(value).strip().lower()
    text = text.replace(".", " ")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def _cell(row: list[str], index: int) -> str:
    if index < 0 or index >= len(row):
        return ""
    return str(row[index]).strip()


def _looks_like_item_code(value: str) -> bool:
    return bool(value and re.search(r"[A-Za-z]", value))


def count_positive_lines(parse_result: ShopParseResult, quantity_source: str) -> int:
    if quantity_source not in {"quantity", "reorder_qty"}:
        raise ValueError("quantity_source must be 'quantity' or 'reorder_qty'")
    return sum(
        1
        for item in parse_result.items
        if _decimal_value(_item_quantity(item, quantity_source)) > 0
    )


def suggest_next_pono(pono: str | None) -> str:
    if not pono:
        return ""
    match = re.search(r"(\d+)(?!.*\d)", pono)
    if not match:
        return ""
    number_text = match.group(1)
    next_number = str(int(number_text) + 1).zfill(len(number_text))
    return f"{pono[:match.start(1)]}{next_number}{pono[match.end(1):]}"


def _item_quantity(item: ShopItem, quantity_source: str) -> str:
    if quantity_source == "reorder_qty":
        return item.reorder_qty or "0"
    return item.quantity or "0"


def _decimal_value(value: str) -> float:
    text = str(value).strip().replace(" ", "")
    if "," in text and "." in text:
        text = text.replace(".", "").replace(",", ".")
    elif "," in text:
        text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return 0.0
