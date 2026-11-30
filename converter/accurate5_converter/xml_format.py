"""Accurate 5 Purchase Order XML and template conversion."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path
import xml.etree.ElementTree as ET

from .xlsxio import read_xlsx, write_xlsx


ITEMLINE_MARKER = "ITEMLINE"
ITEMLINE_OPERATION = "ITEMLINE.operation"


@dataclass
class AccurateTemplate:
    settings: dict[str, str]
    header_fields: list[str]
    header: dict[str, str]
    po_child_order: list[str]
    line_fields: list[str]
    lines: list[dict[str, str]]
    notes: list[list[object]] = field(default_factory=list)
    extra_sheets: dict[str, list[list[object]]] = field(default_factory=dict)


def xml_to_template(xml_path: str | Path, xlsx_path: str | Path) -> AccurateTemplate:
    template = parse_accurate_xml(xml_path)
    write_template(template, xlsx_path)
    return template


def template_to_xml(
    xlsx_path: str | Path,
    xml_path: str | Path,
    branch_code: str | None = None,
) -> list[str]:
    template = read_template(xlsx_path)
    if branch_code is not None and branch_code.strip():
        template.settings["NMEXML.BranchCode"] = branch_code.strip()
    warnings = validate_template(template)
    write_accurate_xml(template, xml_path)
    return warnings


def parse_accurate_xml(xml_path: str | Path) -> AccurateTemplate:
    root = ET.parse(xml_path).getroot()
    if _local(root.tag) != "NMEXML":
        raise ValueError("expected root element NMEXML")

    transactions = _first_child(root, "TRANSACTIONS")
    po = _first_child(transactions, "PO")

    settings = {
        "NMEXML.EximID": root.attrib.get("EximID", ""),
        "NMEXML.BranchCode": root.attrib.get("BranchCode", ""),
        "NMEXML.ACCOUNTANTCOPYID": root.attrib.get("ACCOUNTANTCOPYID", ""),
        "TRANSACTIONS.OnError": transactions.attrib.get("OnError", "CONTINUE"),
        "PO.operation": po.attrib.get("operation", "Add"),
        "PO.REQUESTID": po.attrib.get("REQUESTID", "1"),
    }

    header_fields: list[str] = []
    header: dict[str, str] = {}
    po_child_order: list[str] = []
    line_fields: list[str] = [ITEMLINE_OPERATION]
    lines: list[dict[str, str]] = []
    itemline_marker_added = False

    for child in po:
        tag = _local(child.tag)
        if tag == ITEMLINE_MARKER:
            if not itemline_marker_added:
                po_child_order.append(ITEMLINE_MARKER)
                itemline_marker_added = True
            line = {ITEMLINE_OPERATION: child.attrib.get("operation", "Add")}
            for line_child in child:
                field_name = _local(line_child.tag)
                if field_name not in line_fields:
                    line_fields.append(field_name)
                line[field_name] = _text(line_child)
            lines.append(line)
            continue

        po_child_order.append(tag)
        if tag not in header_fields:
            header_fields.append(tag)
        header[tag] = _text(child)

    settings["PO_CHILD_ORDER"] = "|".join(po_child_order)
    settings["PO_HEADER_FIELDS"] = "|".join(header_fields)
    settings["ITEMLINE_FIELDS"] = "|".join(line_fields)

    notes = [
        ["Topic", "Note"],
        ["Scope", "Accurate 5 Converter owns generic Accurate PO XML <-> Excel template conversion."],
        ["Shop report", "Shop workbooks are mapped into this template, then converted with template-to-xml."],
    ]

    return AccurateTemplate(
        settings=settings,
        header_fields=header_fields,
        header=header,
        po_child_order=po_child_order,
        line_fields=line_fields,
        lines=lines,
        notes=notes,
    )


def write_template(template: AccurateTemplate, xlsx_path: str | Path) -> None:
    sheets = template_sheets(template)
    write_xlsx(xlsx_path, sheets)


def template_sheets(template: AccurateTemplate) -> dict[str, list[list[object]]]:
    sheets: dict[str, list[list[object]]] = {}
    sheets["PO_Header"] = [
        template.header_fields,
        [template.header.get(field_name, "") for field_name in template.header_fields],
    ]

    line_rows: list[list[object]] = [template.line_fields]
    for line in template.lines:
        line_rows.append([line.get(field_name, "") for field_name in template.line_fields])
    sheets["PO_Lines"] = line_rows

    sheets["XML_Settings"] = [["Key", "Value"]]
    for key, value in template.settings.items():
        sheets["XML_Settings"].append([key, value])

    if template.notes:
        sheets["Notes"] = template.notes

    for name, rows in template.extra_sheets.items():
        sheets[name] = rows
    return sheets


def read_template(xlsx_path: str | Path) -> AccurateTemplate:
    sheets = read_xlsx(xlsx_path)
    if "PO_Header" not in sheets or "PO_Lines" not in sheets or "XML_Settings" not in sheets:
        raise ValueError("template must contain PO_Header, PO_Lines, and XML_Settings sheets")

    settings = _settings_from_rows(sheets["XML_Settings"])

    header_rows = sheets["PO_Header"]
    header_fields = _clean_row(header_rows[0]) if header_rows else []
    header_values = _clean_row(header_rows[1]) if len(header_rows) > 1 else []
    header = _dict_from_fields(header_fields, header_values)

    line_rows = sheets["PO_Lines"]
    line_fields = _clean_row(line_rows[0]) if line_rows else []
    lines = []
    for row in line_rows[1:]:
        values = _clean_row(row)
        line = _dict_from_fields(line_fields, values)
        if any(value != "" for value in line.values()):
            lines.append(line)

    po_child_order = _split_setting(settings.get("PO_CHILD_ORDER", ""))
    if not po_child_order:
        po_child_order = [ITEMLINE_MARKER, *header_fields]

    return AccurateTemplate(
        settings=settings,
        header_fields=header_fields,
        header=header,
        po_child_order=po_child_order,
        line_fields=line_fields,
        lines=lines,
    )


def write_accurate_xml(template: AccurateTemplate, xml_path: str | Path) -> None:
    header = dict(template.header)
    if not header.get("POAMOUNT", "").strip():
        header["POAMOUNT"] = _calculated_poamount(template.lines)
    if header.get("PODATE"):
        header["PODATE"] = normalize_date(header["PODATE"])

    root = ET.Element(
        "NMEXML",
        {
            "EximID": template.settings.get("NMEXML.EximID", ""),
            "BranchCode": template.settings.get("NMEXML.BranchCode", ""),
            "ACCOUNTANTCOPYID": template.settings.get("NMEXML.ACCOUNTANTCOPYID", ""),
        },
    )
    transactions = ET.SubElement(
        root,
        "TRANSACTIONS",
        {"OnError": template.settings.get("TRANSACTIONS.OnError", "CONTINUE")},
    )
    po = ET.SubElement(
        transactions,
        "PO",
        {
            "operation": template.settings.get("PO.operation", "Add"),
            "REQUESTID": template.settings.get("PO.REQUESTID", "1"),
        },
    )

    itemlines_written = False
    for tag in template.po_child_order:
        if tag == ITEMLINE_MARKER:
            _append_itemlines(po, template)
            itemlines_written = True
            continue
        _append_text_element(po, tag, header.get(tag, ""))

    if not itemlines_written:
        _append_itemlines(po, template)

    xml_text = '<?xml version="1.0"?>\n' + ET.tostring(
        root,
        encoding="unicode",
        short_empty_elements=True,
    )
    Path(xml_path).write_text(xml_text + "\n", encoding="utf-8")


def validate_template(template: AccurateTemplate) -> list[str]:
    warnings: list[str] = []
    for field_name in ("PONO", "PODATE", "VENDORREF"):
        if field_name in template.header_fields and not template.header.get(field_name, "").strip():
            warnings.append(f"PO_Header.{field_name} is blank")

    if not template.lines:
        warnings.append("PO_Lines has no item rows")

    zero_quantity = 0
    blank_item = 0
    for line in template.lines:
        if not line.get("ITEMNO", "").strip():
            blank_item += 1
        quantity = _decimal_or_none(line.get("QUANTITY", ""))
        if quantity is not None and quantity <= 0:
            zero_quantity += 1
    if blank_item:
        warnings.append(f"{blank_item} PO line(s) have blank ITEMNO")
    if zero_quantity:
        warnings.append(f"{zero_quantity} PO line(s) have QUANTITY <= 0")

    return warnings


def normalize_date(value: str) -> str:
    text = str(value).strip()
    if not text:
        return ""
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            pass
    numeric = _decimal_or_none(text)
    if numeric is not None and Decimal("20000") <= numeric <= Decimal("100000"):
        excel_epoch = date(1899, 12, 30)
        return (excel_epoch + timedelta(days=int(numeric))).isoformat()
    return text


def format_decimal(value: str | int | float | Decimal) -> str:
    decimal_value = _decimal_or_none(value)
    if decimal_value is None:
        return str(value).strip()
    if decimal_value == decimal_value.to_integral_value():
        return str(decimal_value.to_integral_value())
    return format(decimal_value.normalize(), "f")


def _append_itemlines(po: ET.Element, template: AccurateTemplate) -> None:
    for line_index, line in enumerate(template.lines):
        operation = line.get(ITEMLINE_OPERATION, "").strip() or "Add"
        itemline = ET.SubElement(po, ITEMLINE_MARKER, {"operation": operation})
        for field_name in template.line_fields:
            if field_name == ITEMLINE_OPERATION:
                continue
            if field_name == "KeyID":
                _append_text_element(itemline, field_name, str(line_index))
                continue
            _append_text_element(itemline, field_name, _line_value(line, field_name))


def _line_value(line: dict[str, str], field_name: str) -> str:
    value = line.get(field_name, "")
    if field_name in {"QUANTITY", "UNITRATIO", "UNITPRICE"}:
        return format_decimal(value)
    return value


def _append_text_element(parent: ET.Element, tag: str, value: object) -> None:
    child = ET.SubElement(parent, tag)
    text = "" if value is None else str(value)
    if text != "":
        child.text = text


def _calculated_poamount(lines: list[dict[str, str]]) -> str:
    total = Decimal("0")
    for line in lines:
        quantity = _decimal_or_none(line.get("QUANTITY", ""))
        unit_price = _decimal_or_none(line.get("UNITPRICE", ""))
        if quantity is not None and unit_price is not None:
            total += quantity * unit_price
    return format_decimal(total)


def _settings_from_rows(rows: list[list[str]]) -> dict[str, str]:
    settings: dict[str, str] = {}
    for row in rows[1:]:
        if not row:
            continue
        key = row[0].strip()
        if not key:
            continue
        settings[key] = row[1].strip() if len(row) > 1 else ""
    return settings


def _dict_from_fields(fields: list[str], values: list[str]) -> dict[str, str]:
    result: dict[str, str] = {}
    for index, field_name in enumerate(fields):
        if not field_name:
            continue
        result[field_name] = values[index].strip() if index < len(values) else ""
    return result


def _clean_row(row: list[str]) -> list[str]:
    return ["" if value is None else str(value).strip() for value in row]


def _split_setting(value: str) -> list[str]:
    return [part for part in value.split("|") if part]


def _first_child(parent: ET.Element, tag_name: str) -> ET.Element:
    for child in parent:
        if _local(child.tag) == tag_name:
            return child
    raise ValueError(f"expected {tag_name} under {_local(parent.tag)}")


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _text(element: ET.Element) -> str:
    return element.text or ""


def _decimal_or_none(value: object) -> Decimal | None:
    text = str(value).strip()
    if not text:
        return None
    text = text.replace(" ", "")
    if "," in text and "." in text:
        text = text.replace(".", "").replace(",", ".")
    elif "," in text:
        text = text.replace(",", ".")
    try:
        return Decimal(text)
    except InvalidOperation:
        return None
