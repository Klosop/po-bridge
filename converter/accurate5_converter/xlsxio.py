"""Small XLSX reader/writer for converter-owned workbooks.

This intentionally avoids third-party Excel dependencies. It supports the
simple worksheet features needed by this project: cells, inline strings,
shared strings, and basic numeric values.
"""

from __future__ import annotations

from pathlib import Path
from typing import Iterable
from zipfile import ZIP_DEFLATED, ZipFile
import re
import xml.etree.ElementTree as ET


NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_OFFICE_RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_CONTENT = "http://schemas.openxmlformats.org/package/2006/content-types"

ET.register_namespace("", NS_MAIN)
ET.register_namespace("r", NS_OFFICE_RELS)


def column_letter(index: int) -> str:
    """Convert a zero-based column index to an Excel column letter."""
    if index < 0:
        raise ValueError("column index must be >= 0")
    result = ""
    index += 1
    while index:
        index, remainder = divmod(index - 1, 26)
        result = chr(65 + remainder) + result
    return result


def column_index(cell_ref: str) -> int:
    """Return the zero-based column index from an Excel cell reference."""
    match = re.match(r"([A-Z]+)", cell_ref.upper())
    if not match:
        raise ValueError(f"invalid cell reference: {cell_ref!r}")
    total = 0
    for char in match.group(1):
        total = total * 26 + (ord(char) - 64)
    return total - 1


def write_xlsx(path: str | Path, sheets: dict[str, list[list[object]]]) -> None:
    """Write a simple XLSX workbook.

    Args:
        path: Destination .xlsx path.
        sheets: Mapping of sheet name to rows. Row/cell values can be strings,
            ints, floats, Decimals, or None.
    """
    path = Path(path)
    if not sheets:
        raise ValueError("at least one sheet is required")

    with ZipFile(path, "w", compression=ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", _content_types_xml(len(sheets)))
        archive.writestr("_rels/.rels", _root_rels_xml())
        archive.writestr("xl/workbook.xml", _workbook_xml(sheets.keys()))
        archive.writestr("xl/_rels/workbook.xml.rels", _workbook_rels_xml(len(sheets)))
        archive.writestr("xl/styles.xml", _styles_xml())
        for index, (name, rows) in enumerate(sheets.items(), start=1):
            archive.writestr(f"xl/worksheets/sheet{index}.xml", _worksheet_xml(rows))


def read_xlsx(path: str | Path) -> dict[str, list[list[str]]]:
    """Read cell values from an XLSX workbook."""
    path = Path(path)
    with ZipFile(path, "r") as archive:
        shared_strings = _read_shared_strings(archive)
        sheet_refs = _read_sheet_refs(archive)
        workbook_rels = _read_workbook_rels(archive)
        sheets: dict[str, list[list[str]]] = {}

        for sheet_name, relationship_id in sheet_refs:
            target = workbook_rels[relationship_id]
            sheet_path = _normalize_workbook_target(target)
            root = ET.fromstring(archive.read(sheet_path))
            sheets[sheet_name] = _read_sheet_rows(root, shared_strings)

    return sheets


def first_sheet(path: str | Path) -> tuple[str, list[list[str]]]:
    """Return the first worksheet from an XLSX workbook."""
    sheets = read_xlsx(path)
    return next(iter(sheets.items()))


def _content_types_xml(sheet_count: int) -> str:
    root = ET.Element(f"{{{NS_CONTENT}}}Types")
    ET.SubElement(
        root,
        f"{{{NS_CONTENT}}}Default",
        Extension="rels",
        ContentType="application/vnd.openxmlformats-package.relationships+xml",
    )
    ET.SubElement(
        root,
        f"{{{NS_CONTENT}}}Default",
        Extension="xml",
        ContentType="application/xml",
    )
    ET.SubElement(
        root,
        f"{{{NS_CONTENT}}}Override",
        PartName="/xl/workbook.xml",
        ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    )
    ET.SubElement(
        root,
        f"{{{NS_CONTENT}}}Override",
        PartName="/xl/styles.xml",
        ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
    )
    for index in range(1, sheet_count + 1):
        ET.SubElement(
            root,
            f"{{{NS_CONTENT}}}Override",
            PartName=f"/xl/worksheets/sheet{index}.xml",
            ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
        )
    return _xml_text(root)


def _root_rels_xml() -> str:
    root = ET.Element(f"{{{NS_RELS}}}Relationships")
    ET.SubElement(
        root,
        f"{{{NS_RELS}}}Relationship",
        Id="rId1",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
        Target="xl/workbook.xml",
    )
    return _xml_text(root)


def _workbook_xml(sheet_names: Iterable[str]) -> str:
    root = ET.Element(f"{{{NS_MAIN}}}workbook")
    sheets_el = ET.SubElement(root, f"{{{NS_MAIN}}}sheets")
    for index, name in enumerate(sheet_names, start=1):
        ET.SubElement(
            sheets_el,
            f"{{{NS_MAIN}}}sheet",
            name=_safe_sheet_name(name),
            sheetId=str(index),
            attrib={f"{{{NS_OFFICE_RELS}}}id": f"rId{index}"},
        )
    return _xml_text(root)


def _workbook_rels_xml(sheet_count: int) -> str:
    root = ET.Element(f"{{{NS_RELS}}}Relationships")
    for index in range(1, sheet_count + 1):
        ET.SubElement(
            root,
            f"{{{NS_RELS}}}Relationship",
            Id=f"rId{index}",
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
            Target=f"worksheets/sheet{index}.xml",
        )
    ET.SubElement(
        root,
        f"{{{NS_RELS}}}Relationship",
        Id="rIdStyles",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
        Target="styles.xml",
    )
    return _xml_text(root)


def _styles_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8"?>'
        f'<styleSheet xmlns="{NS_MAIN}">'
        "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>"
        "<fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>"
        "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
        "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
        "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>"
        "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>"
        "</styleSheet>"
    )


def _worksheet_xml(rows: list[list[object]]) -> str:
    root = ET.Element(f"{{{NS_MAIN}}}worksheet")
    if rows:
        cols_el = ET.SubElement(root, f"{{{NS_MAIN}}}cols")
        widths = _column_widths(rows)
        for index, width in enumerate(widths, start=1):
            ET.SubElement(
                cols_el,
                f"{{{NS_MAIN}}}col",
                min=str(index),
                max=str(index),
                width=str(width),
                customWidth="1",
            )

    sheet_data = ET.SubElement(root, f"{{{NS_MAIN}}}sheetData")
    for row_index, row in enumerate(rows, start=1):
        row_el = ET.SubElement(sheet_data, f"{{{NS_MAIN}}}row", r=str(row_index))
        for col_index, value in enumerate(row):
            if value is None or value == "":
                continue
            cell_ref = f"{column_letter(col_index)}{row_index}"
            cell_el = ET.SubElement(row_el, f"{{{NS_MAIN}}}c", r=cell_ref)
            if _is_number(value):
                ET.SubElement(cell_el, f"{{{NS_MAIN}}}v").text = _number_text(value)
            else:
                cell_el.set("t", "inlineStr")
                inline = ET.SubElement(cell_el, f"{{{NS_MAIN}}}is")
                text = ET.SubElement(inline, f"{{{NS_MAIN}}}t")
                text.text = str(value)
    return _xml_text(root)


def _read_shared_strings(archive: ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in archive.namelist():
        return []
    root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    strings: list[str] = []
    for si in root.findall(f"{{{NS_MAIN}}}si"):
        parts = [node.text or "" for node in si.iter(f"{{{NS_MAIN}}}t")]
        strings.append("".join(parts))
    return strings


def _read_sheet_refs(archive: ZipFile) -> list[tuple[str, str]]:
    root = ET.fromstring(archive.read("xl/workbook.xml"))
    refs: list[tuple[str, str]] = []
    for sheet in root.findall(f".//{{{NS_MAIN}}}sheet"):
        name = sheet.attrib["name"]
        relationship_id = sheet.attrib[f"{{{NS_OFFICE_RELS}}}id"]
        refs.append((name, relationship_id))
    return refs


def _read_workbook_rels(archive: ZipFile) -> dict[str, str]:
    root = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    rels: dict[str, str] = {}
    for rel in root.findall(f"{{{NS_RELS}}}Relationship"):
        rels[rel.attrib["Id"]] = rel.attrib["Target"]
    return rels


def _read_sheet_rows(root: ET.Element, shared_strings: list[str]) -> list[list[str]]:
    rows: list[list[str]] = []
    for row in root.findall(f".//{{{NS_MAIN}}}row"):
        row_values: list[str] = []
        for cell in row.findall(f"{{{NS_MAIN}}}c"):
            index = column_index(cell.attrib["r"])
            while len(row_values) <= index:
                row_values.append("")
            row_values[index] = _cell_value(cell, shared_strings)
        rows.append(row_values)
    return rows


def _cell_value(cell: ET.Element, shared_strings: list[str]) -> str:
    cell_type = cell.attrib.get("t")
    if cell_type == "inlineStr":
        return "".join(node.text or "" for node in cell.iter(f"{{{NS_MAIN}}}t"))

    value_el = cell.find(f"{{{NS_MAIN}}}v")
    if value_el is None or value_el.text is None:
        return ""

    raw = value_el.text
    if cell_type == "s":
        return shared_strings[int(raw)]
    return raw


def _normalize_workbook_target(target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    if target.startswith("xl/"):
        return target
    return f"xl/{target}"


def _column_widths(rows: list[list[object]]) -> list[int]:
    max_cols = max((len(row) for row in rows), default=0)
    widths: list[int] = []
    for col_index in range(max_cols):
        max_len = 0
        for row in rows[:200]:
            if col_index < len(row) and row[col_index] is not None:
                max_len = max(max_len, len(str(row[col_index])))
        widths.append(min(max(max_len + 2, 10), 48))
    return widths


def _safe_sheet_name(name: str) -> str:
    safe = re.sub(r"[\[\]:*?/\\]", "_", name).strip()
    return safe[:31] or "Sheet"


def _is_number(value: object) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _number_text(value: object) -> str:
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _xml_text(root: ET.Element) -> str:
    return '<?xml version="1.0" encoding="UTF-8"?>' + ET.tostring(
        root,
        encoding="unicode",
        short_empty_elements=True,
    )
