"""Accurate 5 item/Barang XML generation from shop workbooks."""

from __future__ import annotations

from copy import deepcopy
from pathlib import Path
import xml.etree.ElementTree as ET

from .shop import ShopParseResult, parse_shop_workbook


def shop_to_item_xml(
    shop_path: str | Path,
    item_reference_xml: str | Path,
    output_xml: str | Path,
    branch_code: str | None = None,
    template_item_no: str = "1001",
    skip_existing: bool = True,
) -> int:
    parse_result = parse_shop_workbook(shop_path)
    return write_items_from_shop(
        parse_result,
        item_reference_xml,
        output_xml,
        branch_code=branch_code,
        template_item_no=template_item_no,
        skip_existing=skip_existing,
    )


def write_items_from_shop(
    parse_result: ShopParseResult,
    item_reference_xml: str | Path,
    output_xml: str | Path,
    branch_code: str | None = None,
    template_item_no: str = "1001",
    skip_existing: bool = True,
) -> int:
    reference_root = ET.parse(item_reference_xml).getroot()
    if reference_root.tag != "NMEXML":
        raise ValueError("expected item reference XML root element NMEXML")

    reference_transactions = _first_child(reference_root, "TRANSACTIONS")
    reference_items = [child for child in reference_transactions if child.tag == "ITEM"]
    if not reference_items:
        raise ValueError("item reference XML must contain at least one ITEM")

    template_item = _select_template_item(reference_items, template_item_no)
    existing_item_nos = {
        (item.findtext("ITEMNO") or "").strip()
        for item in reference_items
        if (item.findtext("ITEMNO") or "").strip()
    }

    root = ET.Element(
        "NMEXML",
        {
            "EximID": reference_root.attrib.get("EximID", "6"),
            "BranchCode": _selected_branch_code(reference_root, branch_code),
            "ACCOUNTANTCOPYID": reference_root.attrib.get("ACCOUNTANTCOPYID", ""),
        },
    )
    transactions = ET.SubElement(
        root,
        "TRANSACTIONS",
        {"OnError": reference_transactions.attrib.get("OnError", "CONTINUE")},
    )

    seen: set[str] = set()
    created_count = 0
    for shop_item in parse_result.items:
        item_no = shop_item.item_no.strip()
        if not item_no or item_no in seen:
            continue
        seen.add(item_no)
        if skip_existing and item_no in existing_item_nos:
            continue

        item = deepcopy(template_item)
        item.attrib["operation"] = item.attrib.get("operation", "Add")
        item.attrib["REQUESTID"] = item.attrib.get("REQUESTID", "1")
        _set_text(item, "TRANSACTIONID", "")
        _set_text(item, "ITEMNO", item_no)
        _set_text(item, "ITEMDESCRIPTION", shop_item.description)
        _set_text(item, "FIRSTPARENTITEM", item_no)
        transactions.append(item)
        created_count += 1

    xml_text = '<?xml version="1.0"?>\n' + ET.tostring(
        root,
        encoding="unicode",
        short_empty_elements=True,
    )
    Path(output_xml).write_text(xml_text + "\n", encoding="utf-8")
    return created_count


def _select_template_item(items: list[ET.Element], template_item_no: str) -> ET.Element:
    for item in items:
        if (item.findtext("ITEMNO") or "").strip() == template_item_no:
            return item

    for item in items:
        if (item.findtext("ITEMTYPE") or "").strip().lower() == "inventory":
            return item

    return items[0]


def _selected_branch_code(root: ET.Element, branch_code: str | None) -> str:
    if branch_code is not None and branch_code.strip():
        return branch_code.strip()
    return root.attrib.get("BranchCode", "")


def _first_child(parent: ET.Element, tag_name: str) -> ET.Element:
    for child in parent:
        if child.tag == tag_name:
            return child
    raise ValueError(f"expected {tag_name} under {parent.tag}")


def _set_text(parent: ET.Element, tag_name: str, value: str) -> None:
    child = parent.find(tag_name)
    if child is None:
        child = ET.SubElement(parent, tag_name)
    child.text = value if value != "" else None
