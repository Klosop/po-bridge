"""Browser entry points for the converter, run inside Pyodide.

Each function takes uploaded file bytes, runs the same converter code the CLI uses on
Pyodide's in-memory filesystem, and returns JSON: a summary, warnings, and the output
files as base64. Nothing leaves the browser.
"""
from __future__ import annotations

import base64
import json
import shutil
from pathlib import Path

from accurate5_converter.item_format import shop_to_item_xml
from accurate5_converter.shop import (
    count_positive_lines,
    parse_shop_workbook,
    shop_to_template,
    suggest_next_pono,
)
from accurate5_converter.xml_format import template_to_xml, xml_to_template

WORK = Path("/work")


def _reset() -> None:
    shutil.rmtree(WORK, ignore_errors=True)
    (WORK / "in").mkdir(parents=True)
    (WORK / "out").mkdir()


def _put(name: str, data) -> Path:
    path = WORK / "in" / Path(name).name
    path.write_bytes(bytes(data))
    return path


def _check_shop_name(name: str) -> None:
    suffix = Path(name).suffix.lower()
    if suffix == ".xls":
        raise ValueError(
            "Old .xls workbooks can only be read with Microsoft Excel (desktop version). "
            "Open the file in Excel and save it as .xlsx, then try again."
        )
    if suffix != ".xlsx":
        raise ValueError("The shop report must be an .xlsx workbook.")


def _result(summary: dict, warnings: list[str] | None = None) -> str:
    files = [
        {"name": p.name, "size": p.stat().st_size, "b64": base64.b64encode(p.read_bytes()).decode("ascii")}
        for p in sorted((WORK / "out").iterdir())
    ]
    return json.dumps({"ok": True, "summary": summary, "warnings": warnings or [], "files": files})


def _items_summary(parsed) -> dict:
    return {
        "sheet": parsed.sheet_name,
        "reportDate": parsed.report_date,
        "columns": parsed.header_columns,
        "ignoredRows": len(parsed.ignored_rows),
        "items": [
            {
                "row": i.source_row,
                "category": i.category,
                "itemNo": i.item_no,
                "description": i.description,
                "quantity": i.quantity,
                "reorderQty": i.reorder_qty,
            }
            for i in parsed.items
        ],
    }


def _blank(value: str | None) -> str | None:
    value = (value or "").strip()
    return value or None


def run(fn):
    """Wrap an entry point so errors come back as JSON instead of a Python traceback."""
    def wrapper(*args, **kwargs) -> str:
        try:
            return fn(*args, **kwargs)
        except Exception as error:  # noqa: BLE001 - surfaced to the user
            return json.dumps({"ok": False, "error": f"{type(error).__name__}: {error}"})
    return wrapper


@run
def inspect_shop(shop_name: str, shop_bytes) -> str:
    _reset()
    _check_shop_name(shop_name)
    parsed = parse_shop_workbook(_put(shop_name, shop_bytes))
    return _result(_items_summary(parsed))


@run
def purchase_orders(shop_name, shop_bytes, ref_name, ref_bytes, pono, po_date, branch_code) -> str:
    _reset()
    _check_shop_name(shop_name)
    pono = _blank(pono)
    if not pono:
        raise ValueError("Enter a PO number for the purchase order.")
    shop = _put(shop_name, shop_bytes)
    ref = _put(ref_name, ref_bytes)
    out = WORK / "out"
    parsed = parse_shop_workbook(shop)
    common = {"po_date": _blank(po_date), "branch_code": _blank(branch_code), "skip_zero_quantity": True}

    warnings: list[str] = []
    purchase_lines = count_positive_lines(parsed, "quantity")
    shop_to_template(shop, ref, out / "purchase-order_template.xlsx", pono=pono, quantity_source="quantity", **common)
    warnings += [f"Purchase order: {w}" for w in template_to_xml(out / "purchase-order_template.xlsx", out / "purchase-order.xml")]

    repurchase_lines = count_positive_lines(parsed, "reorder_qty")
    repurchase_pono = ""
    if repurchase_lines > 0:
        repurchase_pono = suggest_next_pono(pono)
        if not repurchase_pono:
            raise ValueError("Couldn't derive the repurchase PO number: use a PO number that ends in digits.")
        shop_to_template(shop, ref, out / "repurchase-order_template.xlsx", pono=repurchase_pono, quantity_source="reorder_qty", **common)
        warnings += [f"Repurchase order: {w}" for w in template_to_xml(out / "repurchase-order_template.xlsx", out / "repurchase-order.xml")]

    summary = _items_summary(parsed)
    summary.update(purchaseLines=purchase_lines, purchasePono=pono, repurchaseLines=repurchase_lines, repurchasePono=repurchase_pono)
    return _result(summary, warnings)


@run
def item_master(shop_name, shop_bytes, ref_name, ref_bytes, branch_code, template_item_no, include_existing) -> str:
    _reset()
    _check_shop_name(shop_name)
    shop = _put(shop_name, shop_bytes)
    created = shop_to_item_xml(
        shop,
        _put(ref_name, ref_bytes),
        WORK / "out" / "items.xml",
        branch_code=_blank(branch_code),
        template_item_no=_blank(template_item_no) or "1001",
        skip_existing=not include_existing,
    )
    summary = _items_summary(parse_shop_workbook(shop))
    summary["created"] = created
    return _result(summary)


@run
def xml_to_excel(xml_name, xml_bytes) -> str:
    _reset()
    stem = Path(xml_name).stem
    template = xml_to_template(_put(xml_name, xml_bytes), WORK / "out" / f"{stem}_template.xlsx")
    return _result({"headerFields": len(template.header_fields), "lineFields": len(template.line_fields), "lines": len(template.lines)})


@run
def excel_to_xml(xlsx_name, xlsx_bytes, branch_code) -> str:
    _reset()
    stem = Path(xlsx_name).stem.removesuffix("_template")
    warnings = template_to_xml(_put(xlsx_name, xlsx_bytes), WORK / "out" / f"{stem}.xml", branch_code=_blank(branch_code))
    return _result({}, warnings)
