from __future__ import annotations

import argparse
from pathlib import Path
import sys

from .item_format import shop_to_item_xml
from .shop import count_positive_lines, parse_shop_workbook, shop_to_template, suggest_next_pono
from .xml_format import template_to_xml, xml_to_template


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="accurate5_converter")
    subparsers = parser.add_subparsers(dest="command", required=True)

    xml_to_template_parser = subparsers.add_parser(
        "xml-to-template",
        help="Convert an Accurate 5 Purchase Order XML export into an XLSX template.",
    )
    xml_to_template_parser.add_argument("xml")
    xml_to_template_parser.add_argument("output")

    template_to_xml_parser = subparsers.add_parser(
        "template-to-xml",
        help="Convert an Accurate 5 XLSX template back into Accurate XML.",
    )
    template_to_xml_parser.add_argument("template")
    template_to_xml_parser.add_argument("output")
    template_to_xml_parser.add_argument("--branch-code", help="Override NMEXML BranchCode for the output XML.")

    shop_parser = subparsers.add_parser(
        "shop",
        help="Convert this shop's PO workbook into the Accurate 5 XLSX template.",
    )
    shop_parser.add_argument("shop_workbook")
    shop_parser.add_argument("--reference-xml", required=True)
    shop_parser.add_argument("--output", required=True)
    shop_parser.add_argument("--po-date", help="Override PODATE, e.g. 2026-05-28.")
    shop_parser.add_argument("--pono", help="Set PONO. If omitted, PONO stays blank for manual entry.")
    shop_parser.add_argument("--branch-code", help="Override NMEXML BranchCode for the target Accurate database/branch.")
    shop_parser.add_argument(
        "--skip-zero-quantity",
        action="store_true",
        help=argparse.SUPPRESS,
    )
    shop_parser.add_argument(
        "--include-zero-quantity",
        action="store_true",
        help="Include PO lines where the selected shop quantity is <= 0. Not recommended for Accurate import.",
    )
    shop_parser.add_argument(
        "--quantity-source",
        choices=("quantity", "reorder_qty"),
        default="quantity",
        help="Shop quantity column to map to Accurate QUANTITY. Default: quantity.",
    )

    shop_po_xmls_parser = subparsers.add_parser(
        "shop-po-xmls",
        help="Generate shop purchase and optional repurchase Accurate PO XML files.",
    )
    shop_po_xmls_parser.add_argument("shop_workbook")
    shop_po_xmls_parser.add_argument("--reference-xml", required=True)
    shop_po_xmls_parser.add_argument("--purchase-template", required=True)
    shop_po_xmls_parser.add_argument("--purchase-xml", required=True)
    shop_po_xmls_parser.add_argument("--purchase-pono", required=True)
    shop_po_xmls_parser.add_argument("--repurchase-template")
    shop_po_xmls_parser.add_argument("--repurchase-xml")
    shop_po_xmls_parser.add_argument("--repurchase-pono")
    shop_po_xmls_parser.add_argument("--po-date", help="Override PODATE, e.g. 2026-05-28.")
    shop_po_xmls_parser.add_argument(
        "--branch-code",
        help="Override NMEXML BranchCode for the target Accurate database/branch.",
    )

    shop_items_parser = subparsers.add_parser(
        "shop-items",
        help="Generate Accurate item/Barang XML from this shop's PO workbook.",
    )
    shop_items_parser.add_argument("shop_workbook")
    shop_items_parser.add_argument("--item-reference-xml", required=True)
    shop_items_parser.add_argument("--output", required=True)
    shop_items_parser.add_argument("--branch-code", help="Override NMEXML BranchCode for the target Accurate database/branch.")
    shop_items_parser.add_argument(
        "--template-item-no",
        default="1001",
        help="Item number in the reference XML to clone as defaults. Default: 1001.",
    )
    shop_items_parser.add_argument(
        "--include-existing",
        action="store_true",
        help="Generate items even if their ITEMNO already exists in the item reference XML.",
    )

    inspect_parser = subparsers.add_parser(
        "inspect-shop",
        help="Inspect how PO Bridge will parse a shop workbook.",
    )
    inspect_parser.add_argument("shop_workbook")

    args = parser.parse_args(argv)

    if args.command == "xml-to-template":
        template = xml_to_template(args.xml, args.output)
        print(
            f"Wrote {args.output}: "
            f"{len(template.header_fields)} header fields, {len(template.line_fields)} line fields, "
            f"{len(template.lines)} line(s)."
        )
        return 0

    if args.command == "template-to-xml":
        warnings = template_to_xml(args.template, args.output, branch_code=args.branch_code)
        print(f"Wrote {args.output}.")
        _print_warnings(warnings)
        return 0

    if args.command == "shop":
        result = shop_to_template(
            args.shop_workbook,
            args.reference_xml,
            args.output,
            po_date=args.po_date,
            pono=args.pono,
            branch_code=args.branch_code,
            skip_zero_quantity=not args.include_zero_quantity,
            quantity_source=args.quantity_source,
        )
        print(
            f"Wrote {args.output}: parsed {len(result.items)} item row(s) "
            f"from {Path(args.shop_workbook).name}."
        )
        if result.report_date:
            print(f"Detected report date: {result.report_date}")
        if result.ignored_rows:
            print(f"Ignored {len(result.ignored_rows)} non-item row(s); see Shop_IgnoredRows.")
        return 0

    if args.command == "shop-po-xmls":
        result = parse_shop_workbook(args.shop_workbook)
        purchase_line_count = count_positive_lines(result, "quantity")
        shop_to_template(
            args.shop_workbook,
            args.reference_xml,
            args.purchase_template,
            po_date=args.po_date,
            pono=args.purchase_pono,
            branch_code=args.branch_code,
            skip_zero_quantity=True,
            quantity_source="quantity",
        )
        purchase_warnings = template_to_xml(args.purchase_template, args.purchase_xml)
        print(f"Wrote {args.purchase_xml}: {purchase_line_count} purchase line(s).")
        _print_warnings(purchase_warnings)

        repurchase_line_count = count_positive_lines(result, "reorder_qty")
        if repurchase_line_count <= 0:
            print("No repurchase XML written: Reorder Qty has no positive rows.")
            return 0

        repurchase_template = args.repurchase_template
        repurchase_xml = args.repurchase_xml
        if not repurchase_template or not repurchase_xml:
            raise ValueError("repurchase template and XML paths are required when Reorder Qty has positive rows")

        repurchase_pono = args.repurchase_pono or suggest_next_pono(args.purchase_pono)
        if not repurchase_pono:
            raise ValueError("repurchase PONO is required when Reorder Qty has positive rows")

        shop_to_template(
            args.shop_workbook,
            args.reference_xml,
            repurchase_template,
            po_date=args.po_date,
            pono=repurchase_pono,
            branch_code=args.branch_code,
            skip_zero_quantity=True,
            quantity_source="reorder_qty",
        )
        repurchase_warnings = template_to_xml(repurchase_template, repurchase_xml)
        print(f"Wrote {repurchase_xml}: {repurchase_line_count} repurchase line(s), PONO {repurchase_pono}.")
        _print_warnings(repurchase_warnings)
        return 0

    if args.command == "shop-items":
        created_count = shop_to_item_xml(
            args.shop_workbook,
            args.item_reference_xml,
            args.output,
            branch_code=args.branch_code,
            template_item_no=args.template_item_no,
            skip_existing=not args.include_existing,
        )
        print(f"Wrote {args.output}: generated {created_count} item(s).")
        return 0

    if args.command == "inspect-shop":
        result = parse_shop_workbook(args.shop_workbook)
        print(f"Sheet: {result.sheet_name}")
        print(f"Detected columns: {_format_columns(result.header_columns)}")
        print(f"Detected report date: {result.report_date or '(none)'}")
        print(f"Item rows: {len(result.items)}")
        print(f"Ignored non-item rows: {len(result.ignored_rows)}")
        if result.items:
            first = result.items[0]
            print(
                "First item: "
                f"row {first.source_row}, {first.item_no}, qty {first.quantity}, "
                f"reorder {first.reorder_qty or '(blank)'}"
            )
        return 0

    parser.error("unknown command")
    return 2


def _print_warnings(warnings: list[str]) -> None:
    if not warnings:
        return
    print("Warnings:")
    for warning in warnings:
        print(f"- {warning}")


def _format_columns(columns: dict[str, int]) -> str:
    parts = [f"{name}={_col_letter(index)}" for name, index in sorted(columns.items())]
    return ", ".join(parts)


def _col_letter(index: int) -> str:
    value = ""
    index += 1
    while index:
        index, remainder = divmod(index - 1, 26)
        value = chr(65 + remainder) + value
    return value


if __name__ == "__main__":
    sys.exit(main())
