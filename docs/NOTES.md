# Accurate 5 Converter Notes

## Current Scope

The first version is a command-line converter:

- Accurate 5 Purchase Order XML export to `.xlsx` template.
- `.xlsx` template back to Accurate 5 XML.
- Shop `.xls` / `.xlsx` Purchase Order report to the Accurate template.
- Shop `.xls` / `.xlsx` Purchase Order report to Accurate item/Barang XML.

`sourcebackup` is ignored because it contains zipped copies of the root samples.

## Shop Report Mapping

PO Bridge detects headers by label, not fixed row number. This is required because the shop report can place `Reorder Qty` on row 5 while `No. Item`, `Keterangan Item`, and `Quantity` are on row 6, or place all headers on the same row.

Active mapping:

- `No. Item` -> `ITEMLINE/ITEMNO`
- `Keterangan Item` -> `ITEMLINE/ITEMOVDESC`
- `Quantity` -> Purchase Order `ITEMLINE/QUANTITY`
- `Reorder Qty` -> Repurchase Order `ITEMLINE/QUANTITY`
- `UNITPRICE` -> `0`

Accurate rejects PO lines with quantity `0`. PO Bridge skips non-positive PO quantities by default and keeps all source rows in `Shop_Source` for audit.

Direct PO XML output:

- `output\shop_purchase-order.xml` uses normal `Quantity`.
- `output\shop_repurchase-order.xml` is generated when `Reorder Qty` has positive values.
- Intermediate templates are stored in `output\work`.

The report date is detected from text such as `Per Tgl. 28 May 2026` and used as the default `PODATE`. The template remains editable, and the CLI supports a manual date override.

Rows like `C19/H19` and `C86/H86` in the sample are treated as report footer/subtotal artifacts and ignored as item rows until the shop confirms their meaning.

`BranchCode` defaults to the reference Accurate XML. When importing into a different Accurate database or branch, use a reference export from that target database or pass a branch-code override.

## Item Import

`item-reference.xml` is used as the item/Barang reference format. The dummy inventory item `1001` is the default clone source.

Generated item rules:

- `ITEMNO` comes from the shop `No. Item`.
- `ITEMDESCRIPTION` comes from the shop `Keterangan Item`.
- `FIRSTPARENTITEM` is set to the generated `ITEMNO`.
- `TRANSACTIONID` is cleared.
- Existing item defaults such as accounts, unit, warehouse, inventory group, and item type are copied from dummy item `1001`.
- Items already present in the item reference XML are skipped by default.

## Difference Calculation

Future rule to confirm with the shop:

`Quantity` may represent ordered or arrived items, while `Reorder Qty` may represent the remaining difference that needs a new Purchase Order because the ordered items did not arrive in full.

This is not active conversion logic yet. For now, PO Bridge uses existing `Reorder Qty` as a repurchase PO source, but it does not calculate ordered-versus-arrived differences.

## Missing Data

The shop report does not currently provide every field needed for a complete Accurate PO import, such as:

- `PONO`
- `VENDORREF`
- `TERMREF`
- ship-to fields
- unit prices

PO Bridge keeps the Accurate XML fields in the template but clears transaction-identifying values from the reference XML (`POID`, `TRANSACTIONID`, `PONO`) to avoid accidentally reusing the sample PO identity.
