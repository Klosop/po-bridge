"""Native Windows prototype UI for Accurate 5 Converter."""

from __future__ import annotations

from pathlib import Path
import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import traceback
import xml.etree.ElementTree as ET

from accurate5_converter.item_format import shop_to_item_xml
from accurate5_converter.shop import (
    count_positive_lines,
    parse_shop_workbook,
    shop_to_template,
    suggest_next_pono,
)
from accurate5_converter.xml_format import template_to_xml, xml_to_template


APP_TITLE = "Accurate Companion [Prototype] by rizen"


class ConverterApp(ttk.Frame):
    def __init__(self, root: tk.Tk) -> None:
        super().__init__(root, padding=10)
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("920x660")
        self.root.minsize(820, 560)
        self.pack(fill="both", expand=True)

        self.app_root = app_root()
        self.output_dir = self.app_root / "output"
        self.work_dir = self.output_dir / "work"

        self._build_vars()
        self._build_ui()
        self.log("Ready.")

    def _build_vars(self) -> None:
        default_shop = find_default_file(self.app_root, ("*.xlsx", "*.xls"))
        default_po_xml = find_default_xml(self.app_root, exclude_names={"item-reference.xml"})
        default_item_xml = self.app_root / "item-reference.xml"
        if not default_item_xml.is_file():
            default_item_xml = None

        default_branch = read_branch_code(default_item_xml) or read_branch_code(default_po_xml)

        self.shop_path = tk.StringVar(value=str(default_shop) if default_shop else "")
        self.po_reference_xml = tk.StringVar(value=str(default_po_xml) if default_po_xml else "")
        self.item_reference_xml = tk.StringVar(value=str(default_item_xml) if default_item_xml else "")
        self.branch_code = tk.StringVar(value=default_branch)
        self.purchase_pono = tk.StringVar(value="1000")
        self.repurchase_pono = tk.StringVar(value=suggest_next_pono("1000"))
        self.output_folder = tk.StringVar(value=str(self.output_dir))
        self.template_item_no = tk.StringVar(value="1001")

        self.accurate_xml_input = tk.StringVar(value=str(default_po_xml) if default_po_xml else "")
        self.accurate_template_output = tk.StringVar(
            value=str(self.work_dir / "accurate_template.xlsx")
        )
        self.template_xml_input = tk.StringVar(
            value=str(self.work_dir / "shop_purchase-order_template.xlsx")
        )
        self.template_xml_output = tk.StringVar(value=str(self.output_dir / "accurate_import.xml"))

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)
        self.rowconfigure(1, weight=0)

        notebook = ttk.Notebook(self)
        notebook.grid(row=0, column=0, sticky="nsew")

        purchase_tab = ttk.Frame(notebook, padding=12)
        items_tab = ttk.Frame(notebook, padding=12)
        tools_tab = ttk.Frame(notebook, padding=12)
        log_tab = ttk.Frame(notebook, padding=12)

        notebook.add(purchase_tab, text="Shop Purchase Orders")
        notebook.add(items_tab, text="Shop Items")
        notebook.add(tools_tab, text="Accurate Templates")
        notebook.add(log_tab, text="Log")

        self._build_purchase_tab(purchase_tab)
        self._build_items_tab(items_tab)
        self._build_tools_tab(tools_tab)
        self._build_log_tab(log_tab)

        actions = ttk.Frame(self)
        actions.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        actions.columnconfigure(0, weight=1)
        ttk.Button(actions, text="Open Output Folder", command=self.open_output_folder).grid(
            row=0, column=1, padx=(8, 0)
        )
        ttk.Button(actions, text="Exit", command=self.root.destroy).grid(row=0, column=2, padx=(8, 0))

    def _build_purchase_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        self._path_row(parent, 0, "Shop workbook", self.shop_path, [("Excel files", "*.xlsx *.xls")])
        self._path_row(parent, 1, "PO reference XML", self.po_reference_xml, [("XML files", "*.xml")])
        self._folder_row(parent, 2, "Output folder", self.output_folder)
        self._entry_row(parent, 3, "BranchCode override", self.branch_code)
        self._entry_row(parent, 4, "Purchase Order PONO", self.purchase_pono)
        self._entry_row(parent, 5, "Repurchase Order PONO", self.repurchase_pono)

        self.purchase_pono.trace_add("write", self._update_repurchase_pono)

        info = ttk.Label(
            parent,
            text=(
                "Generates purchase XML from Quantity and repurchase XML from Reorder Qty. "
                "Rows with quantity <= 0 are skipped for Accurate import."
            ),
            wraplength=760,
        )
        info.grid(row=6, column=0, columnspan=3, sticky="w", pady=(12, 6))

        ttk.Button(
            parent,
            text="Generate Purchase Order XMLs",
            command=self.generate_purchase_orders,
        ).grid(row=7, column=0, columnspan=3, sticky="ew", pady=(6, 0))

    def _build_items_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        self._path_row(parent, 0, "Shop workbook", self.shop_path, [("Excel files", "*.xlsx *.xls")])
        self._path_row(parent, 1, "Item reference XML", self.item_reference_xml, [("XML files", "*.xml")])
        self._folder_row(parent, 2, "Output folder", self.output_folder)
        self._entry_row(parent, 3, "BranchCode override", self.branch_code)
        self._entry_row(parent, 4, "Template item no", self.template_item_no)

        info = ttk.Label(
            parent,
            text="Generates item XML using the selected reference item format. Default template item is 1001.",
            wraplength=760,
        )
        info.grid(row=5, column=0, columnspan=3, sticky="w", pady=(12, 6))

        ttk.Button(parent, text="Generate Item XML", command=self.generate_items).grid(
            row=6, column=0, columnspan=3, sticky="ew", pady=(6, 0)
        )

    def _build_tools_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        xml_frame = ttk.LabelFrame(parent, text="Accurate XML -> Excel Template", padding=10)
        xml_frame.grid(row=0, column=0, sticky="ew")
        xml_frame.columnconfigure(1, weight=1)
        self._path_row(xml_frame, 0, "XML input", self.accurate_xml_input, [("XML files", "*.xml")])
        self._save_row(
            xml_frame,
            1,
            "Template output",
            self.accurate_template_output,
            [("Excel files", "*.xlsx")],
        )
        ttk.Button(xml_frame, text="Create Template", command=self.create_accurate_template).grid(
            row=2, column=0, columnspan=3, sticky="ew", pady=(8, 0)
        )

        tx_frame = ttk.LabelFrame(parent, text="Excel Template -> Accurate XML", padding=10)
        tx_frame.grid(row=1, column=0, sticky="ew", pady=(14, 0))
        tx_frame.columnconfigure(1, weight=1)
        self._path_row(tx_frame, 0, "Template input", self.template_xml_input, [("Excel files", "*.xlsx")])
        self._save_row(
            tx_frame,
            1,
            "XML output",
            self.template_xml_output,
            [("XML files", "*.xml")],
        )
        self._entry_row(tx_frame, 2, "BranchCode override", self.branch_code)
        ttk.Button(tx_frame, text="Create XML", command=self.create_xml_from_template).grid(
            row=3, column=0, columnspan=3, sticky="ew", pady=(8, 0)
        )

    def _build_log_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)
        self.log_text = tk.Text(parent, height=16, wrap="word")
        self.log_text.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(parent, orient="vertical", command=self.log_text.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=scroll.set)

    def _path_row(
        self,
        parent: ttk.Frame,
        row: int,
        label: str,
        variable: tk.StringVar,
        filetypes: list[tuple[str, str]],
    ) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(parent, textvariable=variable).grid(row=row, column=1, sticky="ew", padx=(8, 8))
        ttk.Button(
            parent,
            text="Browse",
            command=lambda: self.browse_open(variable, filetypes),
        ).grid(row=row, column=2, sticky="e")

    def _save_row(
        self,
        parent: ttk.Frame,
        row: int,
        label: str,
        variable: tk.StringVar,
        filetypes: list[tuple[str, str]],
    ) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(parent, textvariable=variable).grid(row=row, column=1, sticky="ew", padx=(8, 8))
        ttk.Button(
            parent,
            text="Browse",
            command=lambda: self.browse_save(variable, filetypes),
        ).grid(row=row, column=2, sticky="e")

    def _folder_row(self, parent: ttk.Frame, row: int, label: str, variable: tk.StringVar) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(parent, textvariable=variable).grid(row=row, column=1, sticky="ew", padx=(8, 8))
        ttk.Button(parent, text="Browse", command=lambda: self.browse_folder(variable)).grid(
            row=row, column=2, sticky="e"
        )

    def _entry_row(self, parent: ttk.Frame, row: int, label: str, variable: tk.StringVar) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(parent, textvariable=variable).grid(row=row, column=1, columnspan=2, sticky="ew", padx=(8, 0))

    def browse_open(self, variable: tk.StringVar, filetypes: list[tuple[str, str]]) -> None:
        path = filedialog.askopenfilename(filetypes=filetypes)
        if path:
            variable.set(path)

    def browse_save(self, variable: tk.StringVar, filetypes: list[tuple[str, str]]) -> None:
        path = filedialog.asksaveasfilename(filetypes=filetypes)
        if path:
            variable.set(path)

    def browse_folder(self, variable: tk.StringVar) -> None:
        path = filedialog.askdirectory()
        if path:
            variable.set(path)

    def generate_purchase_orders(self) -> None:
        try:
            shop = require_path(self.shop_path.get(), "Shop workbook")
            reference_xml = require_path(self.po_reference_xml.get(), "PO reference XML")
            output_dir = Path(self.output_folder.get()).resolve()
            work_dir = output_dir / "work"
            output_dir.mkdir(parents=True, exist_ok=True)
            work_dir.mkdir(parents=True, exist_ok=True)

            purchase_pono = self.purchase_pono.get().strip()
            repurchase_pono = self.repurchase_pono.get().strip()
            if not purchase_pono:
                raise ValueError("Purchase Order PONO is required.")
            if not repurchase_pono:
                raise ValueError("Repurchase Order PONO is required.")

            branch = self.branch_code.get().strip() or None
            result = parse_shop_workbook(shop)
            purchase_lines = count_positive_lines(result, "quantity")
            repurchase_lines = count_positive_lines(result, "reorder_qty")

            purchase_template = work_dir / "shop_purchase-order_template.xlsx"
            repurchase_template = work_dir / "shop_repurchase-order_template.xlsx"
            purchase_xml = output_dir / "shop_purchase-order.xml"
            repurchase_xml = output_dir / "shop_repurchase-order.xml"

            shop_to_template(
                shop,
                reference_xml,
                purchase_template,
                pono=purchase_pono,
                branch_code=branch,
                skip_zero_quantity=True,
                quantity_source="quantity",
            )
            purchase_warnings = template_to_xml(purchase_template, purchase_xml)

            if repurchase_lines > 0:
                shop_to_template(
                    shop,
                    reference_xml,
                    repurchase_template,
                    pono=repurchase_pono,
                    branch_code=branch,
                    skip_zero_quantity=True,
                    quantity_source="reorder_qty",
                )
                repurchase_warnings = template_to_xml(repurchase_template, repurchase_xml)
            else:
                repurchase_warnings = []
                repurchase_xml = None

            self.log(f"Purchase XML: {purchase_xml} ({purchase_lines} lines)")
            if repurchase_xml:
                self.log(f"Repurchase XML: {repurchase_xml} ({repurchase_lines} lines)")
            else:
                self.log("Repurchase XML not generated: no positive Reorder Qty rows.")
            self._log_warnings(purchase_warnings + repurchase_warnings)
            messagebox.showinfo(APP_TITLE, "Purchase Order XML generation complete.")
        except Exception as exc:
            self.show_error(exc)

    def generate_items(self) -> None:
        try:
            shop = require_path(self.shop_path.get(), "Shop workbook")
            item_reference_xml = require_path(self.item_reference_xml.get(), "Item reference XML")
            output_dir = Path(self.output_folder.get()).resolve()
            output_dir.mkdir(parents=True, exist_ok=True)
            output_xml = output_dir / "shop_items.xml"
            count = shop_to_item_xml(
                shop,
                item_reference_xml,
                output_xml,
                branch_code=self.branch_code.get().strip() or None,
                template_item_no=self.template_item_no.get().strip() or "1001",
            )
            self.log(f"Item XML: {output_xml} ({count} items)")
            messagebox.showinfo(APP_TITLE, "Item XML generation complete.")
        except Exception as exc:
            self.show_error(exc)

    def create_accurate_template(self) -> None:
        try:
            xml_input = require_path(self.accurate_xml_input.get(), "XML input")
            output = Path(self.accurate_template_output.get()).resolve()
            output.parent.mkdir(parents=True, exist_ok=True)
            template = xml_to_template(xml_input, output)
            self.log(
                f"Template: {output} "
                f"({len(template.header_fields)} header fields, {len(template.lines)} lines)"
            )
            messagebox.showinfo(APP_TITLE, "Template created.")
        except Exception as exc:
            self.show_error(exc)

    def create_xml_from_template(self) -> None:
        try:
            template_input = require_path(self.template_xml_input.get(), "Template input")
            output = Path(self.template_xml_output.get()).resolve()
            output.parent.mkdir(parents=True, exist_ok=True)
            warnings = template_to_xml(
                template_input,
                output,
                branch_code=self.branch_code.get().strip() or None,
            )
            self.log(f"Accurate XML: {output}")
            self._log_warnings(warnings)
            messagebox.showinfo(APP_TITLE, "XML created.")
        except Exception as exc:
            self.show_error(exc)

    def open_output_folder(self) -> None:
        output_dir = Path(self.output_folder.get() or self.output_dir).resolve()
        output_dir.mkdir(parents=True, exist_ok=True)
        os.startfile(output_dir)

    def _update_repurchase_pono(self, *_: object) -> None:
        suggestion = suggest_next_pono(self.purchase_pono.get())
        if suggestion:
            self.repurchase_pono.set(suggestion)

    def _log_warnings(self, warnings: list[str]) -> None:
        for warning in warnings:
            self.log(f"Warning: {warning}")

    def log(self, message: str) -> None:
        if not hasattr(self, "log_text"):
            return
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")

    def show_error(self, exc: Exception) -> None:
        self.log(f"Error: {exc}")
        self.log(traceback.format_exc())
        messagebox.showerror(APP_TITLE, str(exc))


def app_root() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[1]


def find_default_file(root: Path, patterns: tuple[str, ...]) -> Path | None:
    for pattern in patterns:
        for path in root.glob(pattern):
            if path.is_file() and not path.name.startswith("~$"):
                return path
    return None


def find_default_xml(root: Path, exclude_names: set[str] | None = None) -> Path | None:
    exclude_names = exclude_names or set()
    for path in root.glob("*.xml"):
        if path.name in exclude_names:
            continue
        lower = path.name.lower()
        if "_log" in lower or lower.endswith("_log.xml"):
            continue
        return path
    return None


def read_branch_code(path: Path | str | None) -> str:
    if not path:
        return ""
    path = Path(path)
    if not path.is_file():
        return ""
    try:
        return ET.parse(path).getroot().attrib.get("BranchCode", "")
    except (ET.ParseError, OSError):
        return ""


def require_path(value: str, label: str) -> Path:
    path = Path(value.strip().strip('"')).resolve()
    if not path.exists():
        raise FileNotFoundError(f"{label} not found: {path}")
    return path


def main() -> None:
    root = tk.Tk()
    try:
        style = ttk.Style(root)
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except tk.TclError:
        pass
    ConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
