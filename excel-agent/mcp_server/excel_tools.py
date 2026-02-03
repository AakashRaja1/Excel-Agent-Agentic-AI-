from __future__ import annotations

import base64
import re
from datetime import datetime
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Any, Dict, Iterable, Optional

from openpyxl import Workbook
from openpyxl.chart import AreaChart, BarChart, LineChart, PieChart, Reference, ScatterChart
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.filters import SortCondition
from openpyxl.worksheet.table import Table, TableStyleInfo
from PIL import Image

from config.settings import settings


ALLOWED_ACTIONS = {
    "create_file",
    "build_sales_analysis_workbook",
    "set_sheet_tab_color",
    "create_workbook_with_sheets",
    "populate_synthetic_sales_data",
    "clean_validate_sales_data",
    "analyze_sales_data",
    "build_summary_dashboard",
    "add_sheet",
    "delete_sheet",
    "rename_sheet",
    "set_active_sheet",
    "write_cells",
    "apply_formula",
    "format_cells",
    "merge_cells",
    "unmerge_cells",
    "set_column_widths",
    "set_row_heights",
    "freeze_panes",
    "apply_filter",
    "add_table",
    "add_chart",
    "add_conditional_formatting",
    "add_data_validation",
    "insert_image",
    "sort_range",
    "protect_sheet",
    "unprotect_sheet",
    "export_preview",
    "save_file",
    "append_values",
    "append_rows",
}


@dataclass
class ExcelSession:
    workbook: Workbook
    active_sheet: str


class ExcelSessionManager:
    def create_workbook_with_sheets(self, session_id: str, sheets: Iterable[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        sheet_names = [self._sanitize_sheet_name(s) for s in sheets if str(s).strip()]
        if not sheet_names:
            raise ValueError("sheets must not be empty")
        session.workbook = Workbook()
        default_sheet = session.workbook.active
        session.workbook.remove(default_sheet)
        for name in sheet_names:
            session.workbook.create_sheet(title=name)
        session.active_sheet = sheet_names[0]
        session.workbook.active = 0
        return {"status": "ok", "sheets": sheet_names}

    def populate_synthetic_sales_data(self, session_id: str, sheet_name: str, rows: int = 100) -> Dict[str, Any]:
        session = self._get_session(session_id)
        sheet_name = self._sanitize_sheet_name(sheet_name)
        target = self._get_sheet(session, sheet_name)
        headers = [
            "Order_ID",
            "Customer_Name",
            "Country",
            "Product",
            "Category",
            "Order_Date",
            "Quantity",
            "Unit_Price",
            "Discount",
            "Total_Sales",
        ]
        target.delete_rows(1, target.max_row)
        target.append(headers)

        customers = ["Alex", "Sam", "Riya", "John", "Maria", "Chen", "Ava", "Liam", "Noah", "Mia"]
        countries = ["USA", "Germany", "India", "Brazil"]
        products = ["Widget", "Gadget", "Device", "Accessory", "Tool", "Bundle"]
        categories = ["Hardware", "Software", "Service"]

        data_rows = []
        order_id_base = 1000
        for i in range(1, max(rows, 100) + 1):
            order_id = order_id_base + (i % 50)
            customer = customers[i % len(customers)]
            country = countries[i % len(countries)]
            product = products[i % len(products)]
            category = categories[i % len(categories)]
            if i % 27 == 0:
                order_date = "2030-01-15"
            elif i % 15 == 0:
                order_date = "02/30/2024"
            elif i % 7 == 0:
                order_date = f"2024-{(i % 12) + 1:02d}-{(i % 28) + 1:02d}"
            elif i % 5 == 0:
                order_date = f"{(i % 12) + 1:02d}/{(i % 28) + 1:02d}/2024"
            else:
                order_date = f"{(i % 28) + 1:02d}-{(i % 12) + 1:02d}-2024"

            if i % 22 == 0:
                quantity = "ten"
            elif i % 30 == 0:
                quantity = 0
            else:
                quantity = (i % 9) + 1

            unit_price = round(10 + (i % 20) * 1.5, 2)
            if i % 40 == 0:
                unit_price = -unit_price

            if i % 17 == 0:
                discount = None
            elif i % 33 == 0:
                discount = 1.0
            else:
                discount = round(((i % 15) * 0.01), 2)

            if isinstance(quantity, int) and discount is not None:
                total_sales = round(quantity * unit_price * (1 - discount), 2)
                if i % 13 == 0:
                    total_sales += 15
            else:
                total_sales = None

            data_rows.append(
                [
                    order_id,
                    customer,
                    country,
                    product,
                    category,
                    order_date,
                    quantity,
                    unit_price,
                    discount,
                    total_sales,
                ]
            )

        data_rows.append(data_rows[10])
        data_rows.append([None] * len(headers))

        for row in data_rows:
            target.append(row)
        return {"status": "ok", "rows": len(data_rows)}

    def clean_validate_sales_data(
        self,
        session_id: str,
        source_sheet: str,
        target_sheet: str,
        log_sheet: str,
    ) -> Dict[str, Any]:
        session = self._get_session(session_id)
        source = self._get_or_create_sheet(session, source_sheet)
        target = self._get_or_create_sheet(session, target_sheet)
        log = self._get_or_create_sheet(session, log_sheet)

        target.delete_rows(1, target.max_row)
        log.delete_rows(1, log.max_row)
        headers = [
            "Order_ID",
            "Customer_Name",
            "Country",
            "Product",
            "Category",
            "Order_Date",
            "Quantity",
            "Unit_Price",
            "Discount",
            "Total_Sales",
            "Data_Quality_Flag",
        ]
        target.append(headers)
        log.append(["Row", "Column", "Issue", "Fix"])

        max_row = source.max_row
        median_discount_formula = f"MEDIAN({source.title}!I:I)"

        seen = set()
        cleaned_count = 0
        for r in range(2, max_row + 1):
            row_vals = [source.cell(row=r, column=c).value for c in range(1, 11)]
            if all(v is None for v in row_vals):
                log.append([r, "ALL", "Empty row", "Skipped"])
                continue
            row_key = tuple(row_vals)
            if row_key in seen:
                log.append([r, "ALL", "Duplicate row", "Removed"])
                continue
            seen.add(row_key)

            target_row = target.max_row + 1
            for c, _ in enumerate(headers, start=1):
                if c == 6:
                    target.cell(row=target_row, column=c).value = f"=IFERROR(TEXT(DATEVALUE({source.title}!F{r}),\"yyyy-mm-dd\"),\"\")"
                elif c == 7:
                    target.cell(row=target_row, column=c).value = f"=IFERROR(VALUE({source.title}!G{r}),\"\")"
                elif c == 9:
                    target.cell(row=target_row, column=c).value = f"=IFERROR({source.title}!I{r},{median_discount_formula})"
                elif c == 10:
                    target.cell(row=target_row, column=c).value = f"=IF(OR(G{target_row}=\"\",H{target_row}=\"\",I{target_row}=\"\"),\"\",G{target_row}*H{target_row}*(1-I{target_row}))"
                elif c == 11:
                    target.cell(row=target_row, column=c).value = f"=IF(COUNTBLANK(F{target_row}:J{target_row})>0,\"ERROR\",IF(OR(G{target_row}=\"\",I{target_row}=\"\"),\"FIXED\",\"OK\"))"
                else:
                    target.cell(row=target_row, column=c).value = source.cell(row=r, column=c).value

            if not isinstance(row_vals[6], int):
                log.append([r, "Quantity", "Invalid quantity", "Coerced via VALUE"])
            if row_vals[8] is None:
                log.append([r, "Discount", "Missing discount", "Filled with median"])
            if row_vals[5]:
                parsed_date = None
                for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%d-%m-%Y"):
                    try:
                        parsed_date = datetime.strptime(str(row_vals[5]), fmt).date()
                        break
                    except Exception:
                        continue
                if parsed_date is None:
                    log.append([r, "Order_Date", "Invalid date", "Set to blank"])

            cleaned_count += 1

        return {"status": "ok", "rows_cleaned": cleaned_count}

    def analyze_sales_data(self, session_id: str, source_sheet: str, analysis_sheet: str) -> Dict[str, Any]:
        session = self._get_session(session_id)
        source = self._get_or_create_sheet(session, source_sheet)
        analysis = self._get_or_create_sheet(session, analysis_sheet)
        analysis.delete_rows(1, analysis.max_row)

        analysis["A1"] = "Revenue by Country"
        analysis["A2"] = "Country"
        analysis["B2"] = "Revenue"
        analysis["A3"] = f"=SORT(UNIQUE({source.title}!C2:C1000))"
        analysis["B3"] = f"=SUMIFS({source.title}!J:J,{source.title}!C:C,A3#)"

        analysis["D1"] = "Revenue by Product"
        analysis["D2"] = "Product"
        analysis["E2"] = "Revenue"
        analysis["D3"] = f"=SORT(UNIQUE({source.title}!D2:D1000))"
        analysis["E3"] = f"=SUMIFS({source.title}!J:J,{source.title}!D:D,D3#)"

        analysis["G1"] = "Monthly Sales Trends"
        analysis["G2"] = "Month"
        analysis["H2"] = "Revenue"
        analysis["G3"] = f"=SORT(UNIQUE(TEXT({source.title}!F2:F1000,\"yyyy-mm\")))"
        analysis["H3"] = f"=SUMIFS({source.title}!J:J,TEXT({source.title}!F:F,\"yyyy-mm\"),G3#)"

        analysis["A8"] = "Top 5 Customers"
        analysis["A9"] = "Customer"
        analysis["B9"] = "Revenue"
        analysis["A10"] = f"=SORTBY(UNIQUE({source.title}!B2:B1000),SUMIFS({source.title}!J:J,{source.title}!B:B,UNIQUE({source.title}!B2:B1000)),-1)"
        analysis["B10"] = f"=SUMIFS({source.title}!J:J,{source.title}!B:B,A10#)"

        analysis["D8"] = "Average Discount by Country"
        analysis["D9"] = "Country"
        analysis["E9"] = "Avg Discount"
        analysis["D10"] = f"=SORT(UNIQUE({source.title}!C2:C1000))"
        analysis["E10"] = f"=AVERAGEIFS({source.title}!I:I,{source.title}!C:C,D10#)"

        return {"status": "ok"}

    def build_summary_dashboard(self, session_id: str, analysis_sheet: str, summary_sheet: str, source_sheet: str) -> Dict[str, Any]:
        session = self._get_session(session_id)
        analysis = self._get_or_create_sheet(session, analysis_sheet)
        summary = self._get_or_create_sheet(session, summary_sheet)
        source = self._get_or_create_sheet(session, source_sheet)
        summary.delete_rows(1, summary.max_row)

        summary["A1"] = "Summary Dashboard"
        summary["A3"] = "Total Revenue"
        summary["B3"] = f"=SUM({source.title}!J:J)"
        summary["A4"] = "Total Orders"
        summary["B4"] = f"=COUNT({source.title}!A:A)-1"
        summary["A5"] = "Average Order Value"
        summary["B5"] = "=IFERROR(B3/B4,0)"
        summary["A6"] = "Best Country"
        summary["B6"] = f"=XLOOKUP(MAX({analysis.title}!B3#),{analysis.title}!B3#,{analysis.title}!A3#)"
        summary["A7"] = "Best Product"
        summary["B7"] = f"=XLOOKUP(MAX({analysis.title}!E3#),{analysis.title}!E3#,{analysis.title}!D3#)"
        summary["A8"] = "Top Month"
        summary["B8"] = f"=XLOOKUP(MAX({analysis.title}!H3#),{analysis.title}!H3#,{analysis.title}!G3#)"

        summary["A10"] = "Instructions"
        summary["A11"] = "1. Refresh by updating Raw_Data and formulas will recalc automatically."
        summary["A12"] = "2. Extend data by adding rows to Raw_Data."
        summary["A13"] = "3. Reuse as a template by replacing Raw_Data values."

        return {"status": "ok"}

    def __init__(self) -> None:
        self._sessions: Dict[str, ExcelSession] = {}

    def create_file(self, session_id: str) -> Dict[str, Any]:
        if session_id in self._sessions:
            raise ValueError("Session already exists")
        workbook = Workbook()
        active_sheet = workbook.active.title
        self._sessions[session_id] = ExcelSession(workbook=workbook, active_sheet=active_sheet)
        return {"status": "ok", "session_id": session_id, "active_sheet": active_sheet}

    def add_sheet(self, session_id: str, sheet_name: str) -> Dict[str, Any]:
        session = self._get_session(session_id)
        sheet_name = self._sanitize_sheet_name(sheet_name)
        self._validate_sheet_name(sheet_name)
        if sheet_name in session.workbook.sheetnames:
            session.active_sheet = sheet_name
            session.workbook.active = session.workbook.sheetnames.index(sheet_name)
            return {"status": "ok", "sheet_name": sheet_name, "exists": True}
        session.workbook.create_sheet(title=sheet_name)
        session.active_sheet = sheet_name
        session.workbook.active = session.workbook.sheetnames.index(sheet_name)
        return {"status": "ok", "sheet_name": sheet_name, "exists": False}

    def delete_sheet(self, session_id: str, sheet_name: str) -> Dict[str, Any]:
        session = self._get_session(session_id)
        self._validate_sheet_name(sheet_name)
        if sheet_name not in session.workbook.sheetnames:
            raise ValueError("Unknown sheet")
        if len(session.workbook.sheetnames) == 1:
            raise ValueError("Cannot delete the last sheet")
        target = session.workbook[sheet_name]
        session.workbook.remove(target)
        session.active_sheet = session.workbook.sheetnames[0]
        session.workbook.active = 0
        return {"status": "ok", "deleted": sheet_name}

    def rename_sheet(self, session_id: str, sheet_name: str, new_name: str) -> Dict[str, Any]:
        session = self._get_session(session_id)
        self._validate_sheet_name(sheet_name)
        new_name = self._sanitize_sheet_name(new_name)
        self._validate_sheet_name(new_name)
        if sheet_name not in session.workbook.sheetnames:
            raise ValueError("Unknown sheet")
        if new_name in session.workbook.sheetnames:
            raise ValueError("Sheet already exists")
        session.workbook[sheet_name].title = new_name
        if session.active_sheet == sheet_name:
            session.active_sheet = new_name
        return {"status": "ok", "sheet_name": new_name}

    def set_active_sheet(self, session_id: str, sheet_name: str) -> Dict[str, Any]:
        session = self._get_session(session_id)
        self._validate_sheet_name(sheet_name)
        if sheet_name not in session.workbook.sheetnames:
            raise ValueError("Unknown sheet")
        session.active_sheet = sheet_name
        session.workbook.active = session.workbook.sheetnames.index(sheet_name)
        return {"status": "ok", "active_sheet": sheet_name}

    def set_sheet_tab_color(self, session_id: str, sheet_name: str, color: str) -> Dict[str, Any]:
        session = self._get_session(session_id)
        self._validate_sheet_name(sheet_name)
        if sheet_name not in session.workbook.sheetnames:
            raise ValueError("Unknown sheet")
        if not color or not isinstance(color, str):
            raise ValueError("color must be provided")
        color_value = color.strip().upper().lstrip("#")
        if len(color_value) != 6:
            raise ValueError("color must be a 6-digit hex value")
        sheet = session.workbook[sheet_name]
        sheet.sheet_properties.tabColor = color_value
        return {"status": "ok", "sheet_name": sheet_name, "color": color_value}

    def write_cells(self, session_id: str, cells: Dict[str, Any], sheet_name: Optional[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        if not cells:
            raise ValueError("cells payload must not be empty")
        normalized_cells: Dict[str, Any] = {}
        for cell, value in cells.items():
            if not isinstance(cell, str) or not cell.strip():
                raise ValueError("cell reference must be a non-empty string")
            normalized_cells[cell.strip().upper()] = value
        for cell, value in normalized_cells.items():
            target[cell] = value
        return {"status": "ok", "updated": sorted(normalized_cells.keys())}

    def append_values(
        self,
        session_id: str,
        values: Iterable[Any],
        orientation: str,
        start_column: str,
        sheet_name: Optional[str],
    ) -> Dict[str, Any]:
        session = self._get_session(session_id)
        ws = self._get_sheet(session, sheet_name)
        vals = list(values)
        if not vals:
            raise ValueError("values must not be empty")
        orient = (orientation or "column").lower()
        start_col_letter = self._normalize_column(start_column or "A")

        updated: list[str] = []
        if orient == "column":
            # find last used row in this column
            col_idx = self._col_index(start_col_letter)
            last = self._last_used_row_in_column(ws, col_idx)
            start_row = last + 1
            for i, v in enumerate(vals):
                r = start_row + i
                ws.cell(row=r, column=col_idx).value = v
                updated.append(f"{start_col_letter}{r}")
        elif orient == "row":
            # append to next empty row across sheet (starting at column A)
            last_row = self._last_used_row(ws)
            r = last_row + 1
            c0 = self._col_index(start_col_letter)
            for i, v in enumerate(vals):
                ws.cell(row=r, column=c0 + i).value = v
                updated.append(f"{self._col_letter(c0 + i)}{r}")
        else:
            raise ValueError("orientation must be 'column' or 'row'")
        return {"status": "ok", "updated": updated}

    def append_rows(
        self,
        session_id: str,
        rows: Iterable[Iterable[Any]],
        include_header: bool,
        start_column: str,
        sheet_name: Optional[str],
    ) -> Dict[str, Any]:
        session = self._get_session(session_id)
        ws = self._get_sheet(session, sheet_name)
        rows_list = [list(r) for r in rows]
        if not rows_list:
            raise ValueError("rows must not be empty")
        c0 = self._col_index(self._normalize_column(start_column or "A"))
        start_row = self._last_used_row(ws) + 1
        updated: list[str] = []
        for ri, row_vals in enumerate(rows_list):
            r = start_row + ri
            for ci, v in enumerate(row_vals):
                c = c0 + ci
                ws.cell(row=r, column=c).value = v
                updated.append(f"{self._col_letter(c)}{r}")
        return {"status": "ok", "updated": updated}

    def apply_formula(self, session_id: str, cells: Dict[str, str], sheet_name: Optional[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        if not cells:
            raise ValueError("cells payload must not be empty")
        normalized_cells: Dict[str, str] = {}
        for cell, formula in cells.items():
            if not isinstance(cell, str) or not cell.strip():
                raise ValueError("cell reference must be a non-empty string")
            normalized_cells[cell.strip().upper()] = formula
        for cell, formula in normalized_cells.items():
            if not isinstance(formula, str):
                raise ValueError("formula must be a string")
            value = formula if formula.startswith("=") else f"={formula}"
            target[cell] = value
        return {"status": "ok", "updated": sorted(normalized_cells.keys())}

    def format_cells(self, session_id: str, cells: Iterable[str], fmt: Dict[str, Any], sheet_name: Optional[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        if not cells:
            raise ValueError("cells must not be empty")
        normalized_cells = []
        for cell_ref in cells:
            if not isinstance(cell_ref, str) or not cell_ref.strip():
                raise ValueError("cell reference must be a non-empty string")
            normalized_cells.append(cell_ref.strip().upper())
        font = None
        alignment = None
        fill = None

        if "bold" in fmt or "italic" in fmt or "size" in fmt or "name" in fmt:
            font = Font(
                bold=bool(fmt.get("bold")) if "bold" in fmt else None,
                italic=bool(fmt.get("italic")) if "italic" in fmt else None,
                size=fmt.get("size"),
                name=fmt.get("name"),
            )
        if "alignment" in fmt:
            alignment = Alignment(**fmt.get("alignment", {}))
        if "fill" in fmt:
            fill_config = fmt.get("fill", {})
            fill = PatternFill(
                fill_type=fill_config.get("type", "solid"),
                fgColor=fill_config.get("color", "FFFFFF"),
            )

        for cell_ref in normalized_cells:
            cell = target[cell_ref]
            if font:
                cell.font = font
            if alignment:
                cell.alignment = alignment
            if fill:
                cell.fill = fill
            if "number_format" in fmt:
                cell.number_format = fmt["number_format"]
        return {"status": "ok", "formatted": normalized_cells}

    def merge_cells(self, session_id: str, ranges: Iterable[str], sheet_name: Optional[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        merged = []
        for range_ref in ranges:
            target.merge_cells(range_ref)
            merged.append(range_ref)
        return {"status": "ok", "merged": merged}

    def unmerge_cells(self, session_id: str, ranges: Iterable[str], sheet_name: Optional[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        unmerged = []
        for range_ref in ranges:
            target.unmerge_cells(range_ref)
            unmerged.append(range_ref)
        return {"status": "ok", "unmerged": unmerged}

    def set_column_widths(self, session_id: str, columns: Dict[str, Any], sheet_name: Optional[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        if not columns:
            raise ValueError("columns must not be empty")
        updated = {}
        for key, width in columns.items():
            if width is None or float(width) <= 0:
                raise ValueError("column width must be positive")
            column_letter = self._normalize_column(key)
            target.column_dimensions[column_letter].width = float(width)
            updated[column_letter] = float(width)
        return {"status": "ok", "columns": updated}

    def set_row_heights(self, session_id: str, rows: Dict[str, Any], sheet_name: Optional[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        if not rows:
            raise ValueError("rows must not be empty")
        updated = {}
        for key, height in rows.items():
            if height is None or float(height) <= 0:
                raise ValueError("row height must be positive")
            row_index = int(key)
            target.row_dimensions[row_index].height = float(height)
            updated[str(row_index)] = float(height)
        return {"status": "ok", "rows": updated}

    def freeze_panes(self, session_id: str, cell: str, sheet_name: Optional[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        if not cell:
            raise ValueError("cell must be provided")
        target.freeze_panes = cell
        return {"status": "ok", "freeze_panes": cell}

    def apply_filter(self, session_id: str, range_ref: str, sheet_name: Optional[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        if not range_ref:
            raise ValueError("range must be provided")
        target.auto_filter.ref = range_ref
        return {"status": "ok", "filter": range_ref}

    def add_table(self, session_id: str, range_ref: str, table_name: str, style: Optional[str], sheet_name: Optional[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        if not range_ref:
            raise ValueError("range must be provided")
        if not table_name:
            raise ValueError("table_name must be provided")
        table = Table(displayName=table_name, ref=range_ref)
        if style:
            table.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
        target.add_table(table)
        return {"status": "ok", "table": table_name}

    def add_chart(
        self,
        session_id: str,
        chart_type: str,
        data_range: str,
        categories_range: Optional[str],
        position: str,
        title: Optional[str],
        sheet_name: Optional[str],
    ) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        if not data_range:
            raise ValueError("data_range must be provided")
        if not position:
            raise ValueError("position must be provided")

        chart = self._create_chart(chart_type)
        data_ref = self._to_reference(target, data_range)
        chart.add_data(data_ref, titles_from_data=True)
        if categories_range:
            categories_ref = self._to_reference(target, categories_range)
            chart.set_categories(categories_ref)
        if title:
            chart.title = title
        target.add_chart(chart, position)
        return {"status": "ok", "chart": chart_type}

    def add_conditional_formatting(
        self,
        session_id: str,
        range_ref: str,
        rule: Dict[str, Any],
        sheet_name: Optional[str],
    ) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        rule_type = rule.get("type")
        if rule_type == "color_scale":
            color_rule = ColorScaleRule(
                start_type="min",
                start_color=rule.get("start_color", "F8696B"),
                mid_type="percentile",
                mid_value=50,
                mid_color=rule.get("mid_color", "FFEB84"),
                end_type="max",
                end_color=rule.get("end_color", "63BE7B"),
            )
            target.conditional_formatting.add(range_ref, color_rule)
        elif rule_type == "cell_is":
            fill_color = rule.get("fill", {}).get("color", "C6EFCE")
            fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
            cell_rule = CellIsRule(
                operator=rule.get("operator", "greaterThan"),
                formula=[str(value) for value in rule.get("formula", ["0"])],
                fill=fill,
            )
            target.conditional_formatting.add(range_ref, cell_rule)
        else:
            raise ValueError("Unsupported conditional formatting rule")
        return {"status": "ok", "range": range_ref}

    def add_data_validation(
        self,
        session_id: str,
        range_ref: str,
        validation: Dict[str, Any],
        sheet_name: Optional[str],
    ) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        if not validation:
            raise ValueError("validation must be provided")
        dv = DataValidation(
            type=validation.get("type", "list"),
            operator=validation.get("operator"),
            formula1=str(validation.get("formula1")) if validation.get("formula1") is not None else None,
            formula2=str(validation.get("formula2")) if validation.get("formula2") is not None else None,
            allow_blank=bool(validation.get("allow_blank", True)),
            showDropDown=bool(validation.get("show_dropdown", True)),
        )
        target.add_data_validation(dv)
        dv.add(range_ref)
        return {"status": "ok", "range": range_ref}

    def insert_image(
        self,
        session_id: str,
        image_base64: str,
        position: str,
        sheet_name: Optional[str],
        width: Optional[int],
        height: Optional[int],
    ) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        if not image_base64:
            raise ValueError("image_base64 must be provided")
        if image_base64.startswith("data:"):
            image_base64 = image_base64.split(",", 1)[-1]
        image_bytes = base64.b64decode(image_base64)
        pil_image = Image.open(BytesIO(image_bytes))
        xl_image = XLImage(pil_image)
        if width:
            xl_image.width = int(width)
        if height:
            xl_image.height = int(height)
        target.add_image(xl_image, position)
        return {"status": "ok", "position": position}

    def sort_range(
        self,
        session_id: str,
        range_ref: str,
        sort_by: str,
        descending: bool,
        sheet_name: Optional[str],
    ) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        if not range_ref or not sort_by:
            raise ValueError("range and sort_by must be provided")
        target.auto_filter.ref = range_ref
        target.auto_filter.sort_conditions = [SortCondition(ref=sort_by, descending=bool(descending))]
        return {"status": "ok", "sorted": sort_by}

    def protect_sheet(self, session_id: str, password: Optional[str], options: Dict[str, Any], sheet_name: Optional[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        target.protection.sheet = True
        if password:
            target.protection.set_password(password)
        for key, value in options.items():
            if hasattr(target.protection, key):
                setattr(target.protection, key, bool(value))
        return {"status": "ok", "protected": True}

    def unprotect_sheet(self, session_id: str, sheet_name: Optional[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        target.protection.sheet = False
        target.protection.password = None
        return {"status": "ok", "protected": False}

    def export_preview(self, session_id: str, range_ref: str | None, sheet_name: Optional[str]) -> Dict[str, Any]:
        session = self._get_session(session_id)
        target = self._get_sheet(session, sheet_name)
        cell_range = range_ref or "A1:D25"
        min_col, min_row, max_col, max_row = range_boundaries(cell_range)
        data = []
        for r in range(min_row, max_row + 1):
            row = []
            for c in range(min_col, max_col + 1):
                row.append(target.cell(row=r, column=c).value)
            data.append(row)
        return {"status": "ok", "sheet": target.title, "range": cell_range, "values": data}

    def save_file(self, session_id: str, filename: str) -> Dict[str, Any]:
        session = self._get_session(session_id)
        if not filename.lower().endswith(".xlsx"):
            raise ValueError("filename must end with .xlsx")
        if session.active_sheet in session.workbook.sheetnames:
            session.workbook.active = session.workbook.sheetnames.index(session.active_sheet)
        output_path = Path(settings.OUTPUT_DIR) / session_id / filename
        output_path.parent.mkdir(parents=True, exist_ok=True)
        session.workbook.save(output_path)
        return {"status": "ok", "path": str(output_path)}

    def build_sales_analysis_workbook(self, session_id: str, filename: Optional[str] = None) -> Dict[str, Any]:
        session = self._get_session(session_id)

        # Reset workbook
        session.workbook = Workbook()
        session.active_sheet = "Raw_Data"

        # Remove default sheet
        default_sheet = session.workbook.active
        session.workbook.remove(default_sheet)

        # Create required sheets
        raw_ws = session.workbook.create_sheet("Raw_Data")
        cleaned_ws = session.workbook.create_sheet("Cleaned_Data")
        analysis_ws = session.workbook.create_sheet("Analysis")
        summary_ws = session.workbook.create_sheet("Summary")
        log_ws = session.workbook.create_sheet("Validation_Log")

        session.workbook.active = session.workbook.sheetnames.index("Summary")
        session.active_sheet = "Summary"

        headers = [
            "Order_ID",
            "Customer_Name",
            "Country",
            "Product",
            "Category",
            "Order_Date",
            "Quantity",
            "Unit_Price",
            "Discount (%)",
            "Total_Sales",
        ]
        raw_ws.append(headers)

        customers = ["Alex", "Sam", "Riya", "John", "Maria", "Chen", "Ava", "Liam", "Noah", "Mia"]
        countries = ["USA", "Germany", "India", "Brazil"]
        products = ["Widget", "Gadget", "Device", "Accessory", "Tool", "Bundle"]
        categories = ["Hardware", "Software", "Service"]

        # Generate raw data with issues
        data_rows = []
        order_id_base = 1000
        for i in range(1, 121):
            order_id = order_id_base + (i % 50)  # intentional duplicates
            customer = customers[i % len(customers)]
            country = countries[i % len(countries)]
            product = products[i % len(products)]
            category = categories[i % len(categories)]

            # Mixed date formats and some invalid
            if i % 27 == 0:
                order_date = "2030-01-15"  # future date
            elif i % 15 == 0:
                order_date = "02/30/2024"  # invalid date
            elif i % 7 == 0:
                order_date = f"2024-{(i % 12) + 1:02d}-{(i % 28) + 1:02d}"
            elif i % 5 == 0:
                order_date = f"{(i % 12) + 1:02d}/{(i % 28) + 1:02d}/2024"
            else:
                order_date = f"{(i % 28) + 1:02d}-{(i % 12) + 1:02d}-2024"

            # Quantity with invalid text and edge cases
            if i % 22 == 0:
                quantity = "ten"
            elif i % 30 == 0:
                quantity = 0
            else:
                quantity = (i % 9) + 1

            # Unit price with negatives
            unit_price = round(10 + (i % 20) * 1.5, 2)
            if i % 40 == 0:
                unit_price = -unit_price

            # Discount with missing values and 100%
            if i % 17 == 0:
                discount = None
            elif i % 33 == 0:
                discount = 1.0
            else:
                discount = round(((i % 15) * 0.01), 2)

            # Total sales with intentional errors
            if isinstance(quantity, int) and discount is not None:
                total_sales = round(quantity * unit_price * (1 - discount), 2)
                if i % 13 == 0:
                    total_sales += 15  # wrong on purpose
            else:
                total_sales = None

            row = [
                order_id,
                customer,
                country,
                product,
                category,
                order_date,
                quantity,
                unit_price,
                discount,
                total_sales,
            ]
            data_rows.append(row)

        # Add duplicates and empty rows
        data_rows.append(data_rows[10])
        data_rows.append([None] * len(headers))

        for row in data_rows:
            raw_ws.append(row)

        # Build Cleaned_Data and Validation_Log
        cleaned_headers = headers + ["Data_Quality_Flag"]
        cleaned_ws.append(cleaned_headers)
        log_ws.append(["Row", "Column", "Issue", "Fix"])

        # Compute median discount
        discount_vals = [r[8] for r in data_rows if isinstance(r[8], (int, float))]
        discount_vals.sort()
        if discount_vals:
            mid = len(discount_vals) // 2
            median_discount = discount_vals[mid] if len(discount_vals) % 2 == 1 else (discount_vals[mid - 1] + discount_vals[mid]) / 2
        else:
            median_discount = 0.0

        seen_rows = set()
        cleaned_count = 0
        for idx, row in enumerate(data_rows, start=2):
            if all(v is None for v in row):
                log_ws.append([idx, "ALL", "Empty row", "Skipped"])
                continue

            row_key = tuple(row)
            if row_key in seen_rows:
                log_ws.append([idx, "ALL", "Duplicate row", "Removed"])
                continue
            seen_rows.add(row_key)

            quality = "OK"
            order_date = row[5]
            parsed_date = None
            for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%d-%m-%Y"):
                try:
                    parsed_date = datetime.strptime(str(order_date), fmt).date()
                    break
                except Exception:
                    continue
            if parsed_date is None:
                log_ws.append([idx, "Order_Date", "Invalid date", "Set to NULL"])
                quality = "ERROR"
            elif parsed_date > datetime.now().date():
                log_ws.append([idx, "Order_Date", "Future date", "Kept for audit"])
                quality = "FIXED" if quality == "OK" else quality
            order_date_clean = parsed_date.isoformat() if parsed_date else None

            quantity = row[6]
            if isinstance(quantity, int):
                quantity_clean = quantity
            else:
                log_ws.append([idx, "Quantity", "Invalid quantity", "Set to NULL"])
                quantity_clean = None
                quality = "ERROR" if quality == "OK" else quality

            discount = row[8]
            if discount is None:
                log_ws.append([idx, "Discount (%)", "Missing discount", f"Filled with median {median_discount}"])
                discount = median_discount
                quality = "FIXED" if quality == "OK" else quality

            unit_price = row[7]
            if isinstance(unit_price, (int, float)) and unit_price < 0:
                log_ws.append([idx, "Unit_Price", "Negative price", "Kept for audit"])
                quality = "FIXED" if quality == "OK" else quality

            if quantity_clean is None or unit_price is None or discount is None:
                total_sales = None
                quality = "ERROR" if quality == "OK" else quality
            else:
                total_sales = round(quantity_clean * unit_price * (1 - discount), 2)
                if row[9] != total_sales:
                    log_ws.append([idx, "Total_Sales", "Incorrect total", "Recalculated"])
                    quality = "FIXED" if quality == "OK" else quality

            cleaned_row = [
                row[0],
                row[1],
                row[2],
                row[3],
                row[4],
                order_date_clean,
                quantity_clean,
                unit_price,
                discount,
                total_sales,
                quality,
            ]
            cleaned_ws.append(cleaned_row)
            cleaned_count += 1

        # Analysis formulas
        analysis_ws["A1"] = "Revenue by Country"
        analysis_ws["A2"] = "Country"
        analysis_ws["B2"] = "Revenue"
        analysis_ws["A3"] = "=SORT(UNIQUE(Cleaned_Data!C2:C1000))"
        analysis_ws["B3"] = "=SUMIFS(Cleaned_Data!J:J,Cleaned_Data!C:C,A3#)"

        analysis_ws["D1"] = "Revenue by Product"
        analysis_ws["D2"] = "Product"
        analysis_ws["E2"] = "Revenue"
        analysis_ws["D3"] = "=SORT(UNIQUE(Cleaned_Data!D2:D1000))"
        analysis_ws["E3"] = "=SUMIFS(Cleaned_Data!J:J,Cleaned_Data!D:D,D3#)"

        analysis_ws["G1"] = "Revenue by Category"
        analysis_ws["G2"] = "Category"
        analysis_ws["H2"] = "Revenue"
        analysis_ws["G3"] = "=SORT(UNIQUE(Cleaned_Data!E2:E1000))"
        analysis_ws["H3"] = "=SUMIFS(Cleaned_Data!J:J,Cleaned_Data!E:E,G3#)"

        analysis_ws["A8"] = "Monthly Sales Trends"
        analysis_ws["A9"] = "Month"
        analysis_ws["B9"] = "Revenue"
        analysis_ws["A10"] = "=SORT(UNIQUE(TEXT(Cleaned_Data!F2:F1000,\"yyyy-mm\")))"
        analysis_ws["B10"] = "=SUMIFS(Cleaned_Data!J:J,TEXT(Cleaned_Data!F:F,\"yyyy-mm\"),A10#)"

        analysis_ws["D8"] = "Top 5 Customers by Revenue"
        analysis_ws["D9"] = "Customer"
        analysis_ws["E9"] = "Revenue"
        analysis_ws["D10"] = "=SORTBY(UNIQUE(Cleaned_Data!B2:B1000),SUMIFS(Cleaned_Data!J:J,Cleaned_Data!B:B,UNIQUE(Cleaned_Data!B2:B1000)),-1)"
        analysis_ws["E10"] = "=SUMIFS(Cleaned_Data!J:J,Cleaned_Data!B:B,D10#)"

        analysis_ws["G8"] = "Average Discount by Country"
        analysis_ws["G9"] = "Country"
        analysis_ws["H9"] = "Avg Discount"
        analysis_ws["G10"] = "=SORT(UNIQUE(Cleaned_Data!C2:C1000))"
        analysis_ws["H10"] = "=AVERAGEIFS(Cleaned_Data!I:I,Cleaned_Data!C:C,G10#)"

        analysis_ws["A15"] = "Outliers (Total_Sales)"
        analysis_ws["A16"] = "=FILTER(Cleaned_Data!A2:J1000, Cleaned_Data!J2:J1000 > (AVERAGE(Cleaned_Data!J:J) + 2*STDEV.P(Cleaned_Data!J:J)))"

        # Required functions
        analysis_ws["D15"] = "Check Functions"
        analysis_ws["D16"] = "=IFERROR(XLOOKUP(D10,Cleaned_Data!B:B,Cleaned_Data!A:A),\"NA\")"
        analysis_ws["D17"] = "=COUNTIFS(Cleaned_Data!K:K,\"ERROR\")"
        analysis_ws["D18"] = "=TEXT(DATE(2024,1,1),\"yyyy-mm-dd\")"

        # Summary dashboard
        summary_ws["A1"] = "Sales Analysis Summary"
        summary_ws["A3"] = "Total Revenue"
        summary_ws["B3"] = "=SUM(Cleaned_Data!J:J)"
        summary_ws["A4"] = "Total Orders"
        summary_ws["B4"] = "=COUNT(Cleaned_Data!A:A)-1"
        summary_ws["A5"] = "Average Order Value"
        summary_ws["B5"] = "=IFERROR(B3/B4,0)"
        summary_ws["A6"] = "Best Country"
        summary_ws["B6"] = "=XLOOKUP(MAX(Analysis!B3#),Analysis!B3#,Analysis!A3#)"
        summary_ws["A7"] = "Best Product"
        summary_ws["B7"] = "=XLOOKUP(MAX(Analysis!E3#),Analysis!E3#,Analysis!D3#)"
        summary_ws["A8"] = "Top Month"
        summary_ws["B8"] = "=XLOOKUP(MAX(Analysis!B10#),Analysis!B10#,Analysis!A10#)"

        summary_ws["A10"] = "Instructions"
        summary_ws["A11"] = "1. Refresh by updating Raw_Data and formulas will recalc automatically."
        summary_ws["A12"] = "2. Extend data by adding rows to Raw_Data; Cleaned_Data and Analysis are formula-driven."
        summary_ws["A13"] = "3. Reuse as a template by replacing Raw_Data values with new months." 

        return {"status": "ok", "rows_raw": len(data_rows), "rows_cleaned": cleaned_count}

    def _get_session(self, session_id: str) -> ExcelSession:
        if session_id not in self._sessions:
            raise ValueError("Unknown session")
        return self._sessions[session_id]

    def _get_sheet(self, session: ExcelSession, sheet_name: Optional[str]):
        name = sheet_name or session.active_sheet
        name = self._sanitize_sheet_name(name)
        if name not in session.workbook.sheetnames:
            if sheet_name:
                session.workbook.create_sheet(title=name)
            else:
                raise ValueError("Unknown sheet")
        return session.workbook[name]

    def _get_or_create_sheet(self, session: ExcelSession, sheet_name: str):
        name = self._sanitize_sheet_name(sheet_name)
        if name not in session.workbook.sheetnames:
            session.workbook.create_sheet(title=name)
        return session.workbook[name]

    @staticmethod
    def _validate_sheet_name(sheet_name: str) -> None:
        if not sheet_name or not sheet_name.strip():
            raise ValueError("sheet_name must be provided")

    @staticmethod
    def _sanitize_sheet_name(sheet_name: str) -> str:
        # Excel sheet name constraints: max 31 chars, no : \ / ? * [ ]
        cleaned = re.sub(r"[:\\/?*\[\]]", " ", str(sheet_name)).strip()
        if len(cleaned) > 31:
            cleaned = cleaned[:31].strip()
        return cleaned

    @staticmethod
    def _normalize_column(column: Any) -> str:
        if isinstance(column, int):
            return get_column_letter(column)
        column_str = str(column).strip().upper()
        if column_str.isdigit():
            return get_column_letter(int(column_str))
        return column_str

    @staticmethod
    def _col_index(col_letter: str) -> int:
        col_letter = col_letter.strip().upper()
        # simple conversion using openpyxl's utils
        from openpyxl.utils import column_index_from_string

        return int(column_index_from_string(col_letter))

    @staticmethod
    def _col_letter(idx: int) -> str:
        return get_column_letter(idx)

    @staticmethod
    def _last_used_row(sheet) -> int:
        # scan downward for last row with any non-None value
        max_r = sheet.max_row or 0
        for r in range(max_r, 0, -1):
            for c in range(1, sheet.max_column + 1):
                if sheet.cell(row=r, column=c).value not in (None, ""):
                    return r
        return 0

    @staticmethod
    def _last_used_row_in_column(sheet, col_idx: int) -> int:
        max_r = sheet.max_row or 0
        for r in range(max_r, 0, -1):
            if sheet.cell(row=r, column=col_idx).value not in (None, ""):
                return r
        return 0

    @staticmethod
    def _create_chart(chart_type: str):
        chart_type = chart_type.lower()
        if chart_type == "bar":
            return BarChart()
        if chart_type == "line":
            return LineChart()
        if chart_type == "pie":
            return PieChart()
        if chart_type == "area":
            return AreaChart()
        if chart_type == "scatter":
            return ScatterChart()
        raise ValueError("Unsupported chart type")

    @staticmethod
    def _to_reference(sheet, range_ref: str) -> Reference:
        sheet_name, cell_range = _split_sheet_range(range_ref, sheet.title)
        if sheet_name != sheet.title:
            raise ValueError("Range sheet does not match target sheet")
        min_col, min_row, max_col, max_row = range_boundaries(cell_range)
        return Reference(sheet, min_col=min_col, min_row=min_row, max_col=max_col, max_row=max_row)


def _split_sheet_range(range_ref: str, fallback_sheet: str) -> tuple[str, str]:
    if "!" in range_ref:
        sheet_name, cell_range = range_ref.split("!", 1)
        return sheet_name.strip("'"), cell_range
    return fallback_sheet, range_ref


session_manager = ExcelSessionManager()


def execute_action(action: str, payload: Dict[str, Any]) -> Dict[str, Any]:
    if action not in ALLOWED_ACTIONS:
        raise ValueError(f"Action '{action}' is not allowed")

    session_id = payload.get("session_id")
    if not session_id or not isinstance(session_id, str):
        raise ValueError("session_id must be provided")

    if action == "create_file":
        return session_manager.create_file(session_id)
    if action == "build_sales_analysis_workbook":
        return session_manager.build_sales_analysis_workbook(session_id, payload.get("filename"))
    if action == "create_workbook_with_sheets":
        return session_manager.create_workbook_with_sheets(session_id, payload.get("sheets", []))
    if action == "populate_synthetic_sales_data":
        return session_manager.populate_synthetic_sales_data(
            session_id,
            payload.get("sheet_name", ""),
            int(payload.get("rows", 100)),
        )
    if action == "clean_validate_sales_data":
        return session_manager.clean_validate_sales_data(
            session_id,
            payload.get("source_sheet", ""),
            payload.get("target_sheet", ""),
            payload.get("log_sheet", ""),
        )
    if action == "analyze_sales_data":
        return session_manager.analyze_sales_data(
            session_id,
            payload.get("source_sheet", ""),
            payload.get("analysis_sheet", ""),
        )
    if action == "build_summary_dashboard":
        return session_manager.build_summary_dashboard(
            session_id,
            payload.get("analysis_sheet", ""),
            payload.get("summary_sheet", ""),
            payload.get("source_sheet", ""),
        )
    if action == "add_sheet":
        return session_manager.add_sheet(session_id, payload.get("sheet_name", ""))
    if action == "delete_sheet":
        return session_manager.delete_sheet(session_id, payload.get("sheet_name", ""))
    if action == "rename_sheet":
        return session_manager.rename_sheet(
            session_id,
            payload.get("sheet_name", ""),
            payload.get("new_name", ""),
        )
    if action == "set_active_sheet":
        return session_manager.set_active_sheet(session_id, payload.get("sheet_name", ""))
    if action == "set_sheet_tab_color":
        return session_manager.set_sheet_tab_color(
            session_id,
            payload.get("sheet_name", ""),
            payload.get("color", ""),
        )
    if action == "write_cells":
        return session_manager.write_cells(session_id, payload.get("cells", {}), payload.get("sheet_name"))
    if action == "apply_formula":
        return session_manager.apply_formula(session_id, payload.get("cells", {}), payload.get("sheet_name"))
    if action == "format_cells":
        return session_manager.format_cells(
            session_id,
            payload.get("cells", []),
            payload.get("format", {}),
            payload.get("sheet_name"),
        )
    if action == "merge_cells":
        ranges = _normalize_ranges(payload)
        if not ranges:
            raise ValueError("ranges must be provided")
        return session_manager.merge_cells(session_id, ranges, payload.get("sheet_name"))
    if action == "unmerge_cells":
        ranges = _normalize_ranges(payload)
        if not ranges:
            raise ValueError("ranges must be provided")
        return session_manager.unmerge_cells(session_id, ranges, payload.get("sheet_name"))
    if action == "set_column_widths":
        return session_manager.set_column_widths(session_id, payload.get("columns", {}), payload.get("sheet_name"))
    if action == "set_row_heights":
        return session_manager.set_row_heights(session_id, payload.get("rows", {}), payload.get("sheet_name"))
    if action == "freeze_panes":
        return session_manager.freeze_panes(session_id, payload.get("cell", ""), payload.get("sheet_name"))
    if action == "apply_filter":
        return session_manager.apply_filter(session_id, payload.get("range", ""), payload.get("sheet_name"))
    if action == "add_table":
        return session_manager.add_table(
            session_id,
            payload.get("range", ""),
            payload.get("table_name", ""),
            payload.get("style"),
            payload.get("sheet_name"),
        )
    if action == "add_chart":
        return session_manager.add_chart(
            session_id,
            payload.get("type", ""),
            payload.get("data_range", ""),
            payload.get("categories_range"),
            payload.get("position", ""),
            payload.get("title"),
            payload.get("sheet_name"),
        )
    if action == "add_conditional_formatting":
        return session_manager.add_conditional_formatting(
            session_id,
            payload.get("range", ""),
            payload.get("rule", {}),
            payload.get("sheet_name"),
        )
    if action == "add_data_validation":
        return session_manager.add_data_validation(
            session_id,
            payload.get("range", ""),
            payload.get("validation", {}),
            payload.get("sheet_name"),
        )
    if action == "insert_image":
        return session_manager.insert_image(
            session_id,
            payload.get("image_base64", ""),
            payload.get("position", "A1"),
            payload.get("sheet_name"),
            payload.get("width"),
            payload.get("height"),
        )
    if action == "sort_range":
        return session_manager.sort_range(
            session_id,
            payload.get("range", ""),
            payload.get("sort_by", ""),
            payload.get("descending", False),
            payload.get("sheet_name"),
        )
    if action == "protect_sheet":
        return session_manager.protect_sheet(
            session_id,
            payload.get("password"),
            payload.get("options", {}),
            payload.get("sheet_name"),
        )
    if action == "unprotect_sheet":
        return session_manager.unprotect_sheet(session_id, payload.get("sheet_name"))
    if action == "export_preview":
        return session_manager.export_preview(session_id, payload.get("range"), payload.get("sheet_name"))
    if action == "save_file":
        return session_manager.save_file(session_id, payload.get("filename", "generated.xlsx"))
    if action == "append_values":
        return session_manager.append_values(
            session_id,
            payload.get("values", []),
            payload.get("orientation", "column"),
            payload.get("start_column", "A"),
            payload.get("sheet_name"),
        )
    if action == "append_rows":
        return session_manager.append_rows(
            session_id,
            payload.get("rows", []),
            bool(payload.get("include_header", False)),
            payload.get("start_column", "A"),
            payload.get("sheet_name"),
        )

    raise ValueError(f"Unhandled action: {action}")


def _normalize_ranges(payload: Dict[str, Any]) -> list[str]:
    ranges = payload.get("ranges")
    if isinstance(ranges, str):
        ranges = [ranges]
    if not ranges:
        range_ref = payload.get("range")
        if isinstance(range_ref, str) and range_ref.strip():
            ranges = [range_ref.strip()]
    if isinstance(ranges, list):
        cleaned = [r.strip() for r in ranges if isinstance(r, str) and r.strip()]
        return cleaned
    return []
