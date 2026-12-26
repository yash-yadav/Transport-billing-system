"""
Dynamic Excel workbook builder for the Carting & Transport Billing System.

Generates an A4 print/xerox-ready Excel workbook containing:
1. A consolidated 'SUMMARY' sheet across all vehicles and routes.
2. One dedicated worksheet per (Vehicle_No, Route) formatted to match the
   JAY JALARAM CARTING layout with dynamic row counts and live Excel formulas.
"""

from __future__ import annotations

from io import BytesIO
import re
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
import pandas as pd

from exceptions import BillGenerationError


class ExcelBillWorkbookBuilder:
    """Builds a formatted, print-ready multi-sheet Excel workbook using openpyxl."""

    COMPANY_NAME = "JAY JALARAM CARTING"
    SUMMARY_SHEET_NAME = "SUMMARY"
    TABLE_HEADERS = (
        "NO",
        "DATE",
        "W-1",
        "W-2",
        "T-WAIGHT",
        "DISEL",
        "RATE",
        "TOTAL",
        "ADVANCE",
        "REMARK",
    )
    COLUMN_WIDTHS = {
        1: 5.5,   # NO
        2: 12.5,  # DATE
        3: 9.5,   # W-1
        4: 9.5,   # W-2
        5: 11.0,  # T-WAIGHT
        6: 8.5,   # DISEL
        7: 9.5,   # RATE
        8: 11.5,  # TOTAL
        9: 10.5,  # ADVANCE
        10: 21.0, # REMARK
    }

    def __init__(self, company_name: str = COMPANY_NAME) -> None:
        self.company_name = company_name.strip() or self.COMPANY_NAME

        # Typography
        self.font_title = Font(name="Calibri", size=14, bold=True, color="000000")
        self.font_sub = Font(name="Calibri", size=11, bold=True, color="000000")
        self.font_header = Font(name="Calibri", size=10, bold=True, color="000000")
        self.font_data = Font(name="Calibri", size=10, bold=False, color="000000")
        self.font_data_bold = Font(name="Calibri", size=10, bold=True, color="000000")
        self.font_box_title = Font(name="Calibri", size=11, bold=True, color="000000")

        # Fills (matching the clean light-grey/silver register shading from the reference sheet)
        self.fill_header = PatternFill(fill_type="solid", start_color="D9D9D9", end_color="D9D9D9")
        self.fill_sub_header = PatternFill(fill_type="solid", start_color="EDEDED", end_color="EDEDED")
        self.fill_zebra = PatternFill(fill_type="solid", start_color="F7F7F7", end_color="F7F7F7")
        self.fill_total = PatternFill(fill_type="solid", start_color="D9D9D9", end_color="D9D9D9")

        # Borders
        thin = Side(style="thin", color="404040")
        medium = Side(style="medium", color="000000")
        double = Side(style="double", color="000000")

        self.border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
        self.border_header = Border(left=thin, right=thin, top=medium, bottom=medium)
        self.border_total = Border(left=thin, right=thin, top=medium, bottom=double)
        self.border_box_title = Border(left=medium, right=medium, top=medium, bottom=thin)

        # Alignments
        self.align_center = Alignment(horizontal="center", vertical="center")
        self.align_left = Alignment(horizontal="left", vertical="center")
        self.align_right = Alignment(horizontal="right", vertical="center")

    @staticmethod
    def _sanitize_sheet_title(raw_title: str, existing_titles: set[str]) -> str:
        """
        Produce an Excel-safe worksheet title (<= 31 chars, no invalid characters, unique).
        """
        cleaned = re.sub(r"[\\/*?:\[\]]", "-", raw_title).strip()
        cleaned = re.sub(r"\s+", " ", cleaned) or "Sheet"
        base = cleaned[:31]

        if base not in existing_titles:
            existing_titles.add(base)
            return base

        counter = 2
        while True:
            suffix = f"_{counter}"
            candidate = f"{base[: 31 - len(suffix)]}{suffix}"
            if candidate not in existing_titles:
                existing_titles.add(candidate)
                return candidate
            counter += 1

    @staticmethod
    def _configure_a4_print(ws: Worksheet, *, landscape: bool = False) -> None:
        """Configure worksheet page setup for 1-page-wide A4 xerox/printing."""
        ws.views.sheetView[0].showGridLines = True
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = (
            ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
        )
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0  # Automatic height across pages if rows are long

        ws.page_margins.left = 0.3
        ws.page_margins.right = 0.3
        ws.page_margins.top = 0.35
        ws.page_margins.bottom = 0.35
        ws.page_margins.header = 0.15
        ws.page_margins.footer = 0.15

    def build_workbook(
        self,
        vehicle_data_map: dict[tuple[str, str], pd.DataFrame],
        summary_df: pd.DataFrame,
    ) -> bytes:
        """
        Build the complete multi-sheet Excel workbook and return its raw bytes.
        """
        if not vehicle_data_map:
            raise BillGenerationError(
                "No vehicle billing datasets were available to generate Excel sheets."
            )

        try:
            wb = openpyxl.Workbook()
            # Remove default empty sheet after creating SUMMARY
            default_ws = wb.active

            self.create_summary_sheet(wb, summary_df)
            if default_ws is not None and default_ws.title in wb.sheetnames:
                wb.remove(default_ws)

            used_titles: set[str] = {self.SUMMARY_SHEET_NAME}

            for (vehicle_no, route_name), df in vehicle_data_map.items():
                if df.empty:
                    continue

                diesel_rate = float(df["Diesel_Rate"].iloc[0])
                per_ton_rate = float(df["Per_Ton_Rate"].iloc[0])
                rates = {
                    "diesel_rate": diesel_rate,
                    "per_ton_rate": per_ton_rate,
                }

                raw_tab_name = f"{vehicle_no} ({route_name})"
                tab_name = self._sanitize_sheet_title(raw_tab_name, used_titles)
                self.create_vehicle_sheet(
                    wb=wb,
                    sheet_title=tab_name,
                    vehicle_no=vehicle_no,
                    route_name=route_name,
                    rates=rates,
                    df=df,
                )

            buffer = BytesIO()
            wb.save(buffer)
            buffer.seek(0)
            return buffer.getvalue()

        except BillGenerationError:
            raise
        except Exception as exc:
            raise BillGenerationError(
                f"Failed to build the Excel billing workbook: {exc}"
            ) from exc

    def create_summary_sheet(
        self,
        wb: openpyxl.Workbook,
        summary_df: pd.DataFrame,
    ) -> Worksheet:
        """
        Create the consolidated SUMMARY sheet listing totals for all vehicles and routes.
        """
        ws = wb.create_sheet(title=self.SUMMARY_SHEET_NAME, index=0)
        self._configure_a4_print(ws, landscape=True)

        headers = (
            "NO",
            "VEHICLE NO",
            "ROUTE",
            "ENTRIES",
            "TOTAL WEIGHT",
            "PER TON RATE",
            "FREIGHT TOTAL",
            "DIESEL (LTR)",
            "DIESEL AMOUNT",
            "ADVANCE",
            "NET PAYABLE",
        )
        col_widths = (5.5, 16.0, 22.0, 9.0, 14.0, 13.0, 15.0, 13.0, 15.0, 13.0, 16.0)

        # Title Banner
        ws.merge_cells("A1:K1")
        ws["A1"] = f"{self.company_name} — CONSOLIDATED VEHICLE SUMMARY"
        ws["A1"].font = self.font_title
        ws["A1"].alignment = self.align_center
        ws["A1"].fill = self.fill_header
        ws.row_dimensions[1].height = 26
        for col_idx in range(1, 12):
            ws.cell(row=1, column=col_idx).border = self.border_header

        # Header Row
        header_row = 3
        ws.row_dimensions[header_row].height = 22
        for col_idx, (title, width) in enumerate(zip(headers, col_widths), start=1):
            cell = ws.cell(row=header_row, column=col_idx, value=title)
            cell.font = self.font_header
            cell.fill = self.fill_sub_header
            cell.alignment = self.align_center
            cell.border = self.border_header
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        start_row = header_row + 1
        for idx, row_data in summary_df.iterrows():
            r = start_row + int(idx)
            ws.row_dimensions[r].height = 19
            fill = self.fill_zebra if int(idx) % 2 == 1 else PatternFill(fill_type=None)

            values: list[Any] = [
                int(idx) + 1,
                row_data["Vehicle_No"],
                row_data["Route"],
                int(row_data["Rows"]),
                float(row_data["Total_Weight"]),
                float(row_data["Per_Ton_Rate"]),
                f"=E{r}*F{r}",
                float(row_data["Diesel_Litre"]),
                float(row_data["Diesel_Amount"]),
                float(row_data["Advance"]),
                f"=G{r}-I{r}-J{r}",
            ]

            for col_idx, val in enumerate(values, start=1):
                cell = ws.cell(row=r, column=col_idx, value=val)
                cell.font = self.font_data_bold if col_idx in (2, 11) else self.font_data
                cell.border = self.border_cell
                if fill.fill_type:
                    cell.fill = fill

                if col_idx in (1, 2, 4):
                    cell.alignment = self.align_center
                elif col_idx == 3:
                    cell.alignment = self.align_left
                else:
                    cell.alignment = self.align_right

                if col_idx == 5:
                    cell.number_format = "0.000"
                elif col_idx in (6, 7, 8, 9, 10, 11):
                    cell.number_format = "#,##0.00"

        end_row = start_row + len(summary_df) - 1
        total_row = end_row + 1
        ws.row_dimensions[total_row].height = 22

        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=3)
        ws.cell(row=total_row, column=1, value="GRAND TOTAL").alignment = self.align_center

        sum_cols = {
            4: ("0", f"=SUM(D{start_row}:D{end_row})"),
            5: ("0.000", f"=SUM(E{start_row}:E{end_row})"),
            6: ("", ""),
            7: ("#,##0.00", f"=SUM(G{start_row}:G{end_row})"),
            8: ("#,##0.00", f"=SUM(H{start_row}:H{end_row})"),
            9: ("#,##0.00", f"=SUM(I{start_row}:I{end_row})"),
            10: ("#,##0.00", f"=SUM(J{start_row}:J{end_row})"),
            11: ("#,##0.00", f"=SUM(K{start_row}:K{end_row})"),
        }

        for col_idx in range(1, 12):
            cell = ws.cell(row=total_row, column=col_idx)
            cell.font = self.font_header
            cell.fill = self.fill_total
            cell.border = self.border_total
            if col_idx in sum_cols:
                num_fmt, formula = sum_cols[col_idx]
                if formula:
                    cell.value = formula
                    cell.alignment = self.align_center if col_idx == 4 else self.align_right
                    cell.number_format = num_fmt

        return ws

    def create_vehicle_sheet(
        self,
        wb: openpyxl.Workbook,
        *,
        sheet_title: str,
        vehicle_no: str,
        route_name: str,
        rates: dict[str, float],
        df: pd.DataFrame,
    ) -> Worksheet:
        """
        Create one vehicle-route worksheet with dynamic row count matching the entries.
        """
        try:
            ws = wb.create_sheet(title=sheet_title)
            self._configure_a4_print(ws, landscape=False)

            for col_idx, width in self.COLUMN_WIDTHS.items():
                ws.column_dimensions[get_column_letter(col_idx)].width = width

            table_header_row = self.write_header_block(ws, vehicle_no, route_name)
            first_data_row = table_header_row + 1
            last_data_row = self.write_trip_rows(
                ws=ws,
                df=df,
                start_row=first_data_row,
                diesel_rate=rates["diesel_rate"],
            )
            self.write_footer_and_bill_info(
                ws=ws,
                start_row=first_data_row,
                end_row=last_data_row,
                per_ton_rate=rates["per_ton_rate"],
            )
            return ws
        except Exception as exc:
            raise BillGenerationError(
                f"Error building worksheet for vehicle '{vehicle_no}' on route '{route_name}': {exc}",
                vehicle_no=vehicle_no,
                route_name=route_name,
            ) from exc

    def write_header_block(
        self,
        ws: Worksheet,
        vehicle_no: str,
        route_name: str,
    ) -> int:
        """
        Draw the JAY JALARAM CARTING header banner, Vehicle No & Route sub-header,
        and main 10-column table header. Returns the row index of the table header.
        """
        # Row 1: Company Banner
        ws.merge_cells("A1:J1")
        ws["A1"] = self.company_name
        ws["A1"].font = self.font_title
        ws["A1"].alignment = self.align_center
        ws["A1"].fill = self.fill_header
        ws.row_dimensions[1].height = 25
        for col_idx in range(1, 11):
            ws.cell(row=1, column=col_idx).border = self.border_header

        # Row 2: Vehicle Number (Left: A2:D2) & Route Name (Right: E2:J2)
        ws.merge_cells("A2:D2")
        ws["A2"] = vehicle_no
        ws["A2"].font = self.font_sub
        ws["A2"].alignment = self.align_center
        ws["A2"].fill = self.fill_sub_header

        ws.merge_cells("E2:J2")
        ws["E2"] = route_name
        ws["E2"].font = self.font_sub
        ws["E2"].alignment = self.align_center
        ws["E2"].fill = self.fill_sub_header

        ws.row_dimensions[2].height = 21
        for col_idx in range(1, 11):
            ws.cell(row=2, column=col_idx).border = self.border_header

        # Row 3: Column Headers
        header_row = 3
        ws.row_dimensions[header_row].height = 20
        for col_idx, title in enumerate(self.TABLE_HEADERS, start=1):
            cell = ws.cell(row=header_row, column=col_idx, value=title)
            cell.font = self.font_header
            cell.fill = self.fill_header
            cell.alignment = self.align_center
            cell.border = self.border_header

        return header_row

    def write_trip_rows(
        self,
        ws: Worksheet,
        df: pd.DataFrame,
        start_row: int,
        diesel_rate: float,
    ) -> int:
        """
        Write dynamic trip/entry rows with live Excel formulas for T-WAIGHT and TOTAL.
        Returns the last written row index.
        """
        for idx, row_data in df.iterrows():
            r = start_row + int(idx)
            ws.row_dimensions[r].height = 17.5
            is_shaded = int(idx) % 2 == 1

            date_val = pd.to_datetime(row_data["Date"]).strftime("%d/%m/%Y")
            w1_val = float(row_data["W-1"])
            w2_val = float(row_data["W-2"])
            diesel_val = float(row_data["Diesel_Litre"])
            advance_val = float(row_data["Advance"])
            remark_val = str(row_data["Remark"]).strip()

            row_values: list[Any] = [
                int(idx) + 1,                          # A: NO
                date_val,                              # B: DATE
                w1_val if w1_val > 0 else None,        # C: W-1
                w2_val if w2_val > 0 else None,        # D: W-2
                f"=ROUND(C{r}+D{r},3)",                # E: T-WAIGHT
                diesel_val if diesel_val > 0 else None,# F: DISEL
                float(diesel_rate),                    # G: RATE
                f"=ROUND(F{r}*G{r},2)",                # H: TOTAL (Diesel Amount)
                advance_val if advance_val > 0 else 0, # I: ADVANCE
                remark_val if remark_val else None,    # J: REMARK
            ]

            for col_idx, val in enumerate(row_values, start=1):
                cell = ws.cell(row=r, column=col_idx, value=val)
                cell.font = self.font_data_bold if col_idx == 5 else self.font_data
                cell.border = self.border_cell
                if is_shaded:
                    cell.fill = self.fill_zebra

                if col_idx in (1, 2):
                    cell.alignment = self.align_center
                elif col_idx == 10:
                    cell.alignment = self.align_left
                else:
                    cell.alignment = self.align_right

                # Number formats matching the reference print sheet
                if col_idx in (3, 4):
                    cell.number_format = "0.000"
                elif col_idx == 5:
                    cell.number_format = "0.###"
                elif col_idx == 6:
                    cell.number_format = "0.##"
                elif col_idx == 7:
                    cell.number_format = "0.00"
                elif col_idx == 8:
                    cell.number_format = "0.##"
                elif col_idx == 9:
                    cell.number_format = "0.##"

        return start_row + len(df) - 1

    def write_footer_and_bill_info(
        self,
        ws: Worksheet,
        start_row: int,
        end_row: int,
        per_ton_rate: float,
    ) -> None:
        """
        Draw the TOTAL row immediately below the last trip row, followed by the
        left-hand 'summary' block and right-hand 'BILL INFORMATION' block using formulas.
        """
        total_row = end_row + 1
        ws.row_dimensions[total_row].height = 20

        # TOTAL label across A:D
        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=4)
        ws.cell(row=total_row, column=1, value="TOTAL").alignment = self.align_center

        # E: Total Weight, F: Total Diesel Litre, G: Average/Applied Rate, H: Total Diesel Amount, I: Total Advance
        ws.cell(row=total_row, column=5, value=f"=SUM(E{start_row}:E{end_row})").number_format = "0.000"
        ws.cell(row=total_row, column=6, value=f"=SUM(F{start_row}:F{end_row})").number_format = "0.##"
        ws.cell(row=total_row, column=7, value=f"=AVERAGE(G{start_row}:G{end_row})").number_format = "0.00"
        ws.cell(row=total_row, column=8, value=f"=SUM(H{start_row}:H{end_row})").number_format = "0.##"
        ws.cell(row=total_row, column=9, value=f"=SUM(I{start_row}:I{end_row})").number_format = "0.##"

        for col_idx in range(1, 11):
            cell = ws.cell(row=total_row, column=col_idx)
            cell.font = self.font_header
            cell.fill = self.fill_total
            cell.border = self.border_total
            if col_idx >= 5:
                cell.alignment = self.align_right

        # Bottom Blocks start 1 row below TOTAL
        box_start = total_row + 1
        ws.row_dimensions[box_start].height = 21

        # --- Left Box: summary (Columns A:F) ---
        ws.merge_cells(start_row=box_start, start_column=1, end_row=box_start, end_column=6)
        sum_title = ws.cell(row=box_start, column=1, value="summary")
        sum_title.font = self.font_box_title
        sum_title.alignment = self.align_center
        sum_title.fill = self.fill_header
        for c in range(1, 7):
            ws.cell(row=box_start, column=c).border = self.border_box_title

        summary_specs = [
            ("total waight", f"=E{total_row}", f"=I{box_start + 2}", f"=C{box_start + 1}*D{box_start + 1}", "0.000", "0.00", "0.00"),
            ("total diesel", f"=F{total_row}", f"=G{total_row}", f"=H{total_row}", "0.##", "0.00", "0.##"),
            ("total advance", f"=I{total_row}", 0, f"=I{total_row}", "0.##", "0", "0.##"),
        ]

        for offset, (label, col_c_val, col_d_val, col_e_val, fmt_c, fmt_d, fmt_e) in enumerate(summary_specs, start=1):
            r = box_start + offset
            ws.row_dimensions[r].height = 18.5
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            lbl_cell = ws.cell(row=r, column=1, value=label)
            lbl_cell.font = self.font_data_bold
            lbl_cell.alignment = self.align_left

            c_cell = ws.cell(row=r, column=3, value=col_c_val)
            c_cell.font = self.font_data
            c_cell.alignment = self.align_right
            c_cell.number_format = fmt_c

            d_cell = ws.cell(row=r, column=4, value=col_d_val)
            d_cell.font = self.font_data
            d_cell.alignment = self.align_right
            d_cell.number_format = fmt_d

            ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
            e_cell = ws.cell(row=r, column=5, value=col_e_val)
            e_cell.font = self.font_data_bold
            e_cell.alignment = self.align_right
            e_cell.number_format = fmt_e

            for c in range(1, 7):
                ws.cell(row=r, column=c).border = self.border_cell

        # --- Right Box: BILL INFORMATION (Columns G:J) ---
        ws.merge_cells(start_row=box_start, start_column=7, end_row=box_start, end_column=10)
        bill_title = ws.cell(row=box_start, column=7, value="BILL INFORMATION")
        bill_title.font = self.font_box_title
        bill_title.alignment = self.align_center
        bill_title.fill = self.fill_header
        for c in range(7, 11):
            ws.cell(row=box_start, column=c).border = self.border_box_title

        r_waight = box_start + 1
        r_rate = box_start + 2
        r_total = box_start + 3
        r_advance = box_start + 4
        r_disel = box_start + 5
        r_net = box_start + 6

        bill_rows = [
            (r_waight, "WAIGHT", f"=E{total_row}", "0.000", False),
            (r_rate, "RATE", float(per_ton_rate), "0.##", False),
            (r_total, "TOTAL", f"=ROUND(I{r_waight}*I{r_rate},2)", "0.00", True),
            (r_advance, "ADVANCE", f"=I{total_row}", "0.##", False),
            (r_disel, "DISEL", f"=H{total_row}", "0.##", False),
            (r_net, "NET PAYABLE", f"=ROUND(I{r_total}-I{r_advance}-I{r_disel},2)", "0.00", True),
        ]

        for r, label, formula_or_val, num_fmt, is_bold in bill_rows:
            ws.row_dimensions[r].height = 18.5
            ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
            lbl = ws.cell(row=r, column=7, value=label)
            lbl.font = self.font_header if is_bold else self.font_data_bold
            lbl.alignment = self.align_left

            ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
            val_cell = ws.cell(row=r, column=9, value=formula_or_val)
            val_cell.font = self.font_header if is_bold else self.font_data_bold
            val_cell.alignment = self.align_right
            val_cell.number_format = num_fmt

            for c in range(7, 11):
                cell = ws.cell(row=r, column=c)
                cell.border = self.border_total if r == r_net else self.border_cell
                if r == r_net:
                    cell.fill = self.fill_total