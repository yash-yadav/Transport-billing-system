from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
import pandas as pd

from io import BytesIO
import re

from openpyxl import Workbook
import pandas as pd


class ExcelBillWorkbookBuilder:
    """Builds clean A4 print-ready Excel bills matching the JAY JALARAM CARTING format."""

    def __init__(self, company_name: str = "JAY JALARAM CARTING") -> None:
        self.company_name = company_name

    

    def _style_summary_sheet(self, ws: Worksheet, summary_df: pd.DataFrame) -> None:
        """
        Write the consolidated SUMMARY sheet with clean headers, borders,
        and round(2) / round(3) number formatting.
        """
        thin = Side(style="thin", color="333333")
        thick = Side(style="medium", color="000000")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        header_fill = PatternFill("solid", fgColor="D9D9D9")
        zebra_fill = PatternFill("solid", fgColor="F2F2F2")
        bold_font = Font(name="Arial", size=10, bold=True)
        reg_font = Font(name="Arial", size=10)

        # Title Banner
        ws.merge_cells("A1:K1")
        ws["A1"] = f"{self.company_name} — CONSOLIDATED BILLING SUMMARY"
        ws["A1"].font = Font(name="Arial", size=13, bold=True)
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws["A1"].fill = header_fill
        ws.row_dimensions[1].height = 26

        headers = [
            "Vehicle_No",
            "Route",
            "Bagasse_Type",
            "Total_Weight",
            "Per_Ton_Rate",
            "Freight_Total",
            "Diesel_Litre",
            "Diesel_Rate",
            "Diesel_Amount",
            "Advance",
            "Net_Payable",
        ]

        # Header Row
        for col_idx, col_name in enumerate(headers, start=1):
            cell = ws.cell(row=2, column=col_idx, value=col_name)
            cell.font = bold_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(left=thin, right=thin, top=thick, bottom=thick)
        ws.row_dimensions[2].height = 20

        # Data Rows
        for row_idx, row in enumerate(summary_df.itertuples(index=False), start=3):
            values = [
                row.Vehicle_No,
                row.Route,
                getattr(row, "Bagasse_Type", ""),
                round(float(row.Total_Weight), 3),
                round(float(row.Per_Ton_Rate), 2),
                round(float(row.Freight_Total), 2),
                round(float(row.Diesel_Litre), 2),
                round(float(row.Diesel_Rate), 2),
                round(float(row.Diesel_Amount), 2),
                round(float(row.Advance), 2),
                round(float(row.Net_Payable), 2),
            ]
            for col_idx, val in enumerate(values, start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.font = bold_font if col_idx == 11 else reg_font
                cell.border = border
                if row_idx % 2 == 0:
                    cell.fill = zebra_fill

                if col_idx in (1, 2, 3):
                    cell.alignment = Alignment(horizontal="left" if col_idx == 2 else "center", vertical="center")
                elif col_idx == 4:
                    cell.number_format = "0.000"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.number_format = "0.00"
                    cell.alignment = Alignment(horizontal="right", vertical="center")

        # Grand Total Row
        if not summary_df.empty:
            tot_row = len(summary_df) + 3
            ws.cell(row=tot_row, column=1, value="TOTAL").alignment = Alignment(horizontal="center")
            ws.cell(row=tot_row, column=2, value=f"{len(summary_df)} Bills").alignment = Alignment(horizontal="left")

            sum_cols = {4: "0.000", 6: "0.00", 7: "0.00", 9: "0.00", 10: "0.00", 11: "0.00"}
            for col_idx in range(1, 12):
                cell = ws.cell(row=tot_row, column=col_idx)
                cell.font = bold_font
                cell.fill = header_fill
                cell.border = Border(left=thin, right=thin, top=thick, bottom=Border(bottom=Side(style="double")).bottom)
                if col_idx in sum_cols:
                    col_let = get_column_letter(col_idx)
                    cell.value = f"=ROUND(SUM({col_let}3:{col_let}{tot_row - 1}), {3 if col_idx == 4 else 2})"
                    cell.number_format = sum_cols[col_idx]
                    cell.alignment = Alignment(horizontal="right", vertical="center")

        widths = [16, 26, 14, 15, 14, 16, 14, 13, 16, 14, 16]
        for idx, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = width



    def _write_vehicle_bill_sheet(
        self,
        ws: Worksheet,
        vehicle_no: str,
        route_name: str,
        df: pd.DataFrame,
        bagasse_type: str = "",
        mode: str = "owner",
    ) -> None:
        """
        Write an individual A4 vehicle-route bill sheet with company header, trip rows,
        TOTAL row, and bottom 'summary' + 'BILL INFORMATION' boxes.
        """
        thin = Side(style="thin", color="333333")
        thick = Side(style="medium", color="000000")
        double = Side(style="double", color="000000")

        cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
        box_border = Border(left=thick, right=thick, top=thick, bottom=thick)
        total_border = Border(left=thin, right=thin, top=thick, bottom=double)

        dark_fill = PatternFill("solid", fgColor="D9D9D9")
        sub_fill = PatternFill("solid", fgColor="EDEDED")
        zebra_fill = PatternFill("solid", fgColor="EFEFEF")

        font_banner = Font(name="Arial", size=14, bold=True)
        font_sub = Font(name="Arial", size=11, bold=True)
        font_bold = Font(name="Arial", size=10, bold=True)
        font_reg = Font(name="Arial", size=10)

        # Row 1: Company Name Banner
        ws.merge_cells("A1:J1")
        ws["A1"] = self.company_name
        ws["A1"].font = font_banner
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws["A1"].fill = dark_fill
        ws.row_dimensions[1].height = 24
        for c in range(1, 11):
            ws.cell(row=1, column=c).border = box_border

        # Row 2: Vehicle Number & Route Header
        ws.merge_cells("A2:D2")
        ws.merge_cells("E2:J2")
        ws["A2"] = vehicle_no
        ws["E2"] = f"{route_name} ({bagasse_type})" if bagasse_type else route_name
        ws["A2"].font = font_sub
        ws["E2"].font = font_sub
        ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
        ws["E2"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 20
        for c in range(1, 11):
            cell = ws.cell(row=2, column=c)
            cell.fill = sub_fill
            cell.border = box_border

        # Row 3: Table Column Headers
        headers = ["NO", "DATE", "W-1", "W-2", "T-WAIGHT", "DISEL", "RATE", "TOTAL", "ADVANCE", "REMARK"]
        for c_idx, title in enumerate(headers, start=1):
            cell = ws.cell(row=3, column=c_idx, value=title)
            cell.font = font_bold
            cell.fill = dark_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(left=thin, right=thin, top=thick, bottom=thick)
        ws.row_dimensions[3].height = 19

        diesel_rate = round(float(df["Diesel_Rate"].iloc[0]), 2)
        per_ton_rate = round(float(df["Per_Ton_Rate"].iloc[0]), 2)

        oil_amount = round(float(pd.to_numeric(df["Oil_Amount"], errors="coerce").fillna(0.0).iloc[0]), 2) if "Oil_Amount" in df.columns and not df.empty else 0.0

        # Trip Rows (starting at Row 4)
        start_row = 4
        for idx, row in df.iterrows():
            r = start_row + int(idx)
            date_str = pd.to_datetime(row["Date"]).strftime("%d/%m/%Y")
            w1 = round(float(row["W-1"]), 3)
            w2 = round(float(row["W-2"]), 3)
            diesel_ltr = round(float(row["Diesel_Litre"]), 2)
            advance = round(float(row["Advance"]), 2)
            remark = str(row["Remark"]).strip()

            row_vals = [
                int(idx) + 1,
                date_str,
                None if w1 == 0 else w1,
                None if w2 == 0 else w2,
                f"=ROUND(C{r}+D{r}, 3)",
                None if diesel_ltr == 0 else diesel_ltr,
                diesel_rate,
                f"=ROUND(F{r}*G{r}, 2)",
                advance,
                remark,
            ]

            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=r, column=c_idx, value=val)
                cell.font = font_bold if c_idx == 5 else font_reg
                cell.border = cell_border
                if int(idx) % 2 == 1:
                    cell.fill = zebra_fill

                if c_idx in (1, 2):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx == 10:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                elif c_idx in (3, 4, 5):
                    cell.number_format = "0.000"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.number_format = "0.00"
                    cell.alignment = Alignment(horizontal="right", vertical="center")

            ws.row_dimensions[r].height = 17

        end_row = start_row + len(df) - 1
        tot_row = end_row + 1

        # TOTAL Row
        ws.merge_cells(start_row=tot_row, start_column=1, end_row=tot_row, end_column=4)
        ws.cell(row=tot_row, column=1, value="TOTAL").alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=tot_row, column=5, value=f"=ROUND(SUM(E{start_row}:E{end_row}), 3)")
        ws.cell(row=tot_row, column=6, value=f"=ROUND(SUM(F{start_row}:F{end_row}), 2)")
        ws.cell(row=tot_row, column=7, value=diesel_rate)
        ws.cell(row=tot_row, column=8, value=f"=ROUND(SUM(H{start_row}:H{end_row}), 2)")
        ws.cell(row=tot_row, column=9, value=f"=ROUND(SUM(I{start_row}:I{end_row}), 2)")

        for c_idx in range(1, 11):
            cell = ws.cell(row=tot_row, column=c_idx)
            cell.font = font_bold
            cell.fill = dark_fill
            cell.border = total_border
            if c_idx == 5:
                cell.number_format = "0.000"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in (6, 7, 8, 9):
                cell.number_format = "0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[tot_row].height = 19

        # Bottom Section: Left 'summary' box (Cols A-E) & Right 'BILL INFORMATION' box (Cols G-J)
        box_start = tot_row + 2

        # Left Summary Header
        ws.merge_cells(start_row=box_start, start_column=1, end_row=box_start, end_column=5)
        ws.cell(row=box_start, column=1, value="summary").alignment = Alignment(horizontal="center", vertical="center")
        for c in range(1, 6):
            ws.cell(row=box_start, column=c).font = font_bold
            ws.cell(row=box_start, column=c).fill = dark_fill
            ws.cell(row=box_start, column=c).border = box_border

        summary_items = [
            ("total waight", f"=E{tot_row}", per_ton_rate, f"=ROUND(C{box_start+1}*D{box_start+1}, 2)", "0.000"),
            ("total diesel", f"=F{tot_row}", diesel_rate, f"=H{tot_row}", "0.00"),
            ("total advance", f"=I{tot_row}", 0, f"=I{tot_row}", "0.00"),
        ]
        for offset, (label, qty_f, rate_v, amt_f, qty_fmt) in enumerate(summary_items, start=1):
            r = box_start + offset
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            ws.cell(row=r, column=1, value=label).font = font_bold
            ws.cell(row=r, column=3, value=qty_f).number_format = qty_fmt
            ws.cell(row=r, column=4, value=rate_v).number_format = "0.00"
            ws.cell(row=r, column=5, value=amt_f).number_format = "0.00"
            ws.cell(row=r, column=5).font = font_bold
            for c in range(1, 6):
                cell = ws.cell(row=r, column=c)
                if c not in (1, 5):
                    cell.font = font_reg
                cell.border = cell_border
                if c >= 3:
                    cell.alignment = Alignment(horizontal="right", vertical="center")

        # Right BILL INFORMATION Header
        ws.merge_cells(start_row=box_start, start_column=7, end_row=box_start, end_column=10)
        ws.cell(row=box_start, column=7, value="BILL INFORMATION").alignment = Alignment(horizontal="center", vertical="center")
        for c in range(7, 11):
            ws.cell(row=box_start, column=c).font = font_bold
            ws.cell(row=box_start, column=c).fill = dark_fill
            ws.cell(row=box_start, column=c).border = box_border

        if mode == "driver_labour":
            labour_rate = round(float(df["Labour_Per_Tan_Rate"].iloc[0]), 2) if "Labour_Per_Tan_Rate" in df.columns and not df.empty else 0.0
            driver_pay = round(float(df["Driver_Payment"].iloc[0]), 2) if "Driver_Payment" in df.columns and not df.empty else 0.0
            bill_rows = [
                ("WEIGHT", f"=E{tot_row}", "0.000", False),
                ("LABOUR RATE", labour_rate, "0.00", False),
                ("LABOUR TOTAL", f"=ROUND(I{box_start+1}*I{box_start+2}, 2)", "0.00", False),
                ("DRIVER PAYMENT", driver_pay, "0.00", False),
                ("ADVANCE", f"=I{tot_row}", "0.00", False),
                ("NET PAYABLE", f"=ROUND(I{box_start+3}+I{box_start+4}-I{box_start+5}, 2)", "0.00", True),
            ]
        else:
            bill_rows = [
                ("WAIGHT", f"=E{tot_row}", "0.000", False),
                ("RATE", per_ton_rate, "0.00", False),
                ("TOTAL", f"=E{box_start+1}", "0.00", False),
                ("ADVANCE", f"=I{tot_row}", "0.00", False),
                ("DISEL", f"=H{tot_row}", "0.00", False),
                ("OIL", oil_amount, "0.00", False),
                ("NET PAYABLE", f"=ROUND(I{box_start+3}-I{box_start+4}-I{box_start+5}-I{box_start+6}, 2)", "0.00", True),
            ]
        for offset, (label, val_f, num_fmt, is_net) in enumerate(bill_rows, start=1):
            r = box_start + offset
            ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
            ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
            ws.cell(row=r, column=7, value=label)
            ws.cell(row=r, column=9, value=val_f).number_format = num_fmt
            ws.cell(row=r, column=9).alignment = Alignment(horizontal="right", vertical="center")

            for c in range(7, 11):
                cell = ws.cell(row=r, column=c)
                cell.font = font_bold
                cell.border = total_border if is_net else cell_border
                if is_net:
                    cell.fill = dark_fill

        # A4 Print Setup & Column Widths
        col_widths = [5.5, 12.5, 9.5, 9.5, 11.5, 9.5, 9.5, 12.5, 11.5, 22.0]
        for idx, width in enumerate(col_widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = width

        ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1




    def build_workbook(
        self,
        vehicle_data_map: dict[tuple[str, str, str], pd.DataFrame],
        summary_df: pd.DataFrame,
        mode: str = "owner",
    ) -> bytes:
        """
        Create the complete Excel workbook:
        1. 'SUMMARY' sheet first
        2. Individual A4 bill sheet for each (Vehicle_No, Route, Bagasse_Type)
        3. Return final workbook as bytes for Streamlit download
        """
        wb = Workbook()

        # 1. Build consolidated SUMMARY sheet on the default active tab
        summary_ws = wb.active
        summary_ws.title = "SUMMARY"
        self._style_summary_sheet(summary_ws, summary_df)

        # 2. Build individual A4 bill sheets for every (Vehicle_No, Route, Bagasse_Type)
        used_titles: set[str] = {"SUMMARY"}

        for (vehicle_no, route_name, bagasse_type), df in vehicle_data_map.items():
            # Clean invalid Excel tab characters and enforce Excel's 31-char limit
            raw_title = f"{vehicle_no}_{route_name}_{bagasse_type}" if bagasse_type else f"{vehicle_no}_{route_name}"
            clean_title = re.sub(r"[\\/*?:\[\]]", "_", raw_title).strip()[:31] or "BILL"

            # Ensure unique tab names if two long names collide after 31 chars
            final_title = clean_title
            counter = 2
            while final_title in used_titles:
                suffix = f"_{counter}"
                final_title = f"{clean_title[: 31 - len(suffix)]}{suffix}"
                counter += 1
            used_titles.add(final_title)

            ws = wb.create_sheet(title=final_title)
            self._write_vehicle_bill_sheet(ws, vehicle_no, route_name, df, bagasse_type=bagasse_type, mode=mode)

        # 3. Save workbook to memory buffer and return bytes
        buffer = BytesIO()
        wb.save(buffer)
        buffer.seek(0)
        return buffer.getvalue()