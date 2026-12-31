"""
Streamlit UI layer for the Carting & Transport Billing System.

Provides:
- 3 clean file upload controls + Date Format selector (with Custom option)
- Clean error alerts using exceptions.py
- Single multi-sheet Excel workbook download (SUMMARY + per-vehicle/route sheets)
- Searchable vehicle selector with 1-click A4 Print / Xerox preview
"""

from __future__ import annotations

from datetime import datetime
import html
from typing import Any

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from BillingAggregator import BillingAggregator
from DataLoaderAndCleaner import CleanedInputs, DataLoaderAndCleaner
from ExcelBillWorkbookBuilder import ExcelBillWorkbookBuilder
from exceptions import BillingSystemError


class BillingStreamlitApp:
    """Manages Streamlit state, user inputs, downloads, and printable A4 bill previews."""

    COMPANY_NAME = "OM SAI RAM TRANSPORT"

    STATE_PROCESSED = "processed_billing_data"
    STATE_NOTICES = "cleaned_notices"
    STATE_WORKBOOK_BYTES = "generated_workbook_bytes"
    STATE_OUTPUT_FILENAME = "generated_output_filename"

    def __init__(self) -> None:
        # Initialize Class 1 (Cleaner), Class 2 (Aggregator), and Class 3 (Excel Builder)
        self.loader = DataLoaderAndCleaner()
        self.aggregator = BillingAggregator()
        self.builder = ExcelBillWorkbookBuilder(company_name=self.COMPANY_NAME)

    @staticmethod
    def _format_num(value: float, decimals: int = 2, blank_if_zero: bool = False) -> str:
        """Format numbers cleanly for the A4 HTML print preview."""
        if blank_if_zero and abs(value) < 1e-9:
            return ""
        if decimals == 3:
            return f"{value:.3f}"
        if decimals == 0:
            return f"{value:.0f}"
        formatted = f"{value:.{decimals}f}".rstrip("0").rstrip(".")
        return formatted if formatted else "0"

    def render_upload_section(self) -> tuple[list[Any], Any, Any, str, bool]:
        """
        Render the 3 file uploaders, date format dropdown (+ Custom input),
        and the Generate Report button.
        """
        st.subheader("1. Upload Billing Excel Files")

        col1, col2, col3, col4 = st.columns(4)

        with col1:
            weight_files = st.file_uploader(
                "Route Weight Files (Multiple .xlsx)",
                type=["xlsx"],
                accept_multiple_files=True,
                help="Upload one or more factory weight files. Each file name must match a Route in Route_Config.",
            )

        with col2:
            config_file = st.file_uploader(
                "Route Config File (Route_Config.xlsx)",
                type=["xlsx"],
                accept_multiple_files=False,
                help="Must contain 'Route_Config' sheet with columns: Route, Per_Ton_Rate, Diesel_Rate.",
            )

        with col3:
            diesel_file = st.file_uploader(
                "Diesel File (.xlsx)",
                type=["xlsx"],
                accept_multiple_files=False,
                help="Must contain Date, Vehicle_No, Diesel_Litre (and optional Route).",
            )

        with col4:
            advance_file = st.file_uploader(
                "Advance File (.xlsx)",
                type=["xlsx"],
                accept_multiple_files=False,
                help="Must contain Date, Vehicle_No, Advance, Remark (and optional Route).",
            )

        vehicle_master_file = st.file_uploader(
            "Vehicle Master File (.xlsx) — Optional Check",
            type=["xlsx"],
            accept_multiple_files=False,
            help="Upload a master Excel file with a Vehicle_No column to verify all vehicle numbers before billing.",
        )

        # Date format dropdown with Custom option
        date_options = [
            "DD/MM/YYYY",
            "DD-MM-YYYY",
            "MM/DD/YYYY",
            "MM-DD-YYYY",
            "YYYY-MM-DD",
            "YYYY/MM/DD",
            "Custom...",
        ]
        selected_fmt = st.selectbox(
            "Select Date Format in Excel Files",
            options=date_options,
            index=0,
        )

        if selected_fmt == "Custom...":
            date_format = st.text_input(
                "Enter Custom Date Format (e.g., DD/MM/YYYY or MM/DD/YYYY)",
                value="",
                placeholder="Type format here...",
            ).strip()
        else:
            date_format = selected_fmt

        check_vehicles_clicked = st.button(
            "Check Vehicle Numbers",
            use_container_width=True,
        )
        if check_vehicles_clicked:
            if vehicle_master_file is None or not weight_files or diesel_file is None or advance_file is None:
                st.warning("Please upload Vehicle Master, Weight, Diesel, and Advance files to check vehicle numbers.")
            else:
                try:
                    mismatches = DataLoaderAndCleaner().check_vehicles_against_master(
                        vehicle_file=vehicle_master_file,
                        weight_files=weight_files,
                        diesel_file=diesel_file,
                        advance_file=advance_file,
                    )
                    if not mismatches:
                        st.success("All vehicle numbers are verified against the Vehicle Master file. You can now generate your billing report.")
                    else:
                        lines = [f"- **{fname}**: {', '.join(vehs)}" for fname, vehs in mismatches.items()]
                        st.warning(
                            "Some vehicle numbers were not found in the Vehicle Master file:\n"
                            + "\n".join(lines)
                            + "\n\nPlease fix any typing mistakes or ignore if intentional and proceed to Generate Billing Report."
                        )
                except Exception as exc:
                    st.error(f"Vehicle check failed: {exc}")

        generate_clicked = st.button(
            "Generate Billing Report",
            type="primary",
            use_container_width=True,
        )
        return weight_files, config_file, diesel_file, advance_file, vehicle_master_file, date_format, generate_clicked

    def handle_generate_click(
        self,
        weight_files: list[Any],
        config_file: Any,
        diesel_file: Any,
        advance_file: Any,
        date_format: str,
        vehicle_master_file: Any = None,
    ) -> None:
        """
        Validate inputs, clean via Class 1, aggregate via Class 2,
        build Excel workbook via Class 3, and save results in session_state.
        """
        if not weight_files or config_file is None or diesel_file is None or advance_file is None:
            missing_parts: list[str] = []
            if not weight_files:
                missing_parts.append("Route Weight File(s)")
            if config_file is None:
                missing_parts.append("Route_Config.xlsx")
            if diesel_file is None:
                missing_parts.append("Diesel File")
            if advance_file is None:
                missing_parts.append("Advance File")

            st.warning(f"Please upload all required files before generating: {', '.join(missing_parts)}.")
            return

        # Stop if user did not select or type a date format
        if not date_format or not str(date_format).strip():
            st.warning("Please select or enter a Date Format before generating the report.")
            return

        if vehicle_master_file is not None:
            try:
                mismatches = self.loader.check_vehicles_against_master(
                    vehicle_file=vehicle_master_file,
                    weight_files=weight_files,
                    diesel_file=diesel_file,
                    advance_file=advance_file,
                )
                if mismatches:
                    lines = [f"- **{fname}**: {', '.join(vehs)}" for fname, vehs in mismatches.items()]
                    st.error(
                        "Cannot generate billing report. These vehicle numbers are not in the Vehicle Master file:\n"
                        + "\n".join(lines)
                    )
                    return
            except Exception as exc:
                st.error(f"Vehicle check failed: {exc}")
                return

        try:
            with st.spinner("Cleaning and merging weight, diesel, and advance records..."):
                # Step 1: Clean data with Class 1
                cleaned: CleanedInputs = self.loader.load_all_inputs(
                    weight_files=weight_files,
                    config_file=config_file,
                    diesel_file=diesel_file,
                    advance_file=advance_file,
                    date_format=date_format.strip(),
                )

                # Step 2: Group, merge, and build per-vehicle packages with Class 2
                w_grouped = self.aggregator.group_weight_by_vehicle_route_date(cleaned.weight_df)
                l_grouped = self.aggregator.group_daily_log(cleaned.daily_log_df)
                merged_df = self.aggregator.merge_by_route_and_attach_rates(
                    w_grouped, l_grouped, cleaned.route_config_df
                )
                vehicle_datasets, summary_df = self.aggregator.build_vehicle_route_packages(merged_df, 
                    oil_by_vehicle_route=cleaned.oil_by_vehicle_route                                                                            
                )

                # Step 3: Build multi-sheet Excel workbooks with Class 3 (Owner + Driver & Labour)
                workbook_bytes: bytes = self.builder.build_workbook(
                    vehicle_data_map=vehicle_datasets,
                    summary_df=summary_df,
                    mode="owner",
                )
                driver_workbook_bytes: bytes = self.builder.build_workbook(
                    vehicle_data_map=vehicle_datasets,
                    summary_df=summary_df,
                    mode="driver_labour",
                )

            timestamp = datetime.now().strftime("%Y%m%d_%H%M")
            st.session_state[self.STATE_PROCESSED] = {
                "vehicle_datasets": vehicle_datasets,
                "summary_df": summary_df,
                "driver_workbook_bytes": driver_workbook_bytes,
            }
            st.session_state[self.STATE_NOTICES] = cleaned.notices
            st.session_state[self.STATE_WORKBOOK_BYTES] = workbook_bytes
            st.session_state[self.STATE_OUTPUT_FILENAME] = f"All_Vehicles_Bills_{timestamp}.xlsx"

            st.success(f"Report generated successfully for {len(vehicle_datasets)} vehicle-route sheet(s).")
            for note in cleaned.notices:
                st.info(note)

        except BillingSystemError as err:
            st.session_state.pop(self.STATE_PROCESSED, None)
            st.session_state.pop(self.STATE_WORKBOOK_BYTES, None)
            st.error(err.format_user_message())
        except Exception as exc:
            st.session_state.pop(self.STATE_PROCESSED, None)
            st.session_state.pop(self.STATE_WORKBOOK_BYTES, None)
            st.error(
                f"An unexpected error occurred while processing the files: {exc}\n"
                "Please verify that all uploaded Excel files are closed in Excel and properly formatted."
            )

    def render_download_and_search_section(self) -> tuple[str, str, str] | None:
        """
        Display the complete Excel download button, consolidated summary table,
        and searchable vehicle-route-bagasse dropdown.
        """
        processed: dict[str, Any] | None = st.session_state.get(self.STATE_PROCESSED)
        workbook_bytes: bytes | None = st.session_state.get(self.STATE_WORKBOOK_BYTES)
        output_filename: str = st.session_state.get(
            self.STATE_OUTPUT_FILENAME, "All_Vehicles_Bills.xlsx"
        )

        if processed is None or workbook_bytes is None or not processed["vehicle_datasets"]:
            return None

        st.divider()
        st.subheader("2. Download Complete Excel & Select Vehicle for Xerox")

        col_dl1, col_dl2, col_info = st.columns([2, 2, 3])
        with col_dl1:
            st.download_button(
                label="Download Owner Excel (All Vehicles)",
                data=workbook_bytes,
                file_name=output_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        with col_dl2:
            driver_bytes = processed.get("driver_workbook_bytes", b"")
            st.download_button(
                label="For Driver & Labour (Excel)",
                data=driver_bytes,
                file_name=f"Driver_Labour_{output_filename}",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        with col_info:
            st.info(
                f"Includes **SUMMARY** tab + **{len(processed['vehicle_datasets'])}** individual "
                "A4 print-ready vehicle sheets."
            )

        keys = list(processed["vehicle_datasets"].keys())
        label_to_key: dict[str, tuple[str, str, str]] = {}
        for key in keys:
            if len(key) == 3:
                veh, route, bagasse = key
            else:
                veh, route = key
                bagasse = ""
            bag_label = str(bagasse).strip() or "GENERAL"
            label_to_key[f"{veh} | {route} | {bag_label}"] = (
                str(veh),
                str(route),
                str(bagasse),
            )

        labels = list(label_to_key.keys())

        selected_label = st.selectbox(
            "Search & Select Vehicle (type digits like '19' to filter '1914'):",
            options=labels,
            index=0,
            help="Click and type any part of the vehicle number, route name, or bagasse type to filter instantly.",
        )

        return label_to_key[selected_label]





    def _build_a4_html(
        self,
        vehicle_no: str,
        route_name: str,
        bagasse_type: str,
        df: pd.DataFrame,
        view_mode: str = "Owner",
    ) -> str:
        """Build an exact A4 print-ready HTML document matching JAY JALARAM CARTING."""
        diesel_rate = float(df["Diesel_Rate"].iloc[0])
        per_ton_rate = float(df["Per_Ton_Rate"].iloc[0])

        rows_html: list[str] = []
        for idx, row in df.iterrows():
            no_val = int(idx) + 1
            date_str = pd.to_datetime(row["Date"]).strftime("%d/%m/%Y")
            w1 = float(row["W-1"])
            w2 = float(row["W-2"])
            tw = round(w1 + w2, 3)
            diesel_ltr = float(row["Diesel_Litre"])
            diesel_amt = round(diesel_ltr * diesel_rate, 2)
            advance = float(row["Advance"])
            remark = html.escape(str(row["Remark"]).strip())

            shade_class = "shaded" if int(idx) % 2 == 1 else ""
            rows_html.append(
                f"""
                <tr class="{shade_class}">
                    <td class="center">{no_val}</td>
                    <td class="center">{date_str}</td>
                    <td class="right">{self._format_num(w1, 3, blank_if_zero=True)}</td>
                    <td class="right">{self._format_num(w2, 3, blank_if_zero=True)}</td>
                    <td class="right bold">{self._format_num(tw, 3, blank_if_zero=False)}</td>
                    <td class="right">{self._format_num(diesel_ltr, 2, blank_if_zero=True)}</td>
                    <td class="right">{self._format_num(diesel_rate, 2, blank_if_zero=False)}</td>
                    <td class="right">{self._format_num(diesel_amt, 2, blank_if_zero=False)}</td>
                    <td class="right">{self._format_num(advance, 2, blank_if_zero=False)}</td>
                    <td class="left">{remark}</td>
                </tr>
                """
            )

        total_weight = round(float(df["T-WAIGHT"].sum()), 3)
        total_diesel_ltr = round(float(df["Diesel_Litre"].sum()), 2)
        total_diesel_amt = round(float((df["Diesel_Litre"] * diesel_rate).sum()), 2)
        total_advance = round(float(df["Advance"].sum()), 2)
        total_oil = round(float(df["Oil_Amount"].iloc[0]), 2) if "Oil_Amount" in df.columns else 0.0
        freight_total = round(total_weight * per_ton_rate, 2)
        net_payable = round(freight_total - total_advance - total_diesel_amt - total_oil, 2)

        safe_company = html.escape(self.COMPANY_NAME)
        safe_vehicle = html.escape(vehicle_no)
        safe_route = html.escape(route_name)
        safe_bagasse = html.escape((bagasse_type or "").strip() or "GENERAL")

        if view_mode == "Driver & Labour":
            labour_rate = round(float(df["Labour_Per_Tan_Rate"].iloc[0]), 2) if "Labour_Per_Tan_Rate" in df.columns and not df.empty else 0.0
            driver_pay = round(float(df["Driver_Payment"].iloc[0]), 2) if "Driver_Payment" in df.columns and not df.empty else 0.0
            labour_total = round(total_weight * labour_rate, 2)
            driver_net = round(labour_total + driver_pay - total_advance, 2)
            bill_info_rows_html = f"""
                            <tr><td class="bold">WEIGHT</td><td class="right bold">{self._format_num(total_weight, 3)}</td></tr>
                            <tr><td class="bold">LABOUR RATE</td><td class="right bold">{self._format_num(labour_rate, 2)}</td></tr>
                            <tr><td class="bold">LABOUR TOTAL</td><td class="right bold">{self._format_num(labour_total, 2)}</td></tr>
                            <tr><td class="bold">DRIVER PAYMENT</td><td class="right bold">{self._format_num(driver_pay, 2)}</td></tr>
                            <tr><td class="bold">ADVANCE</td><td class="right bold">{self._format_num(total_advance, 2)}</td></tr>
                            <tr class="net-row"><td>NET PAYABLE</td><td class="right">{self._format_num(driver_net, 2)}</td></tr>
            """
        else:
            bill_info_rows_html = f"""
                            <tr><td class="bold">WAIGHT</td><td class="right bold">{self._format_num(total_weight, 3)}</td></tr>
                            <tr><td class="bold">RATE</td><td class="right bold">{self._format_num(per_ton_rate, 2)}</td></tr>
                            <tr><td class="bold">TOTAL</td><td class="right bold">{self._format_num(freight_total, 2)}</td></tr>
                            <tr><td class="bold">ADVANCE</td><td class="right bold">{self._format_num(total_advance, 2)}</td></tr>
                            <tr><td class="bold">DISEL</td><td class="right bold">{self._format_num(total_diesel_amt, 2)}</td></tr>
                            <tr><td class="bold">OIL</td><td class="right bold">{self._format_num(total_oil, 2)}</td></tr>
                            <tr class="net-row"><td>NET PAYABLE</td><td class="right">{self._format_num(net_payable, 2)}</td></tr>
            """

        return f"""
        <!DOCTYPE html>
        <html>
        <head>
        <meta charset="utf-8" />
        <style>
            @page {{
                size: A4 portrait;
                margin: 8mm;
            }}
            * {{
                box-sizing: border-box;
                font-family: Arial, Helvetica, sans-serif;
            }}
            body {{
                margin: 0;
                padding: 10px;
                background: #f3f4f6;
                color: #000;
            }}
            .toolbar {{
                display: flex;
                justify-content: flex-end;
                margin-bottom: 10px;
            }}
            .print-btn {{
                background-color: #1f2937;
                color: #ffffff;
                border: none;
                padding: 10px 20px;
                font-size: 14px;
                font-weight: bold;
                border-radius: 6px;
                cursor: pointer;
                box-shadow: 0 2px 4px rgba(0,0,0,0.15);
            }}
            .print-btn:hover {{
                background-color: #111827;
            }}
            .sheet {{
                width: 194mm;
                margin: 0 auto;
                background: #ffffff;
                padding: 4mm;
                border: 1.5px solid #000;
            }}
            table {{
                width: 100%;
                border-collapse: collapse;
                font-size: 10.5px;
            }}
            th, td {{
                border: 1px solid #333;
                padding: 2.5px 4px;
                height: 17px;
            }}
            .banner {{
                font-size: 16px;
                font-weight: bold;
                text-align: center;
                background: #d9d9d9;
                padding: 5px;
                border: 1.5px solid #000;
            }}
            .sub-banner th {{
                font-size: 12px;
                font-weight: bold;
                background: #ededed;
                padding: 4px;
                border: 1.5px solid #000;
            }}
            .col-head th {{
                background: #d9d9d9;
                font-weight: bold;
                text-align: center;
                border-top: 1.5px solid #000;
                border-bottom: 1.5px solid #000;
            }}
            tr.shaded td {{
                background: #efefef;
            }}
            tr.total-row td {{
                background: #d9d9d9;
                font-weight: bold;
                border-top: 1.5px solid #000;
                border-bottom: 2px double #000;
            }}
            .center {{ text-align: center; }}
            .right {{ text-align: right; }}
            .left {{ text-align: left; }}
            .bold {{ font-weight: bold; }}

            .footer-grid {{
                display: flex;
                justify-content: space-between;
                align-items: flex-start;
                margin-top: 4px;
                gap: 8px;
            }}
            .summary-box {{
                width: 56%;
            }}
            .bill-box {{
                width: 42%;
            }}
            .box-title {{
                background: #d9d9d9;
                font-weight: bold;
                text-align: center;
                font-size: 11.5px;
                border: 1.5px solid #000;
            }}
            .net-row td {{
                background: #d9d9d9;
                font-weight: bold;
                border-top: 1.5px solid #000;
                border-bottom: 2px double #000;
            }}
            @media print {{
                body {{
                    background: #fff;
                    padding: 0;
                }}
                .toolbar {{
                    display: none !important;
                }}
                .sheet {{
                    width: 100%;
                    border: none;
                    padding: 0;
                }}
            }}
        </style>
        </head>
        <body>
            <div class="toolbar">
                <button class="print-btn" onclick="window.print()">Print / Xerox This Bill</button>
            </div>

            <div class="sheet">
                <table>
                    <tr>
                        <th colspan="10" class="banner">{safe_company}</th>
                    </tr>
                    <tr class="sub-banner">
                        <th colspan="3">{safe_vehicle}</th>
                        <th colspan="4">{safe_route}</th>
                        <th colspan="3">{safe_bagasse}</th>
                    </tr>
                    <tr class="col-head">
                        <th style="width: 4.5%;">NO</th>
                        <th style="width: 11.5%;">DATE</th>
                        <th style="width: 8.5%;">W-1</th>
                        <th style="width: 8.5%;">W-2</th>
                        <th style="width: 10%;">T-WAIGHT</th>
                        <th style="width: 7.5%;">DISEL</th>
                        <th style="width: 8.5%;">RATE</th>
                        <th style="width: 10.5%;">TOTAL</th>
                        <th style="width: 9.5%;">ADVANCE</th>
                        <th style="width: 21%;">REMARK</th>
                    </tr>
                    {''.join(rows_html)}
                    <tr class="total-row">
                        <td colspan="4" class="center">TOTAL</td>
                        <td class="right">{self._format_num(total_weight, 3)}</td>
                        <td class="right">{self._format_num(total_diesel_ltr, 2)}</td>
                        <td class="right">{self._format_num(diesel_rate, 2)}</td>
                        <td class="right">{self._format_num(total_diesel_amt, 2)}</td>
                        <td class="right">{self._format_num(total_advance, 2)}</td>
                        <td></td>
                    </tr>
                </table>

                <div class="footer-grid">
                    <div class="summary-box">
                        <table>
                            <tr><th colspan="4" class="box-title">summary</th></tr>
                            <tr>
                                <td class="bold">total waight</td>
                                <td class="right">{self._format_num(total_weight, 3)}</td>
                                <td class="right">{self._format_num(per_ton_rate, 2)}</td>
                                <td class="right bold">{self._format_num(freight_total, 2)}</td>
                            </tr>
                            <tr>
                                <td class="bold">total diesel</td>
                                <td class="right">{self._format_num(total_diesel_ltr, 2)}</td>
                                <td class="right">{self._format_num(diesel_rate, 2)}</td>
                                <td class="right bold">{self._format_num(total_diesel_amt, 2)}</td>
                            </tr>
                            <tr>
                                <td class="bold">total advance</td>
                                <td class="right">{self._format_num(total_advance, 2)}</td>
                                <td class="right">0</td>
                                <td class="right bold">{self._format_num(total_advance, 2)}</td>
                            </tr>
                        </table>
                    </div>

                    <div class="bill-box">
                        <table>
                            <tr><th colspan="2" class="box-title">BILL INFORMATION</th></tr>
                            {bill_info_rows_html}
                            </tr>
                        </table>
                    </div>
                </div>
            </div>
        </body>
        </html>
        """

    def render_printable_bill_preview(self, selected_key: tuple[str, str, str]) -> None:
        """
        Render the A4 printable bill preview for the selected (vehicle_no, route_name, bagasse_type)
        along with a 1-click Print / Xerox button.
        """
        processed: dict[str, Any] | None = st.session_state.get(self.STATE_PROCESSED)
        if processed is None or selected_key not in processed["vehicle_datasets"]:
            return

        vehicle_no, route_name, bagasse_type = selected_key
        df = processed["vehicle_datasets"][selected_key]

        bag_label = str(bagasse_type).strip() or "GENERAL"
        st.subheader(f"3. A4 Xerox Preview — {vehicle_no} | {route_name} | {bag_label}")
        view_mode = st.radio("Select Bill View", ["Owner", "Driver & Labour"], horizontal=True)
        html_doc = self._build_a4_html(vehicle_no, route_name, bagasse_type, df, view_mode=view_mode)

        estimated_height = max(560, 340 + len(df) * 24)
        components.html(html_doc, height=estimated_height, scrolling=True)

    def run(self) -> None:
        """Main Streamlit entry point."""
        st.set_page_config(
            page_title=f"{self.COMPANY_NAME} — Billing Automation",
            layout="wide",
        )
        st.title(f"{self.COMPANY_NAME} — Automated Vehicle Billing")
        

        weight_files, config_file, diesel_file, advance_file, vehicle_master_file, date_format, generate_clicked = self.render_upload_section()

        if generate_clicked:
            self.handle_generate_click(
                weight_files, config_file, diesel_file, advance_file, date_format, vehicle_master_file
            )

        selected_key = self.render_download_and_search_section()
        if selected_key is not None:
            self.render_printable_bill_preview(selected_key)

        st.markdown(
        "<div style='text-align:center; color:#888; font-size:0.75rem; margin-top:6.5rem;'>Made by Yash</div>",
        unsafe_allow_html=True,
    )


if __name__ == "__main__":
    app = BillingStreamlitApp()
    app.run()