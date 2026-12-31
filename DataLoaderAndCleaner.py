"""
Class 1: DataLoaderAndCleaner
Simple, short, and robust data loading and cleaning for the carting billing system.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import re
from typing import Any, BinaryIO, Sequence

import pandas as pd

from exceptions import InvalidInputFileError, RouteConfigMismatchError


@dataclass
class CleanedInputs:
    """Holds cleaned DataFrames and skip notices for downstream steps."""

    route_config_df: pd.DataFrame
    weight_df: pd.DataFrame
    daily_log_df: pd.DataFrame
    notices: list[str]
    oil_by_vehicle_route: dict[tuple[str, str], float] = field(default_factory=dict)


class DataLoaderAndCleaner:
    """Loads weight files, Route_Config, and Daily_Log and cleans every row safely."""

    
    @staticmethod
    def _format_col_name(col: str) -> str:
        cleaned = " ".join(str(col).strip().replace("_", " ").split())
        return "_".join(word.capitalize() for word in cleaned.split(" ")) if cleaned else ""
    

    def keep_and_clean_columns(
        self,
        df: pd.DataFrame,
        allowed_columns: list[str]
    ) -> pd.DataFrame:

        if df.empty:
            return pd.DataFrame(columns=allowed_columns)

        allowed_lookup = {
            self._format_col_name(c).lower(): self._format_col_name(c)
            for c in allowed_columns
        }

        rename_map = {}

        for raw_col in df.columns:
            norm_key = self._format_col_name(str(raw_col)).lower()

            if norm_key in allowed_lookup:
                rename_map[raw_col] = allowed_lookup[norm_key]

        df_renamed = df.rename(columns=rename_map)

        kept_cols = [col for col in allowed_columns if col in df_renamed.columns]

        return df_renamed[kept_cols].copy()
    


    def _clean_text_and_rows(
        self,
        df: pd.DataFrame,
        file_name: str,
        notices: list[str],
    ) -> pd.DataFrame:
        """
        1. Trim spaces from all text cells and treat empty/space-only cells as missing.
        2. Track exact Excel row numbers (+2 because row 1 is the header).
        3. Skip completely empty rows and add a clear notice.
        """
        df = df.copy()
        df.columns = [str(col).strip() for col in df.columns]

        # Excel row 1 is header, so DataFrame index 0 is Excel row 2
        df["_excel_row"] = df.index + 2

        # Strip spaces and turn blank/space-only values into <NA>
        for col in df.columns:
            if col == "_excel_row":
                continue
            df[col] = df[col].apply(
                lambda x: pd.NA
                if pd.isna(x) or (isinstance(x, str) and x.strip() == "")
                else (x.strip() if isinstance(x, str) else x)
            )

        # Find rows where every column (except _excel_row) is empty
        data_cols = [c for c in df.columns if c != "_excel_row"]
        empty_mask = df[data_cols].isna().all(axis=1)

        if empty_mask.any():
            empty_rows = df.loc[empty_mask, "_excel_row"].astype(int).tolist()
            notices.append(
                f"Skipped completely empty row(s) in '{file_name}' at row(s): {empty_rows}."
            )
            df = df.loc[~empty_mask].copy()

        return df.reset_index(drop=True)

    

    def _parse_any_date(
        self,
        series: pd.Series,
        file_name: str,
        row_numbers: pd.Series,
        date_format: str,
    ) -> pd.Series:
        """
        Parse dates strictly according to the user-selected date_format
        (e.g., DD/MM/YYYY, MM/DD/YYYY, YYYY-MM-DD, DD-MM-YYYY).
        """
        fmt = (date_format or "").strip().upper()
        if not fmt:
            raise InvalidInputFileError(
                "Date format is required before processing files.",
                file_name=file_name,
                hint="Please select or provide a date format (such as DD/MM/YYYY or MM/DD/YYYY) and try again.",
            )

        # Missing date is strictly an error because billing/money depends on exact date
        if series.isna().any():
            bad_rows = row_numbers[series.isna()].astype(int).tolist()
            raise InvalidInputFileError(
                f"Date is missing in '{file_name}' at row(s): {bad_rows}.",
                file_name=file_name,
                hint="Fill the Date column for the listed row(s).",
            )

        format_map = {
            "DD/MM/YYYY": "%d/%m/%Y",
            "DD-MM-YYYY": "%d-%m-%Y",
            "MM/DD/YYYY": "%m/%d/%Y",
            "MM-DD-YYYY": "%m-%d-%Y",
            "YYYY-MM-DD": "%Y-%m-%d",
            "YYYY/MM/DD": "%Y/%m/%d",
        }

        if fmt not in format_map:
            raise InvalidInputFileError(
                f"Unsupported date format '{date_format}'.",
                file_name=file_name,
                hint="Choose a supported format such as DD/MM/YYYY, MM/DD/YYYY, or YYYY-MM-DD.",
            )

        strptime_fmt = format_map[fmt]
        parsed_list: list[pd.Timestamp] = []
        bad_rows: list[int] = []

        for val, excel_row in zip(series, row_numbers):
            # Already a datetime/Timestamp/Excel date
            if isinstance(val, (pd.Timestamp,)):
                parsed_list.append(pd.Timestamp(val).normalize())
                continue

            text = str(val).strip()
            dt = pd.to_datetime(text, format=strptime_fmt, errors="coerce")

            if pd.isna(dt):
                bad_rows.append(int(excel_row))
            else:
                parsed_list.append(dt.normalize())

        if bad_rows:
            raise InvalidInputFileError(
                f"Invalid date in '{file_name}' at row(s): {bad_rows} for format '{fmt}'.",
                file_name=file_name,
                hint=f"Make sure dates in row(s) {bad_rows} match the selected format '{fmt}'.",
            )

        return pd.Series(parsed_list, index=series.index)

    

    def _clean_number(
        self,
        series: pd.Series,
        col_name: str,
        file_name: str,
        row_numbers: pd.Series,
        round_to: int = 2,
        allow_zero: bool = True,
        allow_negative: bool = False,
    ) -> pd.Series:
        """
        Validate numeric columns, default missing Diesel/Advance to 0 if allowed,
        block negative numbers by default, reject text or invalid/non-positive rates
        with exact row numbers, and round values cleanly.
        """
        cleaned_list: list[float] = []
        bad_rows: list[int] = []

        for val, excel_row in zip(series, row_numbers):
            # Handle empty cell
            if pd.isna(val):
                if allow_zero:
                    cleaned_list.append(0.0)
                else:
                    bad_rows.append(int(excel_row))
                continue

            # Convert string/numeric text to float safely
            try:
                num = float(str(val).replace(",", "").strip())
            except ValueError:
                bad_rows.append(int(excel_row))
                continue

            # Reject NaN, negative values (unless explicitly allowed), or zero/negative rates
            is_invalid_num = (
                pd.isna(num)
                or (not allow_negative and num < 0)
                or (not allow_zero and num <= 0)
            )
            if is_invalid_num:
                bad_rows.append(int(excel_row))
                continue

            cleaned_list.append(round(num, round_to))

        if bad_rows:
            if not allow_zero:
                rule_text = "valid positive numbers greater than 0"
            elif not allow_negative:
                rule_text = "valid non-negative numbers (0 or greater)"
            else:
                rule_text = "valid numbers"

            raise InvalidInputFileError(
                f"Invalid value in '{col_name}' of '{file_name}' at row(s): {bad_rows}.",
                file_name=file_name,
                hint=f"Enter {rule_text} in '{col_name}' for the listed row(s).",
            )

        return pd.Series(cleaned_list, index=series.index, dtype="float64")


    

    def load_route_config(
        self,
        config_file: BinaryIO | str | Path,
        notices: list[str] | None = None,
    ) -> pd.DataFrame:
        """Load Route_Config sheet, clean Route names, and validate rates."""
        if notices is None:
            notices = []

        file_name = getattr(config_file, "name", None) or str(config_file)
        file_name = Path(file_name).name

        try:
            if hasattr(config_file, "seek"):
                config_file.seek(0)
            raw_df = pd.read_excel(config_file, sheet_name="Route_Config", engine="openpyxl")
            raw_df = self.keep_and_clean_columns(
                    raw_df,
                    ["Route", "Bagasse_Type", "Per_Ton_Rate", "Diesel_Rate", "Driver_Payment", "Labour_Per_Tan_Rate"]
                )
        except Exception as exc:
            raise InvalidInputFileError(
                f"Could not read 'Route_Config' sheet from '{file_name}': {exc}",
                file_name=file_name,
                sheet_name="Route_Config",
            ) from exc

        df = self._clean_text_and_rows(raw_df, file_name, notices)

        required = ["Route", "Bagasse_Type", "Per_Ton_Rate", "Diesel_Rate", "Driver_Payment", "Labour_Per_Tan_Rate"]
        missing_cols = [c for c in required if c not in df.columns]
        if missing_cols:
            raise InvalidInputFileError(
                f"Missing column(s) in '{file_name}' (Route_Config).",
                file_name=file_name,
                sheet_name="Route_Config",
                missing_columns=missing_cols,
            )

        if df["Route"].isna().any():
            bad_rows = df.loc[df["Route"].isna(), "_excel_row"].astype(int).tolist()
            raise InvalidInputFileError(
                f"Route name is missing in '{file_name}' at row(s): {bad_rows}.",
                file_name=file_name,
                sheet_name="Route_Config",
            )

        if df["Bagasse_Type"].isna().any():
            bad_rows = df.loc[df["Bagasse_Type"].isna(), "_excel_row"].astype(int).tolist()
            raise InvalidInputFileError(
                f"Bagasse_Type is missing in '{file_name}' at row(s): {bad_rows}.",
                file_name=file_name,
                sheet_name="Route_Config",
            )

        # Normalize Route and Bagasse_Type to uppercase without extra spaces
        df["Route"] = df["Route"].astype(str).apply(lambda s: re.sub(r"\s+", " ", s.strip().upper()))
        df["Bagasse_Type"] = df["Bagasse_Type"].astype(str).apply(lambda s: re.sub(r"\s+", " ", s.strip().upper()))
        df["Per_Ton_Rate"] = self._clean_number(
            df["Per_Ton_Rate"], "Per_Ton_Rate", file_name, df["_excel_row"], round_to=2, allow_zero=False
        )
        df["Diesel_Rate"] = self._clean_number(
            df["Diesel_Rate"], "Diesel_Rate", file_name, df["_excel_row"], round_to=2, allow_zero=False
        )
        df["Driver_Payment"] = self._clean_number(
            df["Driver_Payment"], "Driver_Payment", file_name, df["_excel_row"], round_to=2, allow_zero=True
        )
        df["Labour_Per_Tan_Rate"] = self._clean_number(
            df["Labour_Per_Tan_Rate"], "Labour_Per_Tan_Rate", file_name, df["_excel_row"], round_to=2, allow_zero=True
        )

        return df[["Route", "Bagasse_Type", "Per_Ton_Rate", "Diesel_Rate", "Driver_Payment", "Labour_Per_Tan_Rate"]].drop_duplicates(
            subset=["Route", "Bagasse_Type"], keep="last"
        ).reset_index(drop=True)



    def _clean_and_merge_diesel_advance(
        self,
        diesel_file: BinaryIO | str | Path,
        advance_file: BinaryIO | str | Path,
        valid_routes: set[str],
        date_format: str,
        notices: list[str],
        weight_df: pd.DataFrame | None = None,
    ) -> pd.DataFrame:
        """
        Read Diesel and Advance files separately, clean columns/dates/numbers,
        group by (Date, Vehicle_No, Route), and full-outer-join them.
        """
        empty_cols = ["Date", "Vehicle_No", "Diesel_Litre", "Advance", "Remark", "Route"]

        # 1. Read & clean Diesel file
        d_name = Path(getattr(diesel_file, "name", None) or str(diesel_file)).name
        try:
            if hasattr(diesel_file, "seek"):
                diesel_file.seek(0)
            raw_d = pd.read_excel(diesel_file, sheet_name=0, engine="openpyxl")
        except Exception as exc:
            raise InvalidInputFileError(
                f"Could not read Diesel file '{d_name}': {exc}",
                file_name=d_name,
            ) from exc

        raw_d = self.keep_and_clean_columns(
            raw_d, ["Date", "Vehicle_No", "Diesel_Litre", "Route", "Remark", "Total", "Rate"]
        )
        df_d = self._clean_text_and_rows(raw_d, d_name, notices)

        for col in ["Date", "Vehicle_No", "Diesel_Litre", "Route"]:
            if col not in df_d.columns:
                raise InvalidInputFileError(f"Missing '{col}' in '{d_name}'.", file_name=d_name)

        oil_map: dict[tuple[str, str], float] = {}

        if not df_d.empty:
            if df_d["Vehicle_No"].isna().any():
                bad_rows = df_d.loc[df_d["Vehicle_No"].isna(), "_excel_row"].astype(int).tolist()
                raise InvalidInputFileError(
                    f"Vehicle_No missing in '{d_name}' at row(s): {bad_rows}.",
                    file_name=d_name,
                )

            bad_rows = df_d["Route"].isna() | (df_d["Route"].astype(str).str.strip() == "")
            if bad_rows.any():
                rows = [int(i) + 2 for i in df_d.index[bad_rows]]
                raise InvalidInputFileError(f"Diesel file mein Route blank hai (rows: {rows}).")

            df_d["Date"] = self._parse_any_date(df_d["Date"], d_name, df_d["_excel_row"], date_format)
            df_d["Vehicle_No"] = df_d["Vehicle_No"].astype(str).apply(
                lambda v: re.sub(r"[^A-Z0-9]", "", v.strip().upper())
            )
            df_d["Diesel_Litre"] = self._clean_number(
                df_d["Diesel_Litre"], "Diesel_Litre", d_name, df_d["_excel_row"], round_to=2, allow_zero=True
            )
            if "Route" in df_d.columns:
                df_d["Route"] = df_d["Route"].fillna("").astype(str).apply(
                    lambda r: re.sub(r"\s+", " ", r.strip().upper())
                )
            else:
                df_d["Route"] = ""

            oil_map: dict[tuple[str, str], float] = {}
            if not df_d.empty and "Remark" in df_d.columns:
                remark_str = df_d["Remark"].fillna("").astype(str).str.lower()
                oil_mask = remark_str.str.contains("oil", na=False)

                if oil_mask.any():
                    oil_df = df_d.loc[oil_mask].copy()
                    oil_df["Route"] = oil_df["Route"].fillna("").astype(str).str.strip().str.upper()
                    oil_df["Vehicle_No"] = oil_df["Vehicle_No"].astype(str).str.strip().str.upper()

                    def _to_num(col_name: str) -> pd.Series:
                        if col_name not in oil_df.columns:
                            return pd.Series(float("nan"), index=oil_df.index, dtype="float64")
                        cleaned = oil_df[col_name].astype(str).str.replace(",", "", regex=False).str.strip()
                        return pd.to_numeric(cleaned, errors="coerce")

                    total_amt = _to_num("Total")
                    rates = _to_num("Rate")
                    litres = pd.to_numeric(oil_df["Diesel_Litre"], errors="coerce").fillna(0.0)

                    oil_df["Oil_Amount"] = total_amt.fillna(litres * rates).fillna(0.0).round(2)
                    oil_map = oil_df.groupby(["Vehicle_No", "Route"])["Oil_Amount"].sum().round(2).to_dict()

                    df_d = df_d.loc[~oil_mask].copy()
                    # print("OIL_ROWS_DEBUG:")
                    # cols_to_show = [c for c in ["Date", "Vehicle_No", "Route", "Diesel_Litre", "Total", "Rate", "Remark", "Oil_Amount"] if c in oil_df.columns]
                    # print(oil_df[cols_to_show].to_string())

            d_grouped = (
                df_d.groupby(["Date", "Vehicle_No", "Route"], as_index=False)["Diesel_Litre"]
                .sum()
            )
            d_grouped["Diesel_Litre"] = d_grouped["Diesel_Litre"].round(2)
        else:
            d_grouped = pd.DataFrame(columns=["Date", "Vehicle_No", "Route", "Diesel_Litre"])

        # 2. Read & clean Advance file
        a_name = Path(getattr(advance_file, "name", None) or str(advance_file)).name
        try:
            if hasattr(advance_file, "seek"):
                advance_file.seek(0)
            raw_a = pd.read_excel(advance_file, sheet_name=0, engine="openpyxl")
        except Exception as exc:
            raise InvalidInputFileError(
                f"Could not read Advance file '{a_name}': {exc}",
                file_name=a_name,
            ) from exc

        raw_a = self.keep_and_clean_columns(raw_a, ["Date", "Vehicle_No", "Advance", "Remark", "Route"])
        df_a = self._clean_text_and_rows(raw_a, a_name, notices)

        for col in ["Date", "Vehicle_No", "Advance"]:
            if col not in df_a.columns:
                raise InvalidInputFileError(f"Missing '{col}' in '{a_name}'.", file_name=a_name)

        if not df_a.empty:
            if df_a["Vehicle_No"].isna().any():
                bad_rows = df_a.loc[df_a["Vehicle_No"].isna(), "_excel_row"].astype(int).tolist()
                raise InvalidInputFileError(
                    f"Vehicle_No missing in '{a_name}' at row(s): {bad_rows}.",
                    file_name=a_name,
                )

            df_a["Date"] = self._parse_any_date(df_a["Date"], a_name, df_a["_excel_row"], date_format)
            df_a["Vehicle_No"] = df_a["Vehicle_No"].astype(str).apply(
                lambda v: re.sub(r"[^A-Z0-9]", "", v.strip().upper())
            )
            df_a["Advance"] = self._clean_number(
                df_a["Advance"], "Advance", a_name, df_a["_excel_row"], round_to=2, allow_zero=True
            )
            df_a["Remark"] = (
                df_a["Remark"].fillna("").astype(str).str.strip()
                if "Remark" in df_a.columns
                else ""
            )

            # Auto-assign Advance Route from vehicle's most frequent Route in weight_df
            top_route_map: dict[str, str] = {}
            if weight_df is not None and not weight_df.empty:
                valid_w = weight_df[weight_df["Route"].fillna("").astype(str).str.strip() != ""]
                if not valid_w.empty:
                    top_route_map = (
                        valid_w.groupby("Vehicle_No")["Route"]
                        .agg(lambda s: s.value_counts().index[0])
                        .to_dict()
                    )

            advance_vehicles = sorted(set(df_a["Vehicle_No"].dropna()))
            for veh in advance_vehicles:
                if veh not in top_route_map:
                    notices.append(
                        f"{veh} ne advance liya hai, lekin weight file mein uska record nahi hai."
                    )

            df_a["Route"] = df_a["Vehicle_No"].map(top_route_map).fillna("")

            a_grouped = df_a.groupby(["Date", "Vehicle_No", "Route"], as_index=False).agg(
                Advance=("Advance", "sum"),
                Remark=("Remark", lambda s: " | ".join(x for x in s if x)),
            )
            a_grouped["Advance"] = a_grouped["Advance"].round(2)
        else:
            a_grouped = pd.DataFrame(columns=["Date", "Vehicle_No", "Route", "Advance", "Remark"])

        # 3. Full Outer Join on (Date, Vehicle_No, Route)
        if d_grouped.empty and a_grouped.empty:
            return pd.DataFrame(columns=empty_cols), oil_map

        merged = pd.merge(
            d_grouped,
            a_grouped,
            on=["Date", "Vehicle_No", "Route"],
            how="outer",
        )
        merged["Diesel_Litre"] = merged["Diesel_Litre"].fillna(0.0).round(2)
        merged["Advance"] = merged["Advance"].fillna(0.0).round(2)
        merged["Remark"] = merged["Remark"].fillna("").astype(str).str.strip()
        merged["Route"] = merged["Route"].fillna("").astype(str).str.strip()

        # Check non-empty routes against Route_Config
        non_empty_routes = set(merged["Route"]) - {""}
        unmatched_routes = sorted(non_empty_routes - valid_routes)
        if unmatched_routes:
            raise RouteConfigMismatchError(
                "Diesel/Advance file(s) have route(s) not present in Route_Config.",
                unmatched_routes=unmatched_routes,
                source_name=f"{d_name}, {a_name}",
            )

        return merged[empty_cols].reset_index(drop=True), oil_map
    

    def load_all_inputs(
        self,
        weight_files: Sequence[BinaryIO | str | Path],
        config_file: BinaryIO | str | Path,
        diesel_file: BinaryIO | str | Path,
        advance_file: BinaryIO | str | Path,
        date_format: str,

    ) -> CleanedInputs:
        """Load and clean Route_Config, all route-named Weight files, and Daily_Log."""
        
        # Stop immediately if date_format is missing or blank
        if not date_format or not str(date_format).strip():
            raise InvalidInputFileError(
                "Date format is missing. Please select a date format first.",
                hint="Choose the date format (for example, DD/MM/YYYY or MM/DD/YYYY) before generating bills.",
            )
        
        
        notices: list[str] = []
        route_config_df = self.load_route_config(config_file, notices=notices)
        valid_routes = set(route_config_df["Route"])
        valid_route_bagasse = set(zip(route_config_df["Route"], route_config_df["Bagasse_Type"]))

        if not weight_files:
            raise InvalidInputFileError("Please upload at least one route weight Excel file.")

        weight_frames: list[pd.DataFrame] = []

        for w_file in weight_files:
            w_name = Path(getattr(w_file, "name", None) or str(w_file)).name
            # Extract route name from file name and normalize to uppercase
            route_name = re.sub(r"\s+", " ", Path(w_name).stem.strip().upper())
            if not route_name:
                raise InvalidInputFileError(f"Weight file '{w_name}' se Route nahi mila.")

            if route_name not in valid_routes:
                raise RouteConfigMismatchError(
                    f"Route '{route_name}' from file '{w_name}' is not in Route_Config.",
                    unmatched_routes=[route_name],
                    source_name=w_name,
                )


            try:
                if hasattr(w_file, "seek"):
                    w_file.seek(0)
                raw_w = pd.read_excel(w_file, sheet_name=0, engine="openpyxl")
            except Exception as exc:
                raise InvalidInputFileError(
                    f"Could not read weight file '{w_name}': {exc}",
                    file_name=w_name,
                ) from exc

            raw_w = self.keep_and_clean_columns(raw_w, ["Date", "Vehicle_No", "Weight", "Bagasse_Type"])
            df_w = self._clean_text_and_rows(raw_w, w_name, notices)

            req_w = ["Date", "Vehicle_No", "Weight", "Bagasse_Type"]
            missing_w = [c for c in req_w if c not in df_w.columns]
            if missing_w:
                raise InvalidInputFileError(
                    f"Missing column(s) in '{w_name}'.",
                    file_name=w_name,
                    missing_columns=missing_w,
                )

            if df_w.empty:
                continue

            if df_w["Vehicle_No"].isna().any():
                bad_rows = df_w.loc[df_w["Vehicle_No"].isna(), "_excel_row"].astype(int).tolist()
                raise InvalidInputFileError(
                    f"Vehicle_No is missing in '{w_name}' at row(s): {bad_rows}.",
                    file_name=w_name,
                )

            if df_w["Bagasse_Type"].isna().any():
                bad_rows = df_w.loc[df_w["Bagasse_Type"].isna(), "_excel_row"].astype(int).tolist()
                raise InvalidInputFileError(
                    f"Bagasse_Type is missing in '{w_name}' at row(s): {bad_rows}.",
                    file_name=w_name,
                )

            df_w["Date"] = self._parse_any_date(df_w["Date"], w_name, df_w["_excel_row"], date_format)
            # Remove hyphens and spaces from Vehicle_No so 'GJ-31T-1914' and 'gj 31t 1914' match cleanly
            df_w["Vehicle_No"] = df_w["Vehicle_No"].astype(str).apply(
                lambda v: re.sub(r"[^A-Z0-9]", "", v.strip().upper())
            )
            df_w["Bagasse_Type"] = df_w["Bagasse_Type"].astype(str).apply(
                lambda s: re.sub(r"\s+", " ", s.strip().upper())
            )
            df_w["Weight"] = self._clean_number(
                df_w["Weight"], "Weight", w_name, df_w["_excel_row"], round_to=3, allow_zero=True
            )
            df_w["Route"] = route_name

            unmatched_types = sorted({bt for bt in df_w["Bagasse_Type"] if (route_name, bt) not in valid_route_bagasse})
            if unmatched_types:
                raise RouteConfigMismatchError(
                    f"Route '{route_name}' with Bagasse_Type {unmatched_types} in '{w_name}' is not in Route_Config.",
                    unmatched_routes=[f"{route_name} ({bt})" for bt in unmatched_types],
                    source_name=w_name,
                )

            weight_frames.append(df_w[["Date", "Vehicle_No", "Weight", "Route", "Bagasse_Type"]])

        combined_weight_df = (
            pd.concat(weight_frames, ignore_index=True)
            if weight_frames
            else pd.DataFrame(columns=["Date", "Vehicle_No", "Weight", "Route", "Bagasse_Type"])
        )

        cleaned_log_df, oil_map = self._clean_and_merge_diesel_advance(
            diesel_file=diesel_file,
            advance_file=advance_file,
            valid_routes=valid_routes,
            date_format=date_format,
            notices=notices,
            weight_df=combined_weight_df,
        )

    

        return CleanedInputs(
            route_config_df=route_config_df,
            weight_df=combined_weight_df,
            daily_log_df=cleaned_log_df,
            notices=notices,
            oil_by_vehicle_route=oil_map,
        )

    @staticmethod
    def _clean_vehicle_series(series: pd.Series) -> set[str]:
        """Normalize full Vehicle_No values (e.g. GJ31T1914) and return unique non-empty set."""
        cleaned = series.dropna().astype(str).apply(lambda v: re.sub(r"[^A-Z0-9]", "", v.strip().upper()))
        return {v for v in cleaned if v}

    def load_vehicle_master(self, vehicle_file: BinaryIO | str | Path) -> set[str]:
        """Load and clean the master Vehicle_No Excel file."""
        file_name = Path(getattr(vehicle_file, "name", None) or str(vehicle_file)).name
        try:
            if hasattr(vehicle_file, "seek"):
                vehicle_file.seek(0)
            raw_df = pd.read_excel(vehicle_file, sheet_name=0, engine="openpyxl")
        except Exception as exc:
            raise InvalidInputFileError(
                f"Could not read vehicle master file '{file_name}': {exc}",
                file_name=file_name,
            ) from exc

        raw_df = self.keep_and_clean_columns(raw_df, ["Vehicle_No"])
        df = self._clean_text_and_rows(raw_df, file_name, [])
        if "Vehicle_No" not in df.columns:
            raise InvalidInputFileError(
                f"Missing column 'Vehicle_No' in '{file_name}'.",
                file_name=file_name,
                missing_columns=["Vehicle_No"],
            )
        return self._clean_vehicle_series(df["Vehicle_No"])

    def check_vehicles_against_master(
        self,
        vehicle_file: BinaryIO | str | Path,
        weight_files: Sequence[BinaryIO | str | Path],
        diesel_file: BinaryIO | str | Path,
        advance_file: BinaryIO | str | Path,
    ) -> dict[str, list[str]]:
        """
        Clean master, weight, diesel, and advance files, then return any full Vehicle_No
        values present in weight/diesel/advance that are missing from the master file.
        """
        master_vehicles = self.load_vehicle_master(vehicle_file)
        mismatches: dict[str, list[str]] = {}

        def _extract_vehicles(src: BinaryIO | str | Path) -> tuple[str, set[str]]:
            fname = Path(getattr(src, "name", None) or str(src)).name
            if hasattr(src, "seek"):
                src.seek(0)
            raw = pd.read_excel(src, sheet_name=0, engine="openpyxl")
            raw = self.keep_and_clean_columns(raw, ["Vehicle_No"])
            cleaned_df = self._clean_text_and_rows(raw, fname, [])
            if "Vehicle_No" not in cleaned_df.columns or cleaned_df.empty:
                return fname, set()
            return fname, self._clean_vehicle_series(cleaned_df["Vehicle_No"])

        for src in [*weight_files, diesel_file, advance_file]:
            if src is None:
                continue
            fname, found = _extract_vehicles(src)
            missing = sorted(found - master_vehicles)
            if missing:
                mismatches[fname] = missing

        return mismatches