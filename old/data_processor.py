"""
Data cleaning, normalization, aggregation, and merging module for the Carting Billing System.

Uses pandas to transform raw route-named weight files, Route_Config, and Daily_Log
into clean, chronologically sorted per-(Vehicle, Route) datasets and a consolidated summary.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re
from typing import Any, BinaryIO, Sequence

import pandas as pd

from exceptions import InvalidInputFileError, RouteConfigMismatchError


@dataclass(frozen=True)
class ProcessedBillingData:
    """Container returned by BillingDataProcessor with per-vehicle datasets and summary."""

    vehicle_datasets: dict[tuple[str, str], pd.DataFrame]
    summary_df: pd.DataFrame
    route_config_df: pd.DataFrame


class BillingDataProcessor:
    """Handles validation, normalization, aggregation, and merging of billing Excel inputs."""

    ROUTE_CONFIG_SHEET = "Route_Config"
    DAILY_LOG_SHEET = "Daily_Log"

    REQUIRED_CONFIG_COLS = ("Route", "Per_Ton_Rate", "Diesel_Rate")
    REQUIRED_WEIGHT_COLS = ("Date", "Vehicle_No", "Weight")
    REQUIRED_LOG_COLS = ("Date", "Vehicle_No", "Diesel_Litre", "Advance", "Remark", "Route")

    @staticmethod
    def _get_file_name(file_obj: Any, fallback: str = "uploaded_file.xlsx") -> str:
        """Extract clean file name from Streamlit UploadedFile, Path, or string."""
        if hasattr(file_obj, "name") and file_obj.name:
            return Path(str(file_obj.name)).name
        if isinstance(file_obj, (str, Path)):
            return Path(file_obj).name
        return fallback

    @staticmethod
    def _clean_route_name(raw_route: Any) -> str:
        """Standardize route text (trimmed, uppercase, collapsed internal spaces)."""
        if pd.isna(raw_route):
            return ""
        text = str(raw_route).strip().upper()
        return re.sub(r"\s+", " ", text)

    @staticmethod
    def _normalize_vehicle_pair(raw_vehicle: Any) -> tuple[str, str]:
        """
        Return (match_key, display_vehicle_no) with hyphens/spaces removed
        so 'GJ-31T-1914' and 'gj31t1914' both become 'GJ31T1914'.
        """
        if pd.isna(raw_vehicle):
            return "", ""
        clean_no = re.sub(r"[^A-Z0-9]", "", str(raw_vehicle).strip().upper())
        return clean_no, clean_no

    @classmethod
    def _read_excel_sheet(
        cls,
        file_obj: BinaryIO | str | Path,
        sheet_name: str | int = 0,
        *,
        display_sheet_name: str | None = None,
    ) -> pd.DataFrame:
        """Safely read an Excel sheet and raise InvalidInputFileError on failure."""
        file_name = cls._get_file_name(file_obj)
        label = display_sheet_name or (sheet_name if isinstance(sheet_name, str) else "Sheet 1")

        try:
            if hasattr(file_obj, "seek"):
                file_obj.seek(0)
            df = pd.read_excel(file_obj, sheet_name=sheet_name, engine="openpyxl")
        except ValueError as exc:
            raise InvalidInputFileError(
                f"Required sheet '{label}' was not found in '{file_name}'.",
                file_name=file_name,
                sheet_name=label,
                hint=f"Make sure the workbook contains a tab named exactly '{label}'.",
            ) from exc
        except Exception as exc:
            raise InvalidInputFileError(
                f"Unable to read '{file_name}'. The file may be corrupted or password-protected.",
                file_name=file_name,
                sheet_name=label,
                hint="Open the file in Excel, save it again as a standard .xlsx workbook, and re-upload.",
            ) from exc

        df.columns = [str(col).strip() for col in df.columns]
        df = df.dropna(how="all")
        return df

    @classmethod
    def _validate_required_columns(
        cls,
        df: pd.DataFrame,
        required_cols: Sequence[str],
        *,
        file_name: str,
        sheet_name: str,
    ) -> None:
        """Ensure all expected columns exist in the DataFrame."""
        missing = [col for col in required_cols if col not in df.columns]
        if missing:
            raise InvalidInputFileError(
                f"Missing required column(s) in '{file_name}' ({sheet_name}).",
                file_name=file_name,
                sheet_name=sheet_name,
                missing_columns=missing,
            )

    @classmethod
    def _parse_dates(
        cls,
        series: pd.Series,
        *,
        file_name: str,
        sheet_name: str,
    ) -> pd.Series:
        """Parse DD/MM/YYYY or Excel date values cleanly and report invalid dates."""
        parsed = pd.to_datetime(series, dayfirst=True, errors="coerce")
        invalid_mask = series.notna() & parsed.isna()
        if invalid_mask.any():
            bad_samples = series[invalid_mask].astype(str).unique()[:3].tolist()
            raise InvalidInputFileError(
                f"Invalid date values found in '{file_name}' ({sheet_name}): {', '.join(bad_samples)}.",
                file_name=file_name,
                sheet_name=sheet_name,
                hint="Use DD/MM/YYYY format (for example, 02/11/2026) in the Date column.",
            )
        return parsed.dt.normalize()

    @classmethod
    def _parse_numeric(
        cls,
        series: pd.Series,
        *,
        col_name: str,
        file_name: str,
        sheet_name: str,
        fill_na: float | None = 0.0,
    ) -> pd.Series:
        """Convert column to float safely, raising a clear error on non-numeric text."""
        cleaned = series.replace(r"^\s*$", pd.NA, regex=True)
        numeric = pd.to_numeric(cleaned, errors="coerce")
        invalid_mask = cleaned.notna() & numeric.isna()
        if invalid_mask.any():
            bad_samples = cleaned[invalid_mask].astype(str).unique()[:3].tolist()
            raise InvalidInputFileError(
                f"Invalid text found in numeric column '{col_name}' of '{file_name}': {', '.join(bad_samples)}.",
                file_name=file_name,
                sheet_name=sheet_name,
                hint=f"Ensure '{col_name}' contains only numbers.",
            )
        if fill_na is not None:
            numeric = numeric.fillna(fill_na)
        return numeric.astype(float)

    def load_route_config(self, config_file: BinaryIO | str | Path) -> pd.DataFrame:
        """
        Read Route_Config sheet, validate required columns, and return clean numeric rates.
        """
        file_name = self._get_file_name(config_file, "Route_Config.xlsx")
        df = self._read_excel_sheet(
            config_file,
            sheet_name=self.ROUTE_CONFIG_SHEET,
            display_sheet_name=self.ROUTE_CONFIG_SHEET,
        )
        self._validate_required_columns(
            df,
            self.REQUIRED_CONFIG_COLS,
            file_name=file_name,
            sheet_name=self.ROUTE_CONFIG_SHEET,
        )

        df = df[list(self.REQUIRED_CONFIG_COLS)].copy()
        df["Route"] = df["Route"].apply(self._clean_route_name)
        df = df[df["Route"] != ""].reset_index(drop=True)

        if df.empty:
            raise InvalidInputFileError(
                f"'{file_name}' ({self.ROUTE_CONFIG_SHEET}) has no route rows.",
                file_name=file_name,
                sheet_name=self.ROUTE_CONFIG_SHEET,
                hint="Add at least one route with Per_Ton_Rate and Diesel_Rate.",
            )

        df["Per_Ton_Rate"] = self._parse_numeric(
            df["Per_Ton_Rate"],
            col_name="Per_Ton_Rate",
            file_name=file_name,
            sheet_name=self.ROUTE_CONFIG_SHEET,
            fill_na=None,
        )
        df["Diesel_Rate"] = self._parse_numeric(
            df["Diesel_Rate"],
            col_name="Diesel_Rate",
            file_name=file_name,
            sheet_name=self.ROUTE_CONFIG_SHEET,
            fill_na=None,
        )

        if df["Per_Ton_Rate"].isna().any() or df["Diesel_Rate"].isna().any():
            raise InvalidInputFileError(
                f"Blank Per_Ton_Rate or Diesel_Rate found in '{file_name}' ({self.ROUTE_CONFIG_SHEET}).",
                file_name=file_name,
                sheet_name=self.ROUTE_CONFIG_SHEET,
                hint="Fill both Per_Ton_Rate and Diesel_Rate for every route.",
            )

        # Keep last entry if a route was accidentally listed twice
        df = df.drop_duplicates(subset=["Route"], keep="last").reset_index(drop=True)
        return df

    def load_and_tag_weight_files(
        self,
        uploaded_files: Sequence[BinaryIO | str | Path],
        valid_routes: set[str],
    ) -> pd.DataFrame:
        """
        Read multiple route-named weight Excel files, validate file names against Route_Config,
        tag each row with its Route, and combine them into one DataFrame.
        """
        if not uploaded_files:
            raise InvalidInputFileError(
                "No weight Excel files were uploaded.",
                hint="Upload at least one route-named weight Excel file (e.g., MAHUVA TO HI-TECH.xlsx).",
            )

        frames: list[pd.DataFrame] = []

        for file_obj in uploaded_files:
            file_name = self._get_file_name(file_obj)
            route_name = self._clean_route_name(Path(file_name).stem)

            if route_name not in valid_routes:
                raise RouteConfigMismatchError(
                    f"Weight file '{file_name}' has route '{route_name}', which is not in Route_Config.",
                    unmatched_routes=[route_name],
                    source_name=file_name,
                    hint="Rename the weight file to match a Route in Route_Config, or add this route to Route_Config.",
                )

            df = self._read_excel_sheet(file_obj, sheet_name=0, display_sheet_name="Sheet 1")
            self._validate_required_columns(
                df,
                self.REQUIRED_WEIGHT_COLS,
                file_name=file_name,
                sheet_name="Sheet 1",
            )

            df = df[list(self.REQUIRED_WEIGHT_COLS)].copy()
            df = df.dropna(subset=["Date", "Vehicle_No", "Weight"], how="all")

            if df.empty:
                continue

            if df["Date"].isna().any() or df["Vehicle_No"].isna().any():
                raise InvalidInputFileError(
                    f"Missing Date or Vehicle_No in weight file '{file_name}'.",
                    file_name=file_name,
                    sheet_name="Sheet 1",
                    hint="Ensure every weight row has both Date and Vehicle_No filled.",
                )

            df["Date"] = self._parse_dates(df["Date"], file_name=file_name, sheet_name="Sheet 1")
            df["Weight"] = self._parse_numeric(
                df["Weight"],
                col_name="Weight",
                file_name=file_name,
                sheet_name="Sheet 1",
                fill_na=0.0,
            )
            df["Route"] = route_name
            frames.append(df)

        if not frames:
            raise InvalidInputFileError(
                "All uploaded weight files are empty.",
                hint="Verify that the factory weight files contain trip rows.",
            )

        combined = pd.concat(frames, ignore_index=True)
        return self.normalize_keys(combined)

    def load_daily_log(
        self,
        log_file: BinaryIO | str | Path,
        valid_routes: set[str],
    ) -> pd.DataFrame:
        """
        Read Daily_Log sheet (Date, Vehicle_No, Diesel_Litre, Advance, Remark, Route),
        parse dates, validate routes, and normalize vehicle numbers.
        """
        file_name = self._get_file_name(log_file, "Daily_Log.xlsx")
        df = self._read_excel_sheet(
            log_file,
            sheet_name=self.DAILY_LOG_SHEET,
            display_sheet_name=self.DAILY_LOG_SHEET,
        )
        self._validate_required_columns(
            df,
            self.REQUIRED_LOG_COLS,
            file_name=file_name,
            sheet_name=self.DAILY_LOG_SHEET,
        )

        df = df[list(self.REQUIRED_LOG_COLS)].copy()
        df = df.dropna(how="all")

        if df.empty:
            return pd.DataFrame(
                columns=[
                    "Date",
                    "Vehicle_No",
                    "Vehicle_Key",
                    "Diesel_Litre",
                    "Advance",
                    "Remark",
                    "Route",
                ]
            )

        if df["Date"].isna().any() or df["Vehicle_No"].isna().any() or df["Route"].isna().any():
            raise InvalidInputFileError(
                f"Blank Date, Vehicle_No, or Route found in '{file_name}' ({self.DAILY_LOG_SHEET}).",
                file_name=file_name,
                sheet_name=self.DAILY_LOG_SHEET,
                hint="Every entry row in Daily_Log must include Date, Vehicle_No, and Route.",
            )

        df["Date"] = self._parse_dates(df["Date"], file_name=file_name, sheet_name=self.DAILY_LOG_SHEET)
        df["Route"] = df["Route"].apply(self._clean_route_name)

        unmatched = sorted(set(df["Route"]) - valid_routes)
        if unmatched:
            raise RouteConfigMismatchError(
                f"Daily_Log contains route(s) not defined in Route_Config.",
                unmatched_routes=unmatched,
                source_name=f"{file_name} ({self.DAILY_LOG_SHEET})",
            )

        df["Diesel_Litre"] = self._parse_numeric(
            df["Diesel_Litre"],
            col_name="Diesel_Litre",
            file_name=file_name,
            sheet_name=self.DAILY_LOG_SHEET,
            fill_na=0.0,
        )
        df["Advance"] = self._parse_numeric(
            df["Advance"],
            col_name="Advance",
            file_name=file_name,
            sheet_name=self.DAILY_LOG_SHEET,
            fill_na=0.0,
        )
        df["Remark"] = df["Remark"].apply(lambda val: "" if pd.isna(val) else str(val).strip())

        return self.normalize_keys(df)

    def normalize_keys(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Add standardized 'Vehicle_Key' (for reliable joins) and clean 'Vehicle_No' (for display).
        """
        out = df.copy()
        pairs = out["Vehicle_No"].apply(self._normalize_vehicle_pair)
        out["Vehicle_Key"] = [pair[0] for pair in pairs]
        out["Vehicle_No"] = [pair[1] for pair in pairs]

        if (out["Vehicle_Key"] == "").any():
            raise InvalidInputFileError(
                "One or more rows contain an invalid or blank Vehicle_No.",
                hint="Check that all rows have a valid vehicle number (e.g., GJ-31T-1914).",
            )
        return out

    def aggregate_daily_weights(self, weight_df: pd.DataFrame) -> pd.DataFrame:
        """
        Group trips by (Vehicle_Key, Route, Date):
        - 1st trip -> W-1
        - 2nd trip -> W-2
        - 3rd+ trips -> accumulated into W-2 so no tonnage is ever lost
        - T-WAIGHT = W-1 + W-2
        """
        records: list[dict[str, Any]] = []
        grouped = weight_df.groupby(["Vehicle_Key", "Route", "Date"], sort=True, as_index=False)

        for (vehicle_key, route, trip_date), group in grouped:
            weights = group["Weight"].tolist()
            display_vehicle = group["Vehicle_No"].iloc[0]

            w1 = round(float(weights[0]), 3)
            w2 = round(float(sum(weights[1:])), 3) if len(weights) > 1 else 0.0
            total_weight = round(w1 + w2, 3)

            records.append(
                {
                    "Vehicle_Key": vehicle_key,
                    "Vehicle_No_Weight": display_vehicle,
                    "Route": route,
                    "Date": trip_date,
                    "W-1": w1,
                    "W-2": w2,
                    "T-WAIGHT": total_weight,
                    "Trip_Count": len(weights),
                }
            )

        return pd.DataFrame(records)

    def aggregate_daily_logs(self, log_df: pd.DataFrame) -> pd.DataFrame:
        """
        Sum multiple diesel and advance entries on the same (Vehicle_Key, Route, Date)
        and join non-empty remarks cleanly.
        """
        if log_df.empty:
            return pd.DataFrame(
                columns=[
                    "Vehicle_Key",
                    "Vehicle_No_Log",
                    "Route",
                    "Date",
                    "Diesel_Litre",
                    "Advance",
                    "Remark",
                ]
            )

        records: list[dict[str, Any]] = []
        grouped = log_df.groupby(["Vehicle_Key", "Route", "Date"], sort=True, as_index=False)

        for (vehicle_key, route, log_date), group in grouped:
            display_vehicle = group["Vehicle_No"].iloc[0]
            diesel_sum = round(float(group["Diesel_Litre"].sum()), 2)
            advance_sum = round(float(group["Advance"].sum()), 2)

            # Deduplicate consecutive/identical remarks while preserving order
            seen: list[str] = []
            for text in group["Remark"]:
                if text and text not in seen:
                    seen.append(text)
            combined_remark = " + ".join(seen)

            records.append(
                {
                    "Vehicle_Key": vehicle_key,
                    "Vehicle_No_Log": display_vehicle,
                    "Route": route,
                    "Date": log_date,
                    "Diesel_Litre": diesel_sum,
                    "Advance": advance_sum,
                    "Remark": combined_remark,
                }
            )

        return pd.DataFrame(records)

    def build_vehicle_datasets(
        self,
        weight_agg: pd.DataFrame,
        log_agg: pd.DataFrame,
        config_df: pd.DataFrame,
    ) -> ProcessedBillingData:
        """
        Outer-merge daily weights with daily diesel/advance logs on (Vehicle_Key, Route, Date),
        attach Per_Ton_Rate and Diesel_Rate from Route_Config, and build per-(Vehicle, Route)
        chronological DataFrames plus a consolidated master summary DataFrame.
        """
        merged = pd.merge(
            weight_agg,
            log_agg,
            on=["Vehicle_Key", "Route", "Date"],
            how="outer",
        )

        # Use normalized Vehicle_Key so 'GJ-31T-1914' and 'GJ31T1914' always stay merged
        merged["Vehicle_No"] = merged["Vehicle_Key"]

        numeric_defaults = {
            "W-1": 0.0,
            "W-2": 0.0,
            "T-WAIGHT": 0.0,
            "Trip_Count": 0,
            "Diesel_Litre": 0.0,
            "Advance": 0.0,
        }
        for col, default_val in numeric_defaults.items():
            merged[col] = merged[col].fillna(default_val)

        merged["Remark"] = merged["Remark"].fillna("")

        # Attach route rates
        merged = pd.merge(merged, config_df, on="Route", how="left")
        merged["Diesel_Amount"] = (merged["Diesel_Litre"] * merged["Diesel_Rate"]).round(2)

        merged = merged.sort_values(
            by=["Vehicle_No", "Route", "Date"],
            ascending=[True, True, True],
        ).reset_index(drop=True)

        vehicle_datasets: dict[tuple[str, str], pd.DataFrame] = {}
        summary_rows: list[dict[str, Any]] = []

        for (vehicle_no, route), group in merged.groupby(["Vehicle_Key", "Route"], sort=True):
            sheet_df = group[
                [
                    "Date",
                    "W-1",
                    "W-2",
                    "T-WAIGHT",
                    "Diesel_Litre",
                    "Diesel_Rate",
                    "Diesel_Amount",
                    "Advance",
                    "Remark",
                    "Per_Ton_Rate",
                ]
            ].reset_index(drop=True)

            vehicle_datasets[(str(vehicle_no), str(route))] = sheet_df

            total_weight = round(float(sheet_df["T-WAIGHT"].sum()), 3)
            per_ton_rate = float(sheet_df["Per_Ton_Rate"].iloc[0])
            freight_total = round(total_weight * per_ton_rate, 2)
            total_diesel_litre = round(float(sheet_df["Diesel_Litre"].sum()), 2)
            total_diesel_amount = round(float(sheet_df["Diesel_Amount"].sum()), 2)
            total_advance = round(float(sheet_df["Advance"].sum()), 2)
            net_payable = round(freight_total - total_advance - total_diesel_amount, 2)

            summary_rows.append(
                {
                    "Vehicle_No": str(vehicle_no),
                    "Route": str(route),
                    "Rows": len(sheet_df),
                    "Total_Weight": total_weight,
                    "Per_Ton_Rate": per_ton_rate,
                    "Freight_Total": freight_total,
                    "Diesel_Litre": total_diesel_litre,
                    "Diesel_Amount": total_diesel_amount,
                    "Advance": total_advance,
                    "Net_Payable": net_payable,
                }
            )

        summary_df = pd.DataFrame(summary_rows)
        return ProcessedBillingData(
            vehicle_datasets=vehicle_datasets,
            summary_df=summary_df,
            route_config_df=config_df,
        )

    def process_all(
        self,
        weight_files: Sequence[BinaryIO | str | Path],
        config_file: BinaryIO | str | Path,
        log_file: BinaryIO | str | Path,
    ) -> ProcessedBillingData:
        """Convenience end-to-end orchestrator for the data processing layer."""
        config_df = self.load_route_config(config_file)
        valid_routes = set(config_df["Route"])

        weight_df = self.load_and_tag_weight_files(weight_files, valid_routes)
        log_df = self.load_daily_log(log_file, valid_routes)

        weight_agg = self.aggregate_daily_weights(weight_df)
        log_agg = self.aggregate_daily_logs(log_df)

        return self.build_vehicle_datasets(weight_agg, log_agg, config_df)