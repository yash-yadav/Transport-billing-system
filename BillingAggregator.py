import pandas as pd


class BillingAggregator:
    """Groups weight and daily log records by Vehicle_No, Route, and Date."""

    def group_weight_by_vehicle_route_date(self, weight_df: pd.DataFrame) -> pd.DataFrame:
        """
        Group weight_df by (Vehicle_No, Route, Date).
        - 1st trip -> W-1 (round to 3 decimals)
        - 2nd trip + any 3rd+ trips -> W-2 (round to 3 decimals)
        - T-WAIGHT -> round(W-1 + W-2, 3)
        """
        cols = ["Vehicle_No", "Route", "Date", "W-1", "W-2", "T-WAIGHT"]
        if weight_df.empty:
            return pd.DataFrame(columns=cols)

        rows: list[dict] = []

        # Group by Vehicle_No, Route, and Date so each vehicle-route stays separate
        for (vehicle_no, route, dt), grp in weight_df.groupby(
            ["Vehicle_No", "Route", "Date"], sort=True
        ):
            weights = [round(float(w), 3) for w in grp["Weight"].tolist()]

            w1 = round(weights[0], 3) if len(weights) >= 1 else 0.0
            # Sum 2nd trip and any extra 3rd+ trips into W-2
            w2 = round(sum(weights[1:]), 3) if len(weights) >= 2 else 0.0
            total_weight = round(w1 + w2, 3)

            rows.append(
                {
                    "Vehicle_No": vehicle_no,
                    "Route": route,
                    "Date": dt,
                    "W-1": w1,
                    "W-2": w2,
                    "T-WAIGHT": total_weight,
                }
            )

        return pd.DataFrame(rows, columns=cols)

    def group_daily_log(self, log_df: pd.DataFrame) -> pd.DataFrame:
        """
        Group log_df by (Vehicle_No, Route, Date).
        - Sum multiple Diesel_Litre and Advance entries with round(2)
        - Combine non-empty remarks cleanly into one string
        """
        cols = ["Vehicle_No", "Route", "Date", "Diesel_Litre", "Advance", "Remark"]
        if log_df.empty:
            return pd.DataFrame(columns=cols)

        rows: list[dict] = []

        # Group by Vehicle_No, Route, and Date so multi-route vehicles never mix
        for (vehicle_no, route, dt), grp in log_df.groupby(
            ["Vehicle_No", "Route", "Date"], sort=True
        ):
            diesel_sum = round(float(grp["Diesel_Litre"].sum()), 2)
            advance_sum = round(float(grp["Advance"].sum()), 2)

            # Collect unique non-empty remarks in order
            clean_remarks: list[str] = []
            for rem in grp["Remark"].tolist():
                text = "" if pd.isna(rem) else str(rem).strip()
                if text and text not in clean_remarks:
                    clean_remarks.append(text)

            rows.append(
                {
                    "Vehicle_No": vehicle_no,
                    "Route": route,
                    "Date": dt,
                    "Diesel_Litre": diesel_sum,
                    "Advance": advance_sum,
                    "Remark": " | ".join(clean_remarks),
                }
            )

        return pd.DataFrame(rows, columns=cols)




    def merge_by_route_and_attach_rates(
        self,
        weight_grouped_df: pd.DataFrame,
        log_grouped_df: pd.DataFrame,
        route_config_df: pd.DataFrame,
    ) -> pd.DataFrame:
        """
        Full outer join weight and daily log by (Vehicle_No, Route, Date),
        fill missing values safely, sort chronologically, and attach Per_Ton_Rate & Diesel_Rate.
        """
        merged_cols = [
            "Vehicle_No",
            "Route",
            "Date",
            "W-1",
            "W-2",
            "T-WAIGHT",
            "Diesel_Litre",
            "Advance",
            "Remark",
            "Per_Ton_Rate",
            "Diesel_Rate",
            "Diesel_Amount",
        ]

        # Full outer join on Vehicle_No, Route, and Date so zero-weight or log-only days stay intact
        merged = pd.merge(
            weight_grouped_df,
            log_grouped_df,
            on=["Vehicle_No", "Route", "Date"],
            how="outer",
        )

        if merged.empty:
            return pd.DataFrame(columns=merged_cols)

        # Fill missing weight/log values cleanly without NaN
        for col in ["W-1", "W-2", "T-WAIGHT"]:
            merged[col] = pd.to_numeric(merged[col], errors="coerce").fillna(0.0).round(3)

        for col in ["Diesel_Litre", "Advance"]:
            merged[col] = pd.to_numeric(merged[col], errors="coerce").fillna(0.0).round(2)

        merged["Remark"] = merged["Remark"].fillna("").astype(str).str.strip()
        merged["Date"] = pd.to_datetime(merged["Date"])

        # Attach Per_Ton_Rate and Diesel_Rate from Route_Config
        rates_df = route_config_df[["Route", "Per_Ton_Rate", "Diesel_Rate"]].drop_duplicates(
            subset=["Route"]
        )
        merged = pd.merge(merged, rates_df, on="Route", how="left")

        merged["Per_Ton_Rate"] = pd.to_numeric(merged["Per_Ton_Rate"], errors="coerce").fillna(0.0).round(2)
        merged["Diesel_Rate"] = pd.to_numeric(merged["Diesel_Rate"], errors="coerce").fillna(0.0).round(2)

        # Calculate row-level Diesel_Amount with round(2)
        merged["Diesel_Amount"] = (merged["Diesel_Litre"] * merged["Diesel_Rate"]).round(2)

        # Sort oldest date first within each Vehicle_No and Route
        merged = merged.sort_values(["Vehicle_No", "Route", "Date"]).reset_index(drop=True)
        return merged[merged_cols]

    

    def build_vehicle_route_packages(
        self,
        merged_df: pd.DataFrame,
    ) -> tuple[dict[tuple[str, str], pd.DataFrame], pd.DataFrame]:
        """
        Split merged data into separate DataFrames per (Vehicle_No, Route)
        and build a clean summary DataFrame with exact round(2) / round(3) figures.
        """
        summary_cols = [
            "Vehicle_No",
            "Route",
            "Total_Weight",
            "Per_Ton_Rate",
            "Freight_Total",
            "Diesel_Litre",
            "Diesel_Rate",
            "Diesel_Amount",
            "Advance",
            "Net_Payable",
        ]

        if merged_df.empty:
            return {}, pd.DataFrame(columns=summary_cols)

        vehicle_dfs: dict[tuple[str, str], pd.DataFrame] = {}
        summary_rows: list[dict] = []

        # Separate DataFrame for every (Vehicle_No, Route) pair (e.g., 1914 on Mahuva vs Bardoli)
        for (vehicle_no, route), grp in merged_df.groupby(["Vehicle_No", "Route"], sort=True):
            clean_grp = grp.sort_values("Date").reset_index(drop=True)
            vehicle_dfs[(vehicle_no, route)] = clean_grp

            total_weight = round(float(clean_grp["T-WAIGHT"].sum()), 3)
            per_ton_rate = round(float(clean_grp["Per_Ton_Rate"].iloc[0]), 2)
            diesel_rate = round(float(clean_grp["Diesel_Rate"].iloc[0]), 2)

            total_diesel_ltr = round(float(clean_grp["Diesel_Litre"].sum()), 2)
            total_diesel_amt = round(float(clean_grp["Diesel_Amount"].sum()), 2)
            total_advance = round(float(clean_grp["Advance"].sum()), 2)

            freight_total = round(total_weight * per_ton_rate, 2)
            net_payable = round(freight_total - total_advance - total_diesel_amt, 2)

            summary_rows.append(
                {
                    "Vehicle_No": vehicle_no,
                    "Route": route,
                    "Total_Weight": total_weight,
                    "Per_Ton_Rate": per_ton_rate,
                    "Freight_Total": freight_total,
                    "Diesel_Litre": total_diesel_ltr,
                    "Diesel_Rate": diesel_rate,
                    "Diesel_Amount": total_diesel_amt,
                    "Advance": total_advance,
                    "Net_Payable": net_payable,
                }
            )

        summary_df = pd.DataFrame(summary_rows, columns=summary_cols)
        return vehicle_dfs, summary_df