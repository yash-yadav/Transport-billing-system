import pandas as pd


class BillingAggregator:
    """Groups weight and daily log records by Vehicle_No, Route, Bagasse_Type, and Date."""

    @staticmethod
    def _norm_str(val: object) -> str:
        if pd.isna(val):
            return ""
        return " ".join(str(val).strip().upper().split())

    def group_weight_by_vehicle_route_date(self, weight_df: pd.DataFrame) -> pd.DataFrame:
        """
        Group weight_df by (Vehicle_No, Route, Bagasse_Type, Date).
        - 1st trip -> W-1 (round to 3 decimals)
        - 2nd trip + any 3rd+ trips -> W-2 (round to 3 decimals)
        - T-WAIGHT -> round(W-1 + W-2, 3)
        """
        cols = ["Vehicle_No", "Route", "Bagasse_Type", "Date", "W-1", "W-2", "T-WAIGHT"]
        if weight_df.empty:
            return pd.DataFrame(columns=cols)

        df = weight_df.copy()
        df["Vehicle_No"] = df["Vehicle_No"].apply(self._norm_str)
        df["Route"] = df["Route"].apply(self._norm_str)
        df["Bagasse_Type"] = (
            df["Bagasse_Type"].apply(self._norm_str) if "Bagasse_Type" in df.columns else ""
        )

        rows: list[dict] = []

        for (vehicle_no, route, bagasse_type, dt), grp in df.groupby(
            ["Vehicle_No", "Route", "Bagasse_Type", "Date"], sort=True, dropna=False
        ):
            weights = [round(float(w), 3) for w in grp["Weight"].tolist()]

            w1 = round(weights[0], 3) if len(weights) >= 1 else 0.0
            w2 = round(sum(weights[1:]), 3) if len(weights) >= 2 else 0.0
            total_weight = round(w1 + w2, 3)

            rows.append(
                {
                    "Vehicle_No": vehicle_no,
                    "Route": route,
                    "Bagasse_Type": bagasse_type,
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

        df = log_df.copy()
        df["Vehicle_No"] = df["Vehicle_No"].apply(self._norm_str)
        df["Route"] = df["Route"].apply(self._norm_str)

        rows: list[dict] = []

        for (vehicle_no, route, dt), grp in df.groupby(
            ["Vehicle_No", "Route", "Date"], sort=True, dropna=False
        ):
            diesel_sum = round(float(grp["Diesel_Litre"].sum()), 2)
            advance_sum = round(float(grp["Advance"].sum()), 2)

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
        Full outer join weight (on Vehicle_No, Route, Bagasse_Type, Date) and
        daily log (on Vehicle_No, Route, Date), attach Per_Ton_Rate by
        (Route, Bagasse_Type) and Diesel_Rate by Route.
        """
        merged_cols = [
            "Vehicle_No",
            "Route",
            "Bagasse_Type",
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
            "Driver_Payment",
            "Labour_Per_Tan_Rate",
        ]

        w_df = weight_grouped_df.copy()
        l_df = log_grouped_df.copy()

        if not w_df.empty:
            w_df["Vehicle_No"] = w_df["Vehicle_No"].apply(self._norm_str)
            w_df["Route"] = w_df["Route"].apply(self._norm_str)
            w_df["Bagasse_Type"] = (
                w_df["Bagasse_Type"].apply(self._norm_str) if "Bagasse_Type" in w_df.columns else ""
            )
            w_df["Date"] = pd.to_datetime(w_df["Date"])

        if not l_df.empty:
            l_df["Vehicle_No"] = l_df["Vehicle_No"].apply(self._norm_str)
            l_df["Route"] = l_df["Route"].apply(self._norm_str)
            l_df["Date"] = pd.to_datetime(l_df["Date"])

        merged = pd.merge(
            w_df,
            l_df,
            on=["Vehicle_No", "Route", "Date"],
            how="outer",
        )

        if merged.empty:
            return pd.DataFrame(columns=merged_cols)

        merged["Bagasse_Type"] = (
            merged["Bagasse_Type"].apply(self._norm_str) if "Bagasse_Type" in merged.columns else ""
        )

        # If a log-only row has blank Bagasse_Type, assign that vehicle's primary (Route, Bagasse_Type)
        # using max row count, tie-breaking alphabetically by (Route, Bagasse_Type).
        if not w_df.empty:
            primary_by_vehicle: dict[str, tuple[str, str]] = {}
            counts_df = (
                w_df[w_df["Bagasse_Type"] != ""]
                .groupby(["Vehicle_No", "Route", "Bagasse_Type"], as_index=False)
                .size()
            )
            for veh, v_grp in counts_df.groupby("Vehicle_No"):
                best = sorted(
                    v_grp.itertuples(index=False),
                    key=lambda r: (-int(r.size), str(r.Route), str(r.Bagasse_Type)),
                )[0]
                primary_by_vehicle[str(veh)] = (str(best.Route), str(best.Bagasse_Type))

            blank_mask = merged["Bagasse_Type"] == ""
            if blank_mask.any():
                for idx in merged.index[blank_mask]:
                    veh = str(merged.at[idx, "Vehicle_No"])
                    cur_route = str(merged.at[idx, "Route"])
                    if veh in primary_by_vehicle:
                        prim_route, prim_bag = primary_by_vehicle[veh]
                        merged.at[idx, "Bagasse_Type"] = prim_bag
                        if not cur_route:
                            merged.at[idx, "Route"] = prim_route

        for col in ["W-1", "W-2", "T-WAIGHT"]:
            merged[col] = pd.to_numeric(merged[col], errors="coerce").fillna(0.0).round(3)

        for col in ["Diesel_Litre", "Advance"]:
            merged[col] = pd.to_numeric(merged[col], errors="coerce").fillna(0.0).round(2)

        merged["Remark"] = merged["Remark"].fillna("").astype(str).str.strip()
        merged["Date"] = pd.to_datetime(merged["Date"])

        # Avoid double-counting Diesel_Litre / Advance when multiple Bagasse_Type rows
        # share the same (Vehicle_No, Route, Date)
        merged = merged.sort_values(["Vehicle_No", "Route", "Date", "Bagasse_Type"]).reset_index(drop=True)
        dup_log_mask = merged.duplicated(subset=["Vehicle_No", "Route", "Date"], keep="first")
        if dup_log_mask.any():
            merged.loc[dup_log_mask, ["Diesel_Litre", "Advance"]] = 0.0
            merged.loc[dup_log_mask, "Remark"] = ""

        # Prepare Route_Config rates
        cfg = route_config_df.copy()
        cfg["Route"] = cfg["Route"].apply(self._norm_str)
        if "Bagasse_Type" in cfg.columns:
            cfg["Bagasse_Type"] = cfg["Bagasse_Type"].apply(self._norm_str)
        else:
            cfg["Bagasse_Type"] = ""

        diesel_rates_df = cfg[["Route", "Diesel_Rate"]].drop_duplicates(subset=["Route"], keep="last")
        merged = pd.merge(merged, diesel_rates_df, on="Route", how="left")

        if (cfg["Bagasse_Type"] != "").any():
            ton_rates_df = cfg[["Route", "Bagasse_Type", "Per_Ton_Rate", "Driver_Payment", "Labour_Per_Tan_Rate"]].drop_duplicates(
                subset=["Route", "Bagasse_Type"], keep="last"
            )
            merged = pd.merge(merged, ton_rates_df, on=["Route", "Bagasse_Type"], how="left")
        else:
            ton_rates_df = cfg[["Route", "Per_Ton_Rate", "Driver_Payment", "Labour_Per_Tan_Rate"]].drop_duplicates(subset=["Route"], keep="last")
            merged = pd.merge(merged, ton_rates_df, on="Route", how="left")

        merged["Per_Ton_Rate"] = pd.to_numeric(merged["Per_Ton_Rate"], errors="coerce").fillna(0.0).round(2)
        merged["Diesel_Rate"] = pd.to_numeric(merged["Diesel_Rate"], errors="coerce").fillna(0.0).round(2)
        merged["Diesel_Amount"] = (merged["Diesel_Litre"] * merged["Diesel_Rate"]).round(2)
        merged["Driver_Payment"] = pd.to_numeric(merged.get("Driver_Payment", 0.0), errors="coerce").fillna(0.0).round(2)
        merged["Labour_Per_Tan_Rate"] = pd.to_numeric(merged.get("Labour_Per_Tan_Rate", 0.0), errors="coerce").fillna(0.0).round(2)

        merged = merged.sort_values(["Vehicle_No", "Route", "Bagasse_Type", "Date"]).reset_index(drop=True)
        return merged[merged_cols]

    def build_vehicle_route_packages(
        self,
        merged_df: pd.DataFrame,
        oil_by_vehicle_route: dict[tuple[str, str], float] | None = None,
    ) -> tuple[dict[tuple[str, str, str], pd.DataFrame], pd.DataFrame]:
        """
        Split merged data into separate DataFrames per (Vehicle_No, Route, Bagasse_Type).
        Single-assignment rule for Advance, Diesel, and Oil per vehicle:
        assign all of them to the (Route, Bagasse_Type) group with the maximum row count
        (tie-breaker: alphabetically smallest (Route, Bagasse_Type)).
        """
        summary_cols = [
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
            "Oil_Amount",
            "Net_Payable",
            "Labour_Per_Tan_Rate",
            "Labour_Total",
            "Driver_Payment",
            "Driver_Net_Payable",
        ]

        if merged_df.empty:
            return {}, pd.DataFrame(columns=summary_cols)

        df = merged_df.copy()
        df["Vehicle_No"] = df["Vehicle_No"].apply(self._norm_str)
        df["Route"] = df["Route"].apply(self._norm_str)
        df["Bagasse_Type"] = (
            df["Bagasse_Type"].apply(self._norm_str) if "Bagasse_Type" in df.columns else ""
        )

        oil_lookup: dict[tuple[str, str], float] = {}
        if oil_by_vehicle_route:
            for (k_veh, k_route), amt in oil_by_vehicle_route.items():
                key = (self._norm_str(k_veh), self._norm_str(k_route))
                oil_lookup[key] = round(oil_lookup.get(key, 0.0) + float(amt), 2)

        # Determine primary (Route, Bagasse_Type) per vehicle:
        # max row count, then alphabetically smallest (Route, Bagasse_Type).
        primary_key_by_vehicle: dict[str, tuple[str, str, str]] = {}
        for vehicle_no, v_grp in df.groupby("Vehicle_No", sort=True):
            candidates: list[tuple[int, str, str, str]] = []
            for (route, bag_type), g_grp in v_grp.groupby(["Route", "Bagasse_Type"], sort=True):
                candidates.append((-len(g_grp), str(route), str(bag_type), str(vehicle_no)))
            candidates.sort()
            _, best_route, best_bag, best_veh = candidates[0]
            primary_key_by_vehicle[str(vehicle_no)] = (best_veh, best_route, best_bag)

        # Total Oil per vehicle (summed across its routes) so it's assigned once without double-counting
        vehicle_total_oil: dict[str, float] = {}
        for (k_veh, _k_route), amt in oil_lookup.items():
            vehicle_total_oil[k_veh] = round(vehicle_total_oil.get(k_veh, 0.0) + float(amt), 2)

        # Total Advance & Diesel per vehicle (from unique (Vehicle_No, Route, Date) log rows if present,
        # or summed once from raw merged_df before zeroing non-primary bills)
        vehicle_total_advance: dict[str, float] = (
            df.groupby("Vehicle_No")["Advance"].sum().round(2).to_dict()
        )
        vehicle_total_diesel_ltr: dict[str, float] = (
            df.groupby("Vehicle_No")["Diesel_Litre"].sum().round(2).to_dict()
        )
        vehicle_total_diesel_amt: dict[str, float] = (
            df.groupby("Vehicle_No")["Diesel_Amount"].sum().round(2).to_dict()
        )

        vehicle_dfs: dict[tuple[str, str, str], pd.DataFrame] = {}
        summary_rows: list[dict] = []

        for (vehicle_no, route, bag_type), grp in df.groupby(
            ["Vehicle_No", "Route", "Bagasse_Type"], sort=True
        ):
            key = (str(vehicle_no), str(route), str(bag_type))
            is_primary = primary_key_by_vehicle.get(str(vehicle_no)) == key

            clean_grp = grp.sort_values("Date").reset_index(drop=True).copy()

            total_weight = round(float(clean_grp["T-WAIGHT"].sum()), 3)
            per_ton_rate = round(float(clean_grp["Per_Ton_Rate"].iloc[0]), 2)
            diesel_rate = round(float(clean_grp["Diesel_Rate"].iloc[0]), 2)
            labour_rate = round(float(clean_grp["Labour_Per_Tan_Rate"].iloc[0]), 2) if "Labour_Per_Tan_Rate" in clean_grp.columns else 0.0
            raw_driver_pay = round(float(clean_grp["Driver_Payment"].iloc[0]), 2) if "Driver_Payment" in clean_grp.columns else 0.0

            if is_primary:
                total_diesel_ltr = round(float(vehicle_total_diesel_ltr.get(vehicle_no, 0.0)), 2)
                total_diesel_amt = round(float(vehicle_total_diesel_amt.get(vehicle_no, 0.0)), 2)
                total_advance = round(float(vehicle_total_advance.get(vehicle_no, 0.0)), 2)
                oil_amount = round(float(vehicle_total_oil.get(vehicle_no, 0.0)), 2)
                driver_payment = raw_driver_pay

                extra_diesel_ltr = round(total_diesel_ltr - float(clean_grp["Diesel_Litre"].sum()), 2)
                extra_diesel_amt = round(total_diesel_amt - float(clean_grp["Diesel_Amount"].sum()), 2)
                extra_advance = round(total_advance - float(clean_grp["Advance"].sum()), 2)
                if extra_diesel_ltr or extra_diesel_amt or extra_advance:
                    clean_grp.at[0, "Diesel_Litre"] = round(float(clean_grp.at[0, "Diesel_Litre"]) + extra_diesel_ltr, 2)
                    clean_grp.at[0, "Diesel_Amount"] = round(float(clean_grp.at[0, "Diesel_Amount"]) + extra_diesel_amt, 2)
                    clean_grp.at[0, "Advance"] = round(float(clean_grp.at[0, "Advance"]) + extra_advance, 2)
            else:
                # Zero out Diesel_Litre / Diesel_Amount / Advance on non-primary sheets so
                # row sums and sheet totals never double-count.
                clean_grp["Diesel_Litre"] = 0.0
                clean_grp["Diesel_Amount"] = 0.0
                clean_grp["Advance"] = 0.0
                total_diesel_ltr = 0.0
                total_diesel_amt = 0.0
                total_advance = 0.0
                oil_amount = 0.0
                driver_payment = 0.0

            clean_grp["Oil_Amount"] = oil_amount
            clean_grp["Driver_Payment"] = driver_payment
            clean_grp["Labour_Per_Tan_Rate"] = labour_rate
            vehicle_dfs[key] = clean_grp

            freight_total = round(total_weight * per_ton_rate, 2)
            net_payable = round(freight_total - total_advance - total_diesel_amt - oil_amount, 2)
            labour_total = round(total_weight * labour_rate, 2)
            driver_net_payable = round(labour_total + driver_payment - total_advance, 2)

            summary_rows.append(
                {
                    "Vehicle_No": vehicle_no,
                    "Route": route,
                    "Bagasse_Type": bag_type,
                    "Total_Weight": total_weight,
                    "Per_Ton_Rate": per_ton_rate,
                    "Freight_Total": freight_total,
                    "Diesel_Litre": total_diesel_ltr,
                    "Diesel_Rate": diesel_rate,
                    "Diesel_Amount": total_diesel_amt,
                    "Advance": total_advance,
                    "Oil_Amount": oil_amount,
                    "Net_Payable": net_payable,
                    "Labour_Per_Tan_Rate": labour_rate,
                    "Labour_Total": labour_total,
                    "Driver_Payment": driver_payment,
                    "Driver_Net_Payable": driver_net_payable,
                }
            )

        summary_df = pd.DataFrame(summary_rows, columns=summary_cols)
        return vehicle_dfs, summary_df