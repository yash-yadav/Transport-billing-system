from DataLoaderAndCleaner import DataLoaderAndCleaner

loader = DataLoaderAndCleaner()
cleaned = loader.load_all_inputs(
    weight_files=[r"D:\transport_billing_system\real_data\MAHUVA TO HI-TECH.xlsx", r"D:\transport_billing_system\real_data\GANDEVI TO HI-TECH.xlsx"],
    config_file=r"D:\transport_billing_system\real_data\Route_Config.xlsx",
    diesel_file=r"D:\transport_billing_system\real_data\Combined_Diesel_Bill.xlsx",
    advance_file=r"D:\transport_billing_system\real_data\EXPENSS_NOV_2026.xlsx",
    date_format="DD/MM/YYYY",
)

print("OIL_BY_VEHICLE_ROUTE:", cleaned.oil_by_vehicle_route)
print(cleaned.daily_log_df[cleaned.daily_log_df["Vehicle_No"].str.contains("5896", na=False)])