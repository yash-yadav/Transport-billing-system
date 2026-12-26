# User Guide — Automated Vehicle Billing System

Welcome to the **OM SAI RAM TRANSPORT — Automated Vehicle Billing System**. This guide explains how to prepare, upload, and process your Excel files.

## Quick Overview (Flow)

1. Prepare your **4 required Excel inputs** (`.xlsx` format).

2. Upload the files in **1. Upload Billing Excel Files**.

3. Select the exact **Date Format** used in your Excel files.

4. Click **Generate Billing Report**.

## Step 1: Prepare Your Excel Files (`.xlsx`)

Make sure all files are saved as **`.xlsx`** and closed in Excel before uploading. Extra/unused columns are automatically ignored, but all **required columns** below must be present.

### 1. Route Weight Files (One file per route)

* **File Name Rule:** Each file name **must match the exact Route name** added in `Route_Config.xlsx`. For example, if you add `BARDOLI TO HI-TECH` in `Route_Config`, the weight file must be named `BARDOLI TO HI-TECH.xlsx`.

* **Required Columns:**

| Column Name | Description | Format / Rule | 
| ----- | ----- | ----- | 
| `Date` | Trip date | Matches selected date format (no blanks) | 
| `Vehicle_No` | Vehicle number | No blanks (spaces/hyphens are auto-cleaned) | 
| `Weight` | Weight in tons | Number ≥ 0 (rounded to **3 decimals**) | 

### 2. Route Config File (`Route_Config.xlsx`)

* **Sheet Name:** Must be named **`Route_Config`**.

* **Required Columns:**

| Column Name | Description | Format / Rule | 
| ----- | ----- | ----- | 
| `Route` | Route name | Unique name (e.g., `BARDOLI TO HI-TECH`), no blanks | 
| `Per_Ton_Rate` | Freight rate per ton | Number > 0 (rounded to **2 decimals**) | 
| `Diesel_Rate` | Diesel rate per litre | Number > 0 (rounded to **2 decimals**) | 

### 3. Diesel File (`.xlsx`)

* **Required Columns:**

| Column Name | Description | Format / Rule | 
| ----- | ----- | ----- | 
| `Date` | Diesel date | Matches selected date format (no blanks) | 
| `Vehicle_No` | Vehicle number | No blanks | 
| `Diesel_Litre` | Diesel in litres | Number ≥ 0 (rounded to **2 decimals**) | 
| `Route` *(Optional)* | Route name | If provided, must match `Route_Config` | 

### 4. Advance File (`.xlsx`)

* **Required Columns:**

| Column Name | Description | Format / Rule | 
| ----- | ----- | ----- | 
| `Date` | Advance date | Matches selected date format (no blanks) | 
| `Vehicle_No` | Vehicle number | No blanks | 
| `Advance` | Advance amount | Number ≥ 0 (rounded to **2 decimals**) | 
| `Remark` *(Optional)* | Reason / note | Short text (e.g., `Driver food`, `Toll`, `Cash`) | 
| `Route` *(Optional)* | Route name | If provided, must match `Route_Config` | 

## Step 2: Upload the Files on the Website

Under **1. Upload Billing Excel Files**, upload each file in its matching box:

1. **Route Weight Files (Multiple `.xlsx`)** — Upload all route weight files together.

2. **Route Config File (`Route_Config.xlsx`)** — Upload your config file.

3. **Diesel File (`.xlsx`)** — Upload your Diesel file.

4. **Advance File (`.xlsx`)** — Upload your Advance file.

## Step 3: Select the Date Format

Choose the exact format used in your Excel sheets from **Select Date Format in Excel Files** (`DD/MM/YYYY`, `DD-MM-YYYY`, `MM/DD/YYYY`, `MM-DD-YYYY`, `YYYY-MM-DD`, `YYYY/MM/DD`, or `Custom...`). All files must use the same date format.

## Step 4: Generate the Billing Report

Click **Generate Billing Report**. The system will automatically:

1. Clean headers and drop unused columns.

2. Skip completely blank rows (with an info notice).

3. Merge **Diesel** and **Advance** by `(Date, Vehicle_No, Route)` using a Full Outer Join.

4. Split multiple trips on the same day into `W-1` and `W-2`.

5. Calculate total weight, diesel cost, advance, freight total, and **Net Payable**.

## Common Errors & How to Fix Them

| Error / Warning | What It Means | How to Fix | 
| ----- | ----- | ----- | 
| **Missing column(s)** | Required header missing/misspelled | Add or fix the column name | 
| **Date is missing / Invalid date** | Blank or mismatched date format | Check the listed row(s) and date format | 
| **Vehicle_No is missing** | Blank vehicle number | Fill in `Vehicle_No` for the listed row(s) | 
| **Route not present in Route_Config** | File name or route doesn't match | Match exact route name with `Route_Config` | 
| **Invalid value** | Text, negative number, or zero rate | Enter valid numbers (rates > 0) | 
| **Could not read file** | Corrupted file or wrong sheet name | Save as `.xlsx` and verify `Route_Config` sheet | 

## Quick Checklist Before You Start

* \[ \] All files are saved as **`.xlsx`**

* \[ \] Weight files match the exact route names in `Route_Config` (e.g., `BARDOLI TO HI-TECH.xlsx`)

* \[ \] `Route_Config.xlsx` has a sheet named **`Route_Config`**

* \[ \] Diesel and Advance files are uploaded separately

* \[ \] Selected **Date Format** matches all files