"""
Data cleaning of the vgsales (video game sales) dataset using pandas.

The steps below follow the same order as the Power Query (Power BI) cleaning,
so the pandas result can be compared with the Power BI result.

Requirements:  pip install pandas openpyxl
Run:           python cleaning_data_by_pandas.py
Input file:    vgsales_dirty.xlsx   (sheet "vgsales")
Output file:   cleaned_vgsales_pandas.csv
"""
import datetime as dt
import re

import numpy as np
import pandas as pd

INPUT_FILE = "vgsales_dirty.xlsx"
SHEET = "vgsales"
OUTPUT_FILE = "cleaned_vgsales_pandas.csv"

SALES_COLS = ["NA_Sales", "EU_Sales", "JP_Sales", "Other_Sales", "Global_Sales"]
TEXT_COLS = ["Name", "Platform", "Genre", "Publisher"]


# ---------------------------------------------------------------- 1. Load
# dtype=object keeps every cell exactly as it is in the file (numbers, text, dates).
df = pd.read_excel(INPUT_FILE, sheet_name=SHEET, dtype=object,
                   keep_default_na=False, na_values=[""])
report = {"rows_loaded": len(df)}


# ------------------------------------------- 2. Remove blank rows and duplicates
df = df.dropna(how="all")
report["rows_after_blank_removed"] = len(df)

df["Rank"] = pd.to_numeric(df["Rank"], errors="raise").astype(int)
df = df.drop_duplicates(subset=["Rank"], keep="first")      # Rank is a unique key
report["rows_after_duplicates_removed"] = len(df)

df = df.sort_values("Rank", kind="stable").reset_index(drop=True)


# ----------------------------------------------- 3. Fix sales columns (text -> number)
def to_number(value):
    """Convert text like '0,52' or '0.52' to a float. Empty stays empty."""
    if pd.isna(value):
        return np.nan
    text = str(value).strip().replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return np.nan                                       # counted below as failed


failed = 0
for col in SALES_COLS:
    original = df[col]
    df[col] = original.map(to_number)
    failed += int((df[col].isna() & original.notna()).sum())
report["sales_values_failed_to_convert"] = failed


# ------------------------------------------------------ 4. Standardize text columns
for col in TEXT_COLS:                                        # trim spaces
    df[col] = df[col].map(lambda v: v.strip() if isinstance(v, str) else v)

df["Name"] = df["Name"].map(lambda v: v.replace("  ", " ") if isinstance(v, str) else v)
df["Name"] = df["Name"].map(lambda v: v.title() if isinstance(v, str) else v)
df["Platform"] = df["Platform"].map(lambda v: v.upper() if isinstance(v, str) else v)
df["Genre"] = df["Genre"].map(lambda v: v.title() if isinstance(v, str) else v)
df["Publisher"] = df["Publisher"].map(lambda v: v.title() if isinstance(v, str) else v)

# Merge different spellings of the same publisher (whole-cell match only)
df["Publisher"] = df["Publisher"].replace({"Ea": "Electronic Arts",
                                           "Nintendo Co.": "Nintendo"})


# ------------------------------------------------------------ 5. Clean the Year column
def clean_year(value):
    """Extract a 4-digit year from numbers, Excel dates and text in many formats."""
    if value is None or (isinstance(value, float) and np.isnan(value)) or value is pd.NaT:
        return None

    if isinstance(value, (dt.datetime, dt.date, pd.Timestamp)):   # real Excel date
        year = value.year
    elif isinstance(value, (int, float, np.integer, np.floating)) and not isinstance(value, bool):
        year = int(value)
    else:                                                       # text
        text = str(value).strip()
        digits = re.sub(r"\D", "", text)
        n = len(digits)
        if n == 2:                                              # '97  ->  1997
            x = int(digits)
            year = 1900 + x if x >= 80 else 2000 + x
        elif n == 4:                                            # 'Y2008', '2006 ', '2006AD'
            year = int(digits)
        elif "." in text and n == 5:                            # '2016.0'
            year = int(digits[:4])
        elif n >= 8 and len(text) == 10 and text[4] == "-":     # '2001-02-09'
            year = int(digits[:4])
        elif n >= 5:                                            # '24/06/2009', 'Jun 23, 2005'
            year = int(digits[-4:])
        else:
            return None

    return year if 1980 <= year <= 2020 else None               # impossible years -> empty


df["Year"] = df["Year"].map(clean_year).astype("Int64")         # whole number, empty allowed
report["year_missing_after_cleaning"] = int(df["Year"].isna().sum())

# Same column order as in Power BI
df = df[["Rank", "Name", "Year", "Platform", "Genre", "Publisher",
         "NA_Sales", "EU_Sales", "JP_Sales", "Other_Sales", "Global_Sales"]]


# ---------------------------------------------------------------- 6. Missing values
for col in ["NA_Sales", "EU_Sales", "JP_Sales", "Other_Sales"]:
    df[col] = df[col].fillna(0)                                 # empty = no sales in that region
for col in ["Platform", "Genre", "Publisher"]:
    df[col] = df[col].fillna("Unknown")
# Year is left empty on purpose: we do not invent a release year.


# ------------------------------------------------------------------ 7. Save + report
df.to_csv(OUTPUT_FILE, index=False, encoding="utf-8")

print("Cleaning report")
print("---------------")
for key, value in report.items():
    print(f"{key}: {value}")
print(f"rows_final: {len(df)}   columns_final: {df.shape[1]}")
print(f"distinct Platform: {df['Platform'].nunique()}   distinct Genre: {df['Genre'].nunique()}"
      f"   distinct Publisher: {df['Publisher'].nunique()}")
print(f"Year range: {df['Year'].min()} - {df['Year'].max()}")
print(f"Saved to: {OUTPUT_FILE}")
