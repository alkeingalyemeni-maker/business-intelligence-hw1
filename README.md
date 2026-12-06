# Business Intelligence Assignment 1

**Student Name:** مازن بكيل مجاهد
**Course:** Business Intelligence
**Dataset:** vgsales (video game sales, 11 columns)

## Project Files

| # | File | Description |
|---|------|-------------|
| 1 | `vgsales_dirty.xlsx` | Original dirty dataset (before cleaning) |
| 2 | `vgsales_cleaned.xlsx` | Cleaned dataset using Power BI (Power Query) |
| 3 | `cleaned_vgsales_pandas.csv` | Cleaned dataset using Python (pandas) |
| 4 | `cleaning_data_by_pandas.py` | pandas data cleaning code |
| 5 | `cleaning_code_power_query.m` | Power Query (M) cleaning code copied from Advanced Editor |
| 6 | `vgsales_hw.pbix` | Power BI project file |

## Data Problems Found

- 3 completely blank rows and 150 duplicated rows (16,751 rows loaded, 16,598 after cleaning)
- Missing values in `Platform`, `Genre`, `Publisher`, `NA_Sales` and `Year`
- Extra spaces and mixed upper/lower case in `Name`, `Platform`, `Genre` and `Publisher`
- Different spellings of the same publisher (for example `EA`, `Nintendo Co.`)
- Sales numbers stored as text, some with a decimal comma (`0,52`)
- `Year` stored in many formats: numbers, Excel dates, text dates, 2-digit years, and impossible years

## Cleaning Steps (same order in Power BI and pandas)

1. Remove blank rows
2. Remove duplicates using `Rank` as the unique key, then sort by `Rank`
3. Convert the five sales columns to numbers (replace `,` with `.`)
4. Trim spaces, fix upper/lower case, merge publisher spellings
5. Extract a clean 4-digit year from `Year`; years outside 1980-2020 become empty
6. Replace missing sales with `0` and missing text values with `Unknown` (`Year` is left empty)

## Known Limitations (not treated)

- Negative `JP_Sales` values (-1) and the outlier value 999.99 in `Other_Sales` were left as they are
- `Global_Sales` was not recalculated, so some totals do not match the sum of the regions
- Capitalizing each word changes some names (for example `Mickey'S`)
- `Year` is empty for the rows where the year was missing or impossible

## Tools

Power BI Desktop (Power Query) and Python 3 with pandas.
The pandas script and this README were prepared with the help of an AI assistant (Claude). The Power BI cleaning was performed by the student following step-by-step guidance.

## How to run the pandas script

```
pip install pandas openpyxl
python cleaning_data_by_pandas.py
```
Keep `vgsales_dirty.xlsx` in the same folder as the script.
