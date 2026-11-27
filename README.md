# Data Cleaner Pro

A Python tool that cleans messy CSV and Excel files and generates a formatted Excel report.

## Features
- Removes empty rows and duplicate records
- Trims spaces and standardizes text casing
- Converts numbers (including ₹ and commas) and dates safely
- Flags invalid emails without deleting them
- Configurable handling of missing values
- Exports Clean Data, Summary, Data Quality and Cleaning Log sheets

## Install
pip install pandas openpyxl

## Usage
python data_cleaner_pro.py input.csv -o cleaned.xlsx

python data_cleaner_pro.py data.csv --dedupe-on Email

python data_cleaner_pro.py data.xlsx --missing-number median

## Notes
Use --date-format "%d/%m/%Y" for day-first dates.
