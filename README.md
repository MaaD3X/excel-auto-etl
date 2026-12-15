# Excel Auto-ETL

A quick Python script I built to stop doing the same repetitive Excel cleanup over and over (fixing mixed dates, stripping `$` and commas from numbers, removing extra spaces, and widening columns so Excel stops showing `########`).

You run it from the terminal, point it at an `.xlsx` file, answer two yes/no questions, and it outputs a cleaned copy without touching your original file.

### Before
![Before](assets/Raw%20Data-Before.png)

### After
![After](assets/Clean%20Data-After.png)

## What it actually does
- Trims spaces from column headers and text cells, and fixes double spaces inside text.
- Drops completely blank rows and exact duplicate rows.
- Detects columns with `"date"` in the header, parses mixed date formats (`-` and `/`), formats them cleanly as `YYYY-MM-DD`, and drops rows with broken dates.
- Finds numbers stored as text (like `$3,500` or `45%`), strips the symbols, and fills missing values with the column median.
- Leaves ID columns (`id`, `order_id`, etc.) alone so they don't get messed up by math operations.
- Optionally converts negative numbers to positive and caps extreme outliers using IQR.
- Auto-fits column widths in the output Excel file.

## Quick Start

```bash
git clone https://github.com/MaaD3X/excel-auto-etl.git
cd excel-auto-etl
pip install -r requirements.txt
python auto_etl.py
```

When prompted, enter the path to your Excel file (or run `python sample_data/make_data.py` first to generate a 1,000-row messy test file). The cleaned file saves in the same folder as `clean_<filename>.xlsx`.

### Example Output

```text
==========================================
           AUTO-ETL FOR EXCEL
==========================================

Enter Excel file name or full path (e.g., raw_data.xlsx): raw_data_1000.xlsx
Convert negative numbers to positive? (y/n): y
Cap extreme numeric outliers? (y/n): y

Loaded 1035 rows and 10 columns. Cleaning...

================ SUMMARY =================
Rows before cleaning: 1035
Duplicates removed: 25
Rows after cleaning: 969
Output file: clean_raw_data_1000.xlsx
==========================================
```

## File Size & Speed
This uses `openpyxl`, which is fine for normal spreadsheets but slows down on massive files:
- **< 50k rows:** a few seconds
- **50k – 250k rows:** 30 seconds to a few minutes
- **250k+ rows:** slow and heavy on RAM

If you work with huge `.xlsx` files, install `python-calamine` and change the read line in `auto_etl.py` to `pd.read_excel(input_path, engine="calamine")` for a big speed boost—or convert to `.csv` first.

## Known Limitations / To-Do
- Only reads the first sheet of an Excel workbook right now.
- Assumes date columns have the word `"date"` in the column name.
- Planned: `.csv` support and a flag to append multiple monthly files from a folder.
