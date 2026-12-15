import sys
from pathlib import Path
import pandas as pd
import numpy as np


def get_unique_output_path(input_path: Path) -> Path:
    """Create a new output filename if one already exists."""
    output_path = input_path.with_name(f"clean_{input_path.stem}.xlsx")
    counter = 1
    while output_path.exists():
        output_path = input_path.with_name(f"clean_{input_path.stem}_{counter}.xlsx")
        counter += 1
    return output_path


def run_auto_etl():
    print("==========================================")
    print("           AUTO-ETL FOR EXCEL             ")
    print("==========================================\n")

    # 1. Get and validate the input file path
    raw_input = input("Enter Excel file name or full path (e.g., raw_data.xlsx): ")
    input_path = Path(raw_input.strip().strip('"').strip("'"))

    if not input_path.exists():
        print(f"\n[Error] File not found: {input_path}")
        sys.exit(1)

    if input_path.suffix.lower() not in [".xlsx", ".xls"]:
        print(f"\n[Error] Unsupported file type '{input_path.suffix}'. Use .xlsx or .xls.")
        sys.exit(1)

    # 2. Cleaning options
    fix_negatives = input("Convert negative numbers to positive? (y/n): ").strip().lower() == "y"
    cap_outliers = input("Cap extreme numeric outliers? (y/n): ").strip().lower() == "y"

    # 3. Extract
    try:
        df = pd.read_excel(input_path)
    except PermissionError:
        print("\n[Error] Close the file in Excel and try again.")
        sys.exit(1)
    except Exception as e:
        print(f"\n[Error] Failed to read Excel file: {e}")
        sys.exit(1)

    if df.empty:
        print("\n[Warning] The Excel file is empty.")
        sys.exit(0)

    initial_rows = len(df)
    print(f"\nLoaded {initial_rows} rows and {len(df.columns)} columns. Cleaning...")

    # 4. Structure & Duplicates
    df.columns = df.columns.astype(str).str.strip()
    df = df.dropna(how="all")
    before_dedup = len(df)
    df = df.drop_duplicates()
    duplicates_removed = before_dedup - len(df)

    date_cols = []

    # 5. Transform
    for col in df.columns:
        col_lower = col.lower()
        is_id_col = col_lower == "id" or col_lower.endswith("_id") or col_lower.endswith(" id")

        if df[col].isna().all():
            continue

        # Date columns
        if "date" in col_lower:
            df[col] = pd.to_datetime(df[col], format="mixed", errors="coerce")
            df = df.dropna(subset=[col])
            df[col] = df[col].dt.date
            date_cols.append(col)
            continue

        # Text or dirty numeric columns
        if df[col].dtype == "object":
            cleaned_test = df[col].astype(str).str.replace(r"[$,%\s]", "", regex=True)
            numeric_test = pd.to_numeric(cleaned_test, errors="coerce")

            if numeric_test.notna().mean() > 0.5:
                df[col] = numeric_test
            else:
                df[col] = df[col].astype(str).str.strip()
                df[col] = df[col].str.replace(r"\s+", " ", regex=True)
                df[col] = df[col].str.title()
                df[col] = df[col].replace(["Nan", "None", ""], np.nan)

        # Numeric columns (skip ID columns)
        if pd.api.types.is_numeric_dtype(df[col]) and not is_id_col:
            median_val = df[col].median()
            if pd.notna(median_val):
                df[col] = df[col].fillna(median_val)

            if fix_negatives:
                df[col] = np.abs(df[col])

            if cap_outliers and df[col].nunique() > 1:
                q1 = df[col].quantile(0.25)
                q3 = df[col].quantile(0.75)
                iqr = q3 - q1
                if iqr > 0:
                    upper_limit = q3 + 1.5 * iqr
                    df[col] = np.where(df[col] > upper_limit, upper_limit, df[col])

    df = df.reset_index(drop=True)

    # 6. Load (apply YYYY-MM-DD date format and auto-fit column widths)
    output_path = get_unique_output_path(input_path)

    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Clean_Data")
            worksheet = writer.sheets["Clean_Data"]
            for i, col in enumerate(df.columns, 1):
                col_letter = worksheet.cell(1, i).column_letter

                if col in date_cols:
                    for row_idx in range(2, len(df) + 2):
                        worksheet.cell(row=row_idx, column=i).number_format = "yyyy-mm-dd"

                col_values = df[col].astype(str)
                max_val_len = col_values.map(len).max() if not df.empty else 0
                min_width = 14 if col in date_cols else 0
                width = min(max(max_val_len + 4, len(str(col)) + 4, min_width), 50)
                worksheet.column_dimensions[col_letter].width = width
    except PermissionError:
        print(f"\n[Error] Close '{output_path}' in Excel and try again.")
        sys.exit(1)
    except Exception as e:
        print(f"\n[Error] Failed to save output file: {e}")
        sys.exit(1)

    # 7. Summary
    print("\n================ SUMMARY =================")
    print(f"Rows before cleaning : {initial_rows}")
    print(f"Duplicates removed   : {duplicates_removed}")
    print(f"Rows after cleaning  : {len(df)}")
    print(f"Output file          : {output_path.name}")
    print("==========================================")


if __name__ == "__main__":
    run_auto_etl()
