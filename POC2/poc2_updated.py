import os
import time
import warnings

import pandas as pd
from sqlalchemy import create_engine

# === CONFIGURATION ===

POSTGRESQL_URI = "postgresql+psycopg2://postgres:1234@localhost:5432/test"
TABLE_NAMES = [
    "uploaded_table_poc_spreadsheet_sheet1",
    "uploaded_table_poc_spreadsheet_sheet2"
]
TIME_COLUMN = "subscription_date"
FREQ = "Y"  # 'Y' for Year, 'M' for Month, 'Q' for Quarter

# === SUPPRESS WARNINGS ===
warnings.filterwarnings("ignore")


# === STEP 2: FETCH DATA ===
def fetch_data(table_name):
    try:
        print(f"\n Connecting to DB and loading table: '{table_name}'")
        engine = create_engine(POSTGRESQL_URI)
        df = pd.read_sql(f"SELECT * FROM {table_name}", engine)
        df[TIME_COLUMN] = pd.to_datetime(df[TIME_COLUMN], errors='coerce')
        df = df.dropna(subset=[TIME_COLUMN])
        print(f" Fetched {len(df)} rows from '{table_name}' with {len(df.columns)} columns.")
        return df
    except Exception as e:
        print(f" Error fetching data from '{table_name}': {e}")
        return None


# === STEP 3: CSV EXPORT ===
def export_to_csv(df, table_name):
    try:
        output_file = f"{table_name}_export.csv"
        print(f"\n Exporting to CSV: {output_file}")
        start = time.time()
        df.to_csv(output_file, index=False)
        duration = round(time.time() - start, 2)
        size_kb = os.path.getsize(output_file) / 1024
        print(f" CSV saved: {output_file} | {size_kb:.2f} KB | {duration:.2f} sec")
    except Exception as e:
        print(f" CSV export failed for '{table_name}': {e}")


# === STEP 4: EXCEL EXPORT ===
def export_to_excel_with_timing(df, table_name):
    try:
        output_excel = f"{table_name}_export.xlsx"
        timing_report = f"{table_name}_timing_report.csv"
        grouped = df.groupby(pd.Grouper(key=TIME_COLUMN, freq=FREQ))
        timing_log = []

        print(f"\n Exporting grouped Excel to: {output_excel}")
        with pd.ExcelWriter(output_excel, engine='xlsxwriter') as writer:
            for period, group in grouped:
                if group.empty:
                    continue

                # Sheet name logic
                if FREQ == "Y":
                    sheet_name = str(period.year)
                elif FREQ == "M":
                    sheet_name = period.strftime("%Y-%m")
                elif FREQ == "Q":
                    sheet_name = f"{period.year}-Q{((period.month - 1) // 3 + 1)}"
                else:
                    sheet_name = str(period.date())
                sheet_name = sheet_name[:31]

                start_time = time.time()
                group.to_excel(writer, sheet_name=sheet_name, index=False)
                duration = round(time.time() - start_time, 2)
                timing_log.append({
                    "Sheet": sheet_name,
                    "Rows": len(group),
                    "Write Time (sec)": duration
                })
                print(f"  Sheet '{sheet_name}' written in {duration:.2f} sec.")

        timing_df = pd.DataFrame(timing_log)
        timing_df.to_csv(timing_report, index=False)
        print(f"\n Timing report saved: {timing_report}")
        print(timing_df.to_string(index=False))
    except Exception as e:
        print(f" Excel export failed for '{table_name}': {e}")


# === STEP 1 + 5: MAIN WORKFLOW ===
def main():
    print("\n Choose export format:")
    print("1. CSV\n2. Excel (multi-sheet)\n3. Both")
    choice = input("Enter your choice (1/2/3): ").strip()

    for table in TABLE_NAMES:
        df = fetch_data(table)
        if df is None:
            print(f" Skipping '{table}' due to data fetch failure.")
            continue

        if choice == "1":
            export_to_csv(df, table)
        elif choice == "2":
            export_to_excel_with_timing(df, table)
        elif choice == "3":
            export_to_csv(df, table)
            export_to_excel_with_timing(df, table)
        else:
            print(" Invalid input. Please enter 1, 2, or 3.")
            break


# === ENTRY POINT ===
if __name__ == "__main__":
    main()
