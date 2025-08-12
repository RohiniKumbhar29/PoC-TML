import pandas as pd
import time
import os
import warnings
from sqlalchemy import create_engine

# === CONFIGURATION ===

POSTGRESQL_URI = "postgresql+psycopg2://postgres:1234@localhost:5432/test"
TABLE_NAME = "uploaded_table_customers500000_customers500000"
TIME_COLUMN = "subscription_date"
FREQ = "Y"  # 'Y' for Year, 'M' for Month, 'Q' for Quarter

OUTPUT_CSV = "customers_export.csv"
OUTPUT_EXCEL = "timed_export_by_sheet.xlsx"
TIMING_REPORT = "sheet_write_timing_report.csv"

# === SUPPRESS WARNINGS ===
warnings.filterwarnings("ignore")

# === STEP 2: FETCH DATA ===

def fetch_data():
    try:
        print(f"\n Connecting to DB and loading table: '{TABLE_NAME}'")
        engine = create_engine(POSTGRESQL_URI)
        df = pd.read_sql(f"SELECT * FROM {TABLE_NAME}", engine)
        df[TIME_COLUMN] = pd.to_datetime(df[TIME_COLUMN], errors='coerce')
        df = df.dropna(subset=[TIME_COLUMN])
        print(f" Fetched {len(df)} rows with {len(df.columns)} columns.")
        return df
    except Exception as e:
        print(f" Error fetching data: {e}")
        return None

# === STEP 3: CSV EXPORT ===

def export_to_csv(df):
    try:
        print(f"\n Exporting to CSV: {OUTPUT_CSV}")
        start = time.time()
        df.to_csv(OUTPUT_CSV, index=False)
        duration = round(time.time() - start, 2)
        size_kb = os.path.getsize(OUTPUT_CSV) / 1024
        print(f" CSV saved: {OUTPUT_CSV} | {size_kb:.2f} KB | {duration:.2f} sec")
    except Exception as e:
        print(f" CSV export failed: {e}")

# === STEP 4: EXCEL EXPORT ===

def export_to_excel_with_timing(df):
    try:
        grouped = df.groupby(pd.Grouper(key=TIME_COLUMN, freq=FREQ))
        timing_log = []

        print(f"\n Exporting grouped Excel to: {OUTPUT_EXCEL}")
        with pd.ExcelWriter(OUTPUT_EXCEL, engine='xlsxwriter') as writer:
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

                # Timed sheet write
                start_time = time.time()
                group.to_excel(writer, sheet_name=sheet_name, index=False)
                duration = round(time.time() - start_time, 2)
                timing_log.append({
                    "Sheet": sheet_name,
                    "Rows": len(group),
                    "Write Time (sec)": duration
                })
                print(f"  Sheet '{sheet_name}' written in {duration:.2f} sec.")

        # Export timing log
        timing_df = pd.DataFrame(timing_log)
        timing_df.to_csv(TIMING_REPORT, index=False)
        print(f"\n Timing report saved: {TIMING_REPORT}")
        print(timing_df.to_string(index=False))
    except Exception as e:
        print(f" Excel export failed: {e}")

# === STEP 1 + 5: MAIN WORKFLOW ===

def main():
    print("\n Choose export format:")
    print("1. CSV\n2. Excel (multi-sheet)\n3. Both")
    choice = input("Enter your choice (1/2/3): ").strip()

    df = fetch_data()
    if df is None:
        print(" Aborted due to data fetch failure.")
        return

    if choice == "1":
        export_to_csv(df)
    elif choice == "2":
        export_to_excel_with_timing(df)
    elif choice == "3":
        export_to_csv(df)
        export_to_excel_with_timing(df)
    else:
        print(" Invalid input. Please enter 1, 2, or 3.")

# === ENTRY POINT ===

if __name__ == "__main__":
    main()
