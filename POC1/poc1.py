# === IMPORTS ===
import logging
import os
import threading
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
import re

import pandas as pd
import psycopg2
from psycopg2 import sql

# === CONFIGURATION ===
EXCEL_FOLDER = "excel_files"
TEMP_CSV_FOLDER = "temp_csv"
POSTGRES_TABLE_BASE = "uploaded_table"
DB_CONFIG = {
    "user": "postgres",
    "password": "1234",
    "host": "localhost",
    "port": "5432",
    "database": "test"
}

CLEAN_COLUMNS = True
DROP_NULL_ROWS = True
CREATE_TABLE_IF_NOT_EXISTS = True
MAX_WORKERS = 4

# === LOGGING SETUP ===
timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
os.makedirs("logs", exist_ok=True)
log_path = f"logs/upload_log_{timestamp}.log"
log_file = open(log_path, mode='a', encoding='utf-8')  # Set encoding manually
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(log_file.name)
    ]
)

os.makedirs(TEMP_CSV_FOLDER, exist_ok=True)

report_summary = []
total_rows_uploaded = 0
lock = threading.Lock()

# === UTILITY ===
def sanitize_identifier(name):
    return re.sub(r'\W+', '_', name)

def infer_sql_type(dtype):
    if pd.api.types.is_integer_dtype(dtype):
        return "INTEGER"
    elif pd.api.types.is_float_dtype(dtype):
        return "FLOAT"
    elif pd.api.types.is_bool_dtype(dtype):
        return "BOOLEAN"
    elif pd.api.types.is_datetime64_any_dtype(dtype):
        return "TIMESTAMP"
    else:
        return "TEXT"

def normalize_column_names(columns):
    normalized = []
    seen = set()
    for col in columns:
        base = col.strip().lower().replace(" ", "_")
        new_col = base
        count = 1
        while new_col in seen:
            new_col = f"{base}_{count}"
            count += 1
        seen.add(new_col)
        normalized.append(new_col)
    return normalized

# === PROCESSING ===
def convert_excel_to_csv(excel_path, csv_output_path, sheet_name):
    try:
        df = pd.read_excel(excel_path, engine='openpyxl', sheet_name=sheet_name)
        if CLEAN_COLUMNS:
            df.columns = normalize_column_names(df.columns)
        if DROP_NULL_ROWS:
            df.dropna(how='all', inplace=True)
        df.to_csv(csv_output_path, index=False)
        logging.info(f"Converted: {excel_path} [Sheet: {sheet_name}] -> {csv_output_path}")
        return df.columns.tolist(), df.dtypes, len(df)
    except Exception as e:
        logging.error(f" Failed to convert {excel_path} [Sheet: {sheet_name}]: {e}")
        raise e

def create_or_alter_table(table_name, column_names, dtypes):
    try:
        conn = psycopg2.connect(**DB_CONFIG)
        cursor = conn.cursor()
        cursor.execute("SELECT EXISTS (SELECT FROM information_schema.tables WHERE table_name = %s);", (table_name,))
        exists = cursor.fetchone()[0]

        if not exists:
            columns_def = ", ".join([f"{col} {infer_sql_type(dtypes[col])}" for col in column_names])
            cursor.execute(sql.SQL("CREATE TABLE {} ({})").format(
                sql.Identifier(table_name),
                sql.SQL(columns_def)
            ))
            logging.info(f" Created new table: {table_name}")
        else:
            cursor.execute("SELECT column_name FROM information_schema.columns WHERE table_name = %s;", (table_name,))
            existing_columns = set(row[0] for row in cursor.fetchall())
            new_columns = set(column_names) - existing_columns
            if new_columns:
                for col in new_columns:
                    cursor.execute(sql.SQL("ALTER TABLE {} ADD COLUMN {} {}").format(
                        sql.Identifier(table_name),
                        sql.Identifier(col),
                        sql.SQL(infer_sql_type(dtypes[col]))
                    ))
                logging.info(f" Altered {table_name} to add columns: {', '.join(new_columns)}")

        conn.commit()
        cursor.close()
        conn.close()
    except Exception as e:
        logging.error(f" Failed to create/alter table {table_name}: {e}")
        raise e

def copy_csv_to_postgres(csv_file, table_name):
    try:
        conn = psycopg2.connect(**DB_CONFIG)
        cursor = conn.cursor()
        with open(csv_file, 'r', encoding='utf-8') as f:
            cursor.copy_expert(f"COPY {table_name} FROM STDIN WITH CSV HEADER", f)
        conn.commit()
        cursor.close()
        conn.close()
        logging.info(f" Uploaded: {csv_file} -> {table_name}")
    except Exception as e:
        logging.error(f" Failed to upload {csv_file}: {e}")
        raise e

def process_sheet(file, sheet_name):
    global total_rows_uploaded
    excel_path = os.path.join(EXCEL_FOLDER, file)

    # Sanitize names
    base_filename = sanitize_identifier(os.path.splitext(file)[0].lower())
    safe_sheet_name = sanitize_identifier(sheet_name.lower())
    table_name = sanitize_identifier(f"{POSTGRES_TABLE_BASE}_{base_filename}_{safe_sheet_name}")

    try:
        csv_file = f"{base_filename}_{safe_sheet_name}.csv"
        csv_path = os.path.join(TEMP_CSV_FOLDER, csv_file)
        column_names, dtypes, row_count = convert_excel_to_csv(excel_path, csv_path, sheet_name)
        create_or_alter_table(table_name, column_names, dtypes)
        copy_csv_to_postgres(csv_path, table_name)

        with lock:
            total_rows_uploaded += row_count
            report_summary.append({
                "file": f"{file} [{sheet_name}]",
                "rows": row_count,
                "status": "Success"
            })

    except Exception as e:
        with lock:
            report_summary.append({
                "file": f"{file} [{sheet_name}]",
                "rows": 0,
                "status": f"Failed: {e}"
            })

def process_file(file):
    try:
        excel_path = os.path.join(EXCEL_FOLDER, file)
        sheets = pd.ExcelFile(excel_path).sheet_names
        for sheet_name in sheets:
            process_sheet(file, sheet_name)
    except Exception as e:
        with lock:
            report_summary.append({"file": file, "rows": 0, "status": f"Failed to read Excel: {e}"})

# === MAIN ENTRY ===
def batch_upload_excel_folder():
    files = [f for f in os.listdir(EXCEL_FOLDER) if f.lower().endswith(('.xlsx', '.xls'))]
    if not files:
        print("No Excel files found in the folder.")
        return

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        executor.map(process_file, files)

    print("\n Upload Summary Report")
    print(f"{'File':<40} {'Rows':<10} {'Status'}")
    print("-" * 80)
    for entry in report_summary:
        print(f"{entry['file']:<40} {entry['rows']:<10} {entry['status']}")
    print("-" * 80)
    print(f"Total files processed: {len(report_summary)}")
    print(f"Total rows uploaded: {total_rows_uploaded}")

if __name__ == "__main__":
    batch_upload_excel_folder()
