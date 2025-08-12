# PoC-TML

This repo contains two Proof of Concepts for PostgreSQL data handling.

## PoC 1: Excel → PostgreSQL
- Reads Excel files (`.xlsx` format) from `excel_files/`
- Cleans columns, drops empty rows
- Creates/updates PostgreSQL tables automatically
- Uploads data with multi-threading
- Logs all operations

**Run:**  
```bash
python poc1.py
```

## PoC 2: PostgreSQL → Excel/CSV
- Fetches data from specified tables
- Groups by Year/Month/Quarter
- Exports as CSV, Excel (multi-sheet), or both
- Generates timing report

**Run:**  
```bash
python poc2.py
```

## Requirements
```txt
pandas
sqlalchemy
psycopg2-binary
# Requires PostgreSQL installed: https://www.postgresql.org/download/
```
Install with:
```bash
pip install -r requirements.txt
```

## Setup
1. Install PostgreSQL & create DB (`test`)
2. Update DB credentials in scripts
3. Place Excel files in `.xlsx` format inside `excel_files/`
4. Run scripts

## Structure
```
poc1.py
poc2.py
requirements.txt
excel_files/
temp_csv/
logs/
```




