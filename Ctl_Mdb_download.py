import pyodbc
import os
import time
import csv

# --- Input & Output Paths ---
mdb_file = r"F:\RESULT\SSC_TS\TG_SSC_MARCH_2025_WEB_RESULT\Table\NEW_REG_OREG_WEB_RESULT_DATA_2025.mdb"
output_dir = r"G:\Results Web Scraping\2025\Table_Creation_MDB"

# Create output directory if it doesn't exist
os.makedirs(output_dir, exist_ok=True)

conn_str = (
    r"Driver={Microsoft Access Driver (*.mdb, *.accdb)};"
    f"DBQ={mdb_file};"
)

start_time = time.time()

try:
    conn = pyodbc.connect(conn_str, timeout=5)
    cursor = conn.cursor()

    # Get list of user-defined tables
    tables = [
        row.table_name
        for row in cursor.tables(tableType='TABLE')
        if not row.table_name.startswith('MSys')
    ]

    if not tables:
        print("No user-defined tables found.")
        exit()

    for table in tables:
        print(f"Processing Table: {table}")

        # --- Step 1: Export table data to .txt file ---
        output_file = os.path.join(output_dir, f"{table}.txt")

        with open(output_file, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f, quoting=csv.QUOTE_MINIMAL)
            cursor.execute(f"SELECT * FROM [{table}]")

            while True:
                rows = cursor.fetchmany(5000)
                if not rows:
                    break
                for row in rows:
                    row_data = [str(item) if item is not None else "" for item in row]
                    writer.writerow(row_data)

        print(f"Data exported to: {output_file}")

        # --- Step 2: Generate CREATE TABLE SQL & CTL file ---
        columns = cursor.columns(table=table)
        col_lines = []
        ctl_fields = []

        for col in columns:
            col_name = col.column_name
            col_type = col.type_name.upper()
            col_size = col.column_size
            nullable = 'NULL' if col.nullable else 'NOT NULL'

            # Map Access types to Oracle types
            if col_type in ('VARCHAR', 'TEXT', 'MEMO'):
                oracle_type = f"VARCHAR2({col_size})"
            elif col_type in ('INTEGER', 'COUNTER'):
                oracle_type = "NUMBER"
            elif col_type == 'DATETIME':
                oracle_type = "DATE"
            elif col_type in ('DOUBLE', 'FLOAT', 'REAL'):
                oracle_type = "FLOAT"
            elif col_type in ('DECIMAL', 'NUMERIC'):
                oracle_type = f"NUMBER({col_size})"
            else:
                oracle_type = f"{col_type}({col_size})"

            col_lines.append(f"  {col_name} {oracle_type} {nullable}")

            if col_type == 'DATETIME':
                ctl_fields.append(f'  {col_name} DATE "YYYY-MM-DD"')
            else:
                ctl_fields.append(f'  {col_name}')

        # Print CREATE TABLE
        print(f"CREATE TABLE {table} (\n" + ",\n".join(col_lines) + "\n);")

        # Write CTL file
        ctl_file_path = os.path.join(output_dir, f"TEMPMRK.ctl")
        ctl_lines = [
            "OPTIONS (DIRECT=TRUE, ROWS=50000, READSIZE=1048576)",
            "",
            "LOAD DATA",
            f"INFILE '{table}.txt'",
            f"APPEND INTO TABLE RESULT.{table}",
            'FIELDS TERMINATED BY "," OPTIONALLY ENCLOSED BY \'"\'',
            "TRAILING NULLCOLS",
            "(",
            ",\n".join(ctl_fields),
            ")"
        ]

        with open(ctl_file_path, "w", encoding='utf-8') as ctl_file:
            ctl_file.write("\n".join(ctl_lines))

        print(f"CTL file created: {ctl_file_path}")

    duration = time.time() - start_time
    print(f"All tasks completed in {duration:.2f} seconds.")

except pyodbc.Error as e:
    print("Error connecting to Access database:", e)
