import pyodbc
import os
import time
import csv  # <-- Import CSV for safer comma handling

mdb_file = r"F:\RESULT\SSC_TS\TG_SSC_MARCH_2025_WEB_RESULT\Table\NEW_REG_OREG_WEB_RESULT_DATA_2025.mdb"
conn_str = (
    r"Driver={Microsoft Access Driver (*.mdb, *.accdb)};"
    f"DBQ={mdb_file};"
)

output_dir = r"G:\Results Web Scraping\2025\Table_Creation_MDB"

start_time = time.time()

try:
    conn = pyodbc.connect(conn_str, timeout=5)
    cursor = conn.cursor()

    # Create output directory if it doesn't exist
    os.makedirs(output_dir, exist_ok=True)

    # Get list of non-system tables
    tables = [
        row.table_name
        for row in cursor.tables(tableType='TABLE')
        if not row.table_name.startswith('MSys')
    ]

    for table in tables:
        output_file = os.path.join(output_dir, f"{table}.txt")

        with open(output_file, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f, quoting=csv.QUOTE_MINIMAL)

            cursor.execute(f"SELECT * FROM [{table}]")

            # Optional: Write header
            # columns = [column[0] for column in cursor.description]
            # writer.writerow(columns)

            while True:
                rows = cursor.fetchmany(5000)
                if not rows:
                    break
                for row in rows:
                    row_data = [str(item) if item is not None else "" for item in row]
                    writer.writerow(row_data)

        print(f"Extracted: {output_file}")

    duration = time.time() - start_time
    print(f"All tables exported in {duration:.2f} seconds")

except pyodbc.Error as e:
    print("Error connecting to Access database:", e)
