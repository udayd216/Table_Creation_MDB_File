import pyodbc
import os

mdb_file = r"F:\RESULT\SSC_TS\TG_SSC_MARCH_2025_WEB_RESULT\Table\NEW_REG_OREG_WEB_RESULT_DATA_2025.mdb"
conn_str = (
    r"Driver={Microsoft Access Driver (*.mdb, *.accdb)};"
    f"DBQ={mdb_file};"
)

ctl_output_dir = r"F:\RESULT\SSC_TS\CTL_FILES"
os.makedirs(ctl_output_dir, exist_ok=True)

target_table = None  # Optional: Set this to a specific table like "STUDENT"

try:
    conn = pyodbc.connect(conn_str)
    cursor = conn.cursor()

    # Get the first non-system table or use target_table if provided
    tables = [
        row.table_name
        for row in cursor.tables(tableType='TABLE')
        if not row.table_name.startswith('MSys')
    ]

    if not tables:
        print("No user tables found.")
        exit()

    table = target_table if target_table else tables[0]

    print(f"Generating CTL for table: {table}")

    columns = cursor.columns(table=table)
    ctl_fields = []

    for col in columns:
        col_name = col.column_name
        col_type = col.type_name

        if col_type.upper() == 'DATETIME':
            ctl_fields.append(f'  {col_name} DATE "YYYY-MM-DD"')
        else:
            ctl_fields.append(f'  {col_name}')

    ctl_lines = [
        "OPTIONS (DIRECT=TRUE, ROWS=50000, READSIZE=1048576)",
        "",
        "LOAD DATA",
        f"APPEND INTO TABLE RESULT.{table}",
        'FIELDS TERMINATED BY "," OPTIONALLY ENCLOSED BY \'"\'',
        "TRAILING NULLCOLS",
        "(",
        ",\n".join(ctl_fields),
        ")"
    ]

    ctl_file_path = os.path.join(ctl_output_dir, "TEMPMRK.ctl")
    with open(ctl_file_path, "w") as ctl_file:
        ctl_file.write("\n".join(ctl_lines))

    print(f"✅ CTL file written to: {ctl_file_path}")

except pyodbc.Error as e:
    print("❌ Error connecting to Access database:", e)
