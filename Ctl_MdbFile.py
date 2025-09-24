import pyodbc
import os

# Path to Access MDB file
mdb_file = r"G:\Results Web Scraping\2025\Table_Creation_MDB\NEW_REG_OREG_WEB_RESULT_DATA_2025.mdb"
conn_str = (
    r"Driver={Microsoft Access Driver (*.mdb, *.accdb)};"
    f"DBQ={mdb_file};"
)

# Output directory for CTL files
ctl_output_dir = r"G:\Results Web Scraping\2025\Table_Creation_MDB"
os.makedirs(ctl_output_dir, exist_ok=True)

try:
    conn = pyodbc.connect(conn_str)
    cursor = conn.cursor()

    # Fetch user-defined tables (skip system tables)
    tables = [
        row.table_name
        for row in cursor.tables(tableType='TABLE')
        if not row.table_name.startswith('MSys')
    ]

    if not tables:
        print("No user tables found.")
        exit()

    for table in tables:
        print(f"\n-- Table: {table}")
        print(f"CREATE TABLE {table} (")

        columns = cursor.columns(table=table)
        col_lines = []
        ctl_fields = []

        for col in columns:
            col_name = col.column_name
            col_type = col.type_name
            col_size = col.column_size
            nullable = 'NULL' if col.nullable else 'NOT NULL'

            # Basic type mapping for Oracle
            if col_type in ('VARCHAR', 'TEXT', 'MEMO'):
                oracle_type = f"VARCHAR2({col_size})"
            elif col_type in ('INTEGER', 'COUNTER'):
                oracle_type = "NUMBER"
            elif col_type in ('DATETIME',):
                oracle_type = "DATE"
            elif col_type in ('DOUBLE', 'FLOAT', 'REAL'):
                oracle_type = "FLOAT"
            elif col_type in ('DECIMAL', 'NUMERIC'):
                oracle_type = f"NUMBER({col_size})"
            else:
                oracle_type = f"{col_type}({col_size})"  # fallback

            col_lines.append(f"  {col_name} {oracle_type} {nullable}")

            # CTL field mapping
            if col_type.upper() == 'DATETIME':
                ctl_fields.append(f'  {col_name} DATE "YYYY-MM-DD"')
            else:
                ctl_fields.append(f'  {col_name}')

        print(",\n".join(col_lines))
        print(");")

        # Write CTL file for the table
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

        ctl_file_path = os.path.join(ctl_output_dir, f"TEMPMRK.ctl")
        with open(ctl_file_path, "w") as ctl_file:
            ctl_file.write("\n".join(ctl_lines))

        print(f"✅ CTL file written to: {ctl_file_path}")

except pyodbc.Error as e:
    print("Error connecting to Access database:", e)
