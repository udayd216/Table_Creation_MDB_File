import pyodbc

# Connection string (make sure .mdb file exists and is not locked)
mdb_file = r"F:\RESULT\SSC_TS\TG_SSC_MARCH_2025_WEB_RESULT\Table\NEW_REG_OREG_WEB_RESULT_DATA_2025.mdb"
conn_str = (
    r"Driver={Microsoft Access Driver (*.mdb, *.accdb)};"
    f"DBQ={mdb_file};"
)

try:
    conn = pyodbc.connect(conn_str)
    cursor = conn.cursor()

    # Fetch user tables only (skip system tables)
    tables = [
        row.table_name
        for row in cursor.tables(tableType='TABLE')
        if not row.table_name.startswith('MSys')
    ]

    for table in tables:
        print(f"\n-- Table: {table}")
        print(f"CREATE TABLE {table} (")

        columns = cursor.columns(table=table)
        col_lines = []
        for col in columns:
            col_name = col.column_name
            col_type = col.type_name
            col_size = col.column_size
            nullable = 'NULL' if col.nullable else 'NOT NULL'

            # Optional: map Access types to Oracle types (very basic)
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

        print(",\n".join(col_lines))
        print(");")

except pyodbc.Error as e:
    print("Error connecting to Access database:", e)
