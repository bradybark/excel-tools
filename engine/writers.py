# engine/writers.py
import pandas as pd
import numpy as np
from . import utils

def generate_create_table_sql(df: pd.DataFrame, table_name: str) -> str:
    """Generates a CREATE TABLE SQL statement for the given DataFrame."""
    type_map = {
        'int64': 'INTEGER',
        'float64': 'DECIMAL(18,2)',
        'object': 'VARCHAR(255)',
        'bool': 'BOOLEAN',
        'datetime64[ns]': 'DATETIME',
        'Int64': 'INTEGER'
    }
    
    col_defs = []
    for col_name, dtype in df.dtypes.items():
        sql_type = type_map.get(str(dtype), 'VARCHAR(255)')
        col_defs.append(f"    {utils.sanitize_filename(col_name)} {sql_type}")
    
    clean_name = utils.sanitize_filename(table_name)
    return f"CREATE TABLE {clean_name} (\n" + ",\n".join(col_defs) + "\n);\n"

def generate_insert_sql(df: pd.DataFrame, table_name: str, batch_size: int = 1000) -> str:
    """Generates INSERT INTO SQL statements in batches."""
    clean_name = utils.sanitize_filename(table_name)
    cols = [utils.sanitize_filename(c) for c in df.columns]
    col_str = ", ".join(cols)
    
    statements = []
    
    # Replace NaN with None for easier processing
    df_clean = df.replace({np.nan: None})
    
    total_rows = len(df_clean)
    for start_idx in range(0, total_rows, batch_size):
        end_idx = min(start_idx + batch_size, total_rows)
        batch = df_clean.iloc[start_idx:end_idx]
        
        values_list = []
        for _, row in batch.iterrows():
            row_vals = []
            for val in row:
                if val is None:
                    row_vals.append("NULL")
                elif isinstance(val, (int, float, np.integer, np.floating)):
                    row_vals.append(str(val))
                else:
                    # Escape single quotes
                    safe_val = str(val).replace("'", "''")
                    row_vals.append(f"'{safe_val}'")
            
            values_list.append(f"({', '.join(row_vals)})")
            
        if values_list:
            stmt = f"INSERT INTO {clean_name} ({col_str}) VALUES\n" + ",\n".join(values_list) + ";"
            statements.append(stmt)
            
    return "\n".join(statements)