# engine/transforms.py
import pandas as pd
import numpy as np
import logging
import os
import time

# Cross-platform file locking
try:
    import msvcrt
    def _lock_file(f):
        msvcrt.locking(f.fileno(), msvcrt.LK_LOCK, 1)
    def _unlock_file(f):
        msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
except ImportError:
    try:
        import fcntl
        def _lock_file(f):
            fcntl.flock(f.fileno(), fcntl.LOCK_EX)
        def _unlock_file(f):
            fcntl.flock(f.fileno(), fcntl.LOCK_UN)
    except ImportError:
        # Fallback: no locking available
        def _lock_file(f):
            pass
        def _unlock_file(f):
            pass

def coerce_numeric(df: pd.DataFrame, specs: list, sheet_name: str = "?", suppress_missing: bool = False) -> pd.DataFrame:
    """Applies numeric coercion (int or float) to specified columns in a DataFrame."""
    for col, typ, decimals in specs:
        if col not in df.columns:
            if not suppress_missing:
                logging.warning(f"Sheet '{sheet_name}': Coerce column '{col}' not found. Skipping.")
            continue
        if typ == "int":
            df[col] = pd.to_numeric(df[col], errors="coerce").round(0).astype("Int64")
        else:
            df[col] = pd.to_numeric(df[col], errors="coerce")
            if decimals is not None: df[col] = df[col].round(decimals)
    return df

def coerce_with_quarantine(df: pd.DataFrame, col: str, typ: str, decimals: int = None) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Splits DataFrame into clean and error rows based on type coercion.
    Returns (clean_df, error_df)
    """
    if typ == "int":
        converted = pd.to_numeric(df[col], errors='coerce')
        is_valid = converted.notna() & (converted == converted.round())
    else:
        converted = pd.to_numeric(df[col], errors='coerce')
        is_valid = converted.notna()

    clean_df = df[is_valid].copy()
    error_df = df[~is_valid].copy()

    if typ == "int":
        clean_df[col] = pd.to_numeric(clean_df[col]).round(0).astype("Int64")
    else:
        clean_df[col] = pd.to_numeric(clean_df[col])
        if decimals is not None: 
            clean_df[col] = clean_df[col].round(decimals)

    if not error_df.empty:
        error_df["_Error_Reason"] = f"Failed coercion on '{col}' to {typ}"

    return clean_df, error_df

def apply_renames(df: pd.DataFrame, global_map: dict, per_sheet_map: dict, sheet_name: str = "?", suppress_missing: bool = False) -> pd.DataFrame:
    """Applies column renames from global and per-sheet mappings."""
    final_map = dict(global_map)
    if sheet_name in per_sheet_map:
        final_map.update(per_sheet_map[sheet_name])
    
    cols_to_remove = []
    for old in final_map.keys():
        if old not in df.columns:
            if not suppress_missing:
                logging.warning(f"Sheet '{sheet_name}': Rename source column '{old}' not found. Skipping.")
            cols_to_remove.append(old)
            
    for col in cols_to_remove: final_map.pop(col, None)
    if final_map: df.rename(columns=final_map, inplace=True)
    return df

def apply_column_generation(df: pd.DataFrame, sheet: str, rules_map: dict) -> pd.DataFrame:
    """
    Generates new columns based on rules.

    Supports two formats:
    1. Simple static value: {sheet: {col: value}}
    2. Conditional rules: {sheet: {col: [(condition, value), ...]}}
       - Use condition '*' for default value
       - Conditions are evaluated using df.eval()
    """
    sheet_rules = rules_map.get(sheet)
    if not sheet_rules:
        return df

    for new_col, rule_value in sheet_rules.items():
        # Simple static value case
        if not isinstance(rule_value, list):
            df[new_col] = rule_value
            continue

        # Conditional rules case: [(condition, value), ...]
        conditions = []
        choices = []
        default_value = np.nan

        for condition, value in rule_value:
            if condition == '*':
                default_value = value
            else:
                try:
                    conditions.append(df.eval(condition))
                    choices.append(value)
                except Exception as e:
                    logging.warning(f"Sheet '{sheet}': Condition '{condition}' error: {e}")
                    continue

        if conditions:
            df[new_col] = np.select(conditions, choices, default=default_value)
        elif default_value is not np.nan:
            df[new_col] = default_value

    return df

def process_sheet(df: pd.DataFrame, sheet_name: str, args, maps: dict, final_outdir: str = None) -> pd.DataFrame:
    """
    Orchestrates the transformation pipeline.
    """
    # 1. Rename
    if maps['rename'] or maps['rename_per_sheet']:
        df = apply_renames(df, maps['rename'], maps['rename_per_sheet'], sheet_name=sheet_name, suppress_missing=args.suppress_missing_rename)

    # 2. Coerce & Quarantine
    sheet_coerce = list(maps['coerce_global'])
    if sheet_name in maps['coerce_per_sheet']:
        sheet_coerce.extend(maps['coerce_per_sheet'][sheet_name])
    
    if sheet_coerce:
        if args.quarantine:
            for col, typ, decimals in sheet_coerce:
                if col in df.columns:
                    df, error_df = coerce_with_quarantine(df, col, typ, decimals)
                    if not error_df.empty and final_outdir and not args.dry_run:
                        err_path = os.path.join(final_outdir, f"ERRORS_{sheet_name}.csv")
                        # Use file locking for safe concurrent writes
                        max_retries = 3
                        for attempt in range(max_retries):
                            try:
                                hdr = not os.path.exists(err_path)
                                with open(err_path, 'a', encoding=args.encoding, newline='') as f:
                                    _lock_file(f)
                                    try:
                                        error_df.to_csv(f, header=hdr, index=False)
                                    finally:
                                        _unlock_file(f)
                                break
                            except (IOError, OSError) as e:
                                if attempt < max_retries - 1:
                                    time.sleep(0.1 * (attempt + 1))
                                else:
                                    logging.error(f"Failed to write quarantine file after {max_retries} attempts: {e}")
                        logging.warning(f"Sheet '{sheet_name}': {len(error_df)} rows quarantined for '{col}'.")
        else:
            df = coerce_numeric(df, sheet_coerce, sheet_name=sheet_name, suppress_missing=args.suppress_missing_coerce)

    # 3. Update Values (replace old values with new values in specific columns)
    if sheet_name in maps['update_values']:
        for update_rule in maps['update_values'][sheet_name]:
            col = update_rule['col']
            old_val = update_rule['old']
            new_val = update_rule['new']
            if col in df.columns:
                df[col] = df[col].replace(old_val, new_val)
            else:
                logging.warning(f"Sheet '{sheet_name}': Update column '{col}' not found. Skipping.")
            
    # 4. Generate Columns
    if sheet_name in maps['generate_column']:
        df = apply_column_generation(df, sheet_name, maps['generate_column'])

    # 5. Filter
    if args.filter:
        try:
            original_len = len(df)
            df = df.query(args.filter)
            if args.debug:
                logging.debug(f"Sheet '{sheet_name}': Filtered rows from {original_len} to {len(df)}")
        except Exception as e:
            logging.error(f"Sheet '{sheet_name}': Filter error '{args.filter}': {e}")

    # 6. Reorder
    if sheet_name in maps['reorder_per_sheet']:
        desired_order = maps['reorder_per_sheet'][sheet_name]
        valid_cols = [c for c in desired_order if c in df.columns]
        df = df[valid_cols]

    # 7. Summarize
    if args.summarize:
        try:
            parts = args.summarize.split(":")
            if len(parts) != 3:
                logging.warning(f"Sheet '{sheet_name}': Bad summarize format. Use Group:Col:Op")
            else:
                group_col, target_col, op = parts
                if group_col in df.columns and target_col in df.columns:
                    df[target_col] = pd.to_numeric(df[target_col], errors='coerce')
                    df = df.groupby(group_col, as_index=False)[target_col].agg(op)
                    logging.info(f"Sheet '{sheet_name}': Summarized '{target_col}' by '{group_col}' ({op})")
        except Exception as e:
            logging.error(f"Sheet '{sheet_name}': Summarize error: {e}")

    return df