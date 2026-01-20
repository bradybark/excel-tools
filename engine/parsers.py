# engine/parsers.py
import argparse
import re

def parse_sheet_list(arg_str):
    """
    Parses a string of sheet names into a set.
    Supports delimiters: semicolon (;) and comma (,).
    Example: "Sheet1;Sheet2,Sheet3" -> {'Sheet1', 'Sheet2', 'Sheet3'}
    """
    if not arg_str:
        return None
    # Normalize commas to semicolons, then split
    return set(s.strip() for s in arg_str.replace(",", ";").split(";") if s.strip())

def parse_sheet_usecols(arg_str):
    """
    Parses mapping string: "Sheet1:A,B,C; Sheet2:D,E"
    Returns: {'Sheet1': 'A,B,C', 'Sheet2': 'D,E'}
    """
    if not arg_str:
        return {}
    mapping = {}
    # Split by semicolon for different sheets
    for part in arg_str.split(';'):
        if ':' in part:
            sheet, cols = part.split(':', 1)
            mapping[sheet.strip()] = cols.strip()
    return mapping

def parse_coerce(arg_str):
    """
    Parses global coerce specification: "Col1:float:2;Col2:int" -> [(col, typ, decimals), ...]
    Format: ColumnName:Type[:Decimals]
    Returns list of tuples: (column_name, type_str, decimals_or_none)
    """
    if not arg_str:
        return []
    result = []
    for item in arg_str.replace(",", ";").split(";"):
        item = item.strip()
        if not item:
            continue
        parts = item.split(":")
        if len(parts) >= 2:
            col = parts[0].strip()
            typ = parts[1].strip().lower()
            decimals = int(parts[2].strip()) if len(parts) >= 3 and parts[2].strip().isdigit() else None
            result.append((col, typ, decimals))
        elif len(parts) == 1:
            # Default to float if no type specified
            result.append((parts[0].strip(), "float", None))
    return result

def parse_coerce_per_sheet(arg_str):
    """
    Parses per-sheet coercion types.
    Syntax: "Sheet1:ColA:int,ColB:float:2; Sheet2:ColC:int"
    Returns: {'Sheet1': [(col, typ, decimals), ...], ...}
    """
    if not arg_str:
        return {}
    mapping = {}

    parts = arg_str.split(';')
    # If the AI used commas between sheets like "Sheet1:.. , Sheet2:.."
    if len(parts) == 1 and ',' in arg_str and arg_str.count(':') > 2:
        parts = arg_str.split(',')

    for part in parts:
        if not part.strip():
            continue

        if ':' not in part:
            continue

        # Extract Sheet Name (first item before colon)
        sheet_name, rest = part.split(':', 1)
        sheet_name = sheet_name.strip()

        if sheet_name not in mapping:
            mapping[sheet_name] = []

        # Parse Columns (ColName:Type[:Decimals])
        col_defs = rest.replace(",", ";").split(";")

        for col_def in col_defs:
            col_def = col_def.strip()
            if not col_def:
                continue
            col_parts = col_def.split(':')
            if len(col_parts) >= 2:
                col = col_parts[0].strip()
                dtype = col_parts[1].strip().lower()
                decimals = int(col_parts[2].strip()) if len(col_parts) >= 3 and col_parts[2].strip().isdigit() else None
                mapping[sheet_name].append((col, dtype, decimals))
            elif len(col_parts) == 1 and col_parts[0].strip():
                # Default to float if no type specified
                mapping[sheet_name].append((col_parts[0].strip(), "float", None))

    return mapping

def parse_rename_map(arg_str):
    """Global rename: "Old:New; Old2:New2" """
    if not arg_str:
        return {}
    d = {}
    for item in arg_str.replace(",", ";").split(";"):
        if ':' in item:
            o, n = item.split(':', 1)
            d[o.strip()] = n.strip()
    return d

def parse_rename_per_sheet(arg_str):
    """ "Sheet1:Old:New,Old2:New2; Sheet2:..." """
    if not arg_str:
        return {}
    mapping = {}
    parts = arg_str.split(';')
    for part in parts:
        if ':' in part:
            sheet, rest = part.split(':', 1)
            sheet = sheet.strip()
            mapping[sheet] = {}
            renames = rest.replace(",", ";").split(";")
            for r in renames:
                if ':' in r:
                    o, n = r.split(':', 1)
                    mapping[sheet][o.strip()] = n.strip()
    return mapping

def parse_name_map(arg_str):
    """ "Sheet1:CleanName; Sheet2:OtherName" """
    if not arg_str:
        return {}
    d = {}
    for item in arg_str.replace(",", ";").split(";"):
        if ':' in item:
            old, new = item.split(':', 1)
            d[old.strip()] = new.strip()
    return d

def parse_update_values(arg_str):
    """ "Sheet1:Col:OldVal:NewVal" """
    if not arg_str:
        return {}
    mapping = {}
    for part in arg_str.split(';'):
        if part.count(':') >= 3:
            sheet, col, old, new = part.split(':', 3)
            sheet = sheet.strip()
            if sheet not in mapping: mapping[sheet] = []
            mapping[sheet].append({
                'col': col.strip(),
                'old': old.strip(),
                'new': new.strip()
            })
    return mapping

def parse_reorder_per_sheet(arg_str):
    """ "Sheet1:ColA,ColB,ColC" """
    if not arg_str:
        return {}
    mapping = {}
    for part in arg_str.split(';'):
        if ':' in part:
            sheet, cols = part.split(':', 1)
            # Handle comma separated columns
            mapping[sheet.strip()] = [c.strip() for c in cols.replace(";", ",").split(",") if c.strip()]
    return mapping

def parse_generate_column(arg_str):
    """ "Sheet1:NewCol:Value" """
    if not arg_str:
        return {}
    mapping = {}
    for part in arg_str.split(';'):
        if part.count(':') >= 2:
            sheet, col, val = part.split(':', 2)
            sheet = sheet.strip()
            if sheet not in mapping: mapping[sheet] = {}
            mapping[sheet][col.strip()] = val.strip()
    return mapping

def parse_header_row_sheet(arg_str):
    """ "Sheet1:2; Sheet2:5" """
    if not arg_str:
        return {}
    mapping = {}
    for part in arg_str.replace(",", ";").split(';'):
        if ':' in part:
            sheet, row = part.split(':', 1)
            try:
                mapping[sheet.strip()] = int(row.strip())
            except:
                pass
    return mapping

def resolve_usecols_for_sheet(sheet_name, sheet_usecols_map, global_usecols):
    """
    Returns the specific usecols string/list for a given sheet.
    Priority: Sheet Specific > Global > None
    """
    if sheet_name in sheet_usecols_map:
        return sheet_usecols_map[sheet_name]
    return global_usecols