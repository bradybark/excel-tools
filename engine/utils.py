# engine/utils.py
import os
import re
from datetime import datetime

def sanitize_filename(name: str) -> str:
    """Converts a string into a safe filename by replacing invalid characters with underscores."""
    if not isinstance(name, str):
        name = str(name)
    safe = re.sub(r'[^A-Za-z0-9_.-]+', '_', name).strip("_")
    return safe or "Sheet"

def date_str(fmt: str) -> str:
    now = datetime.now()
    if fmt.upper() == "MDDYY": 
        # Enforce zero-padding for single digits
        return f"{now.month:02d}{now.day:02d}{now.year%100:02d}"
    elif fmt.upper() == "MMDDYY": 
        return now.strftime("%m%d%y")
    elif fmt.upper() == "YYYYMMDD": 
        return now.strftime("%Y%m%d")
    else: 
        raise ValueError("Unsupported --auto-date-format. Use MDDYY, MMDDYY, or YYYYMMDD.")

def compute_auto_outdir(auto_root: str, auto_name: str, fmt: str, run_prefix: str) -> str:
    base = os.path.join(auto_root, auto_name)
    date_folder = date_str(fmt)
    date_dir = os.path.join(base, date_folder)
    os.makedirs(date_dir, exist_ok=True)
    n = 1
    while True:
        run_dir = os.path.join(date_dir, f"{run_prefix}{n}")
        if not os.path.exists(run_dir):
            os.makedirs(run_dir, exist_ok=True)
            return run_dir
        n += 1