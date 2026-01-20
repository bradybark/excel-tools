#!/usr/bin/env python3
import argparse
import os
import sys
import logging
import platform
import subprocess
import pandas as pd
import concurrent.futures

# --- LOAD ENVIRONMENT VARIABLES ---
try:
    from dotenv import load_dotenv
    load_dotenv() # Loads .env file into os.environ
except ImportError:
    pass # Safely ignore if python-dotenv is not installed

try:
    from tqdm import tqdm
except ImportError:
    tqdm = None

try:
    import yaml
except ImportError:
    yaml = None

# Import Engine Modules
try:
    from engine import parsers, utils, transforms, writers, worker, ai_helper
except ImportError:
    print("[error] Could not import 'engine'. Ensure the directory is named 'engine' and contains '__init__.py'.")
    sys.exit(1)

# --------------------------------------------------------------------
# Argument Parsing
# --------------------------------------------------------------------
def get_parser():
    """
    Constructs the argument parser. 
    Separated from main() so we can extract help text for the AI.
    """
    conf_parser = argparse.ArgumentParser(add_help=False)
    conf_parser.add_argument("-c", "--config", help="Path to YAML configuration file.", metavar="FILE")
    args, remaining_argv = conf_parser.parse_known_args()

    defaults = {
        "auto_root": "output",      # Default to './output'
        "auto_name": "output",
        "auto_date_format": "MDDYY",
        "auto_run_prefix": "R",
        "header_row": 1,
        "encoding": "utf-8",
        "na": ""
    }

    if args.config:
        if yaml is None:
            print("[error] Config file specified but 'PyYAML' is not installed.")
            sys.exit(1)
        if not os.path.exists(args.config):
            print(f"[error] Config file not found: {args.config}")
            sys.exit(1)
        with open(args.config, "r") as f:
            config_data = yaml.safe_load(f)
            if config_data:
                defaults.update(config_data)

    ap = argparse.ArgumentParser(
        description="Convert Excel sheets to CSVs with dynamic options.",
        parents=[conf_parser]
    )
    
    ap.set_defaults(**defaults)

    ap.add_argument("xlsx", help="Path to the input .xlsx file", nargs="?")
    
    # Selection & filtering
    ap.add_argument("--auto-root", help="Base directory for output. Defaults to './output'.")
    ap.add_argument("--auto-name")
    ap.add_argument("--auto-date-format", choices=["MDDYY","MMDDYY","YYYYMMDD"])
    ap.add_argument("--auto-run-prefix")
    
    ap.add_argument("--usecols", default=None)
    ap.add_argument("--sheet-usecols", dest="sheet_usecols", default=None)
    ap.add_argument("--include-sheets", default=None)
    ap.add_argument("--exclude-sheets", default=None)
    ap.add_argument("--filter", default=None, help="Pandas query string to filter rows.")
    
    # Transformation
    ap.add_argument("--coerce", default=None)
    ap.add_argument("--coerce-per-sheet", dest="coerce_per_sheet", default=None)
    ap.add_argument("--rename", default=None)
    ap.add_argument("--rename-per-sheet", dest="rename_per_sheet", default=None)
    ap.add_argument("--update-values", default=None)
    ap.add_argument("--reorder-per-sheet", default=None)
    ap.add_argument("--generate-column", default=None)
    ap.add_argument("--summarize", default=None, help="Syntax: GroupCol:TargetCol:Op")
    ap.add_argument("--suppress-missing-coerce", action="store_true")
    ap.add_argument("--suppress-missing-rename", action="store_true")
    ap.add_argument("--quarantine", action="store_true", help="Separate invalid coercion rows to error file.")
    
    # Performance
    ap.add_argument("--chunk-size", type=int, default=0, help="Rows per chunk for memory efficiency (Requires openpyxl).")
    
    # Output formatting
    ap.add_argument("--name-map", default=None)
    ap.add_argument("--prefix", default="")
    ap.add_argument("--suffix", default="")
    ap.add_argument("--encoding")
    ap.add_argument("--na")
    ap.add_argument("--split-by", default=None)
    ap.add_argument("--merge-output", action="store_true")
    ap.add_argument("--merge-filename", default="Merged_Output")
    
    # SQL Generation
    ap.add_argument("--SQL", dest="sql", action="store_true", help="Generate SQL CREATE TABLE statements.")
    ap.add_argument("--SQL-insert", dest="sql_insert", action="store_true", help="Generate SQL INSERT statements.")
    
    # Header Control
    ap.add_argument("--header-row", type=int)
    ap.add_argument("--header-row-sheet", default=None)
    
    # Utilities
    ap.add_argument("--list-sheets", action="store_true")
    ap.add_argument("--debug", action="store_true")
    ap.add_argument("--dump-df", action="store_true")
    ap.add_argument("--open-folder", action="store_true")
    ap.add_argument("--dry-run", action="store_true")

    # AI Assistance
    ap.add_argument("--suggest", action="store_true", help="Ask Gemini to generate the processing command.")
    ap.add_argument("--auto-run", action="store_true", help="Automatically run the AI-suggested command without prompt.")
    ap.add_argument("--api-key", default=os.environ.get("GEMINI_API_KEY"), help="Google Gemini API Key.")

    return ap, remaining_argv

# --------------------------------------------------------------------
# Main Execution
# --------------------------------------------------------------------
def main():
    parser, remaining_argv = get_parser()
    args = parser.parse_args(remaining_argv)
    
    logging.basicConfig(
        level=logging.DEBUG if args.debug else logging.INFO,
        format="[%(levelname)s] %(message)s",
        handlers=[logging.StreamHandler()]
    )

    # ----------------------------------------------------------------
    # AI SUGGESTION LOGIC
    # ----------------------------------------------------------------
    if args.suggest:
        if not args.xlsx:
            logging.error("You must provide an .xlsx file for the AI to analyze.")
            sys.exit(1)
            
        print(f"\n🤖 Reading tool capabilities and analyzing '{args.xlsx}'...")
        full_help_text = parser.format_help()
        
        suggestion = ai_helper.suggest_command(
            xlsx_path=args.xlsx, 
            api_key=args.api_key, 
            tool_help_text=full_help_text, 
            requesting_sql=args.sql, 
            requesting_insert=args.sql_insert
        )
        
        if "python" not in suggestion and "main.py" not in suggestion:
             logging.error(f"AI returned an invalid command: {suggestion}")
             sys.exit(1)

        print("\n" + "="*60)
        print("GEMINI SUGGESTED COMMAND:")
        print(suggestion)
        print("="*60 + "\n")
        
        should_run = False
        if args.auto_run:
            print("🚀 '--auto-run' is set. Executing immediately...")
            should_run = True
        else:
            q = input("Run this command now? [y/N] ").lower()
            if q == 'y': should_run = True

        if should_run:
            # --- ROBUST EXECUTION LOGIC ---
            # 1. Clean the suggestion string (remove 'python' or 'python3')
            cmd_str = suggestion.strip()
            if cmd_str.startswith("python3 "):
                cmd_str = cmd_str[8:]
            elif cmd_str.startswith("python "):
                cmd_str = cmd_str[7:]
            
            # 2. Prepend the EXACT python executable currently running
            # This ensures compat on Windows/Linux/Mac/Venv
            final_command = f'"{sys.executable}" {cmd_str}'

            logging.info(f"Spawning subprocess: {final_command}")
            try:
                subprocess.run(final_command, shell=True, check=True)
            except subprocess.CalledProcessError as e:
                logging.error(f"Execution failed with return code {e.returncode}")
                sys.exit(e.returncode)
            sys.exit(0)
        else:
            print("Aborted.")
            sys.exit(0)

    # ----------------------------------------------------------------
    # STANDARD EXECUTION
    # ----------------------------------------------------------------

    if args.chunk_size and args.chunk_size > 0:
        logging.info(f"Chunking enabled: {args.chunk_size} rows per batch. (Forcing engine: openpyxl)")

    if args.xlsx and not os.path.exists(args.xlsx):
        logging.error(f"File not found: {args.xlsx}")
        sys.exit(1)
        
    if not args.xlsx and not args.list_sheets:
        logging.error("No input file specified.")
        sys.exit(1)

    try:
        xls = pd.ExcelFile(args.xlsx, engine="calamine")
        logging.info("Metadata loaded (calamine)")
    except (ImportError, ValueError, TypeError) as e:
        logging.debug(f"Calamine engine unavailable: {e}. Trying openpyxl.")
        try:
            xls = pd.ExcelFile(args.xlsx, engine="openpyxl")
            logging.info("Metadata loaded (openpyxl)")
        except (ImportError, FileNotFoundError, ValueError) as e:
            logging.error(f"Failed to open workbook: {e}")
            sys.exit(1)

    if args.list_sheets:
        for i, name in enumerate(xls.sheet_names, start=1):
            print(f"{i}. {name}")
        sys.exit(0)

    try:
        maps = {
            'sheet_usecols': parsers.parse_sheet_usecols(args.sheet_usecols) if args.sheet_usecols else {},
            'include_set': parsers.parse_sheet_list(args.include_sheets),
            'exclude_set': parsers.parse_sheet_list(args.exclude_sheets),
            'coerce_global': parsers.parse_coerce(args.coerce) if args.coerce else [],
            'coerce_per_sheet': parsers.parse_coerce_per_sheet(args.coerce_per_sheet) if args.coerce_per_sheet else {},
            'rename': parsers.parse_rename_map(args.rename) if args.rename else {},
            'rename_per_sheet': parsers.parse_rename_per_sheet(args.rename_per_sheet) if args.rename_per_sheet else {},
            'name_map': parsers.parse_name_map(args.name_map) if args.name_map else {},
            'update_values': parsers.parse_update_values(args.update_values) if args.update_values else {},
            'reorder_per_sheet': parsers.parse_reorder_per_sheet(args.reorder_per_sheet) if args.reorder_per_sheet else {},
            'generate_column': parsers.parse_generate_column(args.generate_column) if args.generate_column else {},
            'header_row_sheet': parsers.parse_header_row_sheet(args.header_row_sheet) if args.header_row_sheet else {}
        }
    except ValueError as ve:
        logging.error(str(ve))
        sys.exit(1)

    if args.dry_run:
        logging.info("DRY RUN ENABLED: No files will be written.")
        final_outdir = "DRY_RUN_OUTPUT"
    else:
        final_outdir = utils.compute_auto_outdir(args.auto_root, args.auto_name, args.auto_date_format, args.auto_run_prefix)
        logging.info(f"Output directory: {final_outdir}")
        
        log_file = os.path.join(final_outdir, "run.log")
        file_handler = logging.FileHandler(log_file)
        file_handler.setFormatter(logging.Formatter("[%(asctime)s] [%(levelname)s] %(message)s"))
        logging.getLogger().addHandler(file_handler)
        logging.info(f"Logging execution to {log_file}")

    sheets_to_process = []
    for sheet in xls.sheet_names:
        if maps['include_set'] is not None and sheet not in maps['include_set']: continue
        if maps['exclude_set'] is not None and sheet in maps['exclude_set']: continue
        sheets_to_process.append(sheet)

    merged_dfs = []
    sql_statements = []
    success_count = 0

    logging.info(f"Processing {len(sheets_to_process)} sheets with parallel workers...")
    
    worker_args = [(s, args.xlsx, args, maps, final_outdir) for s in sheets_to_process]
    
    with concurrent.futures.ProcessPoolExecutor() as executor:
        if tqdm:
            results = list(tqdm(executor.map(worker.process_sheet_worker, worker_args), total=len(sheets_to_process), unit="sheet"))
        else:
            results = list(executor.map(worker.process_sheet_worker, worker_args))

    for success, msg, df_result, sql_result in results:
        if success:
            logging.info(msg)
            success_count += 1
            if df_result is not None: merged_dfs.append(df_result)
            if sql_result: sql_statements.append(sql_result)
        else:
            logging.error(msg)

    if args.merge_output and merged_dfs:
        logging.info(f"Merging {len(merged_dfs)} sheets into one file...")
        final_df = pd.concat(merged_dfs, ignore_index=True)
        
        if args.split_by and args.split_by in final_df.columns:
            split_col = args.split_by
            for group_val, group_df in final_df.groupby(split_col, dropna=False):
                safe_group = utils.sanitize_filename(str(group_val)) if not pd.isna(group_val) else "Uncategorized"
                out_name = f"{args.merge_filename}_{safe_group}.csv"
                out_path = os.path.join(final_outdir, out_name)
                if not args.dry_run:
                    group_df.to_csv(out_path, index=False, na_rep=args.na, encoding=args.encoding)
                    logging.info(f"Wrote merged split: {out_name}")
        else:
            out_path = os.path.join(final_outdir, f"{args.merge_filename}.csv")
            if not args.dry_run:
                final_df.to_csv(out_path, index=False, na_rep=args.na, encoding=args.encoding)
                logging.info(f"Wrote merged file: {args.merge_filename}.csv")
                
            if args.sql:
                sql_statements.append(writers.generate_create_table_sql(final_df, args.merge_filename))
            if args.sql_insert:
                sql_statements.append(writers.generate_insert_sql(final_df, args.merge_filename))

    if (args.sql or args.sql_insert) and sql_statements and not args.dry_run:
        schema_path = os.path.join(final_outdir, "full_schema.sql")
        with open(schema_path, "w", encoding=args.encoding) as f:
            f.write("\n".join(sql_statements))
        logging.info(f"Generated SQL script at {schema_path}")

    if success_count > 0 and args.open_folder and not args.dry_run:
        try:
            if platform.system() == "Windows": os.startfile(final_outdir)
            elif platform.system() == "Darwin": subprocess.Popen(["open", final_outdir])
            else: subprocess.Popen(["xdg-open", final_outdir])
        except Exception: pass

    # --- FINAL QUARANTINE CHECK ---
    if not args.dry_run and os.path.exists(final_outdir):
        quarantine_files = [f for f in os.listdir(final_outdir) if f.startswith("ERRORS_")]
        if quarantine_files:
            print("\n" + "!"*80)
            print(f"  WARNING: {len(quarantine_files)} SHEET(S) HAD DATA QUALITY ISSUES")
            print("  Rows that failed type coercion were removed and saved to separate error files.")
            print("-" * 80)
            print(f"  Please check the following files in: {final_outdir}")
            for qf in quarantine_files:
                print(f"   • {qf}")
            print("!"*80 + "\n")

    sys.exit(0 if success_count > 0 else 1)

if __name__ == "__main__":
    main()