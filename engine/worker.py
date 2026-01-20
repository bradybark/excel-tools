# engine/worker.py
import os
import logging
import pandas as pd
from . import parsers, utils, transforms, writers

try:
    import openpyxl
except ImportError:
    openpyxl = None

def iter_excel_chunks(path, sheet_name, chunk_size, header_row, usecols=None):
    """
    Generator that yields DataFrames in chunks using openpyxl (read_only).
    Note: This bypasses 'calamine' and 'usecols' string parsing logic for simplicity,
    assuming simpler column selection if chunking is strictly required.
    """
    if openpyxl is None:
        raise ImportError("openpyxl is required for chunked reading.")

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Sheet '{sheet_name}' not found.")
    
    ws = wb[sheet_name]
    rows_iter = ws.rows
    
    # 1. Skip rows before header
    for _ in range(header_row - 1):
        next(rows_iter, None)
        
    # 2. Extract Headers
    header_cells = next(rows_iter, None)
    if not header_cells:
        return
    headers = [str(cell.value) if cell.value is not None else f"Unnamed_{i}" for i, cell in enumerate(header_cells)]
    
    # 3. Yield Chunks
    buffer = []
    for row in rows_iter:
        values = [cell.value for cell in row]
        buffer.append(values)
        
        if len(buffer) >= chunk_size:
            df = pd.DataFrame(buffer, columns=headers)
            yield df
            buffer = []
            
    if buffer:
        yield pd.DataFrame(buffer, columns=headers)
    
    wb.close()

def process_sheet_worker(params):
    """
    Worker function for parallel processing.
    params: (sheet, xlsx_path, args, maps, final_outdir)
    """
    sheet, xlsx_path, args, maps, final_outdir = params
    
    # Configure logging for worker (since it's a separate process)
    logging.basicConfig(
        level=logging.DEBUG if args.debug else logging.INFO,
        format="[%(processName)s] %(message)s"
    )

    try:
        # Determine Header Row
        header_row = maps['header_row_sheet'].get(sheet, args.header_row)
        
        # --- PATH A: Chunked Processing ---
        if args.chunk_size and args.chunk_size > 0:
            if args.merge_output:
                return (False, f"Sheet '{sheet}': Chunking is not compatible with --merge-output yet.", None, None)
            
            if args.summarize:
                return (False, f"Sheet '{sheet}': Summarize is not compatible with chunking.", None, None)

            logging.info(f"Processing '{sheet}' in chunks of {args.chunk_size}...")
            
            chunk_gen = iter_excel_chunks(xlsx_path, sheet, args.chunk_size, header_row)
            
            base_name = maps['name_map'].get(sheet, sheet)
            base_name = utils.sanitize_filename(base_name)
            if args.prefix: base_name = f"{args.prefix}{base_name}"
            if args.suffix: base_name = f"{base_name}{args.suffix}"
            
            out_path = os.path.join(final_outdir, f"{base_name}.csv")
            sql_path = os.path.join(final_outdir, f"{base_name}.sql")
            
            first_chunk = True
            total_rows = 0
            
            # Clear existing files if they exist
            if not args.dry_run:
                if os.path.exists(out_path): os.remove(out_path)
                if os.path.exists(sql_path): os.remove(sql_path)

            for df_chunk in chunk_gen:
                # Apply Transformations per chunk
                df_chunk = transforms.process_sheet(df_chunk, sheet, args, maps, final_outdir)
                
                if df_chunk.empty: continue
                
                # Write CSV (Append mode)
                if not args.dry_run:
                    mode = 'w' if first_chunk else 'a'
                    header = first_chunk
                    df_chunk.to_csv(out_path, mode=mode, header=header, index=False, na_rep=args.na, encoding=args.encoding)
                
                # Generate/Write SQL (Append mode)
                if args.sql or args.sql_insert:
                    sql_stmts = []
                    if first_chunk and args.sql:
                        sql_stmts.append(writers.generate_create_table_sql(df_chunk, base_name))
                    
                    if args.sql_insert:
                        sql_stmts.append(writers.generate_insert_sql(df_chunk, base_name))
                        
                    if not args.dry_run and sql_stmts:
                        with open(sql_path, "a", encoding=args.encoding) as f:
                            f.write("\n".join(sql_stmts) + "\n")

                total_rows += len(df_chunk)
                first_chunk = False

            return (True, f"Processed {sheet} (Chunked): {total_rows} rows", None, None)

        # --- PATH B: Standard In-Memory Processing ---
        else:
            header_idx = header_row - 1 if header_row >= 1 else 0
            usecols = parsers.resolve_usecols_for_sheet(sheet, maps['sheet_usecols'], args.usecols)
            
            # Try optimized engine first
            try:
                df = pd.read_excel(xlsx_path, sheet_name=sheet, usecols=usecols, header=header_idx, dtype=str, engine="calamine")
            except (ImportError, ValueError, TypeError) as e:
                logging.debug(f"Calamine engine failed for '{sheet}': {e}. Falling back to default engine.")
                df = pd.read_excel(xlsx_path, sheet_name=sheet, usecols=usecols, header=header_idx, dtype=str)

            # Transform
            df = transforms.process_sheet(df, sheet, args, maps, final_outdir)
            
            if df.empty and not args.merge_output:
                return (True, f"Sheet '{sheet}' resulted in empty dataframe.", None, None)

            if args.merge_output:
                if "SourceSheet" not in df.columns:
                    df["SourceSheet"] = sheet
                return (True, f"Processed {sheet} (for merge)", df, None)
            
            # Save Output
            base_name = maps['name_map'].get(sheet, sheet)
            base_name = utils.sanitize_filename(base_name)
            if args.prefix: base_name = f"{args.prefix}{base_name}"
            if args.suffix: base_name = f"{base_name}{args.suffix}"
            
            files_written = 0
            sql_stmt = None
            
            # Splitting logic
            if args.split_by and args.split_by in df.columns:
                split_col = args.split_by
                for group_val, group_df in df.groupby(split_col, dropna=False):
                    safe_group = utils.sanitize_filename(str(group_val)) if not pd.isna(group_val) else "Uncategorized"
                    out_base = f"{base_name}_{safe_group}"
                    out_path = os.path.join(final_outdir, f"{out_base}.csv")
                    
                    if not args.dry_run:
                        group_df.to_csv(out_path, index=False, na_rep=args.na, encoding=args.encoding)
                    files_written += 1
            else:
                out_path = os.path.join(final_outdir, f"{base_name}.csv")
                if not args.dry_run:
                    df.to_csv(out_path, index=False, na_rep=args.na, encoding=args.encoding)
                files_written += 1
                
                # SQL Generation
                sqls = []
                if args.sql:
                    sqls.append(writers.generate_create_table_sql(df, base_name))
                if args.sql_insert:
                    sqls.append(writers.generate_insert_sql(df, base_name))
                
                if sqls:
                    sql_stmt = "\n".join(sqls)

            return (True, f"Processed {sheet}: {files_written} file(s)", None, sql_stmt)

    except Exception as e:
        return (False, f"Sheet '{sheet}' failed: {e}", None, None)