# engine/ai_helper.py
import logging
import pandas as pd
import os

try:
    import google.generativeai as genai
except ImportError:
    genai = None

def get_workbook_context(xlsx_path: str) -> str:
    """Reads the first 50 rows of every sheet to build a context summary with robust type detection."""
    context = []
    try:
        xls = pd.ExcelFile(xlsx_path)
        for sheet in xls.sheet_names:
            try:
                # Read 50 rows to catch mixed types that might not appear in the top 3
                df = pd.read_excel(xls, sheet_name=sheet, nrows=50)
                
                sheet_summary = f"--- SHEET: '{sheet}' ---\n"
                if df.empty:
                    sheet_summary += "(Empty Sheet)\n"
                else:
                    # Report inferred types for each column
                    col_info = []
                    for col in df.columns:
                        dtype = df[col].dtype
                        sample = df[col].iloc[0] if len(df) > 0 else "None"
                        col_info.append(f"{col} (Type: {dtype}, Sample: {sample})")
                    
                    sheet_summary += f"Columns & Types:\n  " + "\n  ".join(col_info) + "\n"
            except Exception:
                sheet_summary = f"--- SHEET: '{sheet}' (Could not read data) ---\n"
            
            context.append(sheet_summary)
            
    except Exception as e:
        return f"Error reading workbook metadata: {e}"

    return "\n".join(context)

def get_valid_model_name():
    """Finds a supported Gemini model dynamically."""
    try:
        logging.info("Querying Google API for available models...")
        available_models = [m.name for m in genai.list_models() if 'generateContent' in m.supported_generation_methods]
        
        if not available_models: return None

        preferences = ['flash', 'pro', 'gemini-1.5', 'gemini-1.0']
        for pref in preferences:
            for model in available_models:
                if pref in model.lower():
                    return model
        return available_models[0]

    except Exception as e:
        logging.error(f"Failed to list models: {e}")
        return None

def suggest_command(xlsx_path: str, api_key: str, tool_help_text: str, requesting_sql: bool = False, requesting_insert: bool = False) -> str:
    if not genai: return "Error: 'google-generativeai' library not installed."
    if not api_key: return "Error: No API Key provided."

    genai.configure(api_key=api_key)
    
    model_name = get_valid_model_name()
    if not model_name: return "Error: Could not find any available Gemini models."

    logging.info(f"Inspecting '{os.path.basename(xlsx_path)}' (scanning top 50 rows for type safety)...")
    data_context = get_workbook_context(xlsx_path)
    
    # Custom instructions
    sql_logic = ""
    if requesting_sql: sql_logic += "- User requested SQL Schema (--SQL). INCLUDE THIS.\n"
    if requesting_insert: sql_logic += "- User requested SQL Inserts (--SQL-insert). INCLUDE THIS.\n"

    prompt = f"""
    You are an expert CLI operator for a Python Excel transformation tool.
    
    === THE TOOL'S CAPABILITIES ===
    {tool_help_text}
    
    === THE USER'S FILE: "{os.path.basename(xlsx_path)}" ===
    {data_context}
    
    === YOUR TASK ===
    Construct the optimal command line string to process this file.
    
    Rules:
    1. FILENAME: Use the exact filename "{os.path.basename(xlsx_path)}" in the command.
    2. FILTERING: Exclude metadata/instruction sheets (text-heavy, no clear headers) using --exclude-sheets.
    3. COERCION SYNTAX (CRITICAL):
       - If using --coerce-per-sheet, the syntax is "SheetName:ColumnA:int,ColumnB:float:2;SheetTwo:ColumnC:int"
       - If using --coerce (global), the syntax is "ColumnA:float:2;ColumnB:int"
       - Format: SheetName:ColumnName:Type[:Decimals] where Decimals is optional
       - Use colons ':' as separators (NOT equals '=').
       - Use ONLY 'int' or 'float' for types.
       - DATA TYPE SAFETY: Look at the "Type: ..." info in the context above.
         * If a column type is 'object' or 'str', DO NOT coerce it to 'int' or 'float', even if the name sounds numeric (like 'Customer' or 'ID'). It likely contains alphanumeric codes.
         * Only coerce if the sample and type strongly indicate a pure number.
    4. QUARANTINE: If you use --coerce or --coerce-per-sheet, you MUST include the --quarantine flag.
    5. NAMING: Always use --auto-root ./output.
    6. SQL: {sql_logic}. DO NOT INCLUDE --SQL or --SQL-INSERT UNLESS THE USER SPECIFICALLY ASKS FOR IT.
       
    RETURN ONLY THE COMMAND STRING.
    """
    
    try:
        logging.info(f"Sending request to {model_name}...")
        model = genai.GenerativeModel(model_name)
        response = model.generate_content(prompt)
        return response.text.strip()
    except Exception as e:
        return f"AI Error: {e}"