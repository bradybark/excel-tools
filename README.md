# Excel Tools

A powerful, modular Python command-line utility for converting multi-sheet Excel workbooks (`.xlsx`) to CSV files. The tool supports complex data transformations including column filtering, renaming, data type coercion, row filtering, conditional column generation, and SQL schema generation.

## Features

* **Parallel Processing:** Processes multiple sheets concurrently using `ProcessPoolExecutor` for high performance on large workbooks.
* **Modular Engine:** Cleanly separated logic for parsing, transformation, and writing (`engine/` package).
* **Quarantine Mode:** Safely segregate rows that fail data validation into separate error files instead of dropping them (`--quarantine`).
* **Aggregation:** Summarize data on the fly (e.g., "Sum of Sales by Region") using `--summarize`.
* **SQL Generation:** Automatically generate `CREATE TABLE` and `INSERT` SQL statements matching your output CSV structure (`--SQL`, `--SQL-insert`).
* **Audit Logging:** Automatically saves a `run.log` in every output directory for traceability.
* **Merge Mode:** Combine all processed sheets into a single "stacked" CSV file (`--merge-output`).
* **Dynamic Control:** Select, rename, reorder, and filter columns globally or per sheet.
* **Conditional Logic:** Create new columns based on expression rules (e.g., `Amount > 100`).

---

## Installation

### Prerequisites

You need **Python 3.8+** installed. This tool relies on the following packages:

```bash
pip install pandas openpyxl pyyaml python-calamine tqdm
```

* *`python-calamine`: Recommended for faster Excel reading.*

---

## Usage

Execute the script from your terminal, providing the input file and the mandatory `--auto-root` directory.

```bash
python3 main.py <path_to_input.xlsx> --auto-root <output_directory> [OPTIONS]
```

### Example: Configuration File
For complex jobs, use a YAML config file instead of a long command string.

**config.yaml:**
```yaml
auto_root: "./exports"
header_row: 2
coerce: "Price:float:2"
rename: "OldName->NewName"
split_by: "Status"
filter: "Price > 0"
```

**Command:**
```bash
python3 main.py data.xlsx --config config.yaml
```

### Example: Merge & SQL
Process all sheets, merge them into one master file, and generate SQL INSERT statements.

```bash
python3 main.py sales.xlsx --auto-root . --merge-output --SQL --SQL-insert
```

---

## Complete Command Reference

| Category | Argument | Description | Example |
| :--- | :--- | :--- | :--- |
| **Input / Config** | `xlsx` | **(Positional)** Path to input Excel file. | `data.xlsx` |
| | `--config` | Path to YAML config file. | `-c job.yaml` |
| **Output Locations** | `--auto-root` | **(Required)** Base directory for output. | `--auto-root ./output` |
| | `--auto-name` | Sub-folder name for this project. | `--auto-name sales_data` |
| | `--auto-date-format` | Date format for folders (`MDDYY`, `MMDDYY`, `YYYYMMDD`). | `--auto-date-format YYYYMMDD` |
| | `--auto-run-prefix` | Prefix for the sequential run directories. | `--auto-run-prefix Run_` |
| **Selection** | `--include-sheets` | Process **only** these sheets. | `Sales;Regions` |
| | `--exclude-sheets` | **Skip** these sheets. | `Meta;Config` |
| | `--list-sheets` | Print list of sheet names and exit. | (flag) |
| **Row/Col Control** | `--filter` | Filter rows via pandas query string. | `"Qty > 0"` |
| | `--header-row` | 1-based row number for the header (Global). | `--header-row 3` |
| | `--header-row-sheet` | Header row per sheet. | `"Sheet1:2; Sheet2:5"` |
| | `--usecols` | Keep specific columns (Global). | `"ID,Name,Price"` |
| | `--sheet-usecols` | Keep specific columns per sheet. | `"Sheet1:A,B; Sheet2:X,Y"` |
| | `--reorder-per-sheet`| Explicitly reorder columns for output. | `"Sheet1:ID,Date,Amt"` |
| **Transformation** | `--rename` | Renames columns globally (`Old->New`). | `ID->Ref` |
| | `--rename-per-sheet` | Renames columns per sheet. | `"Sheet1:Old:New"` |
| | `--coerce` | Converts data types globally (`Col:type`). | `Price:float:2` |
| | `--coerce-per-sheet` | Converts types per sheet. | `"Sheet1:ColA:int"` |
| | `--update-values` | Inject constant values into columns. | `Sheet1:Status:Active` |
| | `--generate-column` | Create new columns with static values. | `"Sheet1:Source:Web"` |
| | `--summarize` | Aggregation syntax (`Group:Target:Op`). | `Region:Sales:sum` |
| **Splitting & Merging**| `--split-by` | Split output into multiple files by column. | `--split-by Region` |
| | `--merge-output` | Merge all sheets into one CSV. | (flag) |
| | `--merge-filename` | Filename to use when merging (default: Merged_Output). | `--merge-filename AllData` |
| **SQL Generation** | `--SQL` | Generate `CREATE TABLE` statements. | (flag) |
| | `--SQL-insert` | Generate `INSERT INTO` statements. | (flag) |
| **Output Format** | `--encoding` | CSV file encoding (Default: `utf-8`). | `--encoding latin-1` |
| | `--na` | String to replace missing values (e.g. NULL). | `--na "N/A"` |
| | `--name-map` | Rename sheets in the output filename. | `"Sheet1:SalesData"` |
| | `--prefix` / `--suffix`| Add prefix/suffix to output filenames. | `--suffix _FINAL` |
| **Safety & Perf.** | `--quarantine` | Save failed coercion rows to error file. | (flag) |
| | `--chunk-size` | Process in row chunks (low memory). | `--chunk-size 5000` |
| | `--suppress-missing-coerce`| Don't warn if a coercion column is missing. | (flag) |
| | `--suppress-missing-rename`| Don't warn if a rename column is missing. | (flag) |
| **Utilities** | `--dry-run` | Simulate process without writing files. | (flag) |
| | `--debug` | Enable verbose debug logging. | (flag) |
| | `--dump-df` | Dump DataFrame info to console (debug). | (flag) |
| | `--open-folder` | Open output directory after completion. | (flag) |

---

## Optional: AI-Powered Suggestions

The tool optionally supports AI-powered command suggestions using Google Gemini. This feature analyzes your workbook structure and data types to generate CLI commands automatically.

**Additional dependencies:**
```bash
pip install google-generativeai python-dotenv
```

**Setup:**
1. Get an API key from [Google AI Studio](https://aistudio.google.com/)
2. Create a `.env` file in the project root with `GEMINI_API_KEY=your_api_key_here`

**Usage:**
```bash
python3 main.py data.xlsx --suggest
```

Add `--auto-run` to execute the suggestion immediately. Use `--api-key` to provide the key directly.
