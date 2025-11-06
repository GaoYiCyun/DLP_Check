# Regex Rule Scanner

Batch scan filenames and file contents with configurable regular expressions and export detailed results to Excel. Designed for portfolio-friendly use on GitHub with a documented CLI entry point and reproducible environment setup.

## Features
- Loads validation rules from an Excel sheet (`規則名稱`, `regex`, optional `分類`).
- Recursively scans target folders with configurable file extensions.
- Reads text from `.txt`, `.pdf`, `.docx`, `.xlsx`, `.xls`, and `.csv`.
- Exports four structured sheets (`Rules`, `FileName_Checks`, `Content_All`, `Matches`) to an Excel report.
- Command-line interface with configurable paths and logging levels.

## Quick Start
1. Create a virtual environment (recommended) and install dependencies:
   ```bash
   python -m venv .venv
   source .venv/bin/activate
   pip install -r requirements.txt
   ```
2. Prepare the rules Excel file with at least the following columns:

   | Column      | Description                                     |
   |-------------|-------------------------------------------------|
   | `規則名稱`    | Display name for the rule                        |
   | `regex`     | Regular expression pattern (Python syntax)      |
   | `分類` (opt) | Optional category tag for grouping rules        |

3. Duplicate `config.sample.json`, rename it (for example `config.json`), and edit the paths to match your environment.

4. Run the scanner:
   ```bash
   python regex.py
   ```
   The script automatically looks for `config.json` in the same folder (or you can pass `--config <path>`). Override any value from the config file via CLI flags, e.g. `python regex.py --log-level DEBUG`.

## Command-Line Options
```
usage: regex.py [-h] [--config CONFIG] [--rules RULES] [--target TARGET] [--output OUTPUT]
                [--extensions EXT [EXT ...]] [--log-level {CRITICAL,ERROR,WARNING,INFO,DEBUG}]
```

- `--config`: Path to a JSON configuration file (see `config.sample.json`).
- `--rules`: Excel file containing the regex rules (overrides config).
- `--target`: Directory to scan recursively (overrides config).
- `--output`: Destination Excel file for the generated report (overrides config).
- `--extensions`: Optional list of file extensions to include; overrides config or defaults to `.txt .pdf .docx .xlsx .xls .csv`.
- `--log-level`: Logging verbosity (`INFO` if not provided elsewhere).

## Excel Output
- `Rules`: Each rule with compile status and error messages (if the regex fails to parse).
- `FileName_Checks`: One row per file summarising filename matches.
- `Content_All`: One row per content record (line, paragraph, cell) with matched rules.
- `Matches`: One row per individual match event for detailed auditing.

## Development Notes
- Python 3.9+ recommended.
- The reader functions rely on `pdfplumber` for PDFs, `python-docx` for Word documents, and `openpyxl` for Excel exports.
- Extend `DEFAULT_ALLOWED_EXTENSIONS` in `regex.py` if you need to support additional formats.
# DLP_Check
