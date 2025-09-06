# sai-to-excel

Convert `.sai` (Simply/Sage Accounting XML-like) files into clean Excel workbooks.

This repository contains a Python script that:
- Recursively finds `.sai` files in a given root directory.
- Parses each `.sai` file as XML and flattens tags into columns.
- Produces one `.xlsx` per `.sai` with a single sheet named `data`.
- Writes only the file content (XML tag names and values) — no extra metadata.

## Quick start

1. Clone the repo:
```bash
git clone https://github.com/HEPTA-111/sai-to-excel.git
cd sai-to-excel

Create and activate a venv (Windows PowerShell):

python -m venv .venv
.\.venv\Scripts\Activate
pip install -r requirements.txt
Run the parser (scan current folder and write to sai_parsed_xlsx):

python sai_to_excel_parse_only.py -r . -o ./sai_parsed_xlsx