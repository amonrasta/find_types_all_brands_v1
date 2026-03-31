# SKU Tools Suite — find_types_all_brands

A Python toolkit for extracting product SKUs from JSON brand files, matching them to HTML search description files, and organizing the results by brand. Includes a Tkinter GUI for point-and-click operation.

## Overview

The workflow is two steps:

1. **Extract SKUs** from JSON brand files → produces `assets/data/brand_skus.xlsx`
2. **Find & copy HTML files** matching those SKUs → organizes them into per-brand output folders

## Files

| File | Description |
|------|-------------|
| `gui_app.py` | Tkinter GUI — run this for a visual interface |
| `find_skus.py` | Extracts SKUs from JSON files into an Excel spreadsheet |
| `search_for_files.py` | Matches SKUs to HTML files and copies them into brand folders |
| `requirements.txt` | Python dependencies |
| `assets/data/` | Input/output data files (Excel, SKU lists) |
| `assets/config/` | Configuration files |
| `assets/docs/` | Additional documentation |

## Requirements

- Python 3.8+
- Dependencies listed in `requirements.txt`

Install with:

```bash
pip install -r requirements.txt
```

## Usage

### GUI (recommended)

```bash
python gui_app.py
```

The GUI has four tabs:

| Tab | Function |
|-----|----------|
| **Extract SKUs from JSON** | Point to a folder of brand JSON files; outputs `assets/data/brand_skus.xlsx` |
| **Find Associated HTML Files** | Takes the Excel file + a search folder; copies matched HTML files into brand subfolders |
| **Clean 'transformed_' Prefix** | Renames HTML files by stripping the `transformed_` prefix |
| **Clean / Remove '_description'** | Strips `_description` and special characters from HTML filenames |

### CLI

**Step 1 — Extract SKUs:**

```bash
python find_skus.py
```

By default reads from `./brands/` and writes `assets/data/brand_skus.xlsx`.

**Step 2 — Find HTML files:**

```bash
python search_for_files.py
```

Edit the `organize_sku_files()` call at the bottom of the script to set your `xlsx_file`, `search_base_dir`, and `output_base_dir` paths.

## JSON Format

Brand JSON files should be either:

```json
{ "products": [ { "modelo": "SKU-123", ... }, ... ] }
```

or a flat list:

```json
[ { "model": "SKU-123", ... }, ... ]
```

Both `modelo` (Spanish) and `model` (English) field names are supported.

## Notes

- Garmin SKUs get special variant handling for leading-zero patterns (e.g. `010-01864-00` → `10-01864-00`)
- SKUs not matched to any HTML file are logged to `assets/data/skus_not_found.txt`
- HTML file search is case-insensitive for the `.HTML` extension
