# SKU Tools Suite

A collection of Python scripts and a GUI for managing, cleaning, and organizing SKU-related HTML and JSON files. This suite is designed to help you extract SKUs, find associated HTML files, and clean up filenames in bulk.

---

## Features
- **Extract SKUs from JSON**: Parse all JSON files in a directory and save SKUs to an Excel file.
- **Find Associated HTML Files**: Copy HTML files matching SKUs from an Excel file into brand folders.
- **Clean 'transformed_' Prefix**: Remove the 'transformed_' prefix from HTML filenames, with optional output directory.
- **Clean / Remove '_description'**: Remove '_description' and special characters from HTML filenames, with optional output directory.
- **Modern GUI**: All features are accessible via a user-friendly Tkinter GUI.

---

## Requirements
- Python 3.8+
- Packages: `pandas`, `openpyxl` (for Excel), `tkinter` (standard with Python), `shutil`, `re`

Install requirements (if needed):
```bash
pip install pandas openpyxl
```

---

## Usage

### 1. **GUI Application**
Run the GUI for all features:
```bash
python gui_app.py
```

#### GUI Tabs:
- **Extract SKUs from JSON**: Select a directory with brand JSON files. Outputs an Excel file (`brand_skus.xlsx`).
- **Find Associated HTML Files**: Select the Excel file, search directory, and output directory. Copies matching HTML files into brand folders.
- **Clean 'transformed_' Prefix**: Select input and (optionally) output directory. Removes 'transformed_' from HTML filenames.
- **Clean / Remove '_description'**: Select input and (optionally) output directory. Removes '_description' and special characters from HTML filenames.

### 2. **Command Line Scripts**

#### Extract SKUs from JSON
```python
from find_skus import extract_skus_from_directory
extract_skus_from_directory(directory_path="./brands")
```

#### Organize SKU HTML Files
```python
from search_for_files import organize_sku_files
organize_sku_files(xlsx_file="brand_skus.xlsx", search_base_dir="search_files", output_base_dir="organized_brands")
```

#### Remove 'transformed_' Prefix
```python
from remove_transformed_filename import remove_transformed_prefix
remove_transformed_prefix(input_dir="body_en", output_dir=None)  # Set output_dir to copy instead of rename
```

#### Clean & Remove '_description'
```python
from remove_special_chars_description import clean_and_remove_description
clean_and_remove_description(input_dir="body_content_es", output_dir=None)  # Set output_dir to copy instead of rename
```

---

## Script Deep Dive

### `search_for_files.py` - Organizing HTML Files

This script is the core of the file organization process. Its main purpose is to find and sort HTML files into folders based on their brand and SKU.

**Key Functionality:**

1.  **Input Source**: It reads the `brand_skus.xlsx` file to get a mapping of brands to their corresponding SKUs.
2.  **Search Scope**: It recursively searches the `search_files` directory (and all its subdirectories, no matter how deep) to locate all available HTML files.
3.  **Output Structure**: It creates an `organized_brands` directory. Inside, it generates a separate folder for each brand listed in the Excel file.
4.  **File Matching**: It matches the SKUs from the spreadsheet to the names of the HTML files it found.
5.  **Duplicate Handling**: The script is built to handle situations where a single SKU might correspond to multiple HTML files gracefully.
    *   If **one file** is found for a SKU, it's copied with the original SKU as its name (e.g., `SKU123.html`).
    *   If **multiple files** are found, they are all copied and renamed with a numerical suffix to avoid conflicts (e.g., `SKU123_1.html`, `SKU123_2.html`, etc.).

This ensures that all relevant files are organized by brand without any data being overwritten or lost.

---

## File/Folder Structure
- `find_skus.py`: Extracts SKUs from JSON files to Excel.
- `search_for_files.py`: Finds and copies HTML files matching SKUs.
- `remove_transformed_filename.py`: Removes 'transformed_' prefix from HTML files.
- `remove_special_chars_description.py`: Cleans filenames and removes '_description'.
- `gui_app.py`: Tkinter GUI for all features.
- `brand_skus.xlsx`: Output from SKU extraction, input for HTML file search.

---

## Notes
- All scripts can be used as modules or via the GUI.
- Always back up your data before running bulk renaming/cleaning operations.
- The GUI is the recommended way for most users.

---

## License
MIT License 