# Assets Directory

This directory contains organized assets for the SKU Tools Suite application.

## Directory Structure

### `data/`
Contains data files used by the application:
- `brand_skus.xlsx` - Primary output from SKU extraction, input for HTML file organization
- `products_for_webpilot.xlsx` - Product data for web pilot functionality
- `master_sku_sanitization_map.txt` - Master mapping for SKU sanitization
- `skus_not_found.txt` - Log of SKUs that couldn't be matched to HTML files

### `config/`
Contains configuration files:
- `.env` - Environment variables and configuration settings

### `docs/`
Contains documentation files:
- `README.md` - Main project documentation

## Usage Notes

- All data files are referenced by the Python scripts using relative paths from the project root
- The `data/` directory structure is maintained to keep the project organized
- Configuration files in `config/` should not be committed to version control if they contain sensitive information
- Documentation files are centralized in `docs/` for easy access

## File Management

- Generated data files (like `brand_skus.xlsx` and `skus_not_found.txt`) will be automatically created/updated by the scripts
- Manual editing of data files is not recommended while scripts are running
- Backup important data files before making manual changes