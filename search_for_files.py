import pandas as pd
import os
import shutil
from pathlib import Path
import re


def generate_sku_variants(sku, brand):
    """
    Generate all possible filename variants for a given SKU.

    Args:
        sku (str): The original SKU
        brand (str): The brand name (for Garmin special handling)

    Returns:
        list: All possible filename variants
    """
    if not sku or sku.strip() == "":
        return []

    variants = []

    # Remove slashes if present
    sku_clean = sku.replace("/", "")

    # Original SKU
    variants.append(sku_clean)

    # Version without hyphens
    no_hyphens = sku_clean.replace("-", "")
    variants.append(no_hyphens)

    # Special handling for Garmin products
    if brand.lower() == "garmin":
        # Handle leading zero removal patterns
        # Pattern: 010-01864-00 -> 10-01864-00
        if sku_clean.startswith("010-"):
            variant_no_leading_zero = sku_clean[1:]  # Remove first character
            variants.append(variant_no_leading_zero)
            variants.append(variant_no_leading_zero.replace("-", ""))

        # Pattern: 0100186400 -> 100186400 (already no hyphens)
        if no_hyphens.startswith("010") and len(no_hyphens) >= 10:
            variant_no_leading_zero = no_hyphens[1:]
            variants.append(variant_no_leading_zero)

    # Remove duplicates while preserving order
    seen = set()
    unique_variants = []
    for variant in variants:
        if variant not in seen:
            seen.add(variant)
            unique_variants.append(variant)

    return unique_variants


def find_html_files_in_search_dirs(search_base_dir="search_files"):
    """
    Create a mapping of all HTML files in search directories.

    Args:
        search_base_dir (str): Base directory containing search folders

    Returns:
        dict: Mapping of filename (without extension) to list of full file paths
    """
    html_files = {}

    if not os.path.exists(search_base_dir):
        print(f"Search directory '{search_base_dir}' not found!")
        return html_files

    search_path = Path(search_base_dir)

    # Find all HTML files in subdirectories
    for html_file in search_path.rglob("*.HTML"):
        filename_without_ext = html_file.stem
        if filename_without_ext not in html_files:
            html_files[filename_without_ext] = []
        html_files[filename_without_ext].append(html_file)

    total_files = sum(len(files) for files in html_files.values())
    print(
        f"Found {total_files} HTML files ({len(html_files)} unique names) in search directories"
    )
    return html_files


def organize_sku_files(
    xlsx_file="assets/data/brand_skus.xlsx",
    search_base_dir="C:/CODE/working_folder/matched_search_files",
    output_base_dir="C:/CODE/working_folder/matched_search_files_output",
):
    """
    Main function to organize SKU files by brand.

    Args:
        xlsx_file (str): Path to the Excel file with brand SKUs
        search_base_dir (str): Directory containing search folders with HTML files
        output_base_dir (str): Directory where brand folders will be created
    """

    # Read the Excel file
    try:
        df = pd.read_excel(xlsx_file)
        print(f"Loaded {len(df.columns)} brands from {xlsx_file}")
    except Exception as e:
        print(f"Error reading {xlsx_file}: {e}")
        return

    # Create output directory
    os.makedirs(output_base_dir, exist_ok=True)

    # Get all HTML files
    html_files = find_html_files_in_search_dirs(search_base_dir)
    if not html_files:
        print("No HTML files found in search directories!")
        return

    # Track statistics
    total_skus = 0
    found_files = 0  # Total files copied
    found_skus_count = 0  # SKUs that had at least one file found
    not_found_skus = []

    # Process each brand
    for brand in df.columns:
        print(f"\nProcessing brand: {brand}")

        # Create brand folder
        brand_folder = Path(output_base_dir) / brand
        brand_folder.mkdir(exist_ok=True)

        # Get SKUs for this brand (remove empty values)
        skus = df[brand].dropna().tolist()
        skus = [sku for sku in skus if str(sku).strip() != ""]

        brand_found_skus = 0
        brand_found_files = 0
        brand_not_found = []

        for sku in skus:
            total_skus += 1
            sku_str = str(sku).strip()

            # Generate all possible variants
            variants = generate_sku_variants(sku_str, brand)

            # Try to find matching HTML files for all variants
            files_found = []
            for variant in variants:
                if variant in html_files:
                    files_found.extend(html_files[variant])

            if files_found:
                # Copy all found files to brand folder
                for i, source_file in enumerate(files_found):
                    # Generate destination filename
                    if len(files_found) == 1:
                        # Single file - use original SKU name
                        dest_filename = f"{sku_str}.html"
                    else:
                        # Multiple files - add number suffix
                        dest_filename = f"{sku_str}_{i+1}.html"

                    dest_file = brand_folder / dest_filename

                    try:
                        shutil.copy2(source_file, dest_file)
                        found_files += 1
                        brand_found_files += 1
                    except Exception as e:
                        print(f"  ✗ Error copying {source_file.name}: {e}")

                found_skus_count += 1
                brand_found_skus += 1
                print(f"  ✓ Found and copied: {sku_str} -> {len(files_found)} file(s)")
            else:
                brand_not_found.append(sku_str)
                not_found_skus.append(f"{brand}: {sku_str}")

        print(
            f"  Brand summary: {brand_found_skus}/{len(skus)} SKUs found ({brand_found_files} files copied)"
        )

        if brand_not_found:
            print(
                f"  Not found in {brand}: {', '.join(brand_not_found[:5])}"
                + (
                    f" ... and {len(brand_not_found)-5} more"
                    if len(brand_not_found) > 5
                    else ""
                )
            )

    # Final summary
    print(f"\n{'='*50}")
    print(f"FINAL SUMMARY:")
    print(f"{'='*50}")
    print(f"Total SKUs processed: {total_skus}")
    print(f"SKUs found: {found_skus_count}")
    print(f"SKUs not found: {len(not_found_skus)}")
    print(
        f"Success rate: {found_skus_count/total_skus*100:.1f}%"
        if total_skus > 0
        else "No SKUs processed"
    )

    # Save not found SKUs to a file
    if not_found_skus:
        not_found_file = "assets/data/skus_not_found.txt"
        with open(not_found_file, "w", encoding="utf-8") as f:
            f.write("SKUs Not Found:\n")
            f.write("=" * 50 + "\n")
            for sku in not_found_skus:
                f.write(f"{sku}\n")

        print(f"\nDetailed list of not found SKUs saved to: {not_found_file}")

        # Show first few not found for immediate reference
        print(f"\nFirst 10 not found SKUs:")
        for sku in not_found_skus[:10]:
            print(f"  - {sku}")
        if len(not_found_skus) > 10:
            print(f"  ... and {len(not_found_skus)-10} more (see {not_found_file})")


if __name__ == "__main__":
    # Run the organization
    organize_sku_files()
