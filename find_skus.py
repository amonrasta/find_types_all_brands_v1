import json
import pandas as pd
from pathlib import Path
import os
import logging
from typing import Dict, List, Optional

# Set up logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

def validate_sku(sku: str) -> bool:
    """
    Validate if a SKU string is valid.
    
    Args:
        sku (str): SKU to validate
        
    Returns:
        bool: True if SKU is valid, False otherwise
    """
    if not isinstance(sku, str):
        return False
    # Remove whitespace
    sku = sku.strip()
    # Check if SKU is empty or just whitespace
    if not sku:
        return False
    # Add more validation rules if needed
    return True

def extract_skus_from_directory(directory_path: str = "./brands") -> Optional[pd.DataFrame]:
    """
    Extract SKUs from all JSON files in a directory and save to spreadsheet.
    Supports both Spanish ('modelo') and English ('model') JSON formats.
    
    Args:
        directory_path (str): Path to directory containing JSON files
        
    Returns:
        Optional[pd.DataFrame]: DataFrame with SKUs by brand, or None if no valid data
    """
    
    # Dictionary to store brand -> SKUs mapping
    brand_skus: Dict[str, List[str]] = {}
    
    # Get all JSON files in the directory
    json_files = list(Path(directory_path).glob("*.json"))
    
    if not json_files:
        logging.warning(f"No JSON files found in {directory_path}")
        return None
    
    logging.info(f"Processing {len(json_files)} JSON files...")
    
    # Process each JSON file
    for json_file in json_files:
        # Use filename (without extension) as brand name
        brand_name = json_file.stem
        
        try:
            with open(json_file, 'r', encoding='utf-8') as f:
                data = json.load(f)
            
            # Determine the list of products
            product_list = []
            if isinstance(data, dict) and 'products' in data:
                product_list = data.get('products', [])
            elif isinstance(data, list):
                product_list = data

            # Extract SKUs (modelo/model field) from each product
            skus = []
            invalid_skus = []
            for product in product_list:
                # Try Spanish field first, then English
                sku = product.get('modelo') or product.get('model')
                
                if sku and validate_sku(str(sku)):
                    skus.append(str(sku))
                elif sku:  # SKU exists but didn't pass validation
                    invalid_skus.append(str(sku))
            
            if invalid_skus:
                logging.warning(f"{brand_name}: Found {len(invalid_skus)} invalid SKUs")
                
            if skus:
                brand_skus[brand_name] = skus
                logging.info(f"  {brand_name}: {len(skus)} valid SKUs found")
            else:
                logging.warning(f"  {brand_name}: No valid SKUs found")
            
        except json.JSONDecodeError as e:
            logging.error(f"  Error decoding {json_file}: {e}")
        except Exception as e:
            logging.error(f"  Error processing {json_file}: {e}")
    
    if not brand_skus:
        logging.error("No SKUs extracted from any files")
        return None
    
    # Create DataFrame with brands as columns
    # Find the maximum number of SKUs to determine row count
    max_skus = max(len(skus) for skus in brand_skus.values())
    
    # Pad shorter lists with empty strings
    padded_data = {}
    for brand, skus in brand_skus.items():
        padded_skus = skus + [''] * (max_skus - len(skus))
        padded_data[brand] = padded_skus
    
    # Create DataFrame
    df = pd.DataFrame(padded_data)
    
    # Save to Excel file
    output_file = "assets/data/brand_skus.xlsx"
    df.to_excel(output_file, index=False)
    
    logging.info(f"\nResults saved to {output_file}")
    logging.info(f"Total brands: {len(brand_skus)}")
    logging.info(f"Total unique SKUs: {sum(len(set(skus)) for skus in brand_skus.values())}")
    
    return df

if __name__ == "__main__":
    # Run the extraction
    df = extract_skus_from_directory()
    
    # Display summary
    if df is not None:
        print("\nSummary:")
        for brand in df.columns:
            non_empty_count = (df[brand] != '').sum()
            print(f"  {brand}: {non_empty_count} SKUs")