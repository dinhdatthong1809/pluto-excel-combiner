#!/usr/bin/env python3
"""
Script to combine Excel files from TikTok Shop data folders.
Each Ad format folder will be processed separately to produce one combined Excel file.
"""

import os
import re
import pandas as pd
from pathlib import Path
from datetime import datetime
import openpyxl
from openpyxl.styles import numbers
import zipfile

def extract_brand_from_filename(filename):
    """Extract brand name from filename (e.g., 'ANS_Live...' -> 'ANS')"""
    match = re.match(r'^([A-Za-z]+)_', filename)
    if match:
        return match.group(1)
    return None

def extract_campaign_name_from_product_filename(filename):
    """Extract campaign name from Product GMV Max filename (part between first two underscores)"""
    # Example: ANS_Allproduct_Product data 2026-02-01... -> 'Allproduct'
    parts = filename.split('_')
    if len(parts) >= 2:
        return parts[1]
    return None

def extract_campaign_id_from_product_filename(filename):
    """Extract campaign ID from Product GMV Max filename (last part after 'Campaign')"""
    # Example: ANS_Allproduct_Product data 2026-02-01 - 2026-02-01 - Campaign 1833648694887506.xlsx -> '1833648694887506'
    match = re.search(r'Campaign\s+(\d+)', filename)
    if match:
        return match.group(1)
    return None

def extract_date_from_filename(filename):
    """Extract date from filename. Handles multiple formats."""
    # Pattern 1: (2026-02-28 - 2026-02-28) or 2026-02-28 - 2026-02-28
    pattern1 = r'(\d{4}-\d{2}-\d{2})\s*-\s*\d{4}-\d{2}-\d{2}'
    match = re.search(pattern1, filename)
    if match:
        return match.group(1)

    # Pattern 2: for creative files like "2026-01-01 00 ~ 2026-01-31 23"
    pattern2 = r'(\d{4}-\d{2}-\d{2})\s+\d{2}\s*~'
    match = re.search(pattern2, filename)
    if match:
        return match.group(1)

    return None

def extract_campaign_type_from_folder_name(folder_name):
    """Extract campaign type from folder name (e.g., 'TTS_2026_Live GMV Max' -> 'Live GMV Max')"""
    # Remove 'TTS_' and year pattern like '2026_'
    pattern = r'^TTS_\d{4}_(.+)$'
    match = re.match(pattern, folder_name)
    if match:
        return match.group(1)
    return folder_name

def normalize_column_names(df):
    """Normalize column names to handle minor differences"""
    column_mapping = {}

    for col in df.columns:
        col_lower = col.lower().strip()
        # Add mappings for common variations
        if 'campaign id' in col_lower or 'campaignid' in col_lower:
            column_mapping[col] = 'Campaign ID'
        elif 'campaign name' in col_lower or 'campaignname' in col_lower:
            column_mapping[col] = 'Campaign name'
        elif 'product name' in col_lower or 'productname' in col_lower:
            column_mapping[col] = 'Product name'
        elif 'product id' in col_lower or 'productid' in col_lower:
            column_mapping[col] = 'Product ID'
        elif 'orders (sku)' in col_lower or 'orders(sku)' in col_lower:
            column_mapping[col] = 'SKU orders'
        elif 'sku orders' in col_lower or 'skuorders' in col_lower:
            column_mapping[col] = 'SKU orders'
        # Add more mappings as needed

    if column_mapping:
        df = df.rename(columns=column_mapping)

    return df

def filter_columns_for_live_gmv_max(df):
    """Filter columns for Live GMV Max folders to keep only specified columns"""
    required_columns = [
        'Platform', 'Year', 'Month', 'Brand', 'Date',
        'Campaign name', 'Campaign ID', 'Product name', 'Product ID',
        'Cost', 'SKU orders', 'Gross revenue', 'LIVE views',
        'Viewer boost cost', 'Creative boost cost', 'Campaign Type'
    ]

    # Add missing columns with empty values
    for col in required_columns:
        if col not in df.columns:
            df[col] = None
            print(f"  Added empty column: {col}")

    # Keep only the required columns in the specified order
    columns_to_keep = [col for col in required_columns if col in df.columns]

    return df[required_columns]

def filter_columns_for_product_gmv_max(df):
    """Filter columns for Product GMV Max folders to keep only specified columns"""
    required_columns = [
        'Platform', 'Year', 'Month', 'Brand', 'Date',
        'Campaign name', 'Campaign ID', 'Product name', 'Product ID',
        'Cost', 'SKU orders', 'Gross revenue', 'LIVE views',
        'Viewer boost cost', 'Creative boost cost', 'Campaign Type'
    ]

    # Add missing columns with empty values (especially LIVE views, Viewer boost cost, Creative boost cost)
    for col in required_columns:
        if col not in df.columns:
            df[col] = None
            print(f"  Added empty column: {col}")

    # Keep only the required columns in the specified order
    return df[required_columns]

def process_ad_format_folder(ad_format_path, ad_format_name):
    """Process all Excel files in an Ad format folder and combine them"""
    print(f"\nProcessing Ad format folder: {ad_format_name}")

    # Check if folder should be skipped
    if ad_format_name.endswith('_Creative') or ad_format_name.endswith('_Live'):
        print(f"  ⊘ Skipping folder (ends with '_Creative' or '_Live')")
        return None

    all_data = []
    excel_files = []

    # Find all Excel files recursively
    for root, dirs, files in os.walk(ad_format_path):
        for file in files:
            if file.endswith(('.xlsx', '.xls')) and not file.startswith('~$'):
                excel_files.append(os.path.join(root, file))

    print(f"Found {len(excel_files)} Excel files")

    if not excel_files:
        print(f"No Excel files found in {ad_format_name}")
        return None

    # Extract campaign type from folder name
    campaign_type = extract_campaign_type_from_folder_name(ad_format_name)

    # Process each Excel file
    for file_path in excel_files:
        try:
            filename = os.path.basename(file_path)
            print(f"  Processing: {filename}")

            # Extract brand and date from filename
            brand = extract_brand_from_filename(filename)
            date_str = extract_date_from_filename(filename)

            if not brand:
                print(f"    Warning: Could not extract brand from {filename}")
                continue

            if not date_str:
                print(f"    Warning: Could not extract date from {filename}")
                continue

            # Read Excel file
            df = pd.read_excel(file_path)

            if df.empty:
                print(f"    Warning: Empty file {filename}")
                continue

            # Normalize column names
            df = normalize_column_names(df)

            # For Product GMV Max, extract Campaign name and Campaign ID from filename
            if ad_format_name.endswith('Product GMV Max'):
                campaign_name_from_file = extract_campaign_name_from_product_filename(filename)
                campaign_id_from_file = extract_campaign_id_from_product_filename(filename)

                # Override or add Campaign name and Campaign ID from filename
                if campaign_name_from_file:
                    df['Campaign name'] = campaign_name_from_file
                if campaign_id_from_file:
                    df['Campaign ID'] = campaign_id_from_file

            # Parse date
            try:
                date_obj = datetime.strptime(date_str, '%Y-%m-%d')
                year = date_obj.year
                month = date_obj.month
            except:
                print(f"    Warning: Could not parse date {date_str}")
                continue

            # Add new columns
            df.insert(0, 'Platform', 'TTS')
            df.insert(1, 'Year', year)
            df.insert(2, 'Month', month)
            df.insert(3, 'Brand', brand)
            df.insert(4, 'Date', date_obj)

            all_data.append(df)

        except Exception as e:
            print(f"    Error processing {filename}: {str(e)}")
            continue

    if not all_data:
        print(f"No data successfully processed for {ad_format_name}")
        return None

    print(f"Combining {len(all_data)} dataframes...")

    # Ensure all dataframes have the same columns structure
    # Get all unique columns across all dataframes
    all_columns = []
    for df in all_data:
        all_columns.extend(df.columns.tolist())

    # Remove duplicates while preserving order
    seen = set()
    unique_columns = []
    for col in all_columns:
        if col not in seen:
            unique_columns.append(col)
            seen.add(col)

    # Ensure all dataframes have the same columns and no duplicates within each df
    for i, df in enumerate(all_data):
        # Remove duplicate columns within this dataframe
        df = df.loc[:, ~df.columns.duplicated()]

        # Add missing columns
        for col in unique_columns:
            if col not in df.columns:
                df[col] = None

        # Reorder columns to match unique_columns
        all_data[i] = df[unique_columns]

    # Combine all dataframes
    combined_df = pd.concat(all_data, ignore_index=True, sort=False)

    # Ensure Campaign name comes before Campaign ID
    columns = combined_df.columns.tolist()
    campaign_id_idx = None
    campaign_name_idx = None

    for idx, col in enumerate(columns):
        if col == 'Campaign ID':
            campaign_id_idx = idx
        elif col == 'Campaign name':
            campaign_name_idx = idx

    if campaign_id_idx is not None and campaign_name_idx is not None:
        # Only swap if Campaign ID comes before Campaign name (incorrect order)
        if campaign_id_idx < campaign_name_idx:
            columns[campaign_id_idx], columns[campaign_name_idx] = columns[campaign_name_idx], columns[campaign_id_idx]
            combined_df = combined_df[columns]
            print("  Swapped Campaign ID and Campaign name columns (ID was before name)")
        else:
            print("  Campaign name already before Campaign ID (no swap needed)")

    # Add Campaign Type column at the end
    combined_df['Campaign Type'] = campaign_type

    # Convert all ID columns to string to preserve full text
    for col in combined_df.columns:
        if 'ID' in col or 'Id' in col:
            combined_df[col] = combined_df[col].astype(str)

    # Sort by Brand and Date
    combined_df = combined_df.sort_values(['Brand', 'Date'], ascending=[True, True])
    combined_df = combined_df.reset_index(drop=True)

    # Filter columns for Live GMV Max folders
    if ad_format_name.endswith('Live GMV Max'):
        print("  Applying column filter for Live GMV Max")
        combined_df = filter_columns_for_live_gmv_max(combined_df)

    # Filter columns for Product GMV Max folders
    if ad_format_name.endswith('Product GMV Max'):
        print("  Applying column filter for Product GMV Max")
        combined_df = filter_columns_for_product_gmv_max(combined_df)

    print(f"Combined dataframe has {len(combined_df)} rows and {len(combined_df.columns)} columns")

    return combined_df

def save_with_formatting(df, output_path):
    """Save dataframe to Excel with proper formatting"""
    print(f"Saving to: {output_path}")

    # Save to Excel
    df.to_excel(output_path, index=False, engine='openpyxl')

    # Open the workbook to apply formatting
    wb = openpyxl.load_workbook(output_path)
    ws = wb.active

    # Format Date column as Short Date
    date_col_idx = None
    for idx, col in enumerate(df.columns, start=1):
        if col == 'Date':
            date_col_idx = idx
            break

    if date_col_idx:
        for row in range(2, len(df) + 2):  # Skip header row
            cell = ws.cell(row=row, column=date_col_idx)
            cell.number_format = 'M/D/YYYY'  # Short date format

    # Format all ID columns as text to preserve full text
    id_col_indices = []
    for idx, col in enumerate(df.columns, start=1):
        if 'ID' in col or 'Id' in col:
            id_col_indices.append(idx)

    for col_idx in id_col_indices:
        for row in range(2, len(df) + 2):  # Skip header row
            cell = ws.cell(row=row, column=col_idx)
            cell.number_format = '@'  # Text format

    # Auto-fit column widths
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter

        for cell in column:
            try:
                if cell.value:
                    cell_length = len(str(cell.value))
                    if cell_length > max_length:
                        max_length = cell_length
            except:
                pass

        adjusted_width = min(max_length + 2, 50)  # Cap at 50 for very long values
        ws.column_dimensions[column_letter].width = adjusted_width

    wb.save(output_path)
    print(f"Successfully saved and formatted: {output_path}")

def main():
    """Main function to process all Ad format folders"""
    # Use current working directory instead of hardcoded path
    # This allows the executable to work from any location
    base_path = Path.cwd()

    print("="*60)
    print("TTS EXCEL COMBINER v1.0.0")
    print("="*60)
    print(f"\nWorking directory: {base_path}")
    print()

    # Find all Ad format folders (first level directories)
    ad_format_folders = [d for d in base_path.iterdir() if d.is_dir()]

    print(f"Found {len(ad_format_folders)} Ad format folders")

    combined_files = []
    gmv_max_dataframes = []  # Store dataframes for Live GMV Max and Product GMV Max

    for ad_format_folder in ad_format_folders:
        ad_format_name = ad_format_folder.name

        # Process the folder
        combined_df = process_ad_format_folder(ad_format_folder, ad_format_name)

        if combined_df is not None:
            # Save the combined file in the root folder
            output_filename = f"{ad_format_name}_Combined.xlsx"
            output_path = base_path / output_filename

            save_with_formatting(combined_df, output_path)
            combined_files.append(output_path)
            print(f"✓ Completed: {ad_format_name}")

            # Store dataframes for Live GMV Max and Product GMV Max to combine later
            if ad_format_name.endswith('Live GMV Max') or ad_format_name.endswith('Product GMV Max'):
                gmv_max_dataframes.append(combined_df.copy())
        else:
            print(f"✗ Skipped: {ad_format_name} (no data or filtered out)")

    print("\n" + "="*60)
    print("Processing complete!")
    print("="*60)

    # Combine Live GMV Max and Product GMV Max into one file (Requirement 18)
    if len(gmv_max_dataframes) >= 2:
        print("\nCombining Live GMV Max and Product GMV Max into one file...")

        # Combine all GMV Max dataframes
        all_gmv_max_df = pd.concat(gmv_max_dataframes, ignore_index=True, sort=False)

        # Sort by Campaign Type, Brand, and Date (all ascending)
        all_gmv_max_df = all_gmv_max_df.sort_values(
            ['Campaign Type', 'Brand', 'Date'],
            ascending=[True, True, True]
        )
        all_gmv_max_df = all_gmv_max_df.reset_index(drop=True)

        # Save the combined file with filters
        combined_output_filename = "TTS_2026_All_GMV_Max_Combined.xlsx"
        combined_output_path = base_path / combined_output_filename

        print(f"Saving combined GMV Max file: {combined_output_filename}")
        print(f"  Total rows: {len(all_gmv_max_df)}")

        # Save to Excel with filters on first row
        all_gmv_max_df.to_excel(combined_output_path, index=False, engine='openpyxl')

        # Apply formatting and filters
        wb = openpyxl.load_workbook(combined_output_path)
        ws = wb.active

        # Apply auto-filter to the first row
        ws.auto_filter.ref = ws.dimensions

        # Format Date column as Short Date
        date_col_idx = None
        for idx, col in enumerate(all_gmv_max_df.columns, start=1):
            if col == 'Date':
                date_col_idx = idx
                break

        if date_col_idx:
            for row in range(2, len(all_gmv_max_df) + 2):
                cell = ws.cell(row=row, column=date_col_idx)
                cell.number_format = 'M/D/YYYY'

        # Format all ID columns as text
        id_col_indices = []
        for idx, col in enumerate(all_gmv_max_df.columns, start=1):
            if 'ID' in col or 'Id' in col:
                id_col_indices.append(idx)

        for col_idx in id_col_indices:
            for row in range(2, len(all_gmv_max_df) + 2):
                cell = ws.cell(row=row, column=col_idx)
                cell.number_format = '@'

        # Auto-fit column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter

            for cell in column:
                try:
                    if cell.value:
                        cell_length = len(str(cell.value))
                        if cell_length > max_length:
                            max_length = cell_length
                except:
                    pass

            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width

        wb.save(combined_output_path)
        print(f"✓ Combined GMV Max file created with filters")

        # Add to combined files list for zip
        combined_files.append(combined_output_path)

    # Create zip file with all combined Excel files
    if combined_files:
        root_folder_name = base_path.name
        zip_filename = f"{root_folder_name}_Result.zip"
        zip_path = base_path / zip_filename

        print(f"\nCreating zip file: {zip_filename}")
        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for file_path in combined_files:
                zipf.write(file_path, file_path.name)
                print(f"  Added: {file_path.name}")

        zip_size = os.path.getsize(zip_path) / (1024 * 1024)  # Convert to MB
        print(f"\n✓ Zip file created: {zip_filename} ({zip_size:.1f} MB)")
    else:
        print("\n✗ No combined files to zip")

if __name__ == "__main__":
    main()
