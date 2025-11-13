import pandas as pd
import numpy as np
import sys

# Set encoding for Windows console
if sys.platform == "win32":
    sys.stdout.reconfigure(encoding='utf-8')

# Analyze the SLPD file structure in detail
slpd_file = r"C:/Users/Me/Q2_2025_testing/folder_selection_test/SL_Results_QS4_4000_Q125_27052025.xlsx"

print(f"DEBUG: Detailed SLPD file structure analysis: {slpd_file}")

try:
    # Read the Excel file
    xl_file = pd.ExcelFile(slpd_file)
    print(f"Available sheets: {xl_file.sheet_names}")
    
    # Analyze each sheet
    for sheet_name in xl_file.sheet_names:
        print(f"\n=== ANALYZING SHEET: {sheet_name} ===")
        
        # Try reading different ways
        for header_row in [0, 1, 2, 3, None]:
            print(f"\n--- Header row: {header_row} ---")
            try:
                if header_row is None:
                    df = pd.read_excel(slpd_file, sheet_name=sheet_name, header=None)
                else:
                    df = pd.read_excel(slpd_file, sheet_name=sheet_name, header=header_row)
                
                print(f"Shape: {df.shape}")
                print(f"Columns: {list(df.columns)}")
                
                # Show first few rows of data
                print("First 5 rows:")
                print(df.head().to_string())
                
                # Check if any column contains portfolio-like data
                for col in df.columns:
                    col_data = df[col].dropna().astype(str)
                    if len(col_data) > 0:
                        acc_count = col_data.str.contains('ACC_', na=False).sum()
                        act_count = col_data.str.contains('ACT_', na=False).sum()
                        if acc_count > 0 or act_count > 0:
                            print(f"PORTFOLIO DATA FOUND in column '{col}': ACC_={acc_count}, ACT_={act_count}")
                            print(f"Sample values: {list(col_data.head(10))}")
                
                # Check for amount-like data (numeric)
                numeric_cols = df.select_dtypes(include=[np.number]).columns
                if len(numeric_cols) > 0:
                    print(f"Numeric columns found: {list(numeric_cols)}")
                    for col in numeric_cols:
                        non_zero = (df[col] != 0).sum()
                        print(f"  {col}: {non_zero} non-zero values")
                
                # Check for text columns that might contain GL descriptions
                text_cols = df.select_dtypes(include=['object']).columns
                if len(text_cols) > 0:
                    print(f"Text columns: {list(text_cols)}")
                    for col in text_cols:
                        unique_vals = df[col].dropna().unique()
                        if len(unique_vals) > 0 and len(unique_vals) < 50:  # Show if reasonable number
                            print(f"  {col} unique values: {list(unique_vals[:10])}")
                
            except Exception as e:
                print(f"Error reading with header_row={header_row}: {e}")
                
        # Try to find data patterns in raw sheet
        print(f"\n--- RAW DATA ANALYSIS for {sheet_name} ---")
        try:
            raw_df = pd.read_excel(slpd_file, sheet_name=sheet_name, header=None)
            print(f"Raw shape: {raw_df.shape}")
            
            # Look for any cell containing portfolio patterns
            portfolio_found = False
            amount_found = False
            gl_found = False
            
            for row_idx in range(min(20, len(raw_df))):
                for col_idx in range(len(raw_df.columns)):
                    cell_val = str(raw_df.iloc[row_idx, col_idx])
                    
                    if 'ACC_' in cell_val or 'ACT_' in cell_val:
                        print(f"Portfolio pattern found at row {row_idx}, col {col_idx}: {cell_val}")
                        portfolio_found = True
                    
                    if 'Amount' in cell_val and 'Currency' in cell_val:
                        print(f"Amount pattern found at row {row_idx}, col {col_idx}: {cell_val}")
                        amount_found = True
                    
                    if any(gl in cell_val for gl in ['UPR', 'PAA', 'DAC', 'LRC', 'ARC']):
                        print(f"GL pattern found at row {row_idx}, col {col_idx}: {cell_val}")
                        gl_found = True
            
            if not any([portfolio_found, amount_found, gl_found]):
                print("NO EXPECTED PATTERNS FOUND - This may not be the right SLPD format")
                
        except Exception as e:
            print(f"Error in raw analysis: {e}")

except Exception as e:
    print(f"ERROR reading file: {e}")
    import traceback
    traceback.print_exc()
