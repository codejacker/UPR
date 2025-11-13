import pandas as pd
import numpy as np
import sys

# Set encoding for Windows console
if sys.platform == "win32":
    sys.stdout.reconfigure(encoding='utf-8')

# Analyze the SLPD file directly
slpd_file = r"C:/Users/Me/Q2_2025_testing/folder_selection_test/SL_Results_QS4_4000_Q125_27052025.xlsx"

print(f"DEBUG: Analyzing SLPD file: {slpd_file}")

try:
    # Read the Excel file
    xl_file = pd.ExcelFile(slpd_file)
    print(f"Available sheets: {xl_file.sheet_names}")
    
    # Find SLPD sheet
    if 'SLPD' in xl_file.sheet_names:
        sheet_name = 'SLPD'
    else:
        sheet_name = next((s for s in xl_file.sheet_names if 'SLPD' in s.upper()), xl_file.sheet_names[0])
    
    print(f"Using sheet: {sheet_name}")
    
    # Try different header rows to find the data
    for header_row in [0, 1, 2]:
        print(f"\n--- Trying header_row={header_row} ---")
        try:
            df = pd.read_excel(slpd_file, sheet_name=sheet_name, header=header_row)
            df.columns = [str(col).strip() for col in df.columns]
            
            print(f"Shape: {df.shape}")
            print(f"Columns: {list(df.columns)}")
            
            # Look for required columns
            amount_col = None
            portfolio_col = None
            cost_element_col = None
            gl_description_col = None
            
            for col in df.columns:
                col_str = str(col).lower()
                if "amount in functional currency" in col_str:
                    amount_col = col
                elif "contract/portfolio" in col_str or "contract portfolio" in col_str:
                    portfolio_col = col
                elif col_str == "cost or revenue element":
                    cost_element_col = col
                elif "description g/l account" in col_str:
                    gl_description_col = col
            
            print(f"Found columns:")
            print(f"  Amount: {amount_col}")
            print(f"  Portfolio: {portfolio_col}")
            print(f"  Cost Element: {cost_element_col}")
            print(f"  GL Description: {gl_description_col}")
            
            if all([amount_col, portfolio_col, cost_element_col, gl_description_col]):
                print(f"SUCCESS: All required columns found!")
                
                # Clean the data
                clean_df = df[[portfolio_col, cost_element_col, amount_col, gl_description_col]].dropna()
                clean_df.columns = ['Portfolio', 'cost or revenue element', 'Amount', 'GL_Description']
                
                print(f"After dropna: {len(clean_df)} rows")
                
                if len(clean_df) > 0:
                    # Portfolio analysis
                    acc_count = clean_df['Portfolio'].str.startswith('ACC_', na=False).sum()
                    act_count = clean_df['Portfolio'].str.startswith('ACT_', na=False).sum()
                    other_count = len(clean_df) - acc_count - act_count
                    
                    print(f"Portfolio distribution:")
                    print(f"  ACC_ portfolios: {acc_count}")
                    print(f"  ACT_ portfolios: {act_count}")
                    print(f"  Other portfolios: {other_count}")
                    
                    # Show sample portfolios
                    unique_portfolios = clean_df['Portfolio'].unique()[:10]
                    print(f"  Sample portfolios: {list(unique_portfolios)}")
                    
                    # GL Description analysis
                    allowed_gl_descriptions = [
                        "LRC UPR - PAA",
                        "ARC UPR RE PAA", 
                        "LRC DAC - PAA",
                        "ARC DAC commissions RE PAA"
                    ]
                    
                    gl_counts = clean_df['GL_Description'].value_counts()
                    print(f"GL Description analysis:")
                    print(f"  Total unique GL descriptions: {len(gl_counts)}")
                    print(f"  Top GL descriptions:")
                    for gl_desc, count in gl_counts.head(10).items():
                        in_allowed = "YES" if gl_desc in allowed_gl_descriptions else "NO"
                        print(f"    {in_allowed} {gl_desc}: {count}")
                    
                    # Check how many rows would survive GL filtering
                    gl_filtered = clean_df[clean_df['GL_Description'].isin(allowed_gl_descriptions)]
                    print(f"After GL filtering: {len(gl_filtered)} rows (from {len(clean_df)})")
                    
                    if len(gl_filtered) > 0:
                        # CRE analysis
                        required_cres = ['Z1010', 'Z1050', 'Z1060', 'Z3100', 'Z5000', 'ZR101', 'ZR109']
                        
                        cre_counts = gl_filtered['cost or revenue element'].value_counts()
                        print(f"CRE analysis (after GL filtering):")
                        print(f"  Total unique CREs: {len(cre_counts)}")
                        print(f"  CREs found:")
                        for cre, count in cre_counts.head(15).items():
                            in_required = "YES" if str(cre).upper() in [r.upper() for r in required_cres] else "NO"
                            print(f"    {in_required} {cre}: {count}")
                        
                        # Check CRE filtering
                        cre_filtered = gl_filtered[gl_filtered['cost or revenue element'].str.upper().isin([r.upper() for r in required_cres])]
                        print(f"After CRE filtering: {len(cre_filtered)} rows (from {len(gl_filtered)})")
                        
                        if len(cre_filtered) > 0:
                            print(f"SUCCESS: Data would survive all filtering steps!")
                            # Show final distribution
                            final_acc_count = cre_filtered['Portfolio'].str.startswith('ACC_', na=False).sum()
                            print(f"  Final ACC_ portfolios: {final_acc_count}")
                        else:
                            print(f"PROBLEM: No data survives CRE filtering")
                    else:
                        print(f"PROBLEM: No data survives GL filtering")
                
                break  # Found the right header row
            else:
                print(f"PROBLEM: Missing required columns")
                
        except Exception as e:
            print(f"ERROR with header_row={header_row}: {e}")
    
except Exception as e:
    print(f"ERROR reading file: {e}")
    import traceback
    traceback.print_exc()
