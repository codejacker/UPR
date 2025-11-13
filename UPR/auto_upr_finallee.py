import pandas as pd
import numpy as np
import csv
from tkinter import Tk, filedialog
from optimized_slpd import process_slpd_sheet_multithreaded
from pathlib import Path


def detect_file_structure(file_path, max_rows=20):
    """
    Detect delimiter and header row for CSV/Excel files
    Returns: (delimiter, header_row, file_type)
    """
    file_path = str(file_path)
    file_type = ''
    if file_path.endswith(('.xlsx', '.xls')):
        # For Excel files, return default values
        file_type = 'excel'
    else:
        # For CSV files, check the first few lines to determine structure
        file_type = 'csv'
    
    # For CSV files, detect delimiter and header
    with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
        lines = [f.readline().strip() for _ in range(max_rows)]
    
    # Detect delimiter
    sample_text = '\n'.join(lines[:7])
    try:
        sniffer = csv.Sniffer()
        dialect = sniffer.sniff(sample_text, delimiters=';,')
        delimiter = dialect.delimiter
    except csv.Error:
        # Fallback: count occurrences of common delimiters
        delim_counts = {
            ';': sum(line.count(';') for line in lines[:3]),
            ',': sum(line.count(',') for line in lines[:3]),
            '\t': sum(line.count('\t') for line in lines[:3]),
            '|': sum(line.count('|') for line in lines[:3])
        }
        delimiter = max(delim_counts, key=delim_counts.get)
    
    # Detect header row (look for row with most consistent column count)
    header_row = 0
    best_col_count = 0
    
    for i, line in enumerate(lines):
        if line.strip():
            col_count = len(line.split(delimiter))
            if col_count > best_col_count:
                best_col_count = col_count
                header_row = i

    if file_type == 'excel':
        delimiter = None    
    return delimiter, header_row, file_type


def browse_file(title="Select a CSV file"):
    root = Tk()
    root.withdraw()
    root.lift()
    root.attributes('-topmost', True)
    root.focus_force()
    
    files = filedialog.askopenfilename(
        title=title, 
        filetypes=[("CSV files", "*.csv"), ("Excel files", "*.xlsx")]
    )
    
    root.attributes('-topmost', False)
    root.destroy()
    return files

def browse_multiple_files(title="Select files"):
    """Allow selection of multiple files"""
    root = Tk()
    root.withdraw()
    root.lift()
    root.attributes('-topmost', True)
    root.focus_force()
    
    files = filedialog.askopenfilenames(
        title=title, 
        filetypes=[("CSV files", "*.csv"), ("Excel files", "*.xlsx")]
    )
    
    root.attributes('-topmost', False)
    root.destroy()
    return files

def load_mapping_from_multiple_pa(pa_files):
    """Extract Portfolio to Accounting Portfolio mapping from multiple PA files"""
    portfolio_mappings = {}
    
    if isinstance(pa_files, str):
        pa_files = [pa_files]
    
    pa_column_names = [
        'Key_Date', 'Accounting_Portfolio', 'Portfolio', 'Source_System',
        'Result Data Area', 'Result Type', 'FPSL Result Category', 'Node Number',
        'Portfolio_Category', 'Contract_Category', 'Coverage_ID', 'Cov.Subp. Start',
        'Time_Of_Process', 'Portfolio_Assignment_Category', 'Portfolio_Assignment_Ratio'
    ]
    
    for pa_file in pa_files:
        print(f"Processing PA file: {pa_file}")
        delimiter, header_row, file_type = detect_file_structure(pa_file)
        print(f"Detected: delimiter='{delimiter}', header_row={header_row}, type={file_type}")
        
        if file_type == 'excel':
            df_pa = pd.read_excel(pa_file, sep=delimiter, header=header_row)
        else:
            df_pa = pd.read_csv(pa_file, sep=delimiter, header=header_row)
        
        if len(df_pa.columns) == len(pa_column_names):
            df_pa.columns = pa_column_names
            print(f"[OK] Columns renamed to standard PA format")
        else:
            print(f"Warning: PA file has {len(df_pa.columns)} columns, expected {len(pa_column_names)}")
            continue
        
        # Filter for Portfolio_Assignment_Category = 1000
        df_pa_filtered = df_pa[df_pa['Portfolio_Assignment_Category'] == 1000]
        print(f"✓ Filtered PA data: {len(df_pa)} → {len(df_pa_filtered)} rows (Portfolio_Assignment_Category = 1000)")
        
        if len(df_pa_filtered) == 0:
            print("⚠️  Warning: No rows found with Portfolio_Assignment_Category = 1000")
            continue
        
        # Extract Portfolio → Accounting Portfolio mapping
        mapping_df = df_pa_filtered[['Portfolio', 'Accounting_Portfolio']].dropna().drop_duplicates()
        file_portfolio_mapping = dict(zip(mapping_df['Portfolio'], mapping_df['Accounting_Portfolio']))
        portfolio_mappings.update(file_portfolio_mapping)
        print(f"✓ Extracted {len(file_portfolio_mapping)} Portfolio→AccountingPortfolio mappings")
    
    return portfolio_mappings


def process_eps_with_pa_mapping(eps_path, mapping, ref_date): # ADD ref_date parameter
    """Process EPS file with proper column renaming and mapping,
    applying new filtering logic based on ref_date and max_key_date per group."""
    print(f"Processing EPS file: {eps_path}")
    
    # Read EPS file with flexible separator detection
    delimiter, header_row, file_type = detect_file_structure(eps_path)
    print(f"Detected: delimiter='{delimiter}', header_row={header_row}, type={file_type}")
        
    if file_type == 'excel':
        eps_df = pd.read_excel(eps_path, header=header_row)
    else:
        eps_df = pd.read_csv(eps_path, sep=delimiter, header=header_row)

    # --- START NEW DEBUGGING ---
    try:
        z5000_initial_count = len(eps_df[eps_df['Cost or Revenue Element'] == 'Z5000'])
        print(f"🔍 Z5000 DEBUG: Found {z5000_initial_count} rows for Z5000 upon initial load.")
    except KeyError:
        print("🔍 Z5000 DEBUG: 'Cost or Revenue Element' column not found at initial load.")
    # --- END NEW DEBUGGING ---
    
    # Define standard EPS column names
    eps_column_names = [
        'Key Date', 'Node Number', 'Portfolio', 'Source System', 'Tranche Start Date',
        'Exposure Date', 'Deferral Rate', 'Result Data Area', 'Result Type',
        'Coverage ID', 'Cash Flow Category', 'Contract Category', 'Coverage Currency',
        'Cost or Revenue Element', 'Item ID', 'Primary Incurred Date',
        'Category of Exposure Period Split', 'Expected Payment currency', 'Change Reason',
        'Subcoverage Alignment Date', 'Accounting System', 'Loss Event Identifier',
        'Inforce/New Business', 'Insurance Inventory Group', 'Locked Until Date'
    ]
    

    # Rename columns if we have the expected structure
    if len(eps_df.columns) == len(eps_column_names):
        eps_df.columns = eps_column_names
        print(f"✓ EPS columns renamed to standard format")
    else:
        print(f"Warning: EPS file has {len(eps_df.columns)} columns, expected 25")
        # Try to find key columns by pattern matching
        for col in eps_df.columns:
            col_str = str(col).upper()
            if 'CONTID' in col_str or 'CONTRACT' in col_str:
                eps_df['Portfolio'] = eps_df[col]
            elif 'KEYDAT' in col_str or 'KEY_DATE' in col_str:
                eps_df['Key Date'] = eps_df[col]
            elif 'CFAMD' in col_str or 'DEFERRAL' in col_str:
                eps_df['Deferral Rate'] = eps_df[col]
            elif 'PAYCAT' in col_str or 'COST' in col_str or 'REVENUE' in col_str:
                eps_df['Cost or Revenue Element'] = eps_df[col]
            elif 'EXPDAT' in col_str or 'EXPOSURE_DATE' in col_str or 'CRCEXPDAT' in col_str:
                eps_df['Exposure Date'] = eps_df[col]
    
      # Check required columns (ensure 'exposure_date_value' is in the list)
    required_cols = ['Portfolio', 'Key Date', 'Deferral Rate', 'Cost or Revenue Element', 'Exposure Date']
    missing_cols = [col for col in required_cols if col not in eps_df.columns]
    
    if missing_cols:
        print(f"❌ Missing required columns: {missing_cols}")
        return pd.DataFrame(), pd.DataFrame() # Return two empty dataframes

    print("EPS columns after loading:", eps_df.columns.tolist())
    print("EPS rows after loading:", len(eps_df))

    #--- START NEW/MODIFIED LOGIC ---

    # 1. Filter by Change Reason 80007 (Existing and Correctly Placed)
    if 'Change Reason' in eps_df.columns:
        eps_df = eps_df[eps_df['Change Reason'] == 80007].copy()
        print(f"✓ Filtered by Change Reason 8007: {len(eps_df)} rows remaining")
    else:
        print("⚠️  Warning: Change Reason column not found, skipping filtering")
    # --- START NEW DEBUGGING ---
    try:
        z5000_after_cr_filter = len(eps_df[eps_df['Cost or Revenue Element'] == 'Z5000'])
        print(f"🔍 Z5000 DEBUG: {z5000_after_cr_filter} rows remain after 'Change Reason' filter.")
    except KeyError:
        print("🔍 Z5000 DEBUG: 'Cost or Revenue Element' column not found after CR filter.")
    # --- END NEW DEBUGGING ---

    print("EPS rows after filtering for Change Reason 8007:", len(eps_df))
#========================================================================================================================================
   #debugggg
    debug_portfolio = "ACT_2DP_5100101_2024_O1_BUSNSPROP" # Use a new name for clarity
    debug_cre = "Z3100"
    
    debug_rows_after_change_reason = eps_df[
        (eps_df['Portfolio'] == debug_portfolio) &
        (eps_df['Cost or Revenue Element'] == debug_cre)
    ]
    print(f"🔍 DEBUG 2: After Change Reason filter - {debug_portfolio} + {debug_cre}: {len(debug_rows_after_change_reason)} rows")

#========================================================================================================================================


    # Check required columns
    required_cols = ['Portfolio', 'Key Date', 'Deferral Rate', 'Cost or Revenue Element', 'Exposure Date']
    missing_cols = [col for col in required_cols if col not in eps_df.columns]

    if missing_cols:
        print(f"❌ Missing required columns: {missing_cols}")
        return pd.DataFrame(), pd.DataFrame() # Return two empty dataframes

    # Rename columns first for consistency
    eps_df = eps_df.rename(columns={
        'Key Date': 'key_date',
        'Cost or Revenue Element': 'cost or revenue element',
        'Deferral Rate': 'deferral_rate_value',
        'Exposure Date': 'exposure_date_value'
    })

    # FIX: Trim whitespace from cost or revenue element column to prevent filtering issues
    if 'cost or revenue element' in eps_df.columns:
        eps_df['cost or revenue element'] = eps_df['cost or revenue element'].str.strip()

    # Convert date columns
    for col in ['key_date', 'exposure_date_value']:
        if col in eps_df.columns:
            if eps_df[col].dtype in ['int64', 'int32']:
                eps_df[col] = pd.to_datetime(eps_df[col], format='%Y%m%d', errors='coerce')
            else:
                eps_df[col] = pd.to_datetime(eps_df[col], errors='coerce')
            
        else:
            eps_df[col] = pd.NaT

    # Drop rows with missing critical data (before filtering)
    initial_rows = len(eps_df)
    eps_df.dropna(subset=['Portfolio', 'key_date', 'cost or revenue element', 'exposure_date_value'], inplace=True)
    print(f"✓ Dropped {initial_rows - len(eps_df)} rows with missing critical data.")

    # --- START NEW DEBUGGING ---
    z5000_after_dropna = len(eps_df[eps_df['cost or revenue element'] == 'Z5000'])
    print(f"🔍 Z5000 DEBUG: {z5000_after_dropna} rows remain after dropping NA values.")
    # --- END NEW DEBUGGING ---
#========================================================================================================================================
   #debugggg
    debug_portfolio = "ACT_2DP_5100101_2024_O1_BUSNSPROP" # Use a new name for clarity
    debug_cre = "Z3100"
    
    debug_rows_after_change_reason = eps_df[
        (eps_df['Portfolio'] == debug_portfolio) &
        (eps_df['cost or revenue element'] == debug_cre)
    ]
    print(f"🔍 DEBUG 2: After Change Reason filter - {debug_portfolio} + {debug_cre}: {len(debug_rows_after_change_reason)} rows")

#========================================================================================================================================


    # ADD: CRE filtering for EPS (same as SLPD)
    required_cres = ['Z1010', 'Z1050', 'Z1060', 'Z3100', 'Z5000', 'ZR101', 'ZR109']
    before_cre_filter = len(eps_df)
    eps_df = eps_df[eps_df['cost or revenue element'].str.upper().isin([cre.upper() for cre in
    required_cres])].copy()
    print(f"✓ CRE filtering applied to EPS: {before_cre_filter} → {len(eps_df)} rows")
#========================================================================================================================================
#debugggg
    print(f"✓ Filtered to max key_date per Portfolio: {len(eps_df)} rows remaining")

    # DEBUG: Check if your specific portfolio survived max key_date filtering
    debug_rows_after_keydate = eps_df[
        (eps_df['Portfolio'] == debug_portfolio) &
        (eps_df['cost or revenue element'] == debug_cre)
    ]
    print(f"🔍 DEBUG: After max filter - {debug_portfolio} + {debug_cre}: {len(debug_rows_after_keydate)} rows")
    if not debug_rows_after_keydate.empty:
        print(f"🔍 DEBUG: Max key_date: {debug_rows_after_keydate['key_date'].max()}")



#======================================================================================================================================




    # 1. FIRST FILTER: Get max key_date per Portfolio (not accounting portfolio)
    print(f"\n🔄 Step 1: Filtering to max key_date per Portfolio...")
    if not eps_df.empty:
        # Find max key_date for each Portfolio
        max_key_dates_per_portfolio = eps_df.groupby(['Portfolio', 'cost or revenue element'])['key_date'].max().reset_index()
        max_key_dates_per_portfolio.rename(columns={'key_date': 'max_key_date_for_portfolio'}, inplace=True)

        #========================================================================================================================================
     # debugggg
        print(f"✓ Filtered to max key_date per Portfolio: {len(max_key_dates_per_portfolio)} rows remaining")
        debug_rows_max_key_dates = max_key_dates_per_portfolio[
            (max_key_dates_per_portfolio['Portfolio'] == debug_portfolio) &
            (max_key_dates_per_portfolio['cost or revenue element'] == debug_cre)
        ]
        print(f"🔍 DEBUG: befor join filter (max_key_dates_per_portfolio) - {debug_portfolio} + {debug_cre}: {len(debug_rows_max_key_dates)} rows")
        if not debug_rows_max_key_dates.empty:
            print(f"🔍 DEBUG: Max key_date: {debug_rows_max_key_dates['max_key_date_for_portfolio'].max()}")
 #========================================================================================================================================


        # Keep only rows with max key_date per portfolio
        eps_max_keydate_filtered = eps_df.merge(
            max_key_dates_per_portfolio,
            on=['Portfolio', 'cost or revenue element'],
            how='inner'
        )
      #========================================================================================================================================
     # debugggg
        print(f"✓ Filtered to max key_date per Portfolio (after merge): {len(eps_max_keydate_filtered)} rows remaining")
        debug_rows_after_merge = eps_max_keydate_filtered[
            (eps_max_keydate_filtered['Portfolio'] == debug_portfolio) &
            (eps_max_keydate_filtered['cost or revenue element'] == debug_cre)
        ]
        print(f"🔍 DEBUG: After merge - {debug_portfolio} + {debug_cre}: {len(debug_rows_after_merge)} rows")
        if not debug_rows_after_merge.empty:
            print(f"🔍 DEBUG: Max key_date in merged df: {debug_rows_after_merge['max_key_date_for_portfolio'].max()}")
 #========================================================================================================================================



        eps_max_keydate_filtered = eps_max_keydate_filtered[
            eps_max_keydate_filtered['key_date'] == eps_max_keydate_filtered['max_key_date_for_portfolio']
        ].copy()

              #========================================================================================================================================
    #debugggg
        print(f"✓ Filtered to max key_date per Portfolio: {len(eps_max_keydate_filtered)} rows remaining")

        # DEBUG: Check if your specific portfolio survived max key_date filtering
        debug_rows_after_keydate = eps_max_keydate_filtered[
            (eps_max_keydate_filtered['Portfolio'] == debug_portfolio) &
            (eps_max_keydate_filtered['cost or revenue element'] == debug_cre)
        ]
        print(f"🔍 DEBUG: After max filter - {debug_portfolio} + {debug_cre}: {len(debug_rows_after_keydate)} rows")
        if not debug_rows_after_keydate.empty:
            print(f"🔍 DEBUG: Max key_date: {debug_rows_after_keydate['key_date'].max()}")



 #======================================================================================================================================




        eps_max_keydate_filtered.drop(columns=['max_key_date_for_portfolio'], inplace=True)

        print(f"✓ Filtered to max key_date per Portfolio: {len(eps_max_keydate_filtered)} rows remaining")
    else:
        eps_max_keydate_filtered = eps_df.copy()
#========================================================================================================================================
#debugggg
    print(f"✓ Filtered to max key_date per Portfolio: {len(eps_max_keydate_filtered)} rows remaining")

    # DEBUG: Check if your specific portfolio survived max key_date filtering
    debug_rows_after_keydate = eps_max_keydate_filtered[
        (eps_max_keydate_filtered['Portfolio'] == debug_portfolio) &
        (eps_max_keydate_filtered['cost or revenue element'] == debug_cre)
    ]
    print(f"🔍 DEBUG: After max key_date filter - {debug_portfolio} + {debug_cre}: {len(debug_rows_after_keydate)} rows")
    if not debug_rows_after_keydate.empty:
        print(f"🔍 DEBUG: Max key_date: {debug_rows_after_keydate['key_date'].max()}")




#======================================================================================================================================




    # 2. SECOND FILTER: Filter by exposure_date >= ref_date
    print(f"🔄 Step 2: Filtering by exposure_date >= {ref_date.strftime('%Y-%m-%d')}...")
    eps_filtered_by_exposure_date = eps_max_keydate_filtered[eps_max_keydate_filtered['exposure_date_value'] >= ref_date].copy()
    print(f"✓ Filtered by exposure_date >= {ref_date.strftime('%Y-%m-%d')}: {len(eps_filtered_by_exposure_date)} rows remaining")

    # --- START NEW DEBUGGING ---
    z5000_after_exp_date = len(eps_filtered_by_exposure_date[eps_filtered_by_exposure_date['cost or revenue element'] == 'Z5000'])
    print(f"🔍 Z5000 DEBUG: {z5000_after_exp_date} rows remain after 'exposure_date' filter.")
    # --- END NEW DEBUGGING ---
#========================================================================================================================================
#debugggg
    print(f"✓ Filtered by exposure_date >= {ref_date.strftime('%Y-%m-%d')}: {len(eps_filtered_by_exposure_date)} rows remaining")

    # DEBUG: Check if your specific portfolio survived exposure date filtering
    debug_rows_after_exposure = eps_filtered_by_exposure_date[
        (eps_filtered_by_exposure_date['Portfolio'] == debug_portfolio) &
        (eps_filtered_by_exposure_date['cost or revenue element'] == debug_cre)
    ]
    print(f"🔍 DEBUG: After exposure date filter - {debug_portfolio} + {debug_cre}: {len(debug_rows_after_exposure)} rows")




#======================================================================================================================================



    # 3. NOW apply portfolio mapping (after all Portfolio-level filtering)
    print(f"🔄 Step 3: Applying portfolio mapping...")
    eps_filtered_by_exposure_date['accounting portfolio'] = eps_filtered_by_exposure_date['Portfolio'].map(mapping)

    # --- START NEW DEBUGGING ---
    z5000_after_mapping_before_drop = len(eps_filtered_by_exposure_date[eps_filtered_by_exposure_date['cost or revenue element'] == 'Z5000'])
    z5000_successfully_mapped = len(eps_filtered_by_exposure_date[
        (eps_filtered_by_exposure_date['cost or revenue element'] == 'Z5000') &
        (eps_filtered_by_exposure_date['accounting portfolio'].notna())
    ])
    print(f"🔍 Z5000 DEBUG: {z5000_successfully_mapped} of {z5000_after_mapping_before_drop} rows were successfully mapped to an accounting portfolio.")
    # --- END NEW DEBUGGING ---
#========================================================================================================================================
#debugggg
    #print(f"✓ Portfolio mapping applied: {before_mapping_filter} → {len(eps_filtered_by_exposure_date)} rows (dropped {before_mapping_filter - len(eps_filtered_by_exposure_date)} unmapped)")

    # DEBUG: Check mapping result
    expected_acc = "ACC_2DP_00051_2024_O1_BUSNS"
    debug_rows_after_mapping = eps_filtered_by_exposure_date[
        (eps_filtered_by_exposure_date['Portfolio'] == debug_portfolio) &
        (eps_filtered_by_exposure_date['cost or revenue element'] == debug_cre)
    ]
    print(f"🔍 DEBUG: After mapping - {debug_portfolio} + {debug_cre}: {len(debug_rows_after_mapping)} rows")
    if not debug_rows_after_mapping.empty:
        mapped_acc = debug_rows_after_mapping['accounting portfolio'].iloc[0]
        print(f"🔍 DEBUG: Mapped to: {mapped_acc} (expected: {expected_acc})")
        print(f"🔍 DEBUG: Mapping successful: {mapped_acc == expected_acc}")




#======================================================================================================================================



    # Store the portfolio-level EPS data for analysis functions (AFTER mapping)
    portfolio_level_eps = eps_filtered_by_exposure_date.copy()

    # Drop rows where mapping failed
    before_mapping_filter = len(eps_filtered_by_exposure_date)
    eps_filtered_by_exposure_date = eps_filtered_by_exposure_date[eps_filtered_by_exposure_date['accounting portfolio'].notna()].copy()
    print(f"✓ Portfolio mapping applied: {before_mapping_filter} → {len(eps_filtered_by_exposure_date)} rows (dropped {before_mapping_filter - len(eps_filtered_by_exposure_date)} unmapped)")

    # Update portfolio_level_eps to also exclude unmapped entries
    portfolio_level_eps = eps_filtered_by_exposure_date.copy()

    # Set this as our final filtered data
    eps_final_filtered = eps_filtered_by_exposure_date.copy()

      # 5. Two-step aggregation: First by ACC + CRE + KEY_DATE, then aggregate to ACC + CRE
    detailed_results = []
    aggregated_results = []

    if not eps_final_filtered.empty:
        # Step 5a: Group by ACC + CRE + KEY_DATE to calculate deferrals per key_date
        print(f"🔄 Step 5a: Calculating deferrals per key_date...")

        for (acc_portfolio, cost_element, key_date), group in eps_final_filtered.groupby(['accounting portfolio',
    'cost or revenue element', 'key_date']):
            # Calculate current and total deferral for this specific key_date
            current_deferral = group[group['exposure_date_value'] == ref_date]['deferral_rate_value'].sum()
            total_deferral = group[group['exposure_date_value'] >= ref_date]['deferral_rate_value'].sum()

            key_date_str = key_date.strftime('%Y-%m-%d') if pd.notna(key_date) else '0'
            sample_portfolio = group['Portfolio'].iloc[0] if not group.empty else None

            detailed_results.append({
                'accounting portfolio': acc_portfolio,
                'cost or revenue element': cost_element,
                'key_date': key_date_str,
                'current deferral rate': current_deferral,
                'total deferral rate': total_deferral,
                'Portfolio': sample_portfolio
            })

        # Convert to DataFrame for easier manipulation
        detailed_df = pd.DataFrame(detailed_results)
        print(f"✓ Detailed results: {len(detailed_df)} rows")

        # Step 5b: Aggregate to main result level (ACC + CRE only)
        print(f"🔄 Step 5b: Aggregating to main result level...")

        aggregated_results = []
        for (acc_portfolio, cost_element), group in detailed_df.groupby(['accounting portfolio', 'cost or revenue element']):
            # Find max key_date for this ACC + CRE group
            max_key_date = group['key_date'].max()

            # Sum current and total deferral across all key_dates
            total_current_deferral = group['current deferral rate'].sum()
            total_total_deferral = group['total deferral rate'].sum()

            # Calculate ratio - handle zero case
            if total_total_deferral == 0:
                ratio = 0  # If total is zero, ratio is always zero
            else:
                ratio = total_current_deferral / total_total_deferral

            # Get sample portfolio (from any row in the group)
            sample_portfolio = group['Portfolio'].iloc[0] if not group.empty else None

            aggregated_results.append({
                'current quarter': ref_date.strftime('%Y-%m-%d'),  # FIRST COLUMN: ref_date
                'max key date': max_key_date,  # SECOND COLUMN: max key_date from group
                'accounting portfolio': acc_portfolio,
                'cost or revenue element': cost_element,
                'current deferral rate': total_current_deferral,
                'total deferral rate': total_total_deferral,
                'ratio': ratio,
                'exposure date': max_key_date,  # Use max key_date as exposure date
                'Portfolio': sample_portfolio
            })

    eps_mapped_aggregated = pd.DataFrame(aggregated_results)
    print(f"✓ Main result aggregation completed: {len(eps_mapped_aggregated)} unique combinations")
    
    # DEBUG: Trace backwards from final results
    print(f"🔍 DEBUG: Final results contain ACC_2DP_00051_2024_O1_BUSNS + Z3100:")
    final_debug = eps_mapped_aggregated[
        (eps_mapped_aggregated['accounting portfolio'] == 'ACC_2DP_00051_2024_O1_BUSNS') &
        (eps_mapped_aggregated['cost or revenue element'] == 'Z3100')
    ]
    print(f"   Rows: {len(final_debug)}")
    if not final_debug.empty:
        print(f"   Sample Portfolio: {final_debug['Portfolio'].iloc[0]}")
        print(f"   Total deferral: {final_debug['total deferral rate'].iloc[0]}")

    # Also check what's in portfolio_level_eps
    portfolio_debug = portfolio_level_eps[
        (portfolio_level_eps['accounting portfolio'] == 'ACC_2DP_00051_2024_O1_BUSNS') &
        (portfolio_level_eps['cost or revenue element'] == 'Z3100')
    ]
    print(f"🔍 DEBUG: Portfolio level data has {len(portfolio_debug)} rows")
    if not portfolio_debug.empty:
        print(f"   Actual Portfolio names: {portfolio_debug['Portfolio'].unique()}")


    return eps_mapped_aggregated, portfolio_level_eps # Return both aggregated and portfolio-level data



# def process_eps_with_pa_mapping(eps_path, mapping):
#     """Process EPS file with proper column renaming and mapping"""
#     print(f"Processing EPS file: {eps_path}")
    
#     # Read EPS file with flexible separator detection
#     delimiter, header_row, file_type = detect_file_structure(eps_path)
#     print(f"Detected: delimiter='{delimiter}', header_row={header_row}, type={file_type}")
        
#     if file_type == 'excel':
#         eps_df = pd.read_excel(eps_path, header=header_row)
#     else:
#         eps_df = pd.read_csv(eps_path, sep=delimiter, header=header_row)
    
#     # Define standard EPS column names
#     eps_column_names = [
#         'Key Date', 'Node Number', 'Portfolio', 'Source System', 'Tranche Start Date',
#         'Exposure Date', 'Deferral Rate', 'Result Data Area', 'Result Type',
#         'Coverage ID', 'Cash Flow Category', 'Contract Category', 'Coverage Currency',
#         'Cost or Revenue Element', 'Item ID', 'Primary Incurred Date',
#         'Category of Exposure Period Split', 'Expected Payment currency', 'Change Reason',
#         'Subcoverage Alignment Date', 'Accounting System', 'Loss Event Identifier',
#         'Inforce/New Business', 'Insurance Inventory Group', 'Locked Until Date'
#     ]
    
#     # Rename columns if we have the expected structure
#     if len(eps_df.columns) == len(eps_column_names):
#         eps_df.columns = eps_column_names
#         print(f"✓ EPS columns renamed to standard format")
#     else:
#         print(f"Warning: EPS file has {len(eps_df.columns)} columns, expected 25")
#         # Try to find key columns by pattern matching
#         for col in eps_df.columns:
#             col_str = str(col).upper()
#             if 'CONTID' in col_str or 'CONTRACT' in col_str:
#                 eps_df['Portfolio'] = eps_df[col]
#             elif 'KEYDAT' in col_str or 'KEY_DATE' in col_str:
#                 eps_df['Key Date'] = eps_df[col]
#             elif 'CFAMD' in col_str or 'DEFERRAL' in col_str:
#                 eps_df['Deferral Rate'] = eps_df[col]
#             elif 'PAYCAT' in col_str or 'COST' in col_str or 'REVENUE' in col_str:
#                 eps_df['Cost or Revenue Element'] = eps_df[col]
#             elif 'EXPDAT' in col_str or 'EXPOSURE_DATE' in col_str or 'CRCEXPDAT' in col_str:
#                 eps_df['Exposure Date'] = eps_df[col]
    
#     print("EPS columns after loading:", eps_df.columns.tolist())
#     print("EPS rows after loading:", len(eps_df))

#     # change reason 8007
#     if 'Change Reason' in eps_df.columns:
#         eps_df = eps_df[eps_df['Change Reason'] == 80007]
#         print(f"✓ Filtered by Change Reason 8007: {len(eps_df)} rows remaining")
#     else:
#         print("⚠️  Warning: Change Reason column not found, skipping filtering")
    
#     print("EPS rows after filtering for Change Reason 8007:", len(eps_df))

#     # Check required columns
#     required_cols = ['Portfolio', 'Key Date', 'Deferral Rate', 'Cost or Revenue Element']
#     missing_cols = [col for col in required_cols if col not in eps_df.columns]
    
#     if missing_cols:
#         print(f"❌ Missing required columns: {missing_cols}")
#         return pd.DataFrame()
    
#     # Map Portfolio to accounting portfolio
#     eps_df['accounting portfolio'] = eps_df['Portfolio'].map(mapping)
    
#     # Rename for consistency
#     eps_df = eps_df.rename(columns={
#         'Key Date': 'key_date',
#         'Cost or Revenue Element': 'cost or revenue element',
#         'Deferral Rate': 'deferral_rate_value',
#         'Exposure Date': 'exposure_date_value'
#     })
    
#     # Handle dates
#     if 'exposure_date_value' not in eps_df.columns:
#         eps_df['exposure_date_value'] = None
    
#     # Convert date columns
#     if eps_df['key_date'].dtype in ['int64', 'int32']:
#         sample_val = eps_df['key_date'].iloc[0] if len(eps_df) > 0 else 0
#         if sample_val > 19000101 and sample_val < 21001231:
#             eps_df['key_date'] = pd.to_datetime(eps_df['key_date'], format='%Y%m%d', errors='coerce')
#         else:
#             eps_df['key_date'] = pd.to_datetime(eps_df['key_date'], errors='coerce')
#     else:
#         eps_df['key_date'] = pd.to_datetime(eps_df['key_date'], errors='coerce')
    
#     # Similar handling for exposure_date_value
#     if 'exposure_date_value' in eps_df.columns and eps_df['exposure_date_value'].dtype in ['int64', 'int32']:
#         sample_exp_val = eps_df['exposure_date_value'].iloc[0] if len(eps_df) > 0 and not eps_df['exposure_date_value'].isna().all() else 0
#         if sample_exp_val > 19000101 and sample_exp_val < 21001231:
#             eps_df['exposure_date_value'] = pd.to_datetime(eps_df['exposure_date_value'], format='%Y%m%d', errors='coerce')
#         else:
#             eps_df['exposure_date_value'] = pd.to_datetime(eps_df['exposure_date_value'], errors='coerce')
#     else:
#         eps_df['exposure_date_value'] = pd.to_datetime(eps_df['exposure_date_value'], errors='coerce')
    

#     # STEP 1: Calculate current_deferral at portfolio level (before grouping)
#     eps_df['current_deferral_flag'] = (eps_df['exposure_date_value'] == eps_df['key_date'])
#     eps_df['current_deferral_amount'] = eps_df['deferral_rate_value'] * eps_df['current_deferral_flag']

#     # portfolio level eps
#     portfolio_level_eps = eps_df.copy()

#     # Aggregate by key_date, accounting portfolio, and cost element
#     aggregated_results = []
    
#     for (acc_portfolio, cost_element), group in eps_df.groupby(['accounting portfolio', 'cost or revenue element']):
#         # Get the latest date for this group
#         latest_date = group['key_date'].max()
#         if pd.isna(acc_portfolio) or pd.isna(cost_element) or pd.isna(latest_date):
#             continue
        
#         total_deferral = group['deferral_rate_value'].sum()
#         current_deferral = group['current_deferral_amount'].sum()  # Use pre-calculated values
#         ratio = current_deferral / total_deferral if total_deferral != 0 else 1
        
#         key_date_str = latest_date.strftime('%Y-%m-%d') if pd.notna(latest_date) else '0'
#         exposure_date = group['exposure_date_value'].dropna().iloc[0] if not group['exposure_date_value'].dropna().empty else None
        
#         # Get a sample portfolio from this group for reference
#         sample_portfolio = group['Portfolio'].iloc[0] if not group.empty else None

#         aggregated_results.append({
#             'key_date': key_date_str,
#             'accounting portfolio': acc_portfolio,
#             'cost or revenue element': cost_element,
#             'current deferral rate': current_deferral,
#             'total deferral rate': total_deferral,
#             'ratio': ratio,
#             'exposure date': exposure_date,
#             'Portfolio': sample_portfolio
#         })
    
    # eps_mapped = pd.DataFrame(aggregated_results)
    # print(f"✓ EPS aggregation completed: {len(eps_mapped)} unique combinations")
    # return eps_mapped, portfolio_level_eps

def process_bt_with_mapping(bt_path, mapping, ref_date):
    """Process BT file with mapping"""
    print(f"Processing BT file: {bt_path}")
    
    # Read BT file with flexible separator detection
    delimiter, header_row, file_type = detect_file_structure(bt_path)
    print(f"Detected: delimiter='{delimiter}', header_row={header_row}, type={file_type}")
    
    if file_type == 'excel':
        bt = pd.read_excel(bt_path, header=header_row)
    else:
        bt = pd.read_csv(bt_path, sep=delimiter, header=header_row)

    
    # Define BT column names
    bt_core_columns = [
        'BT_ID', 'SOURCE_SYSTEM', 'BT_CLASS', 'REVERSAL_INDICATOR', 'BT_ID_REVERS_BT', 
        'BUSINESS_DATE_EXT', 'POSTING_DATE_EXT', 'VAL_DATE', 'P_CLASS', 'P_NUMBER', 
        'PROD_TYPE', 'EXT_CONTRACT_ID', 'BESTAND_AMOUNT', 'BESTAND_CURR', 
        'TRANSACTIONAMOUNT', 'TRANSACTION_CURR', 'TRANS_TYPE', 'RECON_ID_ITEM', 
        'POSTING_DIRECTION'
    ]
    
    # Rename columns if we have the expected structure
    if len(bt.columns) == len(bt_core_columns):
        bt.columns = bt_core_columns
        print(f"✓ EPS columns renamed to standard format")
    else:
        print(f"Warning: EPS file has {len(bt.columns)} columns")
    # Find key columns
    contract_id_col = None
    posting_date_col = None
    transaction_amount_col = None
    trans_type_col = None
    posting_direction_col = None
    
    for col in bt.columns:
        col_str = str(col).upper()
        if 'EXT_CONTRACT_ID' in col_str or 'CONTRACT_ID' in col_str:
            contract_id_col = col
        elif 'POSTING_DATE_EXT' in col_str or 'POSTING_DATE' in col_str:
            posting_date_col = col
        elif 'TRANSACTIONAMOUNT' in col_str or 'TRANSACTION_AMOUNT' in col_str:
            transaction_amount_col = col
        elif 'TRANS_TYPE' in col_str:
            trans_type_col = col
        elif 'POSTING_DIRECTION' in col_str:
            posting_direction_col = col
    
    # Check required columns
    required_cols = [contract_id_col, posting_date_col, transaction_amount_col, trans_type_col, posting_direction_col]
    if any(col is None for col in required_cols):
        missing = [name for col, name in zip(required_cols, 
                   ['Contract ID', 'Posting Date', 'Transaction Amount', 'Trans Type', 'Posting Direction']) 
                   if col is None]
        print(f"❌ Missing required BT columns: {missing}")
        return pd.DataFrame()
    
    # Use detected or standard column names
    if len(bt.columns) >= 19 and all(col is not None for col in required_cols):
        bt['Portfolio'] = bt[contract_id_col]
        bt['key_date'] = bt[posting_date_col]
        bt['TRANSACTIONAMOUNT_PROCESSED'] = bt[transaction_amount_col]
        bt['cost or revenue element'] = bt[trans_type_col].str.replace('D_', 'Z', regex=False)
        bt['POSTING_DIRECTION_PROCESSED'] = bt[posting_direction_col]
    else:
        if len(bt.columns) >= 19:
            bt.columns = bt_core_columns + [f'Extra_Col_{i}' for i in range(len(bt.columns) - 19)]
        bt['Portfolio'] = bt['EXT_CONTRACT_ID']
        bt['key_date'] = bt['POSTING_DATE_EXT']
        bt['TRANSACTIONAMOUNT_PROCESSED'] = bt['TRANSACTIONAMOUNT']
        bt['cost or revenue element'] = bt['TRANS_TYPE'].str.replace('D_', 'Z', regex=False)
        bt['POSTING_DIRECTION_PROCESSED'] = bt['POSTING_DIRECTION']
    
     # Map Portfolio to accounting portfolio
    bt['accounting portfolio'] = bt['Portfolio'].map(mapping)

    # ADD: CRE filtering for BT (same as SLPD)
    required_cres = ['Z1010', 'Z1050', 'Z1060', 'Z3100', 'Z5000', 'ZR101', 'ZR109']
    before_cre_filter = len(bt)
    bt = bt[bt['cost or revenue element'].str.upper().isin([cre.upper() for cre in required_cres])].copy()
    print(f"✓ CRE filtering applied to BT: {before_cre_filter} → {len(bt)} rows")
    
    # Handle dates
    if bt['key_date'].dtype in ['int64', 'int32']:
        sample_val = bt['key_date'].iloc[0] if len(bt) > 0 else 0
        if sample_val > 19000101 and sample_val < 21001231:
            bt['key_date'] = pd.to_datetime(bt['key_date'], format='%Y%m%d', errors='coerce').dt.strftime('%Y-%m-%d')
        else:
            bt['key_date'] = pd.to_datetime(bt['key_date'], errors='coerce').dt.strftime('%Y-%m-%d')
    else:
        bt['key_date'] = pd.to_datetime(bt['key_date'], errors='coerce').dt.strftime('%Y-%m-%d')
    
    # Apply posting direction logic
    bt['TRANSACTIONAMOUNT_FINAL'] = bt.apply(
        lambda row: row['TRANSACTIONAMOUNT_PROCESSED'] * (-1 if row['POSTING_DIRECTION_PROCESSED'] == 'C' else 1), 
        axis=1
    )
    
    # Group and sum - BT sums all amounts per ACC + CRE combination
    grouped = bt.groupby(['accounting portfolio', 'cost or revenue element']).agg({
        'TRANSACTIONAMOUNT_FINAL': 'sum'
    }).reset_index().copy()
    grouped = grouped.rename(columns={'TRANSACTIONAMOUNT_FINAL': 'BT sum'})

    # Add columns for BT entries - max key date = "0" since no EPS reference
    grouped['current quarter'] = ref_date.strftime('%Y-%m-%d')
    grouped['max key date'] = "0"
    
    print(f"✓ BT processing completed: {grouped.shape[0]} rows")
    return (grouped,bt)

def process_slpd_sheet_fixed(slpd_path, portfolio_mapping, valid_accounting_portfolios=None, eps_max_year=None):
    """
    Wrapper function for backward compatibility
    Uses the optimized multithreaded version
    """
    return process_slpd_sheet_multithreaded(
        slpd_path,
        portfolio_mapping,
        valid_accounting_portfolios,
        num_threads=8,
        eps_max_year=eps_max_year
    )


'''
def process_slpd_sheet_fixed(slpd_path, portfolio_mapping, valid_accounting_portfolios=None):
    """Process SLPD file with smart portfolio handling"""
    print(f"Processing SLPD file: {slpd_path}")
    
    try:
        # Read Excel file
        if slpd_path.endswith('.xlsx') or slpd_path.endswith('.xls'):
            xl_file = pd.ExcelFile(slpd_path)
            if 'SLPD' in xl_file.sheet_names:
                slpd_df = pd.read_excel(slpd_path, sheet_name='SLPD')
            else:
                sheet_name = next(s for s in xl_file.sheet_names if s.upper() == 'SLPD')
                slpd_df = pd.read_excel(slpd_path, sheet_name=sheet_name)
        else:
            slpd_df = pd.read_csv(slpd_path)
        
        slpd_df.columns = [col.strip() for col in slpd_df.columns]
        
        # Find required columns
        amount_col = None
        portfolio_col = None
        cost_element_col = None
        gl_description_col = None
        
        for col in slpd_df.columns:
            col_str = str(col).lower()
            if "amount in functional currency" in col_str:
                amount_col = col
            elif "contract/portfolio" in col_str or "contract portfolio" in col_str:
                portfolio_col = col
            elif col_str == "cost or revenue element":
                cost_element_col = col
            elif "description g/l account" in col_str:
                gl_description_col = col
        
        if not all([amount_col, portfolio_col, cost_element_col, gl_description_col]):
            print("❌ Missing required columns")
            return pd.DataFrame()
        
        # Extract and clean data
        slpd_clean = slpd_df[[portfolio_col, cost_element_col, amount_col, gl_description_col]].dropna()
        slpd_clean.columns = ['Portfolio', 'cost or revenue element', 'Amount', 'GL_Description']
        
        # Apply GL Description filter
        allowed_gl_descriptions = [
            "LRC UPR - PAA",
            "ARC UPR RE PAA",
            "LRC DAC - PAA", 
            "ARC DAC commissions RE PAA"
        ]
        
        slpd_filtered = slpd_clean[slpd_clean['GL_Description'].isin(allowed_gl_descriptions)].copy()
        print(f"📊 After GL filtering: {slpd_filtered.shape[0]} rows")
        
        if len(slpd_filtered) == 0:
            print("❌ No rows survived GL filtering")
            return pd.DataFrame()
        
        # Apply -1 multiplier and remove GL column
        slpd_filtered['Amount'] = slpd_filtered['Amount'] * -1
        slpd_filtered = slpd_filtered[['Portfolio', 'cost or revenue element', 'Amount']].copy()
        
        # Smart Portfolio Processing
        acc_portfolios_mask = slpd_filtered['Portfolio'].str.startswith('ACC_')
        act_portfolios_mask = slpd_filtered['Portfolio'].str.startswith('ACT_')
        
        acc_data = slpd_filtered[acc_portfolios_mask].copy()
        act_data = slpd_filtered[act_portfolios_mask].copy()
        
        print(f"   ACC_ portfolios: {len(acc_data)} rows")
        print(f"   ACT_ portfolios: {len(act_data)} rows")
        
        final_data_parts = []
        
        # Process ACC_ portfolios (already accounting portfolios)
        if not acc_data.empty:
            acc_data['accounting portfolio'] = acc_data['Portfolio']
            if valid_accounting_portfolios:
                valid_acc_mask = acc_data['accounting portfolio'].isin(valid_accounting_portfolios)
                valid_acc_data = acc_data[valid_acc_mask]
                print(f"     Valid ACC_ portfolios: {len(valid_acc_data)} rows")
                final_data_parts.append(valid_acc_data[['accounting portfolio', 'cost or revenue element', 'Amount']])
            else:
                final_data_parts.append(acc_data[['accounting portfolio', 'cost or revenue element', 'Amount']])
        
        # Process ACT_ portfolios (need mapping)
        if not act_data.empty and portfolio_mapping:
            act_data['accounting portfolio'] = act_data['Portfolio'].map(portfolio_mapping)
            mapped_act_data = act_data[act_data['accounting portfolio'].notna()]
            print(f"     Mapped ACT_ portfolios: {len(mapped_act_data)} rows")
            
            if valid_accounting_portfolios and not mapped_act_data.empty:
                valid_mapped_mask = mapped_act_data['accounting portfolio'].isin(valid_accounting_portfolios)
                valid_mapped_data = mapped_act_data[valid_mapped_mask]
                final_data_parts.append(valid_mapped_data[['accounting portfolio', 'cost or revenue element', 'Amount']])
            else:
                final_data_parts.append(mapped_act_data[['accounting portfolio', 'cost or revenue element', 'Amount']])
        
        # Combine and aggregate
        if final_data_parts:
            final_slpd_data = pd.concat(final_data_parts, ignore_index=True)
            aggregated = final_slpd_data.groupby(['accounting portfolio', 'cost or revenue element'])['Amount'].sum().reset_index()
            aggregated.columns = ['accounting portfolio', 'cost or revenue element', 'OPENING BALANCE (SLPD)']
            
            print(f"✓ SLPD processing completed: {len(aggregated)} unique combinations")
            return aggregated
        else:
            print("❌ No data survived processing")
            return pd.DataFrame()
            
    except Exception as e:
        print(f"❌ Error processing SLPD data: {e}")
        import traceback
        traceback.print_exc()
        return pd.DataFrame()

def get_valid_accounting_portfolios_from_eps_bt(eps_data, bt_data):
    """Extract unique accounting portfolios from processed EPS and BT data"""
    valid_portfolios = set()
    
    if not eps_data.empty and 'accounting portfolio' in eps_data.columns:
        eps_portfolios = eps_data['accounting portfolio'].dropna().unique()
        valid_portfolios.update(eps_portfolios)
    
    if not bt_data.empty and 'accounting portfolio' in bt_data.columns:
        bt_portfolios = bt_data['accounting portfolio'].dropna().unique()
        valid_portfolios.update(bt_portfolios)
    
    return valid_portfolios

def check_slpd_coverage(final_df, slpd_df):
    """Check if all accounting portfolio + cost element pairs from final aggregate are present in SLPD"""
    print(f"\n🔍 SLPD COVERAGE ANALYSIS")
    print(f"=" * 50)
    
    if final_df.empty or slpd_df.empty:
        print("❌ Cannot perform coverage analysis - one or both datasets are empty")
        return
    
    # Get unique combinations from final aggregate
    final_combinations = final_df[['accounting portfolio', 'cost or revenue element']].drop_duplicates()
    final_combinations = final_combinations.dropna()
    print(f"📊 Final aggregate combinations: {len(final_combinations)}")
    
    # Get unique combinations from SLPD
    slpd_combinations = slpd_df[['accounting portfolio', 'cost or revenue element']].drop_duplicates()
    slpd_combinations = slpd_combinations.dropna()
    print(f"📊 SLPD combinations: {len(slpd_combinations)}")
    
    # Convert to sets for comparison
    final_tuples = set(zip(final_combinations['accounting portfolio'], final_combinations['cost or revenue element']))
    slpd_tuples = set(zip(slpd_combinations['accounting portfolio'], slpd_combinations['cost or revenue element']))
    
    # Find matches and mismatches
    matched_combinations = final_tuples & slpd_tuples
    missing_in_slpd = final_tuples - slpd_tuples
    extra_in_slpd = slpd_tuples - final_tuples
    
    print(f"\n📋 COVERAGE RESULTS:")
    print(f"   ✅ Matched combinations: {len(matched_combinations)}")
    print(f"   ❌ Missing in SLPD: {len(missing_in_slpd)}")
    print(f"   ➕ Extra in SLPD: {len(extra_in_slpd)}")
    
    coverage_percentage = (len(matched_combinations) / len(final_tuples)) * 100 if final_tuples else 0
    print(f"   📊 Coverage percentage: {coverage_percentage:.1f}%")
    
    # Show details for missing combinations
    if missing_in_slpd:
        print(f"\n❌ MISSING IN SLPD (first 10):")
        for i, (portfolio, element) in enumerate(list(missing_in_slpd)[:10]):
            print(f"   {i+1:2d}. Portfolio: {portfolio[:50]}... | Element: {element}")
        
        if len(missing_in_slpd) > 10:
            print(f"   ... and {len(missing_in_slpd) - 10} more")
        
        # Calculate financial impact of missing combinations
        missing_df = pd.DataFrame(list(missing_in_slpd), columns=['accounting portfolio', 'cost or revenue element'])
        missing_with_amounts = final_df.merge(missing_df, on=['accounting portfolio', 'cost or revenue element'], how='inner')
        
        if 'BT sum' in missing_with_amounts.columns:
            missing_bt_impact = missing_with_amounts['BT sum'].sum()
            print(f"   💰 Total BT sum for missing combinations: {missing_bt_impact:,.2f}")
    
    # Show details for extra combinations (optional)
    if extra_in_slpd and len(extra_in_slpd) <= 20:
        print(f"\n➕ EXTRA IN SLPD:")
        for i, (portfolio, element) in enumerate(list(extra_in_slpd)):
            print(f"   {i+1:2d}. Portfolio: {portfolio[:50]}... | Element: {element}")
    elif extra_in_slpd:
        print(f"\n➕ EXTRA IN SLPD: {len(extra_in_slpd)} combinations (too many to display)")
    
    return {
        'total_final': len(final_tuples),
        'total_slpd': len(slpd_tuples),
        'matched': len(matched_combinations),
        'missing_in_slpd': len(missing_in_slpd),
        'extra_in_slpd': len(extra_in_slpd),
        'coverage_percentage': coverage_percentage
    }

def create_ratio_sheet(main_data, required_cres, sheet_name):
    """
    Create a ratio sheet by filtering main data for specific CREs
    Only include rows that actually exist in the main data - no artificial zero filling
    """
    print(f"\n📊 Creating {sheet_name} sheet with CREs: {required_cres}")
    
    if main_data.empty:
        return pd.DataFrame()
    
    # Simply filter the main data for the required CREs
    ratio_sheet = main_data[
        main_data['cost or revenue element'].isin(required_cres)
    ].copy()
    
    print(f"   {sheet_name} sheet: {len(ratio_sheet)} rows (only actual data, no artificial zeros)")
    
    if ratio_sheet.empty:
        print(f"   ⚠️  No data found for CREs {required_cres}")
    
    return ratio_sheet

def analyze_missing_cost_elements_portfolio_level(eps_data, output_folder=None):
    """
    Analyze portfolios missing required cost elements AT PORTFOLIO LEVEL ONLY
    Returns DataFrame with missing combinations by original Portfolio
    """
    print("\n🔍 Analyzing missing cost elements at Portfolio level...")
    
    print("Input EPS shape:", eps_data.shape)
    print("Columns:", eps_data.columns.tolist())
    print("Sample rows:\n", eps_data.head())

    if eps_data.empty or 'Portfolio' not in eps_data.columns:
        print("❌ No Portfolio column found in EPS data")
        return pd.DataFrame()
    
    # Group by original Portfolio only
    portfolio_groups = eps_data.groupby('Portfolio')['cost or revenue element'].apply(set).reset_index()
    
    missing_combinations = []
    
    for _, row in portfolio_groups.iterrows():
        portfolio = row['Portfolio']
        elements = row['cost or revenue element']
        
         # Get the accounting portfolio(s) for this Portfolio
        acc_portfolios = eps_data[eps_data['Portfolio'] == portfolio]['accounting portfolio'].dropna().unique()
        acc_portfolios_str = ', '.join(acc_portfolios.astype(str)) if len(acc_portfolios) > 0 else ''

        # Check Z5000/Z3100 without Z1010
        if ('Z5000' in elements or 'Z3100' in elements) and 'Z1010' not in elements:
            # Find the amount for this portfolio for Z5000/Z3100
            amount = eps_data[
                (eps_data['Portfolio'] == portfolio) &
                (eps_data['cost or revenue element'].isin(['Z5000', 'Z3100']))
            ]['deferral_rate_value'].sum()  

            # Get exposure dates
            if 'exposure_date_value' in eps_data.columns:
                exposure_dates = eps_data[
                    (eps_data['Portfolio'] == portfolio) &
                    (eps_data['cost or revenue element'].isin(['Z5000', 'Z3100']))
                ]['exposure_date_value'].dropna().unique()
                exposure_dates_str = ', '.join(str(d) for d in sorted(exposure_dates))
            elif 'exposure date' in eps_data.columns:
                exposure_dates = eps_data[
                    (eps_data['Portfolio'] == portfolio) &
                    (eps_data['cost or revenue element'].isin(['Z5000', 'Z3100']))
                ]['exposure date'].dropna().unique()
                exposure_dates_str = ', '.join(str(d) for d in sorted(exposure_dates))
            else:
                exposure_dates_str = ''
                exposure_dates = []

            exposure_date_count = len(exposure_dates)

            missing_combinations.append({
                'Portfolio': portfolio,
                'accounting_portfolio': acc_portfolios_str,
                'has_elements': ', '.join([e for e in elements if e in ['Z5000', 'Z3100']]),
                'missing_element': 'Z1010',
                'missing_amount': amount,
                'exposure_dates': exposure_dates_str,
                'exposure_date_count': exposure_date_count,
                'analysis_type': 'Z5000/Z3100 without Z1010'
            })
        
        # Check ZR109 without ZR101
        if 'ZR109' in elements and 'ZR101' not in elements:
            amount = eps_data[
                (eps_data['Portfolio'] == portfolio) &
                (eps_data['cost or revenue element'] == 'ZR109')
            ]['deferral_rate_value'].sum()  # or use another column if needed

             # Get exposure dates
            if 'exposure_date_value' in eps_data.columns:
                exposure_dates = eps_data[
                    (eps_data['Portfolio'] == portfolio) &
                    (eps_data['cost or revenue element'] == 'ZR109')
                ]['exposure_date_value'].dropna().unique()
                exposure_dates_str = ', '.join(str(d) for d in sorted(exposure_dates))
            elif 'exposure date' in eps_data.columns:
                exposure_dates = eps_data[
                    (eps_data['Portfolio'] == portfolio) &
                    (eps_data['cost or revenue element'] == 'ZR109')
                ]['exposure date'].dropna().unique()
                exposure_dates_str = ', '.join(str(d) for d in sorted(exposure_dates))
            else:
                exposure_dates = []
                exposure_dates_str = ''

            exposure_date_count = len(exposure_dates)

            missing_combinations.append({
                'Portfolio': portfolio,
                'accounting_portfolio': acc_portfolios_str,
                'has_elements': 'ZR109',
                'missing_element': 'ZR101', 
                'missing_amount': amount,
                'exposure_dates': exposure_dates_str,
                'exposure_date_count': exposure_date_count,
                'analysis_type': 'ZR109 without ZR101'
            })
    
    missing_df = pd.DataFrame(missing_combinations)
    
    if not missing_df.empty:
        print(f"✅ Found {len(missing_df)} portfolios with missing element issues")
        if output_folder:
            output_path = Path(output_folder) / "missing_cost_elements_portfolio_level.csv"
            missing_df.to_csv(output_path, index=False, encoding='utf-8-sig')
            print(f"📁 Portfolio-level missing elements saved: {output_path}")
    
    return missing_df

def analyze_eps_slpd_mismatches_portfolio_level(main_data, slpd_data, output_folder=None):
    """
    Find mismatches between main data and SLPD:
    - Simply find all rows in main data where both current and total deferral are zero
    """
    from pathlib import Path
    
    print("\n🔍 Finding rows with zero current and total deferral...")
    
    if main_data.empty:
        return pd.DataFrame()
    
    # Find rows where both current and total deferral are zero
    if 'current deferral rate' not in main_data.columns or 'total deferral rate' not in main_data.columns:
        # If either column is missing, return all rows (treat missing as zero)
        zero_deferral_rows = main_data.copy()
    else:
        # Both columns exist, check for zeros
        current_deferral_zero = (main_data['current deferral rate'].fillna(0) == 0)
        total_deferral_zero = (main_data['total deferral rate'].fillna(0) == 0)
        mask_all_zeros = current_deferral_zero & total_deferral_zero
        zero_deferral_rows = main_data[mask_all_zeros].copy()
    
    if not zero_deferral_rows.empty:
        # Create output format
        mismatches = []
        for _, row in zero_deferral_rows.iterrows():
            mismatches.append({
                'accounting_portfolio': row.get('accounting portfolio', ''),
                'cost_or_revenue_element': row.get('cost or revenue element', ''),
                'current_deferral_rate': row.get('current deferral rate', 0),
                'total_deferral_rate': row.get('total deferral rate', 0),
                'BT_sum': row.get('BT sum', 0),
                'SLPD_amount': row.get('OPENING BALANCE (SLPD)', 0),
                'issue': 'Zero current and total deferral'
            })
        
        mismatches_df = pd.DataFrame(mismatches)
        print(f"✅ Found {len(mismatches_df)} rows with zero current and total deferral")
        
        if output_folder:
            output_path = Path(output_folder) / "eps_slpd_mismatches_accounting_level.csv"
            mismatches_df.to_csv(output_path, index=False, encoding='utf-8-sig')
            print(f"📁 Zero deferral rows saved: {output_path}")
        
        return mismatches_df
    else:
        print("✅ No rows found with zero current and total deferral")
        return pd.DataFrame()

def add_calculated_columns(df):
    """Add calculated columns to the final DataFrame"""
    print(f"\n🧮 Adding calculated columns...")
    
    df = df.copy()
    
    # Handle missing values
    df['OPENING BALANCE (SLPD)'] = df['OPENING BALANCE (SLPD)'].fillna(0)
    df['BT sum'] = df['BT sum'].fillna(0)
    df['ratio'] = df['ratio'].fillna(0)
    
    # Column 1: SLPD+BT
    df['SLPD+BT'] = df['OPENING BALANCE (SLPD)'] + df['BT sum']
    
    # Column 2: מורווחת לפי קובץ חברה (Deferred by Company File)
    df['מורווחת לפי קובץ חברה'] = np.where(
        df['ratio'] <= 1,
        df['ratio'] * df['SLPD+BT'],
        -(df['SLPD+BT']) - (df['SLPD+BT']) * (df['ratio'] - 1)
    )
    
    # Column 3: י.ס חברה לפי קובץ פרמייה מוווחת (Company Balance by Deferred Premium File)
    deferred = df['מורווחת לפי קובץ חברה']
    slpd_bt = df['SLPD+BT']
    
    df['י.ס חברה לפי קובץ פרמייה מוווחת'] = np.where(
        deferred < 0,
        slpd_bt - deferred,
        np.where(
            deferred > slpd_bt,
            slpd_bt + deferred,
            slpd_bt - deferred
        )
    )
    
    print(f"✓ Added calculated columns: SLPD+BT, מורווחת לפי קובץ חברה, י.ס חברה לפי קובץ פרמייה מוווחת")
    return df

def main():
    print("=== Enhanced Data Processing Pipeline ===")
    
    # Step 1: Load Portfolio Mapping from PA files
    print("\n🔗 Step 1: Portfolio Mappings")
    pa_files = list(browse_multiple_files("Select PA CSV file(s) for mapping extraction"))
    if not pa_files:
        print("No PA files selected. Exiting.")
        return
    
    portfolio_mapping = load_mapping_from_multiple_pa(pa_files)
    print(f"✅ Total portfolio mappings loaded: {len(portfolio_mapping)}")
    
    if not portfolio_mapping:
        print("❌ No portfolio mappings found. Please check your PA file structure.")
        return
    
    # Step 2: Process EPS and BT files iteratively
    all_eps_data = pd.DataFrame()
    all_bt_data = pd.DataFrame()
    
    iteration = 1
    while True:
        print(f"\n📊 Processing Iteration {iteration}")
        
        # If this is not the first iteration, reload PA files for new mapping
        if iteration > 1:
            print(f"\n🔗 Loading PA files for iteration {iteration}")
            pa_files_iter = list(browse_multiple_files(f"Select PA CSV file(s) for iteration {iteration}"))
            if pa_files_iter:
                portfolio_mapping = load_mapping_from_multiple_pa(pa_files_iter)
                print(f"✅ Updated portfolio mappings loaded: {len(portfolio_mapping)}")
            else:
                print("No PA files selected for this iteration. Using previous mappings.")
        
        # Process EPS file
        print(f"\n📄 Select EPS CSV file for iteration {iteration}:")
        eps_file = browse_file(f"Select EPS CSV file (Iteration {iteration})")
        if not eps_file:
            print("No EPS file selected.")
            break
            
        eps_mapped, portfolio_level_eps = process_eps_with_pa_mapping(eps_file, portfolio_mapping)
        print(f"✓ EPS processing completed: {eps_mapped.shape[0]} rows")
        
        # Union EPS data
        if all_eps_data.empty:
            all_eps_data = eps_mapped.copy()
        else:
            all_eps_data = pd.concat([all_eps_data, eps_mapped], ignore_index=True).drop_duplicates()
        
        print(f"📈 Total EPS data so far: {all_eps_data.shape[0]} rows")
        
        # Process BT file
        print(f"\n💰 Select BT CSV file for iteration {iteration}:")
        bt_file = browse_file(f"Select BT CSV file (Iteration {iteration})")
        if not bt_file:
            print("No BT file selected for this iteration.")
        else:
            bt_data = process_bt_with_mapping(bt_file, portfolio_mapping)
            print(f"✓ BT processing completed: {bt_data.shape[0]} rows")
            
            # Union BT data
            if all_bt_data.empty:
                all_bt_data = bt_data.copy()
            else:
                all_bt_data = pd.concat([all_bt_data, bt_data], ignore_index=True)
                all_bt_data = all_bt_data.groupby(['accounting portfolio', 'cost or revenue element']).agg({
                    'BT sum': 'sum',
                    'current quarter': 'first',
                    'max key date': 'first'  # Keep the "0" value
                }).reset_index()
            
            print(f"📈 Total BT data so far: {all_bt_data.shape[0]} rows")
        
        # Ask if more files to process
        more_files = input(f"\n❓ Do you have more EPS and BT files to process? (y/n): ").strip().lower()
        if more_files not in ['y', 'yes']:
            break
        
        iteration += 1
    
    # Filter EPS data to only include rows with non-zero deferral rates
    if not all_eps_data.empty:
        eps_before_filter = len(all_eps_data)
        all_eps_data = all_eps_data[
            (all_eps_data['current deferral rate'] != 0) | 
            (all_eps_data['total deferral rate'] != 0)
        ].copy()
        print(f"🔍 Filtered EPS data: {eps_before_filter} → {len(all_eps_data)} rows (removed zero deferral rates)")
    
    # Step 3: Merge EPS and BT data
    print(f"\n🔄 Step 3: Merging EPS and BT data")
    
    if not all_bt_data.empty:
        # Set BT max key date to "0" since BT doesn't have EPS max key date reference
        all_bt_data['max key date'] = "0"
        
        # Filter BT data to only include rows with non-zero BT sum
        all_bt_data_nonzero = all_bt_data[all_bt_data['BT sum'] != 0].copy()
        print(f"🔍 Filtered BT data: {len(all_bt_data)} → {len(all_bt_data_nonzero)} rows (removed zero BT sums)")
        
        if not all_bt_data_nonzero.empty:
            # Merge EPS with non-zero BT data
            combined = all_eps_data.merge(
                all_bt_data_nonzero.drop(columns=['current quarter']),
                on=['accounting portfolio', 'cost or revenue element'], 
                how='outer',
                suffixes=('', '_bt')
            )
            
            # For EPS-only rows, fill missing BT sum with 0
            combined['BT sum'] = combined['BT sum'].fillna(0)
            
            # For BT-only rows, fill missing EPS columns with appropriate defaults
            if 'current quarter' in all_bt_data_nonzero.columns and not all_bt_data_nonzero.empty:
                bt_ref_date = all_bt_data_nonzero['current quarter'].iloc[0]
            else:
                bt_ref_date = ref_date.strftime('%Y-%m-%d')
            combined['current quarter'] = combined['current quarter'].fillna(bt_ref_date)
            combined['max key date'] = combined['max key date'].fillna("0")
            combined['current deferral rate'] = combined['current deferral rate'].fillna(0)
            combined['total deferral rate'] = combined['total deferral rate'].fillna(0)
            combined['ratio'] = combined['ratio'].fillna(0)
        else:
            # No non-zero BT data, just use EPS data
            combined = all_eps_data.copy()
            combined['BT sum'] = 0
    else:
        combined = all_eps_data.copy()
        combined['BT sum'] = None
    
    print(f"✅ EPS-BT merge completed: {combined.shape[0]} rows")
    
    # Step 4: Process SLPD Data
    print(f"\n📊 Step 4: SLPD Data Processing")
    slpd_file = browse_file("Select SLPD file (Excel format with SLPD sheet)")
    slpd_data = pd.DataFrame()
    
    if slpd_file:
        print(f"\n🎯 Processing SLPD with smart portfolio handling...")
        
        # Get valid accounting portfolios from processed EPS/BT data
        valid_acc_portfolios = get_valid_accounting_portfolios_from_eps_bt(combined, combined)
        
        # Process SLPD with smart portfolio handling
        slpd_data = process_slpd_sheet_fixed(slpd_file, portfolio_mapping, valid_acc_portfolios)
        
        if not slpd_data.empty:
            print(f"✓ SLPD processing completed: {slpd_data.shape[0]} rows")
            
            # Merge SLPD data with combined data
            print(f"\n🔍 Merging SLPD data with combined EPS/BT data...")
            print(f"   Combined data shape: {combined.shape}")
            print(f"   SLPD data shape: {slpd_data.shape}")
            
            # Show merge compatibility info
            if 'accounting portfolio' in combined.columns and 'cost or revenue element' in combined.columns:
                combined_keys = combined[['accounting portfolio', 'cost or revenue element']].drop_duplicates()
                slpd_keys = slpd_data[['accounting portfolio', 'cost or revenue element']].drop_duplicates()
                
                print(f"   Combined unique keys: {len(combined_keys)}")
                print(f"   SLPD unique keys: {len(slpd_keys)}")
            
            # Filter SLPD to only non-zero amounts and merge
            slpd_data_nonzero = slpd_data[slpd_data['OPENING BALANCE (SLPD)'] != 0].copy()
            print(f"🔍 Filtered SLPD data: {len(slpd_data)} → {len(slpd_data_nonzero)} rows (removed zero SLPD amounts)")

            # First, do left join to add SLPD to existing combined data
            final = combined.merge(
                slpd_data_nonzero,
                on=['accounting portfolio', 'cost or revenue element'], 
                how='left'
            )
            
            # Then, find SLPD-only rows (in SLPD but not in combined) and add them
            slpd_only = slpd_data_nonzero.merge(
                combined[['accounting portfolio', 'cost or revenue element']],
                on=['accounting portfolio', 'cost or revenue element'],
                how='left',
                indicator=True
            )
            slpd_only = slpd_only[slpd_only['_merge'] == 'left_only'].drop(columns=['_merge'])
            
            # For SLPD-only rows, add missing columns with defaults
            if not slpd_only.empty:
                slpd_only['current quarter'] = ref_date.strftime('%Y-%m-%d')
                slpd_only['max key date'] = "0"
                slpd_only['current deferral rate'] = 0
                slpd_only['total deferral rate'] = 0
                slpd_only['ratio'] = 0
                slpd_only['BT sum'] = 0
                
                # Add SLPD-only rows to final results
                final = pd.concat([final, slpd_only], ignore_index=True)
                print(f"   Added {len(slpd_only)} SLPD-only rows to main results")
            print(f"✅ Final merge with SLPD completed: {final.shape[0]} rows")
            
            # Check SLPD coverage
            print(f"\n🔍 Step 5: SLPD Coverage Analysis")
            coverage_stats = check_slpd_coverage(final, slpd_data)
            
            if coverage_stats['coverage_percentage'] < 100:
                print(f"\n⚠️  Warning: SLPD doesn't cover all combinations ({coverage_stats['coverage_percentage']:.1f}% coverage)")
                print(f"   Consider reviewing the missing combinations above")
            else:
                print(f"\n✅ Perfect SLPD coverage: All combinations are present in SLPD file")
                
        else:
            print("⚠️  No SLPD data processed. Proceeding without SLPD data.")
            final = combined.copy()
            final['OPENING BALANCE (SLPD)'] = None
    else:
        print("No SLPD file selected. Proceeding without SLPD data.")
        final = combined.copy()
        final['OPENING BALANCE (SLPD)'] = None
    

    # Define output folder for the session
    output_folder = None  # Will be set to current directory by default

    # Step 4.5: Portfolio-level analysis
    print(f"\n🔍 Step 4.5: Portfolio-Level Analysis")

    # Fix output folder handling
    if 'output_folder' not in locals() or output_folder is None:
        output_folder_for_analysis = Path(".")
    else:
        output_folder_for_analysis = Path(output_folder)

    # Initialize variables to ensure they exist
    missing_elements_df = pd.DataFrame()
    mismatches_df = pd.DataFrame()

    # Check if Portfolio column exists in combined data
    if 'Portfolio' in combined.columns:
        print(f"✓ Portfolio column found in combined data")
        
        # Analyze missing cost elements at portfolio level
        missing_elements_df = analyze_missing_cost_elements_portfolio_level(portfolio_level_eps, output_folder_for_analysis)

        # Analyze EPS-SLPD mismatches at accounting portfolio level
        if not slpd_data.empty:
            mismatches_df = analyze_eps_slpd_mismatches_portfolio_level(combined, slpd_data, output_folder_for_analysis)
        else:
            print("ℹ️  No SLPD data available for mismatch analysis")
    else:
        print("❌ Warning: Portfolio column missing from combined data")
        print("🔧 This should be fixed by modifying the EPS processing function")

    # Log summary
    if not missing_elements_df.empty:
        print(f"⚠️  Found {len(missing_elements_df)} portfolios with missing cost elements")
    else:
        print("✅ No portfolios with missing cost elements found")

    if not mismatches_df.empty:
        print(f"⚠️  Found {len(mismatches_df)} EPS-SLPD mismatches")
    else:
        print("✅ No EPS-SLPD mismatches found")
        
    # Step 6: Add calculated columns
    print(f"\n🧮 Step 6: Adding Calculated Columns")
    final = add_calculated_columns(final)
    
    # Step 7: Final output preparation
    print(f"\n📋 Step 7: Preparing Final Output")
    
    # Select and order final columns
    available_columns = final.columns.tolist()
    desired_columns = [
        'current quarter', 'max key date', 'accounting portfolio', 'cost or revenue element', 
        'current deferral rate', 'total deferral rate', 'ratio', 
        'BT sum', 'OPENING BALANCE (SLPD)', 'SLPD+BT', 
        'מורווחת לפי קובץ חברה', 'י.ס חברה לפי קובץ פרמייה מוווחת'
    ]
    
    # Only select columns that exist
    final_columns = [col for col in desired_columns if col in available_columns]
    missing_columns = [col for col in desired_columns if col not in available_columns]
    
    if missing_columns:
        print(f"⚠️  Missing columns in final output: {missing_columns}")
    
    print(f"📊 Final columns included: {final_columns}")
    
    final = final[final_columns].drop_duplicates()
    
    print(f"\n🔬 Checking for and removing rows with all key numeric values as zero...")
    rows_before_zero_filter = len(final)
    
    # Define key numeric columns to check for all zeros
    key_numeric_cols = [
        'total deferral rate',
        'current deferral rate',
        'BT sum',
        'OPENING BALANCE (SLPD)'
    ]

    # Ensure columns exist and are numeric before attempting to filter
    # Convert to numeric, coercing errors will turn non-numeric into NaN
    for col in key_numeric_cols:
        if col in final.columns:
            final[col] = pd.to_numeric(final[col], errors='coerce').fillna(0)
        else:
            # If a column is missing, treat it as if its values are all zero for this check
            final[col] = 0.0 # Add the column as all zeros if it's missing for consistent masking
            print(f"⚠️ Warning: Column '{col}' not found. Treating as all zeros for the purpose of zero-row removal.")

    # Create a mask to identify rows where ALL specified numeric columns are (near) zero
    # Use np.isclose for floating-point comparisons to handle tiny non-zero values
    # We combine masks for each column using & (AND)
    mask_all_zeros = True
    for col in key_numeric_cols:
        # Check if the column is present and if its values are close to zero
        if col in final.columns: # Re-check after potential addition of missing columns
            mask_all_zeros = mask_all_zeros & np.isclose(final[col].fillna(0), 0, atol=1e-9) # atol is absolute tolerance
        else:
            # If the column was not originally there and we added it as all zeros,
            # it will correctly contribute to the 'all zeros' mask.
            pass

    # Invert the mask to KEEP rows that are NOT all zeros
    mask_to_keep = ~mask_all_zeros
    
    # Apply the filter
    final = final[mask_to_keep].copy() # Use .copy() to avoid SettingWithCopyWarning
    
    rows_after_zero_filter = len(final)
    print(f"🧹 Removed {rows_before_zero_filter - rows_after_zero_filter} rows where ALL key values ({', '.join(key_numeric_cols)}) were effectively zero.")

    # --- DEBUG: Verify remaining rows after zero-removal ---
    print("\n🔍 DEBUG: Sample of rows after zero-value removal (first 5 rows):")
    print(final.head())
    print(f"Total rows remaining after zero-value removal: {len(final)}")

    
    # Step 6: Save output with multiple sheets
    print(f"\n💾 Step 6: Saving Output with Multiple Sheets...")

    # Fix output folder handling
    if 'output_folder' not in locals() or output_folder is None:
        output_path = Path("UPR_Analysis_Complete.xlsx")
    else:
        output_path = Path(output_folder) / "UPR_Analysis_Complete.xlsx"

    # Create Excel writer
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        # Main results sheet
        final_columns = [col for col in desired_columns if col in final.columns]
        final_clean = final[final_columns].drop_duplicates()
        if 'Portfolio' in final_clean.columns:
            final_clean = final_clean.drop(columns=['Portfolio'])
            final_clean = final_clean.drop(columns=['exposure date'], errors='ignore')
        final_clean.to_excel(writer, sheet_name='Main_Results', index=False)
        print(f"✅ Main Results sheet created: {len(final_clean)} rows")
        
        # Create Direct Ratio sheet
        direct_cres = ['Z3100', 'Z5000', 'Z1010']
        direct_ratio_data = create_ratio_sheet(final_clean, direct_cres, 'Direct Ratio')
        if not direct_ratio_data.empty:
            direct_ratio_data.to_excel(writer, sheet_name='Direct_Ratio', index=False)
            print(f"✅ Direct Ratio sheet created: {len(direct_ratio_data)} rows")
        else:
            print(f"⚠️  Direct Ratio sheet: No data found for CREs {direct_cres}")
        
        # Create Reins Ratio sheet
        reins_cres = ['ZR101', 'ZR109']
        reins_ratio_data = create_ratio_sheet(final_clean, reins_cres, 'Reins Ratio')
        if not reins_ratio_data.empty:
            reins_ratio_data.to_excel(writer, sheet_name='Reins_Ratio', index=False)
            print(f"✅ Reins Ratio sheet created: {len(reins_ratio_data)} rows")
        else:
            print(f"⚠️  Reins Ratio sheet: No data found for CREs {reins_cres}")
        
        # Missing cost elements sheet - ALWAYS CREATE
        if not missing_elements_df.empty:
            missing_elements_df.to_excel(writer, sheet_name='Missing_Cost_Elements', index=False)
            print(f"✅ Missing Cost Elements sheet created: {len(missing_elements_df)} rows")
        else:
            # Create empty sheet with headers
            empty_missing_df = pd.DataFrame(columns=['Portfolio', 'has_elements', 'missing_element', 'analysis_type'])
            empty_missing_df.to_excel(writer, sheet_name='Missing_Cost_Elements', index=False)
            print(f"✅ Missing Cost Elements sheet created: Empty (no issues found)")
        
        # EPS-SLPD mismatches sheet - ALWAYS CREATE
        if not mismatches_df.empty:
            mismatches_df.to_excel(writer, sheet_name='EPS_SLPD_Mismatches', index=False)
            print(f"✅ EPS-SLPD Mismatches sheet created: {len(mismatches_df)} rows")
        else:
            # Create empty sheet with updated headers
            empty_mismatches_df = pd.DataFrame(columns=['accounting_portfolio', 'cost_or_revenue_element', 'contributing_portfolios', 'issue'])
            empty_mismatches_df.to_excel(writer, sheet_name='EPS_SLPD_Mismatches', index=False)
            print(f"✅ EPS-SLPD Mismatches sheet created: Empty")
        
        # SLPD coverage summary - ALWAYS CREATE
        if not slpd_data.empty and 'coverage_stats' in locals():
            coverage_summary = pd.DataFrame([{
                'Metric': 'Total EPS Combinations',
                'Value': coverage_stats['total_final']
            }, {
                'Metric': 'Total SLPD Combinations',
                'Value': coverage_stats['total_slpd']
            }, {
                'Metric': 'Matched Combinations',
                'Value': coverage_stats['matched']
            }, {
                'Metric': 'Missing in SLPD',
                'Value': coverage_stats['missing_in_slpd']
            }, {
                'Metric': 'Coverage Percentage',
                'Value': f"{coverage_stats['coverage_percentage']:.1f}%"
            }])
            coverage_summary.to_excel(writer, sheet_name='Coverage_Summary', index=False)
            print(f"✅ Coverage Summary sheet created")
        else:
            # Create empty coverage summary
            empty_coverage_df = pd.DataFrame(columns=['Metric', 'Value'])
            empty_coverage_df.to_excel(writer, sheet_name='Coverage_Summary', index=False)
            print(f"✅ Coverage Summary sheet created: Empty (no SLPD data)")

    print(f"✅ Complete analysis saved to: {output_path}")
    print(f"📊 Sheets created: Main_Results, Missing_Cost_Elements, EPS_SLPD_Mismatches, Coverage_Summary")
        
    # Step 9: Data Quality Summary
    print(f"\n🔍 Step 8: Data Quality Summary")
    print(f"   • Total iterations processed: {iteration}")
    
    if 'accounting portfolio' in final.columns:
        acc_portfolios = final['accounting portfolio'].nunique()
        print(f"   • Unique accounting portfolios: {acc_portfolios}")
    
    if 'cost or revenue element' in final.columns:
        cost_elements = final['cost or revenue element'].nunique()
        print(f"   • Unique cost/revenue elements: {cost_elements}")
    
    if 'max key date' in final.columns:
        key_date_series = final['max key date']
        if not key_date_series.isna().all():
            print(f"   • Date range: {key_date_series.min()} to {key_date_series.max()}")
    
    # Check data completeness
    print(f"\n📈 Data Completeness Check:")
    
    completeness_checks = [
        ('current deferral rate', 'EPS data'),
        ('ratio', 'ratio data'),
        ('exposure date', 'exposure date'),
        ('BT sum', 'BT data'),
        ('OPENING BALANCE (SLPD)', 'SLPD data'),
        ('SLPD+BT', 'SLPD+BT data'),
        ('מורווחת לפי קובץ חברה', 'deferred amount'),
        ('י.ס חברה לפי קובץ פרמייה מוווחת', 'company balance')
    ]
    
    for col_name, description in completeness_checks:
        if col_name in final.columns:
            non_null_count = final.dropna(subset=[col_name]).shape[0]
            print(f"   • Rows with {description}: {non_null_count}")
    
    # Final SLPD coverage summary
    if not slpd_data.empty:
        print(f"\n📊 SLPD Coverage Summary:")
        if 'coverage_stats' in locals():
            print(f"   • SLPD coverage: {coverage_stats['coverage_percentage']:.1f}%")
            print(f"   • Combinations in final: {coverage_stats['total_final']}")
            print(f"   • Combinations in SLPD: {coverage_stats['total_slpd']}")
            print(f"   • Missing from SLPD: {coverage_stats['missing_in_slpd']}")
    
    print(f"\n✅ Pipeline completed successfully!")

def process_act_allocation_sheet(actuarial_file_path, bt_data, main_results):
    """
    Process actuarial allocation file to create ACT_allocation sheet
    
    Args:
        actuarial_file_path: Path to Excel file with ACT_allocation sheet
        bt_data: BT data containing ACT portfolios
        main_results: Main results DataFrame containing ratio column
    
    Returns:
        DataFrame with columns: [ACT, ACC, CRE, יתרת פתיחה, ratio]
    """
    try:
        print(f"🔄 Processing ACT_allocation sheet from: {actuarial_file_path}")
        
        # Read the ACT_allocation sheet from actuarial file
        actuarial_data = pd.read_excel(actuarial_file_path, sheet_name='ACT_allocation')
        print(f"📊 Loaded actuarial data: {len(actuarial_data)} rows")
        
        # Check if יתרת סגירה column exists
        closing_balance_col = None
        for col in actuarial_data.columns:
            if 'יתרת סגירה' in str(col):
                closing_balance_col = col
                continue
            elif 'יתרת פתיחה' in str(col) or 'BT actuary' in str(col) or 'ratio' in str(col) or 'מורווח' in str(col):
                actuarial_data[col] = None
        
        if closing_balance_col is None:
            print("❌ Error: Column 'יתרת סגירה' not found in actuarial data")
            return pd.DataFrame()
        
        print(f"✅ Found closing balance column: {closing_balance_col}")
        
        # Extract required columns and rename יתרת סגירה to יתרת פתיחה
        act_allocation = actuarial_data.copy()
        
        # Rename the closing balance column to opening balance
        act_allocation['יתרת פתיחה'] = act_allocation[closing_balance_col]
        act_allocation['יתרת סגירה'] = None
        act_allocation.drop(columns = [closing_balance_col], inplace=True)
        
        # Clean up ACC column - remove CRE if it's concatenated at the end
        for idx, row in act_allocation.iterrows():
            acc = row['ACC']
            cre = row['CRE']
            if pd.notna(acc) and pd.notna(cre) and acc.endswith(cre):
                act_allocation.at[idx, 'ACC'] = acc[:-len(cre)]
        # Ensure we have the required structure columns (accounting portfolio, cost or revenue element)
        if 'ACC' not in act_allocation.columns:
            print("❌ Error: 'accounting portfolio' column not found in actuarial data")
            return pd.DataFrame()
            
        if 'CRE' not in act_allocation.columns:
            print("❌ Error: 'cost or revenue element' column not found in actuarial data")
            return pd.DataFrame()
        
        if 'portfolio' not in act_allocation.columns:
            print("❌ Error: 'actuarial portfolio' column not found in actuarial data")
            return pd.DataFrame()
        
        print(f"📊 Processed actuarial data: {len(act_allocation)} rows")
        
        # Get all unique ACT portfolios from BT data
        bt_act_portfolios = set()
        if not bt_data.empty and 'Portfolio' in bt_data.columns:
            # Extract ACT portfolios from BT data (assuming Portfolio column contains ACT portfolios)
            for portfolio in bt_data['Portfolio'].unique():
                if pd.notna(portfolio):
                    bt_act_portfolios.add(str(portfolio))

        print(f"📊 Found {len(bt_act_portfolios)} unique ACT portfolios in BT data")

        # Get all unique ACT portfolios from actuarial data
        actuarial_act_portfolios = set(act_allocation['portfolio'].unique())

        # Initialize BT sum column as float to avoid dtype warning
        act_allocation['BT sum'] = 0.0

        # Update BT sum for existing ACT portfolios
        if not bt_data.empty:
            print(f"🔍 DEBUG: BT data columns: {list(bt_data.columns)}")
            print(f"🔍 DEBUG: ACT allocation columns: {list(act_allocation.columns)}")
            print(f"🔍 DEBUG: Sample BT data:\n{bt_data.head(3)}")
            print(f"🔍 DEBUG: Sample ACT allocation data:\n{act_allocation.head(3)}")
            
            updated_count = 0
            for act_portfolio in actuarial_act_portfolios:
                # Get all BT rows for this existing ACT portfolio
                bt_rows = bt_data[bt_data['Portfolio'] == act_portfolio]
                
                if not bt_rows.empty:
                    print(f"🔍 DEBUG: Found {len(bt_rows)} BT rows for portfolio {act_portfolio}")
                    
                    for _, bt_row in bt_rows.iterrows():
                        # Match with actuarial data on both ACT portfolio AND CRE
                        mask = (
                            (act_allocation['portfolio'] == act_portfolio) &
                            (act_allocation['CRE'] == bt_row['cost or revenue element'])
                        )
                        
                        matching_rows = act_allocation[mask]
                        if not matching_rows.empty:
                            # print(f"🔍 DEBUG: Updating {len(matching_rows)} rows for {act_portfolio}, CRE: {bt_row['cost or revenue element']}")
                            act_allocation.loc[mask, 'BT sum'] += bt_row['TRANSACTIONAMOUNT_FINAL']
                            updated_count += 1
                        else:
                            print(f"⚠️  DEBUG: No matching rows found for {act_portfolio}, CRE: {bt_row['cost or revenue element']}")

            print(f"✅ Updated BT sum for {updated_count} existing ACT portfolio combinations")

        # Find missing ACT portfolios (in BT but not in actuarial)
        missing_act_portfolios = bt_act_portfolios - actuarial_act_portfolios

        if missing_act_portfolios:
            print(f"⚠️  Found {len(missing_act_portfolios)} ACT portfolios in BT not in actuarial data")
            
            # Extract BT data for missing ACT portfolios
            missing_rows = []
            for act_portfolio in missing_act_portfolios:
                # Get all BT rows for this missing ACT portfolio
                bt_rows = bt_data[bt_data['Portfolio'] == act_portfolio]
                
                for _, bt_row in bt_rows.iterrows():
                    missing_rows.append({
                        'portfolio': act_portfolio,
                        'ACC': bt_row['accounting portfolio'],
                        'CRE': bt_row['cost or revenue element'], 
                        'יתרת פתיחה': 0,
                        'BT sum': bt_row['TRANSACTIONAMOUNT_FINAL']
                    })
            
            # Add missing rows to the result
            if missing_rows:
                missing_df = pd.DataFrame(missing_rows)
                act_allocation = pd.concat([act_allocation, missing_df], ignore_index=True)
                print(f"✅ Added {len(missing_rows)} rows for missing ACT portfolios")
        
        # Before merging with main_results, drop any existing 'ratio' column from act_allocation
        if 'ratio' in act_allocation.columns:
            act_allocation = act_allocation.drop(columns=['ratio'])

        # Add ratio column from main results
        if not main_results.empty and 'ratio' in main_results.columns:
            # Merge with main results to get ratio
            # Match on ACC (accounting portfolio) and CRE (cost or revenue element)
            main_results_subset = main_results[['accounting portfolio', 'cost or revenue element', 'ratio']].copy()

            # --- NEW DIAGNOSTIC ---
            print(f"🔍 ACT_ALLOC DEBUG: Columns in main_results (source of ratio): {main_results.columns.tolist()}")
            print(f"🔍 ACT_ALLOC DEBUG: Columns in act_allocation BEFORE merge: {act_allocation.columns.tolist()}")
            # --- END DIAGNOSTIC ---
            
            act_allocation = act_allocation.merge(
                main_results_subset,
                left_on=['ACC', 'CRE'],
                right_on=['accounting portfolio', 'cost or revenue element'],
                how='left'
            )

            # Diagnostic: Show which rows did not get a ratio from main_results
            missing_ratio_mask = act_allocation['ratio'].isna()
            if missing_ratio_mask.any():
                print("⚠️  The following ACT allocation rows did NOT find a matching (ACC, CRE) in main_results for ratio:")
                print(act_allocation.loc[missing_ratio_mask, ['portfolio', 'ACC', 'CRE', 'יתרת פתיחה', 'BT sum']])
                print(f"Total missing ratios: {missing_ratio_mask.sum()} out of {len(act_allocation)} rows")
            else:
                print("✅ All ACT allocation rows found a matching ratio in main_results.")


            # --- NEW DIAGNOSTIC ---
            print(f"🔍 ACT_ALLOC DEBUG: Columns in act_allocation AFTER merge: {act_allocation.columns.tolist()}")
            # --- END DIAGNOSTIC ---

            # Clean up merge columns
            if 'accounting portfolio' in act_allocation.columns:
                act_allocation = act_allocation.drop(columns=['accounting portfolio'])
            if 'cost or revenue element' in act_allocation.columns:
                act_allocation = act_allocation.drop(columns=['cost or revenue element'])

            # Ensure 'ratio' column exists and fill with 0 if missing
            if 'ratio' not in act_allocation.columns:
                print("⚠️  'ratio' column missing after merge, creating and filling with 0!")
                act_allocation['ratio'] = 0
            else:
                act_allocation['ratio'] = act_allocation['ratio'].fillna(0)

            print(f"✅ Added ratio column from main results (filled missing with 0)")
        else:
            # Add ratio column with 0 if main results not available
            if 'ratio' not in act_allocation.columns:
                act_allocation['ratio'] = 0
            print(f"⚠️  Main results not available, ratio column filled with 0")

        # Diagnostic: Check if ACT_allocation is empty after merge
        if act_allocation.empty:
            print("❗ DIAGNOSTIC: ACT_allocation DataFrame is EMPTY after merge! This usually means no matching keys between actuarial and BT/main results.")
        else:
            print(f"✅ ACT_allocation DataFrame has {len(act_allocation)} rows after merge.")
        

        # calculate profit as (OPENING BALANCE + BT)*ratio
        act_allocation['מורווח'] = (act_allocation['יתרת פתיחה'] + act_allocation['BT sum']) * act_allocation['ratio']

        # calculate closing balance as (OPENING BALANCE + BT) - מורווח
        act_allocation['יתרת סגירה'] = (act_allocation['יתרת פתיחה'] + act_allocation['BT sum']) - act_allocation['מורווח']

        # Final column order
        final_columns = ['portfolio', 'ACC', 'CRE', 'יתרת פתיחה', 'BT sum', 'ratio', 'מורווח', 'יתרת סגירה']
        act_allocation = act_allocation[final_columns].copy()
        
        print(f"✅ ACT_allocation sheet created: {len(act_allocation)} rows")
        return act_allocation
        
    except Exception as e:
        print(f"❌ Error processing ACT_allocation sheet: {e}")
        import traceback
        traceback.print_exc()
        return pd.DataFrame()


if __name__ == "__main__":
    main()
