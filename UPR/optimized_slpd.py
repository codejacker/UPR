"""
Optimized SLPD processing module with multithreading support
"""

import pandas as pd
import numpy as np
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Dict, Set, Optional
import threading
import csv

import csv
import pandas as pd

def detect_file_structure(file_path, max_rows=20):
    """
    Detect file structure by finding row with maximum non-null values
    
    Returns:
        tuple: (delimiter, header_row, file_type)
    """
    file_path = str(file_path)
    
    if file_path.endswith(('.xlsx', '.xls')):
        # For Excel files
        try:
            # Read without header to analyze all rows equally
            df_raw = pd.read_excel(file_path, header=None, nrows=max_rows)
            
            # Count non-null values in each row
            non_null_counts = []
            for idx in range(len(df_raw)):
                row = df_raw.iloc[idx]
                non_null_count = row.notna().sum()
                non_null_counts.append((idx, non_null_count))
            
            # Find row with maximum non-null values
            #header_row = max(non_null_counts, key=lambda x: x[1])[0]
            
            # Additional check: if multiple rows have same max count, 
            # prefer the first one (likely the header)
            max_count = max(non_null_counts, key=lambda x: x[1])[1]
            for idx, count in non_null_counts:
                if count == max_count:
                    header_row = idx
                    break
            
            return None, header_row, 'excel'
            
        except Exception as e:
            print(f"Error reading Excel: {e}")
            return None, 0, 'excel'
            
    else:
        # For CSV files, your existing code works
        file_type = 'csv'
        
        # Detect delimiter and header
        with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
            lines = [f.readline().strip() for _ in range(max_rows)]
        
        # Detect delimiter
        sample_text = '\n'.join(lines[:5])
        try:
            sniffer = csv.Sniffer()
            dialect = sniffer.sniff(sample_text, delimiters=';,\t|')
            delimiter = dialect.delimiter
            
            return {
                'file_type': 'csv',
                'delimiter': delimiter,
                'sample_lines': lines,
                'sample_text': sample_text
            }
            
        except Exception as e:
            print(f"Error detecting CSV structure: {e}")
            # Default to comma
            return {
                'file_type': 'csv',
                'delimiter': ',',
                'sample_lines': lines,
                'sample_text': sample_text
            }

def process_slpd_chunk(chunk_data: pd.DataFrame, 
                      portfolio_mapping: Dict[str, str], 
                      valid_accounting_portfolios: Optional[Set[str]] = None) -> pd.DataFrame:
    """
    Process a chunk of SLPD data (thread-safe function)
    MODIFIED: Only process ACC_ portfolios, ignore ACT_ portfolios
    """
    # Extract Portfolio, cost element, Amount, GL_Description columns
    processed_chunk = chunk_data.copy() 
    
    # ONLY process ACC_ portfolios - ignore ACT_ portfolios completely
    acc_portfolios_mask = processed_chunk['Portfolio'].str.startswith('ACC_')
    
    print(f"🔍 SLPD chunk analysis:")
    print(f"  Total rows: {len(processed_chunk)}")
    print(f"  ACC_ portfolios: {acc_portfolios_mask.sum()}")
    print(f"  ACT_ portfolios: {processed_chunk['Portfolio'].str.startswith('ACT_').sum()} (will be ignored)")
    print(f"  Other portfolios: {len(processed_chunk) - acc_portfolios_mask.sum() - processed_chunk['Portfolio'].str.startswith('ACT_').sum()}")
    
    # Filter to only ACC_ portfolios
    processed_chunk = processed_chunk[acc_portfolios_mask].copy()
    
    if processed_chunk.empty:
        print("⚠️  No ACC_ portfolios found in this chunk")
        return pd.DataFrame()
    
    # For ACC_ portfolios, use the portfolio name directly as accounting portfolio
    processed_chunk['accounting portfolio'] = processed_chunk['Portfolio']
    
    # Filter by valid accounting portfolios if provided
    if valid_accounting_portfolios:
        valid_mask = processed_chunk['accounting portfolio'].isin(valid_accounting_portfolios)
        processed_chunk = processed_chunk[valid_mask]
        print(f"  After filtering by valid acc portfolios: {len(processed_chunk)} rows")
    
    # Remove rows with no accounting portfolio (shouldn't happen with ACC_ portfolios)
    processed_chunk = processed_chunk[processed_chunk['accounting portfolio'].notna()]
    
    # Group by accounting portfolio and cost element
    if not processed_chunk.empty:
        aggregated = processed_chunk.groupby(['accounting portfolio', 'cost or revenue element'])['Amount'].sum().reset_index()
        print(f"  Final aggregated combinations: {len(aggregated)}")
        return aggregated
    else:
        return pd.DataFrame()

def process_slpd_sheet_multithreaded(slpd_path: str,
                                    portfolio_mapping: Dict[str, str],
                                    valid_accounting_portfolios: Optional[Set[str]] = None,
                                    num_threads: int = 4,
                                    eps_max_year: Optional[int] = None) -> pd.DataFrame:

    """
    Process SLPD file with multithreading for faster performance
    
    Args:
        slpd_path: Path to SLPD Excel file
        portfolio_mapping: Portfolio to accounting portfolio mapping
        valid_accounting_portfolios: Set of valid accounting portfolios
        num_threads: Number of threads to use
    
    Returns:
        Aggregated SLPD data
    """
    print(f"🚀 Processing SLPD with {num_threads} threads...")
    try:
        delimiter, header_row, file_type = detect_file_structure(slpd_path)
        print(f"Detected: delimiter='{delimiter}', header_row={header_row}, type={file_type}")
        
        if file_type == 'excel':
            xl_file = pd.ExcelFile(slpd_path)
            if 'SLPD' in xl_file.sheet_names:
                slpd_df = pd.read_excel(slpd_path, sheet_name='SLPD', header=header_row)
            else:
                # Try to find SLPD sheet case-insensitively
                slpd_sheet = next((s for s in xl_file.sheet_names if 'SLPD' in s.upper()), xl_file.sheet_names[0])
                slpd_df = pd.read_excel(slpd_path, sheet_name=slpd_sheet, header=header_row)
        else:
            # Assuming detect_file_structure for CSV now returns a dict
            structure_info = detect_file_structure(slpd_path)
            if structure_info['file_type'] == 'csv':
                delimiter = structure_info['delimiter']
                # If header_row is not returned by detect_file_structure for CSV, you might need to infer it or assume 0
                # For simplicity, assuming detect_file_structure still returns header_row for CSV or you'll handle it.
                # If detect_file_structure changes for CSV, adjust this part.
                slpd_df = pd.read_csv(slpd_path, sep=delimiter, header=0) # Assuming header=0 for CSV if not explicitly detected
            else:
                print("❌ Unsupported file type for SLPD processing.")
                return pd.DataFrame()
            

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
            print("❌ Missing required columns in SLPD")
            return pd.DataFrame()
        
        # Extract and clean data
        slpd_clean = slpd_df[[portfolio_col, cost_element_col, amount_col, gl_description_col]].dropna()
        slpd_clean.columns = ['Portfolio', 'cost or revenue element', 'Amount', 'GL_Description']
        
         # YEAR FILTERING: Filter SLPD by posting date year matching EPS max year
        if eps_max_year is not None:
            # Look for posting date column in original SLPD data
            posting_date_col = None
            for col in slpd_df.columns:
                col_str = str(col).lower()
                if ('posting' in col_str and 'date' in col_str) or 'posting_date' in col_str:
                    posting_date_col = col
                    break

            if posting_date_col is not None:
                print(f"🔍 Found posting date column: {posting_date_col}")

                # Extract posting dates and add to clean data
                slpd_clean['posting_date_raw'] = slpd_df[posting_date_col]

                # Convert posting date to datetime and extract year
                slpd_clean['posting_date_parsed'] = pd.to_datetime(slpd_clean['posting_date_raw'], errors='coerce')
                slpd_clean['posting_year'] = slpd_clean['posting_date_parsed'].dt.year

                # Filter by matching year
                before_year_filter = len(slpd_clean)
                slpd_clean = slpd_clean[slpd_clean['posting_year'] == eps_max_year]
                after_year_filter = len(slpd_clean)

                print(f"📊 YEAR FILTER: Filtered SLPD by posting year {eps_max_year}: {before_year_filter} → {after_year_filter} rows")

                # Clean up temporary columns
                slpd_clean = slpd_clean.drop(columns=['posting_date_raw', 'posting_date_parsed', 'posting_year'])

            else:
                print(f"⚠️  WARNING: No posting date column found in SLPD columns: {list(slpd_df.columns)}")
                print(f"⚠️  Year filtering skipped - processing all SLPD data")
        else:
            print(f"⚠️  No EPS max year provided - processing all SLPD data")


        # --- NEW/MODIFIED FILTERING LOGIC ---
        # Filter out ACT_ portfolios right at the start, only keep ACC_ and other non-ACT_ (which will be handled by process_slpd_chunk)
        initial_rows = len(slpd_clean)
        slpd_clean = slpd_clean[~slpd_clean['Portfolio'].str.startswith('ACT_')].copy()
        print(f"📊 Initial filtering: Dropped {initial_rows - len(slpd_clean)} rows starting with 'ACT_'. Remaining: {len(slpd_clean)} rows.")
        # --- END NEW/MODIFIED FILTERING LOGIC ---

        # Apply GL Description filter
        allowed_gl_descriptions = [
            "LRC UPR - PAA",
            "ARC UPR RE PAA",
            "LRC DAC - PAA", 
            "ARC DAC commissions RE PAA"
        ]
        
        before_gl_filter = len(slpd_clean)
        slpd_gl_filtered = slpd_clean[slpd_clean['GL_Description'].isin(allowed_gl_descriptions)].copy()
        print(f"📊 Step 2 - GL filtering: {before_gl_filter} → {len(slpd_gl_filtered)} rows (filtered out {before_gl_filter - len(slpd_gl_filtered)} rows)")
        
        if len(slpd_gl_filtered) == 0:
            print("❌ No rows survived GL filtering")
            return pd.DataFrame()
        
        # Step 3: Apply CRE filtering - ONLY KEEP REQUIRED CREs
        required_cres = [
            'Z1010', 'Z1050', 'Z1060', 'Z3100', 'Z5000', 'ZR101', 'ZR109'
        ]

        

        # Convert to uppercase for case-insensitive matching
        required_cres_upper = [cre.upper() for cre in required_cres]
        slpd_gl_filtered['cost or revenue element upper'] = slpd_gl_filtered['cost or revenue element'].str.upper()
        
        # Show what CREs we have before filtering
        unique_cres_before = slpd_gl_filtered['cost or revenue element'].unique()
        print(f"🔍 DEBUG: CREs in SLPD before CRE filtering: {sorted(unique_cres_before)}")
        
#=============================================================================================================================
        # # Convert cre to zr109
        # convert_cres = {'ZI0004': 'ZR109'}

        # converted_cres = slpd_gl_filtered['cost or revenue element upper'].replace(convert_cres, regex=True) 
        # # conved_cre = slpd_gl_filtered['cost or revenue element upper'].str.replace(cnov_cre, 'ZR109', regex=False)
        # # conv_cre = slpd_gl_filtered[slpd_gl_filtered['cost or revenue element upper'] == cnov_cre.upper()]
        # # after = slpd_gl_filtered[slpd_gl_filtered['cost or revenue element upper'] == conv_cre] == 'ZR109'
        # slpd_gl_filtered['cost or revenue element upper'] = converted_cres
        # slpd_gl_filtered['cost or revenue element'] = converted_cres 
        
#===============================================================================================================================
        # Apply CRE filter
        before_cre_filter = len(slpd_gl_filtered)
        slpd_cre_filtered = slpd_gl_filtered[
            slpd_gl_filtered['cost or revenue element upper'].isin(required_cres_upper)
        ].copy()
        
        # Drop the helper column
        slpd_filtered = slpd_cre_filtered.drop(columns=['cost or revenue element upper'])
        
        after_cre_filter = len(slpd_cre_filtered)
        print(f"📊 Step 3 - CRE filtering: {before_cre_filter} → {after_cre_filter} rows (filtered out {before_cre_filter - after_cre_filter} rows)")
        
        # Show what CREs survived
        surviving_cres = slpd_cre_filtered['cost or revenue element'].unique()
        print(f"🔍 DEBUG: CREs that survived filtering: {sorted(surviving_cres)}")
        
        # Show what was filtered out
        filtered_out_cres = set(unique_cres_before) - set(surviving_cres)
        if filtered_out_cres:
            print(f"🔍 DEBUG: CREs that were filtered out: {sorted(filtered_out_cres)}")
        
        # Show required vs found CREs
        found_cres_upper = [cre.upper() for cre in surviving_cres]
        missing_required_cres = set(required_cres_upper) - set(found_cres_upper)
        if missing_required_cres:
            print(f"⚠️  WARNING: Required CREs not found in SLPD: {sorted(missing_required_cres)}")
        
        if len(slpd_cre_filtered) == 0:
            print("❌ No rows survived CRE filtering")
            return pd.DataFrame()

        # Apply -1 multiplier
        slpd_filtered['Amount'] = slpd_filtered['Amount'] * -1
        
        # Split data into chunks for parallel processing
        chunk_size = max(1000, len(slpd_filtered) // (num_threads * 2))  # Ensure reasonable chunk size
        chunks = [slpd_filtered[i:i+chunk_size] for i in range(0, len(slpd_filtered), chunk_size)]
        
        print(f"📦 Split into {len(chunks)} chunks for processing")
        
        # Process each portfolio group in parallel
        def process_portfolio_group(portfolio, group_data):
            """Process a single portfolio's data"""
            if portfolio.startswith('ACC_'):
                accounting_portfolio = portfolio
            elif portfolio.startswith('ACT_'):
                accounting_portfolio = portfolio_mapping.get(portfolio)
            else:
                accounting_portfolio = None
            
            if accounting_portfolio and (not valid_accounting_portfolios or 
                                       accounting_portfolio in valid_accounting_portfolios):
                result = group_data.groupby('cost or revenue element')['Amount'].sum().reset_index()
                result['accounting portfolio'] = accounting_portfolio
                return result
            return pd.DataFrame()
        
        # Process portfolio groups in parallel
        results = []
        with ThreadPoolExecutor(max_workers=num_threads) as executor:
            futures = { executor.submit(process_portfolio_group, portfolio, group): portfolio 
                       for portfolio, group in slpd_filtered.groupby('Portfolio')}
            
            for future in as_completed(futures):
                portfolio = futures[future]
                try:
                    result = future.result()
                    if not result.empty:
                        results.append(result)
                except Exception as e:
                    print(f"❌ Error processing portfolio {portfolio}: {e}")
        
        # Combine and finalize
        if results:
            combined = pd.concat(results, ignore_index=True)
            final_aggregated = combined.groupby(['accounting portfolio', 'cost or revenue element'])['Amount'].sum().reset_index()
            final_aggregated.columns = ['accounting portfolio', 'cost or revenue element', 'OPENING BALANCE (SLPD)']
            return final_aggregated
        
        return pd.DataFrame()
        
    except Exception as e:
        print(f"❌ Error in portfolio group processing: {e}")
        return pd.DataFrame()

def optimize_portfolio_mapping_lookup(portfolio_mapping: Dict[str, str]) -> Dict[str, str]:
    """
    Optimize portfolio mapping for faster lookups
    Convert to a more efficient data structure if needed
    """
    # For very large mappings, consider using a more efficient structure
    if len(portfolio_mapping) > 10000:
        # Could implement a trie or other optimized structure here
        pass
    
    return portfolio_mapping
