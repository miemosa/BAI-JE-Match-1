#!/usr/bin/env python3
"""
Extract Bank Transaction Information into NetSuite Data
Matches on Date + Amount + Account, then extracts bank transaction id and origination account id
"""

import pandas as pd
import xml.etree.ElementTree as ET
from pathlib import Path


def parse_amount(value):
    """Parse amount to 2 decimal float"""
    if pd.isna(value):
        return None
    try:
        if isinstance(value, (int, float)):
            return round(float(value), 2)
        s = str(value).replace('$', '').replace(',', '').strip()
        if s.startswith('(') and s.endswith(')'):
            return round(-float(s[1:-1]), 2)
        return round(float(s), 2)
    except:
        return None


def load_netsuite_xml(path):
    """Load NetSuite file (handles both XML .xls and regular .xlsx)"""
    print(f"Loading NetSuite: {path.name}")
    
    # Try XML parsing first
    try:
        tree = ET.parse(path)
        root = tree.getroot()
        ns = {'ss': 'urn:schemas-microsoft-com:office:spreadsheet'}
        
        rows = root.findall('.//ss:Row', ns)
        
        # Find header row
        headers = None
        header_idx = None
        for idx in range(min(15, len(rows))):
            row = rows[idx]
            cells = row.findall('.//ss:Cell', ns)
            row_data = [cell.find('.//ss:Data', ns).text for cell in cells if cell.find('.//ss:Data', ns) is not None and cell.find('.//ss:Data', ns).text]
            if 'Document Number' in row_data:
                headers = row_data
                header_idx = idx
                break
        
        # Parse data
        data = []
        for idx in range(header_idx + 1, len(rows)):
            row = rows[idx]
            cells = row.findall('.//ss:Cell', ns)
            row_data = [None] * len(headers)
            cell_idx = 0
            for cell in cells:
                index_attr = cell.get('{urn:schemas-microsoft-com:office:spreadsheet}Index')
                if index_attr:
                    cell_idx = int(index_attr) - 1
                if cell_idx < len(headers):
                    data_elem = cell.find('.//ss:Data', ns)
                    if data_elem is not None:
                        row_data[cell_idx] = data_elem.text
                cell_idx += 1
            data.append(row_data)
        
        df = pd.DataFrame(data, columns=headers)
    except:
        # Fall back to regular Excel reading
        # Try different skip rows to find the header
        for skip in range(0, 10):
            df_test = pd.read_excel(path, engine='openpyxl', skiprows=skip, nrows=1)
            if 'Document Number' in df_test.columns or 'document number' in str(df_test.columns).lower():
                df = pd.read_excel(path, engine='openpyxl', skiprows=skip)
                break
        else:
            # Default to no skip
            df = pd.read_excel(path, engine='openpyxl')
    
    print(f"  Loaded {len(df)} rows")
    return df


def load_bank_excel(path):
    """Load Bank Excel file"""
    print(f"Loading Bank: {path.name}")
    df = pd.read_excel(path, engine='openpyxl')
    print(f"  Loaded {len(df)} rows")
    return df


def load_mapping_excel(path):
    """Load CC Accounts Mapping"""
    print(f"Loading Mapping: {path.name}")
    df = pd.read_excel(path, engine='openpyxl')
    print(f"  Loaded {len(df)} rows")
    return df


def extract_bank_info(netsuite_df, bank_df, mapping_df):
    """
    Match NetSuite with Bank on Date + Amount + GL Account.
    Extract bank transaction id and origination account id where matched.
    Only process GL accounts: 10068, 10069, 10071, 10504, 10513
    """
    print("\nMatching and extracting...")
    print(f"NetSuite rows: {len(netsuite_df)}")
    print(f"Bank rows: {len(bank_df)}")
    
    # Filter to only process specific GL accounts
    allowed_gl_accounts = ['10068', '10069', '10071', '10504', '10513']
    
    # Build GL Account -> bank_account mapping
    gl_to_bank = {}
    for _, row in mapping_df.iterrows():
        gl = row.get('GL Account')
        bank_acct = row.get('bank_account')
        if pd.notna(gl) and pd.notna(bank_acct):
            gl_str = str(int(float(gl)))
            gl_to_bank[gl_str] = str(bank_acct).strip().lower()
    
    # Build GL Account -> GL Account Description, bank account number, origination account id mapping
    gl_to_desc = {}
    gl_to_bank_account_number = {}
    gl_to_bank_account_name = {}
    gl_to_origination_account_id = {}
    
    for _, row in mapping_df.iterrows():
        gl = row.get('GL Account')
        desc = row.get('GL Account Description')
        bank_acct_num = row.get('bank_account_number')
        bank_acct_name = row.get('bank_account')
        orig_acct_id = row.get('origination account id')
        
        if pd.notna(gl):
            gl_str = str(int(float(gl)))
            if pd.notna(desc):
                gl_to_desc[gl_str] = str(desc)
            if pd.notna(bank_acct_num):
                gl_to_bank_account_number[gl_str] = str(bank_acct_num)
            if pd.notna(bank_acct_name):
                gl_to_bank_account_name[gl_str] = str(bank_acct_name)
            if pd.notna(orig_acct_id):
                gl_to_origination_account_id[gl_str] = str(orig_acct_id)
    
    # Prepare NetSuite
    ns = pd.DataFrame()
    ns['date'] = pd.to_datetime(netsuite_df['Date'], errors='coerce')
    ns['amount'] = netsuite_df['Amount'].apply(parse_amount)
    ns['gl_account'] = netsuite_df['Account (Line): Number'].apply(
        lambda x: str(int(float(x))) if pd.notna(x) and str(x).strip() != '' else ''
    )
    ns['bank_account'] = ns['gl_account'].map(gl_to_bank)
    
    # Copy all original NetSuite columns
    for col in netsuite_df.columns:
        if col not in ns.columns:
            ns[col] = netsuite_df[col]
    
    # Filter to only process allowed GL accounts
    ns = ns[ns['gl_account'].isin(allowed_gl_accounts)].copy()
    print(f"Filtered to allowed GL accounts: {len(ns)} rows")
    
    # Add fields from mapping based on GL Account
    ns['GL Account Description'] = ns['gl_account'].map(gl_to_desc)
    ns['bank_account_number_mapped'] = ns['gl_account'].map(gl_to_bank_account_number)
    ns['bank_account_mapped'] = ns['gl_account'].map(gl_to_bank_account_name)
    ns['origination_account_id_mapped'] = ns['gl_account'].map(gl_to_origination_account_id)
    
    # Prepare Bank
    bank = pd.DataFrame()
    bank['date'] = pd.to_datetime(bank_df['Bank Transaction Date'], errors='coerce')
    bank['amount'] = bank_df['Signed Amount'].apply(parse_amount)
    bank['bank_account'] = bank_df['Bank Account'].astype(str).str.strip().str.lower()
    bank['panda_bank_transaction_id'] = bank_df['Panda Bank Transaction Id'].astype(str)
    bank['origination_account_id'] = bank_df['Origination Account Id'].astype(str)
    bank['source_gl_account'] = bank_df.get('source_gl_account', '')  # GL account from bank file
    bank['description'] = bank_df.get('Description', '').astype(str).str.upper()  # Bank description for secondary matching
    
    # Create match keys using GL account + date + amount
    bank['date_str'] = bank['date'].dt.date.astype(str)
    bank['match_key'] = (
        bank['source_gl_account'].astype(str) + '|' +
        bank['date_str'] + '|' + 
        bank['amount'].astype(str)
    )
    
    # Group by match key to identify duplicates
    bank_groups = bank.groupby('match_key')
    
    print(f"Bank transactions: {len(bank)}")
    print(f"Unique match keys: {len(bank_groups)}")
    
    def extract_reference_codes(text):
        """Extract reference codes from description text"""
        import re
        if pd.isna(text) or text == '':
            return set()
        text = str(text).upper()
        # Look for patterns like "REF=XXXX XXXXXXX XXXXXX" or "FED REF=XXXX XXXXXXX XXXXXX"
        codes = set()
        # Extract FED REF patterns
        fed_ref_matches = re.findall(r'FED REF[=\s]+([A-Z0-9\s]+?)(?:\s+\*\*|,|$)', text)
        for match in fed_ref_matches:
            codes.add(match.strip())
        # Extract YOUR REF patterns
        your_ref_matches = re.findall(r'YOUR REF[=\s]+([A-Z0-9]+)', text)
        for match in your_ref_matches:
            codes.add(match.strip())
        return codes
    
    # Match and extract using GL account + date + amount, with secondary description matching for duplicates
    bank_transaction_ids = []
    origination_account_ids = []
    
    for idx, row in ns.iterrows():
        if idx % 1000 == 0:
            print(f"  Matching progress: {idx}/{len(ns)}")
        
        matched = False
        
        if pd.notna(row['date']) and pd.notna(row['amount']) and pd.notna(row['gl_account']):
            date_str = row['date'].date().strftime('%Y-%m-%d')
            # Match key: GL account + date + amount
            match_key = f"{row['gl_account']}|{date_str}|{row['amount']}"
            
            if match_key in bank_groups.groups:
                candidates = bank.loc[bank_groups.groups[match_key]]
                
                # If only one match, use it
                if len(candidates) == 1:
                    bank_row = candidates.iloc[0]
                    bank_transaction_ids.append(bank_row['panda_bank_transaction_id'])
                    origination_account_ids.append(bank_row['origination_account_id'])
                    matched = True
                else:
                    # Multiple matches - use description matching
                    ns_memo = str(row.get('Memo', '')).upper() if 'Memo' in row else ''
                    ns_ref_codes = extract_reference_codes(ns_memo)
                    
                    best_match = None
                    max_common_codes = 0
                    
                    for _, candidate in candidates.iterrows():
                        bank_desc = candidate['description']
                        bank_ref_codes = extract_reference_codes(bank_desc)
                        
                        # Count common reference codes
                        common_codes = len(ns_ref_codes & bank_ref_codes)
                        
                        if common_codes > max_common_codes:
                            max_common_codes = common_codes
                            best_match = candidate
                    
                    if best_match is not None and max_common_codes > 0:
                        bank_transaction_ids.append(best_match['panda_bank_transaction_id'])
                        origination_account_ids.append(best_match['origination_account_id'])
                        matched = True
                    else:
                        # No reference code match, use first candidate
                        bank_row = candidates.iloc[0]
                        bank_transaction_ids.append(bank_row['panda_bank_transaction_id'])
                        origination_account_ids.append(bank_row['origination_account_id'])
                        matched = True
        
        if not matched:
            bank_transaction_ids.append('')
            origination_account_ids.append('')
    
    # Add extracted columns
    ns['bank transaction id'] = bank_transaction_ids
    # Use origination account id from mapping (not from bank transactions)
    ns['origination account id'] = ns['origination_account_id_mapped']
    
    # Format Date column as M/D/YY if it exists
    if 'Date' in ns.columns:
        ns['Date'] = pd.to_datetime(ns['Date'], errors='coerce').dt.strftime('%-m/%-d/%y')
    
    # Remove helper columns that were created for matching and unwanted columns
    columns_to_remove = ['date', 'amount', 'gl_account', 'bank_account', 'Type', 'Clr', 'Qty', 'Name', 'Account', 'origination_account_id_mapped']
    ns = ns.drop(columns=[col for col in columns_to_remove if col in ns.columns])
    
    # Rename columns
    rename_map = {
        'Date': 'bank transaction date',
        'Account (Line): Number': 'GL account number',
        'Document Number': 'je number',
        'Memo': 'je memo',
        'Split': 'Contract GL Account Description',
        'Amount': 'Net USD Amount'
    }
    ns = ns.rename(columns={k: v for k, v in rename_map.items() if k in ns.columns})
    
    # Add blank "Accounting or Cash Entry" column
    ns['Accounting or Cash Entry'] = ''
    
    # Rename mapped columns to final names
    if 'bank_account_number_mapped' in ns.columns:
        ns = ns.rename(columns={'bank_account_number_mapped': 'bank_account_number'})
    if 'bank_account_mapped' in ns.columns:
        ns = ns.rename(columns={'bank_account_mapped': 'bank_account'})
    
    # Reorder columns to match desired order
    desired_order = [
        'bank transaction date',
        'je number',
        'je memo',
        'GL Account Description',
        'Contract GL Account Description',
        'Net USD Amount',
        'Accounting or Cash Entry',
        'bank transaction id',
        'bank_account_number',
        'origination account id',
        'bank_account',
        'GL account number'
    ]
    
    # Only include columns that exist
    final_cols = [col for col in desired_order if col in ns.columns]
    # Add any remaining columns not in desired_order
    remaining_cols = [col for col in ns.columns if col not in final_cols]
    final_cols.extend(remaining_cols)
    
    ns = ns[final_cols]
    
    matched_count = sum(1 for x in bank_transaction_ids if x != '')
    print(f"  Total rows: {len(ns)}")
    print(f"  Matched: {matched_count}")
    print(f"  Unmatched (blank): {len(ns) - matched_count}")
    
    return ns


def main():
    work_dir = Path("/Users/mie.park/Desktop/cursor/Cash JE New")
    
    # Find NetSuite file (detect period automatically)
    netsuite_files = list(work_dir.glob("BAI-JE Transaction Details *.xlsx"))
    if not netsuite_files:
        netsuite_files = list(work_dir.glob("BAI-JE Transaction Details *.xls"))
    
    if not netsuite_files:
        print("Error: No NetSuite file found")
        return
    
    netsuite_file = netsuite_files[0]
    
    # Extract period from filename
    import re
    match = re.search(r'(\d{2})\.(\d{4})', netsuite_file.name)
    if match:
        mm, yyyy = match.groups()
        period = f"{mm}.{yyyy}"
    else:
        period = "unknown"
    
    # Find all bank files for this period
    bank_files = list(work_dir.glob(f"*- {period}.xlsx"))
    
    if not bank_files:
        print(f"Error: No bank files found for period {period}")
        return
    
    mapping_file = work_dir / "CC Accounts Mapping.xlsx"
    output_file = work_dir / f"NetSuite_with_Bank_Info_{period}.xlsx"
    
    print("="*80)
    print(f"Period: {period}")
    print(f"NetSuite file: {netsuite_file.name}")
    print(f"Found {len(bank_files)} bank file(s)")
    print("="*80)
    
    # Load files
    netsuite_df = load_netsuite_xml(netsuite_file)
    
    # Load mapping first to understand which bank accounts to process
    mapping_df = load_mapping_excel(mapping_file)
    
    # Create a mapping of last 4 digits to GL account
    bank_last4_to_gl = {}
    for _, row in mapping_df.iterrows():
        bank_num = row.get('bank_account_number')
        gl = row.get('GL Account')
        if pd.notna(bank_num) and pd.notna(gl):
            last4 = str(bank_num)[-4:]
            gl_str = str(int(float(gl)))
            bank_last4_to_gl[last4] = gl_str
    
    print(f"\nBank account mapping (last 4 digits -> GL account):")
    for last4, gl in bank_last4_to_gl.items():
        print(f"  {last4} -> {gl}")
    print("="*80)
    
    # Load and combine bank files, tagging each with its GL account
    bank_dfs = []
    for bank_file in bank_files:
        # Extract last 4 digits from filename
        import re
        match = re.match(r'(\d{4})\s*-', bank_file.name)
        if match:
            last4 = match.group(1)
            gl_account = bank_last4_to_gl.get(last4)
            
            if gl_account:
                bank_df = load_bank_excel(bank_file)
                # Tag with GL account for this bank file
                bank_df['source_gl_account'] = gl_account
                bank_dfs.append(bank_df)
                print(f"  Loaded {bank_file.name} -> GL {gl_account}: {len(bank_df)} transactions")
            else:
                print(f"  Skipped {bank_file.name} (no GL mapping found for {last4})")
    
    if not bank_dfs:
        print("Error: No bank files could be matched to GL accounts")
        return
    
    bank_df = pd.concat(bank_dfs, ignore_index=True)
    print(f"\nCombined {len(bank_df)} total bank transactions")
    print("="*80)
    
    # Extract bank info
    result_df = extract_bank_info(netsuite_df, bank_df, mapping_df)
    
    # Save with separate tabs per GL account number
    print(f"\nSaving to: {output_file.name}")
    
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        # Get unique GL account numbers
        gl_accounts = result_df['GL account number'].unique()
        
        for gl_account in gl_accounts:
            if pd.notna(gl_account):
                # Filter data for this GL account
                gl_data = result_df[result_df['GL account number'] == gl_account].copy()
                
                # Use GL account number as sheet name (Excel limits sheet names to 31 chars)
                sheet_name = str(int(float(gl_account))) if isinstance(gl_account, (int, float)) else str(gl_account)
                sheet_name = sheet_name[:31]  # Excel sheet name limit
                
                # Write to sheet
                gl_data.to_excel(writer, sheet_name=sheet_name, index=False)
                print(f"  Created sheet '{sheet_name}' with {len(gl_data)} rows")
    
    print("="*80)
    print("SUCCESS!")
    print("="*80)
    print(f"Total GL accounts: {len(gl_accounts)}")
    
    # Preview
    print("\nPreview (first 3 rows with matches):")
    matched = result_df[result_df['bank transaction id'] != '']
    if len(matched) > 0:
        cols_to_show = ['je number', 'bank transaction date', 'Net USD Amount', 'bank transaction id', 'origination account id']
        print(matched[cols_to_show].head(3).to_string())


if __name__ == "__main__":
    main()
