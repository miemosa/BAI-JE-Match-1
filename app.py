#!/usr/bin/env python3
"""
BAI-JE Transaction Matcher Web Application
Upload bank transaction files and NetSuite data to get matched results
"""

from flask import Flask, render_template, request, send_file, jsonify, flash, redirect, url_for
import pandas as pd
import os
from pathlib import Path
import tempfile
import zipfile
from datetime import datetime
import json
from werkzeug.utils import secure_filename
import xml.etree.ElementTree as ET

app = Flask(__name__)
app.secret_key = 'your-secret-key-change-this'
app.config['MAX_CONTENT_LENGTH'] = 500 * 1024 * 1024  # 500MB max file size
app.config['UPLOAD_FOLDER'] = tempfile.gettempdir()

# Store mapping data in memory
MAPPING_FILE = Path(__file__).parent / "CC Accounts Mapping.xlsx"
mapping_data = None

def load_mapping():
    """Load CC Accounts Mapping from file"""
    global mapping_data
    if MAPPING_FILE.exists():
        mapping_data = pd.read_excel(MAPPING_FILE, engine='openpyxl')
        return True
    return False

def save_mapping(df):
    """Save CC Accounts Mapping to file"""
    global mapping_data
    df.to_excel(MAPPING_FILE, index=False, engine='openpyxl')
    mapping_data = df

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

def load_netsuite_file(file_path):
    """Load NetSuite file (handles both XML .xls and regular .xlsx)"""
    try:
        tree = ET.parse(file_path)
        root = tree.getroot()
        ns = {'ss': 'urn:schemas-microsoft-com:office:spreadsheet'}
        
        rows = root.findall('.//ss:Row', ns)
        
        # Find header row
        header_row_idx = None
        headers = []
        for idx in range(min(15, len(rows))):
            row = rows[idx]
            cells = row.findall('.//ss:Cell', ns)
            row_data = [cell.find('.//ss:Data', ns).text for cell in cells if cell.find('.//ss:Data', ns) is not None and cell.find('.//ss:Data', ns).text]
            if 'Document Number' in row_data:
                header_row_idx = idx
                headers = row_data
                break
        
        if header_row_idx is None:
            raise ValueError("Could not find header row")
        
        # Parse data
        data = []
        for idx in range(header_row_idx + 1, len(rows)):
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
        for skip in range(0, 10):
            df_test = pd.read_excel(file_path, engine='openpyxl', skiprows=skip, nrows=1)
            if 'Document Number' in df_test.columns:
                df = pd.read_excel(file_path, engine='openpyxl', skiprows=skip)
                break
        else:
            df = pd.read_excel(file_path, engine='openpyxl')
    
    return df

def process_files(netsuite_file, bank_files):
    """Process NetSuite and bank files to create matched output"""
    
    # Load mapping
    if mapping_data is None:
        raise ValueError("Mapping data not loaded")
    
    mapping_df = mapping_data.copy()
    
    # Allowed GL accounts
    allowed_gl_accounts = ['10068', '10069', '10071', '10504', '10513']
    
    # Build mappings
    bank_last4_to_gl = {}
    gl_to_desc = {}
    gl_to_bank_account_number = {}
    gl_to_bank_account_name = {}
    gl_to_origination_account_id = {}
    gl_to_bank = {}
    
    for _, row in mapping_df.iterrows():
        gl = row.get('GL Account')
        if pd.notna(gl):
            gl_str = str(int(float(gl)))
            
            bank_num = row.get('bank_account_number')
            if pd.notna(bank_num):
                last4 = str(bank_num)[-4:]
                bank_last4_to_gl[last4] = gl_str
                gl_to_bank_account_number[gl_str] = str(bank_num)
            
            desc = row.get('GL Account Description')
            if pd.notna(desc):
                gl_to_desc[gl_str] = str(desc)
            
            bank_acct = row.get('bank_account')
            if pd.notna(bank_acct):
                gl_to_bank_account_name[gl_str] = str(bank_acct)
                gl_to_bank[gl_str] = str(bank_acct).strip().lower()
            
            orig_id = row.get('origination account id')
            if pd.notna(orig_id):
                gl_to_origination_account_id[gl_str] = str(orig_id)
    
    # Load NetSuite
    netsuite_df = load_netsuite_file(netsuite_file)
    
    # Load and combine bank files
    bank_dfs = []
    skipped_files = []
    processed_files = []
    
    print(f"\n=== Processing {len(bank_files)} bank files ===")
    
    for bank_file in bank_files:
        filename = os.path.basename(bank_file)
        print(f"Checking file: {filename}")
        
        import re
        match = re.match(r'(\d{4})[\s_-]+', filename)
        if match:
            last4 = match.group(1)
            gl_account = bank_last4_to_gl.get(last4)
            print(f"  Last 4 digits: {last4} -> GL Account: {gl_account}")
            
            if gl_account and gl_account in allowed_gl_accounts:
                print(f"  ✓ Processing (GL {gl_account} is allowed)")
                bank_df = pd.read_excel(bank_file, engine='openpyxl')
                bank_df['source_gl_account'] = gl_account
                bank_dfs.append(bank_df)
                processed_files.append(f"{filename} (GL {gl_account})")
            else:
                reason = f"GL {gl_account} not in allowed list" if gl_account else "No GL mapping found"
                print(f"  ✗ Skipped: {reason}")
                skipped_files.append(f"{filename} - {reason}")
        else:
            print(f"  ✗ Filename doesn't match pattern ####-MM.YYYY.xlsx")
            skipped_files.append(f"{filename} - Invalid filename format")
    
    if not bank_dfs:
        error_msg = "No valid bank files found for the allowed GL accounts (10068, 10069, 10071, 10504, 10513).\n\n"
        if skipped_files:
            error_msg += "Skipped files:\n" + "\n".join(skipped_files)
        raise ValueError(error_msg)
    
    bank_df_combined = pd.concat(bank_dfs, ignore_index=True)
    
    # Process NetSuite
    ns = pd.DataFrame()
    ns['date'] = pd.to_datetime(netsuite_df['Date'], errors='coerce')
    ns['amount'] = netsuite_df['Amount'].apply(parse_amount)
    ns['gl_account'] = netsuite_df['Account (Line): Number'].apply(
        lambda x: str(int(float(x))) if pd.notna(x) and str(x).strip() != '' else ''
    )
    
    for col in netsuite_df.columns:
        if col not in ns.columns:
            ns[col] = netsuite_df[col]
    
    # Filter to allowed GL accounts
    ns = ns[ns['gl_account'].isin(allowed_gl_accounts)].copy()
    
    # Add mapping fields
    ns['GL Account Description'] = ns['gl_account'].map(gl_to_desc)
    ns['bank_account_number_mapped'] = ns['gl_account'].map(gl_to_bank_account_number)
    ns['bank_account_mapped'] = ns['gl_account'].map(gl_to_bank_account_name)
    ns['origination_account_id_mapped'] = ns['gl_account'].map(gl_to_origination_account_id)
    
    # Process Bank
    bank = pd.DataFrame()
    bank['date'] = pd.to_datetime(bank_df_combined['Bank Transaction Date'], errors='coerce')
    bank['amount'] = bank_df_combined['Signed Amount'].apply(parse_amount)
    bank['panda_bank_transaction_id'] = bank_df_combined['Panda Bank Transaction Id'].astype(str)
    bank['source_gl_account'] = bank_df_combined.get('source_gl_account', '')
    
    # Create match keys
    bank['date_str'] = bank['date'].dt.date.astype(str)
    bank['match_key'] = (
        bank['source_gl_account'].astype(str) + '|' +
        bank['date_str'] + '|' + 
        bank['amount'].astype(str)
    )
    bank_lookup = bank.groupby('match_key').first()
    
    # Match and extract
    bank_transaction_ids = []
    for idx, row in ns.iterrows():
        matched = False
        if pd.notna(row['date']) and pd.notna(row['amount']) and pd.notna(row['gl_account']):
            date_str = row['date'].date().strftime('%Y-%m-%d')
            match_key = f"{row['gl_account']}|{date_str}|{row['amount']}"
            
            if match_key in bank_lookup.index:
                bank_row = bank_lookup.loc[match_key]
                bank_transaction_ids.append(bank_row['panda_bank_transaction_id'])
                matched = True
        
        if not matched:
            bank_transaction_ids.append('')
    
    ns['bank transaction id'] = bank_transaction_ids
    ns['origination account id'] = ns['origination_account_id_mapped']
    
    # Format date
    if 'Date' in ns.columns:
        ns['Date'] = pd.to_datetime(ns['Date'], errors='coerce').dt.strftime('%-m/%-d/%y')
    
    # Remove helper columns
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
    
    # Add blank column
    ns['Accounting or Cash Entry'] = ''
    
    # Rename mapped columns
    if 'bank_account_number_mapped' in ns.columns:
        ns = ns.rename(columns={'bank_account_number_mapped': 'bank_account_number'})
    if 'bank_account_mapped' in ns.columns:
        ns = ns.rename(columns={'bank_account_mapped': 'bank_account'})
    
    # Reorder columns
    desired_order = [
        'bank transaction date', 'je number', 'je memo', 'GL Account Description',
        'Contract GL Account Description', 'Net USD Amount', 'Accounting or Cash Entry',
        'bank transaction id', 'bank_account_number', 'origination account id',
        'bank_account', 'GL account number'
    ]
    
    final_cols = [col for col in desired_order if col in ns.columns]
    remaining_cols = [col for col in ns.columns if col not in final_cols]
    final_cols.extend(remaining_cols)
    ns = ns[final_cols]
    
    return ns

@app.route('/')
def index():
    """Main page"""
    load_mapping()
    return render_template('index.html')

@app.route('/mapping')
def mapping():
    """Mapping editor page"""
    if mapping_data is None:
        load_mapping()
    
    if mapping_data is not None:
        mapping_json = mapping_data.to_dict('records')
        columns = mapping_data.columns.tolist()
    else:
        mapping_json = []
        columns = []
    
    return render_template('mapping.html', mapping=mapping_json, columns=columns)

@app.route('/api/mapping', methods=['GET', 'POST'])
def api_mapping():
    """API endpoint for mapping data"""
    if request.method == 'GET':
        if mapping_data is not None:
            return jsonify(mapping_data.to_dict('records'))
        return jsonify([])
    
    elif request.method == 'POST':
        try:
            data = request.json
            df = pd.DataFrame(data)
            save_mapping(df)
            return jsonify({'success': True, 'message': 'Mapping saved successfully'})
        except Exception as e:
            return jsonify({'success': False, 'error': str(e)}), 400

@app.route('/upload', methods=['POST'])
def upload():
    """Handle file uploads and processing"""
    try:
        # Check if files were uploaded
        if 'netsuite_file' not in request.files:
            return jsonify({'success': False, 'error': 'No NetSuite file uploaded'}), 400
        
        netsuite_file = request.files['netsuite_file']
        bank_files = request.files.getlist('bank_files')
        
        if not bank_files:
            return jsonify({'success': False, 'error': 'No bank files uploaded'}), 400
        
        # Save uploaded files temporarily
        temp_dir = tempfile.mkdtemp()
        
        netsuite_path = os.path.join(temp_dir, secure_filename(netsuite_file.filename))
        netsuite_file.save(netsuite_path)
        
        bank_paths = []
        for bank_file in bank_files:
            bank_path = os.path.join(temp_dir, secure_filename(bank_file.filename))
            bank_file.save(bank_path)
            bank_paths.append(bank_path)
        
        # Process files
        result_df = process_files(netsuite_path, bank_paths)
        
        # Extract period from NetSuite filename
        import re
        match = re.search(r'(\d{2})\.(\d{4})', netsuite_file.filename)
        if match:
            mm, yyyy = match.groups()
            period = f"{mm}.{yyyy}"
        else:
            period = datetime.now().strftime("%m.%Y")
        
        # Create output file with separate tabs per GL account
        output_filename = f"NetSuite_with_Bank_Info_{period}.xlsx"
        output_path = os.path.join(temp_dir, output_filename)
        
        # Calculate summary data
        summary_data = []
        gl_accounts = result_df['GL account number'].unique()
        
        # Find duplicates in bank transaction id
        duplicates_df = result_df[
            (result_df['bank transaction id'].notna()) & 
            (result_df['bank transaction id'] != '') &
            (result_df.duplicated(subset=['bank transaction id'], keep=False))
        ].copy()
        
        from openpyxl.styles import PatternFill
        from openpyxl.formatting.rule import Rule
        from openpyxl.styles.differential import DifferentialStyle
        
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            for gl_account in gl_accounts:
                if pd.notna(gl_account):
                    gl_data = result_df[result_df['GL account number'] == gl_account].copy()
                    sheet_name = str(int(float(gl_account)))[:31]
                    gl_data.to_excel(writer, sheet_name=sheet_name, index=False)
                    
                    # Apply conditional formatting to Column H (bank transaction id)
                    worksheet = writer.sheets[sheet_name]
                    
                    # Find column H (bank transaction id column)
                    bank_txn_col = None
                    for idx, col in enumerate(gl_data.columns, 1):
                        if col == 'bank transaction id':
                            bank_txn_col = idx
                            break
                    
                    if bank_txn_col:
                        # Get column letter
                        from openpyxl.utils import get_column_letter
                        col_letter = get_column_letter(bank_txn_col)
                        
                        # Apply conditional formatting for duplicates
                        red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
                        dxf = DifferentialStyle(fill=red_fill)
                        
                        # Create formula to check for duplicates
                        formula = f'COUNTIF(${col_letter}$2:${col_letter}${len(gl_data)+1},${col_letter}2)>1'
                        rule = Rule(type='expression', dxf=dxf, formula=[formula])
                        
                        # Apply to the range
                        worksheet.conditional_formatting.add(
                            f'{col_letter}2:{col_letter}{len(gl_data)+1}',
                            rule
                        )
                    
                    # Calculate summary for this GL account
                    matched_data = gl_data[gl_data['bank transaction id'].notna() & (gl_data['bank transaction id'] != '')]
                    bank_account = gl_data['bank_account'].iloc[0] if len(gl_data) > 0 and pd.notna(gl_data['bank_account'].iloc[0]) else 'N/A'
                    
                    # Calculate total amount - should already be numeric from extract_bank_info
                    print(f"\n=== Processing GL {sheet_name} ===")
                    print(f"Total rows: {len(gl_data)}")
                    
                    # Check if Net USD Amount column exists and sum it
                    if 'Net USD Amount' in gl_data.columns:
                        # Convert to numeric, coercing errors
                        amounts = pd.to_numeric(gl_data['Net USD Amount'], errors='coerce')
                        total_amount = amounts.sum()
                        print(f"Column type: {gl_data['Net USD Amount'].dtype}")
                        print(f"First 3 amounts: {gl_data['Net USD Amount'].head(3).tolist()}")
                        print(f"Sum: ${total_amount:,.2f}")
                    else:
                        print(f"ERROR: 'Net USD Amount' column not found!")
                        print(f"Available columns: {gl_data.columns.tolist()}")
                        total_amount = 0
                    
                    summary_data.append({
                        'gl_account': sheet_name,
                        'bank_account': bank_account,
                        'count': len(matched_data),
                        'total_amount': round(total_amount, 2)
                    })
            
            # Add Duplicates tab
            if len(duplicates_df) > 0:
                duplicates_df = duplicates_df.sort_values('bank transaction id')
                duplicates_df.to_excel(writer, sheet_name='Duplicates', index=False)
                
                # Apply conditional formatting to duplicates tab as well
                dup_worksheet = writer.sheets['Duplicates']
                bank_txn_col = None
                for idx, col in enumerate(duplicates_df.columns, 1):
                    if col == 'bank transaction id':
                        bank_txn_col = idx
                        break
                
                if bank_txn_col:
                    from openpyxl.utils import get_column_letter
                    col_letter = get_column_letter(bank_txn_col)
                    red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
                    dxf = DifferentialStyle(fill=red_fill)
                    formula = f'COUNTIF(${col_letter}$2:${col_letter}${len(duplicates_df)+1},${col_letter}2)>1'
                    rule = Rule(type='expression', dxf=dxf, formula=[formula])
                    dup_worksheet.conditional_formatting.add(
                        f'{col_letter}2:{col_letter}{len(duplicates_df)+1}',
                        rule
                    )
                
                print(f"\nFound {len(duplicates_df)} duplicate bank transaction IDs")
        
        # Create response with summary header
        response = send_file(
            output_path,
            as_attachment=True,
            download_name=output_filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
        # Add summary data as header
        import urllib.parse
        response.headers['X-Summary-Data'] = urllib.parse.quote(json.dumps(summary_data))
        
        return response
        
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500

if __name__ == '__main__':
    load_mapping()
    app.run(debug=True, host='0.0.0.0', port=5000)
