#!/usr/bin/env python3
"""
Aging Automation Script
- Parses Aging Excel files and extracts data for AP Account 30020
- Groups by Account Number, aggregates by Vendor+Document Number
- Creates formulas like =30+10 (sum of each vendor/doc group)
- Pastes into master file worksheets under specified date column
- Highlights the updated column
"""

import os
import shutil
from datetime import datetime, timedelta
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter


# ============================================================================
# CONFIGURATION
# ============================================================================

# Mapping of aging file prefixes to master file worksheet names
AGING_TO_WORKSHEET_MAP = {
    'ACG Holding': 'ACG HOLDING 010926',
    'AHB': 'AHB 010926',
    'ACG Design': 'ACG Design 010926',
    'ACG Development': 'ACG Development 010926',
    'ACG Financial': 'ACG Financial 010926',
    'APM': 'APM 010926',
    'ACH': 'ACH 010926',
}

# Column indices in aging files (1-indexed)
COL_VENDOR_NAME = 3      # Column C
COL_DOCUMENT_NUM = 5     # Column E
COL_ACCOUNT_NUM = 9      # Column I
COL_AP_ACCOUNT = 10      # Column J
COL_LINE_TOTAL = 18      # Column R

# AP Account to filter for
AP_ACCOUNT_FILTER = '30020'

# Highlight color for updated column (light green)
HIGHLIGHT_FILL = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")


# ============================================================================
# PARSING FUNCTIONS
# ============================================================================

def find_header_row(ws):
    """Find the header row in an aging file by looking for 'Vendor name' in column C."""
    for row in range(1, 20):
        val = ws.cell(row=row, column=COL_VENDOR_NAME).value
        if val and 'Vendor' in str(val):
            return row
    return None


def parse_aging_file(file_path):
    """
    Parse an aging Excel file and extract data for AP Account 30020.
    
    Returns:
        dict: {account_number: [(vendor_doc_key, amount), ...]}
              where vendor_doc_key is (vendor_name, document_number)
    """
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active
    
    header_row = find_header_row(ws)
    if not header_row:
        print(f"  Warning: Could not find header row in {file_path}")
        return {}
    
    # Collect all rows with AP Account = 30020
    data = defaultdict(list)
    
    for row in range(header_row + 1, ws.max_row + 1):
        ap_acct = ws.cell(row=row, column=COL_AP_ACCOUNT).value
        
        # Filter for AP Account 30020
        if ap_acct and str(ap_acct).strip() == AP_ACCOUNT_FILTER:
            account_num = ws.cell(row=row, column=COL_ACCOUNT_NUM).value
            vendor_name = ws.cell(row=row, column=COL_VENDOR_NAME).value
            doc_num = ws.cell(row=row, column=COL_DOCUMENT_NUM).value
            line_total = ws.cell(row=row, column=COL_LINE_TOTAL).value
            
            if account_num and line_total is not None:
                # Convert to proper types
                account_num = str(account_num).strip()
                vendor_name = str(vendor_name).strip() if vendor_name else ''
                doc_num = str(doc_num).strip() if doc_num else ''
                
                try:
                    amount = float(line_total)
                except (ValueError, TypeError):
                    continue
                
                # Store with vendor+doc as key for grouping
                vendor_doc_key = (vendor_name, doc_num)
                data[account_num].append((vendor_doc_key, amount))
    
    wb.close()
    return data


def aggregate_by_vendor_doc(account_data):
    """
    Aggregate amounts by vendor+document number for each account.
    
    Input: {account_number: [(vendor_doc_key, amount), ...]}
    Output: {account_number: {vendor_doc_key: total_amount, ...}}
    """
    result = {}
    
    for account_num, transactions in account_data.items():
        vendor_doc_totals = defaultdict(float)
        
        for vendor_doc_key, amount in transactions:
            vendor_doc_totals[vendor_doc_key] += amount
        
        result[account_num] = dict(vendor_doc_totals)
    
    return result


def create_formula_string(vendor_doc_totals):
    """
    Create a formula string like =30+10 from vendor/doc totals.
    
    Input: {vendor_doc_key: total_amount, ...}
    Output: "=30+10" or just the number if only one group
    """
    amounts = list(vendor_doc_totals.values())
    
    if not amounts:
        return None
    
    if len(amounts) == 1:
        # Single amount - just return the value (will be set as number, not formula)
        return amounts[0]
    
    # Multiple amounts - create formula
    # Round to 2 decimal places for display
    amount_strs = []
    for amt in amounts:
        if amt == int(amt):
            amount_strs.append(str(int(amt)))
        else:
            amount_strs.append(f"{amt:.2f}")
    
    formula = "=" + "+".join(amount_strs)
    return formula


def process_aging_data(account_data):
    """
    Process raw aging data into final format with formulas.
    
    Returns: {account_number: formula_or_value}
    """
    aggregated = aggregate_by_vendor_doc(account_data)
    
    result = {}
    for account_num, vendor_doc_totals in aggregated.items():
        formula = create_formula_string(vendor_doc_totals)
        if formula is not None:
            result[account_num] = formula
    
    return result


# ============================================================================
# MASTER FILE FUNCTIONS
# ============================================================================

def find_date_column(ws, target_date, date_row=None):
    """
    Find the column containing the target date.
    Handles both actual dates and formula-based dates.
    Searches multiple rows if date_row is not specified.
    
    Returns: (column number, date_row) or (None, None) if not found
    """
    # If date_row not specified, search rows 4-7 for dates
    rows_to_check = [date_row] if date_row else [5, 6, 4, 7]
    
    for check_row in rows_to_check:
        # Find the first date column in this row
        base_col = None
        base_date = None
        
        for col in range(1, min(20, ws.max_column + 1)):
            cell = ws.cell(row=check_row, column=col)
            if isinstance(cell.value, datetime):
                # Check if it's a reasonable date (year > 2020)
                if cell.value.year > 2020:
                    base_col = col
                    base_date = cell.value
                    break
        
        if base_date:
            # Calculate which column the target date would be in
            # Dates are weekly
            days_diff = (target_date - base_date).days
            
            if days_diff >= 0 and days_diff % 7 == 0:
                weeks = days_diff // 7
                target_col = base_col + weeks
                
                # Verify it's not past the "Total" column
                total_cell = ws.cell(row=check_row, column=target_col)
                if total_cell.value != 'Total':
                    return target_col, check_row
            
            # Also check if target date is before base date (shouldn't happen but just in case)
            if days_diff < 0:
                continue
    
    # Fallback: scan all columns in all candidate rows for exact date match
    for check_row in rows_to_check:
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=check_row, column=col)
            if isinstance(cell.value, datetime):
                if cell.value.date() == target_date.date():
                    return col, check_row
    
    return None, None


def find_account_rows(ws, start_row=7):
    """
    Find all account number rows, searching columns A, B, and C.
    Starts after "Uses:" row (if found) and stops at "Total Uses" row.
    
    Returns: {account_number: row_number}
    """
    account_rows = {}
    in_uses_section = False
    uses_found = False
    
    # First pass: look for "Uses:" section marker
    for row in range(start_row, ws.max_row + 1):
        for col in range(1, 5):  # Check columns A-D
            val = ws.cell(row=row, column=col).value
            if val and 'Uses' in str(val) and 'Total' not in str(val):
                in_uses_section = True
                uses_found = True
                break
        if uses_found:
            break
    
    # If no "Uses:" section found, start from beginning
    if not uses_found:
        in_uses_section = True
    
    # Second pass: find account numbers
    for row in range(start_row, ws.max_row + 1):
        # Check for "Total Uses" to stop
        for col in range(1, 5):
            val = ws.cell(row=row, column=col).value
            if val and 'Total Uses' in str(val):
                return account_rows
        
        # Check for "Uses:" marker to start
        if not in_uses_section:
            for col in range(1, 5):
                val = ws.cell(row=row, column=col).value
                if val and 'Uses' in str(val) and 'Total' not in str(val):
                    in_uses_section = True
                    break
            continue
        
        # Look for account numbers in columns A, B, C
        for col in [2, 3, 1]:  # Prefer B, then C, then A
            val = ws.cell(row=row, column=col).value
            if val:
                account_num = str(val).strip()
                # Account numbers are typically 5 digits
                if account_num.isdigit() and len(account_num) == 5:
                    account_rows[account_num] = row
                    break
    
    return account_rows


def update_master_worksheet(ws, extracted_data, target_date, date_row=None):
    """
    Update the master worksheet with extracted aging data.
    
    Args:
        ws: Worksheet object
        extracted_data: {account_number: formula_or_value}
        target_date: datetime object for the target date
        date_row: Row number containing dates (auto-detected if None)
    
    Returns: (updated_count, target_column, not_found_accounts)
    """
    # Find the target date column
    target_col, found_date_row = find_date_column(ws, target_date, date_row)
    
    if not target_col:
        print(f"  Error: Could not find date {target_date.strftime('%m/%d/%Y')}")
        return 0, None, list(extracted_data.keys())
    
    print(f"  Found date {target_date.strftime('%m/%d/%Y')} in column {get_column_letter(target_col)}")
    
    # Find account number rows
    account_rows = find_account_rows(ws)
    print(f"  Found {len(account_rows)} account numbers in worksheet")
    
    updated_count = 0
    not_found = []
    
    for account_num, formula_or_value in extracted_data.items():
        if account_num in account_rows:
            row = account_rows[account_num]
            cell = ws.cell(row=row, column=target_col)
            
            # Set the value (formula or number)
            cell.value = formula_or_value
            
            # Apply number format if it's a number
            if isinstance(formula_or_value, (int, float)):
                cell.number_format = '#,##0.00'
            
            updated_count += 1
            print(f"    Row {row}: Account {account_num} -> {formula_or_value}")
        else:
            not_found.append(account_num)
    
    return updated_count, target_col, not_found


def highlight_column(ws, col, start_row=7, end_row=None):
    """Highlight the entire column with yellow fill."""
    if end_row is None:
        # Find the "Total Uses" row
        for row in range(start_row, ws.max_row + 1):
            b_val = ws.cell(row=row, column=2).value
            if b_val and 'Total Uses' in str(b_val):
                end_row = row
                break
        if end_row is None:
            end_row = ws.max_row
    
    for row in range(start_row, end_row + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HIGHLIGHT_FILL


# ============================================================================
# INTERMEDIATE WORKSHEET FUNCTIONS
# ============================================================================

def create_extracted_data_sheet(wb, sheet_name, extracted_data):
    """
    Create an intermediate worksheet with extracted account numbers and amounts.
    
    Args:
        wb: Workbook object
        sheet_name: Name for the new sheet (e.g., "Extracted Data")
        extracted_data: {account_number: formula_or_value}
    """
    # Remove existing sheet if present
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    
    # Create new sheet
    ws = wb.create_sheet(title=sheet_name)
    
    # Headers
    header_font = Font(bold=True)
    ws['A1'] = "Account Number"
    ws['B1'] = "Amount"
    ws['A1'].font = header_font
    ws['B1'].font = header_font
    
    # Data
    for idx, (account_num, formula_or_value) in enumerate(sorted(extracted_data.items()), 2):
        ws.cell(row=idx, column=1, value=int(account_num) if account_num.isdigit() else account_num)
        ws.cell(row=idx, column=2, value=formula_or_value)
        if isinstance(formula_or_value, (int, float)):
            ws.cell(row=idx, column=2).number_format = '#,##0.00'
    
    # Adjust column widths
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 20
    
    return ws


# ============================================================================
# MAIN PROCESSING FUNCTION
# ============================================================================

def process_aging_files(master_path, aging_files, target_date, output_path=None):
    """
    Main processing function for aging automation.
    
    Args:
        master_path: Path to the master Excel file
        aging_files: Dict mapping aging file paths to their type (e.g., 'ACG Holding')
        target_date: datetime object for the target date
        output_path: Optional output path (defaults to overwriting master)
    
    Returns:
        dict with processing results
    """
    # Create backup
    backup_path = master_path.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
    shutil.copy2(master_path, backup_path)
    print(f"Backup created: {backup_path}")
    
    # Load master workbook
    wb = openpyxl.load_workbook(master_path)
    
    results = {
        'backup_path': backup_path,
        'files_processed': [],
        'total_updated': 0,
        'not_found_accounts': [],
    }
    
    for aging_file_path, aging_type in aging_files.items():
        print(f"\n{'='*60}")
        print(f"Processing: {os.path.basename(aging_file_path)}")
        print(f"{'='*60}")
        
        # Find corresponding worksheet in master file
        worksheet_name = AGING_TO_WORKSHEET_MAP.get(aging_type)
        if not worksheet_name:
            print(f"  Warning: No worksheet mapping for '{aging_type}'")
            continue
        
        if worksheet_name not in wb.sheetnames:
            print(f"  Warning: Worksheet '{worksheet_name}' not found in master file")
            continue
        
        # Step 1: Parse aging file
        print(f"\nStep 1: Parsing aging file...")
        raw_data = parse_aging_file(aging_file_path)
        print(f"  Found {len(raw_data)} account numbers with AP Account {AP_ACCOUNT_FILTER}")
        
        if not raw_data:
            print(f"  No data to process for {aging_type}")
            continue
        
        # Step 2: Process and create formulas
        print(f"\nStep 2: Processing data and creating formulas...")
        extracted_data = process_aging_data(raw_data)
        print(f"  Processed {len(extracted_data)} accounts")
        
        # Show sample data
        for acct, formula in list(extracted_data.items())[:3]:
            print(f"    Account {acct}: {formula}")
        if len(extracted_data) > 3:
            print(f"    ... and {len(extracted_data) - 3} more")
        
        # Step 3: Create intermediate worksheet in aging file (optional)
        print(f"\nStep 3: Creating extracted data worksheet...")
        aging_wb = openpyxl.load_workbook(aging_file_path)
        create_extracted_data_sheet(aging_wb, "Extracted Data", extracted_data)
        aging_wb.save(aging_file_path)
        aging_wb.close()
        print(f"  Created 'Extracted Data' sheet in {os.path.basename(aging_file_path)}")
        
        # Step 4 & 5: Update master worksheet
        print(f"\nStep 4-5: Updating master worksheet '{worksheet_name}'...")
        ws = wb[worksheet_name]
        updated_count, target_col, not_found = update_master_worksheet(ws, extracted_data, target_date)
        
        # Highlight the updated column
        if target_col:
            highlight_column(ws, target_col)
            print(f"  Highlighted column {get_column_letter(target_col)}")
        
        results['files_processed'].append({
            'file': os.path.basename(aging_file_path),
            'type': aging_type,
            'worksheet': worksheet_name,
            'accounts_extracted': len(extracted_data),
            'accounts_updated': updated_count,
            'accounts_not_found': not_found,
        })
        results['total_updated'] += updated_count
        results['not_found_accounts'].extend([(aging_type, acct) for acct in not_found])
        
        print(f"\n  Updated {updated_count} cells")
        if not_found:
            print(f"  Accounts not found in worksheet: {not_found}")
    
    # Save master workbook
    save_path = output_path or master_path
    wb.save(save_path)
    print(f"\nMaster file saved: {save_path}")
    
    return results


# ============================================================================
# MAIN EXECUTION
# ============================================================================

if __name__ == '__main__':
    import sys
    
    # Default paths
    base_dir = os.path.dirname(os.path.abspath(__file__))
    aging_dir = os.path.join(base_dir, 'Aging')
    master_file = os.path.join(base_dir, 'AP Approval 010926.xlsx')
    
    # Target date (for now, hardcoded - will be from UI later)
    target_date = datetime(2026, 1, 23)
    
    print("=" * 60)
    print("AGING AUTOMATION SCRIPT")
    print("=" * 60)
    print(f"\nMaster file: {master_file}")
    print(f"Aging folder: {aging_dir}")
    print(f"Target date: {target_date.strftime('%m/%d/%Y')}")
    
    # Check files exist
    if not os.path.exists(master_file):
        print(f"ERROR: Master file not found: {master_file}")
        sys.exit(1)
    
    if not os.path.exists(aging_dir):
        print(f"ERROR: Aging folder not found: {aging_dir}")
        sys.exit(1)
    
    # Find aging files and map to types
    aging_files = {}
    for filename in os.listdir(aging_dir):
        if filename.endswith('.xlsx') and not filename.startswith('~$'):
            file_path = os.path.join(aging_dir, filename)
            
            # Determine type from filename
            for aging_type in AGING_TO_WORKSHEET_MAP.keys():
                if aging_type.replace(' ', '').lower() in filename.replace(' ', '').replace('_', '').lower():
                    aging_files[file_path] = aging_type
                    break
    
    print(f"\nFound {len(aging_files)} aging files:")
    for path, atype in aging_files.items():
        print(f"  - {os.path.basename(path)} -> {atype}")
    
    # Process
    result = process_aging_files(master_file, aging_files, target_date)
    
    # Summary
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    print(f"Backup created: {result['backup_path']}")
    print(f"Total cells updated: {result['total_updated']}")
    print(f"\nFiles processed:")
    for file_info in result['files_processed']:
        print(f"  - {file_info['file']}")
        print(f"    Worksheet: {file_info['worksheet']}")
        print(f"    Accounts extracted: {file_info['accounts_extracted']}")
        print(f"    Accounts updated: {file_info['accounts_updated']}")
        if file_info['accounts_not_found']:
            print(f"    Not found: {file_info['accounts_not_found']}")
