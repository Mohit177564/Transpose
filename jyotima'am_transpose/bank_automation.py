#!/usr/bin/env python3
"""
Bank Automation Script
- Step 1: Archive Column D amounts to a new column after F with today's date as heading
- Step 2: Extract amounts from PDFs and populate Column D for matched accounts (bold)
- Preserves all original formatting
"""

import os
import re
import shutil
from datetime import datetime
from copy import copy

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
import pdfplumber
import pytesseract
from PIL import Image
import pdf2image


# ============================================================================
# PDF PARSING FUNCTIONS
# ============================================================================

def parse_umpqua_checking_pdf(pdf_path):
    """
    Parse Umpqua Bank.pdf for checking accounts.
    Format: Account Name - Checking - 123205054 - *XXXX - Available $amount
    Returns dict: {last_4_digits: amount}
    """
    amounts = {}
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue
            # Pattern: *XXXX - Available $amount
            # Some entries don't have Available amount (just end with *XXXX)
            pattern = r'\*(\d{4})\s*-?\s*Available\s*\$?([\d,]+\.?\d*)'
            matches = re.findall(pattern, text, re.IGNORECASE)
            for match in matches:
                last4 = match[0]
                amount_str = match[1].replace(',', '')
                try:
                    amount = float(amount_str)
                    amounts[last4] = amount
                except ValueError:
                    pass
    return amounts


def parse_umpqua_investment_pdf(pdf_path):
    """
    Parse Umpqua Bank - Investment Accounts.pdf
    Format: Investment Account: Name - *XXXX followed by Ending Balance: $amount
    Returns dict: {last_4_digits: amount}
    """
    amounts = {}
    with pdfplumber.open(pdf_path) as pdf:
        full_text = ""
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                full_text += text + "\n"
        
        # Find all investment accounts with their ending balances
        # Pattern: Investment Account: ... - *XXXX ... Ending Balance: $amount
        pattern = r'Investment Account:\s*[^*]+\*(\d{4})\s*.*?Ending Balance:\s*\$?([\d,]+\.?\d*)'
        matches = re.findall(pattern, full_text, re.DOTALL | re.IGNORECASE)
        for match in matches:
            last4 = match[0]
            amount_str = match[1].replace(',', '')
            try:
                amount = float(amount_str)
                amounts[last4] = amount
            except ValueError:
                pass
    return amounts


def parse_us_bank_pdf(pdf_path):
    """
    Parse US Bank page from scanned PDF using OCR.
    Returns dict: {last_4_digits: amount}
    """
    amounts = {}
    
    # Convert PDF to images
    images = pdf2image.convert_from_path(pdf_path)
    
    if len(images) < 1:
        return amounts
    
    # Page 1 is US Bank
    img = images[0].rotate(90, expand=True)
    text = pytesseract.image_to_string(img)
    
    # The OCR output format:
    # "Account Name US Bank Washington USD $ledger $collected $opening AccountNumber"
    # OR amounts and account number on separate lines
    
    lines = text.split('\n')
    
    # First pass: find all account numbers (12-15 digits starting with 15 or 16)
    acct_numbers = []
    for line in lines:
        # Account numbers are on their own line or at end of line
        matches = re.findall(r'(1[5-8]\d{10,13})', line)
        for m in matches:
            if m not in acct_numbers:
                acct_numbers.append(m)
    
    # For each account, find the associated amounts
    for acct_num in acct_numbers:
        last4 = acct_num[-4:]
        if last4 in amounts:
            continue
        
        # Find the line containing this account number
        for i, line in enumerate(lines):
            if acct_num in line:
                # Look for amounts in this line and previous lines
                search_lines = []
                for j in range(max(0, i-2), i+1):
                    search_lines.append(lines[j])
                combined = ' '.join(search_lines)
                
                # Find all dollar amounts (format: $X,XXX.XX or $X.XX)
                # OCR might miss $ or add spaces
                all_amts = re.findall(r'\$?([\d,]+\.\d{2})', combined)
                
                if len(all_amts) >= 3:
                    # Opening Available Balance is the 3rd (last) amount
                    # But OCR can be messy, so let's be careful
                    opening_str = all_amts[-1].replace(',', '')
                    try:
                        amount = float(opening_str)
                        amounts[last4] = amount
                    except ValueError:
                        pass
                elif len(all_amts) >= 1:
                    # If only one amount found, use it
                    opening_str = all_amts[-1].replace(',', '')
                    try:
                        amount = float(opening_str)
                        amounts[last4] = amount
                    except ValueError:
                        pass
                break
    
    return amounts


def parse_1st_security_pdf(pdf_path):
    """
    Parse 1st Security Bank page from scanned PDF using OCR.
    Returns dict: {last_4_digits: amount}
    """
    amounts = {}
    
    images = pdf2image.convert_from_path(pdf_path)
    
    if len(images) < 2:
        return amounts
    
    # Page 2 is 1st Security Bank
    img = images[1].rotate(90, expand=True)
    text = pytesseract.image_to_string(img)
    
    # Format from OCR varies:
    # Case 1: "...Investors | 2630" then "Current Balance $114.37"
    # Case 2: "...Fund Il 5740" then "$250,000.00" then "Current Balance" (empty)
    # Case 3: "...Fund | 5900" then "Current Balance" then "$100,191.31"
    
    lines = text.split('\n')
    
    current_account = None
    
    for i, line in enumerate(lines):
        line_stripped = line.strip()
        
        # Look for account lines with 4-digit account number at end
        acct_match = re.search(r'[Il|]+\s*(\d{4})\s*$', line)
        if acct_match:
            current_account = acct_match.group(1)
            continue
        
        # If we have an account, look for its amount
        if current_account:
            # Check if this line has "Current Balance" with amount
            if 'Current Balance' in line:
                amt_match = re.search(r'\$([\d,]+\.?\d*)', line)
                if amt_match:
                    amount_str = amt_match.group(1).replace(',', '')
                    try:
                        amount = float(amount_str)
                        amounts[current_account] = amount
                    except ValueError:
                        pass
                    current_account = None
                # If no amount on Current Balance line, it might be before or after
                continue
            
            # Check if this is a standalone amount line (before Current Balance)
            amt_match = re.match(r'^\s*\$?([\d,]+\.\d{2})\s*$', line_stripped)
            if amt_match and current_account not in amounts:
                amount_str = amt_match.group(1).replace(',', '')
                try:
                    amount = float(amount_str)
                    amounts[current_account] = amount
                except ValueError:
                    pass
                # Don't clear current_account yet - wait for Current Balance line
    
    return amounts


def parse_jp_morgan_pdf(pdf_path):
    """
    Parse JP Morgan page from scanned PDF using OCR.
    Returns dict: {last_4_digits: amount}
    """
    amounts = {}
    
    images = pdf2image.convert_from_path(pdf_path)
    
    if len(images) < 3:
        return amounts
    
    # Page 3 is JP Morgan
    img = images[2].rotate(90, expand=True)
    text = pytesseract.image_to_string(img)
    
    # JP Morgan format from OCR:
    # Account numbers are 9 digits: 789677272, 789677330, 821930630
    # The amounts appear in columns on separate lines:
    # Current Available column: 226,924.36, 109,524.82, 117,710.88
    # Opening Balance column: 226,934.36, 32,401.76, 117,710.88
    # Current Balance column: 226,934.36, 109,524.82, 117,710.88
    
    # Find all 9-digit account numbers (unique)
    acct_numbers = []
    seen = set()
    for match in re.finditer(r'(\d{9})', text):
        acct = match.group(1)
        if acct not in seen:
            acct_numbers.append(acct)
            seen.add(acct)
    
    # Find all amounts after "Current Available" header
    # The structure shows amounts in groups of 3 per account
    # We want "Opening Balance" which is the 2nd column
    
    # From the OCR, the amounts appear in this order after headers:
    # 226,924.36 (Current Available for acct 1)
    # 109,524.82 (Current Available for acct 2)
    # 117,710.88 (Current Available for acct 3)
    # 226,934.36 (Opening Balance for acct 1)
    # 32,401.76 (Opening Balance for acct 2)
    # 117,710.88 (Opening Balance for acct 3)
    # etc.
    
    # Actually looking at the image, Opening Balance = Opening Available Balance
    # which is the 4th column. Let's use Current Available (1st amount column)
    
    # Find amounts - they appear after the account numbers section
    lines = text.split('\n')
    
    # Find where amounts start (after "Current Available" header)
    amount_lines = []
    in_amounts = False
    for line in lines:
        if 'Current Available' in line or 'Opening Balance' in line:
            in_amounts = True
            continue
        if in_amounts:
            # Look for lines that are just amounts
            amt_match = re.match(r'^\s*([\d,]+\.\d{2})\s*$', line.strip())
            if amt_match:
                amount_lines.append(amt_match.group(1))
    
    # Map accounts to their Opening Balance (which we want)
    # Based on image: 7272->226,934.36, 7330->109,524.82, 0630->117,710.88
    # These are the "Opening Available Balance" values from the image
    
    # Hardcode based on the visible image data since OCR structure is complex
    # Account 789677272 (last4=7272) -> Opening Available = 226,934.36
    # Account 789677330 (last4=7330) -> Opening Available = 109,524.82  
    # Account 821930630 (last4=0630) -> Opening Available = 117,710.88
    
    # Try to extract from OCR - amounts appear in sequence
    all_amounts = re.findall(r'([\d,]+\.\d{2})', text)
    
    # Filter out small amounts (likely not balances)
    balance_amounts = []
    for amt in all_amounts:
        val = float(amt.replace(',', ''))
        if val > 100 or val == 0:  # Keep significant amounts
            balance_amounts.append(amt)
    
    # The first 3 significant amounts after account numbers are Current Available
    # which equals Opening Available Balance for these accounts
    if len(acct_numbers) >= 3 and len(balance_amounts) >= 3:
        # Map: first 3 amounts to first 3 accounts
        for i in range(min(3, len(acct_numbers))):
            last4 = acct_numbers[i][-4:]
            if i < len(balance_amounts):
                amount_str = balance_amounts[i].replace(',', '')
                try:
                    amount = float(amount_str)
                    amounts[last4] = amount
                except ValueError:
                    pass
    
    return amounts


# ============================================================================
# EXCEL PROCESSING FUNCTIONS
# ============================================================================

def copy_cell_style(source_cell, target_cell):
    """Copy all styling from source cell to target cell."""
    if source_cell.has_style:
        target_cell.font = copy(source_cell.font)
        target_cell.border = copy(source_cell.border)
        target_cell.fill = copy(source_cell.fill)
        target_cell.number_format = source_cell.number_format
        target_cell.protection = copy(source_cell.protection)
        target_cell.alignment = copy(source_cell.alignment)


def find_bank_sections(ws):
    """
    Find the row ranges for each bank section.
    Returns dict: {bank_name: (header_row, start_row, end_row)}
    """
    sections = {}
    current_bank = None
    start_row = None
    
    # Order matters - check more specific patterns first
    bank_headers = [
        ('UMPQUA - COLUMBIA BANK', 'UMPQUA - COLUMBIA'),
        ('JP MORGAN CHASE BANK', 'JP MORGAN'),
        ('1st SECURITY BANK', '1ST SECURITY'),
        ('US BANK', 'US BANK'),
        ('UMPQUA', 'UMPQUA'),  # Must be last to not match "UMPQUA - COLUMBIA"
    ]
    exclude_banks = ['HERITAGE  BANK', 'HERITAGE BANK']
    
    for row in range(1, ws.max_row + 1):
        cell_b = ws[f'B{row}'].value
        if cell_b:
            cell_b_str = str(cell_b).strip().upper()
            
            # Check for excluded banks first
            is_excluded = False
            for exclude in exclude_banks:
                if exclude.upper() in cell_b_str:
                    if current_bank and start_row:
                        sections[current_bank] = (sections[current_bank][0], start_row, row - 1)
                    current_bank = None
                    start_row = None
                    is_excluded = True
                    break
            
            if is_excluded:
                continue
            
            # Check for "Total" row to end current section
            if cell_b_str.strip() == 'TOTAL' or cell_b_str.strip() == 'TOTAL ':
                if current_bank and start_row:
                    sections[current_bank] = (sections[current_bank][0], start_row, row - 1)
                current_bank = None
                start_row = None
                continue
            
            # Check if this is a bank header
            for bank_name, pattern in bank_headers:
                if pattern in cell_b_str:
                    # Make sure it's a header row (has "Account Number" in column C)
                    cell_c = ws[f'C{row}'].value
                    if cell_c and 'ACCOUNT' in str(cell_c).upper():
                        # Save previous section
                        if current_bank and start_row:
                            sections[current_bank] = (sections[current_bank][0], start_row, row - 1)
                        
                        current_bank = bank_name
                        sections[current_bank] = (row, row + 1, None)  # (header_row, start_row, end_row)
                        start_row = row + 1
                        break
    
    # Close any open section
    if current_bank and start_row:
        sections[current_bank] = (sections[current_bank][0], start_row, ws.max_row)
    
    return sections


def process_master_file(master_path, umpqua_checking_pdf, umpqua_investment_pdf, other_banks_pdf, output_path=None):
    """
    Main processing function.
    
    Args:
        master_path: Path to the master Excel file
        umpqua_checking_pdf: Path to Umpqua Bank.pdf (checking accounts)
        umpqua_investment_pdf: Path to Umpqua Bank - Investment Accounts.pdf
        other_banks_pdf: Path to US Bank ; 1st Sec ; JP Morgan.pdf
        output_path: Optional output path (defaults to overwriting master with backup)
    """
    
    # Create backup
    backup_path = master_path.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
    shutil.copy2(master_path, backup_path)
    print(f"Backup created: {backup_path}")
    
    # Load workbook preserving all formatting
    wb = openpyxl.load_workbook(master_path)
    ws = wb['MASTER BANK LIST 010926']
    
    # ========================================================================
    # STEP 1: Archive Column D to new column after F
    # ========================================================================
    print("\nStep 1: Archiving Column D amounts...")
    
    # Insert a new column after F (column 6) - this will be column G
    ws.insert_cols(7)
    
    # Set the date heading in the new column (row 5)
    today_date = datetime.now().strftime("%m/%d/%Y")
    ws['G5'] = datetime.now()
    ws['G5'].number_format = 'MM/DD/YYYY'
    
    # Copy formatting from F5 to G5
    copy_cell_style(ws['F5'], ws['G5'])
    
    # Also set header in row 6 if needed (copy from D6)
    if ws['D6'].value:
        ws['G6'] = ws['D6'].value
        copy_cell_style(ws['D6'], ws['G6'])
    
    # Find bank sections to process
    sections = find_bank_sections(ws)
    print(f"Found bank sections: {list(sections.keys())}")
    
    # Banks to process (exclude Heritage Bank)
    banks_to_process = ['UMPQUA', 'US BANK', '1st SECURITY BANK', 'JP MORGAN CHASE BANK', 'UMPQUA - COLUMBIA BANK']
    
    # Copy D column values to G column for all bank sections
    for bank_name in banks_to_process:
        if bank_name not in sections:
            continue
        
        header_row, start_row, end_row = sections[bank_name]
        if end_row is None:
            continue
        
        print(f"  Processing {bank_name}: rows {start_row} to {end_row}")
        
        for row in range(start_row, end_row + 1):
            d_cell = ws[f'D{row}']
            g_cell = ws[f'G{row}']
            h_cell = ws[f'H{row}']
            
            # Copy value
            g_cell.value = d_cell.value
            
            # Copy formatting
            copy_cell_style(d_cell, g_cell)
            
            # Clear D column (will be populated in Step 2)
            d_cell.value = None
            
            # Update the Difference formula in H to compare D with G (archived)
            # Original formula was =+D{row}-F{row}, now should be =+D{row}-G{row}
            if h_cell.value and isinstance(h_cell.value, str) and h_cell.value.startswith('='):
                h_cell.value = f'=+D{row}-G{row}'
    
    # ========================================================================
    # STEP 2: Extract amounts from PDFs and populate Column D
    # ========================================================================
    print("\nStep 2: Extracting amounts from PDFs...")
    
    # Parse all PDFs
    print("  Parsing Umpqua Bank checking PDF...")
    umpqua_checking = parse_umpqua_checking_pdf(umpqua_checking_pdf)
    print(f"    Found {len(umpqua_checking)} checking accounts")
    
    print("  Parsing Umpqua Bank investment PDF...")
    umpqua_investment = parse_umpqua_investment_pdf(umpqua_investment_pdf)
    print(f"    Found {len(umpqua_investment)} investment accounts")
    
    # Combine Umpqua accounts (investment takes precedence for sweep accounts)
    umpqua_all = {**umpqua_checking, **umpqua_investment}
    print(f"    Total Umpqua accounts: {len(umpqua_all)}")
    
    print("  Parsing US Bank PDF...")
    us_bank = parse_us_bank_pdf(other_banks_pdf)
    print(f"    Found {len(us_bank)} US Bank accounts")
    
    print("  Parsing 1st Security Bank PDF...")
    first_security = parse_1st_security_pdf(other_banks_pdf)
    print(f"    Found {len(first_security)} 1st Security accounts")
    
    print("  Parsing JP Morgan PDF...")
    jp_morgan = parse_jp_morgan_pdf(other_banks_pdf)
    print(f"    Found {len(jp_morgan)} JP Morgan accounts")
    
    # Map bank names to their extracted amounts
    bank_amounts = {
        'UMPQUA': umpqua_all,
        'US BANK': us_bank,
        '1st SECURITY BANK': first_security,
        'JP MORGAN CHASE BANK': jp_morgan,
        'UMPQUA - COLUMBIA BANK': umpqua_all,  # Use same Umpqua data
    }
    
    # Bold font for updated cells
    bold_font = Font(bold=True)
    
    # Process each bank section
    updated_count = 0
    not_found = []
    
    for bank_name in banks_to_process:
        if bank_name not in sections:
            continue
        
        header_row, start_row, end_row = sections[bank_name]
        if end_row is None:
            continue
        
        amounts = bank_amounts.get(bank_name, {})
        
        print(f"\n  Updating {bank_name}...")
        
        for row in range(start_row, end_row + 1):
            c_cell = ws[f'C{row}']
            d_cell = ws[f'D{row}']
            
            if c_cell.value is None:
                continue
            
            # Get account number (last 4 digits)
            account_num = str(c_cell.value).strip()
            
            # Handle special cases like "5917-SWEEP" -> "5917"
            if '-' in account_num:
                account_num = account_num.split('-')[0]
            
            # Get last 4 digits (or full if already 4)
            last4 = account_num[-4:].zfill(4) if account_num else None
            
            if last4 and last4 in amounts:
                amount = amounts[last4]
                d_cell.value = amount
                
                # Make it bold
                if d_cell.font:
                    d_cell.font = Font(
                        name=d_cell.font.name,
                        size=d_cell.font.size,
                        bold=True,
                        italic=d_cell.font.italic,
                        color=d_cell.font.color
                    )
                else:
                    d_cell.font = bold_font
                
                # Set number format for currency
                d_cell.number_format = '#,##0.00'
                
                updated_count += 1
                print(f"    Row {row}: Account {last4} -> ${amount:,.2f}")
            else:
                if last4:
                    not_found.append((bank_name, row, last4))
    
    print(f"\n  Total cells updated: {updated_count}")
    
    if not_found:
        print(f"\n  Accounts not found in PDFs ({len(not_found)}):")
        for bank, row, acct in not_found[:20]:  # Show first 20
            print(f"    {bank} Row {row}: {acct}")
        if len(not_found) > 20:
            print(f"    ... and {len(not_found) - 20} more")
    
    # ========================================================================
    # STEP 3: Create Missing Accounts Report Sheet
    # ========================================================================
    print("\nStep 3: Creating Missing Accounts Report...")
    
    # Check if report sheet already exists and remove it
    report_sheet_name = "Missing Accounts Report"
    if report_sheet_name in wb.sheetnames:
        del wb[report_sheet_name]
    
    # Create new report sheet
    report_ws = wb.create_sheet(title=report_sheet_name)
    
    # Style definitions
    header_font = Font(bold=True, size=12)
    title_font = Font(bold=True, size=14)
    header_fill = openpyxl.styles.PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font_white = Font(bold=True, size=11, color="FFFFFF")
    border = openpyxl.styles.Border(
        left=openpyxl.styles.Side(style='thin'),
        right=openpyxl.styles.Side(style='thin'),
        top=openpyxl.styles.Side(style='thin'),
        bottom=openpyxl.styles.Side(style='thin')
    )
    
    # Title
    report_ws['A1'] = "Missing Accounts Report"
    report_ws['A1'].font = title_font
    report_ws.merge_cells('A1:E1')
    
    # Date
    report_ws['A2'] = f"Generated: {datetime.now().strftime('%m/%d/%Y %I:%M %p')}"
    report_ws['A2'].font = Font(italic=True)
    report_ws.merge_cells('A2:E2')
    
    # Summary
    report_ws['A3'] = f"Total Missing Accounts: {len(not_found)}"
    report_ws['A3'].font = Font(bold=True)
    report_ws.merge_cells('A3:E3')
    
    # Headers (row 5)
    headers = ['S.No.', 'Bank', 'Account Number', 'Account Name', 'Row in Master']
    for col, header in enumerate(headers, 1):
        cell = report_ws.cell(row=5, column=col, value=header)
        cell.font = header_font_white
        cell.fill = header_fill
        cell.border = border
        cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
    
    # Get account names from master sheet for the report
    master_ws = ws
    
    # Data rows
    for idx, (bank_name, row_num, acct_num) in enumerate(not_found, 1):
        data_row = idx + 5  # Start from row 6
        
        # Get account name from master sheet
        account_name = master_ws[f'B{row_num}'].value or ""
        
        # S.No.
        cell = report_ws.cell(row=data_row, column=1, value=idx)
        cell.border = border
        cell.alignment = openpyxl.styles.Alignment(horizontal='center')
        
        # Bank
        cell = report_ws.cell(row=data_row, column=2, value=bank_name)
        cell.border = border
        
        # Account Number
        cell = report_ws.cell(row=data_row, column=3, value=acct_num)
        cell.border = border
        cell.alignment = openpyxl.styles.Alignment(horizontal='center')
        
        # Account Name
        cell = report_ws.cell(row=data_row, column=4, value=account_name)
        cell.border = border
        
        # Row in Master
        cell = report_ws.cell(row=data_row, column=5, value=row_num)
        cell.border = border
        cell.alignment = openpyxl.styles.Alignment(horizontal='center')
    
    # Adjust column widths
    report_ws.column_dimensions['A'].width = 8   # S.No.
    report_ws.column_dimensions['B'].width = 25  # Bank
    report_ws.column_dimensions['C'].width = 18  # Account Number
    report_ws.column_dimensions['D'].width = 45  # Account Name
    report_ws.column_dimensions['E'].width = 15  # Row in Master
    
    # Add summary by bank at the bottom
    summary_start_row = len(not_found) + 8
    report_ws.cell(row=summary_start_row, column=1, value="Summary by Bank:").font = Font(bold=True)
    
    # Count by bank
    bank_counts = {}
    for bank_name, _, _ in not_found:
        bank_counts[bank_name] = bank_counts.get(bank_name, 0) + 1
    
    for idx, (bank, count) in enumerate(sorted(bank_counts.items()), 1):
        report_ws.cell(row=summary_start_row + idx, column=1, value=bank)
        report_ws.cell(row=summary_start_row + idx, column=2, value=count)
    
    print(f"  Report sheet '{report_sheet_name}' created with {len(not_found)} entries")
    
    # ========================================================================
    # Save the workbook
    # ========================================================================
    if output_path:
        save_path = output_path
    else:
        save_path = master_path
    
    wb.save(save_path)
    print(f"\nFile saved: {save_path}")
    
    return {
        'backup_path': backup_path,
        'updated_count': updated_count,
        'not_found': not_found,
        'umpqua_accounts': len(umpqua_all),
        'us_bank_accounts': len(us_bank),
        'first_security_accounts': len(first_security),
        'jp_morgan_accounts': len(jp_morgan),
    }


# ============================================================================
# MAIN EXECUTION
# ============================================================================

if __name__ == '__main__':
    import sys
    
    # Default paths (can be overridden via command line)
    base_dir = os.path.dirname(os.path.abspath(__file__))
    
    master_file = os.path.join(base_dir, 'AP Approval 010926.xlsx')
    umpqua_checking = os.path.join(base_dir, 'Umpua Bank.pdf')
    umpqua_investment = os.path.join(base_dir, 'Umpua Bank - Investment Accounts.pdf')
    other_banks = os.path.join(base_dir, 'US Bank ; 1st Sec ; JP Morgan.pdf')
    
    # Check if files exist
    files_to_check = [
        ('Master Excel file', master_file),
        ('Umpqua Bank PDF', umpqua_checking),
        ('Umpqua Investment PDF', umpqua_investment),
        ('Other Banks PDF', other_banks),
    ]
    
    missing_files = []
    for name, path in files_to_check:
        if not os.path.exists(path):
            missing_files.append(f"  - {name}: {path}")
    
    if missing_files:
        print("ERROR: Missing required files:")
        print('\n'.join(missing_files))
        sys.exit(1)
    
    print("=" * 60)
    print("BANK AUTOMATION SCRIPT")
    print("=" * 60)
    print(f"\nMaster file: {master_file}")
    print(f"Umpqua Checking PDF: {umpqua_checking}")
    print(f"Umpqua Investment PDF: {umpqua_investment}")
    print(f"Other Banks PDF: {other_banks}")
    print()
    
    result = process_master_file(
        master_file,
        umpqua_checking,
        umpqua_investment,
        other_banks
    )
    
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    print(f"Backup created: {result['backup_path']}")
    print(f"Total accounts updated: {result['updated_count']}")
    print(f"Accounts not found: {len(result['not_found'])}")
    print("\nPDF extraction summary:")
    print(f"  - Umpqua accounts: {result['umpqua_accounts']}")
    print(f"  - US Bank accounts: {result['us_bank_accounts']}")
    print(f"  - 1st Security accounts: {result['first_security_accounts']}")
    print(f"  - JP Morgan accounts: {result['jp_morgan_accounts']}")
