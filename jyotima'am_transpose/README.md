# Bank Automation Tool

Automates the process of updating the Master Bank List Excel file with bank balances extracted from PDF statements.

## Features

- **Step 1**: Archives current Column D amounts to a new column (after F) with today's date as heading
- **Step 2**: Extracts account balances from bank PDFs and populates Column D
- **Bold formatting** applied to all updated cells
- **Preserves** all original Excel formatting (colors, fonts, spacing)
- **Automatic backup** created before any changes

## Supported Banks

| Bank | PDF Source | Amount Field |
|------|-----------|--------------|
| Umpqua Bank (Checking) | Umpqua Bank.pdf | "Available" balance |
| Umpqua Bank (Investment) | Umpqua Bank - Investment Accounts.pdf | "Ending Balance" |
| US Bank | US Bank ; 1st Sec ; JP Morgan.pdf (Page 1) | "Opening Available Balance" |
| 1st Security Bank | US Bank ; 1st Sec ; JP Morgan.pdf (Page 2) | "Current Balance" |
| JP Morgan Chase | US Bank ; 1st Sec ; JP Morgan.pdf (Page 3) | "Opening Available Balance" |

## Requirements

- Python 3.8+
- Tesseract OCR (for scanned PDF processing)

### Install Tesseract OCR

**macOS:**
```bash
brew install tesseract
```

**Windows:**
Download from: https://github.com/UB-Mannheim/tesseract/wiki

**Linux:**
```bash
sudo apt-get install tesseract-ocr
```

### Install Python Dependencies

```bash
pip install -r requirements.txt
```

## Usage

### Command Line

```bash
python bank_automation.py
```

By default, the script looks for these files in the same directory:
- `AP Approval 010926.xlsx` (Master file)
- `Umpua Bank.pdf`
- `Umpua Bank - Investment Accounts.pdf`
- `US Bank ; 1st Sec ; JP Morgan.pdf`

### GUI Version

```bash
python bank_automation_gui.py
```

The GUI allows you to browse and select each file individually.

## Output

- **Backup file**: `AP Approval 010926_backup_YYYYMMDD_HHMMSS.xlsx`
- **Updated file**: Original file is updated in place
- **Console output**: Summary of accounts updated and any accounts not found

## Account Matching

Accounts are matched by their **last 4 digits** from Column C in the Master Bank List sheet. The script searches for these account numbers in the corresponding PDF and extracts the balance.

## Notes

- Accounts marked as "Not on list" or "No activity" in Column A are expected to not be found in PDFs
- The "Difference" formula in Column H is automatically updated to compare new balance (D) with archived balance (G)
- Heritage Bank section is excluded from processing as requested

---

# Part B: Aging Automation

Automates the process of extracting AP aging data and transposing it into the master file worksheets.

## How It Works

1. **Parse Aging Files**: Reads Excel files from the `Aging/` folder
2. **Filter AP Account 30020**: Only processes rows with AP Account = 30020
3. **Group by Account Number**: Groups transactions by account number
4. **Aggregate by Vendor+Document**: Sums amounts for same vendor/document combinations
5. **Create Formulas**: Generates formulas like `=30+10` (each vendor/doc group as separate term)
6. **Update Master File**: Pastes data into corresponding worksheets under the target date column
7. **Highlight Column**: Highlights the updated date column in yellow

## Supported Files

| Aging File | Master Worksheet |
|------------|------------------|
| ACG Holding_*.xlsx | ACG HOLDING 010926 |
| AHB_*.xlsx | AHB 010926 |
| ACG Design_*.xlsx | ACG Design 010926 |
| ACG Development_*.xlsx | ACG Development 010926 |
| ACG Financial_*.xlsx | ACG Financial 010926 |
| APM_*.xlsx | APM 010926 |
| ACH_*.xlsx | ACH 010926 |

## Column Mapping (Aging Files)

| Column | Content |
|--------|---------|
| C | Vendor Name |
| E | Document Number |
| I | Account Number |
| J | AP Account (filter for 30020) |
| R | Line Total Due |

## Usage

```bash
python3 aging_automation.py
```

The script will:
- Create a backup of the master file
- Process all aging files in the `Aging/` folder
- Create an "Extracted Data" sheet in each aging file
- Update the master file worksheets with formulas
- Highlight the updated columns

## Formula Example

If account 71100 has these transactions:
- Vendor A, Doc 123: $1,260
- Vendor A, Doc 456: $763.50
- Vendor B, Doc 789: $840

The formula in the master file will be: `=1260+763.50+840`
