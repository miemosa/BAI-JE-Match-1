# BAI-JE Transaction Matcher

A professional web application for matching NetSuite transaction details with Bank transaction details for GL accounts: **10071, 10513, 10504, 10068, 10069**.

## 🎯 Features

- **Web-Based Interface** - Clean, professional financial institution design
- **Drag & Drop Upload** - Easy file upload for NetSuite and Bank transaction files
- **Intelligent Matching** - Matches transactions based on:
  - Primary: GL Account + Date + Amount
  - Secondary: Reference codes in descriptions (for duplicate amounts)
- **Summary Dashboard** - View transaction counts and total amounts by GL account
- **Duplicate Detection** - Automatically highlights duplicate bank transaction IDs
- **Excel Export** - Download results with:
  - Separate tabs per GL account
  - Conditional formatting for duplicates
  - Dedicated "Duplicates" tab
- **Editable Mapping** - Built-in editor for CC Accounts Mapping configuration

## 📋 Requirements

- Python 3.9+
- Flask 3.0
- pandas 2.1.4
- openpyxl 3.1.2

## 🚀 Installation

1. Clone the repository:
```bash
git clone https://github.com/miemosa/BAI-JE-Match-1.git
cd BAI-JE-Match-1
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

## 💻 Usage

1. Start the application:
```bash
python app.py
```

2. Open your browser to:
```
http://localhost:5000
```

3. Upload files:
   - **NetSuite File**: `BAI-JE Transaction Details MM.YYYY.xlsx`
   - **Bank Files**: `#### - MM.YYYY.xlsx` (where #### = last 4 digits of bank account)

4. Click **RUN** to process

5. Review the summary and download the Excel file

## 📊 Output Format

The output Excel file contains:

### GL Account Tabs (10071, 10513, 10504, 10068, 10069)
Each tab includes:
- bank transaction date (M/D/YY format)
- je number
- je memo
- GL Account Description
- Contract GL Account Description
- Net USD Amount
- Accounting or Cash Entry
- bank transaction id (with duplicate highlighting)
- bank_account_number
- origination account id
- bank_account
- GL account number

### Duplicates Tab
Lists all transactions with duplicate bank transaction IDs, sorted by transaction ID.

## 🔍 Matching Logic

### Primary Match
Transactions are matched when ALL three criteria match:
- **GL Account Number** (from NetSuite Account Line Number)
- **Date** (NetSuite Date = Bank Transaction Date)
- **Amount** (NetSuite Amount = Bank Signed Amount, rounded to 2 decimals)

### Secondary Match (for duplicates)
When multiple bank transactions have the same GL Account + Date + Amount:
- Extracts reference codes from:
  - NetSuite memo: `YOUR REF=`, `FED REF=`
  - Bank description: Same patterns
- Matches based on common reference codes
- Example: `FED REF=0908 E3QP021C 000050` matches between both sources

## 📁 File Structure

```
BAI-JE-Match-1/
├── app.py                          # Flask web application
├── extract_bank_info.py            # Core processing logic
├── CC Accounts Mapping.xlsx        # GL account mapping configuration
├── requirements.txt                # Python dependencies
├── templates/
│   ├── index.html                  # Main upload page
│   └── mapping.html                # Mapping editor page
├── README.md                       # This file
└── .gitignore                      # Git ignore rules
```

## 🎨 Design

Professional financial institution styling with:
- Dark navy header (#1a1f36)
- Clean white cards with subtle shadows
- Corporate blue color scheme (#2c5282)
- Responsive layout
- Professional typography (Segoe UI)

## 🔧 Configuration

### CC Accounts Mapping
Edit the mapping through the web interface or directly in `CC Accounts Mapping.xlsx`:
- GL Account
- GL Account Description
- bank_account
- bank_account_number
- origination account id

### Allowed GL Accounts
The application processes only these 5 GL accounts:
- 10068
- 10069
- 10071
- 10504
- 10513

To modify, edit the `allowed_gl_accounts` list in `extract_bank_info.py`.

## 🐛 Troubleshooting

**No files found for GL accounts:**
- Ensure bank files are named correctly: `####-MM.YYYY.xlsx`
- Check that account numbers exist in CC Accounts Mapping
- Verify the period (MM.YYYY) matches between files

**Low match rate:**
- Verify dates are in correct format
- Check amounts match exactly (rounded to 2 decimals)
- Ensure GL accounts exist in the mapping

**Duplicate detection:**
- Duplicates are highlighted in red in Column H
- Check the "Duplicates" tab for all duplicate transactions
- Review reference codes in memo/description fields

## 📝 License

This project is proprietary software for internal use.

## 👥 Support

For issues or questions, please contact the development team.

---

**Built with ❤️ for efficient transaction processing**