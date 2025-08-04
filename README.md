# Forex Tax Analytics Tool

A Python tool for analyzing forex trading data from FXBlue accounts and CSV exports, generating comprehensive tax reports with monthly/yearly summaries and detailed trade breakdowns.

## Features

- 📊 Monthly and yearly tax summaries
- 📈 Detailed trade analysis with profit/loss breakdown
- 💰 Automatic basis calculation (handles JPY pairs correctly)
- 📋 Excel reports with formatted tables
- 🔄 Automatic transfer detection and removal
- 📅 Trade frequency and volume analysis
- ⏱️ Trade duration statistics
- 🌐 **Live data fetching from FXBlue accounts**
- 📁 Support for local CSV files

## Requirements

- Python 3.7 or higher
- FXBlue account numbers OR FXBlue CSV export files

## Installation

### Step 1: Install Python

If you don't have Python installed:

**Windows:**
1. Download Python from [python.org](https://www.python.org/downloads/)
2. During installation, make sure to check "Add Python to PATH"
3. Verify installation by opening Command Prompt and typing: `python --version`

**macOS:**
1. Install using Homebrew: `brew install python`
2. Or download from [python.org](https://www.python.org/downloads/)
3. Verify installation: `python3 --version`

**Linux:**
```bash
sudo apt update
sudo apt install python3 python3-pip
```

### Step 2: Download and Setup

1. Download or clone this tool to your computer
2. Open Terminal/Command Prompt and navigate to the `taxanalytics` folder:
   ```bash
   cd path/to/taxanalytics
   ```

### Step 3: Install Dependencies

Install the required Python packages:

```bash
pip install -r requirements.txt
```

On macOS/Linux, you might need to use:
```bash
pip3 install -r requirements.txt
```

## Configuration

### 1. Output Directory Configuration

Open `TaxForexAnalytics.py` in a text editor and find the configuration section at the top:

```python
# 1. OUTPUT DIRECTORY CONFIGURATION
# Change this path to where you want the Excel reports to be saved
OUTPUT_DIRECTORY = "tax-reports"
```

You can change `"tax-reports"` to any directory path where you want the Excel files to be saved. For example:
- `"C:/Users/YourName/Documents/TaxReports"` (Windows)
- `"/Users/YourName/Documents/TaxReports"` (macOS)
- `"/home/yourname/tax-reports"` (Linux)

### 2. Data Sources Configuration

In the same configuration section, update the `CSV_FILES` list with your data sources. You have two options:

#### Option A: Live FXBlue Data (Recommended)
For live data directly from your FXBlue accounts:

```python
CSV_FILES = [
    {'source': '1234567', 'type': 'fxblue', 'description': 'My Main Account'},
    {'source': '7890123', 'type': 'fxblue', 'description': 'My Demo Account'},
    # Add more FXBlue accounts as needed
]
```

#### Option B: Local CSV Files
For downloaded CSV files:

```python
CSV_FILES = [
    {'source': 'C:/Downloads/account_data.csv', 'type': 'file', 'description': 'Downloaded Data'},
    {'source': '/Users/john/Documents/trades.csv', 'type': 'file', 'description': 'Backup Data'},
    # Add more CSV files as needed
]
```

#### Option C: Mixed Sources
You can combine both live and file sources:

```python
CSV_FILES = [
    {'source': '1234567', 'type': 'fxblue', 'description': 'Live Account'},
    {'source': 'old_trades.csv', 'type': 'file', 'description': 'Historical Data'},
]
```

**Configuration Tips:**
- For FXBlue accounts, use just the account number from your FXBlue URL
- Use forward slashes `/` in file paths (works on all operating systems)
- File paths can be relative to the script location or absolute paths
- Add as many sources as you need
- The description is optional but helpful for identifying accounts

## Getting Your FXBlue Account Number

1. Log into your FXBlue account at [fxblue.com](https://www.fxblue.com)
2. Go to your account dashboard
3. Look at the URL or account page - you'll see a number like `123456789`
4. That number is your FXBlue account number
5. Add it to the configuration like: `{'source': '123456789', 'type': 'fxblue', 'description': 'My Account'}`

## Getting FXBlue CSV Files (Alternative)

If you prefer to download CSV files manually:

1. Log into your FXBlue account at [fxblue.com](https://www.fxblue.com)
2. Go to your account's "History" or "Export" section
3. Export your trading history as CSV format
4. Download the CSV file(s) to your computer
5. Update the `CSV_FILES` configuration with the paths to these files

## Usage

### Basic Usage

Run the tool from the Terminal/Command Prompt:

```bash
python TaxForexAnalytics.py
```

On macOS/Linux:
```bash
python3 TaxForexAnalytics.py
```

### Advanced Usage

**Show detailed statistics:**
```bash
python TaxForexAnalytics.py --detailed
```

**Specify custom output directory:**
```bash
python TaxForexAnalytics.py --output-dir "C:/MyTaxReports"
```

**Combine options:**
```bash
python TaxForexAnalytics.py --detailed --output-dir "/Users/john/TaxReports"
```

## Output Files

The tool generates Excel files with the following structure:

### Individual Year Reports: `trades_YYYY.xlsx`
Each year gets its own Excel file (e.g., `trades_2023.xlsx`, `trades_2024.xlsx`) with two tabs:

**Summary Tab:**
- Monthly breakdown of trades, profits, commissions, swap fees, and basis
- Yearly totals at the bottom
- Formatted for easy reading and tax preparation

**Trades Tab:**
- Detailed list of every trade for that year
- Columns: Account Number, Open Time, Close Time, Symbol, Type, Lot Size, Open Price, Close Price, Gross Profit, Commission, Interest, Net Profit, Basis
- Prices shown with 5 decimal places for accuracy
- All other numbers formatted with appropriate decimal places

## Understanding the Data

### Key Columns Explained:

- **Gross Profit**: Profit before commissions and swap fees
- **Commission**: Trading fees charged by broker
- **Interest (Swap)**: Overnight holding fees/credits
- **Net Profit**: Final profit after all fees (Gross Profit + Commission + Interest)
- **Basis**: The notional value of the trade (lot size × 100,000, or × 10,000,000 for JPY pairs)

### Tax Implications:

- **Realized P&L**: Based on trade close dates (when profits/losses are actually realized)
- **Commissions & Swap**: Deductible trading expenses
- **Basis**: Used for calculating position sizes and risk management

## Troubleshooting

### Common Issues:

**"No trade history found"**
- Check that your FXBlue account numbers or CSV file paths are correct
- For FXBlue accounts, ensure the account is public or accessible
- Ensure CSV files exist and are readable
- Verify CSV files are in the correct FXBlue export format

**"Failed to fetch data (HTTP 404)"**
- Double-check your FXBlue account number
- Make sure your FXBlue account allows public access to trading history
- Try accessing the URL manually: `https://www.fxblue.com/users/YOUR_ACCOUNT_NUMBER/csv`

**"Permission denied" or file errors**
- Make sure you have write permissions to the output directory
- Close any Excel files that might be open before running the tool
- Try using an absolute path for the output directory

**Import errors**
- Make sure you've installed the requirements: `pip install -r requirements.txt`
- Try using `pip3` instead of `pip` on macOS/Linux

**Date parsing errors**
- Ensure your CSV files are exported in the standard FXBlue format
- Check that dates are in the correct format

### Getting Help:

If you encounter issues:
1. Check that your FXBlue account numbers are correct and accessible
2. Verify all file paths in the configuration are correct
3. Ensure you have the required Python packages installed
4. Try running with a single data source first to isolate issues
5. Check your internet connection for FXBlue data fetching

## Data Privacy

This tool:
- ✅ Processes all data locally on your computer
- ✅ Only fetches publicly available data from FXBlue (same as viewing in a browser)
- ✅ Does not store or transmit any personal information
- ✅ Only reads your CSV files and creates Excel reports
- ✅ Does not send any data to third parties

Your trading data remains completely private and secure on your own system.

## Live Data vs. CSV Files

### Live FXBlue Data (Recommended)
**Pros:**
- Always up-to-date
- No manual downloading required
- Automatic data refresh
- Less prone to file format issues

**Cons:**
- Requires internet connection
- Depends on FXBlue service availability

### CSV Files
**Pros:**
- Works offline
- Full control over data
- Can work with historical backups

**Cons:**
- Requires manual downloading
- Data may become outdated
- Need to manage multiple files

## Version History

- **v1.0**: Initial release with full tax reporting functionality and live FXBlue integration

---

**Note**: This tool is for informational purposes only. Please consult with a qualified tax professional for advice specific to your tax situation. 