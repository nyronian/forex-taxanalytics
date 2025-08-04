#!/usr/bin/env python3
"""
Forex Tax Analytics Tool
========================

This tool analyzes forex trading data from FXBlue CSV exports and generates
tax reports with monthly/yearly summaries and detailed trade breakdowns.

Author: Tax Analytics Tool
Version: 1.0
"""

import csv
from datetime import datetime, timedelta
from prettytable import PrettyTable
import pandas as pd
import argparse
import os
import openpyxl
import requests
from io import StringIO
from openpyxl.styles import Font, PatternFill, Border, Side

# =============================================================================
# CONFIGURATION SECTION
# =============================================================================

# 1. OUTPUT DIRECTORY CONFIGURATION
# Change this path to where you want the Excel reports to be saved
OUTPUT_DIRECTORY = "tax-reports"

# 2. CSV FILE CONFIGURATION
# Add your data sources here. Each entry should be a dictionary with:
# - 'source': either a file path OR an FXBlue account number
# - 'type': either 'file' for local CSV files or 'fxblue' for live FXBlue data
# - 'description': optional description for your reference
CSV_FILES = [
    # Example entries - replace these with your actual data sources:
    
    # For local CSV files:
    # {'source': 'data/account_12345.csv', 'type': 'file', 'description': 'Downloaded CSV File'},
    
    # For live FXBlue data (just the account number):
    {'source': 'kong_by_quantum_bots', 'type': 'fxblue', 'description': 'Kong Bots'},
    {'source': 'korvatonapoleon', 'type': 'fxblue', 'description': 'Korvato Nepolian'},


    
    # Add more data sources as needed:
    # {'source': 'path/to/your/file.csv', 'type': 'file', 'description': 'Local CSV File'},
    # {'source': '1234567', 'type': 'fxblue', 'description': 'My FXBlue Account'},
]

    #history += botHistory.getCSV('kong_by_quantum_bots', True)  ## Kong Bots
    #history += botHistory.getCSV('korvatonapoleon', True)

# =============================================================================
# END CONFIGURATION SECTION
# =============================================================================

def load_fxblue_data(account_number):
    """Load trade data directly from FXBlue account (matches original botHistory.getCSV)"""
    trades = []
    
    try:
        url = f'https://www.fxblue.com/users/{account_number}/csv'
        print(f"  Fetching data from: {url}")
        response = requests.get(url)
        
        if response.status_code != 200:
            print(f"  Error: Failed to fetch data (HTTP {response.status_code})")
            return trades
        
        # Decode the response content
        content = response.content.decode('utf-8')
        
        # Remove the first row and join the remaining lines
        content_lines = content.split('\n')[1:]
        content_without_first_row = '\n'.join(content_lines)
        
        # Using StringIO to create a file-like object (same as original)
        csv_data = StringIO(content_without_first_row)
        df = pd.read_csv(csv_data)
        
        # Filter for closed positions and deposits (same as original)
        closed = df[df['Type'].isin(['Closed position','Deposit'])]
        
        # Process each row (same logic as original)
        date_format = '%Y/%m/%d %H:%M:%S'
        
        for index, row in closed.iterrows():
            if row['Type'] == 'Deposit':
                trade = {
                    'accountnumber': account_number,
                    'opentime': datetime.strptime(row['Open time'], date_format),
                    'tradetype': 'A-Deposit',
                    'amount': row['Profit'],
                    'profit': row['Profit'],
                    'profit_total': row['Profit'],
                    'commission': 0,
                    'swap': 0,
                    'symbol': '',
                    'lotsize': 0,
                    'openprice': 0,
                    'takeprofit': 0,
                    'closetime': datetime.strptime(row['Open time'], date_format)
                }
            else:
                trade = {
                    'accountnumber': account_number,
                    'id': index,
                    'opentime': datetime.strptime(row['Open time'], date_format),
                    'tradetype': row['Buy/sell'],
                    'lotsize': row['Lots'],
                    'symbol': row['Symbol'],
                    'openprice': row['Open price'],
                    'takeprofit': row['T/P'],
                    'closetime': datetime.strptime(row['Close time'], date_format),
                    'profit': row['Net profit'],
                    'profit_total': row['Profit'],
                    'swap': row['Swap'],
                    'commission': row['Commission'],
                    'amount': 0
                }
            
            trades.append(trade)
                
    except Exception as e:
        print(f"  Error fetching FXBlue data for account {account_number}: {e}")
        
    return trades

def load_csv_data(file_path):
    """Load trade data from a CSV file"""
    trades = []
    
    if not os.path.exists(file_path):
        print(f"  Warning: CSV file not found: {file_path}")
        return trades
    
    try:
        with open(file_path, 'r', encoding='utf-8') as file:
            # Skip any header lines that don't contain data
            content = file.read()
            lines = content.strip().split('\n')
            
            # Find the actual data start (look for the header row)
            data_start = 0
            for i, line in enumerate(lines):
                if 'Ticket' in line or 'Open Time' in line or 'Symbol' in line:
                    data_start = i
                    break
            
            # Parse the CSV data
            reader = csv.DictReader(lines[data_start:])
            
            for row in reader:
                if not row or all(v == '' for v in row.values()):
                    continue
                    
                try:
                    # Map CSV columns to our internal format
                    trade = {
                        'accountnumber': row.get('Login', row.get('Account', '')),
                        'opentime': datetime.strptime(row.get('Open Time', ''), '%Y.%m.%d %H:%M:%S'),
                        'closetime': datetime.strptime(row.get('Close Time', ''), '%Y.%m.%d %H:%M:%S') if row.get('Close Time') else datetime.now(),
                        'tradetype': row.get('Type', ''),
                        'lotsize': float(row.get('Size', row.get('Lots', 0))),
                        'symbol': row.get('Symbol', ''),
                        'openprice': float(row.get('Open Price', 0)),
                        'takeprofit': float(row.get('Close Price', row.get('Price', 0))),
                        'profit': float(row.get('Profit', 0)),
                        'profit_total': float(row.get('Profit', 0)),  # Will be calculated properly
                        'commission': float(row.get('Commission', 0)),
                        'swap': float(row.get('Swap', 0)),
                        'amount': float(row.get('Profit', 0)) if row.get('Type') == 'Deposit' else 0
                    }
                    
                    # Calculate profit_total as profit + commission + swap for deposits
                    if trade['tradetype'] == 'Deposit':
                        trade['tradetype'] = 'A-Deposit'
                        trade['amount'] = trade['profit']
                    else:
                        trade['profit_total'] = trade['profit'] - trade['commission'] - trade['swap']
                    
                    trades.append(trade)
                    
                except (ValueError, KeyError) as e:
                    print(f"  Warning: Error parsing row in {file_path}: {e}")
                    continue
                    
    except Exception as e:
        print(f"  Error reading CSV file {file_path}: {e}")
        
    return trades

def dollar(num, rightJust=True):
    """Format number as dollar amount"""
    if rightJust:
        return str.rjust('${0:,.2f}'.format(num), 12)
    else:
        return '${0:,.2f}'.format(num)

def are_opposite_numbers(num1, num2):
    """Check if two numbers are opposites (for transfer detection)"""
    return (num1 > 0 and num2 < 0 and num1 == -num2) or (num1 < 0 and num2 > 0 and -num1 == num2)

def removeTransfers(history2: list):
    """Remove internal transfers between accounts"""
    opentime: datetime = None
    opentime2: datetime = None
    FoundOne = True
    while FoundOne:
        FoundOne = False
        history = history2.copy()
        for index, row in enumerate(history):
            if row["tradetype"] == "A-Deposit":
                opentime = row['opentime']
                amount = row['amount']
                accountNumber = row['accountnumber']
                for index2, row2 in enumerate(history):
                    if row2["tradetype"] == "A-Deposit" and row2['accountnumber'] != accountNumber:
                        opentime2 = row2['opentime']
                        amount2 = row2['amount']
                        if (opentime.year == opentime2.year and
                                opentime.day == opentime2.day and
                                opentime.month == opentime2.month and
                                opentime.hour == opentime2.hour and
                                are_opposite_numbers(amount, amount2)):
                            del history[index2]
                            del history[index]
                            history2 = history
                            FoundOne = True
                            break
            if FoundOne:
                break
    return history2

def calculate_basis(trade):
    """Calculate the basis for a trade, handling JPY pairs correctly"""
    lot_size = trade['lotsize']
    symbol = trade.get('symbol', '')
    
    # For JPY pairs, the basis is lot_size * 100,000 * 100 (since JPY is quoted in 100s)
    if symbol.endswith('JPY'):
        return round(lot_size * 100000 * 100, 2)
    else:
        return round(lot_size * 100000, 2)

def get_trading_days_in_period(start_date: datetime, end_date: datetime) -> int:
    """Calculate number of forex trading days between two dates"""
    total_days = (end_date - start_date).days + 1
    total_weeks = total_days // 7
    remaining_days = total_days % 7
    
    # Each week has 5 trading days
    trading_days = total_weeks * 5
    
    # Handle remaining partial week
    start_weekday = start_date.weekday()  # Monday = 0, Sunday = 6
    end_weekday = end_date.weekday()
    
    # Convert to forex week (Sunday 3PM = start, Friday 3PM = end)
    # For simplicity, we'll count any part of a trading day as a full day
    forex_weekday_map = {
        6: 0,  # Sunday
        0: 1,  # Monday
        1: 2,  # Tuesday
        2: 3,  # Wednesday
        3: 4,  # Thursday
        4: 5,  # Friday
        5: 5   # Saturday (counts as Friday)
    }
    
    start_trading_day = forex_weekday_map[start_weekday]
    end_trading_day = forex_weekday_map[end_weekday]
    
    if remaining_days > 0:
        days_to_add = min(5, end_trading_day - start_trading_day + 1)
        if days_to_add > 0:
            trading_days += days_to_add
    
    return max(1, trading_days)  # Ensure at least 1 day

def print_monthly_tax_summary(history):
    """Print monthly summary for tax purposes"""
    # Initialize monthly tracking
    monthly_stats = {}
    yearly_stats = {}
    
    # Process all transactions
    for item in history:
        if item['tradetype'] == 'A-Deposit':
            continue
            
        year_month = item['closetime'].strftime('%Y-%m')
        year = item['closetime'].strftime('%Y')
        
        if year_month not in monthly_stats:
            monthly_stats[year_month] = {
                'profit': 0,
                'profit_total': 0,
                'commission': 0,
                'swap': 0,
                'basis': 0,
                'trades': 0
            }
            
        if year not in yearly_stats:
            yearly_stats[year] = {
                'profit': 0,
                'profit_total': 0,
                'commission': 0,
                'swap': 0,
                'basis': 0,
                'trades': 0
            }
            
        # Add trade statistics to monthly totals
        monthly_stats[year_month]['profit'] += item['profit']
        monthly_stats[year_month]['profit_total'] += item['profit_total']
        monthly_stats[year_month]['commission'] += item['commission']
        monthly_stats[year_month]['swap'] += item['swap']
        monthly_stats[year_month]['basis'] += calculate_basis(item)
        monthly_stats[year_month]['trades'] += 1
        
        # Add trade statistics to yearly totals
        yearly_stats[year]['profit'] += item['profit']
        yearly_stats[year]['profit_total'] += item['profit_total']
        yearly_stats[year]['commission'] += item['commission']
        yearly_stats[year]['swap'] += item['swap']
        yearly_stats[year]['basis'] += calculate_basis(item)
        yearly_stats[year]['trades'] += 1
    
    # Create and populate the table
    table = PrettyTable()
    table.field_names = ["Month", "Trades", "Total Profit", "Commission", "Swap", "Net Profit", "Basis"]
    
    # Right-align all numeric columns
    table.align["Trades"] = "r"
    table.align["Total Profit"] = "r"
    table.align["Commission"] = "r"
    table.align["Swap"] = "r"
    table.align["Net Profit"] = "r"
    table.align["Basis"] = "r"
    table.align["Month"] = "l"
    
    current_year = None
    
    for month in sorted(monthly_stats.keys()):
        year = month[:4]
        
        # Add year subtotal if we're starting a new year
        if current_year is not None and year != current_year:
            # Add separator line before yearly total
            table.add_row(["-" * 10, "-" * 10, "-" * 15, "-" * 15, "-" * 15, "-" * 15, "-" * 15])
            
            yearly_total = yearly_stats[current_year]
            table.add_row([
                f"{current_year} Total",
                yearly_total['trades'],
                dollar(yearly_total['profit_total']),
                dollar(yearly_total['commission']),
                dollar(yearly_total['swap']),
                dollar(yearly_total['profit']),
                dollar(yearly_total['basis'])
            ])
            
            # Add separator line after yearly total
            table.add_row(["-" * 10, "-" * 10, "-" * 15, "-" * 15, "-" * 15, "-" * 15, "-" * 15])
        
        current_year = year
        
        # Add monthly row
        stats = monthly_stats[month]
        table.add_row([
            month,
            stats['trades'],
            dollar(stats['profit_total']),
            dollar(stats['commission']),
            dollar(stats['swap']),
            dollar(stats['profit']),
            dollar(stats['basis'])
        ])
    
    # Add final year subtotal
    if current_year is not None:
        # Add separator line before final yearly total
        table.add_row(["-" * 10, "-" * 10, "-" * 15, "-" * 15, "-" * 15, "-" * 15, "-" * 15])
        
        yearly_total = yearly_stats[current_year]
        table.add_row([
            f"{current_year} Total",
            yearly_total['trades'],
            dollar(yearly_total['profit_total']),
            dollar(yearly_total['commission']),
            dollar(yearly_total['swap']),
            dollar(yearly_total['profit']),
            dollar(yearly_total['basis'])
        ])
    
    print("\nMonthly Tax Summary:")
    print(table)

def export_yearly_report(history, year, output_dir):
    """Export a yearly report with summary and trades in separate tabs"""
    # Filter trades for the specified year
    year_trades = [trade for trade in history 
                  if trade['tradetype'] != 'A-Deposit' 
                  and trade['closetime'].year == year]
    
    if not year_trades:
        return
    
    # Initialize monthly tracking
    monthly_stats = {}
    yearly_stats = {
        'profit': 0,
        'profit_total': 0,
        'commission': 0,
        'swap': 0,
        'basis': 0,
        'trades': 0
    }
    
    # Process trades
    for trade in year_trades:
        year_month = trade['closetime'].strftime('%Y-%m')
        
        if year_month not in monthly_stats:
            monthly_stats[year_month] = {
                'profit': 0,
                'profit_total': 0,
                'commission': 0,
                'swap': 0,
                'basis': 0,
                'trades': 0
            }
        
        # Add trade statistics to monthly totals
        monthly_stats[year_month]['profit'] += trade['profit']
        monthly_stats[year_month]['profit_total'] += trade['profit_total']
        monthly_stats[year_month]['commission'] += trade['commission']
        monthly_stats[year_month]['swap'] += trade['swap']
        monthly_stats[year_month]['basis'] += calculate_basis(trade)
        monthly_stats[year_month]['trades'] += 1
        
        # Add to yearly totals
        yearly_stats['profit'] += trade['profit']
        yearly_stats['profit_total'] += trade['profit_total']
        yearly_stats['commission'] += trade['commission']
        yearly_stats['swap'] += trade['swap']
        yearly_stats['basis'] += calculate_basis(trade)
        yearly_stats['trades'] += 1
    
    # Prepare summary data
    summary_data = []
    
    # Add monthly data
    for month in sorted(monthly_stats.keys()):
        stats = monthly_stats[month]
        summary_data.append({
            'Period': month,
            'Trades': stats['trades'],
            'Total Profit': stats['profit_total'],
            'Commission': stats['commission'],
            'Swap': stats['swap'],
            'Net Profit': stats['profit'],
            'Basis': stats['basis']
        })
    
    # Add yearly total
    summary_data.append({
        'Period': f"{year} Total",
        'Trades': yearly_stats['trades'],
        'Total Profit': yearly_stats['profit_total'],
        'Commission': yearly_stats['commission'],
        'Swap': yearly_stats['swap'],
        'Net Profit': yearly_stats['profit'],
        'Basis': yearly_stats['basis']
    })
    
    # Prepare trades data with new column order
    trades_data = []
    for trade in year_trades:
        trades_data.append({
            'Account Number': trade['accountnumber'],
            'Open Time': trade['opentime'],
            'Close Time': trade['closetime'],
            'Symbol': trade['symbol'],
            'Type': trade['tradetype'],
            'Lot Size': trade['lotsize'],
            'Open Price': trade['openprice'],
            'Close Price': trade['takeprofit'],
            'Gross Profit': trade['profit_total'],
            'Commission': trade['commission'],
            'Interest': trade['swap'],
            'Net Profit': trade['profit'],
            'Basis': calculate_basis(trade)
        })
    
    # Create Excel file
    filename = os.path.join(output_dir, f'trades_{year}.xlsx')
    with pd.ExcelWriter(filename, engine='openpyxl') as writer:
        # Export summary
        summary_df = pd.DataFrame(summary_data)
        summary_df.to_excel(writer, sheet_name='Summary', index=False)
        
        # Export trades with specified column order
        trades_df = pd.DataFrame(trades_data)
        column_order = [
            'Account Number', 'Open Time', 'Close Time', 'Symbol', 'Type',
            'Lot Size', 'Open Price', 'Close Price', 'Gross Profit',
            'Commission', 'Interest', 'Net Profit', 'Basis'
        ]
        trades_df = trades_df[column_order]
        trades_df.to_excel(writer, sheet_name='Trades', index=False)
        
        # Format summary sheet
        summary_sheet = writer.sheets['Summary']
        
        # Format columns
        for idx, col in enumerate(summary_df.columns):
            # Set column width
            max_length = max(
                summary_df[col].astype(str).apply(len).max(),
                len(col)
            ) + 2
            summary_sheet.column_dimensions[chr(65 + idx)].width = min(max_length, 20)
            
            # Format numeric columns
            if col != 'Period':
                for cell in summary_sheet[chr(65 + idx)][1:]:
                    if col == 'Trades':
                        cell.number_format = '#,##0'
                    else:
                        cell.number_format = '$#,##0.00'
        
        # Format header
        for cell in summary_sheet[1]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color='CCCCCC', end_color='CCCCCC', fill_type='solid')
        
        # Freeze header row
        summary_sheet.freeze_panes = 'A2'
        
        # Format yearly total
        last_row = len(summary_data)
        for col in range(1, summary_sheet.max_column + 1):
            cell = summary_sheet.cell(row=last_row, column=col)
            cell.font = Font(bold=True)
            cell.border = Border(
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        
        # Format trades sheet
        trades_sheet = writer.sheets['Trades']
        
        # Format columns
        for idx, col in enumerate(trades_df.columns):
            # Set column width
            max_length = max(
                trades_df[col].astype(str).apply(len).max(),
                len(col)
            ) + 2
            trades_sheet.column_dimensions[chr(65 + idx)].width = min(max_length, 30)
            
            # Format numeric columns
            if col in ['Open Price', 'Close Price']:
                for cell in trades_sheet[chr(65 + idx)][1:]:
                    cell.number_format = '#,##0.00000'
            elif col in ['Lot Size', 'Gross Profit', 'Commission', 'Interest', 'Net Profit', 'Basis']:
                for cell in trades_sheet[chr(65 + idx)][1:]:
                    cell.number_format = '#,##0.00'
        
        # Format header
        for cell in trades_sheet[1]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color='CCCCCC', end_color='CCCCCC', fill_type='solid')
        
        # Freeze header row
        trades_sheet.freeze_panes = 'A2'
    
    print(f"Exported {year} report with {len(year_trades)} trades to {filename}")

def print_yearly_trade_counts(history):
    """Print total number of trades by year"""
    # Skip deposits when counting trades
    trades_only = [item for item in history if item['tradetype'] != 'A-Deposit']
    
    # Group trades by year
    yearly_trades = {}
    for trade in trades_only:
        year = trade['closetime'].year
        if year not in yearly_trades:
            yearly_trades[year] = 0
        yearly_trades[year] += 1
    
    # Print results
    print("\nTrades by Year:")
    print("-" * 20)
    for year in sorted(yearly_trades.keys()):
        print(f"{year}: {yearly_trades[year]:,} trades")

def print_yearly_volume(history):
    """Print total trade volume (in dollars) by year"""
    # Skip deposits when counting volume
    trades_only = [item for item in history if item['tradetype'] != 'A-Deposit']
    
    # Group trades by year
    yearly_volume = {}
    for trade in trades_only:
        year = trade['closetime'].year
        if year not in yearly_volume:
            yearly_volume[year] = 0
        # Use the same calculation as basis to ensure consistency
        yearly_volume[year] += calculate_basis(trade)
    
    # Print results
    print("\nTrade Volume by Year: (total basis)")
    print("-" * 20)
    for year in sorted(yearly_volume.keys()):
        print(f"{year}: {dollar(yearly_volume[year], False)}")

def print_yearly_trade_frequency(history):
    """Print trade frequency (trades per trading day) by year"""
    trades_only = [item for item in history if item['tradetype'] != 'A-Deposit']
    
    yearly_trades = {}
    yearly_first_trade = {}
    yearly_last_trade = {}
    
    for trade in trades_only:
        year = trade['closetime'].year
        if year not in yearly_trades:
            yearly_trades[year] = 0
            yearly_first_trade[year] = trade['closetime']
            yearly_last_trade[year] = trade['closetime']
        
        yearly_trades[year] += 1
        yearly_first_trade[year] = min(yearly_first_trade[year], trade['closetime'])
        yearly_last_trade[year] = max(yearly_last_trade[year], trade['closetime'])
    
    print("\nTrade Frequency by Year:")
    print("-" * 20)
    for year in sorted(yearly_trades.keys()):
        trading_days = get_trading_days_in_period(yearly_first_trade[year], yearly_last_trade[year])
        trades_per_day = yearly_trades[year] / trading_days
        print(f"{year}: {trades_per_day:.1f} trades/trading day ({yearly_trades[year]:,} trades in {trading_days} trading days)")

def print_trade_duration_stats(history, show_detailed=False):
    """Print trade duration statistics broken down by year"""
    trades_only = [item for item in history if item['tradetype'] != 'A-Deposit']
    
    # Calculate total swap fees by year
    swap_by_year = {}
    total_swap = 0
    
    for trade in trades_only:
        year = trade['closetime'].year
        if year not in swap_by_year:
            swap_by_year[year] = 0
        swap_by_year[year] += trade.get('swap', 0)
        total_swap += trade.get('swap', 0)
    
    # Group trades by year for duration stats
    trades_by_year = {}
    for trade in trades_only:
        year = trade['closetime'].year
        if year not in trades_by_year:
            trades_by_year[year] = []
        duration = (trade['closetime'] - trade['opentime']).total_seconds() / 60  # in minutes
        trades_by_year[year].append(duration)
    
    print("\nTrade Duration Statistics by Year:")
    print("-" * 70)
    
    table = PrettyTable()
    table.field_names = ["Year", "Avg Duration", "Min Duration", "Max Duration", "Median Duration", "# Trades", "Total Swap"]
    table.align = "r"
    table.align["Year"] = "l"
    
    for year in sorted(trades_by_year.keys()):
        durations = trades_by_year[year]
        avg_duration = sum(durations) / len(durations)
        min_duration = min(durations)
        max_duration = max(durations)
        median_duration = sorted(durations)[len(durations)//2]
        
        if show_detailed:
            # Count trades in different duration brackets
            under_5min = sum(1 for d in durations if d < 5)
            under_1hour = sum(1 for d in durations if d < 60)
            over_1hour = sum(1 for d in durations if d >= 60)
            
            total_trades = len(durations)
            
            # Print distribution for this year
            print(f"\n{year} Duration Distribution:")
            print(f"Under 5 minutes: {under_5min:,} trades ({under_5min/total_trades*100:.1f}%)")
            print(f"Under 1 hour: {under_1hour:,} trades ({under_1hour/total_trades*100:.1f}%)")
            print(f"Over 1 hour: {over_1hour:,} trades ({over_1hour/total_trades*100:.1f}%)")
        
        # Convert to hours for the table
        table.add_row([
            year,
            f"{avg_duration/60:.1f}h",
            f"{min_duration/60:.1f}h",
            f"{max_duration/60:.1f}h",
            f"{median_duration/60:.1f}h",
            f"{len(durations):,}",
            dollar(swap_by_year.get(year, 0))
        ])
    
    print("\n" + str(table))
    print(f"\nTotal Interest (Swap) Paid: {dollar(total_swap)}")

def print_monthly_summary(history):
    """Print monthly summary of deposits, withdrawals, profits, and balances with yearly subtotals"""
    # Initialize monthly tracking
    monthly_stats = {}
    yearly_stats = {}
    
    # Process all transactions
    for item in history:
        # Use opentime for deposits, closetime for trades
        if item['tradetype'] == 'A-Deposit':
            year_month = item['opentime'].strftime('%Y-%m')
            year = item['opentime'].strftime('%Y')
        else:
            year_month = item['closetime'].strftime('%Y-%m')
            year = item['closetime'].strftime('%Y')
        
        if year_month not in monthly_stats:
            monthly_stats[year_month] = {
                'deposits': 0,
                'withdrawals': 0,
                'profit': 0,
                'balance': 0
            }
        
        if year not in yearly_stats:
            yearly_stats[year] = {
                'deposits': 0,
                'withdrawals': 0,
                'profit': 0,
                'balance': 0
            }
            
        if item['tradetype'] == 'A-Deposit':
            if item['amount'] > 0:
                monthly_stats[year_month]['deposits'] += item['amount']
                yearly_stats[year]['deposits'] += item['amount']
            else:
                monthly_stats[year_month]['withdrawals'] += item['amount']
                yearly_stats[year]['withdrawals'] += item['amount']
        else:
            monthly_stats[year_month]['profit'] += item['profit']
            yearly_stats[year]['profit'] += item['profit']
    
    # Calculate running balance
    running_balance = 0
    
    # Create and populate the table
    table = PrettyTable()
    table.field_names = ["Period", "Deposits", "Withdrawals", "Profit", "Balance"]
    
    # Right-align all numeric columns
    table.align["Deposits"] = "r"
    table.align["Withdrawals"] = "r"
    table.align["Profit"] = "r"
    table.align["Balance"] = "r"
    table.align["Period"] = "l"  # Keep period left-aligned
    
    current_year = None
    
    for month in sorted(monthly_stats.keys()):
        year = month[:4]
        
        # Add year subtotal if we're starting a new year
        if current_year is not None and year != current_year:
            # Add separator line before yearly total
            table.add_row(["-" * 10, "-" * 15, "-" * 15, "-" * 15, "-" * 15])
            
            yearly_total = yearly_stats[current_year]
            yearly_total['balance'] = running_balance
            table.add_row([
                f"{current_year} Total",
                dollar(yearly_total['deposits'], True),
                dollar(yearly_total['withdrawals'], True),
                dollar(yearly_total['profit'], True),
                dollar(yearly_total['balance'], True)
            ])
            
            # Add separator line after yearly total
            table.add_row(["-" * 10, "-" * 15, "-" * 15, "-" * 15, "-" * 15])
        
        current_year = year
        
        # Add monthly row
        stats = monthly_stats[month]
        running_balance += stats['deposits'] + stats['withdrawals'] + stats['profit']
        stats['balance'] = running_balance
        
        table.add_row([
            month,
            dollar(stats['deposits'], True),
            dollar(stats['withdrawals'], True),
            dollar(stats['profit'], True),
            dollar(stats['balance'], True)
        ])
    
    # Add final year subtotal
    if current_year is not None:
        # Add separator line before final yearly total
        table.add_row(["-" * 10, "-" * 15, "-" * 15, "-" * 15, "-" * 15])
        
        yearly_total = yearly_stats[current_year]
        yearly_total['balance'] = running_balance
        table.add_row([
            f"{current_year} Total",
            dollar(yearly_total['deposits'], True),
            dollar(yearly_total['withdrawals'], True),
            dollar(yearly_total['profit'], True),
            dollar(yearly_total['balance'], True)
        ])
    
    print("\nMonthly Financial Summary (with Yearly Subtotals):")
    print(table)

def parse_args():
    """Parse command line arguments"""
    parser = argparse.ArgumentParser(description='Analyze forex trading results for tax purposes')
    parser.add_argument('--detailed', action='store_true', 
                       help='Show detailed statistics including duration distributions')
    parser.add_argument('--output-dir', default=OUTPUT_DIRECTORY,
                       help=f'Output directory for Excel reports (default: {OUTPUT_DIRECTORY})')
    return parser.parse_args()

def main():
    """Main function"""
    print("Forex Tax Analytics Tool")
    print("=" * 50)
    
    args = parse_args()
    
    # Create output directory
    os.makedirs(args.output_dir, exist_ok=True)
    
    # Load all data sources
    history = []
    for data_source in CSV_FILES:
        source = data_source['source']
        source_type = data_source['type']
        description = data_source.get('description', source)
        
        print(f"Loading data from: {description}")
        
        if source_type == 'fxblue':
            trades = load_fxblue_data(source)
        elif source_type == 'file':
            trades = load_csv_data(source)
        else:
            print(f"  Error: Unknown source type '{source_type}'. Use 'fxblue' or 'file'.")
            continue
            
        history.extend(trades)
        print(f"  Loaded {len(trades)} records")
    
    if not history:
        print("\nNo trade history found from any data sources!")
        print("Please check your configuration in the CSV_FILES section.")
        return
    
    print(f"\nTotal records loaded: {len(history)}")
    
    # Data validation - check for potential issues
    current_date = datetime.now()
    future_trades = [item for item in history if item.get('closetime') and item['closetime'] > current_date]
    if future_trades:
        print(f"\n⚠️  WARNING: Found {len(future_trades)} trades with future close dates.")
        print("    This could indicate timezone issues or data quality problems.")
        latest_future = max(trade['closetime'] for trade in future_trades)
        print(f"    Latest future date: {latest_future}")
        print("    Please verify your data sources are correct.\n")
    
    # Remove internal transfers
    history = removeTransfers(history)
    history.sort(key=lambda x: (x["opentime"], x['tradetype']))
    
    # Ensure we have valid start and end dates
    if history:
        start_date = min(item["opentime"] for item in history)
        end_date = max(item["closetime"] if "closetime" in item else item["opentime"] for item in history)
        print(f"Analyzing trades from {start_date.date()} to {end_date.date()}")
    
    # Generate reports
    print("\n" + "=" * 50)
    print("GENERATING REPORTS")
    print("=" * 50)
    
    # Print summary to console
    print_monthly_tax_summary(history)
    
    # Export yearly reports
    years = sorted(set(trade['closetime'].year for trade in history if trade['tradetype'] != 'A-Deposit'))
    print(f"\nExporting yearly reports to: {args.output_dir}")
    for year in years:
        export_yearly_report(history, year, args.output_dir)
    
    # Print additional statistics
    print_monthly_summary(history)
    print_trade_duration_stats(history, show_detailed=args.detailed)
    print_yearly_trade_counts(history)
    print_yearly_volume(history)
    print_yearly_trade_frequency(history)
    
    print("\n" + "=" * 50)
    print("ANALYSIS COMPLETE")
    print("=" * 50)
    print(f"Excel reports saved to: {os.path.abspath(args.output_dir)}")
    
    # Final data quality summary
    if future_trades:
        print(f"\n⚠️  Note: {len(future_trades)} trades with future dates were included in the analysis.")
        print("    Please review your data sources if this seems incorrect.")

if __name__ == '__main__':
    main() 