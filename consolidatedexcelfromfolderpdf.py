"""
PDF Bank Statement to Excel Converter
Extract transactions from PDF bank statements and credit card statements and save to Excel format.

Requirements:
pip install pypdf2 pandas openpyxl pdfplumber

Usage:
python bank_statement_converter.py <folder_path>
"""

import re
import sys
import pdfplumber
import pandas as pd
from datetime import datetime
from pathlib import Path


class BankStatementConverter:
    def __init__(self, pdf_path):
        self.pdf_path = pdf_path
        self.transactions = []
        self.opening_balance = None
        self.is_credit_card = False
    
    def extract_transactions(self):
        """Extract transactions from PDF bank statement using table extraction."""
        print(f"\nProcessing: {self.pdf_path}")
        
        with pdfplumber.open(self.pdf_path) as pdf:
            for page_num, page in enumerate(pdf.pages, 1):
                print(f"  Processing page {page_num}...")
                
                # Get text to determine if it's a credit card statement
                text = page.extract_text()
                if text and ('card number' in text.lower() or 'transactions since' in text.lower()):
                    self.is_credit_card = True
                
                # Extract tables from the page
                tables = page.extract_tables()
                
                if tables:
                    print(f"  Found {len(tables)} table(s) on page {page_num}")
                    
                    for table_idx, table in enumerate(tables):
                        self._parse_table(table, page_num)
                else:
                    print(f"  No tables found on page {page_num}, trying text extraction...")
                    if text:
                        if self.is_credit_card:
                            self._parse_credit_card_text(text, page_num)
                        else:
                            self._parse_transactions_from_text(text, page_num)
        
        print(f"  Extracted {len(self.transactions)} transactions")
        return self.transactions
    
    def _parse_table(self, table, page_num):
        """Parse transactions from extracted table data."""
        if not table or len(table) < 2:
            return
        
        # Find header row (look for key columns)
        header_row = None
        header_idx = 0
        
        for idx, row in enumerate(table[:5]):  # Check first 5 rows for headers
            if row and any(cell for cell in row if cell and ('Date' in str(cell) or 'Description' in str(cell) or 'TRANS' in str(cell))):
                header_row = row
                header_idx = idx
                break
        
        if not header_row:
            return
        
        # Identify column indices
        date_col = None
        posting_date_col = None
        desc_col = None
        debit_col = None
        credit_col = None
        balance_col = None
        amount_col = None
        
        for idx, header in enumerate(header_row):
            if header:
                header_lower = str(header).lower()
                if 'trans' in header_lower and 'date' in header_lower:
                    date_col = idx
                elif 'posting' in header_lower and 'date' in header_lower:
                    posting_date_col = idx
                elif 'date' in header_lower and date_col is None:
                    date_col = idx
                elif 'description' in header_lower:
                    desc_col = idx
                elif 'debit' in header_lower:
                    debit_col = idx
                elif 'credit' in header_lower:
                    credit_col = idx
                elif 'balance' in header_lower:
                    balance_col = idx
                elif 'amount' in header_lower:
                    amount_col = idx
        
        # Parse data rows
        for row in table[header_idx + 1:]:
            if not row or len(row) == 0:
                continue
            
            # Skip rows that are all None or empty
            if all(cell is None or str(cell).strip() == '' for cell in row):
                continue
            
            # Get date (prefer trans date over posting date)
            date_str = None
            if date_col is not None and date_col < len(row):
                date_str = row[date_col]
            if posting_date_col is not None and posting_date_col < len(row) and not date_str:
                date_str = row[posting_date_col]
            
            description = row[desc_col] if desc_col is not None and desc_col < len(row) else None
            
            # Parse amounts based on statement type
            if self.is_credit_card:
                # Credit card: amount column may have CR suffix
                amount_str = row[amount_col] if amount_col is not None and amount_col < len(row) else None
                
                if amount_str:
                    # Check for CR suffix
                    amount_str = str(amount_str).strip()
                    is_credit = 'CR' in amount_str.upper()
                    
                    # Remove CR and parse
                    amount_str_clean = amount_str.replace('CR', '').replace('cr', '').strip()
                    amount = self._parse_amount(amount_str_clean) if amount_str_clean else None
                    
                    # CR means credit (payment/refund), no CR means debit (charge)
                    debit = None if is_credit else amount
                    credit = amount if is_credit else None
                    balance = None
                else:
                    debit = None
                    credit = None
                    balance = None
            else:
                # Bank statement: debit, credit, balance columns
                debit_str = row[debit_col] if debit_col is not None and debit_col < len(row) else None
                credit_str = row[credit_col] if credit_col is not None and credit_col < len(row) else None
                balance_str = row[balance_col] if balance_col is not None and balance_col < len(row) else None
                
                debit = self._parse_amount(debit_str) if debit_str else None
                credit = self._parse_amount(credit_str) if credit_str else None
                balance = self._parse_amount(balance_str) if balance_str else None
            
            # Check for opening balance
            if description and 'opening balance' in str(description).lower():
                self.opening_balance = balance
            
            transaction = {
                'Date': str(date_str).strip() if date_str else '',
                'Description': str(description).strip() if description else '',
                'Debit': debit if debit else '',
                'Credit': credit if credit else '',
                'Balance': balance if balance else ''
            }
            
            self.transactions.append(transaction)
    
    def _parse_credit_card_text(self, text, page_num):
        """
        Parse credit card transaction lines from text.
        Format: Trans Date | Posting Date | Description | Amount (with optional CR suffix)
        Example: "Mar. 28 Mar. 31 COSTCO WHOLESALE W253 BURLINGTON 281.62"
        """
        lines = text.split('\n')
        
        for line in lines:
            # Skip header lines
            if any(skip in line for skip in ['Transactions since', 'Card number:', 
                                             'TRANS DATE', 'POSTING DATE', 'DESCRIPTION', 'AMOUNT']):
                continue
            
            # Pattern for date format "Apr. 5" or "Apr.5" or "Apr 5" - with trailing space captured
            date_pattern = r'(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\.?\s+(\d{1,2})\s*'
            
            # Find ALL dates in the line
            all_matches = list(re.finditer(date_pattern, line, re.IGNORECASE))
            
            if len(all_matches) >= 1:
                # Use the first date as transaction date (just the month and day, not the trailing space)
                trans_date = f"{all_matches[0].group(1)} {all_matches[0].group(2)}"
                
                # Description starts after the LAST date found (usually the posting date)
                # Use the last match's end position to start the description
                if len(all_matches) >= 2:
                    # Multiple dates found - description starts after the last (posting) date
                    desc_start = all_matches[-1].end()
                else:
                    # Only one date - description starts after it
                    desc_start = all_matches[0].end()
                
                # Get remainder after dates
                remainder = line[desc_start:].strip()
                
                # Amount pattern - at the end of line, may have CR suffix
                amount_pattern = r'([\d,]+\.\d{2})\s*(CR)?$'
                amount_match = re.search(amount_pattern, remainder, re.IGNORECASE)
                
                if amount_match:
                    amount_str = amount_match.group(1)
                    is_credit = amount_match.group(2) is not None  # Check for CR suffix
                    amount = self._parse_amount(amount_str)
                    
                    # Description is everything before the amount
                    description = remainder[:amount_match.start()].strip()
                    description = re.sub(r'\s+', ' ', description)
                    
                    # CR suffix means credit (payment/refund), no CR means debit (charge)
                    transaction = {
                        'Date': trans_date,
                        'Description': description,
                        'Debit': '' if is_credit else (amount if amount else ''),
                        'Credit': amount if is_credit and amount else '',
                        'Balance': ''
                    }
                    
                    self.transactions.append(transaction)
    
    def _parse_transactions_from_text(self, text, page_num):
        """
        Parse transaction lines from text (fallback method).
        Format: Date | Description | Debit | Credit | Balance
        """
        lines = text.split('\n')
        
        for line in lines:
            # Skip header lines and account info
            if any(skip in line for skip in ['Transaction details', 'Date Description', 
                                             'BusinessAccount', 'AccountType:', 
                                             'Businessname:', 'fromyouraccount', 'toyouraccount',
                                             'Balance($)']):
                continue
            
            # Check for opening balance
            if 'opening balance' in line.lower() or 'openingbalance' in line.lower():
                # Extract the balance amount
                amount_pattern = r'([\d,]+\.\d{2})'
                amounts = re.findall(amount_pattern, line)
                if amounts:
                    self.opening_balance = self._parse_amount(amounts[-1])  # Last amount is the balance
                    
                    # Also add it as a transaction
                    date_pattern = r'^(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s*(\d{1,2})\s+'
                    date_match = re.search(date_pattern, line, re.IGNORECASE)
                    if date_match:
                        date_str = f"{date_match.group(1)} {date_match.group(2)}"
                        transaction = {
                            'Date': date_str,
                            'Description': 'Opening balance',
                            'Debit': '',
                            'Credit': '',
                            'Balance': self.opening_balance if self.opening_balance else ''
                        }
                        self.transactions.append(transaction)
                continue
            
            # Check for closing totals - skip this line entirely
            if 'closing total' in line.lower():
                continue
            
            # Pattern for date format "Jan 01", "Feb 15", etc. at start of line
            date_pattern = r'^(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s*(\d{1,2})\s+'
            
            date_match = re.search(date_pattern, line, re.IGNORECASE)
            
            if date_match:
                # Keep the date with the day number
                date_str = f"{date_match.group(1)} {date_match.group(2)}"
                
                # Get everything after the date
                remainder = line[date_match.end():].strip()
                
                # Amount pattern - numbers with optional commas and 2 decimal places
                amount_pattern = r'([\d,]+\.\d{2})'
                amounts = re.findall(amount_pattern, remainder)
                
                # Description is everything before the first amount (or entire remainder if no amounts)
                if amounts:
                    # Find position of first amount
                    first_amount_pos = remainder.find(amounts[0])
                    description = remainder[:first_amount_pos].strip()
                    
                    # Clean up description - remove extra spaces
                    description = re.sub(r'\s+', ' ', description)
                    
                    # Parse amounts based on your bank's format:
                    # Format is: Date | Description | Debit (if present) | Credit (if present) | Balance
                    # Most transactions have 2 amounts: Transaction + Balance
                    # Need to determine if transaction is debit or credit based on context
                    
                    debit = None
                    credit = None
                    balance = None
                    
                    if len(amounts) == 3:
                        # All three: debit, credit, balance
                        debit = self._parse_amount(amounts[0])
                        credit = self._parse_amount(amounts[1])
                        balance = self._parse_amount(amounts[2])
                    elif len(amounts) == 2:
                        # Transaction amount + balance
                        transaction_amount = self._parse_amount(amounts[0])
                        balance = self._parse_amount(amounts[1])
                        
                        # Determine if it's debit or credit based on description keywords
                        desc_lower = description.lower()
                        
                        # Credits: deposits, transfers in, refunds, interest, etc.
                        credit_keywords = ['deposit', 'transfer in', 'refund', 'interest', 
                                         'credit', 'reversal', 'reimbursement', 'incoming']
                        
                        # Debits: payments, withdrawals, fees, purchases, etc.
                        debit_keywords = ['payment', 'withdrawal', 'fee', 'purchase', 
                                        'bill payment', 'online bill', 'pre-authorized', 
                                        'debit', 'charge', 'transfer out']
                        
                        # Check for credit keywords
                        is_credit = any(keyword in desc_lower for keyword in credit_keywords)
                        # Check for debit keywords
                        is_debit = any(keyword in desc_lower for keyword in debit_keywords)
                        
                        if is_credit and not is_debit:
                            credit = transaction_amount
                        else:
                            # Default to debit if unclear
                            debit = transaction_amount
                            
                    elif len(amounts) == 1:
                        # Only balance shown (opening balance line already handled above)
                        balance = self._parse_amount(amounts[0])
                    
                else:
                    # No amounts found - skip this line
                    continue
                
                transaction = {
                    'Date': date_str,
                    'Description': description,
                    'Debit': debit if debit else '',
                    'Credit': credit if credit else '',
                    'Balance': balance if balance else ''
                }
                
                # Add the transaction
                self.transactions.append(transaction)
    
    def _parse_amount(self, amount_str):
        """Convert amount string to float."""
        if not amount_str or amount_str == '':
            return None
        
        # Remove currency symbols, spaces, commas, and CR
        cleaned = re.sub(r'[$,\s]', '', str(amount_str))
        cleaned = cleaned.replace('CR', '').replace('cr', '').strip()
        
        if not cleaned or cleaned == '':
            return None
        
        try:
            # Handle parentheses as negative
            if '(' in cleaned or cleaned.startswith('-'):
                cleaned = cleaned.replace('(', '').replace(')', '')
                return -float(cleaned)
            
            return float(cleaned)
        except ValueError:
            return None
    
    def save_to_excel(self, output_path):
        """Save transactions to Excel file."""
        if not self.transactions:
            print("  No transactions found!")
            return
        
        df = pd.DataFrame(self.transactions)
        
        # Try to parse dates properly (add current year if not present)
        current_year = datetime.now().year
        
        # Handle dates that might already be parsed or empty
        def parse_date(x):
            if not x or str(x).strip() == '':
                return pd.NaT
            # If it looks like our format (Jan 01 or Mar. 28), add year
            x_str = str(x).replace('.', '')  # Remove periods from Mar.
            if re.match(r'^[A-Za-z]{3}\s+\d{1,2}$', x_str):
                return f"{x_str} {current_year}"
            return x
        
        df['Date'] = df['Date'].apply(parse_date)
        df['Date'] = pd.to_datetime(df['Date'], format='%b %d %Y', errors='coerce')
        
        # Sort by date
        df = df.sort_values('Date')
        
        # Format date nicely
        df['Date'] = df['Date'].apply(lambda x: x.strftime('%b %d, %Y') if pd.notna(x) else '')
        
        # Format amounts
        df['Debit'] = df['Debit'].apply(lambda x: f"{x:.2f}" if x != '' and pd.notna(x) else "")
        df['Credit'] = df['Credit'].apply(lambda x: f"{x:.2f}" if x != '' and pd.notna(x) else "")
        df['Balance'] = df['Balance'].apply(lambda x: f"{x:.2f}" if x != '' and pd.notna(x) else "")
        
        # For credit cards, remove balance column if all empty
        if self.is_credit_card and df['Balance'].eq('').all():
            df = df.drop(columns=['Balance'])
        
        # Create Excel writer
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Transactions', index=False)
            
            # Auto-adjust column widths
            worksheet = writer.sheets['Transactions']
            for idx, col in enumerate(df.columns):
                max_length = max(
                    df[col].astype(str).apply(len).max(),
                    len(col)
                ) + 2
                worksheet.column_dimensions[chr(65 + idx)].width = max_length
        
        print(f"  Excel file saved: {output_path}")
        print(f"  Summary:")
        print(f"    Total transactions: {len(df)}")
        
        # Calculate totals
        total_debits = df[df['Debit'] != '']['Debit'].apply(lambda x: float(x) if x != '' else 0).sum()
        total_credits = df[df['Credit'] != '']['Credit'].apply(lambda x: float(x) if x != '' else 0).sum()
        
        if self.opening_balance:
            print(f"    Opening balance: ${self.opening_balance:,.2f}")
        print(f"    Total debits: ${total_debits:,.2f}")
        print(f"    Total credits: ${total_credits:,.2f}")
        print(f"    Net: ${(total_credits - total_debits):,.2f}")


def process_folder(folder_path):
    """Process all PDF files in a folder."""
    folder = Path(folder_path)
    
    if not folder.exists():
        print(f"Error: Folder not found: {folder_path}")
        return
    
    if not folder.is_dir():
        print(f"Error: Not a folder: {folder_path}")
        return
    
    # Find all PDF files
    pdf_files = list(folder.glob("*.pdf"))
    
    if not pdf_files:
        print(f"No PDF files found in: {folder_path}")
        return
    
    print(f"\nFound {len(pdf_files)} PDF file(s) to process")
    print("=" * 60)
    
    all_transactions = []  # Store all transactions for consolidated report
    
    for pdf_file in pdf_files:
        try:
            # Generate output filename
            output_excel = pdf_file.parent / f"{pdf_file.stem}_transactions.xlsx"
            
            # Convert
            converter = BankStatementConverter(pdf_file)
            converter.extract_transactions()
            converter.save_to_excel(output_excel)
            
            # Add source file info and collect for consolidated report
            for transaction in converter.transactions:
                transaction['Source File'] = pdf_file.stem
            all_transactions.extend(converter.transactions)
            
        except Exception as e:
            print(f"  Error processing {pdf_file.name}: {str(e)}")
            import traceback
            traceback.print_exc()
            continue
    
    # Generate consolidated Excel
    if all_transactions:
        print("\n" + "=" * 60)
        print("Creating consolidated report...")
        consolidated_path = folder / "ALL_TRANSACTIONS_CONSOLIDATED.xlsx"
        create_consolidated_excel(all_transactions, consolidated_path)
    
    print("\n" + "=" * 60)
    print("✓ All files processed!")


def create_consolidated_excel(all_transactions, output_path):
    """Create a consolidated Excel file with all transactions."""
    if not all_transactions:
        return
    
    df = pd.DataFrame(all_transactions)
    
    # Parse dates
    current_year = datetime.now().year
    
    def parse_date(x):
        if not x or str(x).strip() == '':
            return pd.NaT
        x_str = str(x).replace('.', '')
        if re.match(r'^[A-Za-z]{3}\s+\d{1,2}$', x_str):
            return f"{x_str} {current_year}"
        return x
    
    df['Date'] = df['Date'].apply(parse_date)
    df['Date'] = pd.to_datetime(df['Date'], format='%b %d %Y', errors='coerce')
    
    # Sort by date and source file
    df = df.sort_values(['Source File', 'Date'])
    
    # Format date
    df['Date'] = df['Date'].apply(lambda x: x.strftime('%b %d, %Y') if pd.notna(x) else '')
    
    # Format amounts
    df['Debit'] = df['Debit'].apply(lambda x: f"{x:.2f}" if x != '' and pd.notna(x) else "")
    df['Credit'] = df['Credit'].apply(lambda x: f"{x:.2f}" if x != '' and pd.notna(x) else "")
    df['Balance'] = df['Balance'].apply(lambda x: f"{x:.2f}" if x != '' and pd.notna(x) else "")
    
    # Reorder columns to put Source File first
    cols = ['Source File', 'Date', 'Description', 'Debit', 'Credit', 'Balance']
    df = df[cols]
    
    # Create Excel with formatting
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='All Transactions', index=False)
        
        # Auto-adjust column widths
        worksheet = writer.sheets['All Transactions']
        for idx, col in enumerate(df.columns):
            max_length = max(
                df[col].astype(str).apply(len).max(),
                len(col)
            ) + 2
            worksheet.column_dimensions[chr(65 + idx)].width = max_length
    
    # Calculate summary statistics
    total_debits = df[df['Debit'] != '']['Debit'].apply(lambda x: float(x) if x != '' else 0).sum()
    total_credits = df[df['Credit'] != '']['Credit'].apply(lambda x: float(x) if x != '' else 0).sum()
    
    print(f"  Consolidated Excel saved: {output_path}")
    print(f"  Total transactions across all files: {len(df)}")
    print(f"  Total debits: ${total_debits:,.2f}")
    print(f"  Total credits: ${total_credits:,.2f}")
    print(f"  Net: ${(total_credits - total_debits):,.2f}")


def main():
    if len(sys.argv) < 2:
        print("Usage: python bank_statement_converter.py <folder_path>")
        print("\nExample:")
        print("  python bank_statement_converter.py /path/to/statements/")
        print("  python bank_statement_converter.py .")
        sys.exit(1)
    
    folder_path = sys.argv[1]
    process_folder(folder_path)


if __name__ == "__main__":
    main()