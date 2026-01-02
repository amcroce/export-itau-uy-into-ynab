#!/usr/bin/env python3
"""
Itau Bank Statement to OFX Converter for YNAB
Converts Uruguayan Itau debit card statements to OFX format,
handling REDIVA (IVA refunds) by matching them to original purchases.
"""

import pandas as pd
import json
import re
from datetime import datetime
from pathlib import Path
import argparse
from typing import Dict, List, Tuple, Optional
from dataclasses import dataclass


@dataclass
class Transaction:
    """Represents a single transaction"""
    date: datetime
    payee: str
    amount: float  # Negative for debits, positive for credits
    reference: str
    memo: str = ""
    merchant: str = ""  # Store merchant name for REDIVA matching
    fitid: str = ""  # Unique transaction ID for OFX
    posted_date: datetime = None  # Fecha column - used for REDIVA matching


class ItauToOFXConverter:
    def __init__(self, payee_mapping_file: str = "payee_mapping.json"):
        self.transactions: List[Transaction] = []
        self.log_messages: List[str] = []
        self.rediva_cache: Dict[Tuple[str, str], List[Tuple[int, float]]] = {}  # (merchant, date_key) -> [(row, amount)]
        self.payee_mapping = self._load_payee_mapping(payee_mapping_file)

    def _load_payee_mapping(self, filename: str) -> Dict[str, str]:
        """Load payee mapping from JSON file, create default if doesn't exist"""
        path = Path(filename)
        if path.exists():
            with open(path, 'r', encoding='utf-8') as f:
                return json.load(f)
        else:
            # Create default mapping file
            default_mapping = {
                "SUPER EL PIN": "Super Pinar",
                "HOSPITAL EVA": "Hospital Evangélico",
                "DISCO": "Disco",
                "MOSCA HNOS": "Mosca Hnos"
            }
            with open(path, 'w', encoding='utf-8') as f:
                json.dump(default_mapping, f, indent=2, ensure_ascii=False)
            self.log_messages.append(f"Created default payee mapping file: {filename}")
            return default_mapping

    def _parse_reference_date(self, reference: str, posted_date: datetime) -> datetime:
        """Extract actual transaction date from reference field (DDMMYY format)"""
        if not isinstance(reference, str):
            return posted_date

        # Look for DDMMYY pattern (6 digits)
        match = re.search(r'\b(\d{6})\b', reference)
        if match:
            date_str = match.group(1)
            try:
                day = int(date_str[0:2])
                month = int(date_str[2:4])
                year = int(date_str[4:6]) + 2000  # Assume 20XX
                return datetime(year, month, day)
            except (ValueError, IndexError):
                pass

        return posted_date

    def _clean_merchant_name(self, concepto: str) -> str:
        """Extract merchant name from concepto field"""
        if not isinstance(concepto, str):
            return ""

        # Remove transaction type prefixes
        concepto = re.sub(r'^(COMPRA|DEVOLUCION|REDIVA \d+)\s*', '', concepto)
        return concepto.strip()

    def _map_payee(self, merchant: str) -> str:
        """Map merchant name to YNAB payee using mapping file"""
        # Try exact match first
        if merchant in self.payee_mapping:
            return self.payee_mapping[merchant]

        # Try partial match (case insensitive)
        merchant_lower = merchant.lower()
        for key, value in self.payee_mapping.items():
            if key.lower() in merchant_lower or merchant_lower in key.lower():
                return value

        # Return original if no mapping found
        return merchant

    def _generate_fitid(self, row_num: int, date: datetime, amount: float) -> str:
        """Generate unique transaction ID for OFX"""
        date_str = date.strftime("%Y%m%d")
        amount_str = str(abs(int(amount * 100))).zfill(10)
        return f"{date_str}{amount_str}{row_num:04d}"

    def _match_rediva_to_purchase(self, rediva_row: int, merchant: str, rediva_amount: float,
                                  date: datetime, all_transactions: List[Transaction],
                                  used_purchases: set) -> Optional[int]:
        """Find matching purchase for REDIVA and return its index"""
        # Match by exact posted date (Fecha) first
        exact_date_key = date.strftime("%Y%m%d")

        # Look for purchases from this merchant on the EXACT same posted date
        matching_purchases = []
        for trans_idx, trans in enumerate(all_transactions):
            # Skip already used purchases
            if trans_idx in used_purchases:
                continue

            trans_merchant = trans.merchant  # Use stored merchant name for matching
            # Use posted_date (Fecha) for matching
            trans_posted = trans.posted_date if trans.posted_date else trans.date
            if (trans_merchant == merchant and
                trans_posted.strftime("%Y%m%d") == exact_date_key and
                trans.amount < 0):  # Only match to debits (purchases)
                matching_purchases.append((trans_idx, trans))

        if not matching_purchases:
            # No match found - will be logged as unmatched
            return None

        # Sort by largest purchase amount first (most expensive)
        # This prioritizes matching REDIVAs to the biggest purchase
        matching_purchases.sort(key=lambda x: abs(x[1].amount), reverse=True)

        trans_idx, trans = matching_purchases[0]

        # Log the match (actual adjustment happens later)
        original_amount = trans.amount
        new_amount = original_amount + rediva_amount  # rediva_amount is positive, so this reduces the charge
        rediva_percentage = (abs(rediva_amount) / abs(original_amount)) * 100 if original_amount != 0 else 0

        self.log_messages.append(
            f"Row {rediva_row}: Matched REDIVA +{rediva_amount:.2f} ({rediva_percentage:.2f}%) to transaction "
            f"on {trans.posted_date.strftime('%Y-%m-%d')} for {merchant}. "
            f"Will adjust amount from {original_amount:.2f} to {new_amount:.2f}"
        )
        return trans_idx

    def parse_xls(self, filepath: str) -> None:
        """Parse Itau XLS statement"""
        df = pd.read_excel(filepath, header=None)

        # Find the header row (contains "Fecha", "Concepto", etc.)
        header_row = None
        for idx, row in df.iterrows():
            if any('Fecha' in str(val) for val in row if pd.notna(val)):
                header_row = idx
                break

        if header_row is None:
            raise ValueError("Could not find header row in XLS file")

        # Set column names
        df.columns = df.iloc[header_row]
        df = df.iloc[header_row + 1:].reset_index(drop=True)

        # First pass: collect ALL transactions including REDIVA
        all_transactions = []
        rediva_entries = []  # Store REDIVA info for matching: (row_num, merchant, amount, posted_date)

        for idx, row in df.iterrows():
            actual_row_num = idx + header_row + 2  # +2 for 0-indexing and header

            fecha = row.get('Fecha')
            concepto = row.get('Concepto')
            debito = row.get('Débito')
            credito = row.get('Crédito')
            referencia = row.get('Referencia')

            # Skip rows without date or concepto
            if pd.isna(fecha) or pd.isna(concepto):
                continue

            # Skip balance rows
            if 'SALDO' in str(concepto).upper():
                continue

            # Parse date
            try:
                posted_date = pd.to_datetime(fecha, dayfirst=True)
            except Exception as e:
                self.log_messages.append(f"Row {actual_row_num}: Invalid date format: {fecha}")
                continue

            # Determine transaction date from reference (for OFX export)
            trans_date = self._parse_reference_date(str(referencia), posted_date)

            # Check transaction type first to determine how to handle credits
            concepto_str = str(concepto).strip()

            # Determine if this is a REDIVA (special case for credits)
            is_rediva = concepto_str.startswith('REDIVA')

            # Calculate amount
            # Débito = money OUT (negative in OFX)
            # Crédito = depends on transaction type:
            #   - REDIVA: money OUT (negative, but stored for matching)
            #   - Regular credits (deposits, transfers IN): money IN (positive)
            amount = 0.0
            if pd.notna(debito) and debito != 0:
                amount = -float(debito)
            elif pd.notna(credito) and credito != 0:
                if is_rediva:
                    # REDIVAs will be skipped and matched to purchases
                    # Store as positive for matching logic
                    rediva_amount = abs(float(credito))
                    merchant = self._clean_merchant_name(concepto_str)
                    rediva_entries.append((actual_row_num, merchant, rediva_amount, posted_date))
                    continue  # Don't create transaction for REDIVA itself
                else:
                    # Regular credits are money IN (positive)
                    amount = float(credito)
            else:
                self.log_messages.append(f"Row {actual_row_num}: No debit or credit amount found")
                continue

            # Regular transaction
            merchant = self._clean_merchant_name(concepto_str)
            payee = self._map_payee(merchant)

            # Use Referencia column for memo
            memo = ""
            if pd.notna(referencia):
                ref_str = str(referencia).strip()
                # Skip if referencia only contains date pattern and name (e.g., "021125 ALVARO CROCE")
                # Pattern: DDMMYY followed by name
                if not re.match(r'^\d{6}\s+[A-Z\s]+$', ref_str):
                    memo = ref_str

            if 'TRASPASO' in concepto_str:
                memo = concepto_str  # Keep full description for transfers

            trans = Transaction(
                date=trans_date,
                payee=payee,
                amount=amount,
                reference=str(referencia) if pd.notna(referencia) else "",
                memo=memo,
                merchant=merchant,  # Store for REDIVA matching
                fitid=self._generate_fitid(actual_row_num, trans_date, amount),
                posted_date=posted_date  # Store Fecha for REDIVA matching
            )

            all_transactions.append(trans)

        # Second pass: match REDIVA entries to transactions and adjust amounts
        # Group REDIVAs by merchant and date for smarter matching
        rediva_by_merchant_date = {}  # (merchant, date_key) -> [(row, amount)]
        for rediva_row, merchant, rediva_amount, trans_date in rediva_entries:
            date_key = trans_date.strftime("%Y%m%d")
            key = (merchant, date_key)
            if key not in rediva_by_merchant_date:
                rediva_by_merchant_date[key] = []
            rediva_by_merchant_date[key].append((rediva_row, rediva_amount))

        rediva_adjustments = {}  # trans_idx -> adjustment amount
        used_purchases = set()  # Track which purchases already have a REDIVA matched
        unmatched_redivas = []  # Track unmatched REDIVAs for logging

        # Process each merchant+date group
        for (merchant, date_key), rediva_list in rediva_by_merchant_date.items():
            # Find all matching purchases for this merchant and date
            matching_purchases = []
            for trans_idx, trans in enumerate(all_transactions):
                if trans_idx in used_purchases:
                    continue
                trans_merchant = trans.merchant
                trans_posted = trans.posted_date if trans.posted_date else trans.date
                if (trans_merchant == merchant and
                    trans_posted.strftime("%Y%m%d") == date_key and
                    trans.amount < 0):
                    matching_purchases.append((trans_idx, trans))

            # Sort purchases by amount (largest first)
            matching_purchases.sort(key=lambda x: abs(x[1].amount), reverse=True)

            # Sort REDIVAs by amount (largest first)
            rediva_list.sort(key=lambda x: x[1], reverse=True)

            # Match largest REDIVA to largest purchase, etc.
            for i, (rediva_row, rediva_amount) in enumerate(rediva_list):
                if i < len(matching_purchases):
                    trans_idx, trans = matching_purchases[i]

                    # Mark as used and record adjustment
                    used_purchases.add(trans_idx)
                    rediva_adjustments[trans_idx] = rediva_amount

                    # Log the match
                    original_amount = trans.amount
                    new_amount = original_amount + rediva_amount
                    rediva_percentage = (abs(rediva_amount) / abs(original_amount)) * 100 if original_amount != 0 else 0
                    self.log_messages.append(
                        f"Row {rediva_row}: Matched REDIVA +{rediva_amount:.2f} ({rediva_percentage:.2f}%) to transaction "
                        f"on {trans.posted_date.strftime('%Y-%m-%d')} for {merchant}. "
                        f"Will adjust amount from {original_amount:.2f} to {new_amount:.2f}"
                    )
                else:
                    # No matching purchase found
                    unmatched_redivas.append((rediva_row, merchant, rediva_amount, date_key))

        # Log unmatched REDIVAs at the end
        if unmatched_redivas:
            self.log_messages.append("\n=== UNMATCHED REDIVAs (manual review needed) ===")
            for rediva_row, merchant, rediva_amount, date_key in unmatched_redivas:
                # date_key is already a string in YYYYMMDD format, convert to readable format
                from datetime import datetime
                date_obj = datetime.strptime(date_key, "%Y%m%d")
                self.log_messages.append(
                    f"Row {rediva_row}: REDIVA +{rediva_amount:.2f} for {merchant} "
                    f"on {date_obj.strftime('%Y-%m-%d')} - No matching purchase found on same date"
                )

        # Apply all adjustments
        for trans_idx, adjustment in rediva_adjustments.items():
            all_transactions[trans_idx].amount += adjustment

        # Store final transactions
        self.transactions = all_transactions

    def generate_ofx(self, account_id: str, output_file: str) -> None:
        """Generate OFX file from parsed transactions"""

        # Sort transactions by date
        self.transactions.sort(key=lambda x: x.date)

        if not self.transactions:
            raise ValueError("No transactions to export")

        # Get date range
        start_date = self.transactions[0].date
        end_date = self.transactions[-1].date
        current_time = datetime.now()

        # Build OFX content
        ofx_content = f"""OFXHEADER:100
DATA:OFXSGML
VERSION:102
SECURITY:NONE
ENCODING:USASCII
CHARSET:1252
COMPRESSION:NONE
OLDFILEUID:NONE
NEWFILEUID:NONE

<OFX>
<SIGNONMSGSRSV1>
<SONRS>
<STATUS>
<CODE>0
<SEVERITY>INFO
</STATUS>
<DTSERVER>{current_time.strftime('%Y%m%d%H%M%S')}
<LANGUAGE>ENG
</SONRS>
</SIGNONMSGSRSV1>
<BANKMSGSRSV1>
<STMTTRNRS>
<TRNUID>1
<STATUS>
<CODE>0
<SEVERITY>INFO
</STATUS>
<STMTRS>
<CURDEF>USD
<BANKACCTFROM>
<BANKID>ITAU
<ACCTID>{account_id}
<ACCTTYPE>CHECKING
</BANKACCTFROM>
<BANKTRANLIST>
<DTSTART>{start_date.strftime('%Y%m%d')}
<DTEND>{end_date.strftime('%Y%m%d')}
"""

        # Add transactions
        for trans in self.transactions:
            trntype = "DEBIT" if trans.amount < 0 else "CREDIT"
            ofx_content += f"""<STMTTRN>
<TRNTYPE>{trntype}
<DTPOSTED>{trans.date.strftime('%Y%m%d')}
<TRNAMT>{trans.amount:.2f}
<FITID>{trans.fitid}
<NAME>{trans.payee[:32]}
<MEMO>{trans.memo[:255]}
</STMTTRN>
"""

        # Close OFX structure
        ofx_content += """</BANKTRANLIST>
</STMTRS>
</STMTTRNRS>
</BANKMSGSRSV1>
</OFX>
"""

        # Write to file
        with open(output_file, 'w', encoding='utf-8') as f:
            f.write(ofx_content)

        print(f"Generated OFX file: {output_file}")
        print(f"Transactions: {len(self.transactions)}")

    def write_log(self, log_file: str) -> None:
        """Write processing log to file"""
        with open(log_file, 'w', encoding='utf-8') as f:
            f.write("Itau to OFX Conversion Log\n")
            f.write("=" * 50 + "\n\n")

            if not self.log_messages:
                f.write("No issues found. All transactions processed successfully.\n")
            else:
                f.write(f"Total issues: {len(self.log_messages)}\n\n")
                for msg in self.log_messages:
                    f.write(f"{msg}\n")

        print(f"Log file written: {log_file}")


def main():
    parser = argparse.ArgumentParser(
        description='Convert Itau bank statement XLS to OFX for YNAB import'
    )
    parser.add_argument('input_file', help='Input XLS file from Itau')
    parser.add_argument('-o', '--output', default='itau_statement.ofx',
                        help='Output OFX file (default: itau_statement.ofx)')
    parser.add_argument('-l', '--log', default='conversion.log',
                        help='Log file (default: conversion.log)')
    parser.add_argument('-a', '--account', default='8604726',
                        help='Account number (default: 8604726)')
    parser.add_argument('-m', '--mapping', default='payee_mapping.json',
                        help='Payee mapping file (default: payee_mapping.json)')

    args = parser.parse_args()

    # Create converter
    converter = ItauToOFXConverter(args.mapping)

    # Process
    print(f"Processing {args.input_file}...")
    converter.parse_xls(args.input_file)

    # Generate outputs
    converter.generate_ofx(args.account, args.output)
    converter.write_log(args.log)

    print("\nConversion complete!")
    if converter.log_messages:
        print(f"Check {args.log} for details on unprocessed transactions.")


if __name__ == '__main__':
    main()
