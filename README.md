# Itau Bank Statement to OFX Converter for YNAB

Converts Uruguayan Itau debit card statements (XLS format) to OFX format for YNAB import, automatically handling REDIVA (IVA refunds).

## Features

- ✅ Converts Itau XLS statements to OFX format compatible with YNAB
- ✅ Automatically matches REDIVA (IVA refunds) to original purchases and adjusts amounts
- ✅ Uses actual transaction date from reference field (not posted date)
- ✅ Customizable payee name mapping via JSON config file
- ✅ Detailed logging of all processing steps and any issues

## Quick Start

### 1. Install Dependencies

```bash
pip install pandas xlrd openpyxl
```

### 2. Configure Payee Mapping (Optional)

Edit `payee_mapping.json` to map Itau merchant names to your YNAB payee names:

```json
{
  "SUPER MARKET X": "The Fancy Grocery Palace",
  "COFFEE SHOP Y": "Caffeine Dreams",
  "PIZZA PLACE Z": "Slice of Heaven"
}
```

If the file doesn't exist, it will be created with default mappings on first run.

### 3. Convert Your Statement

```bash
python itau_to_ofx.py Estado_De_Cuenta_1234567.xls
```

This generates:
- `itau_statement.ofx` - Ready to import into YNAB
- `conversion.log` - Details of all transactions and REDIVA matches

### Advanced Usage

```bash
python itau_to_ofx.py INPUT_FILE.xls \
  --output my_statement.ofx \
  --log my_log.txt \
  --account 1234567 \
  --mapping custom_payees.json
```

## How It Works

### REDIVA Matching

The converter automatically matches REDIVA (IVA refund) entries to their original purchases:

1. **Two-Pass Processing**: First collects all transactions, then matches REDIVAs
2. **Smart Matching**: Matches by merchant name and date (±5 days)
3. **Highest-to-Highest**: Uses your manual approach - largest REDIVA to largest purchase
4. **Amount Adjustment**: Subtracts REDIVA from original purchase to show net amount spent

Example:
```
COMPRA BURGER BONANZA: -42.00
REDIVA BURGER BONANZA: +0.57
Result in OFX: -41.43 (net amount you actually spent)
```

### Transaction Date Logic

- Uses the reference date (DDMMYY format) as the actual transaction date
- Falls back to posted date if reference is missing
- Handles weekend/holiday transactions correctly (e.g., Saturday purchase posted on Monday)

### Supported Transaction Types

- ✅ COMPRA (purchases)
- ✅ REDIVA (IVA refunds - automatically matched)
- ✅ TRASPASO (transfers)
- ✅ CRE./DEB. CAMBIOS (currency exchanges)
- ✅ DEVOLUCION (refunds)
- ✅ DEB. VARIOS (misc debits)

## Import to YNAB

1. In YNAB, go to your account
2. Click "Import Transactions"
3. Select the generated `.ofx` file
4. Review and approve transactions

YNAB will automatically:
- Detect duplicates
- Match to your existing payees (if names match your mapping)
- Apply your budget categories

## Troubleshooting

### Check the Log File

The `conversion.log` file shows:
- Which REDIVAs were matched successfully
- Any transactions that couldn't be processed
- The row numbers in your XLS file for easy reference

### Common Issues

**REDIVAs not matching**: Check that merchant names are consistent in the XLS file. The converter matches exact names after stripping "COMPRA" and "REDIVA" prefixes.

**Wrong payee names**: Update your `payee_mapping.json` file with the correct mappings.

**Missing transactions**: Check the log file for the specific row and error message.

## File Structure

```
itau_to_ofx.py           # Main converter script
payee_mapping.json       # Payee name mappings (customizable)
itau_statement.ofx       # Generated OFX file (import to YNAB)
conversion.log           # Processing log
```

## Technical Details

### OFX Format

The converter generates OFX version 102 (SGML format) which is widely supported by YNAB and other financial software.

### Transaction IDs (FITID)

Each transaction gets a unique ID based on:
- Date (YYYYMMDD)
- Amount (10 digits)
- Row number (4 digits)

This ensures YNAB can detect duplicates across multiple imports.

### Currency

Agnostic to currency, when importing in YNAB be sure is the correct currency

## Tips

1. **Run for each statement**: Generate a new OFX file for each monthly statement
2. **Keep your mappings**: The `payee_mapping.json` file persists across runs
3. **Review the log**: Always check `conversion.log` after conversion
4. **Test first**: Try with one statement before automating

## Example Output

Typical results:
- ✅ 48 transactions processed
- ✅ 29 REDIVA entries matched and adjusted
- ✅ All dates corrected to actual transaction dates
- ✅ Ready to import to YNAB

## License

Free to use and modify. No warranties provided.
