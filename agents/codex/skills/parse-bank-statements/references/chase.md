---
provider: "Chase Bank"
aliases: ["Chase", "JPMorgan Chase", "JP Morgan", "JPMC"]
account_patterns: ["\\d{15}", "x\\d{4}"]
filename_patterns: []
status: "validated"
cases_used: ["Pels v. Pels (2026)"]
---

# Chase Bank

### Statement Period
- Older format: `"Month DD, YYYYthroughMonth DD, YYYY"` (no spaces around "through")
- Newer format: `"Month DD, YYYY through Month DD, YYYY"` (spaces around "through")
- Regex handles both: `([A-Z][a-z]+ \d{1,2}, \d{4})\s*through\s*([A-Z][a-z]+ \d{1,2}, \d{4})`
- The ending date is the second date in the pair.

### Account Number
- Full number appears as a raw digit string (e.g., `000000517519697`) at top of pages.
- The meaningful identifier is typically the last 4 digits.
- Also referenced as "Account Number:" but the actual digits appear on a separate line.

### Transaction Block Markers
- Older format (pre-2025): `*start*transaction detail` / `*end*transaction detail` (with spaces)
- Newer format (2025+): `*start*transactiondetail` / `*end*transactiondetail` (no spaces)
- **Use flexible regex**: `\*start\*transaction\s?detail` and `\*end\*transaction\s?detail` to match both
- These markers are reliable across Chase statement formats (checking, savings) and account types.
- Confirmed working on: Chase Premier Plus Checking, Chase Premier Savings.

### Transaction Block Structure
```
TRANSACTION DETAIL
DATE DESCRIPTION AMOUNT BALANCE
Beginning Balance $X,XXX.XX
MM/DD Description text -X,XXX.XX X,XXX.XX
MM/DD Description text X,XXX.XX X,XXX.XX
Ending Balance $X,XXX.XX
```

### Transaction Line Regex
```python
re.match(
    r"(\d{2}/\d{2})\s+"     # date MM/DD
    r"(.+?)\s+"              # description
    r"(-?[\d,]+\.\d{2})\s+" # amount (negative = debit)
    r"([\d,]+\.\d{2})$",    # running balance
    line
)
```

### Chase Quirks
- **Duplicate date prefix**: Some descriptions start with a repeated date (e.g., `"04/29 04/29 Online Payment..."`). Strip the leading `MM/DD` from descriptions with `re.sub(r"^\d{2}/\d{2}\s+", "", descr)`.
- **Check transactions**: A separate `CHECKS PAID` section may appear before the transaction detail. The same check appears in both sections. Parse only from `*start*transaction detail` to avoid double-counting.
- **Amounts**: Debits are negative (`-1,234.56`), credits are positive (`1,234.56`). Beginning/Ending Balance lines use `$` prefix.
- **Interest**: Interest payments are positive credits.
- **Wire fees**: Appear as separate negative transactions immediately after the wire deposit.
- **Multi-page**: Transaction blocks can span pages. Concatenate all page text before parsing.
- **Page markers**: Lines like `"Page of\n1 4"` appear at page boundaries within concatenated text. These do not interfere with transaction parsing if the transaction block markers are used.
- **Format evolution**: Chase changed their PDF structure around mid-2025. Older PDFs use spaced markers (`*start*transaction detail`), newer ones use concatenated markers (`*start*transactiondetail`). The summary section header also changed from `*end*summaIrynterest` to `*end*summary`. Always use flexible regex.
- **Same parser, different accounts**: The identical parsing logic works for both Chase checking and savings accounts. Only the folder path, output filename, and account number constant need to change. Confirmed on accounts x9697 (Premier Plus Checking) and x5726 (Premier Savings).

### Balance Lines
```python
# Beginning Balance
re.match(r"Beginning Balance\s+\$?([\d,]+\.\d{2})", line)

# Ending Balance
re.match(r"Ending Balance\s+\$?([\d,]+\.\d{2})", line)
```

### Date Inference
- Transaction dates are `MM/DD` only; the year must be inferred.
- Use the statement period: try the end year first, then the start year.
- A December-ending statement may have November transactions (same year) or a January-ending statement may have December transactions (prior year).

```python
def infer_full_date(mm_dd, start_dt, end_dt):
    month, day = int(mm_dd.split("/")[0]), int(mm_dd.split("/")[1])
    for yr in [end_dt.year, start_dt.year]:
        candidate = datetime(yr, month, day)
        if start_dt <= candidate <= end_dt:
            return candidate
    return datetime(end_dt.year, month, day)  # fallback
```
