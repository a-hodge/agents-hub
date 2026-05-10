---
provider: "Fidelity Investments"
aliases: ["Fidelity", "Fidelity Investments", "FMR LLC"]
account_patterns: ["X\\d{2}-\\d{6}", "\\d{3}-\\d{6}"]
filename_patterns: ["YYYY-MM.DD - Fidelity.pdf", "YYYY-MM.DD - Fidelity (monthly).pdf", "YYYY-MM.DD - x5077.pdf"]
status: "validated"
cases_used: ["Pels v. Pels (2026)"]
---

# Fidelity Investments

### Statement Period / Filename Convention
- Filenames: `YYYY-MM.DD - Fidelity.pdf` or `YYYY-MM.DD - Fidelity (monthly).pdf` or `YYYY-MM.DD - x5077.pdf`
- Statement period appears on page 1: `"December 1, 2025 - December 31, 2025"`
- Extract date from filename with regex: `r"(\d{4})-(\d{2})\.(\d{2})"`
- **Extract period start date** from PDF text (first 3 pages) for bimonthly detection:
```python
def extract_period_start(pages_text: list) -> datetime.date:
    MONTHS = {
        "January": 1, "February": 2, "March": 3, "April": 4,
        "May": 5, "June": 6, "July": 7, "August": 8,
        "September": 9, "October": 10, "November": 11, "December": 12,
    }
    text = "\n".join(pages_text[:3])
    m = re.search(
        r"([A-Z][a-z]+)\s+(\d{1,2}),\s+(\d{4})\s*[-\u2013]\s*[A-Z][a-z]+\s+\d{1,2},\s+\d{4}",
        text,
    )
    if m:
        month = MONTHS.get(m.group(1))
        day = int(m.group(2))
        year = int(m.group(3))
        if month:
            return datetime.date(year, month, day)
    return None
```
- Bimonthly examples found: Apr-May 2020, Jul-Aug 2020, Oct-Nov 2020, Jan-Feb 2023, Apr-May 2023

### Format Detection (Page 1)
- **Format A** (pre-Dec 2021): `"Your Account Value:"` -- single-account statement
- **Format B** (Dec 2021+): `"Your Portfolio Value:"` -- multi-account statement with Portfolio Summary on page 2

### Account Numbers
- Pattern: `Account #\s*((?:X\d{2}|\d{3})-\d{6})`
- Examples: `X65-925077` (individual brokerage), `236-609208` (Roth IRA), `241-757800` (Traditional IRA)
- Account types identified by surrounding text: "INDIVIDUAL", "ROTH IRA", "TRADITIONAL IRA"

### Multi-Account Page Segmentation
For Format B, page 2 has a Portfolio Summary table listing accounts with their starting page numbers. However, the more reliable approach is scanning each page for `Account # XXX-NNNNNN` patterns and assigning pages to the most recently seen account.

```python
acct_re = re.compile(r"Account\s*#\s*((?:X\d{2}|\d{3})-\d{6})")
# Scan each page; all subsequent pages belong to that account until the next marker
```

### Section Headers
Split account text blocks into sections using these headers (matched with `startswith()`):

```python
SECTION_HEADERS = [
    "Account Summary",
    "Core Account and Credit Balance Cash Flow",
    "Realized Gains and Losses",
    "Holdings",
    "Activity",
    "Estimated Cash Flow",
    "Additional Information and Endnotes",
    "Margin Information",
    "Contributions and Distributions",
]
```

**Important**: Use `startswith()`, NOT `find()` or `in`. The text "Account Holdings" (a chart label) contains "Holdings" and will cause false section breaks with substring matching.

Handle `(continued)` suffix: `re.sub(r"\s*\(continued\)\s*$", "", line)` before matching.

### Holdings Section Structure

```
Holdings
Core Account
                Beginning  Price   Ending    Unrealized
                Market Value  Quantity  Per Unit  Market Value  Total    Gain/Loss  EAI ($) /
Description     Dec 1, 2025   Dec 31, 2025  Dec 31, 2025  Dec 31, 2025  Cost Basis  Dec 31, 2025  EY (%)
CASH            $15,738.80  15,961.600  $1.0000  $15,961.60  not applicable  not applicable  -
                                                                                    -
Exchange Traded Products
Equity ETPs
MVANGUARD INDEX FDS VANGUARD  $30,604.21  91.000  $335.2700  $30,509.57  $21,705.94  $8,803.63  $341.85
TOTAL STK                                                                             1.120%
MKT ETF (VTI)
$30,604.21  30,509.57  21,705.94  8,803.63  341.85      <- subtotal row
Total Equity ETPs (26% of account
holdings)
```

### Holdings Regex
```python
holding_re = re.compile(
    r"(-?\$?[\d,]+\.\d{2}|unavailable)\s+"   # beginning market value
    r"(-?[\d,]+\.\d{3})\s+"                   # quantity (3 decimals)
    r"\$?([\d,]+\.\d{4,5})\s+"                # price per unit (4+ decimals)
    r"(-?\$?[\d,]+\.\d{2})\s+"                # ending market value
    r"(not applicable|-?\$?[\d,]+\.\d{2}|-)"   # cost basis
)
```

### Asset Class Headers
```python
ac_patterns = [
    (r"^Core Account", "Core Account"),
    (r"^Exchange Traded Products", "Exchange Traded Products"),
    (r"^Stocks", "Stocks"),
    (r"^Mutual Funds", "Mutual Funds"),
    (r"^Options", "Options"),
    (r"^Bonds", "Bonds"),
]
```

### Trailing Line Stop Conditions for Holdings
After matching a holding's data line, consume trailing lines with these stops:
1. New holding (line matches `holding_re`)
2. Subtotal row: `r"^Total\s+(Core|Stocks|Common|Options|Mutual|Exchange|Equity|Stock Funds|Bond|Holdings|ETPs)"`
3. Skip/boilerplate line (matches `skip_re`)
4. Asset class header
5. Row of pure numbers: `r"^[\$\d,.\-\s]+$"` with `len > 10`
6. "unavailable" subtotal: `r"^unavailable\s+[\d,.\s\$\-]+$"`
7. Max 3 trailing lines consumed

### Trailing Line Filtering in `_process_trailing()`
Lines appended to security name only if they pass ALL filters:
- Not pure EY%/numeric: `r"^-?[\d,.]+%?$"`
- Not a date range: `r"\w+ \d{1,2}, \d{4}"`
- Not dollar amounts: `r"^[\$\d,.\-\s]+$"` with `len > 5`
- Not "unavailable" + numbers: `r"^unavailable\s+[\d,.\s\$\-]+$"`
- Not starting with "Total"
- Not page numbers: `r"^\d+ of \d+$"`
- Must have at least 1 alpha character

### Name Cleanup
```python
def _cleanup_holding_name(holding):
    name = holding["security_name"]
    name = re.sub(r"\s+\d+\.\d{2,3}%?\s*$", "", name)  # trailing EY%
    name = re.sub(r"\s+-\s*$", "", name)                  # trailing dash
    name = re.sub(r"\s+", " ", name).strip()              # normalize spaces
```

### Margin Holdings
- Prefix: `M` immediately before security name (e.g., `MVANGUARD INDEX FDS...`)
- Detection: `desc[0] == "M" and len(desc) > 1 and desc[1].isupper()`
- Strip the M and set `is_margin = True`

### Symbol Extraction
- Pattern: `\(([A-Z][A-Z0-9.]{0,9})\)` at end of name or in trailing lines
- Examples: `(VTI)`, `(AAPL)`, `(SPAXX)`, `(BRKB)`

### Account Summary Fields
```python
patterns = [
    ("beginning_value", r"Beginning Account Value"),
    ("ending_value", r"Ending Account Value(?!\s+Incl)"),
    ("additions", r"^Additions", re.MULTILINE),
    ("deposits", r"^Deposits", re.MULTILINE),
    ("contributions", r"^Contributions", re.MULTILINE),
    ("subtractions", r"^Subtractions", re.MULTILINE),
    ("exchanges_out", r"Exchanges Out"),
    ("distributions", r"^Distributions", re.MULTILINE),
    ("transaction_costs", r"Transaction Costs[,\w\s&]*?"),
    ("change_in_investment_value", r"Change in Investment Value"),
]
```

**Income fields** (Dividends, Interest) must NOT use `^` line-start anchoring because pdfplumber interleaves left/right columns. Search within the "Income Summary" subsection.

### Account Summary: Period Start Date
The `period_start_date` field is extracted from the PDF text (via `extract_period_start()`) and attached to each summary dict. It becomes the first column ("Period Start") in the Account Summary sheet.

### Cash Flow Section
Securities Bought and Securities Sold totals found in the "Core Account and Credit Balance Cash Flow" section:
```python
r"Securities Bought\s+(-?\$?[\d,]+\.\d{2}|-)"
r"Securities Sold\s+(-?\$?[\d,]+\.\d{2}|-)"
```

### Tracing Reconciliation Formula
```python
# Fidelity's identity: End = Beg + Additions + Subtractions + Change_in_Investment_Value
# Decompose Change_in_Investment_Value into: Income + sec_txn_total + market_movement
market_movement = chg_inv - income - sec_txn_total
unitemized_fees = summary_fees - fee_txn_total
cash_subs = subs - unitemized_fees
expected_cash = deposits + contributions + cash_subs + income
gap = expected_cash - cash_txn_total  # -> "Reconciling Adj" if >= $0.01
```

Key: use `deposits + contributions` (NOT `additions`) because additions includes non-cash items.

### Activity Section Structure
All subsections must be parsed to achieve zero reconciling adjustments:

```python
subsection_headers = [
    "Securities Bought & Sold",
    "Dividends, Interest & Other Income",
    "Deposits",
    "Withdrawals",
    "Contributions",
    "Distributions",
    "Exchanges Out",
    "Fees and Charges",         # NOTE: "and" not "&"
    "Other Activity In",
    "Other Activity Out",
    "Core Fund Activity",       # Informational only
]
```

**Routing by subsection:**
- Securities Bought & Sold -> securities transactions
- Dividends, Interest & Other Income -> cash transactions; **skip "Reinvestment" entries** (securities purchases, not cash)
- Deposits, Withdrawals, Contributions, Distributions, Exchanges Out -> cash transactions
- Fees and Charges -> cash transactions (two-column layout)
- Other Activity In/Out -> securities transactions (expired options, transfers)
- Core Fund Activity -> skip

### Securities Transaction Regex
```python
r"(You Bought|You Sold|Reinvestment)"
r"(-?[\d,]+\.\d{3,6})\s+\$?([\d,]+\.\d{4,5}0?)"  # qty + price
r"(-?\$?[\d,]+\.\d{2})f?(?!\d)"                      # dollar amount
```

### Fees and Charges Format (Two-Column Layout)
```
07/12 Himax Technologies Adr Rep 2 Ord -$3.50 Total Fees and Charges -$3.50
```
Transaction and "Total" on same line. Parse date + description + amount; ignore "Total" portion.

### Dividend Reinvestment -> Securities Transactions
```python
if re.search(r"Reinvestment", rest) and "Dividend Received" not in rest:
    qty_m = re.search(r"(\d+\.\d{3})", rest)
    price_m = re.search(r"\$(\d+\.\d{4,})", rest)
    amounts = re.findall(r"-?\$?[\d,]+\.\d{2}", rest)
    amount = parse_dollar(amounts[-1]) if amounts else None
```

### CD Rate Pattern Interference
```python
rest_clean = re.sub(r"\d+\.\d{3,}%\s*\d{2}/\d{2}/\d{4}", "", rest)
rest_clean = re.sub(r"\d+\.\d{3,}%", "", rest_clean)
```

### Dollar Amount Parsing
```python
def parse_dollar(s):
    if s in ("-", "--", "", "unavailable", "not applicable"):
        return None
    s = re.sub(r"[fB]+$", "", s).strip()
    s = s.replace("$", "").replace(",", "")
    return float(s)
```

### Settlement Date Year Inference
```python
def settlement_date_to_full(mmdd, stmt_date):
    month, day = map(int, mmdd.split("/"))
    if stmt_date.month <= 2 and month >= 11:
        year = stmt_date.year - 1
    elif stmt_date.month >= 11 and month <= 2:
        year = stmt_date.year + 1
    else:
        year = stmt_date.year
    return datetime.date(year, month, day)
```

### Fidelity Quirks
- **"TOTAL STK" in fund names**: Require asset class keyword after "Total" in subtotal detection
- **"unavailable" subtotal rows**: Match with `r"^unavailable\s+[\d,.\s\$\-]+$"`
- **Column interleaving**: pdfplumber merges side-by-side columns; "Dividends" may appear mid-line
- **Empty accounts**: Generate warning, don't crash
- **Transaction Costs label variation**: Use `r"Transaction Costs[,\w\s&]*?"`
- **Boilerplate lines**: Use comprehensive `skip_re` pattern
- **Multi-page holdings**: Concatenate all account pages before parsing
- **Bimonthly statements**: Cover 2 months; extract period start date from header
- **Additions != cash deposits**: Use `Deposits + Contributions` for cash reconciliation
- **Transaction Costs partially baked in**: `unitemized_fees = summary_fees - parsed_fee_txn_total`
- **Summary Securities Bought/Sold often null**: Use actual parsed sec_txn_total
- **Income fields may be null**: Fall back to computing from parsed transactions
- **"Fees and Charges" vs "Fees & Charges"**: Subsection uses "and", not "&"
- **Stock distributions are NOT cash**: Detect by quantity (3 decimals) + no dollar amount
- **Sparse summary income fields**: Fall back to summing parsed dividend/interest transactions

### Skip Pattern for Holdings
```python
skip_re = re.compile(
    r"^(?:Total |Beginning\s+Price|Market Value\s+Quantity|Description\s+|"
    r"\d+ of \d+$|INVESTMENT REPORT|Account\s*#|EAI\s|& EY|and/or|"
    r"All positions|M Position|SHT Short|For balances below|Includes exchange|"
    r"Total Cost|holdings\)|\"Additional|\d{5}_|S$|EC_RM|BBBBB|\d{8,}$|"
    r"Envelope|-- 7-day|Margin Information|Maximum |Common Stock$|Equity ETPs|"
    r"Stock Funds|Bond Funds)"
)
```
Note: Generalize client-specific entries (e.g., remove hardcoded names) for each new case.
