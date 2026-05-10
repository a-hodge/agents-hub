---
provider: "Edward Jones"
aliases: ["Edward Jones", "EJ", "EdwardJones"]
account_patterns: ["\\d{3}-\\d{5}-\\d-\\d", "x\\d{4}"]
filename_patterns: ["EJ *.pdf", "Edward Jones *.pdf", "*x2796*.pdf", "*x6798*.pdf"]
status: "validated"
cases_used: ["Gossell v. Gossell (2026)"]
---

# Edward Jones

### When To Use This Pattern
- Use for Edward Jones brokerage statements that include `Value Summary`, `Investment and Other Activity`, holdings tables, and account-level statement periods.
- This pattern is validated against:
  - `EJ Joint x2796`
  - `EJ x6798`

### Core Lessons
- Edward Jones PDFs in these cases were scanned/OCR-driven, not text-native. Build the parser to tolerate OCR noise from the start.
- Reuse a brokerage parser structure, but do not assume a uniform statement series. Edward Jones layouts stay broadly similar while the OCR quality varies materially month to month.
- The cash sheet audit is the main QA control. If the `Running Total` on a `Balance` row does not equal the statement cash balance, transactions were missed or misread.
- Separate true source issues from parser issues. In Gossell, the parser had to stop blaming OCR misses for what turned out to be:
  - a real duplicate period
  - a real missing statement
- The `EJ x6798` / `EJ Joint x2796` workbook layout is the preferred default output standard for all securities-bearing accounts, not just Edward Jones.

### Default Output Layout
- Unless the user directs otherwise, the default Edward Jones output should mirror the validated `x6798` / `x2796` structure:
  - `*_cash_activity.xlsx`
  - `*_holdings_activity.xlsx` or `*_holdings.xlsx`
  - `*_cash_activity_security_linked.xlsx` when tracing is involved
- The cash workbook should contain:
  - `Account Summary`
  - `Cash Transactions`
  - `Warnings`
- The holdings workbook should contain:
  - `Holdings Snapshot`
  - `Securities Transactions`
  - `Warnings`
- The linked cash workbook should append security metadata back onto the cash ledger for:
  - `Buy`
  - `Sell`
  - `Reinvestment`
- This same layout should be treated as the default for Edward Jones brokerage, IRA, 529, and similar securities accounts.

### Statement Period
- Typical header:
```text
Statement Period Apr 27 - May 31, 2024
```
- Also seen:
```text
Statement Date Apr 26 - May 31, 2024
```
- Recommended regex:
```python
STATEMENT_RE = re.compile(
    r"Statement (?:Date|Period)\s+([A-Z][a-z]{2})\s+(\d{1,2})\s*-\s*([A-Z][a-z]{2})\s+(\d{1,2}),?\s*(\d{4})"
)
```

### Account Number / Account Pages
- Account numbers look like:
  - `337-22796-1-6`
  - `337-06798-1-7`
- Anchor parsing to the account-specific page block, not the whole OCR text.
- Reliable page-start markers:
  - account number present
  - `Value Summary`
- Recommended approach:
```python
for idx, page in enumerate(pages):
    if ACCOUNT_NUMBER in page and "Value Summary" in page:
        start_idx = idx
        break
```
- Fallback: if `Value Summary` is OCR-missed, use the first page containing the target account number.

### OCR Cleanup
- Normalize before parsing:
  - smart dashes to `-`
  - repeated `Obigs` -> `Oblgs`
  - `~` -> `-`
  - collapse whitespace
- Preserve line breaks; activity parsing depends on date-anchored lines.
- Amount parsing should tolerate OCR-lost decimal points:
```python
def parse_money(text: str) -> float:
    raw = text.replace("$", "").replace(",", "").replace(" ", "").replace("~", "-")
    if "." not in raw:
        sign = "-" if raw.startswith("-") else ""
        digits = raw[1:] if sign else raw
        if digits.isdigit() and len(digits) > 2:
            raw = f"{sign}{digits[:-2]}.{digits[-2:]}"
    return float(raw)
```

### Summary Fields
- Key fields generally appear as labeled values in the `Value Summary` block:
  - `Beginning Value`
  - `Assets Added to Account`
  - `Assets Withdrawn from Account`
  - `Fees and Charges`
  - `Change In Value`
  - `Ending Value`
- Recommended regex:
```python
SUMMARY_FIELD_RE = re.compile(
    r"(Beginning Value|Assets Added to Account|Assets Withdrawn from Account|"
    r"Fees and Charges|Change In Value|Ending Value)\s+\$?(-?[\d,]+\.\d{2})",
    re.IGNORECASE,
)
```

### Closing Cash Balance
- The cash audit must use the ending cash/sweep balance, not total account value.
- For Edward Jones, the ending cash value may come from:
  - the cash/federated sweep holding row
  - a cash balance line in the summary block
- In practice, confirm the closing cash balance against the cash ledger audit instead of trusting a single extraction path.

### Holdings Parsing
- Asset classes seen in Gossell:
  - `Stocks`
  - `Mutual Funds`
  - `Certificates of Deposit`
  - `Cash / sweep equivalents`
- OCR varies too much to rely on rigid column offsets.
- Prefer account-page-local parsing with line classification:
  - detect asset class headers
  - detect holding rows by money/quantity precision clusters
  - allow continued name lines
- Treat sweep fund holdings like real holdings rows. For EJ, the sweep fund often matters for linking reinvestments.

### Activity Section
- Main section header:
  - `Investment and Other Activity by Date`
- Fallback:
  - `Investment and Other Activity`
- Stop parsing the section at boilerplate markers such as:
  - `Pending Trades`
  - `201 Progress Parkway`
  - `Your Relationship and Mailing Group`

### Activity Normalization
- Normalize wrapped OCR lines into date-anchored activity lines.
- Useful date regex:
```python
DATE_LINE_RE = re.compile(r"^(\\d{1,2})/(\\d{2})\\s+(.*)$")
```
- Special normalization rules learned from `x6798`:
  - carry `Buy ...` lines into the next dated line if OCR split them
  - attach `Shares at Daily Accrual Rate` continuations to the preceding dated line
  - ignore orphan `rate` and maturity continuation fragments

### Cash Transaction Patterns
- Route these to `cash_txns`:
  - `Electronic Transfer from ...` -> `Deposit`
  - `Transfer from ...` -> `Deposit`
  - `Transfer to ...` -> `Transfer`
  - `Direct Payment to ...` -> `Transfer`
  - `Interest at the Rate of ...` -> `Interest`
  - `Dividend on ...` -> `Dividend`
  - `Long Term Capital Gain on ...` -> `Capital Gain`

### Securities Transaction Patterns
- Route these to `security_txns`:
  - `Buy ...`
  - `Sell ...`
  - `Reinvestment into ...`
  - `Reinvestment ...`
  - `Redeemed ... Matured Security ...`

### Matured CD Handling
- Edward Jones matured CD lines may combine redemption principal and interest on one OCR line.
- Recommended handling:
  - create a `Sell` security transaction for the matured security principal
  - create a cash `Interest` transaction if inline interest is present
- This was necessary to reconcile `x6798`.

### Reinvestment Handling
- Reinvestments should appear in the holdings/security workbook as securities transactions.
- For the cash workbook, include the security cash impact rows as well so the cash balance audit can work.
- If a reinvestment price is present in the OCR line, quantity can be derived:
```python
quantity = round(abs(amount) / price, 6)
```

### Known OCR Failure Modes
- A stray leading `7` can be added to an amount.
- Decimal points may disappear in OCR.
- Security names can collapse into the wrong line.
- Statement date and settlement date usually survive OCR better than description text. Use them as primary anchors.

### Validation Rules
- Always produce:
  - `*_cash_activity.xlsx`
  - `*_holdings_activity.xlsx` or `*_holdings.xlsx`
- Cash workbook `Cash Transactions` must include:
  - `Ending Balance` in column `G`
  - `Running Total` in column `H`
  - `Balance` rows after each statement period
- Validation rule:
  - on each `Balance` row, column `H` must equal column `G`
- Also check:
  - continuity between statement ending value and next beginning value
  - duplicate statement periods
  - real missing months vs parser misses

### Specific Lessons From Gossell / x6798
- `x2796` was clean enough for a mostly direct parser adaptation.
- `x6798` required:
  - account-specific page anchoring
  - OCR-tolerant line normalization
  - broader transaction pattern coverage
  - repeated audit-driven reparsing
- The reason `x6798` improved was not a different accounting model. It improved because the parser stopped assuming the OCR text was clean.

### Recommended Output Add-On
- After parsing, build a separate linked cash workbook that appends security metadata to `Cash Transactions` by matching:
  - statement date
  - settlement date
  - transaction type
  - amount
- Use description-based fallback when holdings rows are missing or still OCR-damaged.

### Reusable Files
- Use a dedicated Edward Jones parser template rather than starting from a generic brokerage parser each time.
- Template companion file:
  - `references/edward_jones_template.py`
- Post-processing companion file:
  - `references/brokerage_cash_to_holdings_linker.py`
