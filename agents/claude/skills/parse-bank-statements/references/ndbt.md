---
provider: "North Dallas Bank & Trust"
aliases: ["NDBT", "North Dallas Bank", "North Dallas Bank & Trust", "NDB Texas Banking"]
account_patterns: ["XXXXXX\\d{4}", "Account Number\\s+XXXXXX\\d{4}"]
filename_patterns: ["^\\d{4}\\.\\d{2}\\.\\d{2}\\s+NDBT\\s+x\\d{4}\\.pdf$"]
status: "validated"
cases_used: ["Clark, Randy (2026)"]
---

# NDBT Statements

Validated on Clark, Randy personal NDBT checking accounts x0998, x5541, and x5832. The same basic parser should also be reusable for NDBT commercial checking, but commercial accounts should be validated separately because transaction volume and descriptions differ.

## Repeatable Workflow

1. Extract all text with `pdfplumber` using `x_tolerance=1, y_tolerance=3`.
2. Parse page/header fields:
   - account number: `XXXXXX0998`
   - statement period: `12/28/2022 thru 01/25/2023`
   - entity name from lines after the account number
   - product type from `Summary of Account - ...`
   - `Previous Balance`
   - `Ending Balance`
3. Parse three transaction surfaces:
   - `Deposits and Other Additions`
   - `Withdrawals and Other Deductions`
   - `Detail By Check Number`
4. Assign signs:
   - deposits and interest positive
   - withdrawals and checks negative
5. Reconcile each statement:

```python
previous_balance + sum(transaction_amounts) == ending_balance
```

## Header / Summary Patterns

Statement period:

```python
PERIOD_RE = re.compile(
    r"(\d{1,2}/\d{1,2}/\d{4})\s+thru\s+(\d{1,2}/\d{1,2}/\d{4})"
)
```

Balances:

```python
previous_balance = first_amount(r"Previous Balance\s+(\$?-?[\d,]+\.\d{2})", text)
ending_balance = first_amount(r"Ending Balance\s+(\$?-?[\d,]+\.\d{2})", text)
```

Product/account type:

```python
acct_type = re.search(r"Summary of Account - (.+)", text).group(1)
```

Observed product types:
- `NDB Personal Checking`
- `Premier Checking`
- `Commercial Checking`
- `Personal Money Market`
- `Health Savings`

## Standard Transaction Sections

Deposits and withdrawals use this form:

```text
Deposits and Other Additions
Date Description Amount
12/30 PAYROLL RANDY CLARK INC $6,927.18

Withdrawals and Other Deductions
Date Description Amount
1/03 PAYMENT CITI CARD ONLINE WEB 420946560475547 -$3,437.73
```

Use a pending transaction buffer because descriptions may wrap or be contaminated by notice text.

```python
AMOUNT_TOKEN = r"-?\$?\s*[S\dO,\s]+[\.,][\dO]{2}"
TXN_LINE_RE = re.compile(
    rf"^([0-9O]{{1,2}}/[0-9O]{{1,2}})\s+(.+?)\s+({AMOUNT_TOKEN})(?:\s+.*)?$"
)
```

The optional trailing text is intentional. NDBT statements sometimes interleave notice text after transaction amounts, especially in 2025 PDFs.

## Check Detail Section

Checks appear in compact two-column grids:

```text
Detail By Check Number
9/10 7067 $724.85 10/03 7069 $1,051.00
10/03 7068 $540.11 10/02 7070 $724.85
```

Some checks have no visible check number:

```text
10/10 $500.00 11/01 $300.00
```

Use:

```python
CHECK_ENTRY_RE = re.compile(
    rf"([0-9O]{{1,2}}/[0-9O]{{1,2}})\s+(?:(\d{{2,6}})\s*\*?\s*)?({AMOUNT_TOKEN})"
)
```

Interpret all check entries as negative amounts. Store the check number in `reference_id` when present.

## OCR / Extraction Artifacts

NDBT PDFs include several recurring OCR/text-extraction issues:

- Letter `O` appears as zero in dates and amounts: `1O/17`, `$2,555.5O`, `$35O.OO`.
- Letter `S` appears instead of a dollar sign: `S500.00`.
- Decimal commas appear in amounts: `$540,11`, `$150,00`.
- Spaces appear inside amounts: `-$3, 500.00`, `$1, 103 .55`.
- Section headers may split: `Detai l By Check Number`.
- Right-column notice text may appear after transaction amounts.

Normalize amounts before parsing:

```python
def parse_amount(text):
    s = re.sub(r"\s+", "", text.strip())
    s = s.replace("O", "0").replace("o", "0").replace("S", "$")
    s = re.sub(r",(?=\d{2}\)?$)", ".", s)
    s = s.replace(",", "")
    negative = "-" in s or (s.startswith("(") and s.endswith(")"))
    m = re.search(r"\$?\(?(-?\d+(?:\.\d{2})?)\)?", s)
    value = Decimal(m.group(1).replace("-", ""))
    return -value if negative else value
```

Normalize dates similarly by replacing `O/o` with `0` before `MM/DD` parsing.

## Section Stop Markers

Stop parsing standard deposit/withdrawal sections when any of these appear:

- `Withdrawals and Other Deductions`
- `Detail By Check Number`
- fuzzy normalized `DetailByCheckNumber`
- `Daily Balance History`
- `INDICATES BREAK`
- `PROMPTLY EXAMINE`

Fuzzy detail header detection:

```python
def is_detail_by_check_marker(line):
    normalized = re.sub(r"[^A-Za-z]", "", line).lower()
    return "detailbychecknumber" in normalized
```

This catches both `Detail By Check Number` and `Detai l By Check Number`.

## Date Inference

Transaction/check dates are `M/D` or `MM/DD`; infer the year from the statement period.

```python
def infer_mmdd(mmdd, period_start, period_end):
    mmdd = mmdd.replace("O", "0").replace("o", "0")
    month, day = [int(x) for x in mmdd.split("/")]
    candidates = [
        datetime(period_start.year, month, day),
        datetime(period_end.year, month, day),
    ]
    for candidate in candidates:
        if period_start <= candidate <= period_end:
            return candidate
    return min(candidates, key=lambda d: abs((d - period_end).days))
```

## Clark Validation

Validated extraction results:

- x0998: 7 statements, 112 transactions, 7/7 reconciled.
- x5541: 29 statements, 273 transactions, 29/29 reconciled.
- x5832: 27 statements, 453 transactions, 27/27 reconciled.

## Debugging Checklist

- If reconciliation is off by a round check amount, inspect `Detail By Check Number` for one-digit day dates, glued asterisks (`7010*`), or missing check numbers.
- If reconciliation is off only in 2025 statements, inspect OCR artifacts in amounts: `O` for zero, `S` for `$`, decimal comma, or embedded spaces.
- If transaction count is inflated, the parser probably continued past the transaction section into `Daily Balance History`; tighten stop markers.
- If deposits are short, look for trailing notice text after the amount and allow optional text after the amount token.
