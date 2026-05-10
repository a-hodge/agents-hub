---
provider: "Citibank"
aliases: ["Citi", "Citibank", "Citi Cards", "CITI / AADVANTAGE"]
account_patterns: ["Account number ending in: \\d{4}", "Account number ending in \\d{4}", "Card ending in \\d{4}"]
filename_patterns: ["^\\d{4}[.-]\\d{1,2}[.-]\\d{1,2}.*Citibank.*\\.pdf$"]
status: "validated"
cases_used: ["Clark, Randy (2026)"]
---

# Citibank Credit Card Statements

Validated on Clark, Randy Citi / AAdvantage accounts x4241, x6011, and x6931. The statements are native PDFs, but text extraction interleaves the right-side rewards/legal column with the left transaction table unless the transaction pages are cropped.

## Repeatable Workflow

1. Read page 1 without cropping and extract the account, billing period, summary components, previous balance, and new balance.
2. Separately extract transaction text from all pages using the left-table crop. Do not use the cropped text for page 1 summary fields.
3. Parse transactions with a section state machine and a pending-row buffer for wrapped credits/disputes.
4. Compare parsed category totals to the page 1 summary: payments, credits, purchases, fees, and interest.
5. Reconcile `previous_balance + sum(transaction_amounts) = new_balance`.
6. If page 1 does not expose `Previous balance` but all transaction components match page 1 and the account chain is otherwise coherent, infer the opening balance and log the inference.

This split between **uncropped summary extraction** and **cropped transaction extraction** is the main repeatability point for Citi.

## Statement Summary

Page 1 contains:
- `Account number ending in: 6011`
- `Billing Period: 09/19/23-10/17/23`
- `Previous balance $14,436.15`
- `Payments -$14,436.15`
- `Credits -$0.00`
- `Purchases +$22,705.97`
- `Fees +$0.00`
- `Interest +$0.00`
- `New balance as of 10/17/23: $22,705.97`

Use page 1 text normally for the summary. Do not use a combined-document split on `www.citicards.com`; later pages also contain that text and can cause page 1 summary parsing to zero out.

```python
previous_balance = first_amount(r"Previous balance\s+\$?([\d,]+\.\d{2})", page1)
payments = first_amount(r"Payments\s+(-?\$[\d,]+\.\d{2})", page1)
credits = first_amount(r"Credits\s+(-?\$[\d,]+\.\d{2})", page1)
purchases = first_amount(r"Purchases\s+\+?\$?([\d,]+\.\d{2})", page1)
fees = first_amount(r"Fees\s+\+?\$?([\d,]+\.\d{2})", page1)
interest = first_amount(r"Interest\s+\+?\$?([\d,]+\.\d{2})", page1)
new_balance = first_amount(
    r"New balance(?:\s+as of\s+\d{2}/\d{2}/\d{2}:)?\s+\$?([\d,]+\.\d{2})",
    page1,
)
```

Some 2025 Clark PDFs did not extract `Previous balance` from page 1 even though the other components extracted cleanly. If transaction components reconcile to page 1, infer opening balance as:

```python
opening_balance = closing_balance - sum(transaction_amounts)
```

Log this explicitly rather than silently substituting it.

## Transaction Text Extraction

Crop transaction pages to the left table before parsing. This avoids AAdvantage miles, reward copy, and legal text being appended to transaction descriptions.

```python
def extract_citi_transaction_text(pdf_path):
    with pdfplumber.open(str(pdf_path)) as doc:
        parts = []
        for page in doc.pages:
            crop = page.crop((0, 0, min(390, page.width), page.height))
            parts.append(crop.extract_text(x_tolerance=1, y_tolerance=3) or "")
        return "\n".join(parts)
```

Keep page 1 un-cropped for summary fields; crop only for transaction parsing.

If transactions do not reconcile and the category totals look inflated, verify the crop width before changing regexes. In Clark, `x=0..390` preserved the Amount column while excluding most right-column rewards copy.

## Section Markers

Transaction sections:
- `Payments, Credits and Adjustments` -> PAYMENT/CREDIT block
- `Standard Purchases` -> CHARGE block
- `Fees charged` / `Fees Charged` -> FEE block
- `Interest charged` -> INTEREST block

Stop parsing when reaching summary/legal blocks such as `total fees charged`, `total interest charged`, `interest charge calculation`, `billing disputes`, or `account messages`.

## Transaction Regexes

Citi transaction lines can have either one date or two dates. Payments may only have one date; purchases usually have transaction and post dates.

```python
CITI_FULL_RE = re.compile(
    r"^(\d{2}/\d{2})(?:\s+(\d{2}/\d{2}))?\s+(.+?)\s+(-?\$[\d,]+\.\d{2})(?:\s+.*)?$"
)

CITI_START_RE = re.compile(
    r"^(\d{2}/\d{2})(?:\s+(\d{2}/\d{2}))?\s+(.+?)\s*$"
)

CITI_AMOUNT_END_RE = re.compile(
    r"^(.*?)\s+(-?\$[\d,]+\.\d{2})(?:\s+.*)?$"
)
```

The `(?:\s+.*)?$` tail is intentional. Even after cropping, some right-column or extraction artifact text can remain after the dollar amount.

## Multi-line / Wrapped Transactions

Some credit/dispute rows wrap before the amount:

```text
01/14 SECURITY CREDIT-ITEM UNDER INVESTIGATION
*See Account Messages for details -$53.24
```

Use a pending-transaction state machine:
1. If a line matches `CITI_FULL_RE`, emit it immediately.
2. If a line matches `CITI_START_RE` but has no `$`, start `pending`.
3. Append continuation text until a line matches `CITI_AMOUNT_END_RE`.
4. Emit once the amount is found.

Do not append known right-column/rewards lines to `pending`. A short noise filter should exclude page headers, `AADVANTAGE`, `MILES EARNED`, `THIS PERIOD`, `Visit aa.com`, `American Airlines`, `Customer Service`, and `www.citicards.com`.

## Sign Convention

Citi PDFs already use the useful reconciliation sign convention:
- Payments and credits are negative.
- Purchases, fees, and interest are positive.

Reconcile directly:

```python
previous_balance + sum(transaction_amounts) == new_balance
```

## Date Inference

Dates are `MM/DD` in the transaction table. Infer the year from the billing period, including cross-year statements:

```python
def infer_mmdd(mmdd, period_start, period_end):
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

Clark, Randy results after applying the crop and wrapped-row parser:
- x4241: 2 statements, 70 transactions, 2/2 reconciled.
- x6011: 28 statements, 1,366 transactions, 28/28 reconciled.
- x6931: 20 statements, 874 transactions, 20/20 reconciled.

## Debugging Checklist

- If every transaction category total matches page 1 but the reconciliation is off by the prior balance, page 1 probably failed to extract `Previous balance`.
- If only purchases are short, look for date-prefixed lines where the amount has an extraction artifact or was pushed outside the crop.
- If descriptions contain rewards/legal text, narrow the crop before adding more skip rules.
- If credits/disputes are missing, inspect wrapped rows where the date line has no amount and the amount appears on `*See Account Messages for details`.
