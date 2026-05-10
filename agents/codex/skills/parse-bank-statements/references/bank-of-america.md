---
provider: "Bank of America"
aliases: ["Bank of America", "BofA", "BoA", "BAC"]
account_patterns: ["Account number: XXXX", "Account # XXXX"]
filename_patterns: ["YYYY MM xNNNN.pdf"]
status: "production"
cases_used: ["Gorena, Deana (acct 4637)"]
---

# Bank of America — Adv Plus Banking (consumer checking)

Native digital monthly statements. No OCR. Page-1 Account Summary reconciles
exactly to extracted transactions when the parser is section-aware.

## Page 1 — Account Summary

```
Your Adv Plus Banking
for May 30, 2023 to June 12, 2023      Account number: 4637
DAVID R GORENA
Account summary
Beginning balance on May 30, 2023            $0.00
Deposits and other additions                  374.95
ATM and debit card subtractions              -0.00
Other subtractions                           -74.95
Checks                                       -0.00
Service fees                                 -0.00
Ending balance on June 12, 2023            $300.00
```

Six summary lines + beginning + ending. Reconcile each summary line against
the corresponding transaction-section subtotal.

### Period regex
`for\s+([A-Z][a-z]+ \d{1,2},\s*\d{4})\s+to\s+([A-Z][a-z]+ \d{1,2},\s*\d{4})`

### Beginning / Ending balance regexes
`Beginning balance on\s+([A-Z][a-z]+ \d{1,2},\s*\d{4})\s+\$?(-?[\d,]+\.\d{2})`
`Ending balance on\s+([A-Z][a-z]+ \d{1,2},\s*\d{4})\s+\$?(-?[\d,]+\.\d{2})`

### Summary line regexes (per category)
`^Deposits and other additions\s+(-?\$?[\d,]+\.\d{2})\s*$`
`^ATM and debit card subtractions\s+(-?\$?[\d,]+\.\d{2})\s*$`
`^Other subtractions\s+(-?\$?[\d,]+\.\d{2})\s*$`
`^Checks\s+(-?\$?[\d,]+\.\d{2})\s*$`
`^Service fees\s+(-?\$?[\d,]+\.\d{2})\s*$`

## Transaction sections (page 3+)

Section structure (in order they appear):

1. `Deposits and other additions`
2. `Withdrawals and other subtractions` ← parent header (NOT a section)
   1. `ATM and debit card subtractions`
   2. `Other subtractions`
   3. `Checks` (when present)
3. `Service fees`

Each section starts with title, then a column header row
`Date Description Amount` (or `Date Transaction description Amount` for
Service fees), then transaction rows, then a closing total line:

- `Total deposits and other additions $X.XX`
- `Total ATM and debit card subtractions -$X.XX`
- `Total other subtractions -$X.XX`
- `Total checks -$X.XX`
- `Total service fees -$X.XX`

### Multi-page sections
Continue with header `<section title> - continued` (and on the parent header
the line `<parent> - continued`). Page footer "continued on the next page"
appears below the last transaction on a page. Strip these and the
"Page N of M" / "Petitioner XXXXXX" / "DAVID R GORENA ! Account # 4637 !
<period>" lines before parsing.

### Transaction line format
`MM/DD/YY  <Description>  -?[X,XXX.YY]`

- Date is two-digit year (`MM/DD/YY`).
- Amount is the LAST number on the line. Sign is present in subtraction
  sections, absent in deposits.
- **Sign convention:** the section determines debit/credit. Force amounts
  negative for ATM/Debit, Other subtractions, Checks, Service fees; force
  positive for Deposits.

### Multi-line descriptions
Some transactions wrap onto subsequent lines (e.g., eBay ACH entries
continue with `ID:1395398000 WEB`). Treat any line that does NOT start with
a `MM/DD/YY` and is NOT a Total/header/section title as a continuation of
the prior transaction's description.

### Skip / clean lines
- `Page \d+ of \d+`
- `Petitioner \d+`
- `DAVID R GORENA ! Account # 4637 ! <period>` (header band on each page)
- `continued on the next page`
- `This page intentionally left blank`
- Empty lines

## BoA Quirks
- **Beginning balance on a freshly opened account** is `$0.00` (e.g., May 30,
  2023). Statement period may span only ~13 days for the partial first month.
- **No "Checks" section** appears unless checks were written that period.
  Statements may have only Deposits + ATM/Debit + Other subtractions, or
  only ATM/Debit, etc.
- **Service fees** uses a slightly different column header
  (`Date Transaction description Amount`) but otherwise parses the same.
  The page intro contains a fee-summary box ("Total Overdraft fees ...")
  which is informational — do NOT treat the values inside it as
  transactions. The transaction rows always begin with `MM/DD/YY`.
- **Excel-export PDFs** (e.g., a "transaction history" download from the
  online portal) do NOT match this format — they have concatenated text
  with no spaces, dates rendered as `########`, and no Account Summary
  block. Skip those for forensic work; we cannot verify their authenticity
  or reconcile cleanly.

## Reference parser
`C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\parse_boa_4637_gorena.py`
