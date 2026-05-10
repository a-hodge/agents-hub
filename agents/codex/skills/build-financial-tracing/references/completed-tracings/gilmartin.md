---
case: "Gilmartin"
imomo: "Gilmartin"
jurisdiction: "Texas"
dom: "2024-05-26"
report_type: "PRELIMINARY"
status: "delivered"
institutions: ["Chase Bank"]
account_types: ["Checking", "Savings"]
date_range: "May 2021 - January 2026"
statements_parsed: 58
---

# Gilmartin — Completed Tracing Reference

## Case Overview
- **Subject party**: Robbie Gilmartin
- **DOM**: May 26, 2024
- **Account types**: Bank checking and savings (no securities)

## Accounts Traced

| Account | Institution | Type | Statements | Rows |
|---------|------------|------|------------|------|
| x9697 | Chase | Premier Plus Checking | 28 | 102 txns |
| x5726 | Chase | Premier Savings | 30 | 100 txns |

## Workbook Structure (5 sheets)
- Summary - Totals
- Chase x9697 (checking)
- Chase x5726 (savings)
- Blank Cash, Blank Holdings (templates)

## Pipeline
- **Parse**: `parse_x9697_statements.py` + `parse_x5726_statements.py` (~7.8 KB each, identical Chase logic)
- **Output**: CSV -> XLSX with balance reconciliation formulas
- **No build script**: Simpler than brokerage — parse directly to tracing workbook format

## Key Decisions
- **Bank tracings are simpler**: No securities, no holdings, no options. Just date + description + amount + running balance.
- **Same parser for both accounts**: Chase checking and savings use identical PDF structure. Only file paths and account constants change.
- **Balance check formula**: Excel formula column that accumulates transactions and skips Beginning/Ending Balance rows. Mismatches reveal parsing gaps.
- **No SP/CP allocation**: Bank accounts opened post-marriage — simpler characterization.

## Key Challenges
- **Chase PDF format evolution**: Markers changed from `*start*transaction detail` (spaced) to `*start*transactiondetail` (concatenated) around mid-2025. Flexible regex handles both.
- **Date inference**: Transaction dates are MM/DD only; year inferred from statement period with cross-year handling.
- **Duplicate date prefix**: Some Chase descriptions start with repeated date (`"04/29 04/29 Online Payment..."`). Strip the leading MM/DD.

## Lessons for Future Cases
1. **Bank statement parsing is a solved pattern** — Chase parser is reusable with minimal changes
2. **Balance check formula** is essential for validation (catches missing transactions immediately)
3. **Duplicate/gap detection** by comparing consecutive statement ending/beginning balances
4. **No need for three-phase pipeline** on bank accounts — parse directly to final format
5. **Chase patterns documented** in `parse-bank-statements/references/chase.md`
