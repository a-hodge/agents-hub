---
provider: "General"
aliases: []
status: "reference"
---

# General Tips for Unknown Institutions

When encountering a new bank format:

1. **Extract text from 2-3 sample PDFs** and print the raw text page by page.
2. **Identify structural markers**: Look for repeated patterns across pages (headers, footers, section labels).
3. **Find the transaction table**: Look for column headers (DATE, DESCRIPTION, AMOUNT, BALANCE, DEBIT, CREDIT, CHECK).
4. **Determine date format**: `MM/DD`, `MM/DD/YY`, `MM/DD/YYYY`, or `Month DD`.
5. **Determine amount convention**: Single column with +/- signs? Separate debit/credit columns? Parentheses for negatives?
6. **Check for multi-line descriptions**: Does a transaction description ever wrap to the next line?
7. **Verify with running balance**: If a running balance column exists, use it to validate parsed amounts.
