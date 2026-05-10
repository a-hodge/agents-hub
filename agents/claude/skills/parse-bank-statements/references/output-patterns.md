---
provider: "General"
aliases: []
status: "reference"
---

# Output Patterns (All Institutions)

### Chronological Sort Key

Filenames are unreliable for ordering (e.g., `2021.10.pdf` sorts before `2021.5.pdf` lexicographically). Always sort by parsed dates:

```python
def sort_key(row):
    stmt_dt = datetime.strptime(row["statement_ending_dt"], "%m/%d/%Y")
    if row["transaction_descr"] == "Beginning Balance":
        row_type = 0
    elif row["transaction_descr"] == "Ending Balance":
        row_type = 2
    else:
        row_type = 1
    txn_dt = (
        datetime.strptime(row["transaction_dt"], "%m/%d/%Y")
        if row["transaction_dt"]
        else datetime.min
    )
    return (stmt_dt, row_type, txn_dt)
```

### Balance Check Formula Column

Add a `balance_check` column (column F) for Excel reconciliation:

```python
for i, row in enumerate(all_rows):
    if i == 0:
        row["balance_check"] = row["transaction_amt"]
    else:
        excel_row = i + 2  # row 1 is header, data starts at row 2
        row["balance_check"] = (
            f"'=IF(SUM(IFERROR(FIND(\"Beginning Balance\",$D{excel_row}),0),"
            f" IFERROR(FIND(\"Ending Balance\",$D{excel_row}),0))"
            f" > 0, $F{excel_row - 1},$F{excel_row - 1} + $E{excel_row})"
        )
```

**How it works in Excel:**
- F2 = literal beginning balance number
- F3+ = formula that adds `transaction_amt` to previous running balance, but carries forward (skips) Beginning Balance and Ending Balance rows
- If extraction is correct, the formula-computed running balance at each Ending Balance row should match the `transaction_amt` value
- Balance breaks at statement boundaries reveal missing or misfiled statements

**CSV compatibility:** The leading `'` stores the formula as text in CSV. User strips the `'` in Excel, drags the formula down, and saves as `.xlsx`.

### Duplicate and Gap Detection

After parsing, compare consecutive statements (sorted chronologically) to detect:

1. **Duplicates**: Two PDFs with the same `statement_ending_dt` -- indicates a misfiled file
2. **Gaps**: Statement N's ending balance != Statement N+1's beginning balance -- indicates a missing statement

Leave duplicates in the output rather than deduplicating. The user needs to see them to identify which actual statements are missing and request them from the client.
