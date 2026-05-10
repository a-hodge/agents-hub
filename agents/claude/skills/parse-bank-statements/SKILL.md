---
name: parse-bank-statements
description: This skill should be used when the user asks to "parse bank statements", "extract transactions from PDFs", "parse PDF statements into CSV", "extract bank statement data", "parse financial statements", or has a folder of bank statement PDFs that need to be converted into structured data.
argument-hint: [path-to-pdf-folder]
---

# Parse Bank Statements from PDFs

Extract structured transaction data from a folder of bank statement PDFs into CSV format. Designed for tracing and forensic accounting workflows where statement formats vary by institution and account.

## Workflow

### Phase 1: Discovery

1. List all PDF files in the target folder (`$ARGUMENTS` or current working directory if none provided).
2. Print an **enumerated list** of every PDF found (with index numbers) so the user can verify completeness before parsing begins.
3. Extract raw text from 2-3 sample PDFs using `pdfplumber` to understand the statement layout. Choose samples strategically: the first PDF chronologically, one from the middle, and one with the most pages (likely the most transactions).
4. Present the discovered structure to the user, including:
   - Statement period format and location
   - Account number format and location
   - Transaction table layout (columns, date format, amount sign conventions)
   - Beginning/Ending balance locations
5. **Check if an existing parser for the same institution already exists in the working directory** (e.g., a prior `parse_x9697_statements.py` for Chase). If the format matches, **run the existing parser directly** — just update the constants (folder path, output filename, account number) and execute. Do not regenerate a new parsing file when an existing one already works. Only create a new script if the institution or format is genuinely different.

### Phase 2: Field Mapping Confirmation

Ask the user to confirm or adjust the following field mappings before writing the parser:

| Field | Description |
|---|---|
| `statement_ending_dt` | The ending/closing date of the statement period |
| `acct_number` | Account identifier (typically last 4 digits) |
| `transaction_dt` | Date of each transaction (year often inferred from statement period) |
| `transaction_descr` | Transaction description text |
| `transaction_amt` | Transaction amount (negative for debits, positive for credits) |
| `Beginning Balance` | Opening balance for the statement period |
| `Ending Balance` | Closing balance for the statement period |

Confirm the user wants all of these, or if they need additional/different fields. Confirm the output filename convention.

### Phase 3: Environment Setup

**IMPORTANT: Always use the shared venv at `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv`.** Do NOT create .venv directories in project folders, working directories, or network drives.

1. Check if the shared venv already exists at `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv`.
   - If it exists, use it directly.
   - If it does not exist, create it: `python -m venv "C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv"` (ensure the parent directory exists first with `mkdir -p`).
2. Install `pdfplumber` in the shared venv if not already present. Use the venv's pip: `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv\Scripts\pip.exe install pdfplumber`
3. Run all Python scripts using the shared venv's interpreter: `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv\Scripts\python.exe`
4. Always set `PYTHONIOENCODING=utf-8` when running scripts, as bank statements contain special characters (smart quotes, em dashes) that fail under default Windows encoding.

### Phase 4: Parser Development

Write a Python script in the working directory that:

1. **Prints an enumerated file listing** before parsing begins, so the user can verify all expected PDFs are present.
2. **Extracts the statement period** - Parse the date range (e.g., "April 14, 2021 through May 13, 2021"). Handle formats where "through" may lack surrounding spaces.
3. **Extracts the account number** - Identify the account number pattern for the institution.
4. **Isolates the transaction block** - Look for structural markers in the text. Be aware that **marker formats evolve over time** within the same institution (e.g., Chase changed from `*start*transaction detail` to `*start*transactiondetail` in newer PDFs). Use flexible regex like `\s?` between words in markers to handle both old and new formats.
5. **Parses individual transactions** - Match transaction lines using regex. Handle:
   - Date inference (MM/DD needs year from statement period, handling cross-year statements)
   - Multi-line descriptions (continuation lines without a leading date)
   - Amount sign conventions (negative for debits, positive for credits; some institutions use separate debit/credit columns)
   - Duplicate date prefixes in descriptions (e.g., "04/29 04/29 Online Payment...")
6. **Extracts Beginning and Ending Balances** from the transaction block or summary section.
7. **Sorts all rows chronologically** before writing CSV. Do NOT rely on filename sort order — filenames like `2021.10.pdf` sort lexicographically before `2021.5.pdf`. Sort by:
   - Primary: `statement_ending_dt` (parsed as actual date)
   - Secondary: row type (Beginning Balance = 0, transaction = 1, Ending Balance = 2)
   - Tertiary: `transaction_dt` (parsed as actual date) for ordering transactions within a statement
8. **Adds a `balance_check` column** for Excel reconciliation:
   - First row (Beginning Balance): literal numeric value
   - All subsequent rows: `'=IF(SUM(IFERROR(FIND("Beginning Balance",$D{row}),0), IFERROR(FIND("Ending Balance",$D{row}),0)) > 0, $F{row-1},$F{row-1} + $E{row})`
   - The leading `'` prevents CSV from interpreting it as a formula; the user strips the `'` in Excel and drags down to reconcile.
9. **Outputs CSV** with columns: `statement_ending_dt`, `acct_number`, `transaction_dt`, `transaction_descr`, `transaction_amt`, `balance_check`
   - Beginning Balance row: `transaction_dt` = the **start date** of the statement period (e.g., for "April 14, 2021 through May 13, 2021", use `04/14/2021`)
   - Ending Balance row: `transaction_dt` = the **end date** of the statement period (e.g., `05/13/2021`)
   - This ensures every row has a date and the balance rows correspond to the actual statement date range.

For common bank-specific parsing patterns, consult `references/bank-format-patterns.md`.

### Phase 5: Validation

1. Run the parser against all PDFs and report per-statement results: transaction count, beginning balance, ending balance.
2. **Duplicate statement detection**: Compare parsed statement periods across all PDFs. If two different files produce the same statement period, flag them as duplicates and warn the user. This indicates misfiled PDFs (e.g., `2025.3.pdf` containing a Feb 2025 statement instead of March). Do NOT silently deduplicate — leave duplicates in the output so the user can identify which actual statements are missing.
3. **Missing statement detection**: After sorting chronologically, check for gaps where one statement's ending balance does not match the next statement's beginning balance. Report each gap with the affected dates and balance discrepancy. These gaps indicate missing statements that need to be requested from the client.
4. **Balance continuity report**: Print a clear summary of:
   - Statements that flow correctly (ending balance = next beginning balance)
   - Gaps where statements are missing
   - Duplicate statement periods (misfiled PDFs)
5. **Spot-check**: If the user provided example values (dates, amounts, descriptions), verify those appear correctly in the output.
6. **Report summary**: Total statements parsed, total transaction rows, duplicates found, gaps found, any parse errors.

## Key Parsing Considerations

- **Reuse parsers across accounts**: The same institution's parser works across different account types (checking, savings) and account numbers. Only constants change — do not rewrite parsing logic.
- **Marker format evolution**: Institutions change PDF formatting over time. When a marker regex fails on some PDFs but works on others, make the regex flexible (e.g., optional spaces) rather than writing separate parsers for old vs new formats.
- **Amount parsing**: Strip `$`, commas, and whitespace. Watch for amounts in parentheses meaning negative (common in some formats).
- **Cross-year statements**: A December statement may contain November transactions. When inferring the year from MM/DD, check whether the transaction date falls within the statement period using both the start and end year.
- **Multi-page transactions**: Concatenate text from all pages before parsing; transaction blocks may span pages.
- **Check transactions**: Some statements have a separate "CHECKS PAID" section. The same check may appear there and in the transaction detail. Avoid double-counting by parsing only the TRANSACTION DETAIL section.
- **Filename ≠ content**: Never trust filenames to determine statement dates or ordering. Always parse the actual statement period from the PDF text. Filenames may be mislabeled, duplicated, or use non-chronological naming schemes.

## Additional Resources

### Reference Files

For institution-specific parsing patterns and known quirks:
- **`references/bank-format-patterns.md`** - Known patterns for Chase, Bank of America, Wells Fargo, and other common institutions

### Related Skills
- **`/build-financial-tracing`** — Build the forensic tracing workbook from the parsed CSV data (the standard next step after extraction). Converts flat transaction CSVs into per-account, per-period tracing exhibits with running balances and reconciliation.
