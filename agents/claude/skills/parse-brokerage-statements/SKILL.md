---
name: parse-brokerage-statements
description: This skill should be used when the user asks to "parse brokerage statements", "extract investment data from PDFs", "parse Fidelity statements", "parse Schwab statements", "extract holdings from PDFs", "parse investment account statements", or has a folder of brokerage/investment statement PDFs that need to be converted into structured data. This is for investment/brokerage accounts (holdings, securities transactions, account summaries), NOT bank checking/savings accounts.
argument-hint: [path-to-pdf-folder]
---

# Parse Brokerage/Investment Statements from PDFs

Extract structured financial data from a folder of brokerage/investment statement PDFs into XLSX format. Designed for property tracing and forensic accounting workflows. Unlike bank statements (flat transaction lists), brokerage statements contain multiple data domains: account summaries, per-security holdings, and securities transactions.

## Default Output Standard

For any **brokerage, IRA, 529, or other account involving the buying, selling, reinvestment, maturity, or transfer of securities**, the default output and workbook layout should mirror the validated Edward Jones outputs used in:

- `EJ x6798`
- `EJ Joint x2796`

Unless the user explicitly asks for something different, treat that as the house standard:

- one **Cash Activity** workbook with:
  - `Account Summary`
  - `Cash Transactions`
  - `Warnings`
- one **Holdings Activity** workbook with:
  - `Holdings Snapshot`
  - `Securities Transactions`
  - `Warnings`
- a **cash audit layout** where `Cash Transactions` includes:
  - transaction rows plus inserted `Balance` rows
  - `Ending Balance` in column `G`
  - `Running Total` in column `H`
  - security cash-impact rows included where needed for reconciliation
- a **linked cash ledger** as the default tracing-oriented companion output when the matter involves tracing or allocation of security transactions:
  - append security metadata back onto the cash ledger for `Buy`, `Sell`, and `Reinvestment` rows
  - include matched `Security Name`, `Quantity`, `Price`, `Amount`, match method, and audit/reference columns

This is the default not only for taxable brokerage accounts, but also for IRAs and other securities-bearing accounts. Do **not** fall back to a bank-style single-ledger parse merely because the account has cash activity.

## Key Differences from Bank Statements

- **Multiple data domains**: Holdings (positions), activity (transactions), and account summary (cash flows) are separate sections needing different parsers
- **Per-security detail**: Tracks individual securities with quantity, price per unit, cost basis — not just dollar balances
- **Asset class hierarchy**: Holdings grouped under categories (Stocks, ETFs, Mutual Funds, Options, Bonds, Core/Cash)
- **Multi-account PDFs**: A single statement PDF often contains multiple accounts (brokerage, IRA, Roth IRA)
- **Numeric precision anchoring**: Lines identified by decimal patterns (qty=3 decimals, price=4+ decimals, dollars=2 decimals) rather than column position
- **Two output workbooks**: Cash activity and holdings activity serve different analytical purposes and get separate files

## Workflow

### Phase 1: Discovery

1. List all PDF files in the target folder (`$ARGUMENTS` or current working directory if none provided).
2. Print an **enumerated list** of every PDF found so the user can verify completeness.
3. Extract raw text from 3 sample PDFs using `pdfplumber` — choose the earliest, one from the middle, and the most recent. This captures format evolution.
4. **Identify the brokerage institution** (Fidelity, Schwab, Vanguard, etc.) from the PDF text.
5. **Detect format variations** across the date range — brokerages frequently change PDF layouts. Common triggers: adding new account types, redesigning statement structure.
6. Present the discovered structure to the user:
   - Statement period format and location
   - Account numbers and types found
   - Whether single-account or multi-account format
   - Holdings table layout (columns, data types)
   - Activity/transaction section structure
   - Account Summary layout
7. **Check if an existing parser for the same institution already exists** in the working directory. If the format matches, adapt the existing parser rather than writing from scratch.

### Phase 2: Field Mapping Confirmation

Ask the user to confirm the output structure. The default is the `x6798/x2796` style output set:

**Workbook 1: Cash Activity** (`{institution}_cash_activity.xlsx`)

| Sheet | Fields |
|---|---|
| Account Summary | Period Start, Statement Date, Account Number, Account Name, Beginning Value, Ending Value, Additions, Deposits, Contributions, Subtractions, Exchanges Out, Distributions, Transaction Costs, Change in Investment Value, Dividends, Interest, Total Income, Securities Bought, Securities Sold |
| Cash Transactions | Statement Date, Account Number, Settlement Date, Type, Description, Amount, Ending Balance, Running Total |
| Warnings | Filename, Account, Category, Message |

**Cash Transactions Audit Columns (Ending Balance + Running Total)**

The Cash Transactions sheet includes a built-in audit mechanism to verify completeness of extracted transactions:

1. **Balance rows**: After all transaction rows for each statement period, insert a "Balance" row:
   - Type = `"Balance"`
   - Description = `"Ending Balance"`
   - Amount = `None` (no dollar amount in the Amount column)
   - Ending Balance (col G) = the **closing cash balance** from the statement (e.g., "Closing Cash Balance" for JP Morgan, "Ending Balance" from Bank Sweep for Schwab, "Core Account" ending value for Fidelity)
   - Running Total (col H) = Excel formula (see below)

2. **Running Total formulas** (Column H): Every row gets an Excel formula:
   - First data row (row 2): `=+G2+F2` — seeds from the first Ending Balance value
   - All subsequent rows: `=IF(D{row}="Balance",H{row-1},H{row-1}+F{row})`
   - On Balance rows, the formula passes through the prior running total (does NOT add anything)
   - On transaction rows, the formula adds the Amount to the prior running total

3. **How to verify**: When the audit is working correctly, Column H on each Balance row should equal Column G. Any discrepancy means a transaction was missed or mis-parsed for that period. The first Balance row establishes the seed; subsequent Balance rows validate the cumulative total.

4. **Closing cash balance parsing**: Each institution has a different location for the ending cash balance:
   - **Fidelity**: Core Account ending value from Account Summary, or "Ending Core Account" from Holdings
   - **E*Trade**: Cash balance from Account Summary section
   - **JP Morgan**: `CLOSING CASH BALANCE` from the Cash Flow Summary section
   - **Schwab**: Bank Sweep `EndingBalance` from Bank Sweep Activity section, or `EndingCash` from Transaction Summary
   - Always extract the **cash/sweep balance**, NOT the total account value (which includes securities)

**Workbook 2: Holdings Activity** (`{institution}_holdings_activity.xlsx`)

| Sheet | Fields |
|---|---|
| Holdings Snapshot | Statement Date, Account Number, Asset Class, Security Name, Symbol, Quantity, Price Per Unit, Beginning Market Value, Ending Market Value, Cost Basis, Unrealized Gain/Loss |
| Securities Transactions | Statement Date, Account Number, Settlement Date, Type, Security Name, CUSIP, Quantity, Price, Cost Basis, Amount, Gain/Loss |
| Warnings | Filename, Account, Category, Message |

**Workbook 2A: Linked Cash Activity** (`{institution}_cash_activity_security_linked.xlsx`) — default companion output when tracing is expected

| Sheet | Fields |
|---|---|
| Cash Transactions | Original Cash Transactions columns plus appended matched security fields such as Security Name, Quantity, Price, Amount, Match Method, Match Note, Holdings Txn Row |
| Security Link Audit | Cash row -> holdings row mapping audit for Buy / Sell / Reinvestment rows |

**Workbook 3: Forensic Tracing** (`{institution}_tracing.xlsx`) — built as a second-pass script from Workbooks 1 & 2

| Sheet | Contents |
|---|---|
| Cash {acct} (per account) | Cash Activity Tracing: Beginning Balance → individual cash & securities transactions → Market Movement (unrealized G/L) → Reconciling Adj (if any) → Ending Balance. Running cumulative balance per period. Statement Period column shows full date range (e.g., "04/01/2020 - 05/31/2020"). |
| Units {acct} (per account) | Securities Unit Tracking: per-security unit tracking with cumulative balances, anchored by holdings snapshots, with DRIP/position adjustments. |
| Options | Options transactions and holdings snapshots summary. |

The tracing workbook uses a reconciliation formula per period:
- **Market Movement** = Change in Investment Value − Total Income − sec_txn_total (pure unrealized G/L)
- **Expected Cash** = Deposits + Contributions + cash_subs + Income
- **cash_subs** = Subtractions − unitemized_fees (where unitemized_fees = summary fees − parsed fee transactions)
- **Gap** = Expected Cash − cash_txn_total → shown as "Reconciling Adj" if ≥ $0.01

Key design decisions for the tracing formula:
- Use `deposits + contributions` instead of broad `additions` (which includes non-cash Securities Transferred In)
- Exclude only unitemized transaction costs (SEC/TAF fees baked into securities amounts) from subtractions
- Dividend reinvestments are securities purchases, NOT cash outflows — filter them from cash transaction parsing
- Securities buy/sell amounts cancel out (both sides use parsed amounts), so they don't appear in the cash gap formula

Confirm the user wants all of these, or if they need different fields. Both extraction workbooks sorted oldest to newest, then by account number. If the user is doing tracing work, assume the linked cash activity workbook should also be produced unless they opt out.

### Phase 3: Environment Setup

**IMPORTANT: Always use the shared venv at `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv`.** Do NOT create .venv directories in project folders, working directories, or network drives.

1. Check if the shared venv exists. If not, create it.
2. Install `pdfplumber` and `openpyxl` if not already present.
3. Run all scripts using: `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv\Scripts\python.exe`

### Phase 4: Parser Development

Write a Python script in the working directory's `data_analysis/` subfolder (create if needed). The script should follow this architecture:

```
# Script 1: extract_{institution}.py
main()
  -> discover_pdfs()              # Sort all PDFs by date from filenames
  -> for each PDF:
       -> extract text with pdfplumber
       -> extract_period_start()   # Get statement period start date from header
       -> detect_format()          # Identify layout variant from page 1
       -> segment_by_account()     # Split pages into per-account text blocks
       -> for each account block:
           -> split_into_sections()    # Named sections via header patterns
           -> parse_account_summary()  # Attach period_start_date to summary
           -> parse_holdings()
           -> parse_activity()         # All subsections: Securities, Dividends,
                                       #   Deposits, Withdrawals, Fees & Charges,
                                       #   Contributions, Distributions, Exchanges,
                                       #   Other Activity In/Out
  -> write_cash_xlsx()
  -> write_holdings_xlsx()

# Script 2: build_tracing.py (second pass)
main()
  -> load_data()                  # Read from Workbooks 1 & 2
  -> build_cash_tracing()         # Per-account cash activity with reconciliation
  -> build_securities_tracking()  # Per-security unit tracking
  -> build_options_summary()      # Options transactions and holdings
```

#### 4a. Format Detection
Examine page 1 text for institution-specific markers that indicate the statement layout version. Brokerages change formats over time (e.g., Fidelity switched from single-account to multi-account format in late 2021).

#### 4b. Multi-Account Page Segmentation
Scan each page for account number patterns. All pages between one account marker and the next belong to that account. Concatenate into a single text block per account. For single-account statements, all pages = one account.

#### 4c. Section Splitting
Split each account's text block into named sections using header patterns (e.g., "Account Summary", "Holdings", "Activity"). Use `startswith()` matching — NOT substring `find()` — to avoid false positives from chart labels or similar text. Handle `(continued)` suffixes by appending to the same section.

#### 4d. Holdings Parser — Decimal-Precision Anchoring
This is the most complex parser. The key insight: **all numeric data for a holding appears on ONE line**. Match each line individually against a regex anchored on decimal precision:

```python
holding_re = re.compile(
    r"(-?\$?[\d,]+\.\d{2}|unavailable)\s+"   # beginning market value (2 dec)
    r"(-?[\d,]+\.\d{3})\s+"                   # quantity (3 decimals)
    r"\$?([\d,]+\.\d{4,5})\s+"                # price per unit (4+ decimals)
    r"(-?\$?[\d,]+\.\d{2})\s+"                # ending market value (2 dec)
    r"(not applicable|-?\$?[\d,]+\.\d{2}|-)"   # cost basis (2 dec)
)
```

Description = everything before the match on the same line. After matching, consume trailing lines (name continuation, symbol in parentheses, EY%, SHT flag) with conservative stop conditions.

#### 4e. Activity Parser — Date-Anchored
Split activity into subsections by type. Within each subsection, anchor on `MM/DD` settlement date patterns. Accumulate description text until the next date line.

**All known Fidelity activity subsections** (all must be parsed — missing any causes reconciling adjustments in the tracing):
- Securities Bought & Sold → securities transactions (buy/sell with quantity, price, amount)
- Dividends, Interest & Other Income → **cash transactions** (dividends and interest are cash inflows) + **securities transactions** (Reinvestment entries are share purchases funded by dividends — route to securities, not cash)
- Deposits → cash transactions (simple date/description/amount format)
- Withdrawals → cash transactions (same format as Deposits)
- Contributions → cash transactions
- Distributions → cash transactions
- Exchanges Out → cash transactions
- Fees and Charges → cash transactions (two-column layout: `Date Description Amount Date Description Amount` — ADR custody fees)
- Other Activity In / Other Activity Out → securities transactions (expired options, transfers — Amount usually "-")
- Core Fund Activity → informational only (sweep fund movements)

#### 4f. Account Summary Parser
Line-based regex for labeled values: `Beginning Account Value`, `Ending Account Value`, `Additions`, etc. Be aware that pdfplumber may interleave left/right columns — don't rely on start-of-line anchoring for all fields.

#### 4g. Cash Transactions Audit Columns
The `write_cash_xlsx()` function must include the audit mechanism on the Cash Transactions sheet:

1. **Parse closing cash balance** during extraction — add `closing_cash_balance` to each account's summary dict. This is the ending cash/sweep balance (NOT total account value). Location varies by institution.

2. **Write Balance rows** — after writing all transaction rows for each statement period, append a Balance row with `Type="Balance"`, `Description="Ending Balance"`, `Amount=None`, and `Ending Balance=closing_cash_balance`.

3. **Write Running Total formulas** — Column H gets an Excel formula on every data row:
```python
if row_num == 2:  # first data row
    ws.cell(row=row_num, column=8, value=f"=+G{row_num}+F{row_num}")
else:
    ws.cell(row=row_num, column=8, value=f'=IF(D{row_num}="Balance",H{row_num-1},H{row_num-1}+F{row_num})')
```

4. **Multi-account output** — when a source PDF contains multiple accounts, write **separate output files per account** (e.g., `jpmorgan_x8680_cash_activity.xlsx`, `jpmorgan_x8683_cash_activity.xlsx`). The audit running total must be continuous within each file, so mixing accounts in one file would break the cumulative sum.

### Phase 5: Validation

1. Run against all PDFs — should complete without crashes.
2. Check warnings sheet for parse failures.
3. **Account count progression**: Verify the number of accounts per month makes sense (may increase as new accounts are opened).
4. **Beginning/ending value continuity**: For each account, check that month N's ending value ≈ month N+1's beginning value. Report mismatches.
5. **Cash audit column check**: Open the Cash Transactions sheet and verify that Column H (Running Total) on Balance rows matches Column G (Ending Balance). Discrepancies indicate missed or mis-parsed transactions for that period. Report any periods where the audit does not reconcile.
6. **Spot-check**: Compare 3-4 statements (early, mid, recent) against the PDF source manually.
7. **Report summary**: Total statements parsed, account-months, holdings count, transaction counts, warnings.

## Key Parsing Considerations

- **pdfplumber column interleaving**: When a PDF has side-by-side columns, pdfplumber may merge them into single lines. This breaks line-start anchoring for fields like Dividends and Interest. Always check extracted text structure.
- **Trailing EAI/EY values**: Estimated Annual Income and Estimated Yield appear on lines AFTER the holding data. These must be filtered from name continuation logic, not appended to security names.
- **Subtotal rows**: Lines like "Total Stocks", "Total Core Account", or lines of pure numbers are subtotals. Filter with specific stop conditions. Be precise — "Total" can appear in fund names (e.g., "VANGUARD TOTAL STK MKT ETF").
- **"unavailable" values**: Some values (cost basis, beginning value for new positions) may be "unavailable" or "not applicable". Parse as None.
- **Margin flag (M prefix)**: Some holdings have an "M" prefixed to the security name indicating margin. Strip and flag.
- **Short flag (SHT suffix)**: Short positions marked with "SHT". Flag `is_short=True`.
- **FIFO flag (f suffix)**: Cost basis values may have trailing "f" for FIFO. Strip before parsing.
- **Bond flag (B suffix)**: Cost basis may have trailing "B". Strip before parsing.
- **Cross-year settlement dates**: December statements may have January settlement dates (next year) or vice versa. Infer year from the statement period.
- **Format evolution within same institution**: Expect the PDF structure to change over a multi-year span. Build format detection early and handle both old and new layouts.
- **Dividend reinvestments are securities purchases**: In Dividends, Interest & Other Income, "Reinvestment" entries (e.g., `07/12 HIMAX TECHNOLOGIES ADR REP 2 ORD 43289P106 Reinvestment 6.005 $15.27090 -$91.70`) are share purchases funded by dividends. Route to securities transactions (type="Reinvestment"), NOT cash. The paired "Dividend Received" entry captures the cash inflow separately. Parse quantity (3 decimals), price (4+ decimals), and amount ($X.XX) from the reinvestment line.
- **CD rate patterns interfere with dollar parsing**: Lines like `5.30000% 12/20/2023` can match dollar amount regexes as `$5.30`. Strip CD rate patterns (`r"\d+\.\d{3,}%\s*\d{2}/\d{2}/\d{4}"` and `r"\d+\.\d{3,}%"`) before extracting dollar amounts from dividend/interest lines.
- **Bimonthly statements**: Some periods are bimonthly (e.g., "April 1, 2020 - May 31, 2020"). These are NOT missing months — end-to-begin values match perfectly. Extract the period start date from the statement header to identify these.
- **Additions vs Deposits+Contributions**: The summary "Additions" field includes non-cash items (Securities Transferred In). For cash reconciliation, use `Deposits + Contributions` instead.
- **Transaction Costs (SEC/TAF fees)**: The summary Transaction Costs field includes fees that are baked into securities transaction amounts (SEC/TAF fees) as well as separately itemized fees (ADR custody fees). Only subtract *unitemized* fees from subtractions: `unitemized_fees = summary_fees - parsed_fee_txn_total`.
- **Fees and Charges two-column layout**: The "Fees and Charges" subsection uses a compact two-column format where the transaction and a "Total" appear on the same line: `07/12 Himax Technologies Adr Rep 2 Ord -$3.50 Total Fees and Charges -$3.50`.
- **Stock distributions are NOT cash dividends**: In Dividends, Interest & Other Income, stock distributions (e.g., Apple 4:1 stock split) appear with a Quantity value (3 decimal places like `80.535`) but no dollar Amount (`-`). These affect holdings (unit count), not cash. Detect by: `"Distribution" in description AND quantity pattern (\b\d+\.\d{3}\b) AND no dollar amount (\$[\d,]+\.\d{2})`. Skip these from cash transactions.
- **Sparse Account Summary income fields**: Some statement periods (especially bimonthly or low-activity) omit Dividends/Interest/Total Income from the Account Summary section entirely, even though income transactions exist. When `total_income` is 0/None in the summary, fall back to computing income from parsed dividend/interest/capital gain cash transactions for that period.

For institution-specific parsing patterns, consult `references/brokerage-format-patterns.md`.

## Cross-Brokerage Lessons (Fidelity + E*Trade + Edward Jones)

These patterns apply regardless of institution:

- **Securities Transactions is the authoritative source for Buy/Sell trade data.** It has every individual trade with trade date, settlement date, symbol, quantity, price, and amount. Some brokerages (E*Trade) aggregate trades into "Cash Sweep" entries in the cash section — the build script should bypass these and pull from Securities Transactions instead.
- **Always output both Trade Date and Settlement Date** in the Securities Transactions sheet. The build script uses trade dates; settlement dates are useful for reconciliation.
- **Corporate actions (reverse splits, name changes, spinoffs)** may not appear as explicit transactions. Detect from holdings ratio gaps: if cumulative units diverge from holdings snapshot by a clean integer ratio (2:1, 4:1, etc.), it's a reverse split. Also parse "Other" type transactions.
- **Account migrations** (e.g., E*Trade to Morgan Stanley) create different account numbers for the same underlying account. Map old and new numbers together.
- **Format evolution**: Expect PDF formats to change over multi-year spans. Build format detection early. E*Trade had two completely different formats (CID-encoded vs Morgan Stanley).
- **Cash audit columns are mandatory**: Every Cash Transactions sheet must include Balance rows with Ending Balance and Running Total formulas. This is the primary QA mechanism — if the running total on a Balance row doesn't match the statement's closing cash balance, transactions are missing. Parse the closing cash/sweep balance (NOT total account value) during extraction. When multiple accounts exist in one source PDF, write separate output files per account so the running total stays continuous.
- **OCR-scanned brokerage statements need account-page anchoring before section parsing**: Edward Jones worked much better once the parser stopped treating the whole OCR text as one stream and instead anchored to the target account pages using account number + summary markers such as `Value Summary`.
- **Amount normalization should tolerate OCR digit contamination**: In Edward Jones, a stray leading `7` was sometimes introduced into dollar amounts. Matching and post-processing should allow normalized amount comparison instead of relying on exact OCR text.
- **A separate cash-to-holdings linker pass is useful for tracing**: After extraction, it can be worth producing a linked cash workbook that maps `Buy` / `Sell` / `Reinvestment` rows back to `Securities Transactions` so the cash ledger carries security name, quantity, and price for tracing workflows.
- **The `x6798/x2796` workbook structure is the default house format for securities accounts**: For brokerage accounts, IRAs, 529s, and similar accounts, default to separate cash and holdings workbooks plus the linked cash ledger when tracing is involved. This layout proved materially more usable for downstream tracing than a generic or reduced-output parse.

## Additional Resources

### Reference Files

- **`references/brokerage-format-patterns.md`** - Index of per-provider pattern files. Load only the relevant provider:
  - `references/fidelity.md` — Fidelity Investments (validated, Pels case)
  - `references/etrade.md` — E*Trade / Morgan Stanley (validated, Lamb case)
  - `references/edward-jones.md` — Edward Jones (validated, Gossell case)
  - `references/schwab.md` — Charles Schwab (placeholder)
  - `references/vanguard.md` — Vanguard (placeholder)
  - `references/general-tips.md` — Tips for unknown institutions
  - Each file has frontmatter with `provider`, `aliases`, `account_patterns` for identification
- **`references/edward_jones_template.py`** — reusable Edward Jones parser template capturing the OCR-tolerant account-page approach validated in Gossell
- **`references/brokerage_cash_to_holdings_linker.py`** — reusable post-processing script that appends matched security metadata back onto the cash ledger for tracing support
### Related Skills
- **`/build-financial-tracing`** — Build the forensic tracing workbook from the extracted data (the standard next step after extraction). Contains a complete working template at `references/build_tracing_template.py` and documentation of the SP/CP formula-based tracing pattern validated across Pels and Lamb cases.
