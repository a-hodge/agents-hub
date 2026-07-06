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

For holdings work, the current benchmark is the event-level Morgan Stanley x7870 rebuild documented in `references/holdings-output-benchmark.md`. Unless the user explicitly asks for something different, treat these together as the house standard:

- one **Cash Activity** workbook with:
  - `Account Summary`
  - `Cash Transactions`
  - `Warnings`
- one **Holdings Activity** workbook with:
  - `Holdings Control Audit`
  - `Holdings Snapshot`
  - `Securities Transactions`
  - `Corporate Actions`
  - `Source Share Events`
  - `Shares Tracking`
  - `Share Rollforward Audit`
  - `Names|Tkrs` when identifier cleanup is needed
  - `Warnings`
- a **cash audit layout** where `Cash Transactions` includes:
  - transaction rows plus inserted `Balance` rows
  - `Ending Balance` in column `G`
  - `Running Total` in column `H`
  - security cash-impact rows included where needed for reconciliation
- a **linked cash ledger** as the default tracing-oriented companion output when the matter involves tracing or allocation of security transactions:
  - append security metadata back onto the cash ledger for `Buy`, `Sell`, and `Reinvestment` rows
  - include matched `Security Name`, `Quantity`, `Price`, `Amount`, match method, and audit/reference columns

## Definition of Complete

A brokerage extraction is not complete just because the parser ran. Complete means the extraction has reached the same no-open-audit state achieved for Erusta MS x7870 and MS x1890:

- Cash workbook: every statement period has a balance row, and every balance row's running total ties to the statement ending cash/sweep balance.
- Holdings workbook: every statement period in `Holdings Control Audit` ties parsed holdings value to the statement ending account value.
- Share rollforward: every security in `Share Rollforward Audit` is `OK`.
- Source events: reinvestments, transfers, stock splits, exchange delivered in/out, and other source-visible unit changes are represented in `Source Share Events` and included in `Securities Transactions`.
- Warnings: `Warnings` is empty, or every warning is explicitly explained as a source-document limitation or follow-up item.
- Residual differences: any unreconciled cash balance, holdings-control difference, or share-rollforward `REVIEW` means the extraction is still in repair/QC, not complete.

Do not present a brokerage extraction as final if it relies on unexplained reconciling adjustments to force audit columns to tie. If a manual or inferred adjustment is unavoidable, label it clearly, preserve the source basis, and report it as a follow-up.

The holdings workbook is not complete until the share rollforward audit ties every security or isolates each exception with a source-backed explanation. Tying ending market value alone is not enough.

This is the default not only for taxable brokerage accounts, but also for IRAs and other securities-bearing accounts. Do **not** fall back to a bank-style single-ledger parse merely because the account has cash activity.

## Recent Lessons: Erusta and Marshall Event Extractions

- Treat `references/event_workbook_goal.xlsx` as the default holdings workbook goal state. The first pass for any holdings extraction should include `Source Share Events`, `Shares Tracking`, and `Share Rollforward Audit`; these are not optional enhancement tabs.
- Holdings/security event tabs must be reviewer-chronological. Sort `Securities Transactions` and `Source Share Events` by account, statement date, trade/event date, and then same-day additions before reductions when unit flow is relevant. In `Shares Tracking`, sort `ACTIVITY` rows chronologically within each security group, place same-day additions before reductions, and recompute cumulative units after sorting so the closing audit row still reflects the visible row order.
- Make `Shares Tracking` reviewer-readable, not just mathematically complete. Include per-security grouping and clear row types such as `SECURITY HEADER`, `OPENING`, `ACTIVITY`, and `CLOSING AUDIT`, with the closing row showing final cumulative units, expected final units, difference, and audit status.
- Add a visible `Validation` column to the cash workbook's `Cash Transactions` sheet. Balance rows should return `PASS` or `REVIEW`, not require the reviewer to mentally compare `Ending Balance` and `Running Total`.
- Cash transaction rows must be chronological within each account/statement ledger. When multiple transactions share the same date, sort cash inflows/deposits before cash outflows/withdrawals/purchases so the running cumulative sum reflects the conservative source-of-funds assumption.
- Do not use unexplained cash tie-out rows to force the cash ledger to pass. If cash does not tie, keep the extraction in repair/QC. If a source-backed inferred adjustment is unavoidable, label it clearly in the transaction row and in `Warnings`.
- For Fidelity statements, prefer `Core Fund Activity` as the authoritative cash/sweep balance-impact ledger when present, but do not collapse source economics into the core-fund row. For tracing, extract the source row and the core-fund movement as separate rows: for example, a security dividend is a positive `Dividend` cash-impact row with zero cash/sweep balance impact, followed by the SPAXX/core-fund `Buy` or `Reinvestment` row with negative cash impact and positive balance impact. When SPAXX/core money market is sold to fund purchases of other securities, retain the SPAXX `Sell` row as the negative balance-impact row and add the destination security `Buy` row(s) separately with cash impact and zero cash/sweep balance impact. Deposits, transfers, interest, and dividends should remain visible as their own source rows; SPAXX/core-fund buys, sells, and reinvestments should carry the balance impact used by the ending-balance validation.
- Fidelity cash workbooks that involve SPAXX or another core money market should include distinct `Cash Impact` and `Balance Impact` columns. Same-day ordering should place source inflows before sweep/core outflows. Running totals and `PASS`/`REVIEW` validation should use `Balance Impact`, while `Cash Impact` remains available for forensic tracing of the source inflow/outflow. Parse core-fund rows even when the final balance is shown as `-` instead of `0.00`, and for sparse or year-end-report statement sets, validate cash in per-statement opening-to-closing segments rather than forcing continuity across missing monthly periods.
- For Schwab brokerage cash activity, use `Bank Sweep Activity` ending balances as the cash audit target and preserve transaction-level detail from `Transaction Details`. The preferred cash workbook shape matches the recent JP Morgan settlement-date cash workbooks: `Statement Date`, `Account Number`, `Date`, `Type`, `Description`, `Amount`, `Quantity`, `Price`, `Ending Balance`, `Running Total`, and `Validation`. Standardize Schwab categories into reviewer-friendly types such as `Deposit`, `Transfer`, `Interest`, `Dividend`, `Buy`, `Sell`, `Security Received`, and capital-gain types rather than leaving raw categories like `Purchase`, `Sale`, or `Other Activity` when a clearer type is available.
- Schwab descriptions often extract as squished OCR text. Do not pass raw strings such as `SCHWABUSBROADMARKET`, `SPDRPORTFOLIOS&P600`, or `BANKINT...` directly into the final workbook when they can be cleaned. Expand known security names, include ticker in parentheses, and for security-related cash rows include `qty`, `price`, and `settlement cash amount` or `value` in the description while also populating the `Quantity` and `Price` columns. ACAT-delivered securities should appear as zero-dollar `Security Received` rows with quantity, price, value, and `non-cash security movement` noted so the cash rollforward still ties.
- For JP Morgan statements, use the `CASH FLOW SUMMARY` section for cash ledger validation, but do not stop at summary-only cash rows when transaction detail is visible. Parse transaction-level buys, sells, pending trades, reinvestments, delivered/received securities, cash transfers, and sweep activity from source sections, then reconcile those source-backed rows to the summary closing cash balance.
- In JP Morgan activity parsing, test delivered/received securities patterns before generic cash deposit/withdrawal patterns. Delivered-security rows can otherwise be swallowed as cash rows because they end with parenthesized dollar values.
- JP Morgan securities quantities and prices may be whole numbers or decimals. Regexes must accept both forms, such as `105` and `105.000`, or `64` and `64.00`.
- JP Morgan pending trades should be captured in the statement period where the trade was initiated. When the same trade appears later as a settled prior-period transaction, skip it for cash impact if the trade date falls outside the current statement period so it is not double-counted.
- JP Morgan `REINVEST` rows inside `TRADE AND INVESTMENT ACTIVITY` are cash-impacting debits when the related dividend/income is credited in the cash flow summary. Parse them as `Reinvestment` rows. Do not treat sweep-program `MONTHLY INTEREST REINVESTED` rows as security reinvestment debits; those are internal cash/sweep movements and should not create a second cash impact.
- JP Morgan holdings/event extraction must also parse `REINVEST` rows inside `TRADE AND INVESTMENT ACTIVITY` as first-class source share events. Do not allow reinvestment lines to become continuation text on the prior buy/sell; continuation collection should stop on `BUY`, `SELL`, `REINVEST`, `DELIVERED`, and `RECEIVED`.
- JP Morgan year-end statements frequently contain mutual-fund reinvestments for Fidelity and Six Circles securities. Verify these appear in both `Securities Transactions` and `Source Share Events`, with quantity, price, amount, symbol, and source line populated.
- For JP Morgan QBERQ sweep tracking, treat the sweep product as a securities-style rollforward using `SWEEP PROGRAM ACTIVITY` opening/closing balances as the audit target. Count `INTEREST MONTHLY INTEREST` once as the QBERQ-increasing event and retain the paired `REINVEST MONTHLY INTEREST` row as informational with zero rollforward delta. Exclude `INTEREST ACCRUED INT/LIQ` from QBERQ unit rollforward; it appears during liquidation/accrual handling and counting it causes the closing QBERQ balance to overstate.
- JP Morgan cash deposits/withdrawals may show negative amounts in parentheses, especially balance transfers out during account closure. Cash regexes must accept parenthesized amounts for withdrawals.
- Deduplicate repeated account-packet artifacts. Some JP Morgan PDFs repeat account sections, so normalize and dedupe securities events by account, statement date, trade date, type, ticker/security, quantity, and amount.
- For JP Morgan duplicate transaction pages, dedupe on economic fields such as date, type, symbol/security, quantity, price, and amount rather than the full description, because repeated packet pages can contain different page/footer text for the same transaction.
- Final QC should inspect the generated workbooks, not only the script log. At minimum, count warning rows, cash tie-out rows, balance validation formulas, `Share Rollforward Audit` `OK`/`REVIEW` statuses, and `Source Share Events` rows.
- Skill review flag: repeated Marshall Fidelity corrections showed the extraction can drift when parser shortcuts optimize for balance tie-out instead of source-visible transaction completeness. Before reusing or extending a Fidelity/JPM/Schwab parser, re-check whether cash/source rows, sweep/core rows, and holdings/share-event rows are all being emitted at transaction level rather than netted or inferred.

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
| Holdings Control Audit | Statement Date, Account Number, Statement Ending Value, Parsed Holdings Ending Value, Difference, Parsed Holding Rows, Control Status |
| Holdings Snapshot | Statement Date, Account Number, Asset Class, Security Name, Symbol, Quantity, Price Per Unit, Beginning Market Value, Ending Market Value, Cost Basis, Unrealized Gain/Loss |
| Securities Transactions | Statement Date, Account Number, Trade Date, Settlement Date, Type, Security Name, CUSIP, Symbol, Quantity, Price, Cost Basis, Amount, Gain/Loss, Source Section, Source Line, Comments, Filename |
| Corporate Actions | Same transaction fields, filtered to exchange delivered in/out and similar corporate-action rows |
| Source Share Events | Same transaction fields, filtered to source-visible share-count events such as reinvestments, transfers, stock splits, and corporate actions |
| Shares Tracking | Security, Date, Statement Period, Activity Type, Units, Price, Amount, Cumulative Units, Expected Final Units, Final Difference, Audit Status, Source Line |
| Share Rollforward Audit | Ticker, Security, Last Holding Date, Last Holding Qty, Last Statement Date, Final Rollforward Qty, Expected Final Qty, Difference, Audit Status |
| Names\|Tkrs | Security name/ticker authority table when matching transaction descriptions to tickers |
| Warnings | Filename, Account, Category, Message |

Before designing the holdings workbook, read `references/holdings-output-benchmark.md`. The Erusta MS x7870 event rebuild is the current ideal output: it preserved statement source lines for AMLP exchange delivered out/in, reinvestments, transfers, and stock splits, and it tied every share rollforward.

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
           -> parse_source_share_events()
                                      # Corporate actions, stock splits,
                                      # reinvestments, transfer in/out rows,
                                      # source-visible unit changes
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

#### 4d-2. Holdings Output Audit — Source Events + Share Rollforward

The holdings workbook must aim for the event-level benchmark in `references/holdings-output-benchmark.md`.

1. Build `Holdings Control Audit` by statement period: parsed holdings ending market value must tie to statement ending value.
2. Build `Source Share Events` from source-visible unit-changing rows that may sit outside normal buy/sell sections:
   - `Exchange Delivered Out` / `Exchange Received In`
   - stock splits and reverse splits
   - dividend and capital-gain reinvestments
   - transfers into/out of account
   - provider-specific other activity that changes units
3. Preserve each event's raw `Source Line` and `Filename`.
4. Merge source share events into `Securities Transactions` so the transaction ledger is complete.
5. Build `Shares Tracking`: opening position, all share-changing activity, cumulative units, final position, expected final units, difference, and status.
6. Build `Share Rollforward Audit`: one row per security. A security is `OK` only if final rollforward units equal expected final units.
7. Use inferred split/adjustment logic only as a fallback when no source event row exists. If used, label it as inferred and leave a follow-up note.

Expected final units rule:
- If the security is held on the last statement date, expected final units equal the final statement quantity.
- If the security disappeared before the last statement date, expected final units equal zero.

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
6. **Holdings control check**: Verify every statement period's parsed holdings total ties to the statement ending value.
7. **Share rollforward check**: Verify `Share Rollforward Audit` is `OK` for every security, or list every exception with likely cause and source-document follow-up.
8. **Source-event spot-check**: Compare 3-4 statements (early, mid, recent) against the PDF source manually, including at least one period with reinvestments or corporate actions if present.
9. **Report summary**: Total statements parsed, account-months, holdings count, transaction counts, source share event counts, warnings.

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
- **Source-visible corporate actions beat inference**: If the statement includes rows such as `Exchange Delivered Out`, `Exchange Received In`, `Stock Split`, `Transfer into Account`, or `Transfer out of Account`, parse them as source share events and include them in `Securities Transactions`. Do not hide these as inferred adjustments.
- **Shares Tracking is the holdings audit target**: The parser should produce a readable per-security unit rollforward. Final positions before the last statement date should end at zero; positions still held on the last statement date should match the final statement quantity.
- **Exact security identifier matching matters**: Related funds/ETFs can share long name prefixes. Avoid broad prefix matching when it can collide across share classes or related ETFs; maintain a `Names|Tkrs` authority table and use exact name rules where needed.
- **CD rate patterns interfere with dollar parsing**: Lines like `5.30000% 12/20/2023` can match dollar amount regexes as `$5.30`. Strip CD rate patterns (`r"\d+\.\d{3,}%\s*\d{2}/\d{2}/\d{4}"` and `r"\d+\.\d{3,}%"`) before extracting dollar amounts from dividend/interest lines.
- **Production/Bates stamps can masquerade as amounts**: Produced statement text may contain stamps like `2026.02.10.Erusta.ME.[2nd Supp. RRFP]000639`. Strip these before amount extraction in cash and activity parsers; otherwise `2026.02` can be misread as a transaction amount and cause running cash audit drift.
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
- **The house format is now cash audit plus event-level holdings audit**: For brokerage accounts, IRAs, 529s, and similar accounts, default to separate cash and holdings workbooks plus the linked cash ledger when tracing is involved. Cash should follow the `x6798/x2796` audit layout; holdings should follow the Erusta MS x7870 event-level benchmark with `Source Share Events`, `Shares Tracking`, and `Share Rollforward Audit`.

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
- **`references/holdings-output-benchmark.md`** — event-level holdings workbook benchmark validated on Erusta MS x7870. Read this before building or repairing any holdings extraction.
### Related Skills
- **`/build-financial-tracing`** — Build the forensic tracing workbook from the extracted data (the standard next step after extraction). Contains a complete working template at `references/build_tracing_template.py` and documentation of the SP/CP formula-based tracing pattern validated across Pels and Lamb cases.
