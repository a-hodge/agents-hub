---
name: build-financial-tracing
description: This skill should be used when the user asks to "build a tracing", "create a tracing workbook", "build the Excel tracing", "trace the account activity", "build Ex 4a", "create the cash tracing", or needs to convert parsed financial data (from bank or brokerage statement extraction) into a forensic accounting tracing workbook. This produces the Excel exhibit, NOT the written narrative report.
argument-hint: [path-to-extracted-data-folder]
---

# Build Financial Tracing Workbook

Convert parsed financial statement data into a forensic accounting tracing workbook (XLSX). This is the standard next step after running `/parse-bank-statements` or `/parse-brokerage-statements`. The tracing workbook is the primary analytical exhibit in property tracing engagements.

## Input Sources

This skill works with two types of parsed data:

### Bank Statement Data (from `/parse-bank-statements`)
- **Input format**: CSV with columns: `statement_ending_dt`, `acct_number`, `transaction_dt`, `transaction_descr`, `transaction_amt`, `balance_check`
- **Beginning/Ending Balance rows** are embedded as transactions with `transaction_descr` = "Beginning Balance" / "Ending Balance"
- **Reconciliation**: Simple — Beginning + sum(transactions) should equal Ending Balance

### Brokerage Statement Data (from `/parse-brokerage-statements`)
- **Input format**: Two XLSX workbooks (`{institution}_cash_activity.xlsx` and `{institution}_holdings_activity.xlsx`)
- **Multiple data domains**: Account summaries, cash transactions, securities transactions, holdings snapshots
- **Reconciliation**: Complex — requires decomposing Change in Investment Value into Market Movement, Income, and securities buy/sell

## Output Structure

**Tracing Workbook** (`{institution}_tracing.xlsx` or `tracing_{account}.xlsx`)

### For Bank Accounts (simpler)

| Sheet | Contents |
|---|---|
| Cash {acct} (per account) | Beginning Balance → individual transactions chronologically → Ending Balance per period. Running cumulative balance. Reconciling adjustment if Beginning + txns != Ending. |

### For Brokerage Accounts (full)

| Sheet | Contents |
|---|---|
| Cash {acct} (per account) | Cash Activity Tracing: Beginning Balance → cash & securities transactions → Market Movement (unrealized G/L) → Reconciling Adj → Ending Balance. Running cumulative per period. Statement Period shows full date range. |
| Units {acct} (per account) | Securities Unit Tracking: per-security unit tracking with cumulative balances, anchored by holdings snapshots, with DRIP/position adjustments. |
| Options | Options transactions and holdings snapshots summary. |

## Workflow

### Phase 1: Identify Input Data

1. Look for parsed data in `$ARGUMENTS` or the working directory's `data_analysis/` subfolder.
2. Determine input type:
   - If CSV files with `statement_ending_dt` column → bank statement data
   - If XLSX files with "Account Summary" and "Cash Transactions" sheets → brokerage data
3. Report what was found: number of accounts, date range, transaction counts.

### Phase 2: Build the Tracing Script

Write `build_tracing.py` in the same directory as the input data.

**IMPORTANT: Always use the shared venv at `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv`.** Run all scripts using: `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv\Scripts\python.exe`

For brokerage data, use the template at `references/build_tracing_template.py` as the starting point. Adapt:
- File paths (`CASH_FILE`, `HOLDINGS_FILE`, `OUTPUT_FILE`)
- Column indices in `load_data()` to match the institution's extraction output
- Account-specific labels and sheet names

For bank data, build a simpler version following the same patterns:
- Load the CSV(s) using Python's csv module or openpyxl
- Group transactions by account and statement period
- Per period: Beginning Balance row → transaction rows → Ending Balance row
- Running cumulative balance column
- Reconciling adjustment row if cumulative != ending balance

### Phase 3: Professional Formatting

Use `openpyxl` with consistent styling:

```python
# Standard color scheme
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(bold=True, size=11, color="FFFFFF")
PERIOD_FILL = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
PERIOD_FONT = Font(bold=True, size=10)
RECON_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")  # green for OK
RECON_FAIL_FILL = PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid")  # red for mismatch
RECON_ITEM_FONT = Font(italic=True, color="C00000")  # red italic for adjustments
CHG_INV_FONT = Font(italic=True, color="808080")  # gray for non-cash items
MONEY_FMT = '#,##0.00'
```

Key formatting rules:
- Period beginning/ending rows get blue fill with bold font
- Individual transactions get thin bottom border
- Reconciling adjustments get red italic font
- Non-cash items (market movement) get gray italic
- Freeze panes at header row
- Set column widths for readability
- Date columns formatted as MM/DD/YYYY
- Dollar columns formatted as #,##0.00

### Phase 4: Reconciliation Logic

#### Bank Accounts
```python
expected = beginning_balance + sum(transaction_amounts)
gap = ending_balance - expected
if abs(gap) >= 0.01:
    # Write "Reconciling Adj" row with gap amount
```

#### Brokerage Accounts
The reconciliation is more complex because the institution's verified identity is:
```
End = Beg + Additions + Subtractions + Change_in_Investment_Value
```

Decompose Change in Investment Value:
```python
# Market Movement = pure unrealized gains/losses (non-cash)
market_movement = change_in_investment_value - total_income - sec_txn_total

# Cash reconciliation (securities cancel out since both sides use parsed amounts)
unitemized_fees = summary_fees - fee_txn_total   # SEC/TAF fees baked into sec amounts
cash_subs = subtractions - unitemized_fees
expected_cash = deposits + contributions + cash_subs + total_income
gap = expected_cash - cash_txn_total  # shown as "Reconciling Adj" if >= $0.01
```

Key rules:
- Use `deposits + contributions` NOT `additions` (additions includes non-cash transfers)
- Dividend reinvestments are securities purchases, NOT cash outflows
- SEC/TAF fees are baked into securities amounts — only subtract unitemized fees from subtractions
- Stock distributions (e.g., stock splits) are NOT cash — skip entries with quantity but no dollar amount
- **Income fallback**: When `total_income` is 0/None in the Account Summary (sparse statements), compute income from parsed dividend/interest/capital gain cash transactions: `income = sum(t['amount'] for t in period_cash_txns if t['type'] in ('Dividend', 'Interest', 'Capital Gain'))`

### Phase 5: Validation

1. Run the tracing script and report reconciling item counts per account.
2. **Zero reconciling items is the goal** — each one represents a parsing gap or formula issue.
3. If reconciling items exist, investigate:
   - Missing activity subsections not being parsed
   - Dividend reinvestments counted as cash flows
   - Non-cash items (securities transfers) inflating expected totals
   - Fee double-counting
   - CD rate patterns interfering with dollar parsing
4. Report summary: accounts traced, periods covered, reconciling items per account.

## Tracing Sheet Structure (Per Period)

Each statement period follows this pattern:

```
[PERIOD HEADER - blue fill, date = period START]
12/01/2019 | 12/01/2019 - 12/31/2019 | Beginning Balance | Statement beginning value | | | $X.XX | $X.XX |

[TRANSACTIONS - thin border, sorted by date, sources before uses on same day]
12/05/2019 | 12/01/2019 - 12/31/2019 | Sell    | APPLE INC COM              | AAPL | -10.000 | $1,523.40  | $X.XX |
12/05/2019 | 12/01/2019 - 12/31/2019 | Buy     | VANGUARD TOTAL STK MKT ETF | VTI  | 5.000   | -$1,500.00 | $X.XX |
12/15/2019 | 12/01/2019 - 12/31/2019 | Deposit | Direct deposit payroll     |      |         | $2,500.00  | $X.XX |

[MARKET MOVEMENT - gray italic, brokerage only]
12/31/2019 | 12/01/2019 - 12/31/2019 | Market Movement | Unrealized gains/losses (non-cash) | | | $1,234.56 | $X.XX |

[RECONCILING ADJ - red italic, only if gap >= $0.01]
12/31/2019 | 12/01/2019 - 12/31/2019 | Reconciling Adj | Expected=X vs recorded=Y | | | $0.15 | $X.XX |

[PERIOD FOOTER - green fill, date = period END]
12/31/2019 | 12/01/2019 - 12/31/2019 | Ending Balance  | Statement ending value | | | $X.XX | $X.XX | Notes
```

**Date column rules:**
- Beginning Balance → period **start** date (e.g., 12/01/2019)
- Transactions → actual settlement date
- Market Movement, Reconciling Adj, Ending Balance → period **end** date (e.g., 12/31/2019)

The running cumulative balance resets each period to the statement's Beginning Value to prevent error propagation across periods.

### Transaction Sort Order: Sources Before Uses

When multiple transactions occur on the same date, **inflows must sort before outflows**. This is the "sources before uses" principle — if someone sells a security and buys another on the same day, the sell (cash in) must appear first so the running balance doesn't show an artificial negative or implied margin borrowing.

```python
# Sort by date, then positive amounts (inflows) before negative amounts (outflows)
period_txns.sort(key=lambda x: (x['date'], 0 if x['amount'] >= 0 else 1))
```

This applies to both bank and brokerage tracings.

## Additional Resources

### Reference Files
- **`references/build_tracing_template.py`** — Complete working template for brokerage tracing (Cash Activity, Securities Unit Tracking, Options Summary). Adapt file paths and column indices per institution.
- **`references/completed-tracings/`** — Repository of completed tracing case files. Each has frontmatter with case metadata, institutions, account types, and status. Load the most similar case for reference:
  - `pels.md` — Fidelity + Vanguard + Milliman, 6 accounts, static values, ACAT transfers
  - `lamb.md` — E*Trade/Morgan Stanley Roth IRA, formula-based SP/CP, trade dates, options
  - `gilmartin.md` — Chase Bank checking + savings, simple bank tracing

### Related Skills
- **`/parse-bank-statements`** — Produces the CSV input for bank account tracing
- **`/parse-brokerage-statements`** — Produces the XLSX input for brokerage account tracing
- **Generate Tracing Report Skill** (`generate-tracing-report-skill.md`) — Generates the written narrative report (.docx) that references these tracing exhibits

## Formula-Based SP/CP Tracing (Brokerage Accounts)

Validated across Pels (Fidelity) and Lamb (E*Trade). Uses live Excel formulas for separate/community property allocation instead of static values, so the user can adjust inputs and see results flow through.

### Three-Phase Workflow

**Phase 1 — Extract** (`extract_{broker}.py`): PDF statements -> structured XLSX
**Phase 2 — Build** (`build_{broker}_tracing.py`): Extracted data -> forensic tracing workbook
**Phase 3 — Format** (`fix_holdings_tab.py` + `format_options_tab.py`): Apply Pels styling, bottom sections, formula rewrites

Each phase is independently re-runnable. The build script uses the Pels template as a starting point (copy template -> clear data -> populate).

### Data Source Pattern (CRITICAL)

**Do NOT use RSDA/cash sweep entries for Buy/Sell.** Cash sweeps are settlement-mechanics aggregates that bundle multiple trades and lose individual trade detail.

Instead:
- **Cash tab Buy/Sell entries**: Pull from **Securities Transactions** sheet in `{broker}_holdings_activity.xlsx`. This has every individual trade with **trade date**, symbol, quantity, price, and amount.
- **Cash tab non-securities entries**: Pull from **Cash Transactions** sheet in `{broker}_cash_activity.xlsx` — dividends, interest, contributions, deposits, withdrawals. Filter out any "Cash Sweep" entries.
- **Holdings tab**: Pull from **Shares Tracking** sheet. Use **trade dates** directly (do NOT map to settlement dates).
- **Sort**: Combine both sources, sort by date.

### Case-Specific Configuration

Each case needs these parameters (everything else is reusable):

```python
OPENING_BALANCE = 79498.74                    # Pre-marriage account value
OPENING_DATE = datetime.date(2019, 3, 31)     # Date of pre-marriage value
DOM = datetime.date(2019, 4, 6)               # Date of Marriage
PERIOD_END = datetime.date(2026, 1, 31)       # Last statement date

SP_OVERRIDES = {                               # Manual overrides for gifts, etc.
    (datetime.date(2021, 9, 8), 6000.0): 1.0, # Gift = 100% separate property
}

FRAGMENTS = {                                  # Name-to-ticker mapping (broker-specific)
    "NATURAL GAS FUND": "UNG",
    "CLEVELAND CLIFFS": "CLF",
    # ... per account's securities
}
```

### SP/CP Formula Set

**Cash Tab** (columns A-O):
| Col | Content | Formula |
|-----|---------|---------|
| A | Date | Trade date (securities) or settlement date (non-securities) |
| C | Description | Activity description |
| E | Amount | User input (blue font) |
| F | Separate | `=E{r}-G{r}` |
| G | Community | `=IF(E{r}>0,E{r}*(1-I{r}),MAX(E{r},M{r-1}*-1))` |
| I | SP% | Buy: `=O{r-1}` (inherit prior). Sell: INDEX/MATCH from Holdings H column. Gift: hardcoded 1.0 |
| K | Cum Total | `=L{r}+M{r}` |
| L | Cum SP | `=L{r-1}+F{r}` |
| M | Cum CP | `=IF(M{r-1}+G{r}<0,0,M{r-1}+G{r})` |
| O | Cum SP% | `=IFERROR(L{r}/K{r},"")` |
| Q | Symbol | Helper: ticker for INDEX/MATCH |
| R | Type | Helper: "Buy", "Sell", "Dividend", etc. |
| S | Sell SP% | `=IF(R{r}="Sell",IFERROR(INDEX(Holdings!$H$10:$H$1000,MATCH(...)),""),"")` |

**Holdings Tab** (columns A-M, per security):
| Col | Content | Formula |
|-----|---------|---------|
| A | Date | Trade date |
| C | Activity | "Opening Position", "Buy", "Sell", "Transfer", etc. |
| E | Total shares | User input (blue font) |
| F | SP shares | `=IF(H{r}<>0,E{r}*H{r},0)` |
| G | CP shares | `=E{r}-F{r}` |
| H | SP% | Opening: 1.0. Buy: `=IF(P{r}="",M{r-1},P{r})`. Sell/Transfer: `=M{r-1}` |
| J | Cum Total | `=K{r}+L{r}` |
| K | Cum SP | `=K{r-1}+F{r}` |
| L | Cum CP | `=L{r-1}+G{r}` |
| M | Cum SP% | `=K{r}/J{r}` |
| O | Symbol | Helper: ticker |
| P | Buy SP% lookup | `=IFERROR(INDEX(Cash!$I$11:$I$1000,MATCH(1,(Cash!$A$..=$A{r})*(Cash!$Q$..=$O{r}),0)),"")` |

**MPV Row** (Market Price / Value — bottom of held securities):
| Col | Formula |
|-----|---------|
| E | `=$C{price_row}` (links to grouped hidden price input) |
| K | `=K{last_txn}*$E{mpv}` (SP shares x price) |
| L | `=L{last_txn}*$E{mpv}` (CP shares x price) |
| J | `=K{mpv}+L{mpv}` |
| M | `=K{mpv}/J{mpv}` |

### Sign Convention for Cash Tab

Securities Transactions amounts vary by brokerage format:
- **Format A** (E*Trade Platinum): Buy amounts are positive (cost), Sell amounts are positive (proceeds)
- **Format B** (Morgan Stanley): Buy amounts are negative (cash outflow), Sell amounts are positive

Normalize to **cash impact**: Buy = negative, Sell = positive. In the build script:
```python
if typ == "Buy" and amt > 0: amt = -amt
elif typ == "Sell" and amt < 0: amt = -amt
```

## Pels Formatting Standard

The Pels template (`tracing_template/Pels Tracing (YYYY.MM.DD).xlsx`) defines the formatting standard for all tracing workbooks. These exact specs were validated through trial and error — do not deviate.

### Title Rows (security name bars)
- **Fill**: `Color(theme=6, tint=0.5999938962981048)` — NOT hardcoded RGB (C6EFCE and BDD7EE are both wrong)
- Fill must span **ALL data columns** (A-M for Holdings, A-H for Options)
- Font: Arial 10pt bold
- Borders: thin left on first col, thin top+bottom on all, thin right on last col

### Data Rows
- Font: Arial 10pt (not bold)
- **Blue font** (FF0000FF) on user-input values (shares, prices, amounts)
- **Green font** (FF00B050) on formula-derived SP% values
- Thin borders top+bottom on all data columns

### Bottom Sections per Security (held securities only)
- Visible blank row (with data-row borders)
- Three **grouped** rows (outline_level=1, hidden=True): blank, price input (date + price in blue font), blank
- **MPV row** (visible, bold, collapsed=True): "Market Price / Value" with formulas
- Two visible blank rows before next section
- **Sold securities**: hidden blank row + two visible blanks (no price/MPV)

### Row Grouping (NOT just hidden)
- Use `outline_level=1` + `hidden=True` on grouped rows
- Set `collapsed=True` on the summary row below (the MPV row)
- Grouped rows need full data-row borders across all columns

### Options Tab
Same green title fill, Arial 10pt, thin borders, blue font on input values. Header row gets medium bottom border.

## Options Tab — Build from Securities Transactions

**Do NOT use the Options Tracking sheet** from the extraction output. It has a flawed contract matching algorithm that misroutes transactions to wrong contracts (229 misrouted in the Lamb case).

**Build the Options tab directly from Securities Transactions:**
1. Parse contract details from Security Name: `"CALL UNG 01/17/25 30.000"` -> ticker=UNG, expiry=01/17/25, strike=$30, type=Call
2. For Format A "bare" entries (`"CALL 10/20/23 7"` — no ticker), resolve ticker from cash transaction descriptions which have `"Sell CALL 10/20/23 7 (UNG)"` format
3. Handle post-reverse-split symbols (`UNG1`, `NUGT1`) — strip trailing digit
4. Group by contract, sort: alphabetically by underlying, then chronologically by expiry
5. Within each contract, sort by date, then Sells before Assignments on same date
6. Sign convention: Sell = positive qty (writing), Buy = negative (closing), Assignment/Expiration = negative (closing)
7. **Exclude** "Opening Position" and "Final Position" rows — these are period-end artifacts
8. Transfer rows (account migration) = effective closure from the departing platform's perspective

**Fix required in extraction:** The original regex in `extract_etrade.py` (`(.+?)(?:\s+ACTED|\s+\d)`) truncated option descriptions at the first digit, losing expiry and strike. Must capture the full pattern: `(CALL|PUT)\s+(.+?)\s+(\d{2}/\d{2}/\d{2,4})\s+([\d.]+)`.

## openpyxl Gotchas

These bugs cost significant debugging time on the Lamb case. Always follow these rules:

1. **`insert_rows()` does NOT update formula references.** Write formulas AFTER inserting rows, using the correct post-insertion row numbers. Process sections top-to-bottom.

2. **`delete_rows()` does NOT shift `row_dimensions`.** Hidden/outline flags persist at wrong row numbers after deletion. Always do a cleanup pass after bulk operations.

3. **Theme fills require `Color(theme=N, tint=X)`.** Do NOT use hardcoded RGB — it won't match the workbook's theme.

4. **Row grouping requires three settings.** Grouped rows: `outline_level=1` + `hidden=True`. Summary row below: `collapsed=True`.

5. **Unicode in print statements fails on Windows** (cp1252). Use ASCII alternatives.
