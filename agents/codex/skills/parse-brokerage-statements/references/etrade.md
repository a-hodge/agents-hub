---
provider: "E*Trade / Morgan Stanley"
aliases: ["E*Trade", "ETrade", "E-Trade", "Morgan Stanley", "ETFC"]
account_patterns: ["\\d{4}-\\d{4}", "\\d{3}-\\d{6}-\\d{3}"]
filename_patterns: ["ClientStatements_NNNN_MMDDYY.pdf"]
status: "validated"
cases_used: ["Lamb v. Lamb (2026)"]
---

# E*Trade / Morgan Stanley

Validated on Lamb case (82 statements, Apr 2019 - Jan 2026). Account migrated from E*Trade Platinum to Morgan Stanley in Oct 2023.

### Statement Period / Filename Convention
- Filenames: `ClientStatements_2219_MMDDYY.pdf` (statement end date in filename)
- Extract date from filename: `r"ClientStatements_\d+_(\d{6})\.pdf"` -> MMDDYY

### Format Detection
- **Format A** (E*Trade Platinum, Apr 2019 - Sep 2023): Contains `"Customer Update:"` or CID-encoded characters `(cid:XX)`. Account number `6399-2994`.
- **Format B** (Morgan Stanley, Oct 2023 - Jan 2026): Contains `"CLIENT STATEMENT"` header. Account number `572-602219-209`.

Both formats represent the same underlying account -- map old/new numbers together.

### CID Character Decoding (Format A only)
E*Trade Platinum uses CID-encoded characters: `(cid:XX)` where XX is a decimal character code. Decode with: `chr(XX)`.
```python
def decode_cid(text):
    return re.sub(r'\(cid:(\d+)\)', lambda m: chr(int(m.group(1))), text)
```

### Section Structure (Format A)
```python
SECTIONS = [
    "ACCOUNT HOLDINGS",                    # Holdings snapshot
    "SECURITIES PURCHASED OR SOLD",        # Securities transactions (trade + settle dates)
    "DIVIDENDS & INTEREST ACTIVITY",       # Dividends, interest income
    "CONTRIBUTIONS & DISTRIBUTIONS",       # Roth contributions, withdrawals
    "WITHDRAWALS & DEPOSITS",              # Account transfers (rare, migration-related)
    "OTHER ACTIVITY",                      # Expirations, assignments, corporate actions
    "RETIREMENT SWEEP DEPOSIT ACCOUNT PROGRAM (RSDA) ACTIVITY",  # Cash sweep account
]
```

### RSDA Section (Format A) -- CRITICAL GOTCHA
The RSDA (Retirement Sweep Deposit Account) is the authoritative cash record but **aggregates trades by settlement date**. Each row shows:
- Date (settlement date, NOT trade date)
- Type: "Deposit" or "Withdrawal"
- Description: Generic ("Purchased Securities", "Interest/Dividends")
- Amount: Net cash for that day

**The build script should NOT use RSDA for Buy/Sell cash entries.** Instead, pull individual trades from Securities Transactions (which has trade dates). RSDA entries become "Cash Sweep" labels when enrichment fails, hiding individual trade detail. Use RSDA only for reconciliation verification.

### Securities Purchased or Sold (Format A)
Format: `TRADE_DATE  SETTLE_DATE  DESCRIPTION  SYMBOL  TYPE  QTY  PRICE  AMOUNT`
- Trade dates: MM/DD/YY
- Settlement dates: MM/DD/YY (typically T+2 or T+3)
- Types: Buy, Sell
- Both trade date and settlement date are available -- always use **trade date** as the operative date

### Section Structure (Format B)
```python
SECTIONS = [
    "CASH FLOW ACTIVITY BY DATE",  # All transactions with dates, descriptions, amounts
    "OPTIONS EXPIRATIONS, EXERCISES AND ASSIGNMENTS",  # Option events
    # Holdings embedded in position tables
]
```

Format B has NO separate RSDA section -- each transaction is recorded directly with its date. No aggregation issue.

### Corporate Actions
- **Reverse splits**: May appear as "Other" type in Format A with descriptions like "Reverse Splt -900", "Reverse Splt 180". In Format B, only visible via holdings ratio change + "MANDATORY REORG FEE" transaction.
- **Name changes**: SFL Corporation Ltd (was Ship Finance), TotalEnergies SE (was Total SE)
- **Spinoffs**: WBD from AT&T (48 WBD shares distributed for 200 T shares)
- **Detection**: When cumulative units diverge from holdings snapshot by a clean integer ratio (2:1, 4:1, 5:1, 8:1, 10:1), it's a reverse split. Insert an explicit split adjustment row.

### Options Handling
- Covered calls are the primary options activity
- Expirations: "Assignment" or "Expiration" types in Securities Transactions
- Identified by CALL/PUT in security name or symbol format with strike/expiry (e.g., `UNG 240315C00008000`)
- In Cash tab, distinguish "Option Buy"/"Option Sell" from stock "Buy"/"Sell" using regex: `r"(SELL|BUY)\s+(CALL|PUT)\b"`

### Options Description Parsing (CRITICAL FIX)
The original extraction regex for Format B option descriptions truncated at the first digit:
```python
# BROKEN: stops at "0" in "01/17/25", losing expiry and strike
sym_match = re.search(r"\b(CALL|PUT)\s+(.+?)(?:\s+ACTED|\s+UNSOLICITED|\s+\d)", desc)
```

**Fixed regex** — captures full contract details:
```python
opt_full = re.search(r"\b(CALL|PUT)\s+(.+?)\s+(\d{2}/\d{2}/\d{2,4})\s+([\d.]+)", desc)
```

This captures ticker + expiry + strike from descriptions like `"CALL UNG 01/17/25 30.000"`.

For Format A "bare" entries (`"CALL 10/20/23 7"` — no ticker), resolve ticker from cash transaction descriptions which include the ticker in parentheses: `"Sell CALL 10/20/23 7 (UNG)"`.

Post-reverse-split option symbols (UNG1, NUGT1, USO1) have a trailing "1" — strip it.


### Format B Cash Amount Gotchas (Morgan Stanley)
- **Bates/footer contamination can masquerade as dollar amounts.** Production footer strings such as `2026.02.10...`, `161DDDSM`, Bates ranges, and `TN27` can appear immediately after a legitimate activity line. Filter these lines before joining continuation text, or the parser may extract `2026.02` as the transaction amount.
- **Use the Credits/(Debits) column value, not the last dollar-looking token.** Format B activity descriptions can continue onto the next line with offsetting platform-credit detail. A generic "last amount wins" regex will misstate cash.
- **Net platform fee rows require special handling.** Examples:
  - `NET PLATFORM FEE PLATFORM FEE ($20.94) (0.54) / PLATFORM CREDIT $20.40` has cash impact `-0.54`, not `$20.40`.
  - `NET PLATFORM CREDIT PLATFORM FEE ($25.37) 0.32 / PLATFORM CREDIT $25.69` has cash impact `+0.32`, not `$25.69`.
  - `NET PLATFORM FEE PLATFORM FEE ($30.96) 0.00 / PLATFORM CREDIT $30.96` has cash impact `0.00`, not `$30.96`.
- **After parsing, run an independent cash rollforward in code.** Do not rely only on Excel formulas because `openpyxl` does not calculate them. Validate prior ending cash + parsed transaction total = current ending cash for every statement period.

### Format B Holdings Audit Gotcha (Morgan Stanley)
- **Security-level holdings extraction must tie to statement ending value before use.** The x7870 audit showed no obvious Bates/footer artifacts in holdings rows, but the security-level holdings snapshot materially undercounted statement value across all months. Add a `Holdings Control Audit` sheet comparing statement ending value to parsed holdings ending value and treat any non-tie as incomplete extraction, not as clean position proof.
- **Statement/account summary totals are the control evidence.** If line-level positions are incomplete, preserve statement-level total controls separately and do not let downstream tracing infer that the partial holdings rows represent the full account.
### E*Trade Quirks
- **Account migration (Sep -> Oct 2023)**: Account number changes from `6399-2994` to `572-602219-209`. Expected gap in statement continuity.
- **CID encoding**: Format A uses `(cid:XX)` for special characters -- must decode before parsing.
- **RSDA aggregation**: The single biggest data quality issue. RSDA bundles multiple trades into one settlement-date entry. The build script must bypass RSDA for Buy/Sell.
- **"Other Activity" contains corporate actions**: Reverse splits, expirations, assignments. These affect share counts but may not have cash impact.
- **Format A amounts are always positive**: Buy amount = cost (positive), Sell amount = proceeds (positive). Must negate Buy for cash impact.
- **Format B amounts use cash convention**: Buy = negative, Sell = positive.

