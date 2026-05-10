---
case: "Lamb v. Lamb"
imomo: "Lamb"
jurisdiction: "470th Judicial District, Collin County, Texas"
dom: "2019-04-06"
report_type: "PRELIMINARY"
status: "in_progress"
institutions: ["E*Trade", "Morgan Stanley"]
account_types: ["Roth IRA"]
date_range: "April 2019 - January 2026"
statements_parsed: 82
---

# Lamb v. Lamb — Completed Tracing Reference

## Case Overview
- **Subject party**: Patrick Craig Lamb
- **Other party**: Alyssa Marie Lamb
- **DOM**: April 6, 2019
- **Account**: E*Trade Roth IRA (single account, two numbers due to platform migration)
- **Old account**: 6399-2994 (Apr 2019 - Sep 2023, E*Trade Platinum)
- **New account**: 572-602219-209 (Oct 2023 - Jan 2026, Morgan Stanley)

## Separate Property Claims
- Pre-marriage value as of 3/31/2019: **$79,498.74**
- Gift from Steven Lamb (father): 2021 contribution of **$6,000**
- Supported by Affidavit of Fact (Steven A. Lamb, notarized 3/4/2026)

## Workbook Structure (7 sheets)
- Summary - Totals
- ETrade Roth IRA - Cash (959 rows, trade dates, no cash sweeps)
- ETrade Roth IRA - Holdings (29 securities, ~450 rows before formatting)
- ETrade Roth IRA - Options (267 contracts, 1535 rows)
- Blank Cash, Blank Holdings, Blank Cash (Old)

## Pipeline
- **Extract**: `extract_etrade.py` (119 KB) — dual-format parser (Format A: CID-encoded E*Trade, Format B: Morgan Stanley)
- **Build**: `build_etrade_tracing.py` (26 KB) — formula-based SP/CP allocation
- **Format**: `fix_holdings_tab.py` + `format_options_tab.py` — Pels styling, grouped bottom sections
- **Intermediate files**: `etrade_cash_activity.xlsx`, `etrade_holdings_activity.xlsx`

## Key Decisions

### Trade Dates (not Settlement Dates)
The single most important decision. Settlement dates caused 163 individual trades to be hidden inside "Cash Sweep" aggregates. Switching to trade dates:
- Cash tab: Buy/Sell pulled from **Securities Transactions** (has trade dates) instead of RSDA/Cash Transactions
- Holdings tab: Uses trade dates directly from Shares Tracking (removed settlement date mapping)
- Non-securities entries (dividends, interest): kept at settlement/statement date

### Formula-Based SP/CP (not Static Values)
Unlike Pels (static values), Lamb uses live Excel formulas:
- Cash: `G = IF(E>0, E*(1-I), MAX(E, M_prev*-1))`
- Holdings: `F = IF(H<>0, E*H, 0)`, cumulative K/L/M chain
- INDEX/MATCH cross-references between Cash and Holdings tabs for SP% lookup
- SP_OVERRIDES for gifts: `{(date, amount): 1.0}`

### Sign Normalization
Format A (E*Trade) Buy amounts are positive (cost); Format B (Morgan Stanley) Buy amounts are negative (cash outflow). Build script normalizes: `if typ == "Buy" and amt > 0: amt = -amt`

## Key Challenges

### Platform Migration (Oct 2023)
Account number changed from 6399-2994 to 572-602219-209. PDF format completely different (CID-encoded vs standard text). Both mapped to same underlying Roth IRA.

### RSDA Cash Sweep Aggregation
E*Trade's RSDA section bundles multiple trades into settlement-date aggregates. The enrichment algorithm failed on 163 trades, labeling them "Cash Sweep" and losing individual detail. **Resolution**: Bypass RSDA entirely for Buy/Sell — pull from Securities Transactions instead.

### Corporate Actions
- **UNG 1:4 reverse split** (Jan 2024): 19,463 shares "disappeared". Detected from holdings ratio gap.
- **WBD spinoff from AT&T**: 48 WBD shares distributed for 200 T shares
- **Name changes**: SFL Corp (was Ship Finance), TotalEnergies (was Total SE)
- **Detection method**: Compare cumulative units vs holdings snapshot; clean integer ratios indicate splits

### Options Contract Tracking (Major Issue Resolved)
The extraction script's Options Tracking sheet had a flawed contract matching algorithm. "Bare" option descriptions (just "CALL UNG" without strike/expiry) were matched to wrong contracts using future holdings dates and arbitrary dict order. **229 transactions were misrouted.**

**Resolution**: Build the Options tab directly from Securities Transactions (bypassing Options Tracking). Securities Transactions has full contract details in the Security Name field. Also fixed the extraction regex (`extract_etrade.py` line ~1883) that was truncating contract details at the first digit — changed from `(.+?)(?:\s+ACTED|\s+\d)` to capturing the full `TICKER EXPIRY STRIKE` pattern.

**Additional learnings:**
- Format A "bare" entries (no ticker) need ticker resolved from cash transaction descriptions
- Post-reverse-split symbols (UNG1, NUGT1) need trailing digit stripped
- Transfer rows (account migration) are effective closures — position goes to 0 on the departing platform
- "Opening Position" and "Final Position" rows are period-end artifacts — exclude from Options tab
- Sort: alphabetically by underlying, chronologically by expiry within each underlying

### openpyxl Formula Issues
- `insert_rows()` doesn't update formula references — must write formulas after insertion
- `delete_rows()` doesn't shift row_dimensions — cleanup pass required
- Theme fills require `Color(theme=N, tint=X)`, not hardcoded RGB
- Row grouping: outline_level + hidden + collapsed (three separate settings)

## Account Characteristics
Active options trader — primarily sells covered calls on UNG (US Natural Gas Fund). High transaction volume (760 securities transactions, 959 cash entries). 29 distinct securities held across the marriage period.

## Securities Traded
AMD, ARCB, T, CEI, CCL, FUN, CLF, DRI, DM, NUGT, SOXS, ENB, F, HL, KEY, LVS, USA, LTC, MPLX, NVDA, SFL, STNE, TTE, UNG, USO, VLO, WBD, WDC, AUY

## Lessons for Future Cases
1. **Always use trade dates** — settlement dates lose detail through cash sweep bundling
2. **Securities Transactions is authoritative** for Buy/Sell cash entries
3. **Formula-based approach** is better than static values — user can adjust and see results flow
4. **Three-phase pipeline** (Extract -> Build -> Format) is the correct architecture
5. **Bottom sections** must use row grouping (outline_level), not just hidden rows
6. **Theme fills** must use Color(theme=N, tint=X), never hardcoded RGB
