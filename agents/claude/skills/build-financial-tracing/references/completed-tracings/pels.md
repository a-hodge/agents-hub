---
case: "Pels v. Pels"
imomo: "Pels"
jurisdiction: "303rd Judicial District, Dallas County, Texas"
dom: "2019-11-16"
report_type: "PRELIMINARY"
status: "delivered"
institutions: ["Fidelity Investments", "Vanguard", "Milliman"]
account_types: ["Individual Brokerage", "Roth IRA", "Traditional IRA", "401(k)"]
date_range: "September 2019 - December 2025"
statements_parsed: 68
---

# Pels v. Pels — Completed Tracing Reference

## Case Overview
- **Subject party**: Jared Henry Pels
- **Other party**: Amanda Pels
- **DOM**: November 16, 2019
- **Report date**: March 2026
- **Signing partner**: Brian V. Caldwell, CPA/ABV, CFE
- **Attorney**: Chris A. Meuse, Esq. (KoonsFuller Family Law)

## Accounts Traced

| Account | Institution | Type | Sheets |
|---------|------------|------|--------|
| x5077 | Fidelity | Individual Brokerage (TOD) | Cash + Holdings |
| x9208 | Fidelity | Roth IRA | Cash + Holdings |
| x7800 | Fidelity | Traditional IRA | Cash only |
| x4140 | Vanguard -> Fidelity | Brokerage (ACAT transfer) | Holdings only |
| x2066 | Vanguard -> Fidelity | Roth IRA (ACAT transfer) | Holdings only |
| Milliman | Milliman | Supplemental Retirement Plan | Cash + Holdings |

## Workbook Structure (13 sheets)
- Summary - Totals
- Vanguard x2066, Vanguard x2066 - Holdings
- Vanguard x4140 - Holdings
- Fidelity x5077 - Cash, Fidelity x5077 - Holdings
- Fidelity x9208 - Cash, Fidelity x9208 - Holdings
- Fidelity x7800 - Cash
- Milliman 401(k), Milliman 401(k) - Holdings
- Blank Cash, Blank Holdings (templates)

## Pipeline
- **Extract**: `extract_fidelity.py` (61 KB) — Fidelity PDF parser with Format A/B detection
- **Build**: `build_tracing.py` (38 KB) — period-by-period reconciliation with market movement decomposition
- **Intermediate files**: `fidelity_cash_activity.xlsx`, `fidelity_holdings_activity.xlsx`
- **Template**: `Pels Tracing (2026.03.10).xlsx` — became the standard template for all subsequent cases

## Key Decisions
- **Static values** (not formulas): Pels tracing wrote computed SP/CP values, not Excel formulas. Lamb case later moved to formula-based approach.
- **Period-by-period reconciliation**: Each statement period has Beginning Balance -> transactions -> Market Movement -> Reconciling Adj -> Ending Balance. Running cumulative resets each period.
- **ACAT transfers**: Vanguard accounts transferred to Fidelity via ACAT (Jan 2022). Holdings tracked through transfer maintaining SP%.
- **Market Movement**: Calculated as `Change in Investment Value - Income - sec_txn_total` (pure unrealized G/L, non-cash).
- **Sources before uses**: Same-day transactions sorted inflows before outflows.

## Key Challenges
- **Account migration (Vanguard -> Fidelity)**: Required handling ACAT transfer mechanics — sold at Vanguard, SP maintained, cash split, repurchased at Fidelity
- **Multiple account types**: 6 accounts across 3 institutions required normalized structure
- **Quarterly/bimonthly statements**: Some periods covered 2 months — not gaps, just longer periods
- **Format evolution**: Fidelity changed PDF structure in Dec 2021 (Format A -> Format B)
- **Dividend reinvestments**: Must route to securities transactions, not cash — they're share purchases funded by dividends

## Formatting Standard (became the template)
- Theme-based green title fill: `Color(theme=6, tint=0.6)`
- Arial 10pt throughout
- Blue font (FF0000FF) for user-input values
- Green font (FF00B050) for formula-derived values
- Bottom sections per security: grouped rows with price input + MPV row
- This formatting was later applied to Lamb and is now the standard

## Lessons Applied to Later Cases
1. The Pels template became the starting point for all subsequent tracings
2. Period-by-period reconciliation formula was reused in Lamb
3. Holdings unit tracking pattern (per-security with cumulative) carried forward
4. Options tracking approach (informational, no SP/CP) established here
