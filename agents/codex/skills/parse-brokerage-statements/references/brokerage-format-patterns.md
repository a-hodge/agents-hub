# Brokerage Statement Format Patterns - Index

Provider-specific parsing patterns are in separate files. Load only the relevant provider to save context.

Each provider file has frontmatter with `provider`, `aliases`, `account_patterns`, `filename_patterns`, `status`, and `cases_used` fields for identification.

## Providers

| File | Provider | Status |
|------|----------|--------|
| [fidelity.md](fidelity.md) | Fidelity Investments | Validated (Pels case) |
| [etrade.md](etrade.md) | E*Trade / Morgan Stanley | Validated (Lamb case) |
| [edward-jones.md](edward-jones.md) | Edward Jones | Validated (Gossell case) |
| [schwab.md](schwab.md) | Charles Schwab | Placeholder |
| [vanguard.md](vanguard.md) | Vanguard | Placeholder |
| [general-tips.md](general-tips.md) | General tips for unknown institutions | Reference |

## How to Use

1. Identify the brokerage from the PDF statements (institution name, account number format, filename pattern)
2. Load the matching provider file by checking `aliases` and `account_patterns` in frontmatter
3. If no match, use `general-tips.md` as a starting point and create a new provider file
4. For Edward Jones, start from `edward_jones_template.py` and then adapt only account-specific constants and any truly new activity/holdings variants
