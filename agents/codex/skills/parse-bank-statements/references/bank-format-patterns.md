# Bank Statement Format Patterns -- Index

Provider-specific parsing patterns are in separate files. Load only the relevant provider to save context.

Each provider file has frontmatter with `provider`, `aliases`, `account_patterns`, `status`, and `cases_used` fields for identification.

## Providers

| File | Provider | Status |
|------|----------|--------|
| [chase.md](chase.md) | Chase Bank | Validated (Pels case) |
| [citi.md](citi.md) | Citibank / Citi Cards | Validated (Clark case) |
| [ndbt.md](ndbt.md) | North Dallas Bank & Trust | Validated (Clark case) |
| [bank-of-america.md](bank-of-america.md) | Bank of America | Placeholder |
| [wells-fargo.md](wells-fargo.md) | Wells Fargo | Placeholder |
| [output-patterns.md](output-patterns.md) | Output patterns (all institutions) | Reference |
| [general-tips.md](general-tips.md) | General tips for unknown institutions | Reference |

## How to Use

1. Identify the bank from the PDF statements (institution name, account number format)
2. Load the matching provider file by checking `aliases` in frontmatter
3. If no match, use `general-tips.md` as a starting point and create a new provider file
4. Always load `output-patterns.md` for sort key, balance check formula, and gap detection patterns
