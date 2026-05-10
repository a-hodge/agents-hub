---
provider: "Wells Fargo"
aliases: ["Wells Fargo", "Wells", "WFC"]
account_patterns: []
filename_patterns: []
status: "placeholder"
cases_used: []
---

# Wells Fargo

### Statement Period
- Format: `"Statement Period : Month DD, YYYY - Month DD, YYYY"`
- Note the spaces around the colon and dash.

### Transaction Block
- Section header: `"Transaction history"` or `"TRANSACTION HISTORY"`
- Ends at next major section or page break.

### Transaction Line Format
- Date: `MM/DD` (year inferred)
- Amounts: Positive number with no sign; debit/credit determined by column position or description prefix.

### Wells Fargo Quirks
- **Continuation lines**: Long descriptions wrap to the next line with no date prefix. Append to previous transaction.
- **Check number in description**: Format `"Check #1234"` within the description column.
