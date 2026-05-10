---
provider: "General"
aliases: []
status: "reference"
---

# General Tips for Unknown Institutions

When encountering a new brokerage format:

1. **Start with page 1** -- identify the institution, account number format, and statement period
2. **Map the sections** -- use pdfplumber to extract text and identify recurring section headers
3. **Find the holdings table** -- look for multi-column layouts with quantities, prices, and market values
4. **Find the activity/transaction section** -- look for date-anchored entries (MM/DD or MM/DD/YY)
5. **Identify the cash summary** -- beginning/ending values, deposits, withdrawals
6. **Build a format detection function** -- check page 1 for institution-specific markers
7. **Create a new provider file** -- copy the frontmatter schema from an existing provider and fill in
