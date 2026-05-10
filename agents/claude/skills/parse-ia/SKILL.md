---
name: parse-ia
description: This skill should be used when the user asks to "parse I&A", "parse inventory and appraisement", "extract I&A data", "pull assets from I&A", "extract assets from inventory", "build I&A comparison", "parse the inventories", "compare I&As", or has I&A PDF documents from a divorce/family law case that need to be extracted into a structured Excel spreadsheet.
argument-hint: [path-to-ia-pdfs-or-case-folder]
---

# Parse Inventory & Appraisement (I&A) Documents

Extract assets, liabilities, and separate estate items from one or more I&A PDF documents and organize them into a structured Excel spreadsheet with side-by-side party comparison.

## Background

An Inventory & Appraisement (I&A) is a sworn document filed in Texas family law cases listing all community and separate property. Each party files their own I&A, and the two often disagree on values, account existence, or categorization. This skill parses those PDFs and produces a consolidated comparison workbook.

## Workflow

### Phase 1: Discovery

1. Scan the target directory (`$ARGUMENTS` or current working directory) for I&A PDF documents.
2. Since filenames do NOT reliably contain "Inventory" or "Appraisement", read the first 2 pages of each PDF in the directory using `pdfplumber` to identify I&A documents by their content structure:
   - Look for phrases like: "inventory and appraisement", "community estate", "separate estate", "submits this inventory", "assets and liabilities"
   - Look for the standard category structure: numbered sections with headers like "Real Property", "Cash and Accounts", "Brokerage", "Retirement Benefits", "Motor Vehicles", etc.
3. For each identified I&A, determine:
   - **Filing party**: Who submitted it (Petitioner/Respondent, Husband/Wife). Look for "Petitioner, submits this inventory" or "Respondent, submits this inventory" and cross-reference the party names from the case caption.
   - **Date executed**: Look for the execution date in the declaration/signature section.
   - **Case number and parties**: Extract from the case caption at the top.
4. Present findings to the user:
   - List each I&A found with: filename, filing party, execution date
   - If only 1 I&A is found, note that the other party's column will be blank
   - If 0 I&As are found, ask the user to specify the files directly
5. Ask the user to confirm before proceeding.

### Phase 2: Structure Detection

For each I&A document, detect the category structure by parsing the full text:

1. **Identify numbered category headers** — These are bold/standalone lines that follow patterns like:
   - `1. Real Property`
   - `2. Cash and Accounts with Financial Institutions`
   - `3. Brokerage/Mutual Fund Accounts`
   - `9.A. Defined Contribution Plans`
   - `27.A. Credit Cards and Charge Accounts`
   
   Different attorneys use different numbering and naming conventions. Do NOT hardcode category numbers. Instead, detect them dynamically by looking for lines that match: `^\d+\.?\s+[A-Z]` (number followed by a capitalized header).

2. **Identify sub-items** within each category — These follow patterns like:
   - `1.1`, `3.2`, `9.A.1`, `22.3`
   - Each sub-item typically has field-value pairs (e.g., "Name of financial institution: Bank of America")

3. **Map categories to standard groups** for consistent output organization regardless of attorney numbering:
   - **Real Property**: any section about real estate, homes, land
   - **Cash & Bank Accounts**: checking, savings, money orders, cash on hand, Venmo, PayPal
   - **Brokerage/Mutual Funds**: investment accounts, stocks, bonds, securities
   - **Bonuses**: employment bonuses
   - **Business Interests**: closely held businesses, partnerships, LLCs
   - **Retirement Benefits**: 401k, IRA, SEP, pension, defined benefit/contribution plans
   - **Insurance & Annuities**: life insurance, annuities (capture cash surrender value)
   - **Motor Vehicles**: cars, boats, airplanes, cycles, RVs
   - **Household Furniture/Furnishings**: furniture, fixtures
   - **Electronics & Computers**: computers, electronics
   - **Antiques/Artwork/Collections**: art, collectibles, coins, stamps
   - **Sporting Goods/Firearms**: guns, sports equipment
   - **Jewelry & Personal Items**: jewelry, designer goods, personal property
   - **Livestock/Pets**: animals
   - **Club Memberships**: country clubs, social clubs
   - **Travel Awards/Rewards**: airline miles, hotel points, credit card rewards
   - **Miscellaneous Assets**: anything not fitting above categories
   - **Reconstitution/Reimbursement Claims**: waste claims, fraud on community
   - **Separate Assets**: each party's separate property
   - **Separate Liabilities**: each party's separate estate debts
   - **Credit Cards/Charge Accounts**: credit card debts
   - **Tax Liabilities**: federal, state, local tax debts
   - **Attorney's Fees**: legal fees in the case
   - **Other Liabilities**: loans, medical debts, margin accounts, personal loans

4. **Extract field-value pairs** for each sub-item. Common fields include:
   - Financial accounts: institution name, account name, account number, type, balance, account holder
   - Real property: address, FMV, mortgage company, mortgage balance, equity
   - Vehicles: year, make, model, title holder, possession, VIN, FMV, loan balance, equity
   - Retirement: plan name, administrator, employee, account number, balance, beneficiary
   - Insurance: company, policy number, insured, type, face amount, cash surrender value, premium

5. **Handle value ambiguity**:
   - Dollar amounts → capture as numeric values
   - "Unknown", "Unknown to Respondent/Petitioner" → capture in Notes column
   - "To be determined", "TBD" → capture in Notes column
   - "None", "None known" → capture in Notes column
   - Ranges (e.g., "$1,610,000 - $2,030,000") → capture full range in Notes, use midpoint or leave blank for value
   - Negative values in parentheses like "($1,167.10)" → capture as negative number

### Phase 3: Environment Setup

**IMPORTANT: Always use the shared venv at `C:\Users\AdamHodge\_ai_sandbox_\extraction\parser\.venv`.**

1. Run all Python scripts using: `C:\Users\AdamHodge\_ai_sandbox_\extraction\parser\.venv\Scripts\python.exe`
2. Required packages: `pdfplumber`, `openpyxl` (both should already be installed in this venv)
3. If a package is missing, install via: `C:\Users\AdamHodge\_ai_sandbox_\extraction\parser\.venv\Scripts\pip.exe install <package>`
4. Write Python scripts to: `C:\Users\AdamHodge\_ai_sandbox_\`
5. Always set `PYTHONIOENCODING=utf-8` when running scripts.

### Phase 4: Excel Generation

Generate an Excel workbook with `openpyxl` containing 3 sheets:

#### Sheet 1: Community Assets

| Column | Description |
|---|---|
| Cat # | Original category number from source I&A |
| Sub-Item | Sub-item number (e.g., 3.1, 3.2) |
| Description | Asset description (e.g., "Bank of America - Joint Checking") |
| Account / Details | Account number, type, holder, address, or other identifying details |
| Husband Value | Dollar value per Husband's I&A (or per Wife's I&A if only one exists) |
| Wife Value | Dollar value per Wife's I&A (or per Husband's I&A if only one exists) |
| Notes | Discrepancies, "Unknown" values, valuation dates, sources, other context |

**Formatting:**
- Header row: blue fill (#4472C4), white bold font
- Category rows: light blue fill (#D6E4F0), bold font, merged across all columns
- Data rows: normal font, thin borders, wrap text, currency format for value columns
- Column widths: Cat# (8), Sub-Item (8), Description (35), Account/Details (30), Husband Value (18), Wife Value (18), Notes (35)

**Organization:**
- Group assets by the standard categories listed above (not by raw numbering from source)
- Within each category, list sub-items in order
- When both I&As list the same account, put values side-by-side and note discrepancies
- When only one I&A lists an account, put the value in the appropriate column and note "Per [Party]'s I&A only; not listed in [Other Party]'s I&A"

#### Sheet 2: Separate Estates

| Column | Description |
|---|---|
| Cat # | Original category number |
| Party | Which party claims it as separate |
| Description | Asset or liability description |
| Details | How acquired, date acquired, specifics |
| Value | Claimed value |
| Notes | Context, disputes, sources |

Include both separate assets AND separate liabilities for each party.

#### Sheet 3: Liabilities

| Column | Description |
|---|---|
| Cat # | Original category number |
| Sub-Item | Sub-item number |
| Creditor | Name of creditor |
| Account / Details | Account number, card type, etc. |
| Cardholder / Liable Party | Who is responsible |
| Husband Balance | Balance per Husband's I&A |
| Wife Balance | Balance per Wife's I&A |
| Notes | Discrepancies, dates, context |

Include: credit cards, tax liabilities, attorney's fees, other debts, and a mortgage cross-reference row from real property.

### Phase 5: Output

1. **Ask the user** where to save the output:
   - Default suggestion: `[case-directory]/Analysis/[CaseName] - I&A Asset Comparison.xlsx`
   - Allow custom path if preferred
2. Save the workbook and report:
   - Number of I&As parsed
   - Total asset categories found
   - Total sub-items extracted
   - Notable discrepancies between the I&As (if multiple)
   - Any items where both parties list "Unknown" values

### Phase 6: Validation

1. **Cross-check totals**: Count items per category and verify nothing was skipped.
2. **Flag discrepancies**: When both I&As list the same asset but with different values, explicitly note the difference in the Notes column.
3. **Flag missing categories**: If one I&A has a category the other doesn't mention at all, note it.
4. **Flag accounts only in one I&A**: These are often disputed or unknown to the other party — important for the attorney to follow up on.

## Key Parsing Considerations

- **Attorney style variation**: Some attorneys use dense paragraph format, others use structured field-value pairs. The parser must handle both.
- **Numbering inconsistency**: One attorney may use "3. Cash and Accounts" while another uses "2. Cash and Accounts with Financial Institutions". Map by content, not number.
- **Sub-numbering formats**: Handle `1.1`, `1.1.`, `1.A.1`, `9.C.2`, etc.
- **Multi-page sections**: A single category (e.g., Credit Cards) may span several pages. Concatenate all text before parsing.
- **Scanned PDFs**: If pdfplumber returns empty text, the PDF may be scanned. Alert the user that OCR may be needed.
- **Value dating**: Different I&As may use different "as of" dates (e.g., one uses 9/30/25, the other 10/30/25). Always capture the date in the Notes column.
- **Community vs. Separate characterization disputes**: One party may list an asset as community while the other claims it's separate. Flag these in the Notes.

## Related Skills

- **`/parse-bank-statements`** — Parse the underlying bank statement PDFs for transaction-level data
- **`/parse-brokerage-statements`** — Parse brokerage/investment statement PDFs
- **`/build-financial-tracing`** — Build forensic tracing workbooks from parsed data
