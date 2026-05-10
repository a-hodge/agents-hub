---
name: tracing-intake
description: This skill should be used when the user asks to "generate a tracing report", "start a tracing report", "tracing intake", "set up a tracing case", or invokes /tracing-intake. It scans the case folder, collects case parameters, and saves a tracing_config.json that downstream skills (/tracing-draft, /tracing-review, /tracing-assemble) consume.
argument-hint: [path-to-case-folder]
---

# Tracing Intake — Case Setup & Configuration

Scans a case folder, identifies available documents, suggests folder organization, asks structured intake questions, and saves a `tracing_config.json` config file that drives all downstream tracing report skills.

## Trigger

User says "generate a tracing report for [case]", "start a tracing report", or invokes `/tracing-intake`.

## Input

`$ARGUMENTS` = path to case folder (or use current working directory).

## Workflow

### Step 1: Scan the Case Folder

List all files and subdirectories. Identify what exists:

| Document Type | How to Identify |
|---|---|
| Engagement letter / retainer | PDF in `Administrative/` or root, filename contains "engagement", "retainer", "letter" |
| Tracing spreadsheet | XLSX in `*_Tracing/` or `data_analysis/`, filename contains "tracing" |
| Bank/brokerage statements | PDFs in `Organized Documents/` subfolders |
| Report templates | DOCX in root: `[Blank] - BVC One Page.docx`, `[Blank] - Cover Page.docx` |
| Example reports | DOCX/PDF in `report/example_report/` |
| Evidence/exhibits | PDFs in `report/evidence/` matching `Ex N.` or `Appendix X` patterns |
| Existing drafts | DOCX in `report/` matching `*Report*` or `*Tracing*` |

### Step 2: Suggest Folder Structure

If the case folder isn't already organized, suggest this structure:

```
<case_folder>/
    Administrative/          — retainer, engagement letter
    Organized Documents/     — statements by source institution
    <Case>_Tracing/          — tracing spreadsheet(s)
    report/                  — output reports
        evidence/            — exhibit PDFs
        example_report/      — reference templates (temporary; eventually from shared repo)
        final_assembly/      — final deliverable PDF
```

Do NOT reorganize files without user confirmation.

### Step 3: Pre-fill from Documents

Attempt to auto-detect from found documents:
- **Engagement letter**: Read first page of PDF → extract attorney name, firm, address, case caption, court, case number
- **Tracing spreadsheet**: List sheet names → infer account names and types
- **Existing drafts**: Parse for case details already written

### Step 4: Ask Intake Questions (One Structured Batch)

Present all questions at once. Pre-fill any answers you found from documents. Mark pre-filled answers with "[auto-detected]" so the user can confirm or override.

```
=== TRACING REPORT INTAKE ===

1. Attorney name:           [auto-detected or blank]
2. Firm:                    [auto-detected or blank]
3. Firm address:            [auto-detected or blank]
4. Full case caption:       "The Matter of the Marriage of [Party1] and [Party2]"
5. Court:                   [Nth] Judicial District, [County], Texas
6. Case number:             [auto-detected or blank]
7. Report type:             PRELIMINARY or Final?
8. Signing partner:         Brian Trampe / Larry Settles?
9. Date of Marriage:        [MM/DD/YYYY]
10. Report date:            [today's date or specify]
11. Hourly rate:            $350 (default)

ACCOUNTS TO TRACE:
For each account, provide:
  - Account name & last 4 digits
  - Account type (brokerage, IRA, Roth IRA, 401k, bank, retirement plan)
  - Claimed character (separate property)
  - Which exhibits will cover it

12. Summary placement:      Up front (recommended) or end of report?
13. Beginning balance statements available?  → suggest as appendix references
14. Any special assumptions or narrative points?
```

### Step 5: Flag Missing Documents

Report anything that's missing:
- "No engagement letter found — need attorney/case info manually"
- "No tracing spreadsheet found — cannot auto-extract account data"
- "No example reports for style reference — will use built-in conventions"
- "No `[Blank] - BVC One Page.docx` template — required for report generation"
- "No `[Blank] - Cover Page.docx` template — required for cover page"

### Step 6: Locate Style References

Check for reference reports in this order:
1. **Shared repository** (future): `C:\Users\AdamHodge\OneDrive\_work-portal_\_trampe_settles_\Templates\completed_reports\` (or similar — check if exists)
2. **Local case folder**: `report/example_report/`
3. **Other case folders**: Scan sibling case folders for completed reports if neither above exists

Store found paths in `style_references` array in config.

### Step 7: Save Config

Write `tracing_config.json` to the case folder root.

## Config Schema (`tracing_config.json`)

```json
{
  "schema_version": "1.0",
  "case_name": "Pels, Jared",
  "case_folder": "C:\\Users\\AdamHodge\\OneDrive\\_work-portal_\\_trampe_settles_\\Cases\\Pels, Jared",
  "imomo": "Jared Henry Pels and Amanda Pels",
  "attorney": {
    "name": "Mr. Chris A. Meuse, Esq.",
    "salutation": "Dear Mr. Meuse:",
    "firm": "KoonsFuller Family Law",
    "address": ["1717 McKinney Ave., Suite 1500", "Dallas, Texas 75202"]
  },
  "court": {
    "full_text": "In the District Court, 303rd Judicial District, Dallas County, Texas No. DF-25-14552",
    "district": "303rd Judicial District",
    "county": "Dallas County",
    "state": "Texas",
    "case_number": "DF-25-14552"
  },
  "report_type": "PRELIMINARY",
  "report_type_qualifier": "prepared for mediation purposes only",
  "signing_partner": "Brian Trampe",
  "signing_credentials": "CPA, ABV, CFF",
  "dom": "11/16/2019",
  "report_date": "March 10, 2026",
  "hourly_rate": 350,
  "summary_placement": "up_front",
  "subject_party": {
    "full_name": "Jared Henry Pels",
    "short_name": "Jared Pels",
    "reference": "Mr. Pels",
    "possessive_pronoun": "his"
  },
  "other_party": {
    "full_name": "Amanda Pels",
    "short_name": "Amanda Pels"
  },
  "accounts": [
    {
      "name": "Fidelity Brokerage Account x5077",
      "short_name": "Fidelity x5077",
      "type": "brokerage",
      "institution": "Fidelity",
      "last4": "5077",
      "section_heading": "Fidelity Brokerage Account x5077 (Cash and Securities)",
      "tracing_type": ["cash", "securities"],
      "exhibits": [
        {"label": "Exhibit 2", "description": "Fidelity x5077 Cash Tracing Schedule (December 2019 - December 2025)"},
        {"label": "Exhibit 3", "description": "Fidelity x5077 Securities Tracing Schedule (December 2019 - December 2025)"}
      ],
      "ending_total": 117301.10,
      "ending_sp": 30598.73,
      "ending_cp": 86702.37,
      "sp_pct": 26.09,
      "ending_date": "December 31, 2025"
    }
  ],
  "predecessor_accounts": [
    {
      "name": "Vanguard x4140",
      "transferred_to": "Fidelity x5077",
      "transfer_method": "ACAT",
      "transfer_date": "January 18, 2022",
      "exhibit": {"label": "Exhibit 1", "description": "Vanguard x4140 Securities Tracing Schedule (September 2019 - January 2022)"}
    }
  ],
  "assumptions": [
    "A spouse's separate property originates from: property acquired prior to marriage; property acquired in exchange for separate property (mutation); compensation for personal injury; gifts; and inheritances.",
    "Any property acquired during marriage is assumed community property unless clear and convincing evidence is provided to show otherwise.",
    "Any property acquired using both community and separate assets is of mixed character.",
    "Income accrued during marriage, including interest and dividends, is community property regardless of the character of the underlying asset.",
    "When tracing the mutations of separate assets, the community-out-first method was applied: community assets withdrawn from mixed-character accounts are expensed before any separate assets.",
    "Transactions are traced in order of their presentation on their respective financial statements. However, deposits are ordered before withdrawals if they occur on the same day.",
    "Capital gains are characterized based on the nature of their underlying asset at the time of their disbursement."
  ],
  "case_specific_assumptions": [
    "For the Milliman Parkland Supplemental Retirement Plan, quarterly statements for Q4 2020 and Q2 2023 were not available. It was assumed that no employer contributions were made during these periods."
  ],
  "appendices": [
    {"label": "Appendix A", "description": "Documents Sourced"},
    {"label": "Appendix B", "description": "Resume and Testifying Experience of Brian Trampe"}
  ],
  "exhibits": [
    {"label": "Exhibit 0", "description": "Summary of Tracing Results", "is_summary": true},
    {"label": "Exhibit 1", "description": "Vanguard x4140 Securities Tracing Schedule"},
    {"label": "Exhibit 2", "description": "Fidelity x5077 Cash Tracing Schedule"},
    {"label": "Exhibit 3", "description": "Fidelity x5077 Securities Tracing Schedule"},
    {"label": "Exhibit 4", "description": "Vanguard x2066 Securities Tracing Schedule"},
    {"label": "Exhibit 5", "description": "Fidelity x9208 Cash Tracing Schedule"},
    {"label": "Exhibit 6", "description": "Fidelity x9208 Securities Tracing Schedule"},
    {"label": "Exhibit 7", "description": "Fidelity x7800 Cash Tracing Schedule"},
    {"label": "Exhibit 8", "description": "Milliman PSRP Tracing Schedule"}
  ],
  "style_references": [
    "C:\\path\\to\\Fike Report - Narrative.docx",
    "C:\\path\\to\\Esslinger Report.docx"
  ],
  "templates": {
    "letterhead": "[Blank] - BVC One Page.docx",
    "cover_page": "[Blank] - Cover Page.docx"
  },
  "tracing_spreadsheet": "Pels_Tracing/fidelity_tracing.xlsx",
  "paths": {
    "report_dir": "report",
    "evidence_dir": "report/evidence",
    "final_assembly_dir": "report/final_assembly"
  }
}
```

## Key Notes

- All paths in config are relative to `case_folder` unless absolute
- `schema_version` allows future evolution of the config format
- `accounts` array drives the per-account sections in `/tracing-draft`
- `assumptions` are standard boilerplate; `case_specific_assumptions` are appended per case
- `style_references` will eventually point to a shared repository instead of per-case example folders
- Pre-fill as much as possible from scanning, then confirm with user before saving
- If a `tracing_config.json` already exists, load it and offer to update rather than overwrite
