---
name: tracing-assemble
description: This skill should be used when the user asks to "assemble the final PDF", "build the final report", "merge the report PDF", "put together the final tracing report", or invokes /tracing-assemble. It converts .docx files to PDF and merges all components into the final deliverable PDF.
argument-hint: [path-to-case-folder]
---

# Tracing Assemble — Final PDF Assembly

Converts report .docx files to PDF and merges all components (cover page, narrative, exhibits, appendices) into a single final deliverable PDF. Wraps the existing `pdf-report-builder` infrastructure with tracing-specific awareness.

## Prerequisites

- `tracing_config.json` in the case folder (produced by `/tracing-intake`)
- Finalized report narrative .docx in `report/`
- Cover page .docx in `report/`
- All exhibit PDFs in `report/evidence/`
- All appendix PDFs in `report/evidence/`

## Environment

**Always use the shared venv**: `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv`

Required packages: `PyPDF2`, `python-docx`, `docx2pdf`, `reportlab`

## Workflow

### Step 1: Load Config & Inventory

Read `tracing_config.json` and cross-reference against what's actually on disk.

Present a checklist:

```
=== FINAL ASSEMBLY CHECKLIST ===

COVER PAGE:
  [ ] Cover Page - [Case].docx        → needs PDF conversion
  [x] Cover Page - [Case].pdf         → ready

REPORT NARRATIVE:
  [ ] [Case] Tracing Report - PRELIMINARY (date).docx  → needs PDF conversion
  [x] [Case] Tracing Report - PRELIMINARY (date).pdf   → ready

EXHIBITS (from config):
  [x] Ex0. Summary.pdf
  [x] Ex1. x4140 Vanguard Securities.pdf
  [x] Ex2. x5077 Fidelity (Cash).pdf
  [x] Ex3. x5077 Fidelity (Securities).pdf
  ...

APPENDICES (from config):
  [x] Appendix A - Documents Sourced.pdf
  [ ] Appendix B - Resume (Brian Trampe Bio.pdf)  → MISSING

RULE 195 DISCLOSURE:
  [ ] Brian Trampe - Rule 195 Disclosure.pdf       → MISSING

Missing items: 2
```

Flag any mismatches between config exhibits/appendices and actual files in `report/evidence/`.

### Step 2: Confirm with User

Before proceeding:
1. Show the assembly order (cover → narrative → exhibits → appendices → Rule 195)
2. Confirm all components are finalized
3. Ask if any files need to be updated before assembly
4. Confirm output filename

### Step 3: Convert .docx → .pdf

For any .docx files that need PDF conversion, use Word COM via docx2pdf:

```python
from docx2pdf import convert
convert(docx_path, pdf_path)
```

This requires Microsoft Word installed on the system.

### Step 4: Run Assembly

Delegate to the existing `build_report.py` script:

```bash
source "C:/Users/AdamHodge/_ai_sandbox_/junk_drawer/.venv/Scripts/activate" && \
PYTHONIOENCODING=utf-8 python "C:/Users/AdamHodge/.claude/skills/pdf-report-builder/references/build_report.py" \
  "<case_folder>" \
  --party1 "<from config: subject_party.full_name>" \
  --party2 "<from config: other_party.full_name>" \
  --subject-line "Trampe Settles' Report Concerning <subject_party.short_name>'s Separate Property Claims" \
  --date "<from config: report_date>" \
  --output "<Case> Tracing Report - FINAL ASSEMBLY (<date>).pdf"
```

**Important**: The build_report.py script:
- Expects evidence in `report/evidence/` (or `Evidence/`)
- Auto-generates exhibit/appendix separator pages using reportlab
- Handles Bio as Appendix R
- Appends Rule 195 at the end (no separator page)
- Reports per-section page breakdown

### Step 5: Validate

After assembly:
1. Report total page count
2. List each section with page range
3. Verify cover page is page 1
4. Verify all exhibits from config are present
5. Verify all appendices from config are present
6. Check that Rule 195 is at the end
7. Report output file path and size

### Step 6: Save Assembly Info

Update `tracing_config.json` with:
```json
{
  "last_assembly": {
    "path": "report/final_assembly/[Case] Tracing Report - FINAL ASSEMBLY (date).pdf",
    "timestamp": "2026-03-10T14:30:00",
    "page_count": 49,
    "components": ["cover", "narrative", "Ex0-Ex8", "AppA-AppB", "Rule195"]
  }
}
```

## Output

- `report/final_assembly/[Case] Tracing Report - FINAL ASSEMBLY (date).pdf`
- Updated `tracing_config.json` with assembly metadata

## Differences from `/pdf-report-builder`

This skill is a **tracing-aware wrapper** around the pdf-report-builder:
- Reads `tracing_config.json` for party names, dates, and exhibit/appendix lists
- Pre-validates that all expected components exist before assembly
- Presents a structured checklist specific to tracing reports
- Auto-fills all build_report.py parameters from config (no manual input needed)
- Saves assembly metadata back to config for tracking

The underlying `build_report.py` script is shared — this skill just provides the tracing-specific orchestration layer.
