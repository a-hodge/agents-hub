---
name: pdf-report-builder
description: This skill should be used when the user asks to "build a report", "assemble a report PDF", "generate the final report", "put together the report", "merge the report", or needs to combine a written report with exhibits and evidence into a single PDF. Designed for Trampe Settles forensic accounting reports.
argument-hint: [path-to-case-folder]
---

# PDF Report Builder - Trampe Settles Forensic Reports

Assembles a complete forensic report PDF from case folder components. The final report is a single merged PDF containing: cover page, written report, exhibit/appendix cover pages interleaved with supporting evidence documents, Brian Trampe Bio, and Rule 195 Disclosure.

## Expected Case Folder Structure

```
<case_folder>/
    Written Report - <CaseName> - <version>.pdf    # The written report
    Evidence/                                       # Supporting documents
        Ex N. - <Description>.pdf                   # Exhibit evidence (N = 1, 2, 3, 4a, etc.)
        Appendix X - <Description>.pdf              # Appendix evidence (X = A, B, C, ... R)
    Brian Trampe Bio.pdf                            # Standard bio (used as Appendix R evidence)
    Brian Trampe - Rule 195 Disclosure.pdf          # Standard disclosure (appended last)
```

## Final Report Assembly Order

1. **Cover Page** (generated from blank template + info from written report)
2. **Written Report** (the existing PDF)
3. **For each Exhibit** (sorted by number: 1, 2, 3, 4a, 4b, 5, 6, ...):
   - Auto-generated exhibit cover page (single page with centered label)
   - The exhibit evidence PDF from the Evidence folder
4. **For each Appendix** (sorted by letter: A, B, C, ... Q, R):
   - Auto-generated appendix cover page (single page with centered label)
   - The appendix evidence PDF from the Evidence folder
   - Note: Appendix R is typically the Brian Trampe Bio
5. **Rule 195 Disclosure** (appended at the very end, no cover page)

## Cover Page Template

The blank cover page template is located at: `C:\Users\AdamHodge\.claude\skills\[Blank] - Cover Page.docx`

This template contains:
- T|S logo in the document header
- Defined Word styles (Title, Heading 1) matching Trampe Settles branding

The cover page layout (all content centered):
- 6 empty paragraphs (top spacing)
- **Title style**: "In the Matter of the Marriage of"
- **Title style**: "[Party1 First] [Party1 Last] and"
- **Title style**: "[Party2 First] [Party2 Last]"
- 2 empty paragraphs
- **Heading 1 style** (18pt): "Trampe Settles' Report Concerning [Subject Party]'s [Report Topic]"
- 3 empty paragraphs
- **Normal style** (14pt, centered): "[Report Date]"
- 3 empty trailing paragraphs

## Workflow

### Phase 1: Discovery

1. Identify the case folder (`$ARGUMENTS` or current working directory if none provided).
2. Locate the **Written Report** (searches case root and `report/` subfolder for PDF or DOCX matching patterns like `Written Report - *.pdf`, `*Report*.pdf`, `*Tracing Report*.docx`). DOCX files are auto-converted to PDF. If multiple versions exist, prefers the most recently modified.
3. Scan the **Evidence/** subfolder for all exhibit and appendix PDFs:
   - Exhibits match: `Ex N. - *.pdf` (N can be a number with optional letter suffix like 4a, 4b)
   - Appendices match: `Appendix X - *.pdf` (X = A through R)
   - **Exclude** files containing `_to_docx_back` in the name (these are conversion artifacts)
   - If multiple files map to the same exhibit/appendix label, use the most recently modified
4. Locate **Brian Trampe Bio.pdf** and **Brian Trampe - Rule 195 Disclosure.pdf** in the case folder root.
5. Parse the **first page** of the Written Report PDF to extract:
   - **Report date**: Look for a date pattern like "June 20, 2025" near the top
   - **Re: line**: "The Matter of the Marriage of [Party1] and [Party2], In the [Court], [County], Texas No. [CaseNumber]"
   - **Party names**: Extracted from the Re: line
   - **Subject party**: The party whose claims are being analyzed (from the first paragraph, e.g., "separate property claims of David Esslinger")
   - **Report topic**: The type of claims (e.g., "Separate Property Claims")
6. Present all discovered information to the user in a clear summary and ask for confirmation.

### Phase 2: Confirmation

Before building, confirm with the user:
- Party 1 and Party 2 names (auto-detected from Re: line)
- The full subject line for the cover page: `Trampe Settles' Report Concerning [Subject Party]'s [Report Topic]`
- The report date
- The ordered list of exhibits and appendices that will be included
- The output filename (suggest: `[CaseName] Report ([M-DD-YY]).pdf`)

If anything couldn't be auto-detected (especially the report subject/topic), ask the user to provide it.

### Phase 3: Environment Setup

**IMPORTANT: Always use the shared venv at `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv`.** Do NOT create .venv directories in project folders or network drives.

1. Activate the shared venv.
2. Ensure required packages are installed: `PyPDF2`, `python-docx`, `docx2pdf`, `reportlab`.
   - Install any missing: `pip install PyPDF2 python-docx docx2pdf reportlab`
3. Always set `PYTHONIOENCODING=utf-8` when running scripts.

### Phase 4: Report Generation

Run the build script located at: `C:\Users\AdamHodge\.claude\skills\pdf-report-builder\references\build_report.py`

```bash
source "C:/Users/AdamHodge/_ai_sandbox_/junk_drawer/.venv/Scripts/activate" && \
PYTHONIOENCODING=utf-8 python "C:/Users/AdamHodge/.claude/skills/pdf-report-builder/references/build_report.py" \
  "<case_folder_path>" \
  --party1 "<Party 1 Full Name>" \
  --party2 "<Party 2 Full Name>" \
  --subject-line "Trampe Settles' Report Concerning <Subject Party>'s <Report Topic>" \
  --date "<Report Date>" \
  --output "<OutputFilename>.pdf"
```

The script will:
1. Generate the cover page DOCX from the blank template, then convert to PDF via docx2pdf
2. Generate exhibit/appendix cover pages as individual PDFs using reportlab
3. Merge everything in the correct order using PyPDF2
4. Output the final merged report PDF
5. Report total page count and per-section breakdown

### Phase 5: Validation

After the report is generated:
1. Report the total page count of the final PDF.
2. List each section with its page range in the final report.
3. Verify the cover page was generated correctly (check first page text).
4. Confirm all expected exhibits and appendices were included.
5. Check that the Bio appears after the Appendix R cover page.
6. Check that Rule 195 is the last page(s).

## Key Considerations

- **Smart quotes**: Use `\u2019` (right single quote / apostrophe) in "Trampe Settles' Report Concerning..." and "[Name]'s" on the cover page.
- **File deduplication**: If multiple Evidence files match the same exhibit/appendix (e.g., "Ex 1. - Tracing.pdf" and "Ex 1. - Tracing - 2020-2024.pdf"), use the most recently modified version.
- **Appendix R = Bio**: The Evidence folder typically contains "Appendix R - Brian Trampe Bio.pdf". This is the same as the "Brian Trampe Bio.pdf" at the case root. The script handles this naturally by scanning the Evidence folder.
- **Rule 195 has no cover page**: It's appended directly at the end of the report.
- **Large files**: Some evidence PDFs can be 30MB+. PyPDF2 handles these but the final report may be large.
- **DOCX to PDF conversion**: `docx2pdf` requires Microsoft Word to be installed on the system. It uses Word's COM interface on Windows.
- **Exhibit cover page styling**: Generated with reportlab using black text (#000000) with Helvetica 28pt, centered on a letter-size page.
- **Flexible folder structure**: The script searches both the case root and a `report/` subfolder for the written report, and looks for `Evidence/` or `evidence/` in both locations. It supports DOCX-only written reports (auto-converts to PDF via docx2pdf).
- **Output filename collision**: The script prefers written reports that have a sibling DOCX file, to avoid picking up a previously-generated final output PDF as the written report input.
