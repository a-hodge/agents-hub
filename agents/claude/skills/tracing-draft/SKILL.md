---
name: tracing-draft
description: This skill should be used when the user asks to "draft the tracing report", "generate the report narrative", "write the tracing report", "build the report docx", or invokes /tracing-draft. It reads tracing_config.json and the tracing spreadsheet to generate the narrative .docx report and cover page.
argument-hint: [path-to-case-folder]
---

# Tracing Draft — Report Narrative Generator

Reads `tracing_config.json` and the tracing spreadsheet to generate the narrative .docx tracing report and cover page. This is the heaviest skill in the chain — it produces the written report document.

## Prerequisites

- `tracing_config.json` must exist in the case folder (produced by `/tracing-intake`)
- Tracing spreadsheet must exist at the path specified in config
- `[Blank] - BVC One Page.docx` template must be available
- `[Blank] - Cover Page.docx` template must be available

## Environment

**Always use the shared venv**: `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv`

Required packages: `openpyxl`, `python-docx`, `pdfplumber`, `pypdfium2`, `Pillow`, `numpy`, `PyPDF2`

**OneDrive paths fail with python-docx** — always copy .docx template files to a local temp directory (e.g., `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\`) before opening. Save output back to OneDrive.

## Workflow

### Step 1: Load Config

```python
import json
config_path = os.path.join(case_folder, "tracing_config.json")
with open(config_path) as f:
    config = json.load(f)
```

Validate required fields exist: `case_name`, `imomo`, `attorney`, `court`, `accounts`, `report_type`, `signing_partner`, `dom`.

### Step 2: Read Tracing Spreadsheet

Use openpyxl with `data_only=True` to read calculated values.

For each account in `config["accounts"]`:
1. Find the corresponding sheet(s) in the spreadsheet
2. Extract: beginning balance, ending balance, SP total, CP total, SP%, key transactions
3. For securities accounts: extract position names, share counts, values
4. **Light validation**:
   - Flag if SP + CP != total (tolerance: $0.02)
   - Flag if SP% > 100%
   - Flag if ending balance is negative
   - Flag missing sheets

**Important**: Read EVERY sheet thoroughly. Don't miss fund switches, reallocations, or transitions between statement periods. Filter empty rows to save context.

### Step 3: Read Style References

Read 1-2 example reports from `config["style_references"]` for tone/style calibration. If none exist, rely on built-in conventions from report_conventions.md in memory.

### Step 4: Generate Report Script

Write a Python script that generates the .docx report. The script should be saved to the junk_drawer and executed.

#### Report Generation Reference (shared formatting functions)

Use these exact formatting functions — they produce the Trampe Settles house style:

```python
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from copy import deepcopy

HEADING_COLOR = (0x3D, 0x3D, 0x3D)

def set_font(run, name="Calibri", size=11, bold=False, italic=False, underline=False, color=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.underline = underline
    if color:
        run.font.color.rgb = RGBColor(*color)

def add_body(doc, text, size=11, bold=False, italic=False, underline=False,
             alignment=WD_ALIGN_PARAGRAPH.JUSTIFY):
    para = doc.add_paragraph()
    para.alignment = alignment
    run = para.add_run(text)
    set_font(run, size=size, bold=bold, italic=italic, underline=underline)
    return para

def add_blank(doc):
    return doc.add_paragraph()

def add_header_para(doc, text, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=None):
    para = doc.add_paragraph()
    para.alignment = alignment
    if space_after is not None:
        para.paragraph_format.space_after = space_after
    run = para.add_run(text)
    set_font(run, size=11)
    return para

def add_section_heading(doc, text):
    """Fike-style section heading with thinThickSmallGap bottom border."""
    para = doc.add_paragraph()
    pPr = para._element.get_or_add_pPr()

    # Border
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'thinThickSmallGap')
    bottom.set(qn('w:sz'), '12')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '3D3D3D')
    pBdr.append(bottom)
    pPr.append(pBdr)

    # Spacing: before=120 after=120, line=252 auto
    spacing = OxmlElement('w:spacing')
    spacing.set(qn('w:before'), '120')
    spacing.set(qn('w:after'), '120')
    spacing.set(qn('w:line'), '252')
    spacing.set(qn('w:lineRule'), 'auto')
    pPr.append(spacing)

    # Justify
    jc = OxmlElement('w:jc')
    jc.set(qn('w:val'), 'both')
    pPr.append(jc)

    # Outline level
    outlineLvl = OxmlElement('w:outlineLvl')
    outlineLvl.set(qn('w:val'), '0')
    pPr.append(outlineLvl)

    # Run properties: caps, color, letter spacing
    for rpr_parent in [pPr, None]:  # pPr default + actual run
        rPr = OxmlElement('w:rPr') if rpr_parent else para.add_run(text)._element.get_or_add_rPr()
        rFonts = OxmlElement('w:rFonts')
        rFonts.set(qn('w:ascii'), 'Calibri')
        rFonts.set(qn('w:hAnsi'), 'Calibri')
        rFonts.set(qn('w:cs'), 'Calibri')
        rPr.append(rFonts)
        rPr.append(OxmlElement('w:caps'))
        color_el = OxmlElement('w:color')
        color_el.set(qn('w:val'), '3D3D3D')
        rPr.append(color_el)
        char_spacing = OxmlElement('w:spacing')
        char_spacing.set(qn('w:val'), '20')
        rPr.append(char_spacing)
        szCs = OxmlElement('w:szCs')
        szCs.set(qn('w:val'), '20')
        rPr.append(szCs)
        if rpr_parent:
            rpr_parent.append(rPr)

    return para
```

#### Report Structure (in order)

1. **Date** — Centered, from `config["report_date"]`
2. **2 blank lines**
3. **Addressee** — Attorney name, firm, address lines
4. **1 blank line**
5. **Re: line** — "Re: " (single space, NOT tab, bold) + case caption (bold+italic+underline) + court info (bold)
6. **1 blank line**
7. **Salutation** — "Dear [Attorney salutation]:"
8. **1 blank line**
9. **Opening paragraphs** — Scope, PRELIMINARY/Final qualifier, reference to appendices
10. **2 blank lines** (section spacing)
11. **SUMMARY OF TRACING RESULTS** (if `summary_placement == "up_front"`)
    - Narrative intro paragraph
    - Embedded summary image from Ex0 PDF (render PDF → crop to table → embed as image)
    - DoM reference paragraph
12. **Per-account sections** — For each account in `config["accounts"]`:
    - 2 blank lines before heading
    - Section heading (use `section_heading` from config)
    - Narrative paragraphs covering: inception, key transactions, current status
    - Exhibit reference paragraph (standalone, bold exhibit labels)
    - Follow narrative flow rules: one asset at a time, don't interleave
13. **QUALIFICATIONS AND COMPENSATION** — Standard language, hourly rate from config
14. **Closing/signature block** — Preserved from template (deepcopy P2-P8 before clearing)
15. **Page break**
16. **ASSUMPTIONS AND LIMITATIONS** — Standard items + case-specific items from config
17. **Page break**
18. **APPENDIX AND EXHIBIT INDEX** — Lists from config

#### Signature Block Preservation (CRITICAL)

The `[Blank] - BVC One Page.docx` template contains embedded signature and line images in its closing paragraphs. You MUST:

1. Open the template
2. `deepcopy` paragraphs P2 through end (these contain the signature)
3. Remove all template paragraphs
4. Build report content
5. Re-append the saved closing elements to the document body

```python
doc = Document(template_path)
closing_elements = []
for i in range(2, len(doc.paragraphs)):
    closing_elements.append(deepcopy(doc.paragraphs[i]._element))

# Remove existing paragraphs
for _ in range(len(doc.paragraphs)):
    p = doc.paragraphs[0]._element
    p.getparent().remove(p)

# ... build report content ...

# Re-append closing/signature
body = doc.element.body
for elem in closing_elements:
    body.append(elem)
```

#### Summary Image Generation

1. Render Ex0 PDF to PNG using pypdfium2 at scale=4
2. Crop to the bordered table area using numpy dark-pixel detection (find the grid lines)
3. Embed as centered image at width=5.4 inches

```python
import pypdfium2
from PIL import Image
import numpy as np

def render_and_crop_summary(ex0_pdf_path, output_png_path):
    pdf = pypdfium2.PdfDocument(ex0_pdf_path)
    page = pdf[0]
    bitmap = page.render(scale=4)
    img = bitmap.to_pil()

    arr = np.array(img.convert('L'))
    dark = arr < 128
    rows = np.any(dark, axis=1)
    cols = np.any(dark, axis=0)
    rmin, rmax = np.where(rows)[0][[0, -1]]
    cmin, cmax = np.where(cols)[0][[0, -1]]

    # Add small padding
    pad = 10
    cropped = img.crop((max(0, cmin - pad), max(0, rmin - pad),
                         min(img.width, cmax + pad), min(img.height, rmax + pad)))
    cropped.save(output_png_path)
    return output_png_path
```

### Step 5: Generate Narrative Content

For each account section, the narrative should:

1. **Read the tracing spreadsheet** for that account's data
2. **Draft prose** following the writing conventions (see below)
3. **Include all key facts**: dates, amounts, share counts, fund names, transfer methods
4. **End each section** with a standalone exhibit reference paragraph

**Narrative Writing Rules** (from report_conventions.md):
- Write heading text in ALL CAPS in the source
- One asset at a time — follow inception → transactions → current status before moving to next
- ACAT transfers: describe actual mechanics (sold → SP maintained → cash split → new purchases)
- Date precision: use ranges when exact dates aren't documented
- Exhibit refs: standalone paragraph, bold "Exhibit X", name each individually
- No bullets in report body — connected prose paragraphs only
- Professional, direct, factual tone
- Use "It is my opinion/contention that..." for conclusions

### Step 6: Generate Cover Page

Use the cover page template and formatting from the pdf-report-builder skill:

```python
# Party names from config
party1 = config["subject_party"]["full_name"]  # e.g., "Jared Henry Pels"
party2 = config["other_party"]["full_name"]     # e.g., "Amanda Pels"
subject_line = f"Trampe Settles\u2019 Report Concerning {config['subject_party']['short_name']}\u2019s Separate Property Claims"
```

### Step 7: Save Outputs

Save to `config["paths"]["report_dir"]`:
- `[Case] Tracing Report - [TYPE] ([date]).docx`
- `Cover Page - [Case].docx`

Report what was generated and suggest next steps:
- "Draft saved. Open in Word to review, then run `/tracing-review` to compare changes."
- "When ready for final assembly, run `/tracing-assemble`."

## Output

- `report/[Case] Tracing Report - PRELIMINARY (YYYY.MM.DD).docx`
- `report/Cover Page - [Case].docx`
- Updated `tracing_config.json` with `last_draft_path` and `last_draft_timestamp`
