---
name: tracing-review
description: This skill should be used when the user asks to "review the tracing report", "compare report drafts", "diff the report", "what did I change", "learn from my edits", or invokes /tracing-review. It compares a user-edited .docx draft against the generated draft, categorizes differences, and updates conventions.
argument-hint: [path-to-edited-draft] [path-to-original-draft]
---

# Tracing Review — Draft Comparison & Convention Learning

Compares a user-edited .docx report against the machine-generated draft, categorizes every difference, discusses changes with the user, and updates report writing conventions for future cases.

## Prerequisites

- Two .docx files to compare (original generated draft + user-edited version)
- `tracing_config.json` in the case folder (optional but helpful for context)

## Environment

**Always use the shared venv**: `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv`

Required packages: `python-docx`, `openpyxl`

**OneDrive paths may fail with python-docx** — copy files to `C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\` before opening if needed.

## Workflow

### Step 1: Identify Files to Compare

From `$ARGUMENTS` or by scanning the case folder:

1. **Original draft**: The most recent machine-generated draft (highest draft number, or the file matching `last_draft_path` in config)
2. **User-edited version**: The file the user specifies, or the most recently modified .docx in `report/` that isn't a numbered draft

If ambiguous, ask the user which two files to compare.

### Step 2: Extract Paragraphs

Use the reference script to extract all paragraphs from both documents:

```python
from docx import Document
import os, shutil

def extract_paragraphs(docx_path):
    """Extract paragraphs with their formatting metadata."""
    # Copy from OneDrive to local if needed
    local_path = docx_path
    if 'OneDrive' in docx_path:
        local_path = os.path.join(r'C:\Users\AdamHodge\_ai_sandbox_\junk_drawer',
                                   'temp_' + os.path.basename(docx_path))
        shutil.copy2(docx_path, local_path)

    doc = Document(local_path)
    paragraphs = []
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if not text:
            paragraphs.append({'index': i, 'text': '', 'type': 'blank'})
            continue

        # Detect paragraph type
        ptype = 'body'
        pPr = para._element.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr')
        if pPr is not None:
            pBdr = pPr.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pBdr')
            if pBdr is not None:
                ptype = 'section_heading'
            outlineLvl = pPr.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}outlineLvl')
            if outlineLvl is not None:
                ptype = 'section_heading'

        # Check for exhibit reference pattern
        if text.startswith('Refer to') and ('Exhibit' in text or 'Appendix' in text):
            ptype = 'exhibit_ref'

        # Check for numbered assumption
        if text and text[0].isdigit() and '\t' in text[:5]:
            ptype = 'assumption'

        # Detect formatting
        runs = []
        for run in para.runs:
            runs.append({
                'text': run.text,
                'bold': run.bold,
                'italic': run.italic,
                'underline': run.underline,
                'font_size': str(run.font.size) if run.font.size else None,
            })

        paragraphs.append({
            'index': i,
            'text': text,
            'type': ptype,
            'alignment': str(para.alignment) if para.alignment else None,
            'runs': runs,
        })

    return paragraphs
```

### Step 3: Diff Paragraphs

Compare the two paragraph lists and categorize differences:

#### Difference Categories

| Category | Description | Example |
|---|---|---|
| **Wording change** | Same paragraph, different text | "approximately" → "roughly" |
| **Data correction** | Dollar amounts, percentages, dates changed | "$30,598.73" → "$30,464.99" |
| **Paragraph added** | New paragraph not in original | User added a clarifying sentence |
| **Paragraph removed** | Original paragraph missing from edit | User deleted redundant text |
| **Paragraph reordered** | Same text, different position | User moved exhibit ref to own paragraph |
| **Formatting change** | Same text, different formatting | Bold added, alignment changed |
| **Spacing change** | Blank paragraphs added/removed | Double spacing before section |
| **Structural change** | Section heading changed, sections reordered | Heading text modified |

#### Diff Algorithm

1. **Align by section headings** — match sections between documents
2. **Within each section**: use longest common subsequence to align paragraphs
3. **For matched paragraphs**: word-level diff to identify specific changes
4. **Unmatched paragraphs**: categorize as added or removed

```python
from difflib import SequenceMatcher, unified_diff

def diff_paragraphs(original, edited):
    """Compare paragraph lists and return categorized differences."""
    differences = []

    # Extract non-blank text for alignment
    orig_texts = [(i, p['text']) for i, p in enumerate(original) if p['text']]
    edit_texts = [(i, p['text']) for i, p in enumerate(edited) if p['text']]

    matcher = SequenceMatcher(None,
                               [t for _, t in orig_texts],
                               [t for _, t in edit_texts])

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == 'equal':
            # Check for formatting differences even in "equal" text
            for k in range(i2 - i1):
                oi = orig_texts[i1 + k][0]
                ei = edit_texts[j1 + k][0]
                if original[oi].get('runs') != edited[ei].get('runs'):
                    differences.append({
                        'category': 'formatting_change',
                        'original': original[oi],
                        'edited': edited[ei],
                    })
        elif tag == 'replace':
            for k in range(max(i2 - i1, j2 - j1)):
                if k < i2 - i1 and k < j2 - j1:
                    orig_p = original[orig_texts[i1 + k][0]]
                    edit_p = edited[edit_texts[j1 + k][0]]
                    # Classify the change
                    cat = classify_change(orig_p['text'], edit_p['text'])
                    differences.append({
                        'category': cat,
                        'original': orig_p,
                        'edited': edit_p,
                    })
                elif k < i2 - i1:
                    differences.append({
                        'category': 'paragraph_removed',
                        'original': original[orig_texts[i1 + k][0]],
                    })
                else:
                    differences.append({
                        'category': 'paragraph_added',
                        'edited': edited[edit_texts[j1 + k][0]],
                    })
        elif tag == 'delete':
            for k in range(i1, i2):
                differences.append({
                    'category': 'paragraph_removed',
                    'original': original[orig_texts[k][0]],
                })
        elif tag == 'insert':
            for k in range(j1, j2):
                differences.append({
                    'category': 'paragraph_added',
                    'edited': edited[edit_texts[k][0]],
                })

    # Count spacing differences
    orig_blanks = sum(1 for p in original if p['type'] == 'blank')
    edit_blanks = sum(1 for p in edited if p['type'] == 'blank')
    if orig_blanks != edit_blanks:
        differences.append({
            'category': 'spacing_change',
            'detail': f'Blank paragraphs: {orig_blanks} -> {edit_blanks}',
        })

    return differences


def classify_change(orig_text, edit_text):
    """Classify the nature of a text change."""
    import re
    # Check for dollar amount changes
    orig_dollars = set(re.findall(r'\$[\d,]+\.?\d*', orig_text))
    edit_dollars = set(re.findall(r'\$[\d,]+\.?\d*', edit_text))
    if orig_dollars != edit_dollars:
        return 'data_correction'

    # Check for percentage changes
    orig_pcts = set(re.findall(r'[\d.]+%', orig_text))
    edit_pcts = set(re.findall(r'[\d.]+%', edit_text))
    if orig_pcts != edit_pcts:
        return 'data_correction'

    # Check for date changes
    orig_dates = set(re.findall(r'\b(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2},?\s*\d{4}\b', orig_text))
    edit_dates = set(re.findall(r'\b(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2},?\s*\d{4}\b', edit_text))
    if orig_dates != edit_dates:
        return 'data_correction'

    return 'wording_change'
```

### Step 4: Present Differences

Present each difference clearly with context:

```
=== TRACING REPORT REVIEW ===
Comparing: [original filename] vs [edited filename]
Found: [N] differences

--- Difference 1/N: WORDING CHANGE (Section: Fidelity x5077) ---
ORIGINAL: "These shares were Mr. Pels' separate property at inception."
EDITED:   "These shares were Mr. Pels' separate property."
CHANGE:   Removed "at inception"

--- Difference 2/N: DATA CORRECTION (Section: Summary) ---
ORIGINAL: "$30,598.73 separate property"
EDITED:   "$30,464.99 separate property"
CHANGE:   SP amount corrected
```

### Step 5: Discuss and Learn

For each difference, ask the user:
1. **Why** they made this change (if not obvious)
2. **Is this a general convention** that should apply to all future reports?
3. **Is this case-specific** (one-time fix)?

### Step 6: Update Conventions

For changes that are general conventions, update `report_conventions.md` in Claude's memory:

```
C:\Users\AdamHodge\.claude\projects\<project>\memory\report_conventions.md
```

Also update `tracing_config.json` if data corrections were made (fix the account data).

### Step 7: Optionally Regenerate

If the user wants, apply the changes to the generation script and produce a new draft incorporating all edits.

## Output

- Categorized diff report (displayed to user)
- Updated `report_conventions.md` (if new conventions learned)
- Updated `tracing_config.json` (if data corrections applied)
- Optionally: regenerated draft incorporating changes
