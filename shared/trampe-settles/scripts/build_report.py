#!/usr/bin/env python3
"""
Trampe Settles Report Builder

Assembles forensic report PDFs from case folder components.
Merges: cover page + written report + exhibit/appendix covers + evidence + bio + Rule 195.

Usage:
    python build_report.py <case_folder> [options]

    # Discovery mode (parse and report, don't build):
    python build_report.py <case_folder> --discover

    # Build mode (full assembly):
    python build_report.py <case_folder> \
        --party1 "David Esslinger" \
        --party2 "Tatiana Esslinger" \
        --subject-line "Trampe Settles\u2019 Report Concerning David Esslinger\u2019s Separate Property Claims" \
        --date "June 20, 2025" \
        --output "Esslinger Report (6-20-25).pdf"
"""

import argparse
import glob
import os
import re
import shutil
import sys
import tempfile
from datetime import datetime
from pathlib import Path

import PyPDF2
from docx import Document
from docx.shared import Pt, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from reportlab.lib.pagesizes import letter
from reportlab.lib.colors import HexColor
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.lib.units import inch

# ==============================================================================
# Configuration
# ==============================================================================

SCRIPT_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPT_DIR.parent.parent
COVER_PAGE_TEMPLATE = REPO_ROOT / "shared" / "trampe-settles" / "templates" / "[Blank] - Cover Page.docx"
HEADING_COLOR = "#C45911"
BIO_FILENAME = "Brian Trampe Bio.pdf"
RULE195_FILENAME = "Brian Trampe - Rule 195 Disclosure.pdf"


# ==============================================================================
# 1. Discovery & Parsing
# ==============================================================================


def find_evidence_folder(case_dir):
    """Find the evidence folder, checking multiple possible locations and casings."""
    candidates = [
        os.path.join(case_dir, "Evidence"),
        os.path.join(case_dir, "evidence"),
        os.path.join(case_dir, "report", "Evidence"),
        os.path.join(case_dir, "report", "evidence"),
    ]
    for c in candidates:
        if os.path.isdir(c):
            return c
    return None


def find_written_report(case_dir):
    """
    Find the written report in the case directory (most recent version).
    Searches multiple locations and supports both PDF and DOCX.
    If only DOCX found, converts to PDF.
    """
    # Search locations
    search_dirs = [case_dir, os.path.join(case_dir, "report")]

    # Search DOCX first so we know which PDFs are converted written reports vs final outputs
    docx_files = {}  # base name -> docx path
    for d in search_dirs:
        if not os.path.isdir(d):
            continue
        for pattern in ["Written Report - *.docx", "*Report*.docx", "*Tracing Report*.docx"]:
            for m in glob.glob(os.path.join(d, pattern)):
                if not os.path.basename(m).startswith("~$"):
                    base = os.path.splitext(os.path.basename(m))[0]
                    docx_files[base] = m

    # Search for PDFs - prefer those that have a matching DOCX (true written reports)
    # to avoid picking up a previously-generated final output PDF
    for d in search_dirs:
        if not os.path.isdir(d):
            continue
        for pattern in ["Written Report - *.pdf", "*Report*.pdf", "*Tracing Report*.pdf"]:
            matches = glob.glob(os.path.join(d, pattern))
            if matches:
                # Prefer PDFs that have a sibling DOCX (these are real written reports)
                with_docx = [m for m in matches if os.path.splitext(os.path.basename(m))[0] in docx_files]
                if with_docx:
                    return max(with_docx, key=os.path.getmtime)
                # If in a subfolder like report/, it's likely the real written report
                non_root = [m for m in matches if os.path.dirname(os.path.abspath(m)) != os.path.abspath(case_dir)]
                if non_root:
                    return max(non_root, key=os.path.getmtime)
                return max(matches, key=os.path.getmtime)

    # Fall back to DOCX (will need conversion)
    if docx_files:
        docx_path = max(docx_files.values(), key=os.path.getmtime)
        pdf_path = docx_path.replace(".docx", ".pdf")
        if not os.path.exists(pdf_path):
            print(f"  Converting DOCX to PDF: {os.path.basename(docx_path)}")
            convert_docx_to_pdf(docx_path, pdf_path)
        return pdf_path

    return None


def parse_written_report(pdf_path):
    """Extract key information from the written report's first page."""
    reader = PyPDF2.PdfReader(pdf_path)
    text = reader.pages[0].extract_text()

    info = {
        "date": None,
        "party1": None,
        "party2": None,
        "attorney": None,
        "subject_party": None,
        "report_topic": None,
        "raw_re_line": None,
    }

    # Extract date (format: "Month DD, YYYY" near the top of the page)
    date_match = re.search(r"(\w+\s+\d{1,2}\s*,\s*\d{4})", text[:500])
    if date_match:
        raw = date_match.group(1)
        # Normalize extra spaces (PDF extraction sometimes adds them)
        # Also fix "June 20 , 2025" -> "June 20, 2025"
        cleaned = re.sub(r"\s+,", ",", raw)
        info["date"] = re.sub(r"\s+", " ", cleaned).strip()

    # Extract Re: line (everything between "Re:" and "Dear")
    re_match = re.search(r"Re:\s*(.+?)(?=\s*Dear)", text, re.DOTALL)
    if re_match:
        re_line = re.sub(r"\s+", " ", re_match.group(1)).strip()
        info["raw_re_line"] = re_line

        # Extract party names: "Marriage of [Party1] and [Party2],"
        marriage_match = re.search(
            r"Marriage of\s+(.+?)\s+and\s+(.+?)\s*,", re_line
        )
        if marriage_match:
            info["party1"] = marriage_match.group(1).strip()
            info["party2"] = marriage_match.group(2).strip()

    # Try to detect the subject party and report topic from the first paragraph
    # Pattern: "separate property claims of [Name]"
    claims_match = re.search(
        r"(separate property claims?)\s+of\s+([A-Z][a-z]+\s+[A-Z][a-z]+)",
        text,
        re.IGNORECASE,
    )
    if claims_match:
        info["report_topic"] = claims_match.group(1).title()
        info["subject_party"] = claims_match.group(2).strip()
    else:
        # Broader pattern: "calculate various ... of [Name]"
        calc_match = re.search(
            r"calculate\s+(?:various\s+)?(.+?)\s+of\s+([A-Z][a-z]+\s+[A-Z][a-z]+)",
            text,
            re.IGNORECASE,
        )
        if calc_match:
            info["report_topic"] = calc_match.group(1).strip().title()
            info["subject_party"] = calc_match.group(2).strip()

    # Extract attorney name
    attorney_match = re.search(r"Dear\s+(Ms\.|Mr\.|Mrs\.)\s*(\w+)", text)
    if attorney_match:
        info["attorney"] = f"{attorney_match.group(1)} {attorney_match.group(2)}"

    return info


def scan_evidence_folder(evidence_dir):
    """
    Scan the Evidence folder and return sorted exhibits and appendices.

    Returns:
        (exhibits, appendices) where each is a list of (label, filepath) tuples, sorted.
    """
    if not os.path.isdir(evidence_dir):
        return [], []

    raw_exhibits = {}   # label -> (sort_key, filepath, is_converted)
    raw_appendices = {}  # label -> (sort_key, filepath, is_converted)

    for f in os.listdir(evidence_dir):
        if not f.lower().endswith(".pdf"):
            continue

        filepath = os.path.join(evidence_dir, f)
        is_converted = "_to_docx_back" in f

        # Match exhibit: "Ex 1. - ...", "Ex1. ...", "Ex 4a. - ...", "Ex4b. ..."
        ex_match = re.match(r"Ex\s*(\d+)([a-zA-Z]?)\.?\s*[-\u2013\u2014\s]", f)
        if ex_match:
            num = int(ex_match.group(1))
            suffix = ex_match.group(2).lower()
            label = f"Exhibit {num}{suffix}" if suffix else f"Exhibit {num}"
            sort_key = (num, suffix)

            # Prefer non-converted files; if both are non-converted, prefer most recent
            if label not in raw_exhibits:
                raw_exhibits[label] = (sort_key, filepath, is_converted)
            else:
                existing_converted = raw_exhibits[label][2]
                if existing_converted and not is_converted:
                    # Replace converted version with non-converted
                    raw_exhibits[label] = (sort_key, filepath, is_converted)
                elif existing_converted == is_converted:
                    # Same type - prefer most recently modified
                    if os.path.getmtime(filepath) > os.path.getmtime(raw_exhibits[label][1]):
                        raw_exhibits[label] = (sort_key, filepath, is_converted)
            continue

        # Match appendix: "Appendix A - ...", "Appendix B - ..."
        app_match = re.match(r"Appendix\s+([A-Z])\s*[-\u2013\u2014]", f)
        if app_match:
            ltr = app_match.group(1)
            label = f"Appendix {ltr}"
            sort_key = (ord(ltr),)

            if label not in raw_appendices:
                raw_appendices[label] = (sort_key, filepath, is_converted)
            else:
                existing_converted = raw_appendices[label][2]
                if existing_converted and not is_converted:
                    raw_appendices[label] = (sort_key, filepath, is_converted)
                elif existing_converted == is_converted:
                    if os.path.getmtime(filepath) > os.path.getmtime(raw_appendices[label][1]):
                        raw_appendices[label] = (sort_key, filepath, is_converted)
            continue

    # Sort and return as (label, filepath) tuples
    exhibits = [
        (label, data[1])
        for label, data in sorted(raw_exhibits.items(), key=lambda x: x[1][0])
    ]
    appendices = [
        (label, data[1])
        for label, data in sorted(raw_appendices.items(), key=lambda x: x[1][0])
    ]

    return exhibits, appendices


# ==============================================================================
# 2. Cover Page Generation
# ==============================================================================


def generate_cover_page_docx(template_path, output_docx, party1, party2, subject_line, report_date):
    """
    Generate the cover page DOCX from the blank template.

    Preserves the T|S logo in the document header.
    Uses Title style for party names, Heading 1 for subject, Normal for date.
    """
    doc = Document(template_path)

    # Clear any existing body content
    for p in doc.paragraphs:
        p.clear()

    # Build the page content
    # Para 0 is already there (cleared). We need to set it empty and add more.
    doc.paragraphs[0].text = ""

    # 5 empty spacing paragraphs (paras 1-5)
    for _ in range(5):
        doc.add_paragraph("")

    # Title: "In the Matter of the Marriage of" (para 6)
    p = doc.add_paragraph()
    p.style = doc.styles["Title"]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("In the Matter of the Marriage of")

    # Title: "[Party1] and" (para 7)
    p = doc.add_paragraph()
    p.style = doc.styles["Title"]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run(f"{party1} and")

    # Title: "[Party2]" (para 8)
    p = doc.add_paragraph()
    p.style = doc.styles["Title"]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run(party2)

    # 2 empty paragraphs (paras 9-10)
    doc.add_paragraph("")
    doc.add_paragraph("")

    # Subject line in Heading 1 at 18pt, black text (para 11)
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(subject_line)
    run.font.size = Pt(18)
    from docx.shared import RGBColor
    run.font.color.rgb = RGBColor(0, 0, 0)

    # 3 empty paragraphs (paras 12-14)
    doc.add_paragraph("")
    doc.add_paragraph("")
    doc.add_paragraph("")

    # Date in Normal style, 14pt, bold, centered (para 15)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(report_date)
    run.font.size = Pt(14)

    # 3 trailing empty paragraphs (paras 16-18)
    doc.add_paragraph("")
    doc.add_paragraph("")
    doc.add_paragraph("")

    doc.save(output_docx)
    return output_docx


def generate_exhibit_cover_pdf(label, output_path):
    """
    Generate a single-page exhibit/appendix cover page as a PDF.

    Uses reportlab with color matching the Word Heading 1 style (#C45911).
    Text is centered both horizontally and vertically on a letter-size page.
    """
    c = rl_canvas.Canvas(output_path, pagesize=letter)
    width, height = letter

    c.setFillColor(HexColor("#000000"))

    font_name = "Helvetica"
    font_size = 28

    c.setFont(font_name, font_size)

    text_width = c.stringWidth(label, font_name, font_size)
    x = (width - text_width) / 2
    y = height / 2

    c.drawString(x, y, label)
    c.save()


# ==============================================================================
# 3. DOCX to PDF Conversion
# ==============================================================================


def convert_docx_to_pdf(docx_path, pdf_path=None):
    """Convert DOCX to PDF using docx2pdf (requires Microsoft Word on Windows)."""
    from docx2pdf import convert

    if pdf_path is None:
        pdf_path = docx_path.replace(".docx", ".pdf")
    convert(docx_path, pdf_path)
    return pdf_path


# ==============================================================================
# 4. PDF Assembly
# ==============================================================================


def assemble_report(
    output_path,
    cover_page_pdf,
    written_report_pdf,
    exhibits,
    appendices,
    rule195_pdf=None,
    temp_dir=None,
):
    """
    Assemble the final report PDF by merging all components in order.

    Args:
        output_path: Path for the final merged PDF
        cover_page_pdf: Path to the generated cover page PDF
        written_report_pdf: Path to the written report PDF
        exhibits: List of (label, evidence_pdf_path) tuples, sorted by exhibit number
        appendices: List of (label, evidence_pdf_path) tuples, sorted by letter
        rule195_pdf: Path to Rule 195 disclosure PDF (appended last, no cover page)
        temp_dir: Directory for temporary cover page PDFs
    """
    if temp_dir is None:
        temp_dir = tempfile.mkdtemp()

    merger = PyPDF2.PdfMerger()
    section_map = []  # Track (section_name, start_page, page_count)
    current_page = 1

    def add_section(name, pdf_path):
        nonlocal current_page
        reader = PyPDF2.PdfReader(pdf_path)
        page_count = len(reader.pages)
        section_map.append((name, current_page, page_count))
        merger.append(pdf_path)
        current_page += page_count
        return page_count

    # 1. Cover Page
    print("  Adding: Cover Page")
    add_section("Cover Page", cover_page_pdf)

    # 2. Written Report
    print("  Adding: Written Report")
    add_section("Written Report", written_report_pdf)

    # 3. Exhibits
    for label, evidence_path in exhibits:
        cover_pdf = os.path.join(temp_dir, f"cover_{label.replace(' ', '_')}.pdf")
        generate_exhibit_cover_pdf(label, cover_pdf)

        print(f"  Adding: {label}")
        add_section(f"{label} (cover)", cover_pdf)
        add_section(f"{label} (evidence)", evidence_path)

    # 4. Appendices
    for label, evidence_path in appendices:
        cover_pdf = os.path.join(temp_dir, f"cover_{label.replace(' ', '_')}.pdf")
        generate_exhibit_cover_pdf(label, cover_pdf)

        print(f"  Adding: {label}")
        add_section(f"{label} (cover)", cover_pdf)
        add_section(f"{label} (evidence)", evidence_path)

    # 5. Rule 195 Disclosure (no cover page)
    if rule195_pdf and os.path.exists(rule195_pdf):
        print("  Adding: Rule 195 Disclosure")
        add_section("Rule 195 Disclosure", rule195_pdf)

    # Write the final PDF
    print(f"\n  Writing final report to: {output_path}")
    merger.write(output_path)
    merger.close()

    # Print section map
    total_pages = current_page - 1
    print(f"\n  Total pages: {total_pages}")
    print(f"\n  Section breakdown:")
    for name, start, count in section_map:
        end = start + count - 1
        if count == 1:
            print(f"    p{start}: {name}")
        else:
            print(f"    p{start}-{end} ({count}p): {name}")

    return section_map


# ==============================================================================
# 5. Main Entry Points
# ==============================================================================


def discover(case_dir):
    """Discovery mode: parse case folder and report findings."""
    case_dir = os.path.abspath(case_dir)
    evidence_dir = find_evidence_folder(case_dir)

    print("=" * 60)
    print("REPORT BUILDER - DISCOVERY")
    print("=" * 60)
    print(f"Case folder: {case_dir}")
    if evidence_dir:
        print(f"Evidence folder: {evidence_dir}")
    print()

    # Written report
    written_report = find_written_report(case_dir)
    if written_report:
        print(f"Written Report: {os.path.basename(written_report)}")
        info = parse_written_report(written_report)
        print(f"  Date:          {info['date']}")
        print(f"  Party 1:       {info['party1']}")
        print(f"  Party 2:       {info['party2']}")
        print(f"  Subject Party: {info['subject_party']}")
        print(f"  Report Topic:  {info['report_topic']}")
        print(f"  Attorney:      {info['attorney']}")
        print(f"  Re: line:      {info['raw_re_line']}")
    else:
        print("WARNING: No Written Report found")
        info = {}

    print()

    # Evidence
    if evidence_dir:
        exhibits, appendices = scan_evidence_folder(evidence_dir)
    else:
        print("WARNING: No Evidence folder found")
        exhibits, appendices = [], []

    print(f"Exhibits ({len(exhibits)}):")
    for label, path in exhibits:
        print(f"  {label}: {os.path.basename(path)}")

    print(f"\nAppendices ({len(appendices)}):")
    for label, path in appendices:
        print(f"  {label}: {os.path.basename(path)}")

    # Bio and Rule 195
    print()
    bio_path = os.path.join(case_dir, BIO_FILENAME)
    rule195_path = os.path.join(case_dir, RULE195_FILENAME)
    print(f"Bio:      {'FOUND' if os.path.exists(bio_path) else 'NOT FOUND'} ({BIO_FILENAME})")
    print(f"Rule 195: {'FOUND' if os.path.exists(rule195_path) else 'NOT FOUND'} ({RULE195_FILENAME})")

    print()
    print("=" * 60)

    return info


def build_report(
    case_dir,
    party1,
    party2,
    subject_line,
    report_date,
    output_name=None,
):
    """
    Build the complete report PDF.

    Args:
        case_dir: Path to the case folder
        party1: First party full name
        party2: Second party full name
        subject_line: Full subject line for cover page
            (e.g., "Trampe Settles\u2019 Report Concerning David Esslinger\u2019s Separate Property Claims")
        report_date: Report date string (e.g., "June 20, 2025")
        output_name: Output filename (default: auto-generated)
    """
    case_dir = os.path.abspath(case_dir)
    evidence_dir = find_evidence_folder(case_dir) or os.path.join(case_dir, "Evidence")

    print("=" * 60)
    print("TRAMPE SETTLES REPORT BUILDER")
    print("=" * 60)
    print(f"Case folder: {case_dir}")
    print(f"Evidence folder: {evidence_dir}")
    print()

    # --- Locate files ---
    written_report = find_written_report(case_dir)
    if not written_report:
        print("ERROR: No Written Report found.")
        sys.exit(1)
    print(f"Written Report: {os.path.basename(written_report)}")

    exhibits, appendices = scan_evidence_folder(evidence_dir)
    print(f"Exhibits: {len(exhibits)}")
    print(f"Appendices: {len(appendices)}")

    rule195_path = os.path.join(case_dir, RULE195_FILENAME)
    if not os.path.exists(rule195_path):
        print(f"WARNING: Rule 195 not found: {rule195_path}")
        rule195_path = None
    else:
        print(f"Rule 195: Found")

    # --- Generate cover page ---
    print(f"\nPhase 1: Generating cover page...")
    print(f"  Title: In the Matter of the Marriage of {party1} and {party2}")
    print(f"  Subject: {subject_line}")
    print(f"  Date: {report_date}")

    temp_dir = tempfile.mkdtemp(prefix="report_build_")

    cover_docx = os.path.join(temp_dir, "Cover Page.docx")
    cover_pdf = os.path.join(temp_dir, "Cover Page.pdf")

    generate_cover_page_docx(COVER_PAGE_TEMPLATE, cover_docx, party1, party2, subject_line, report_date)
    convert_docx_to_pdf(cover_docx, cover_pdf)

    # --- Assemble ---
    print(f"\nPhase 2: Assembling report...")

    if not output_name:
        # Auto-generate: "CaseName Report (M-DD-YY).pdf"
        case_name = os.path.basename(case_dir)
        # Strip date suffix like "(2025-06)" from folder name
        case_name_clean = re.sub(r"\s*\(\d{4}-\d{2}\)\s*$", "", case_name).strip()
        try:
            dt = datetime.strptime(report_date.replace(",", "").strip(), "%B %d %Y")
            date_suffix = f"({dt.month}-{dt.day}-{str(dt.year)[-2:]})"
        except ValueError:
            date_suffix = ""
        output_name = f"{case_name_clean} Report {date_suffix}.pdf".strip()

    output_path = os.path.join(case_dir, output_name)

    section_map = assemble_report(
        output_path=output_path,
        cover_page_pdf=cover_pdf,
        written_report_pdf=written_report,
        exhibits=exhibits,
        appendices=appendices,
        rule195_pdf=rule195_path,
        temp_dir=temp_dir,
    )

    # --- Cleanup ---
    print(f"\nCleaning up temporary files...")
    shutil.rmtree(temp_dir, ignore_errors=True)

    print(f"\n{'=' * 60}")
    print(f"REPORT COMPLETE: {output_name}")
    print(f"{'=' * 60}")

    return output_path


# ==============================================================================
# CLI
# ==============================================================================


def main():
    parser = argparse.ArgumentParser(
        description="Trampe Settles Report Builder - Assemble forensic report PDFs"
    )
    parser.add_argument("case_dir", help="Path to the case folder")
    parser.add_argument(
        "--discover",
        action="store_true",
        help="Discovery mode: parse and report findings without building",
    )
    parser.add_argument("--party1", help="First party full name")
    parser.add_argument("--party2", help="Second party full name")
    parser.add_argument(
        "--subject-line",
        dest="subject_line",
        help='Full cover page subject line (e.g., "Trampe Settles\u2019 Report Concerning...")',
    )
    parser.add_argument("--date", dest="report_date", help='Report date (e.g., "June 20, 2025")')
    parser.add_argument("--output", dest="output_name", help="Output PDF filename")

    args = parser.parse_args()

    if args.discover:
        discover(args.case_dir)
    else:
        if not all([args.party1, args.party2, args.subject_line, args.report_date]):
            print("ERROR: Build mode requires --party1, --party2, --subject-line, and --date")
            print("Run with --discover first to auto-detect these values.")
            sys.exit(1)

        build_report(
            case_dir=args.case_dir,
            party1=args.party1,
            party2=args.party2,
            subject_line=args.subject_line,
            report_date=args.report_date,
            output_name=args.output_name,
        )


if __name__ == "__main__":
    main()

