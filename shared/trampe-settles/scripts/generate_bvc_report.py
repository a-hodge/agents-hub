"""
Generate the Bell / BVC One Page valuation report
matching the Evans - BVC One Page template style.
"""

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import os

# ── Helpers ──────────────────────────────────────────────────────────

def set_cell_shading(cell, color_hex):
    """Set background shading on a table cell."""
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def add_header(doc):
    """Add the Trampe Settles header block (text-only, matching template style)."""
    # Company name
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("TRAMPE SETTLES, LLC")
    run.bold = True
    run.font.size = Pt(14)
    run.font.color.rgb = RGBColor(0x4B, 0x5A, 0x2F)  # Olive/dark green
    run.font.name = "Calibri"
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)

    # Tagline
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run2 = p2.add_run("FORENSICS LITIGATION VALUATION")
    run2.bold = True
    run2.font.size = Pt(11)
    run2.font.color.rgb = RGBColor(0x4B, 0x5A, 0x2F)
    run2.font.name = "Garamond"
    p2.paragraph_format.space_after = Pt(0)
    p2.paragraph_format.space_before = Pt(0)

    # Website
    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run3 = p3.add_run("www.trampesettles.com")
    run3.bold = True
    run3.font.size = Pt(10)
    run3.font.color.rgb = RGBColor(0x4B, 0x5A, 0x2F)
    run3.font.name = "Garamond"
    p3.paragraph_format.space_after = Pt(12)
    p3.paragraph_format.space_before = Pt(0)


def add_body_paragraph(doc, text, bold=False, italic=False, space_after=Pt(6), space_before=Pt(0), alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=Pt(11)):
    """Add a standard body paragraph."""
    p = doc.add_paragraph()
    p.alignment = alignment
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = font_size
    run.font.name = "Calibri"
    p.paragraph_format.space_after = space_after
    p.paragraph_format.space_before = space_before
    return p


def add_mixed_paragraph(doc, parts, space_after=Pt(6), space_before=Pt(0), alignment=WD_ALIGN_PARAGRAPH.JUSTIFY):
    """Add a paragraph with mixed formatting. parts is a list of (text, bold, italic, underline) tuples."""
    p = doc.add_paragraph()
    p.alignment = alignment
    for part in parts:
        text = part[0]
        bold = part[1] if len(part) > 1 else False
        italic = part[2] if len(part) > 2 else False
        underline = part[3] if len(part) > 3 else False
        run = p.add_run(text)
        run.bold = bold
        run.italic = italic
        run.underline = underline
        run.font.size = Pt(11)
        run.font.name = "Calibri"
    p.paragraph_format.space_after = space_after
    p.paragraph_format.space_before = space_before
    return p


def add_page_number(doc):
    """Add centered page number to footer."""
    section = doc.sections[-1]
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # Add page number field
    run = p.add_run()
    fldChar1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    run._r.append(fldChar1)
    run2 = p.add_run()
    instrText = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>')
    run2._r.append(instrText)
    run3 = p.add_run()
    fldChar2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
    run3._r.append(fldChar2)


def format_currency(value, show_sign=False):
    """Format a number as currency."""
    if value < 0:
        return f"(${abs(value):,.2f})"
    elif show_sign:
        return f"${value:,.2f}"
    else:
        return f"${value:,.2f}"


def set_cell_font(cell, text, bold=False, font_size=Pt(9), alignment=WD_ALIGN_PARAGRAPH.LEFT, color=None):
    """Set font properties on a table cell."""
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = alignment
    run = p.add_run(text)
    run.bold = bold
    run.font.size = font_size
    run.font.name = "Calibri"
    if color:
        run.font.color.rgb = color
    # Reduce cell padding
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)


# ── Main Document ────────────────────────────────────────────────────

# Open the official blank template (header, logo, footer, margins already set)
template_path = r"C:\Users\AdamHodge\OneDrive\_work-portal_\_trampe_settles_\_skills_\[Blank] - BVC One Page.docx"
doc = Document(template_path)

# Remove the default empty paragraph from the template
if doc.paragraphs and not doc.paragraphs[0].text.strip():
    p_element = doc.paragraphs[0]._element
    p_element.getparent().remove(p_element)

# Set default font on Normal style
style = doc.styles['Normal']
font = style.font
font.name = 'Calibri'
font.size = Pt(11)

# ════════════════════════════════════════════════════════════════════
# PAGE 1 (header/logo/footer come from template)
# ════════════════════════════════════════════════════════════════════

# Date
add_body_paragraph(doc, "February 25, 2026", space_after=Pt(12), alignment=WD_ALIGN_PARAGRAPH.LEFT)

# Addressee
add_body_paragraph(doc, "Mr. Derek Bragg, Esq.", space_after=Pt(0))
add_body_paragraph(doc, "Calabrese Budner, LLP", space_after=Pt(0))
add_body_paragraph(doc, "5944 Luther Ln., Suite 875", space_after=Pt(0))
add_body_paragraph(doc, "Dallas, Texas 75225", space_after=Pt(12))

# Re: line
re_para = add_mixed_paragraph(doc, [
    ("Re: ", False, False, False),
    ("The Matter of the Marriage of Lauren Bell and Kristapher Bell", True, True, True),
    (", In the District Court, 255", True, False, False),
    ("th", True, False, False),
    (" Judicial District, Dallas County, Texas No. DF-25-00518", True, False, False),
], space_after=Pt(6))

# Subject
add_body_paragraph(doc, "Subject: The Chatham Collective, LLC", space_after=Pt(12))

# Salutation
add_body_paragraph(doc, "Dear Mr. Bragg:", space_after=Pt(6))

# Opening paragraph
add_mixed_paragraph(doc, [
    ("At your request, we have prepared a PRELIMINARY opinion of the Fair Market Value of Mr. Bell\u2019s 100% interest in The Chatham Collective, LLC as of December 31, 2025. The purpose of the appraisal is to establish the Fair Market Value for marital dissolution purposes. This report should not be used for any other purpose and is subject to the attached Statement of General Assumptions and Limiting Conditions.", False, False, False),
])

# FMV definition
add_mixed_paragraph(doc, [
    ("The standard of value used in this valuation is ", False, False, False),
    ("Fair Market Value", False, True, False),
    (". Fair market value is the price, in terms of cash equivalents, at which property would change hands between a hypothetical willing and able buyer and a hypothetical willing and able seller, acting at arm\u2019s length in an open and unrestricted market, when neither is under compulsion to buy or sell and when both have a reasonable knowledge of the relevant facts.", False, False, False),
])

# IRS Ruling paragraph
add_body_paragraph(doc,
    "In preparing this report, we have incorporated those elements of valuation of closely held "
    "businesses as listed in the Internal Revenue Service Ruling 59-60 and have considered aspects "
    "of the Internal Revenue Service Ruling 93-12 relating to family-controlled businesses."
)

# Company description
add_body_paragraph(doc,
    "The Chatham Collective, LLC is a home-based remodeling and construction company founded in "
    "January 2017 by Mr. Kristapher Bell. The company began as a part-time venture while Mr. Bell "
    "maintained full-time employment in sales and business development for a nutrition company. "
    "By April 2017, Mr. Bell transitioned to operating the company full-time, performing day-to-day "
    "field work, sales, and estimates. Mrs. Lauren Bell assisted with inquiry receptions, bookkeeping, "
    "and some material sourcing until June 2024, at which point she ceased involvement with the company. "
    "Mr. Bell is currently the sole operator, performing all duties of the company. All other workers "
    "are engaged as 1099 independent sub-contractors."
)

# Valuation approach - Net Asset Value
add_body_paragraph(doc,
    "We applied two valuation approaches: the Net Asset Value method and the Capitalized Earnings method. "
    "Under the Net Asset Value method, we deducted total liabilities from total assets. The Company carries "
    "a significant SBA EIDL loan obligation of $598,200, which, combined with limited tangible assets, "
    "results in negative net tangible assets of ($570,002.48). Refer to our schedule on the following page."
)

# Valuation approach - Capitalized Earnings & Goodwill
add_body_paragraph(doc,
    "Under the Capitalized Earnings method, we utilized the Company\u2019s 2024 federal income tax return as the "
    "basis for our earnings analysis. Although more current financial data was available, the 2024 figures "
    "derived from the filed tax return provide a more reliable and conservative basis for this analysis, "
    "as they yield a higher indicated equity value. Even using the more favorable 2024 earnings, the "
    "Capitalized Earnings method produces a Market Value of Total Equity of $462,304 before consideration "
    "of goodwill."
)

# Personal goodwill discussion — woven with goodwill definition and unusual case explanation
add_body_paragraph(doc,
    "It is our conclusion that 100% of the goodwill held by this business is attributable to the personal "
    "goodwill of Mr. Bell. Mr. Bell is the sole operator, performing all sales, estimating, project management, "
    "and field work. The company has no transferable brand, proprietary systems, or workforce in place that "
    "would generate value independent of Mr. Bell\u2019s personal efforts and relationships. This personal goodwill "
    "should not be reflected in the final valuation, as it would not transfer to a prospective owner in the "
    "event of an acquisition. Goodwill, generally defined as the excess of a company\u2019s indicated market value "
    "over the fair value of its identifiable net assets, totals $1,032,306 in this case. Notably, because "
    "the Company\u2019s adjusted net tangible assets are negative\u2014its liabilities significantly exceed its tangible "
    "assets\u2014the implied goodwill actually exceeds the Market Value of Total Equity of $462,304. The Company\u2019s "
    "equity carries any positive value at all only because goodwill is sufficient to overcome the outstanding "
    "debt. When this goodwill, which is entirely personal to Mr. Bell, is removed, the business has no "
    "positive value."
)

add_body_paragraph(doc,
    "However, should the Court determine that some portion of the Company\u2019s goodwill constitutes enterprise "
    "goodwill, we have performed an alternative calculation allocating 80% of total goodwill to personal "
    "goodwill and the remaining 20% to enterprise goodwill. Even under this assumption, subtracting the "
    "personal goodwill of $825,845 from the Market Value of Total Equity of $462,304 results in an indicated "
    "equity value, net of personal goodwill, of ($363,541). Because no willing buyer would pay a negative "
    "price for a business, the Fair Market Value under either scenario is zero."
)

# ════════════════════════════════════════════════════════════════════
# PAGE 2
# ════════════════════════════════════════════════════════════════════
doc.add_page_break()

# ── Net Asset Value Table ──
add_body_paragraph(doc, "Net Asset Value", bold=True, space_after=Pt(6), alignment=WD_ALIGN_PARAGRAPH.LEFT, font_size=Pt(11))

# Create table
nav_table = doc.add_table(rows=22, cols=3)
nav_table.alignment = WD_TABLE_ALIGNMENT.CENTER

# Set column widths
for row in nav_table.rows:
    row.cells[0].width = Inches(3.5)
    row.cells[1].width = Inches(1.5)
    row.cells[2].width = Inches(1.5)

# Header row
set_cell_font(nav_table.rows[0].cells[0], "NET ASSETS", bold=True, font_size=Pt(9))
set_cell_font(nav_table.rows[0].cells[1], "", bold=True, font_size=Pt(9))
set_cell_font(nav_table.rows[0].cells[2], "Sources", bold=True, font_size=Pt(9), alignment=WD_ALIGN_PARAGRAPH.CENTER)
for cell in nav_table.rows[0].cells:
    set_cell_shading(cell, "D9E2C0")

# Data rows
nav_data = [
    ("Current Assets", "", "", True, False),
    ("    Cash on Hand", "$0.00", "", False, False),
    ("    Cash in Bank", "$32,109.09", "See Appendix A", False, False),
    ("    Accounts Receivable (Adjusted)", "$13,717.10", "See Appendix B", False, False),
    ("    Inventories", "$0.00", "", False, False),
    ("Total Current Assets", "$45,826.19", "", True, False),
    ("", "", "", False, False),
    ("Non-Current Assets", "", "", True, False),
    ("    General Equipment", "$0.00", "", False, False),
    ("Total Non-Current Assets", "$0.00", "", True, False),
    ("TOTAL ASSETS", "$45,826.19", "", True, True),
    ("", "", "", False, False),
    ("Current Liabilities", "", "", True, False),
    ("    Accounts Payable", "$17,628.67", "See Appendix C", False, False),
    ("Non-Current Liabilities", "", "", True, False),
    ("    Long-Term Debt (SBA EIDL Loan)", "$598,200.00", "See Appendix D", False, False),
    ("TOTAL LIABILITIES", "$615,828.67", "", True, True),
    ("", "", "", False, False),
    ("NET TANGIBLE ASSETS", "($570,002.48)", "", True, True),
]

for i, (label, value, source, bold, is_total) in enumerate(nav_data):
    row_idx = i + 1
    set_cell_font(nav_table.rows[row_idx].cells[0], label, bold=bold, font_size=Pt(9))
    set_cell_font(nav_table.rows[row_idx].cells[1], value, bold=bold, font_size=Pt(9), alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    set_cell_font(nav_table.rows[row_idx].cells[2], source, font_size=Pt(8), alignment=WD_ALIGN_PARAGRAPH.CENTER)
    if is_total:
        for cell in nav_table.rows[row_idx].cells:
            set_cell_shading(cell, "E8EDD8")

# Remove last two empty rows
for i in range(2):
    row_el = nav_table.rows[21 - i]._tr
    nav_table._tbl.remove(row_el)

add_body_paragraph(doc, "", space_after=Pt(6))

# ── Capitalized Earnings & Goodwill Analysis (Combined Table) ──
add_body_paragraph(doc, "Capitalized Earnings & Goodwill Analysis", bold=True, space_after=Pt(6), alignment=WD_ALIGN_PARAGRAPH.LEFT, font_size=Pt(11))

combined_table = doc.add_table(rows=17, cols=2)
combined_table.alignment = WD_TABLE_ALIGNMENT.CENTER

for row in combined_table.rows:
    row.cells[0].width = Inches(4.5)
    row.cells[1].width = Inches(1.8)

# Row data: (label, value, bold, highlight_shade)
# highlight_shade: None=no shading, "header"=dark green, "subtotal"=light green
combined_data = [
    ("Capitalized Earnings (Based on 2024 Federal Tax Return)", "", True, "header"),
    ("EBITDA, as Adjusted", "$272,972.00", False, None),
    ("Capitalization Rate", "25%", False, None),
    ("Value of Net Operating Assets", "$1,091,888.00", False, None),
    ("Less: Long-Term Liabilities (SBA Loan)", "($629,584.00)", False, None),
    ("Market Value of Total Equity", "$462,304.00", True, "subtotal"),
    ("", "", False, None),
    ("Goodwill Calculation", "", True, "header"),
    ("Market Value of Total Equity", "$462,304.00", False, None),
    ("Less: Net Tangible Assets*", "$570,002.48", False, None),
    ("Total Implied Goodwill", "$1,032,306.48", True, "subtotal"),
    ("", "", False, None),
    ("Alternative Scenario: 80% Personal Goodwill", "", True, "header"),
    ("Personal Goodwill (80%)", "$825,845.18", False, None),
    ("Enterprise Goodwill (20%)", "$206,461.30", False, None),
    ("Market Value of Total Equity", "$462,304.00", False, None),
    ("Less: Personal Goodwill", "($825,845.18)", False, None),
]

for i, (label, value, bold, shade) in enumerate(combined_data):
    set_cell_font(combined_table.rows[i].cells[0], label, bold=bold, font_size=Pt(9))
    set_cell_font(combined_table.rows[i].cells[1], value, bold=bold, font_size=Pt(9), alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    if shade == "header":
        set_cell_shading(combined_table.rows[i].cells[0], "D9E2C0")
        set_cell_shading(combined_table.rows[i].cells[1], "D9E2C0")
    elif shade == "subtotal":
        set_cell_shading(combined_table.rows[i].cells[0], "E8EDD8")
        set_cell_shading(combined_table.rows[i].cells[1], "E8EDD8")

# Add the final conclusion row manually with bold + highlight
final_row_idx = combined_table.add_row()
set_cell_font(final_row_idx.cells[0], "Indicated Market Value of Equity, net of Personal Goodwill", bold=True, font_size=Pt(9))
set_cell_font(final_row_idx.cells[1], "($363,541.18)", bold=True, font_size=Pt(9), alignment=WD_ALIGN_PARAGRAPH.RIGHT)
set_cell_shading(final_row_idx.cells[0], "E8EDD8")
set_cell_shading(final_row_idx.cells[1], "E8EDD8")
final_row_idx.cells[0].width = Inches(4.5)
final_row_idx.cells[1].width = Inches(1.8)

# Add footnote below the table
add_body_paragraph(doc,
    "*Net Tangible Assets are negative; subtracting a negative value results in an addback, "
    "causing total implied goodwill to exceed the Market Value of Total Equity.",
    italic=True, font_size=Pt(8), space_after=Pt(3), space_before=Pt(3))

add_body_paragraph(doc, "", space_after=Pt(6))

# ── Conclusion ──
add_mixed_paragraph(doc, [
    ("It is our conclusion that the fair market value of a 100% equity interest in The Chatham Collective, LLC, as of December 31, 2025, is ", False, False, False),
    ("$0", True, False, False),
    (". Both the Net Asset Value method and the Capitalized Earnings method, under any reasonable goodwill allocation, produce a negative indicated value. As no willing buyer would pay a negative price for a business, the Fair Market Value is zero.", False, False, False),
], space_after=Pt(18))

# Closing
add_body_paragraph(doc, "Very truly yours,", space_after=Pt(6))
add_body_paragraph(doc, "Trampe Settles, LLC", space_after=Pt(24))

# Signatures
add_body_paragraph(doc, "By:", space_after=Pt(0))
p_line1 = doc.add_paragraph()
p_line1.alignment = WD_ALIGN_PARAGRAPH.LEFT
run_line1 = p_line1.add_run("\t" + "_" * 45)
run_line1.font.size = Pt(11)
run_line1.font.name = "Garamond"
p_line1.paragraph_format.space_after = Pt(0)

add_body_paragraph(doc, "\tLarry Settles \u2013 CPA, ABV, MAFF \u2013 Partner", space_after=Pt(18))

add_body_paragraph(doc, "By:", space_after=Pt(0))
p_line2 = doc.add_paragraph()
p_line2.alignment = WD_ALIGN_PARAGRAPH.LEFT
run_line2 = p_line2.add_run("\t" + "_" * 45)
run_line2.font.size = Pt(11)
run_line2.font.name = "Garamond"
p_line2.paragraph_format.space_after = Pt(0)

add_body_paragraph(doc, "\tBrian Trampe \u2013 CPA, ABV, CFF \u2013 Partner", space_after=Pt(6))


# ════════════════════════════════════════════════════════════════════
# PAGE 3 - Statement of General Assumptions and Limiting Conditions
# ════════════════════════════════════════════════════════════════════
doc.add_page_break()

add_body_paragraph(doc, "Statement of General Assumptions and Limiting Conditions",
                   bold=True, space_after=Pt(12), alignment=WD_ALIGN_PARAGRAPH.CENTER)

add_body_paragraph(doc, "This valuation is subject to the following assumptions and limiting conditions:",
                   space_after=Pt(6))

assumptions = [
    "The conclusion of value arrived at herein is valid only for the stated purpose as of the date of the valuation.",
    "Tax returns, financial statements, and other related information provided by the Company or its representatives, during this engagement, have been accepted without any verification as fully and correctly reflecting the enterprise\u2019s business conditions and operating results for the respective periods, except as specifically noted herein. We have not audited, reviewed, or compiled the financial information provided to us, and accordingly, we express no audit opinion or any other assurance on this information.",
    "Public information, and industry and statistical information have been obtained from sources considered to be reliable. However, we make no representation as to the accuracy or completeness of such information and have performed no procedures to corroborate the information.",
    "The conclusion of value arrived at herein assumes that the current level of management expertise and effectiveness would continue to be maintained, and that the character and integrity of the enterprise through any sale, reorganization, exchange, or diminution of the owners\u2019 participation would not be materially or significantly changed.",
    "This report and the conclusion of value arrived at herein are for the exclusive use of our client for the sole and specific purposes as noted herein. They may not be used for any other purpose or by any other party for any purpose. Furthermore, the report and conclusion of value are not intended by the author and should not be construed by the reader to be investment advice in any manner whatsoever. The conclusion of value represents our considered opinion based on information furnished to us by the Company and other sources.",
    "Neither all nor any part of the contents of this report (especially the conclusion of value, the identity of any valuation specialist(s), or the firm with which such valuation specialists are connected or any reference to any of their professional designations) should be disseminated to the public through advertising media, public relations, news media, sales media, mail, direct transmittal, or any other means of communication without our prior written consent and approval.",
    "Future services regarding the subject matter of this report, including, but not limited to testimony or attendance in court, shall not be required of us unless previous arrangements have been made in writing.",
    "We have not made a specific compliance survey or analysis of the subject property to determine whether it is subject to, or in compliance with the American Disabilities Act, and this valuation does not consider the effect, if any, of noncompliance.",
    "No change of any item in this report shall be made by anyone other than us, and we shall have no responsibility for any such unauthorized change.",
    "Unless otherwise stated, no effort has been made to determine the possible effect, if any, on the subject of business due to future Federal, state, or local legislation, including any environmental or ecological matters or interpretations thereof.",
    "We received information about Company operations from Mr. Bell and his attorney, Mr. Bragg.",
    "We did not visit or inspect the Company\u2019s facilities.",
    "Except as noted, we have relied on the representations of the owners, management, and other third parties concerning the value and useful condition of all equipment, real estate, investments used in the business, and any other assets or liabilities, except as specifically stated to the contrary in this report. We have not attempted to confirm whether all assets of the business are free and clear of liens and encumbrances or that the entity has good title to all assets.",
    "This valuation reflects facts and conditions existing at the valuation date. Subsequent events have not been considered, and we have no obligation to update our report for such events and conditions.",
    "TS has no present or contemplated future interest in the Company, no personal interest with respect to the parties involved, nor any other interest that might prevent us from performing an unbiased valuation. Our compensation is not contingent on an action or event resulting from the analyses, opinions, or conclusions in, or use of, this report.",
]

for i, text in enumerate(assumptions):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    # Number
    run_num = p.add_run(f"{i + 1}. ")
    run_num.bold = False
    run_num.font.size = Pt(9)
    run_num.font.name = "Garamond"
    # Text
    run_text = p.add_run(text)
    run_text.font.size = Pt(9)
    run_text.font.name = "Garamond"
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.space_before = Pt(0)
    # Indent
    p.paragraph_format.left_indent = Inches(0.25)
    p.paragraph_format.first_line_indent = Inches(-0.25)


# ── Page numbers and footer come from template ──

# ── Save ──
output_dir = r"C:\Users\AdamHodge\OneDrive\_work-portal_\_trampe_settles_\Kristapher (BVC)\Analysis"
output_path = os.path.join(output_dir, "Bell - BVC One Page.docx")
doc.save(output_path)
print(f"Report saved to: {output_path}")
