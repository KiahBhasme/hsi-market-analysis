"""
Generates the one-page investor brief as a formatted Word document.
Run AFTER hsi_analysis.py so the stats are available.
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import datetime

RED   = RGBColor(0xC4, 0x1E, 0x3A)
DARK  = RGBColor(0x1A, 0x1A, 0x2E)
MID   = RGBColor(0x4A, 0x4A, 0x6A)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

def set_font(run, size, bold=False, color=None, italic=False):
    run.font.name  = "Calibri"
    run.font.size  = Pt(size)
    run.font.bold  = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = color

def add_heading(doc, text, size=13, color=None, space_before=12, space_after=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    run = p.add_run(text)
    set_font(run, size, bold=True, color=color or DARK)
    return p

def add_para(doc, text, size=10.5, color=None, space_before=3, space_after=3, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    run = p.add_run(text)
    set_font(run, size, color=color or DARK, italic=italic)
    return p

def add_divider(doc, color_hex="C41E3A"):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(6)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), color_hex)
    pBdr.append(bottom)
    pPr.append(pBdr)
    return p

def add_bullet(doc, text, size=10.5):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    run = p.add_run(text)
    set_font(run, size, color=DARK)
    return p

def add_stat_row(doc, label, hsi_val, sp_val):
    table = doc.add_table(rows=1, cols=3)
    table.style = 'Table Grid'
    cells = table.rows[0].cells
    for cell, text, bold, color in [
        (cells[0], label,    True,  DARK),
        (cells[1], hsi_val,  False, RED),
        (cells[2], sp_val,   False, MID),
    ]:
        p = cell.paragraphs[0]
        run = p.add_run(text)
        set_font(run, 10, bold=bold, color=color)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if bold == False else WD_ALIGN_PARAGRAPH.LEFT
    # Remove borders
    for cell in cells:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcBorders = OxmlElement('w:tcBorders')
        for side in ['top','left','bottom','right']:
            node = OxmlElement(f'w:{side}')
            node.set(qn('w:val'), 'nil')
            tcBorders.append(node)
        tcPr.append(tcBorders)

# ─────────────────────────────────────────────────────────────────────────────

doc = Document()

# Page margins
for section in doc.sections:
    section.top_margin    = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin   = Cm(2.5)
    section.right_margin  = Cm(2.5)

# ── HEADER ──
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
p.paragraph_format.space_after = Pt(0)
r1 = p.add_run("HANG SENG INDEX — 2024 PERFORMANCE ANALYSIS")
set_font(r1, 16, bold=True, color=DARK)

add_divider(doc)

p2 = doc.add_paragraph()
p2.paragraph_format.space_after = Pt(14)
r2 = p2.add_run(
    f"Independent Research  |  Kiah Bhasme, HKUST BBA Year 2  |  "
    f"February 2025"
)
set_font(r2, 9.5, italic=True, color=MID)

# ── EXECUTIVE SUMMARY ──
add_heading(doc, "Executive Summary", color=RED, size=12)
add_para(doc,
    "The Hang Seng Index (HSI) delivered a +10.5% return in 2024 on a normalised basis, "
    "significantly underperforming the S&P 500 (+40.2%) by approximately 29.7 percentage "
    "points. HSI's year was defined by three distinct macro-driven phases: an opening "
    "decline driven by China property sector stress and US monetary policy headwinds, a "
    "mid-year partial recovery on PBOC stimulus, and a sharp September rally — subsequently "
    "partially reversed — following China's largest stimulus package since the COVID-19 era. "
    "Higher annualised volatility (21.6% vs 15.7%) and a significantly deeper maximum "
    "drawdown (-27.0% vs -9.0%) underscore the elevated risk profile of HK-listed equities "
    "relative to US counterparts in 2024."
)

# ── PHASE 1 ──
add_heading(doc, "Phase 1 — Decline  (January – April 2024)", color=RGBColor(0xC4,0x1E,0x3A), size=11)
add_para(doc,
    "HSI fell sharply through the opening quarter as two converging forces weighed on "
    "investor sentiment. First, a Hong Kong court ordered the liquidation of China Evergrande "
    "Group in January 2024, crystallising fears around contagion in China's property sector — "
    "a segment historically central to Chinese economic activity and household wealth. Second, "
    "the US Federal Reserve signalled a higher-for-longer interest rate stance as inflation "
    "proved more persistent than expected, compressing risk appetite for emerging market and "
    "HK-listed equities globally. Weak domestic consumption data from mainland China "
    "compounded the negative sentiment."
)

# ── PHASE 2 ──
add_heading(doc, "Phase 2 — Partial Recovery  (May – August 2024)", color=RGBColor(0xB8,0x7A,0x10), size=11)
add_para(doc,
    "Markets stabilised and partially recovered through mid-year as China's central bank "
    "(People's Bank of China, PBOC) cut the reserve requirement ratio (RRR) — releasing "
    "liquidity into the banking system and signalling policy commitment to supporting growth. "
    "Targeted fiscal measures and improved trade data provided additional support. The "
    "recovery was meaningful but incomplete, with HSI failing to reclaim January highs as "
    "structural concerns around the property sector and geopolitical uncertainty persisted."
)

# ── PHASE 3 ──
add_heading(doc, "Phase 3 — Stimulus Rally & Volatility  (September – December 2024)", color=RGBColor(0x1A,0x7A,0x3A), size=11)
add_para(doc,
    "China unveiled its most comprehensive economic stimulus package since the COVID-19 "
    "pandemic in September 2024, encompassing monetary easing, property sector support "
    "measures, and equity market stabilisation funds. HSI surged sharply — gaining "
    "approximately 20% in under two weeks — as investors priced in a sustained recovery. "
    "However, markets subsequently pulled back through October and November as questions "
    "emerged around the pace of policy implementation and the structural depth of the "
    "measures. HSI closed 2024 in positive territory but well below the post-stimulus peak, "
    "with elevated volatility characterising the final quarter."
)

# ── KEY STATS ──
add_heading(doc, "Key Statistics — 2024 Full Year", color=RED, size=12)

stats = [
    ("Metric",              "HSI",        "S&P 500"),
    ("Full Year Return",    "+10.5%",     "+40.2%"),
    ("Annualised Volatility","21.6%",     "15.7%"),
    ("Maximum Drawdown",    "-27.0%",     "-9.0%"),
    ("Performance Gap",     "HSI underperformed S&P 500 by 29.7 percentage points", ""),
]

tbl = doc.add_table(rows=len(stats), cols=3)
tbl.style = 'Table Grid'
for i, (label, hsi_v, sp_v) in enumerate(stats):
    cells = tbl.rows[i].cells
    for cell, text, bold, color in [
        (cells[0], label,  True,  DARK),
        (cells[1], hsi_v,  i==0,  RED if i > 0 else DARK),
        (cells[2], sp_v,   i==0,  MID if i > 0 else DARK),
    ]:
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(text)
        set_font(run, 9.5, bold=bold, color=color)
        # light shading on header row
        if i == 0:
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            shd = OxmlElement('w:shd')
            shd.set(qn('w:val'), 'clear')
            shd.set(qn('w:color'), 'auto')
            shd.set(qn('w:fill'), 'F0F0F5')
            tcPr.append(shd)

# ── IMPLICATIONS ──
add_heading(doc, "Implications for Index-Tracking Products", color=RED, size=12,
            space_before=14)
add_para(doc,
    "Investors holding HSI-benchmarked products experienced meaningful underperformance "
    "relative to US equity exposure in 2024. This divergence highlights three key "
    "considerations for index product managers and client communication teams:"
)
add_bullet(doc,
    "Geographic concentration risk: HSI's sensitivity to Chinese domestic policy and "
    "property sector health creates material divergence from global equity benchmarks "
    "during periods of China-specific stress.")
add_bullet(doc,
    "Policy event volatility: The September 2024 experience demonstrated how a single "
    "policy announcement can drive outsized short-term index movements — creating both "
    "communication challenges and client behaviour risks around performance chasing.")
add_bullet(doc,
    "Client communication imperative: Periods of significant underperformance relative "
    "to global benchmarks require proactive, transparent communication with investors "
    "holding index-tracking products to manage expectations and reduce redemption risk.")

# ── OUTLOOK ──
add_heading(doc, "Outlook — 2025 Key Watchpoints", color=RED, size=12)
add_para(doc,
    "HSI's trajectory in 2025 will be shaped primarily by: (1) the implementation pace "
    "and effectiveness of China's September 2024 stimulus package; (2) the trajectory of "
    "US Federal Reserve rate cuts and their impact on global risk appetite; (3) developments "
    "in US-China trade relations and any escalation in tariff or technology restriction "
    "policies; and (4) stabilisation — or further deterioration — of China's property sector. "
    "A sustained recovery in domestic Chinese consumption would be the single most positive "
    "catalyst for HSI performance."
)

add_divider(doc)
p_footer = doc.add_paragraph()
r_f = p_footer.add_run(
    "Prepared by Kiah Bhasme  |  HKUST BBA Marketing, Year 2  |  "
    "Independent Research Project  |  February 2025  |  "
    "Data: Python yfinance library  |  github.com/kiahbhasme/hsi-market-analysis"
)
set_font(r_f, 8, italic=True, color=MID)

doc.save("outputs/HSI_Investor_Brief_2025.docx")
print("Investor brief saved → outputs/HSI_Investor_Brief_2025.docx")
