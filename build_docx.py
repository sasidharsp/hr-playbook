# -*- coding: utf-8 -*-
"""
Build a native .docx (Office Open XML) for the Global HR Executive Playbook
using only the Python standard library (zipfile + raw XML).

Features:
- Cover page, auto-updating Table of Contents (field), navigable headings
  (outline levels => Word Navigation pane), styled tables, bullet lists.
"""
import zipfile
import datetime
import os
import importlib
C = importlib.import_module(os.environ.get("PLAYBOOK_MODULE", "playbook_content"))

# ---- content-driven document identity (with safe fallbacks) ----
_DOC_TITLE = C.META.get("doc_title", u"%s \u2014 %s" % (C.META["title"], C.META["subtitle"]))
_COVER_TITLE = C.META.get("cover_title", C.META["title"]).upper()
_COVER_SUB = C.META.get("subtitle", "Role & Responsibilities Playbook")
_KEYWORDS = C.META.get("keywords", "Playbook, Roles, Responsibilities")
_COMPANY = C.META.get("company", "Organization")
_FILEBASE = C.META.get("filename", "Role_Responsibilities_Playbook")
_INTRO = C.META.get("intro",
    "This document is the master reference for the role. It defines the role end-to-end "
    "\u2014 purpose, mandate, the full set of functional responsibilities, the operating model "
    "and governance, the success profile, and how performance is measured. It is organized in "
    "six parts and is intended to be followed in letter and spirit.")
_PARTB_INTRO = C.META.get("partb_intro",
    "The domains below constitute the full remit of the role. Each domain states its objective, "
    "the detailed responsibilities (organized by sub-domain), the standardize-versus-adapt view, "
    "key deliverables, the metrics that matter, the operating cadence, primary stakeholders and "
    "enabling systems.")
_DIM_LABEL = C.META.get("dimension_label", "Standardize vs. adapt")
_SCORECARD_TITLE = C.META.get("scorecard_title", "Balanced Scorecard")

# ----------------------------- palette ------------------------------------
PRIMARY = "1F3864"   # deep navy
ACCENT = "2E75B6"    # blue
TEAL = "2E8B8B"
GREY = "595959"
LIGHT = "DEEAF6"     # light blue fill
LIGHT2 = "F2F2F2"    # light grey fill
GREEN = "538135"
HEADERFILL = "1F3864"

NSP = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
       'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')


def esc(t):
    return (str(t).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


# ------------------------- run / paragraph helpers -------------------------

def run(text, bold=False, italic=False, size=None, color=None, caps=False):
    rpr = "<w:rPr>"
    if bold:
        rpr += "<w:b/>"
    if italic:
        rpr += "<w:i/>"
    if caps:
        rpr += "<w:caps/>"
    if color:
        rpr += '<w:color w:val="%s"/>' % color
    if size:
        rpr += '<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (size, size)
    rpr += "</w:rPr>"
    return '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, esc(text))


def para(runs_xml, style=None, align=None, spacing_before=0, spacing_after=120,
         ind_left=None, shade=None, outline=None, keep=False, line=None):
    ppr = "<w:pPr>"
    if style:
        ppr += '<w:pStyle w:val="%s"/>' % style
    if keep:
        ppr += "<w:keepNext/><w:keepLines/>"
    if shade:
        ppr += '<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % shade
    if ind_left is not None:
        ppr += '<w:ind w:left="%d"/>' % ind_left
    spc = '<w:spacing w:before="%d" w:after="%d"' % (spacing_before, spacing_after)
    if line:
        spc += ' w:line="%d" w:lineRule="auto"' % line
    spc += "/>"
    ppr += spc
    if outline is not None:
        ppr += '<w:outlineLvl w:val="%d"/>' % outline
    if align:
        ppr += '<w:jc w:val="%s"/>' % align
    ppr += "</w:pPr>"
    return "<w:p>%s%s</w:p>" % (ppr, runs_xml)


def text_para(text, **kw):
    rkw = {}
    for k in ("bold", "italic", "size", "color", "caps"):
        if k in kw:
            rkw[k] = kw.pop(k)
    return para(run(text, **rkw), **kw)


def heading(text, level, color=None):
    """level 1..4 -> Heading styles with outline levels for navigation."""
    style = "Heading%d" % level
    return para(run(text), style=style)


def bullet(text, level=0, numid=1):
    ppr = ('<w:pPr><w:pStyle w:val="ListParagraph"/>'
           '<w:numPr><w:ilvl w:val="%d"/><w:numId w:val="%d"/></w:numPr>'
           '<w:spacing w:after="60"/></w:pPr>' % (level, numid))
    return "<w:p>%s%s</w:p>" % (ppr, run(text))


def spacer(h=120):
    return '<w:p><w:pPr><w:spacing w:after="%d"/></w:pPr></w:p>' % h


def page_break():
    return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'


def hrule():
    return ('<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="12" '
            'w:space="1" w:color="%s"/></w:pBdr></w:pPr></w:p>' % ACCENT)


# ------------------------------- tables ------------------------------------

def table(headers, rows, col_pcts=None, header_fill=HEADERFILL, zebra=True,
          first_col_bold=False, font=18):
    n = len(headers)
    if col_pcts is None:
        col_pcts = [round(100.0 / n)] * n
    total = 5000  # twips-ish pct base (using pct width type)
    grid = "<w:tblGrid>" + "".join(
        '<w:gridCol w:w="%d"/>' % int(9000 * p / 100.0) for p in col_pcts) + "</w:tblGrid>"
    tblpr = (
        '<w:tblPr>'
        '<w:tblW w:w="5000" w:type="pct"/>'
        '<w:tblBorders>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
        '</w:tblBorders>'
        '<w:tblLayout w:type="fixed"/>'
        '<w:tblCellMar>'
        '<w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>'
        '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/>'
        '</w:tblCellMar>'
        '</w:tblPr>')

    def cell(text, w_pct, fill=None, bold=False, color=None, align=None):
        tcpr = '<w:tcPr><w:tcW w:w="%d" w:type="pct"/>' % int(5000 * w_pct / 100.0)
        if fill:
            tcpr += '<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % fill
        tcpr += '<w:vAlign w:val="center"/></w:tcPr>'
        p = para(run(text, bold=bold, color=color, size=font), align=align,
                 spacing_after=20, spacing_before=20)
        return "<w:tc>%s%s</w:tc>" % (tcpr, p)

    out = ['<w:tbl>%s%s' % (tblpr, grid)]
    # header row
    hr = '<w:tr><w:trPr><w:tblHeader/></w:trPr>'
    for i, h in enumerate(headers):
        hr += cell(h, col_pcts[i], fill=header_fill, bold=True, color="FFFFFF",
                   align="left")
    hr += "</w:tr>"
    out.append(hr)
    # body
    for ri, rowdata in enumerate(rows):
        fill = LIGHT2 if (zebra and ri % 2 == 1) else None
        tr = "<w:tr>"
        for ci, val in enumerate(rowdata):
            b = first_col_bold and ci == 0
            col = PRIMARY if b else None
            tr += cell(val, col_pcts[ci], fill=fill, bold=b, color=col, align="left")
        tr += "</w:tr>"
        out.append(tr)
    out.append("</w:tbl>")
    out.append(spacer(80))
    return "".join(out)


# ------------------------------ TOC field ----------------------------------

def toc_field():
    # TOC including heading levels 1-3; updates on open (settings.xml).
    instr = r'TOC \o "1-3" \h \z \u'
    p = (
        '<w:p><w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr>'
        '<w:r><w:rPr><w:b/><w:color w:val="%s"/><w:sz w:val="32"/></w:rPr>'
        '<w:t>Table of Contents</w:t></w:r></w:p>' % PRIMARY)
    fld = (
        '<w:p><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> %s </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:rPr><w:i/><w:color w:val="%s"/></w:rPr>'
        '<w:t>Right-click and choose &quot;Update Field&quot; to populate the contents and page numbers.</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' % (instr, GREY))
    return p + fld


# ============================ BUILD DOCUMENT ===============================

body = []

# ---- COVER PAGE ----
body.append(spacer(1400))
body.append(text_para(_COVER_TITLE, align="center", bold=True, size=56,
                      color=PRIMARY, spacing_after=80))
body.append(text_para(_COVER_SUB, align="center", bold=True,
                      size=40, color=ACCENT, spacing_after=120))
body.append(hrule())
body.append(text_para(C.META["tagline"], align="center", italic=True, size=24,
                      color=GREY, spacing_after=400))
body.append(spacer(400))
# meta table
meta_rows = [
    ["Document", "%s \u2014 %s" % (C.META["title"], C.META["subtitle"])],
    ["Version", "%s  (%s)" % (C.META["version"], C.META["status"])],
    ["Owner", C.META["owner"]],
    ["Audience", C.META["audience"]],
    ["Classification", C.META["classification"]],
    ["Date", C.META["date"]],
]
body.append(table(["Field", "Detail"], meta_rows, col_pcts=[28, 72], zebra=True,
                  first_col_bold=True))
body.append(page_break())

# ---- TOC ----
body.append(toc_field())
body.append(page_break())

# ---- HOW TO USE / OVERVIEW ----
body.append(heading("How to Use This Playbook", 1))
body.append(text_para(_INTRO, spacing_after=120))
body.append(text_para("Document structure", bold=True, size=24, color=PRIMARY))
for code, title in C.PARTS:
    body.append(bullet("%s \u2014 %s" % (code, title)))
body.append(spacer(80))
body.append(text_para(C.META["tagline"], italic=True, color=GREY))
body.append(page_break())

# ====================== PART A — ROLE FOUNDATION ==========================
body.append(heading("Part A \u2014 Role Foundation", 1))
body.append(heading("A.1 Role Mission", 2))
body.append(text_para(C.ROLE_MISSION, italic=True, spacing_after=160))

body.append(heading("A.2 Purpose & Mandate", 2))
for sub, items in C.PURPOSE_MANDATE.items():
    body.append(heading(sub, 3))
    for it in items:
        body.append(bullet(it))

body.append(heading("A.3 Role Positioning", 2))
for sub, items in C.ROLE_POSITIONING.items():
    body.append(heading(sub, 3))
    for it in items:
        body.append(bullet(it))

# A.4 Reporting structure & A.5 Resources (optional, rendered if present)
if getattr(C, "ORG_GROUPS", None):
    body.append(heading("A.4 Reporting Structure & Technology Organization", 2))
    body.append(text_para("Reports to:  " + C.ORG_REPORTS_TO, bold=True, size=18,
                          color=GREY, spacing_after=80))
    body.append(text_para(C.ORG_TOP, align="center", bold=True, size=26,
                          color="FFFFFF", shade=PRIMARY, spacing_after=100))
    body.append(text_para("Direct-report pillars", bold=True, size=22, color=PRIMARY))
    _gk = list(C.ORG_GROUPS.keys())
    _ml = max(len(C.ORG_GROUPS[k]) for k in _gk)
    _rows = [[C.ORG_GROUPS[k][i] if i < len(C.ORG_GROUPS[k]) else "" for k in _gk]
             for i in range(_ml)]
    body.append(table(_gk, _rows, col_pcts=[34, 33, 33], zebra=True))
    body.append(text_para(C.ORG_DOTTED, italic=True, size=16, color=GREY))
if getattr(C, "RESOURCES_ROWS", None):
    body.append(heading("A.5 Resources & Investment Envelope", 2))
    body.append(table(C.RESOURCES_COLUMNS, C.RESOURCES_ROWS, col_pcts=[22, 46, 32],
                      zebra=True, first_col_bold=True, font=18))
    body.append(text_para(C.RESOURCES_NOTE, italic=True, size=16, color=GREY))
body.append(page_break())

# ================= PART B — CORE FUNCTIONAL DOMAINS =======================
body.append(heading("Part B \u2014 Core Functional Domains (End-to-End Responsibilities)", 1))
body.append(text_para(_PARTB_INTRO, spacing_after=120))

for d in C.DOMAINS:
    body.append(heading("%s. %s" % (d["id"][1:], d["title"]), 2))
    # objective callout
    body.append(text_para("Objective", bold=True, size=22, color=ACCENT, spacing_after=40))
    body.append(text_para(d["objective"], italic=True, shade=LIGHT, spacing_after=120))
    # responsibilities by subdomain
    body.append(text_para("Key responsibilities", bold=True, size=22, color=PRIMARY))
    for sd in d["subdomains"]:
        body.append(heading(sd["name"], 3))
        for it in sd["items"]:
            body.append(bullet(it))
    # standardize vs adapt table
    body.append(text_para(_DIM_LABEL, bold=True, size=22, color=PRIMARY,
                          spacing_before=60))
    gl = d["global_local"]
    gkeys = list(gl.keys())
    maxlen = max(len(gl[k]) for k in gkeys)
    gl_rows = []
    for i in range(maxlen):
        row = []
        for k in gkeys:
            row.append(gl[k][i] if i < len(gl[k]) else "")
        gl_rows.append(row)
    body.append(table(gkeys, gl_rows, col_pcts=[50, 50], zebra=True))
    # deliverables + stakeholders + tools
    body.append(text_para("Key deliverables", bold=True, size=22, color=PRIMARY))
    for it in d["deliverables"]:
        body.append(bullet(it))
    body.append(text_para("Metrics that matter (KPIs)", bold=True, size=22, color=PRIMARY))
    for it in d["kpis"]:
        body.append(bullet(it))
    info_rows = [
        ["Operating cadence", d["cadence"]],
        ["Primary stakeholders", ", ".join(d["stakeholders"])],
        ["Enabling systems", ", ".join(d["tools"])],
    ]
    body.append(table(["Aspect", "Detail"], info_rows, col_pcts=[26, 74],
                      first_col_bold=True, zebra=True))
    body.append(page_break())

# ============= PART C — OPERATING MODEL & GOVERNANCE ======================
body.append(heading("Part C \u2014 Operating Model, Governance, RACI & Cadence", 1))
for sub, items in C.OPERATING_MODEL.items():
    body.append(heading(sub, 2))
    for it in items:
        body.append(bullet(it))

body.append(heading("C.1 Decision Rights (RACI)", 2))
body.append(table(C.RACI_COLUMNS, C.RACI_ROWS,
                  col_pcts=[34, 14, 13, 14, 13, 12], zebra=True, first_col_bold=True,
                  font=16))
body.append(text_para(C.RACI_LEGEND, italic=True, size=16, color=GREY))

body.append(heading("C.2 Governance Cadence Calendar", 2))
body.append(table(C.CADENCE_COLUMNS, C.CADENCE_ROWS,
                  col_pcts=[16, 34, 26, 24], zebra=True, first_col_bold=True, font=16))
body.append(page_break())

# =============== PART D — COMPETENCIES & SUCCESS PROFILE ==================
body.append(heading("Part D \u2014 Competencies & Success Profile", 1))
for sub, items in C.COMPETENCIES.items():
    body.append(heading(sub, 2))
    for it in items:
        body.append(bullet(it))
body.append(spacer(80))
body.append(text_para(C.PROFICIENCY_NOTE, italic=True, shade=LIGHT, spacing_after=120))
body.append(page_break())

# ====== PART E — PERFORMANCE, ACCOUNTABILITY & ONBOARDING ================
body.append(heading("Part E \u2014 Performance, Accountability & Onboarding", 1))
body.append(heading("E.1 " + _SCORECARD_TITLE, 2))
body.append(table(C.SCORECARD_COLUMNS, C.SCORECARD_ROWS,
                  col_pcts=[24, 52, 24], zebra=True, first_col_bold=True, font=16))
body.append(heading("E.2 First 30-60-90 Day Plan", 2))
for phase, items in C.PLAN_30_60_90.items():
    body.append(heading(phase, 3))
    for it in items:
        body.append(bullet(it))
body.append(page_break())

# ===================== PART F — APPENDICES ===============================
body.append(heading("Part F \u2014 Appendices", 1))
body.append(heading("F.1 Do's and Don'ts", 2))
dd = C.DOS_DONTS
maxlen = max(len(dd["Do"]), len(dd["Don't"]))
dd_rows = []
for i in range(maxlen):
    dd_rows.append([
        dd["Do"][i] if i < len(dd["Do"]) else "",
        dd["Don't"][i] if i < len(dd["Don't"]) else "",
    ])
body.append(table(["Do", "Don't"], dd_rows, col_pcts=[50, 50], zebra=True))

body.append(heading("F.2 Glossary", 2))
body.append(table(["Term", "Definition"], [[t, d] for t, d in C.GLOSSARY],
                  col_pcts=[18, 82], zebra=True, first_col_bold=True, font=16))

body.append(heading("F.3 Toolkit & Templates Library", 2))
for t in C.TEMPLATES:
    body.append(bullet(t))

body.append(spacer(160))
body.append(hrule())
body.append(text_para("End of Playbook \u2014 %s v%s \u2014 %s" % (
    C.META["title"], C.META["version"], C.META["date"]),
    align="center", italic=True, color=GREY, size=18))

# ----- section properties (page size, margins, footer) -----
sect = (
    '<w:sectPr>'
    '<w:headerReference w:type="default" r:id="rIdHdr"/>'
    '<w:footerReference w:type="default" r:id="rIdFtr"/>'
    '<w:pgSz w:w="12240" w:h="15840"/>'
    '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
    'w:header="720" w:footer="720" w:gutter="0"/>'
    '</w:sectPr>')

document_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document %s><w:body>%s%s</w:body></w:document>' % (NSP, "".join(body), sect))

# ------------------------------ styles.xml ---------------------------------

def hstyle(idx, size, color, before, after):
    return (
        '<w:style w:type="paragraph" w:styleId="Heading%d">'
        '<w:name w:val="heading %d"/><w:basedOn w:val="Normal"/>'
        '<w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/>'
        '<w:pPr><w:keepNext/><w:keepLines/>'
        '<w:spacing w:before="%d" w:after="%d"/>'
        '<w:outlineLvl w:val="%d"/></w:pPr>'
        '<w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/>'
        '<w:b/><w:color w:val="%s"/><w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr>'
        '</w:style>' % (idx, idx, before, after, idx - 1, color, size, size))

_style_parts = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<w:styles %s>' % NSP,
    '<w:docDefaults><w:rPrDefault><w:rPr>',
    '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>',
    '<w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="en-US"/>',
    '</w:rPr></w:rPrDefault>',
    '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/>',
    '</w:pPr></w:pPrDefault></w:docDefaults>',
    # Normal
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
    '<w:name w:val="Normal"/><w:qFormat/></w:style>',
    # Headings
    hstyle(1, 32, PRIMARY, 240, 120),
    hstyle(2, 26, ACCENT, 200, 100),
    hstyle(3, 22, TEAL, 160, 60),
    hstyle(4, 20, GREY, 120, 60),
    # Title
    '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/>'
    '<w:basedOn w:val="Normal"/><w:qFormat/>'
    '<w:rPr><w:b/><w:color w:val="%s"/><w:sz w:val="56"/></w:rPr></w:style>' % PRIMARY,
    # TOC heading
    '<w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/>'
    '<w:basedOn w:val="Heading1"/><w:next w:val="Normal"/><w:qFormat/>'
    '<w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:style>',
    # TOC level styles
    '<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/>'
    '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
    '<w:pPr><w:spacing w:after="60"/></w:pPr><w:rPr><w:b/><w:color w:val="%s"/></w:rPr></w:style>' % PRIMARY,
    '<w:style w:type="paragraph" w:styleId="TOC2"><w:name w:val="toc 2"/>'
    '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
    '<w:pPr><w:ind w:left="220"/><w:spacing w:after="40"/></w:pPr></w:style>',
    '<w:style w:type="paragraph" w:styleId="TOC3"><w:name w:val="toc 3"/>'
    '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
    '<w:pPr><w:ind w:left="440"/><w:spacing w:after="40"/></w:pPr></w:style>',
    # List paragraph
    '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/>'
    '<w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/>'
    '<w:pPr><w:ind w:left="360"/></w:pPr></w:style>',
    # Hyperlink
    '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/>'
    '<w:rPr><w:color w:val="%s"/><w:u w:val="single"/></w:rPr></w:style>' % ACCENT,
    '</w:styles>',
]
styles_xml = "".join(_style_parts)

# ----------------------------- numbering.xml -------------------------------
def lvl(ilvl, fmt, text, ind, hang=360, sym=False):
    rpr = ""
    if sym:
        rpr = '<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/></w:rPr>'
    return (
        '<w:lvl w:ilvl="%d"><w:start w:val="1"/><w:numFmt w:val="%s"/>'
        '<w:lvlText w:val="%s"/><w:lvlJc w:val="left"/>'
        '<w:pPr><w:ind w:left="%d" w:hanging="%d"/></w:pPr>%s</w:lvl>'
        % (ilvl, fmt, text, ind, hang, rpr))

numbering_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:numbering %s>'
    '<w:abstractNum w:abstractNumId="0">'
    + lvl(0, "bullet", "\uf0b7", 360, sym=True)
    + lvl(1, "bullet", "o", 720, sym=False)
    + lvl(2, "bullet", "\uf0a7", 1080, sym=True)
    + '</w:abstractNum>'
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    '</w:numbering>' ) % NSP

# ----------------------------- settings.xml --------------------------------
settings_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:settings %s>'
    '<w:updateFields w:val="true"/>'
    '<w:defaultTabStop w:val="720"/>'
    '<w:characterSpacingControl w:val="doNotCompress"/>'
    '</w:settings>' ) % NSP

# ----------------------------- header/footer -------------------------------
header_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:hdr %s><w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" '
    'w:color="%s"/></w:pBdr><w:jc w:val="left"/></w:pPr>'
    '<w:r><w:rPr><w:color w:val="%s"/><w:sz w:val="16"/></w:rPr>'
    '<w:t>%s</w:t></w:r>'
    '</w:p></w:hdr>' ) % (NSP, ACCENT, GREY, esc(_DOC_TITLE))

footer_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:ftr %s><w:p><w:pPr><w:pBdr><w:top w:val="single" w:sz="4" w:space="1" '
    'w:color="%s"/></w:pBdr><w:jc w:val="center"/></w:pPr>'
    '<w:r><w:rPr><w:color w:val="%s"/><w:sz w:val="16"/></w:rPr>'
    '<w:t xml:space="preserve">%s \u2014 v%s \u2014 %s \u2014 Page </w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    '</w:p></w:ftr>' ) % (NSP, ACCENT, GREY, C.META["classification"],
                          C.META["version"], C.META["date"])

# --------------------------- container parts -------------------------------
content_types = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
    '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
    '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
    '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
    '</Types>')

root_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
    '</Relationships>')

doc_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>'
    '<Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>'
    '<Relationship Id="rIdFtr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
    '</Relationships>')

now = datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")
core_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
    'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
    '<dc:title>%s</dc:title>'
    '<dc:creator>%s</dc:creator>'
    '<cp:keywords>%s</cp:keywords>'
    '<dcterms:created xsi:type="dcterms:W3CDTF">%s</dcterms:created>'
    '<dcterms:modified xsi:type="dcterms:W3CDTF">%s</dcterms:modified>'
    '</cp:coreProperties>' % (esc(_DOC_TITLE), esc(C.META["owner"]), esc(_KEYWORDS), now, now))

app_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
    '<Application>Kiro Playbook Generator</Application>'
    '<Company>%s</Company>'
    '</Properties>' % esc(_COMPANY))

# ------------------------------ write zip ----------------------------------
OUT = _FILEBASE + ".docx"
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", content_types)
    z.writestr("_rels/.rels", root_rels)
    z.writestr("word/document.xml", document_xml)
    z.writestr("word/styles.xml", styles_xml)
    z.writestr("word/numbering.xml", numbering_xml)
    z.writestr("word/settings.xml", settings_xml)
    z.writestr("word/header1.xml", header_xml)
    z.writestr("word/footer1.xml", footer_xml)
    z.writestr("word/_rels/document.xml.rels", doc_rels)
    z.writestr("docProps/core.xml", core_xml)
    z.writestr("docProps/app.xml", app_xml)

print("Wrote", OUT)
