# -*- coding: utf-8 -*-
"""
Build a native .pptx (Office Open XML / PresentationML) for the Global HR
Executive Playbook using only the Python standard library (zipfile + raw XML).

16:9 deck. Each slide is drawn with explicit shapes (title band, body text box,
tables) so it renders consistently without depending on layout placeholders.
"""
import zipfile
import datetime
import os
import importlib
C = importlib.import_module(os.environ.get("PLAYBOOK_MODULE", "playbook_content"))

# ---- content-driven identity (safe fallbacks) ----
_DOC_TITLE = C.META.get("doc_title", u"%s \u2014 %s" % (C.META["title"], C.META["subtitle"]))
_COVER_TITLE = C.META.get("cover_title", C.META["title"]).upper()
_COVER_SUB = C.META.get("subtitle", "Role & Responsibilities Playbook")
_KEYWORDS = C.META.get("keywords", "Playbook, Roles, Responsibilities")
_COMPANY = C.META.get("company", "Organization")
_FILEBASE = C.META.get("filename", "Role_Responsibilities_Playbook")
_TITLE_SZ = 5400 if len(_COVER_TITLE) <= 20 else (4200 if len(_COVER_TITLE) <= 32 else 3200)
_SCORECARD_TITLE = C.META.get("scorecard_title", "Balanced Scorecard")
_CLOSING_TITLE = C.META.get("closing_title", "Clear. Comprehensive. Actionable.")
_CLOSING_SUB = C.META.get("closing_subtitle", "A baseline to be followed in letter and spirit")

# ------------------------------- palette -----------------------------------
PRIMARY = "1F3864"   # deep navy
ACCENT = "2E75B6"    # blue
TEAL = "2E8B8B"
GREY = "595959"
LIGHTBG = "F4F7FB"
LIGHTBLUE = "DEEAF6"
WHITE = "FFFFFF"
GREEN = "538135"
AMBER = "BF8F00"

# slide size 16:9 (EMU)
SW = 12192000
SH = 6858000
EMU = 914400

A_NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
P_NS = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
R_NS = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'


def esc(t):
    return (str(t).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


def inch(v):
    return int(v * EMU)


# --------------------------- text run / paragraph ---------------------------

def r(text, sz=1800, color="000000", b=False, i=False):
    rpr = '<a:rPr lang="en-US" sz="%d" b="%d" i="%d" dirty="0"><a:solidFill>' \
          '<a:srgbClr val="%s"/></a:solidFill><a:latin typeface="Calibri"/></a:rPr>' \
          % (sz, 1 if b else 0, 1 if i else 0, color)
    return '<a:r>%s<a:t>%s</a:t></a:r>' % (rpr, esc(text))


def para(runs, lvl=0, align="l", bullet=False, sz=1800, space_before=400,
         color=None, bcolor=None):
    bu = '<a:buNone/>'
    if bullet:
        bc = bcolor or ACCENT
        bu = ('<a:buFont typeface="Arial" pitchFamily="34" charset="0"/>'
              '<a:buChar char="\u2022"/>')
        bu = ('<a:buClr><a:srgbClr val="%s"/></a:buClr>'
              '<a:buSzPct val="90000"/>'
              '<a:buFont typeface="Arial"/><a:buChar char="\u2022"/>' % bc)
    ppr = '<a:pPr marL="%d" indent="%d" lvl="%d" algn="%s"><a:spcBef>' \
          '<a:spcPts val="%d"/></a:spcBef>%s</a:pPr>' % (
              (lvl * 320000 + (228600 if bullet else 0)),
              (-228600 if bullet else 0), lvl, align, space_before, bu)
    return '<a:p>%s%s</a:p>' % (ppr, runs)


# ------------------------------- shapes -------------------------------------

def _sp(shape_id, name, x, y, cx, cy, body_xml, fill=None, line=None,
        geom="rect"):
    sppr = '<a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>' \
           '<a:prstGeom prst="%s"><a:avLst/></a:prstGeom>' % (x, y, cx, cy, geom)
    if fill:
        sppr += '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % fill
    else:
        sppr += '<a:noFill/>'
    if line:
        sppr += '<a:ln w="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>' % line
    else:
        sppr += '<a:ln><a:noFill/></a:ln>'
    return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/>'
            '<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr>%s</p:spPr>%s</p:sp>' % (shape_id, name, sppr, body_xml))


def textbox(sid, x, y, cx, cy, paras, fill=None, anchor="t", line=None,
            wrap="square", ins=91440):
    body = ('<p:txBody><a:bodyPr wrap="%s" lIns="%d" tIns="45720" rIns="%d" '
            'bIns="45720" anchor="%s"><a:normAutofit/></a:bodyPr>'
            '<a:lstStyle/>%s</p:txBody>' % (wrap, ins, ins, anchor, "".join(paras)))
    return _sp(sid, "tb%d" % sid, x, y, cx, cy, body, fill=fill, line=line)


def rect(sid, x, y, cx, cy, fill, line=None):
    body = '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>'
    return _sp(sid, "rect%d" % sid, x, y, cx, cy, body, fill=fill, line=line)


# ------------------------------- table --------------------------------------

def table(sid, x, y, cx, headers, rows, col_pcts, fontsz=1100,
          header_fill=PRIMARY, first_col_bold=False, row_h=None):
    n = len(headers)
    colws = [int(cx * p / 100.0) for p in col_pcts]
    colws[-1] = cx - sum(colws[:-1])
    grid = "".join('<a:gridCol w="%d"/>' % w for w in colws)

    def tc(text, bold=False, color="000000", fill=None, align="l"):
        fillxml = ('<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % fill) if fill else '<a:noFill/>'
        run = r(text, sz=fontsz, color=color, b=bold)
        p = ('<a:p><a:pPr algn="%s" marL="0" indent="0"><a:spcBef><a:spcPts val="0"/></a:spcBef>'
             '<a:buNone/></a:pPr>%s</a:p>' % (align, run))
        return ('<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>%s</a:txBody>'
                '<a:tcPr marL="68580" marR="68580" marT="34290" marB="34290" anchor="ctr">%s</a:tcPr></a:tc>'
                % (p, fillxml))

    trs = []
    hh = row_h or inch(0.45)
    hr = '<a:tr h="%d">' % hh
    for h in headers:
        hr += tc(h, bold=True, color=WHITE, fill=header_fill, align="l")
    hr += "</a:tr>"
    trs.append(hr)
    for ri, row in enumerate(rows):
        fill = LIGHTBG if ri % 2 == 1 else WHITE
        tr = '<a:tr h="%d">' % (row_h or inch(0.38))
        for ci, val in enumerate(row):
            b = first_col_bold and ci == 0
            col = PRIMARY if b else "000000"
            tr += tc(val, bold=b, color=col, fill=fill, align="l")
        tr += "</a:tr>"
        trs.append(tr)

    tbl = ('<a:tbl><a:tblPr firstRow="1" bandRow="1"/>'
           '<a:tblGrid>%s</a:tblGrid>%s</a:tbl>' % (grid, "".join(trs)))
    return ('<p:graphicFrame><p:nvGraphicFramePr>'
            '<p:cNvPr id="%d" name="tbl%d"/><p:cNvGraphicFramePr/>'
            '<p:nvPr/></p:nvGraphicFramePr>'
            '<p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            '%s</a:graphicData></a:graphic></p:graphicFrame>'
            % (sid, sid, x, y, cx, inch(0.5), tbl))


# --------------------------- slide assembly ---------------------------------
slides = []  # list of body-shape-xml strings


def slide(shapes_xml):
    spTree = ('<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/>'
              '<p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/>'
              '<a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/>'
              '</a:xfrm></p:grpSpPr>%s</p:spTree>' % shapes_xml)
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<p:sld %s %s %s><p:cSld><p:bg><p:bgPr><a:solidFill>'
           '<a:srgbClr val="%s"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
           '%s</p:cSld><p:clrMapOvr><a:overrideClrMapping '
           'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
           'accent2="accent2" accent3="accent3" accent4="accent4" '
           'accent5="accent5" accent6="accent6" hlink="hlink" '
           'folHlink="folHlink"/></p:clrMapOvr></p:sld>'
           % (A_NS, P_NS, R_NS, WHITE, spTree))
    slides.append(xml)


# header band + footer used on content slides
def header(title, kicker=None, part=None):
    sid = 100
    shapes = []
    # top color band
    shapes.append(rect(2, 0, 0, SW, inch(1.15), PRIMARY))
    # thin accent strip
    shapes.append(rect(3, 0, inch(1.15), SW, inch(0.06), ACCENT))
    # part tag (top-right)
    if part:
        shapes.append(textbox(4, SW - inch(3.2), inch(0.18), inch(3.0), inch(0.4),
                              [para(r(part, sz=1100, color=LIGHTBLUE, b=True),
                                    align="r", bullet=False, space_before=0)],
                              anchor="ctr"))
    # title
    shapes.append(textbox(5, inch(0.5), inch(0.12), inch(9.0), inch(0.95),
                          [para(r(title, sz=2600, color=WHITE, b=True),
                                space_before=0)], anchor="ctr"))
    if kicker:
        shapes.append(textbox(6, inch(0.5), inch(1.28), inch(12.2), inch(0.5),
                              [para(r(kicker, sz=1400, color=ACCENT, b=True, i=True),
                                    space_before=0)], anchor="t"))
    return shapes


def footer():
    return textbox(98, inch(0.5), SH - inch(0.42), inch(12.2), inch(0.32),
                   [para(r("%s  |  %s v%s  |  %s" % (
                       C.META["classification"], C.META["title"],
                       C.META["version"], C.META["date"]),
                       sz=900, color=GREY), space_before=0)], anchor="ctr")


# =============================== SLIDES =====================================

# ---- 1. TITLE ----
def title_slide():
    shapes = []
    shapes.append(rect(2, 0, 0, SW, SH, PRIMARY))
    shapes.append(rect(3, 0, inch(3.55), SW, inch(0.10), ACCENT))
    shapes.append(rect(9, 0, inch(3.70), SW, inch(0.04), TEAL))
    shapes.append(textbox(4, inch(0.8), inch(1.15), SW - inch(1.6), inch(1.4),
                          [para(r(_COVER_TITLE, sz=_TITLE_SZ, color=WHITE, b=True),
                                align="ctr", space_before=0)], anchor="b"))
    shapes.append(textbox(5, inch(0.8), inch(2.55), SW - inch(1.6), inch(0.9),
                          [para(r(_COVER_SUB, sz=3000,
                                  color=LIGHTBLUE, b=True), align="ctr",
                                space_before=0)], anchor="t"))
    shapes.append(textbox(6, inch(0.8), inch(3.95), SW - inch(1.6), inch(0.8),
                          [para(r(C.META["tagline"], sz=1500, color="C9D6EA", i=True),
                                align="ctr", space_before=0)], anchor="t"))
    meta = "Version %s  \u2022  %s  \u2022  Owner: %s  \u2022  %s" % (
        C.META["version"], C.META["status"], C.META["owner"], C.META["date"])
    shapes.append(textbox(7, inch(0.8), inch(5.6), SW - inch(1.6), inch(0.6),
                          [para(r(meta, sz=1100, color="9FB3C8"), align="ctr",
                                space_before=0)], anchor="ctr"))
    slide("".join(shapes))


# ---- generic bullet content slide ----
def bullets_slide(title, kicker, part, items, two_col=False, intro=None,
                  body_sz=1500):
    shapes = header(title, kicker, part)
    sid = 30
    top = inch(2.0) if kicker else inch(1.55)
    paras = []
    if intro:
        paras.append(para(r(intro, sz=body_sz, color=GREY, i=True),
                          space_before=0))
    if not two_col:
        for it in items:
            if isinstance(it, tuple):
                txt, lvl = it
            else:
                txt, lvl = it, 0
            paras.append(para(r(txt, sz=body_sz, color="222222"), lvl=lvl,
                              bullet=True, space_before=500 if lvl == 0 else 200,
                              bcolor=ACCENT if lvl == 0 else TEAL))
        shapes.append(textbox(sid, inch(0.6), top, SW - inch(1.2),
                              SH - top - inch(0.5), paras, anchor="t"))
    else:
        half = (len(items) + 1) // 2
        left = items[:half]
        right = items[half:]

        def colparas(lst):
            ps = []
            for it in lst:
                if isinstance(it, tuple):
                    txt, lvl = it
                else:
                    txt, lvl = it, 0
                ps.append(para(r(txt, sz=body_sz, color="222222"), lvl=lvl,
                               bullet=True, space_before=500 if lvl == 0 else 200,
                               bcolor=ACCENT if lvl == 0 else TEAL))
            return ps
        cw = (SW - inch(1.4)) // 2
        shapes.append(textbox(sid, inch(0.6), top, cw, SH - top - inch(0.5),
                              colparas(left), anchor="t"))
        shapes.append(textbox(sid + 1, inch(0.6) + cw + inch(0.2), top, cw,
                              SH - top - inch(0.5), colparas(right), anchor="t"))
    shapes.append(footer())
    slide("".join(shapes))


# ---- statement slide (big centered text) ----
def statement_slide(title, kicker, part, statement):
    shapes = header(title, kicker, part)
    shapes.append(rect(20, inch(0.9), inch(2.4), SW - inch(1.8), inch(3.2), LIGHTBG,
                       line=(12700, ACCENT)))
    shapes.append(textbox(21, inch(1.3), inch(2.55), SW - inch(2.6), inch(2.9),
                          [para(r(statement, sz=2000, color=PRIMARY, i=True),
                                align="ctr", space_before=0)], anchor="ctr"))
    shapes.append(footer())
    slide("".join(shapes))


# ---- table slide ----
def table_slide(title, kicker, part, headers, rows, col_pcts, fontsz=1100,
                note=None, first_col_bold=True):
    shapes = header(title, kicker, part)
    top = inch(2.0) if kicker else inch(1.55)
    shapes.append(table(40, inch(0.5), top, SW - inch(1.0), headers, rows,
                        col_pcts, fontsz=fontsz, first_col_bold=first_col_bold))
    if note:
        shapes.append(textbox(41, inch(0.5), SH - inch(0.78), SW - inch(1.0),
                              inch(0.34),
                              [para(r(note, sz=950, color=GREY, i=True),
                                    space_before=0)], anchor="ctr"))
    shapes.append(footer())
    slide("".join(shapes))


# ---- domain slide ----
def domain_slide(d, idx):
    title = "%d. %s" % (idx, d["title"])
    shapes = header(title, None, "Part B \u2022 Core Domain %d/12" % idx)
    # objective band
    shapes.append(rect(22, inch(0.5), inch(1.45), SW - inch(1.0), inch(0.95),
                       LIGHTBLUE))
    shapes.append(textbox(23, inch(0.7), inch(1.5), SW - inch(1.4), inch(0.85),
                          [para(r("Objective:  ", sz=1300, color=PRIMARY, b=True) +
                                r(d["objective"], sz=1300, color="222222", i=True),
                                space_before=0)], anchor="ctr"))
    # left: responsibilities (subdomain headers + a couple items)
    top = inch(2.65)
    left_w = inch(7.4)
    lp = [para(r("Key responsibilities", sz=1400, color=ACCENT, b=True),
               space_before=0)]
    for sd in d["subdomains"]:
        lp.append(para(r(sd["name"], sz=1250, color=PRIMARY, b=True), lvl=0,
                       bullet=True, space_before=420, bcolor=PRIMARY))
        for it in sd["items"][:2]:
            lp.append(para(r(it, sz=1100, color="333333"), lvl=1, bullet=True,
                           space_before=160, bcolor=TEAL))
    shapes.append(textbox(24, inch(0.55), top, left_w, SH - top - inch(0.5), lp,
                          anchor="t"))
    # right: KPIs box + cadence
    rx = inch(0.55) + left_w + inch(0.2)
    rw = SW - rx - inch(0.5)
    shapes.append(rect(25, rx, top, rw, inch(2.65), LIGHTBG, line=(9525, ACCENT)))
    kp = [para(r("Metrics that matter", sz=1250, color=ACCENT, b=True),
               space_before=0)]
    for it in d["kpis"][:5]:
        kp.append(para(r(it, sz=1050, color="333333"), bullet=True,
                       space_before=240, bcolor=GREEN))
    shapes.append(textbox(26, rx + inch(0.12), top + inch(0.1), rw - inch(0.24),
                          inch(2.45), kp, anchor="t"))
    # cadence small box
    cy2 = top + inch(2.8)
    shapes.append(rect(27, rx, cy2, rw, SH - cy2 - inch(0.55), PRIMARY))
    shapes.append(textbox(28, rx + inch(0.12), cy2 + inch(0.05), rw - inch(0.24),
                          SH - cy2 - inch(0.62),
                          [para(r("Cadence: ", sz=1000, color=LIGHTBLUE, b=True) +
                                r(d["cadence"], sz=1000, color=WHITE),
                                space_before=0)], anchor="ctr"))
    shapes.append(footer())
    slide("".join(shapes))


# ---- section divider ----
def divider_slide(part_code, part_title):
    shapes = []
    shapes.append(rect(2, 0, 0, SW, SH, PRIMARY))
    shapes.append(rect(3, inch(0.8), inch(2.9), inch(2.4), inch(0.10), ACCENT))
    shapes.append(textbox(4, inch(0.8), inch(2.0), SW - inch(1.6), inch(0.8),
                          [para(r(part_code.upper(), sz=2000, color=ACCENT, b=True),
                                space_before=0)], anchor="b"))
    shapes.append(textbox(5, inch(0.8), inch(3.15), SW - inch(1.6), inch(2.0),
                          [para(r(part_title, sz=3200, color=WHITE, b=True),
                                space_before=0)], anchor="t"))
    slides_count_note = footer()
    shapes.append(slides_count_note)
    slide("".join(shapes))


# =============================== BUILD DECK =================================
title_slide()

# Agenda
agenda = [(("%s \u2014 %s" % (code, title)), 0) for code, title in C.PARTS]
bullets_slide("What's Inside This Playbook", "A single, navigable operating guide for the role",
              "Overview", agenda,
              intro="Six parts take the role from purpose and mandate through the full set of "
                    "responsibilities, the operating model, the success profile and how performance is measured.",
              body_sz=1600)

# ----- PART A -----
divider_slide("Part A", "Role Foundation \u2014 Purpose, Mandate & Positioning")
statement_slide("Role Mission", "The north star for the role", "Part A \u2022 Mission",
                C.ROLE_MISSION)
# purpose & mandate (two col combining a few)
pm = []
for sub, items in C.PURPOSE_MANDATE.items():
    pm.append((sub, 0))
    for it in items[:3]:
        pm.append((it, 1))
bullets_slide("Purpose & Mandate", "Why the role exists and the authority it carries",
              "Part A \u2022 Mandate", pm, two_col=True, body_sz=1200)
# positioning
pos = []
for sub, items in C.ROLE_POSITIONING.items():
    pos.append((sub, 0))
    for it in items:
        pos.append((it, 1))
bullets_slide("Role Positioning", "Reporting, span and the stakeholder ecosystem",
              "Part A \u2022 Positioning", pos, two_col=True, body_sz=1150)

# ---- optional: visual reporting structure (org chart) ----
def org_slide():
    shapes = header("Reporting Structure & Technology Organization",
                    "Where the role reports and how the organization is structured",
                    "Part A \u2022 Organization")
    sid = 60
    shapes.append(textbox(sid, inch(0.5), inch(2.0), SW - inch(1.0), inch(0.46),
        [para(r("Reports to:  ", sz=1100, color=ACCENT, b=True) +
              r(C.ORG_REPORTS_TO, sz=1100, color="DDE6F5"), space_before=0)],
        fill=PRIMARY, anchor="ctr")); sid += 1
    cw = inch(5.4); cx = (SW - cw) // 2
    shapes.append(textbox(sid, cx, inch(2.64), cw, inch(0.62),
        [para(r(C.ORG_TOP, sz=1500, color=WHITE, b=True), align="ctr", space_before=0)],
        fill=ACCENT, anchor="ctr")); sid += 1
    gk = list(C.ORG_GROUPS.keys())
    margin = inch(0.5); gap = inch(0.3)
    colw = (SW - 2 * margin - 2 * gap) // 3
    ytop = inch(3.6); hh = inch(0.5); ph = inch(0.62); pgap = inch(0.12)
    for ci, k in enumerate(gk):
        x = margin + ci * (colw + gap)
        shapes.append(textbox(sid, x, ytop, colw, hh,
            [para(r(k, sz=1150, color=WHITE, b=True), align="ctr", space_before=0)],
            fill=PRIMARY, anchor="ctr")); sid += 1
        for pi, p in enumerate(C.ORG_GROUPS[k]):
            y = ytop + hh + pgap + pi * (ph + pgap)
            shapes.append(textbox(sid, x, y, colw, ph,
                [para(r(p, sz=1050, color="1A2A4A"), align="ctr", space_before=0)],
                fill="EAF0FB", line=(9525, "9DB3D8"), anchor="ctr")); sid += 1
    shapes.append(textbox(sid, inch(0.5), SH - inch(0.92), SW - inch(1.0), inch(0.5),
        [para(r(C.ORG_DOTTED, sz=900, color=GREY, i=True), space_before=0)], anchor="t"))
    shapes.append(footer())
    slide("".join(shapes))

if getattr(C, "ORG_GROUPS", None):
    org_slide()
if getattr(C, "RESOURCES_ROWS", None):
    table_slide("Resources & Investment Envelope",
                "The people, budget and estate within the role's control",
                "Part A \u2022 Resources", C.RESOURCES_COLUMNS, C.RESOURCES_ROWS,
                [22, 46, 32], fontsz=1050, note=C.RESOURCES_NOTE)

# ----- PART B -----
divider_slide("Part B", "Core Functional Domains \u2014 End-to-End Responsibilities")
# domains at a glance (table 12 rows, 2 cols id/title + objective short)
glance_rows = [["%d" % int(d["id"][1:]), d["title"]] for d in C.DOMAINS]
table_slide("The 12 Core Domains at a Glance",
            "The complete remit \u2014 each detailed on its own slide",
            "Part B \u2022 Map", ["#", "Functional Domain"], glance_rows,
            [6, 94], fontsz=1250, first_col_bold=True)
for i, d in enumerate(C.DOMAINS, start=1):
    domain_slide(d, i)

# ----- PART C -----
divider_slide("Part C", "Operating Model, Governance, RACI & Cadence")
om = []
for sub, items in C.OPERATING_MODEL.items():
    om.append((sub, 0))
    for it in items:
        om.append((it, 1))
bullets_slide(C.META.get("operating_model_title", "Operating Model"),
              C.META.get("operating_model_kicker", "How the function is structured to deliver"),
              "Part C \u2022 Operating Model", om, two_col=True, body_sz=1150)
table_slide("Decision Rights \u2014 RACI", "Who is Responsible, Accountable, Consulted, Informed",
            "Part C \u2022 RACI", C.RACI_COLUMNS, C.RACI_ROWS,
            [30, 14, 14, 16, 14, 12], fontsz=1000, note=C.RACI_LEGEND)
table_slide("Governance Cadence Calendar", "The operating rhythm across the year",
            "Part C \u2022 Cadence", C.CADENCE_COLUMNS, C.CADENCE_ROWS,
            [13, 33, 28, 26], fontsz=1050)

# ----- PART D -----
divider_slide("Part D", "Competencies & Success Profile")
comp = []
for sub, items in C.COMPETENCIES.items():
    comp.append((sub, 0))
    for it in items:
        comp.append((it, 1))
bullets_slide("Competencies & Success Profile", "What great looks like in the role",
              "Part D \u2022 Capability", comp, two_col=True, body_sz=1150,
              intro=C.PROFICIENCY_NOTE)

# ----- PART E -----
divider_slide("Part E", "Performance, Accountability & 30-60-90 Onboarding")
table_slide(_SCORECARD_TITLE, "How the role's impact is measured",
            "Part E \u2022 Scorecard", C.SCORECARD_COLUMNS, C.SCORECARD_ROWS,
            [22, 54, 24], fontsz=1100)
plan = []
for phase, items in C.PLAN_30_60_90.items():
    plan.append((phase, 0))
    for it in items:
        plan.append((it, 1))
bullets_slide("First 30-60-90 Day Plan", "Listen & learn, diagnose & align, plan & mobilize",
              "Part E \u2022 Onboarding", plan, two_col=True, body_sz=1150)

# ----- PART F -----
divider_slide("Part F", "Appendices \u2014 Do's & Don'ts, Glossary, Templates")
dd_rows = []
maxlen = max(len(C.DOS_DONTS["Do"]), len(C.DOS_DONTS["Don't"]))
for i in range(maxlen):
    dd_rows.append([
        C.DOS_DONTS["Do"][i] if i < len(C.DOS_DONTS["Do"]) else "",
        C.DOS_DONTS["Don't"][i] if i < len(C.DOS_DONTS["Don't"]) else "",
    ])
table_slide("Do's and Don'ts", "Operating principles for the role",
            "Part F \u2022 Principles", ["Do", "Don't"], dd_rows, [50, 50],
            fontsz=1150, first_col_bold=False)
tmpl = [(t, 0) for t in C.TEMPLATES]
bullets_slide("Toolkit & Templates Library", "The artifacts that make the playbook operational",
              "Part F \u2022 Toolkit", tmpl, two_col=True, body_sz=1300)

# ----- CLOSING -----
def closing_slide():
    shapes = []
    shapes.append(rect(2, 0, 0, SW, SH, PRIMARY))
    shapes.append(rect(3, inch(4.4), inch(3.5), inch(4.5), inch(0.08), ACCENT))
    shapes.append(textbox(4, inch(0.8), inch(2.1), SW - inch(1.6), inch(1.3),
                          [para(r(_CLOSING_TITLE, sz=3600, color=WHITE,
                                  b=True), align="ctr", space_before=0)], anchor="b"))
    shapes.append(textbox(5, inch(0.8), inch(3.75), SW - inch(1.6), inch(1.4),
                          [para(r(_CLOSING_SUB,
                                  sz=1600, color=LIGHTBLUE, i=True), align="ctr",
                                space_before=0)], anchor="t"))
    shapes.append(textbox(6, inch(0.8), inch(5.4), SW - inch(1.6), inch(0.5),
                          [para(r("%s v%s \u2014 %s" % (C.META["title"], C.META["version"],
                                  C.META["date"]), sz=1100, color="9FB3C8"),
                                align="ctr", space_before=0)], anchor="ctr"))
    slide("".join(shapes))
closing_slide()

# ============================ PACKAGE PARTS =================================
N = len(slides)

# ---- theme1.xml (minimal valid) ----
def theme_color(name, val):
    return '<a:%s><a:srgbClr val="%s"/></a:%s>' % (name, val, name)

theme_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<a:theme %s name="HR Playbook">'
    '<a:themeElements><a:clrScheme name="HR">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="1F3864"/></a:dk2>'
    '<a:lt2><a:srgbClr val="DEEAF6"/></a:lt2>'
    '<a:accent1><a:srgbClr val="2E75B6"/></a:accent1>'
    '<a:accent2><a:srgbClr val="2E8B8B"/></a:accent2>'
    '<a:accent3><a:srgbClr val="538135"/></a:accent3>'
    '<a:accent4><a:srgbClr val="BF8F00"/></a:accent4>'
    '<a:accent5><a:srgbClr val="9FB3C8"/></a:accent5>'
    '<a:accent6><a:srgbClr val="C00000"/></a:accent6>'
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>'
    '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
    '</a:clrScheme>'
    '<a:fontScheme name="HR">'
    '<a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
    '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>'
    '</a:fontScheme>'
    '<a:fmtScheme name="HR">'
    '<a:fillStyleLst>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '</a:fillStyleLst>'
    '<a:lnStyleLst>'
    '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
    '<a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
    '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
    '</a:lnStyleLst>'
    '<a:effectStyleLst>'
    '<a:effectStyle><a:effectLst/></a:effectStyle>'
    '<a:effectStyle><a:effectLst/></a:effectStyle>'
    '<a:effectStyle><a:effectLst/></a:effectStyle>'
    '</a:effectStyleLst>'
    '<a:bgFillStyleLst>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '</a:bgFillStyleLst>'
    '</a:fmtScheme>'
    '</a:themeElements></a:theme>' % A_NS)

# ---- slide master ----
master_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldMaster %s %s %s>'
    '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
    '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    '</p:spTree></p:cSld>'
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
    'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
    'accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
    '</p:sldMaster>' % (A_NS, P_NS, R_NS))

master_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
    '</Relationships>')

# ---- slide layout (blank) ----
layout_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldLayout %s %s %s type="blank" preserve="1">'
    '<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
    '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/>'
    '<a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm>'
    '</p:grpSpPr></p:spTree></p:cSld>'
    '<p:clrMapOvr><a:overrideClrMapping bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" '
    'accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" '
    'accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>'
    '</p:sldLayout>' % (A_NS, P_NS, R_NS))

layout_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
    '</Relationships>')

# ---- presentation.xml ----
sldid = "".join('<p:sldId id="%d" r:id="rId%d"/>' % (256 + i, i + 2)
                for i in range(N))
presentation_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:presentation %s %s %s saveSubsetFonts="1">'
    '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
    '<p:sldIdLst>%s</p:sldIdLst>'
    '<p:sldSz cx="%d" cy="%d" type="screen16x9"/>'
    '<p:notesSz cx="%d" cy="%d"/>'
    '</p:presentation>' % (A_NS, P_NS, R_NS, sldid, SW, SH, SH, SW))

pres_rel_items = ['<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>']
for i in range(N):
    pres_rel_items.append(
        '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide%d.xml"/>'
        % (i + 2, i + 1))
pres_rel_items.append(
    '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>' % (N + 2))
pres_rel_items.append(
    '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>' % (N + 3))
presentation_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + "".join(pres_rel_items) + '</Relationships>')

presprops_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:presentationPr %s %s/>' % (A_NS, P_NS))

# slide rels (each slide -> layout)
slide_rel = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
    '</Relationships>')

# ---- content types ----
ct_overrides = [
    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
    '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>',
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
    '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
]
for i in range(N):
    ct_overrides.append(
        '<Override PartName="/ppt/slides/slide%d.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' % (i + 1))
content_types = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    + "".join(ct_overrides) + '</Types>')

root_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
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
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
    '<Application>Kiro Playbook Generator</Application>'
    '<Slides>%d</Slides><Company>%s</Company>'
    '</Properties>' % (N, esc(_COMPANY)))

# ------------------------------ write zip ----------------------------------
OUT = _FILEBASE + ".pptx"
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", content_types)
    z.writestr("_rels/.rels", root_rels)
    z.writestr("ppt/presentation.xml", presentation_xml)
    z.writestr("ppt/_rels/presentation.xml.rels", presentation_rels)
    z.writestr("ppt/presProps.xml", presprops_xml)
    z.writestr("ppt/theme/theme1.xml", theme_xml)
    z.writestr("ppt/slideMasters/slideMaster1.xml", master_xml)
    z.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", master_rels)
    z.writestr("ppt/slideLayouts/slideLayout1.xml", layout_xml)
    z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", layout_rels)
    for i, s in enumerate(slides):
        z.writestr("ppt/slides/slide%d.xml" % (i + 1), s)
        z.writestr("ppt/slides/_rels/slide%d.xml.rels" % (i + 1), slide_rel)
    z.writestr("docProps/core.xml", core_xml)
    z.writestr("docProps/app.xml", app_xml)

print("Wrote", OUT, "with", N, "slides")
