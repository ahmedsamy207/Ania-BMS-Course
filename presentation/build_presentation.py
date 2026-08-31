#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build the BMS course presentation from Presentation_Template.pptx.

Reuses the template's own slide parts (title slide with its background art,
content-slide chrome: logo, orange rules, tag box, headline box, footer,
slide-number field) and adds styled content from content.py.
"""
import copy
import os
import sys

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from content import (SLIDES, TITLE, ORANGE, ORANGE2, NAVY, NAVY2, GRAYTAG,
                     GRAYMU, GRAYL, MUTE, CARDGR, CX0, CX1, CT0, CT1, CW,
                     COL_GAP, COLW, COL1X, COL2X)

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(HERE, "assets")
TEMPLATE = os.path.join(HERE, "..", "Presentation_Template.pptx")
OUT = os.path.join(HERE, "..", "BMS-Course-Presentation-AVESTA.pptx")

EMU_IN = 914400

# ------------------------------------------------------------------ text metrics (inch)
def est_text_height(runs_by_line, width_in, default_size):
    """Rough height of wrapped text. runs_by_line: list of list-of-runs."""
    lines = 0
    for runs in runs_by_line:
        text = "".join(t for t, _ in runs)
        size = max([st.get("size", default_size) for _, st in runs] or [default_size])
        cpl = max(int(width_in / (size * 0.0082)), 8)          # chars per line
        # sub/sup runs are shorter visually; count them at 60%
        n = 0
        for t, st in runs:
            n += len(t) * (0.62 if (st.get("sub") or st.get("sup")) else 1.0)
        lines += max(1, int(n / cpl) + (1 if n % cpl else 0))
    return lines


def rgb(hexstr):
    return RGBColor.from_string(hexstr)


# ------------------------------------------------------------------ low-level run styling
def style_run(run, st, default_size, default_color=NAVY, default_bold=False, font_name=None):
    run.font.size = Pt(st.get("size", default_size))
    run.font.bold = st.get("bold", default_bold)
    run.font.italic = st.get("italic", False)
    run.font.color.rgb = rgb(st.get("color", default_color))
    if font_name:
        run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    if st.get("sup"):
        rPr.set("baseline", "30000")
    elif st.get("sub"):
        rPr.set("baseline", "-25000")
    if st.get("spc"):
        rPr.set("spc", str(st["spc"]))


def set_bullet(par, level, scale=1.0):
    """OOXML bullet: orange dot for L0, muted dash for L1, hanging indent."""
    pPr = par._p.get_or_add_pPr()
    marL, indent = (228600, -228600) if level == 0 else (571500, -228600)
    pPr.set("marL", str(int(marL)))
    pPr.set("indent", str(int(indent)))
    for tag in ("a:buClr", "a:buFont", "a:buChar", "a:buNone", "a:buSzPct"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    buClr = pPr.makeelement(qn("a:buClr"), {})
    srgb = pPr.makeelement(qn("a:srgbClr"), {"val": ORANGE if level == 0 else MUTE})
    buClr.append(srgb)
    pPr.append(buClr)
    if level == 1:
        buSz = pPr.makeelement(qn("a:buSzPct"), {"val": "80000"})
        pPr.append(buSz)
    buFont = pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"})
    pPr.append(buFont)
    buChar = pPr.makeelement(qn("a:buChar"), {"char": "\u2022" if level == 0 else "\u2013"})
    pPr.append(buChar)


def no_bullet(par):
    pPr = par._p.get_or_add_pPr()
    for tag in ("a:buClr", "a:buFont", "a:buChar", "a:buNone"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    pPr.append(pPr.makeelement(qn("a:buNone"), {}))


def fill_para(par, runs, default_size, default_color=NAVY, scale=1.0,
              align=PP_ALIGN.LEFT, space_after=6, line_spacing=1.06,
              default_bold=False, font_name=None):
    par.alignment = align
    if line_spacing:
        par.line_spacing = line_spacing
    par.space_after = Pt(space_after)
    for text, st in runs:
        st2 = dict(st)
        if "size" in st2:
            st2["size"] = st2["size"] * scale
        run = par.add_run()
        run.text = text
        style_run(run, st2, default_size * scale, default_color, default_bold, font_name)


# ------------------------------------------------------------------ slide cloning
def clone_slide(prs, src):
    dest = prs.slides.add_slide(src.slide_layout)
    for sp in list(dest.shapes):
        sp._element.getparent().remove(sp._element)
    rel_map = {}
    for rId, rel in src.part.rels.items():
        if rel.reltype == RT.IMAGE:
            rel_map[rId] = dest.part.relate_to(rel.target_part, RT.IMAGE)
    for sp in src.shapes:
        dest.shapes._spTree.append(copy.deepcopy(sp._element))
    for el in dest._element.iter():
        for attr in (qn("r:embed"), qn("r:link")):
            v = el.get(attr)
            if v in rel_map:
                el.set(attr, rel_map[v])
    return dest


def delete_slide(prs, index):
    xml_slides = prs.slides._sldIdLst
    slide_el = list(xml_slides)[index]
    rId = slide_el.get(qn("r:id"))
    prs.part.drop_rel(rId)
    xml_slides.remove(slide_el)


def shape_by_name(slide, name):
    def walk(shapes):
        for sp in shapes:
            if sp.name == name:
                return sp
            if sp.shape_type == 6:  # group
                hit = walk(sp.shapes)
                if hit is not None:
                    return hit
        return None
    return walk(slide.shapes)


def replace_box_text(shape, new_text, size_pt=None):
    """Replace all text of a template text box, keeping the first run's style."""
    txBody = shape.text_frame._txBody
    paras = txBody.findall(qn("a:p"))
    first = paras[0]
    runs = first.findall(qn("a:r"))
    # find first <a:t>
    if runs:
        ts = runs[0].findall(qn("a:t"))
        ts[0].text = new_text
        for r in runs[1:]:
            first.remove(r)
        for junk in first.findall(qn("a:br")):
            first.remove(junk)
        if size_pt:
            rPr = runs[0].find(qn("a:rPr"))
            if rPr is not None:
                rPr.set("sz", str(int(size_pt * 100)))
            endPr = first.find(qn("a:endParaRPr"))
            if endPr is not None:
                endPr.set("sz", str(int(size_pt * 100)))
    for p in paras[1:]:
        txBody.remove(p)


# ------------------------------------------------------------------ content builders
def add_textbox(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    return tb


def add_bullets_block(slide, items, x, y, w, scale=1.0, default_size=15.0,
                      space_l0=7, space_l1=4):
    lines = []
    for level, runs in items:
        lines.append(runs)
    nlines = est_text_height(lines, w - 0.3, default_size * scale)
    h = max(0.4, nlines * (default_size * scale * 1.3) / 72.0 + 0.15)
    tb = add_textbox(slide, x, y, w, h)
    first = True
    for level, runs in items:
        par = tb.text_frame.paragraphs[0] if first else tb.text_frame.add_paragraph()
        first = False
        size = default_size * (1.0 if level == 0 else 0.88)
        fill_para(par, runs, size, scale=scale,
                  space_after=(space_l0 if level == 0 else space_l1))
        set_bullet(par, level, scale)
    return y + h


def add_para_block(slide, runs, x, y, w, size=13.0, color=NAVY, italic=False,
                   align=PP_ALIGN.LEFT, scale=1.0, space_after=4):
    runs2 = [(t, st) for t, st in runs]
    nlines = est_text_height([runs2], w, size * scale)
    h = max(0.28, nlines * (size * scale * 1.25) / 72.0 + 0.1)
    tb = add_textbox(slide, x, y, w, h)
    par = tb.text_frame.paragraphs[0]
    st_runs = [(t, {**st, "italic": st.get("italic", italic)}) for t, st in runs2]
    fill_para(par, st_runs, size, default_color=color, scale=scale,
              align=align, space_after=space_after)
    no_bullet(par)
    return y + h


def add_card(slide, title, body_runs, who_runs, x, y, w, h=None, scale=1.0):
    pad = 0.22
    inner_w = w - 2 * pad - 0.09
    sizes = [st.get("size", 14.5) for _, st in body_runs] or [14.5]
    bs = max(sizes) * scale
    nlines = est_text_height([body_runs], inner_w, bs)
    body_h = nlines * (bs * 1.32) / 72.0
    title_h = 0.34 if title else 0.0
    who_h = 0.3 if who_runs else 0.0
    if h is None:
        h = pad + title_h + 0.08 + body_h + who_h + pad * 0.9
    # main rect
    rect = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y),
                                  Inches(w), Inches(h))
    rect.adjustments[0] = 0.045
    rect.fill.solid()
    rect.fill.fore_color.rgb = rgb(CARDGR)
    rect.line.fill.background()
    rect.shadow.inherit = False
    # accent bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y + 0.12),
                                 Inches(0.07), Inches(h - 0.24))
    bar.fill.solid()
    bar.fill.fore_color.rgb = rgb(ORANGE)
    bar.line.fill.background()
    bar.shadow.inherit = False
    # text
    tx = x + pad + 0.07
    ty = y + pad
    if title:
        tb = add_textbox(slide, tx, ty, inner_w, title_h)
        par = tb.text_frame.paragraphs[0]
        fill_para(par, [(title, {"bold": True, "color": ORANGE})], 12.5 * scale,
                  space_after=0, font_name=None)
        no_bullet(par)
        for r in par.runs:
            r._r.get_or_add_rPr().set("spc", "160")
        ty += title_h + 0.08
    tb = add_textbox(slide, tx, ty, inner_w, body_h + 0.05)
    # body may contain \n -> multiple paragraphs
    par = None
    first = True
    for seg in body_runs:
        text, st = seg
        parts = text.split("\n")
        for i, part in enumerate(parts):
            if i > 0 or not first:
                par = tb.text_frame.add_paragraph()
                no_bullet(par)
            elif par is None:
                par = tb.text_frame.paragraphs[0]
                no_bullet(par)
            if part == "" and i < len(parts) - 1:
                continue
            r = par.add_run()
            r.text = part
            style_run(r, st, 14.5 * scale)
            if i < len(parts) - 1:
                par.space_after = Pt(4)
        first = False
    if who_runs:
        tb = add_textbox(slide, tx, y + h - who_h - pad * 0.55, inner_w, who_h)
        par = tb.text_frame.paragraphs[0]
        fill_para(par, who_runs, 12 * scale, space_after=0, align=PP_ALIGN.LEFT)
        no_bullet(par)
    return y + h


def set_cell_border_bottom(cell, color="D9D9D9", w_pt=0.75):
    tcPr = cell._tc.get_or_add_tcPr()
    for el in tcPr.findall(qn("a:lnB")):
        tcPr.remove(el)
    lnB = tcPr.makeelement(qn("a:lnB"), {"w": str(int(w_pt * 12700)), "cap": "flat"})
    fill = lnB.makeelement(qn("a:solidFill"), {})
    clr = fill.makeelement(qn("a:srgbClr"), {"val": color})
    fill.append(clr)
    lnB.append(fill)
    # lnB must be first among ln* elements; append is fine as only lnB present
    tcPr.insert(0, lnB)


def add_table_block(slide, spec, x, y, w, scale=1.0):
    title = spec.get("title")
    ty = y
    if title:
        nlines = est_text_height([[(title, {})]], w, 12.5 * scale)
        th = nlines * 0.22 + 0.06
        tb = add_textbox(slide, x, ty, w, th + 0.05)
        par = tb.text_frame.paragraphs[0]
        fill_para(par, [(title, {"bold": True, "color": ORANGE})], 12.5 * scale, space_after=0)
        no_bullet(par)
        ty += th + 0.14
    rows_data = spec["rows"]
    header = spec["header"]
    n_rows = len(rows_data) + 1
    n_cols = len(header)
    widths = spec["widths"]
    total_w = sum(widths)
    widths = [wi * min(1.0, w / total_w) for wi in widths]
    row_h = 0.35
    gt = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(ty),
                                Inches(sum(widths)), Inches(row_h * n_rows))
    table = gt.table
    # kill built-in style banding -> use explicit fills
    tbl = table._tbl
    tblPr = tbl.find(qn("a:tblPr"))
    if tblPr is not None:
        tblPr.set("firstRow", "0")
        tblPr.set("bandRow", "0")
        styleId = tblPr.find(qn("a:tableStyleId"))
        if styleId is not None:
            styleId.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # No style, no grid
    for i, wi in enumerate(widths):
        table.columns[i].width = Inches(wi)
    for r in range(n_rows):
        table.rows[r].height = Inches(row_h)
    def put(r, c, text, bold, color, fill, size=12.0):
        cell = table.cell(r, c)
        cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(fill)
        cell.margin_left = Inches(0.09)
        cell.margin_right = Inches(0.06)
        cell.margin_top = Inches(0.02)
        cell.margin_bottom = Inches(0.02)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf = cell.text_frame
        tf.word_wrap = True
        par = tf.paragraphs[0]
        par.alignment = PP_ALIGN.LEFT if c == 0 else PP_ALIGN.CENTER
        run = par.add_run()
        run.text = text
        run.font.size = Pt(size * scale)
        run.font.bold = bold
        run.font.color.rgb = rgb(color)
        set_cell_border_bottom(cell)
    for c, htxt in enumerate(header):
        put(0, c, htxt, True, "FFFFFF", NAVY, size=12.5)
    for r, row in enumerate(rows_data, start=1):
        fill = CARDGR if r % 2 == 1 else "FFFFFF"
        for c, val in enumerate(row):
            put(r, c, val, c == 0 and len(row) <= 3, NAVY, fill, size=11.5)
    return ty + row_h * n_rows + 0.1


def add_image_block(slide, spec, x, y, w, max_h=None, scale=1.0):
    from PIL import Image
    path = os.path.join(ASSETS, spec["path"])
    im = Image.open(path)
    aspect = im.size[1] / im.size[0]
    iw = w
    ih = iw * aspect
    room = (max_h if max_h else (CT1 - y - 0.3)) 
    if ih > room:
        ih = room
        iw = ih / aspect
        x = x + (w - iw) / 2
    slide.shapes.add_picture(path, Inches(x), Inches(y), Inches(iw), Inches(ih))
    cap = spec.get("caption")
    cy = y + ih + 0.08
    if cap:
        tb = add_textbox(slide, x + max(0, (w - iw) / 2), cy, min(w, iw), 0.3)
        par = tb.text_frame.paragraphs[0]
        fill_para(par, [(cap, {"size": 9.5, "color": MUTE, "italic": True})],
                  9.5, align=PP_ALIGN.CENTER, space_after=0)
        no_bullet(par)
    return cy + 0.35


def render_blocks(slide, blocks, x, w, y0=CT0, max_y=CT1, report=None, slide_no=None):
    y = y0
    for blk in blocks:
        kind = blk[0]
        if kind == "bullets":
            y = add_bullets_block(slide, blk[1], x, y + 0.06, w)
        elif kind == "para":
            y = add_para_block(slide, blk[1], x, y, w)
        elif kind == "note":
            y = add_para_block(slide, blk[1], x, y + 0.06, w, size=11.0)
        elif kind == "gap":
            y += blk[1] / 72.0
        elif kind == "card":
            spec = blk[1]
            y = add_card(slide, spec.get("title"), spec["body"], spec.get("who"),
                         x, y + 0.08, w)
        elif kind == "table":
            y = add_table_block(slide, blk[1], x, y + 0.04, w)
        elif kind == "image":
            y = add_image_block(slide, blk[1], x, y + 0.05, w, max_h=max_y - y - 0.3)
        else:
            raise ValueError(f"unknown block {kind}")
    if y > max_y + 0.02 and report is not None:
        report.append(f"slide {slide_no}: content overflows to y={y:.2f} (limit {max_y})")
    return y


# ------------------------------------------------------------------ dividers & closing
def blank_slide(prs):
    layout = prs.slide_masters[0].slide_layouts[6]  # 'Leeg' (empty)
    slide = prs.slides.add_slide(layout)
    for sp in list(slide.shapes):
        sp._element.getparent().remove(sp._element)
    return slide


def add_divider(prs, part, title, subtitle, foot, slide_no, silent=False):
    slide = blank_slide(prs)
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg.fill.solid(); bg.fill.fore_color.rgb = rgb(NAVY2)
    bg.line.fill.background(); bg.shadow.inherit = False
    # orange vertical accent
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.92), Inches(2.42),
                                 Inches(0.09), Inches(2.18))
    bar.fill.solid(); bar.fill.fore_color.rgb = rgb(ORANGE)
    bar.line.fill.background(); bar.shadow.inherit = False
    # part label
    tb = add_textbox(slide, 1.28, 2.34, 8.0, 0.4)
    par = tb.text_frame.paragraphs[0]
    fill_para(par, [(part, {"bold": True, "color": ORANGE})], 15, space_after=0,
              font_name="Azeret Mono")
    no_bullet(par)
    for r in par.runs:
        r._r.get_or_add_rPr().set("spc", "420")
    # big title
    tsize = 54 if len(title) <= 32 else 46
    tb = add_textbox(slide, 1.26, 2.78, 11.2, 1.3)
    par = tb.text_frame.paragraphs[0]
    fill_para(par, [(title, {"bold": True, "color": "FFFFFF"})], tsize, space_after=0,
              font_name="Barlow Condensed", line_spacing=0.95)
    no_bullet(par)
    # subtitle
    tb = add_textbox(slide, 1.28, 4.14, 9.6, 0.9)
    par = tb.text_frame.paragraphs[0]
    fill_para(par, [(subtitle, {"color": GRAYL})], 16.5, space_after=0,
              line_spacing=1.15)
    no_bullet(par)
    # foot line (video links)
    if foot:
        tb = add_textbox(slide, 1.28, 5.62, 10.5, 0.35)
        par = tb.text_frame.paragraphs[0]
        fill_para(par, [(foot, {"color": GRAYMU})], 11, space_after=0,
                  font_name="Azeret Mono")
        no_bullet(par)
    add_notes(slide, silent)
    return slide


def add_closing(prs, title, subtitle, foot):
    slide = blank_slide(prs)
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg.fill.solid(); bg.fill.fore_color.rgb = rgb(NAVY2)
    bg.line.fill.background(); bg.shadow.inherit = False
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.92), Inches(2.62),
                                 Inches(0.09), Inches(1.7))
    bar.fill.solid(); bar.fill.fore_color.rgb = rgb(ORANGE)
    bar.line.fill.background(); bar.shadow.inherit = False
    tb = add_textbox(slide, 1.26, 2.56, 11.0, 1.25)
    par = tb.text_frame.paragraphs[0]
    fill_para(par, [(title, {"bold": True, "color": "FFFFFF"})], 60, space_after=0,
              font_name="Barlow Condensed", line_spacing=0.95)
    no_bullet(par)
    tb = add_textbox(slide, 1.28, 3.92, 9.6, 0.6)
    par = tb.text_frame.paragraphs[0]
    fill_para(par, [(subtitle, {"color": GRAYL})], 20, space_after=0)
    no_bullet(par)
    if foot:
        tb = add_textbox(slide, 1.28, 5.62, 10.5, 0.35)
        par = tb.text_frame.paragraphs[0]
        fill_para(par, [(foot, {"color": GRAYMU})], 11, space_after=0,
                  font_name="Azeret Mono")
        no_bullet(par)
    return slide


def add_notes(slide, text_or_flag):
    if isinstance(text_or_flag, str) and text_or_flag:
        slide.notes_slide.notes_text_frame.text = text_or_flag


# ------------------------------------------------------------------ agenda cards
def add_agenda_cards(slide, cards, report, slide_no):
    y0 = CT0 + 0.12
    h = 3.9
    gap = 0.5
    w = (CW - gap) / 2
    for i, card in enumerate(cards):
        x = CX0 + i * (w + gap)
        rect = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y0),
                                      Inches(w), Inches(h))
        rect.adjustments[0] = 0.035
        rect.fill.solid(); rect.fill.fore_color.rgb = rgb("FFFFFF")
        rect.line.color.rgb = rgb(GRAYMU); rect.line.width = Pt(1.0)
        rect.shadow.inherit = False
        topbar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y0),
                                        Inches(w), Inches(0.14))
        topbar.fill.solid(); topbar.fill.fore_color.rgb = rgb(ORANGE)
        topbar.line.fill.background(); topbar.shadow.inherit = False
        pad = 0.3
        # badge
        tb = add_textbox(slide, x + pad, y0 + 0.34, w - 2 * pad, 0.32)
        par = tb.text_frame.paragraphs[0]
        fill_para(par, [(card["badge"], {"bold": True, "color": ORANGE})], 13,
                  space_after=0, font_name="Azeret Mono")
        no_bullet(par)
        for r in par.runs:
            r._r.get_or_add_rPr().set("spc", "320")
        # title
        tb = add_textbox(slide, x + pad, y0 + 0.66, w - 2 * pad, 0.75)
        par = tb.text_frame.paragraphs[0]
        fill_para(par, [(card["title"], {"bold": True, "color": NAVY})], 25,
                  space_after=0, font_name="Barlow Condensed", line_spacing=1.0)
        no_bullet(par)
        # items
        tb = add_textbox(slide, x + pad, y0 + 1.52, w - 2 * pad, h - 1.7)
        first = True
        for item in card["items"]:
            par = tb.text_frame.paragraphs[0] if first else tb.text_frame.add_paragraph()
            first = False
            fill_para(par, [(item, {"color": NAVY})], 13.5, space_after=7, line_spacing=1.05)
            set_bullet(par, 0)


def add_cards3(slide, cards, report, slide_no):
    y0 = CT0 + 0.10
    h = 2.6
    gap = 0.42
    w = (CW - 2 * gap) / 3
    for i, card in enumerate(cards):
        x = CX0 + i * (w + gap)
        rect = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y0),
                                      Inches(w), Inches(h))
        rect.adjustments[0] = 0.05
        rect.fill.solid(); rect.fill.fore_color.rgb = rgb(CARDGR)
        rect.line.fill.background(); rect.shadow.inherit = False
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y0 + 0.10),
                                     Inches(0.07), Inches(h - 0.20))
        bar.fill.solid(); bar.fill.fore_color.rgb = rgb(ORANGE)
        bar.line.fill.background(); bar.shadow.inherit = False
        pad = 0.24
        tb = add_textbox(slide, x + pad + 0.07, y0 + 0.18, w - 2 * pad, 0.4)
        par = tb.text_frame.paragraphs[0]
        fill_para(par, [(card["title"], {"bold": True, "color": NAVY})], 19,
                  space_after=0, font_name="Barlow Condensed")
        no_bullet(par)
        tb = add_textbox(slide, x + pad + 0.07, y0 + 0.72, w - 2 * pad, h - 0.9)
        first = True
        for text, strong in card["lines"]:
            par = tb.text_frame.paragraphs[0] if first else tb.text_frame.add_paragraph()
            first = False
            st = {"color": NAVY}
            if strong:
                st.update({"bold": True, "color": ORANGE})
            fill_para(par, [(text, st)], 12.5 if strong else 11, space_after=3.5,
                      line_spacing=1.02)
            no_bullet(par)
    return y0 + h


def add_bottom_strip(slide, runs):
    y = CT1 - 0.70
    rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(CX0), Inches(y),
                                  Inches(CW), Inches(0.60))
    rect.fill.solid(); rect.fill.fore_color.rgb = rgb(GRAYTAG)
    rect.line.fill.background(); rect.shadow.inherit = False
    tb = add_textbox(slide, CX0 + 0.25, y + 0.09, CW - 0.5, 0.44)
    par = tb.text_frame.paragraphs[0]
    fill_para(par, runs, 12.5, space_after=0)
    no_bullet(par)


# ------------------------------------------------------------------ main
def main():
    prs = Presentation(TEMPLATE)
    report = []

    # ---- edit title slide (template slide 1)
    s1 = prs.slides[0]
    replace_box_text(shape_by_name(s1, "TextBox 7"), TITLE["purpose"])
    replace_box_text(shape_by_name(s1, "TextBox 8"), TITLE["date"])
    replace_box_text(shape_by_name(s1, "TextBox 9"), TITLE["project"],
                     size_pt=TITLE["project_size"] / 100)

    proto = prs.slides[2]   # template content slide (slide 3)
    slide_no = 2            # title = 1
    for spec in SLIDES:
        kind = spec["kind"]
        if kind == "divider":
            add_divider(prs, spec["part"], spec["title"], spec["subtitle"],
                        spec.get("foot"), slide_no)
            slide_no += 1
            continue
        if kind == "closing":
            add_closing(prs, spec["title"], spec["subtitle"], spec.get("foot"))
            slide_no += 1
            continue

        slide = clone_slide(prs, proto)
        # headline + tag
        head_len = len(spec["headline"])
        replace_box_text(shape_by_name(slide, "Tekstvak 10"), spec["headline"],
                         size_pt=40 if head_len > 47 else None)
        tag = spec["tag"]
        replace_box_text(shape_by_name(slide, "Tekstvak 19"), tag,
                         size_pt=19 if len(tag) > 26 else None)
        # drop the demo content placeholder, keep chrome (logo/lines/footer/slidenum)
        ph = shape_by_name(slide, "Content Placeholder 5")
        if ph is not None:
            ph._element.getparent().remove(ph._element)

        if spec.get("cards"):
            add_agenda_cards(slide, spec["cards"], report, slide_no)
            if spec.get("bottom_note"):
                add_para_block(slide, spec["bottom_note"], CX0, CT1 - 0.62, CW, size=11)
        elif spec.get("cards3"):
            y_cards = add_cards3(slide, spec["cards3"], report, slide_no)
            if spec.get("left"):
                render_blocks(slide, spec["left"], CX0, CW, y0=y_cards + 0.22,
                              max_y=CT1 - 0.75, report=report, slide_no=slide_no)
            if spec.get("bottom_strip"):
                add_bottom_strip(slide, spec["bottom_strip"])
        else:
            if "left" in spec and "right" in spec:
                render_blocks(slide, spec["left"], COL1X, COLW,
                              report=report, slide_no=slide_no)
                render_blocks(slide, spec["right"], COL2X, COLW,
                              report=report, slide_no=slide_no)
            elif "blocks" in spec:
                render_blocks(slide, spec["blocks"], CX0, CW,
                              report=report, slide_no=slide_no)
        if spec.get("notes"):
            add_notes(slide, spec["notes"])
        slide_no += 1

    # ---- delete template demo slides 2 & 3 (keep title + our clones)
    delete_slide(prs, 2)
    delete_slide(prs, 1)

    prs.save(OUT)

    # python-pptx drops the svg Content-Type default used by the template cover art —
    # restore it so PowerPoint doesn't flag the file.
    import zipfile, shutil, re as _re
    tmp = OUT + ".tmp"
    with zipfile.ZipFile(OUT) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                txt = data.decode("utf-8")
                if 'Extension="svg"' not in txt:
                    txt = txt.replace(
                        "<Default Extension=",
                        '<Default Extension="svg" ContentType="image/svg+xml"/><Default Extension=',
                        1)
                data = txt.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, OUT)

    print(f"saved {OUT} with {len(prs.slides.__iter__.__self__._sldIdLst)} slides")
    if report:
        print("LAYOUT WARNINGS:")
        for r in report:
            print("  -", r)
    else:
        print("no layout warnings")


if __name__ == "__main__":
    main()
