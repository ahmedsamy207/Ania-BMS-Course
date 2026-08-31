#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Approximate renderer for PPTX slides -> PNG, for layout QA.
Draws shapes from the final pptx with PIL: true positions, colors and
approximate text flow (DejaVu stands in for brand fonts).
"""
import os, sys, math
from pptx import Presentation
from pptx.util import Emu
from pptx.oxml.ns import qn
from PIL import Image, ImageDraw, ImageFont

EMU_IN = 914400
SCALE = 100  # px per inch
DEJAVU = "/usr/share/fonts/truetype/dejavu/"
FONTS = {
    (False, False): DEJAVU + "DejaVuSans.ttf",
    (True, False): DEJAVU + "DejaVuSans-Bold.ttf",
    (False, True): DEJAVU + "DejaVuSans-Oblique.ttf",
    (True, True): DEJAVU + "DejaVuSans-BoldOblique.ttf",
    "cond" + str((False, False)): DEJAVU + "DejaVuSansCondensed.ttf",
    "cond" + str((True, False)): DEJAVU + "DejaVuSansCondensed-Bold.ttf",
    "mono" + str((False, False)): DEJAVU + "DejaVuSansMono.ttf",
    "mono" + str((True, False)): DEJAVU + "DejaVuSansMono-Bold.ttf",
}
_fontcache = {}

SCHEME = {
    "tx1": "000000", "bg1": "FFFFFF", "tx2": "0E2841", "bg2": "E8E8E8",
    "accent1": "156082", "accent2": "E97132", "accent3": "196B24",
    "accent4": "0F9ED5", "accent5": "A02B93", "accent6": "4EA72E",
    "dk1": "000000", "lt1": "FFFFFF", "dk2": "0E2841", "lt2": "E8E8E8",
}


def font_for(pt, bold, italic, family=None):
    pt = max(6, pt)
    if family and "Barlow" in family:
        key = "cond" + str((bool(bold), False))
    elif family and "Mono" in family:
        key = "mono" + str((bool(bold), False))
    else:
        key = (bool(bold), bool(italic))
    cache_key = (key, round(pt, 1))
    if cache_key not in _fontcache:
        path = FONTS.get(key, FONTS[(False, False)])
        if not os.path.exists(path):
            path = FONTS[(False, False)]
        _fontcache[cache_key] = ImageFont.truetype(path, int(round(pt * SCALE / 72)))
    return _fontcache[cache_key]


def apply_lum(hexrgb, lumMod=None, lumOff=None, alpha=None):
    r = int(hexrgb[0:2], 16); g = int(hexrgb[2:4], 16); b = int(hexrgb[4:6], 16)
    if lumMod or lumOff:
        m = int(lumMod) / 100000 if lumMod else 1.0
        o = int(lumOff) / 100000 if lumOff else 0.0
        def tr(v):
            v = v / 255.0
            v = v * m + (1 - m) * 0 + o
            return max(0, min(255, int(round(v * 255))))
        r, g, b = tr(r), tr(g), tr(b)
    return (r, g, b)


def solid_color(srgbClr):
    """hex from <a:solidFill>/<a:srgbClr|a:schemeClr> element"""
    if srgbClr is None:
        return None
    for el in list(srgbClr):
        tag = el.tag.split("}")[1]
        if tag == "srgbClr":
            hexv = el.get("val")
            lumMod = None; lumOff = None
            for t in list(el):
                t2 = t.tag.split("}")[1]
                if t2 == "lumMod": lumMod = t.get("val")
                if t2 == "lumOff": lumOff = t.get("val")
            return apply_lum(hexv, lumMod + "" if lumMod else None, lumOff)
        if tag == "schemeClr":
            hexv = SCHEME.get(el.get("val"), "000000")
            lumMod = None; lumOff = None
            for t in list(el):
                t2 = t.tag.split("}")[1]
                if t2 == "lumMod": lumMod = t.get("val")
                if t2 == "lumOff": lumOff = t.get("val")
            return apply_lum(hexv, lumMod, lumOff)
    return None


class Renderer:
    def __init__(self, slide, width_in, height_in, tmpdir):
        self.slide = slide
        self.W = int(width_in * SCALE); self.H = int(height_in * SCALE)
        self.img = Image.new("RGB", (self.W, self.H), "white")
        self.d = ImageDraw.Draw(self.img)
        self.tmpdir = tmpdir
        self._media = {}

    def px(self, emu):
        return int(emu / EMU_IN * SCALE)

    def media_image(self, rId):
        part = self.slide.part
        img_part = part.related_part(rId)
        blob = img_part.blob
        ext = img_part.partname.ext if hasattr(img_part.partname, 'ext') else '.png'
        fn = os.path.join(self.tmpdir, f"img_{rId}_{abs(hash(blob[:64]))}.{ext if ext.startswith('') else 'png'}")
        if not os.path.exists(fn):
            with open(fn, "wb") as f:
                f.write(blob)
        try:
            return Image.open(fn).convert("RGBA")
        except Exception:
            return None

    # ---------------------------------------------------------------- text
    def draw_text_frame(self, txBody, x0, y0, w0, h0):
        bodyPr = txBody.find(qn("a:bodyPr"))
        anchor = "t"
        if bodyPr is not None and bodyPr.get("anchor"):
            anchor = bodyPr.get("anchor")
        # compute layout
        paragraphs = []
        for p in txBody.findall(qn("a:p")):
            runs = []
            for r in p.findall(qn("a:r")):
                rPr = r.find(qn("a:rPr"))
                t = r.find(qn("a:t"))
                text = t.text if (t is not None and t.text) else ""
                st = dict(size=None, bold=False, italic=False, color=(7, 18, 48),
                          baseline=0, family=None)
                if rPr is not None:
                    if rPr.get("sz"): st["size"] = int(rPr.get("sz")) / 100
                    st["bold"] = rPr.get("b") == "1"
                    st["italic"] = rPr.get("i") == "1"
                    fill = rPr.find(qn("a:solidFill"))
                    c = solid_color(fill)
                    if c: st["color"] = c
                    if rPr.get("baseline"):
                        st["baseline"] = int(rPr.get("baseline")) / 1000
                    latin = rPr.find(qn("a:latin"))
                    if latin is not None and latin.get("typeface"):
                        st["family"] = latin.get("typeface")
                        if "+" in st["family"]:
                            st["family"] = None
                runs.append((text, st))
            # bullet info
            pPr = p.find(qn("a:pPr"))
            buchar = None; algn = "l"; spcAft = 6
            if pPr is not None:
                bu = pPr.find(qn("a:buChar"))
                if bu is not None: buchar = bu.get("char")
                if pPr.get("algn"): algn = pPr.get("algn")
                sp = pPr.find(qn("a:spcAft"))
                if sp is not None:
                    pts = sp.find(qn("a:spcPts"))
                    if pts is not None: spcAft = int(pts.get("val")) / 100
            paragraphs.append((runs, buchar, algn, spcAft))

        # layout lines
        laid = []  # (paragraph_index, [ (chunk_text, style, width_px) , ], lineheight)
        total_h = 0
        for pi, (runs, buchar, algn, spcAft) in enumerate(paragraphs):
            if not runs:
                total_h += 10
                continue
            maxpt = max(st["size"] or 18 for _, st in runs)
            # chunk into words keeping styles
            chunks = []
            for text, st in runs:
                pt = (st["size"] or 18) * (0.62 if st["baseline"] else 1.0)
                fnt = font_for(pt, st["bold"], st["italic"], st["family"])
                for w in text.split(" "):
                    if w == "":
                        continue
                    wpx = fnt.getlength(w + " ")
                    chunks.append([w, dict(st, pt=pt, fnt=fnt), wpx])
            avail = w0 - (18 if buchar else 0)
            lines = []
            cur = []; curw = 0
            for ch in chunks:
                if curw + ch[2] > avail and cur:
                    lines.append((cur, curw)); cur = [ch]; curw = ch[2]
                else:
                    cur.append(ch); curw += ch[2]
            if cur: lines.append((cur, curw))
            lh = maxpt * SCALE / 72.0 * 1.32 / 12 * 12
            lh = max(8, lh * 0.75)
            laid.append((lines, buchar, algn, lh, spcAft))
            total_h += len(lines) * lh + self.px(int(spcAft * 12700))

        if anchor == "ctr":
            y = y0 + max(0, (h0 - total_h) // 2)
        elif anchor == "b":
            y = y0 + max(0, h0 - total_h)
        else:
            y = y0
        for lines, buchar, algn, lh, spcAft in laid:
            for cur, curw in lines:
                xoff = 0 if algn == "l" else ((w0 - curw) // 2 if algn == "ctr" else (w0 - curw))
                x = x0 + xoff
                if buchar:
                    self.d.text((x0, y - 1), buchar, fill=(255, 73, 4),
                                font=font_for((cur[0][1]["pt"]) * 0.9, True, False))
                    x += 18
                for w, st, wpx in cur:
                    dy = -int(st["pt"] * SCALE / 72 * 0.32) if st["baseline"] > 0 else \
                         (int(st["pt"] * SCALE / 72 * 0.22) if st["baseline"] < 0 else 0)
                    self.d.text((x, y + dy), w, fill=st["color"], font=st["fnt"])
                    x += wpx
                y += lh
            y += self.px(int(spcAft * 12700))

    # ---------------------------------------------------------------- shapes
    def draw_shape(self, sp, tf=(1.0, 1.0, 0.0, 0.0)):
        el = sp._element
        tag = el.tag.split("}")[1]
        if tag == "grpSp":
            gxfrm = sp._element.find(qn("p:grpSpPr") + "/" + qn("a:xfrm"))
            off = gxfrm.find(qn("a:off")); ext = gxfrm.find(qn("a:ext"))
            chOff = gxfrm.find(qn("a:chOff")); chExt = gxfrm.find(qn("a:chExt"))
            gm_x = int(ext.get("cx")) / max(1, int(chExt.get("cx")))
            gm_y = int(ext.get("cy")) / max(1, int(chExt.get("cy")))
            gc_x = int(off.get("x")) - int(chOff.get("x")) * gm_x
            gc_y = int(off.get("y")) - int(chOff.get("y")) * gm_y
            m = (tf[0] * gm_x, tf[1] * gm_y,
                 tf[0] * gc_x + tf[2], tf[1] * gc_y + tf[3])
            for child_sp in sp.shapes:
                self.draw_shape(child_sp, m)
            return
        self.draw_shape_transform(sp, tf)

    def draw_shape_transform(self, sp, tf):
        el = sp._element
        tag = el.tag.split("}")[1]
        try:
            L, T, W, H = sp.left, sp.top, sp.width, sp.height
        except Exception:
            return
        L = int(tf[0] * L + tf[2]); T = int(tf[1] * T + tf[3])
        W = int(tf[0] * W); H = int(tf[1] * H)
        x0, y0 = self.px(L), self.px(T)
        x1, y1 = self.px(L + W), self.px(T + H)

        if tag == "pic":
            blip = el.find(qn("p:blipFill") + "/" + qn("a:blip"))
            if blip is not None:
                rId = blip.get(qn("r:embed"))
                if rId:
                    im = self.media_image(rId)
                    if im is not None:
                        im2 = im.resize((max(1, x1 - x0), max(1, y1 - y0)))
                        self.img.paste(im2.convert("RGB"), (x0, y0), im2)
                    else:
                        # e.g. EMF logo: placeholder
                        self.d.rectangle([x0, y0, x1, y1], outline=(200, 200, 200), width=1)
                        self.d.text((x0 + 3, y0 + 2), "logo", fill=(160, 160, 160),
                                    font=font_for(10, True, False))
            return

        if tag == "sp" or tag == "cxnSp":
            spPr = el.find(qn("p:spPr") if tag == "sp" else qn("p:spPr"))
            fillrgb = None; linergb = None; linew = 1
            if tag == "cxnSp":
                ln = el.find(qn("p:spPr") + "/" + qn("a:ln"))
                if ln is not None:
                    linergb = solid_color(ln.find(qn("a:solidFill")))
                    if ln.get("w"): linew = max(1, int(int(ln.get("w")) / 12700))
                    self.d.line([(x0, y0), (x1 if x1 > x0 else x0 + 1, y1 if y1 > y0 else y0)],
                                fill=linergb or (255, 73, 4), width=linew)
                return
            # fill
            fill = spPr.find(qn("a:solidFill")) if spPr is not None else None
            if fill is not None:
                fillrgb = solid_color(fill)
            blipF = spPr.find(qn("a:blipFill")) if spPr is not None else None
            if fillrgb:
                self.d.rectangle([x0, y0, x1, y1], fill=fillrgb)
            elif blipF is not None:
                blip = blipF.find(qn("a:blip"))
                rId = blip.get(qn("r:embed")) if blip is not None else None
                if rId:
                    im = self.media_image(rId)
                    if im is not None:
                        im2 = im.resize((max(1, x1 - x0), max(1, y1 - y0)))
                        self.img.paste(im2.convert("RGB"), (x0, y0), im2)
            else:
                # noFill? check prstGeom rectangles used as bars have explicit fill; skip outline-only
                pass
            ln = spPr.find(qn("a:ln")) if spPr is not None else None
            if ln is not None:
                linergb = solid_color(ln.find(qn("a:solidFill")))
                if linergb:
                    wpt = int(ln.get("w", "9525")) / 12700
                    self.d.rectangle([x0, y0, x1, y1], outline=linergb, width=max(1, int(wpt)))
            txBody = el.find(qn("p:txBody"))
            if txBody is not None:
                has_text = any((t.text or "").strip() for t in txBody.iter(qn("a:t")))
                if has_text:
                    self.draw_text_frame(txBody, x0, y0, x1 - x0, y1 - y0)
            return

        if tag == "graphicFrame":
            tbl = el.find(qn("a:graphic") + "/" + qn("a:graphicData") + "/" + qn("a:tbl"))
            if tbl is not None:
                self.draw_table(tbl, x0, y0, x1 - x0)
            return

    def draw_table(self, tbl, x0, y0, w0):
        grid = tbl.find(qn("a:tblGrid"))
        cols = [int(gc.get("w")) for gc in grid.findall(qn("a:gridCol"))]
        total = sum(cols)
        cols_px = [int(w0 * c / total) for c in cols]
        y = y0
        for tr in tbl.findall(qn("a:tr")):
            row_h = self.px(int(tr.get("h")))
            x = x0
            for ci, tc in enumerate(tr.findall(qn("a:tc"))):
                tcPr = tc.find(qn("a:tcPr"))
                fillrgb = None
                if tcPr is not None:
                    fillrgb = solid_color(tcPr.find(qn("a:solidFill")))
                if fillrgb:
                    self.d.rectangle([x, y, x + cols_px[ci], y + row_h], fill=fillrgb)
                self.d.rectangle([x, y, x + cols_px[ci], y + row_h], outline=(217, 217, 217), width=1)
                txBody = tc.find(qn("a:txBody"))
                if txBody is not None:
                    self.draw_text_frame(txBody, x + 8, y + 3, cols_px[ci] - 16, row_h - 6)
                x += cols_px[ci]
            y += row_h


def render(pptx_path, out_dir, slides_to_render=None):
    prs = Presentation(pptx_path)
    os.makedirs(out_dir, exist_ok=True)
    w_in = prs.slide_width / EMU_IN
    h_in = prs.slide_height / EMU_IN
    for i, slide in enumerate(prs.slides):
        if slides_to_render and (i + 1) not in slides_to_render:
            continue
        r = Renderer(slide, w_in, h_in, out_dir)
        for sp in slide.shapes:
            try:
                r.draw_shape(sp)
            except Exception as e:
                print(f"  slide {i+1}: shape {getattr(sp,'name','?')} error {e}")
        fn = os.path.join(out_dir, f"slide_{i+1:02d}.png")
        r.img.save(fn)
    print("rendered to", out_dir)


if __name__ == "__main__":
    pptx_path = sys.argv[1] if len(sys.argv) > 1 else "../BMS-Course-Presentation-AVESTA.pptx"
    out = sys.argv[2] if len(sys.argv) > 2 else "/tmp/preview"
    render(pptx_path, out)
