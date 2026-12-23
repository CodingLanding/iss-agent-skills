#!/usr/bin/env python3
"""
build_docx.py — ISS Mining markdown report -> branded Word document.

    uv run python build_docx.py input.md output.docx

Everything visual in here is derived from a brand source; see README.md in this
folder for the line-by-line provenance. Nothing is invented.

Brand sources
  A  00-assets/brand/issmining-design-language.md  (palette, typefaces, detection box)
  B  Branding:marketing/ISS-Mining-Social-Assets.md (typographic scale §2.3, the
     register block §3.1, the detection box / callout panel §3.2, the marks §3.3)
  C  ~/.diagram-design/profiles/iss-mining.md      (light-variant semantic roles)
  D  issminingv2/src/app/icon.svg                  (the bracket mark)
"""

from __future__ import annotations

import argparse
import copy
import os
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import (WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING,
                            WD_TAB_ALIGNMENT, WD_TAB_LEADER)
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Inches, Pt, RGBColor

# --------------------------------------------------------------------------
# 1. BRAND TOKENS
# --------------------------------------------------------------------------
# Source A §1.1/1.2, restated in source B §2.1. Hexes are exact; do not eyeball.
COPPER        = "DE7219"   # --copper        the accent: rules, borders
COPPER_BRIGHT = "F08A2D"   # --copper-bright the live accent: the mark, eyebrows
COPPER_DEEP   = "B24304"
ONYX          = "0B0C0D"   # --onyx          primary ink
VOID          = "060607"   # --void          the ground (cover only)
AZURE         = "333F48"   # --azure         the only non-copper hue -> links (source C)
GRAPHITE      = "605D5B"   # --graphite      secondary ink, hairlines derive from this
PAPER         = "F6F6F6"   # --paper         page ground / type on void
PAPER_2       = "EBEBEB"   # source C, derived secondary fill

# Source A §1.3 gives transparencies. Word shading and borders are opaque, so the
# rgba() tokens are flattened over --paper once, here, rather than eyeballed.
HAIRLINE      = "B7B6B5"   # --hair rgba(96,93,91,.42) over paper
RULE_SOFT     = "DCDCDC"   # rgba(11,12,13,.12) over paper  (source C `rule`)
ACCENT_TINT   = "F4EBE4"   # accent-tint rgba(222,114,25,.08) over paper (source C)
SOFT_INK      = "8A8785"   # source C `soft`
PAPER_20      = "3B3B3C"   # rgba(246,246,246,.20) over void — cover hairlines
PAPER_45      = "77787A"   # --paper-45 over void
PAPER_72      = "B4B5B6"   # --paper-72 over void

# Source A §2 / source B §2.3. Two faces, never a third.
SANS = "Inter"
MONO = "JetBrains Mono"

# Source B §2.3 working scale: tracking is quoted in em, Word wants 1/20 pt.
TRACK_EYEBROW  = 0.28    # eyebrow / kicker, uppercase
TRACK_LABEL    = 0.17    # label / key, uppercase
TRACK_FINE     = 0.16    # fine / instrument line
TRACK_WORDMARK = 0.30    # ISS MINING
TRACK_FIGURE   = -0.02   # figures, tabular
TRACK_STATEMENT = -0.021  # statements / headings
TRACK_MONUMENT = -0.045  # monument scale (cover title)

def configure_fonts(sans: str | None, mono: str | None):
    """Front matter may name substitutes (font_sans / font_mono) for machines
    where the brand faces are not installed. Two faces only; never a third."""
    global SANS, MONO, FONT_TABLE
    if sans:
        SANS = sans
    if mono:
        MONO = mono
    FONT_TABLE = ((SANS, "swiss", "variable", "020B0604020202020204"),
                  (MONO, "modern", "fixed", "020B0609020204030204"))


PAGE_W, PAGE_H = Inches(8.5), Inches(11.0)
MARGIN = dict(top=Inches(0.95), bottom=Inches(0.95), left=Inches(1.0), right=Inches(1.0))
LAND_MARGIN = dict(top=Inches(0.75), bottom=Inches(0.75), left=Inches(0.85), right=Inches(0.85))
CONTENT_W = PAGE_W - MARGIN["left"] - MARGIN["right"]          # 6.5"
LAND_CONTENT_W = PAGE_H - LAND_MARGIN["left"] - LAND_MARGIN["right"]  # 9.3"

WIDE_TABLE_COLS = 7      # >= this many columns -> its own landscape section
HUGE_TABLE_COLS = 9      # >= this many columns -> smaller type again

# --------------------------------------------------------------------------
# 2. LOW-LEVEL OOXML HELPERS
# --------------------------------------------------------------------------
RPR_ORDER = (
    "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps",
    "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint",
    "w:noProof", "w:snapToGrid", "w:vanish", "w:webHidden", "w:color", "w:spacing",
    "w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect",
    "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang",
)
PPR_ORDER = (
    "w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:framePr",
    "w:widowControl", "w:numPr", "w:suppressLineNumbers", "w:pBdr", "w:shd", "w:tabs",
    "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct",
    "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd",
    "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents",
    "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
    "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr",
)


def _ordered_child(parent, tag: str, order: tuple) -> "OxmlElement":
    """get-or-create `tag` under `parent`, inserted at its schema position."""
    existing = parent.find(qn(tag))
    if existing is not None:
        return existing
    el = OxmlElement(tag)
    idx = order.index(tag)
    for child in parent:
        ctag = child.tag
        for i, name in enumerate(order):
            if ctag == qn(name):
                if i > idx:
                    child.addprevious(el)
                    return el
                break
    parent.append(el)
    return el


def rpr_child(rpr, tag):
    return _ordered_child(rpr, tag, RPR_ORDER)


def ppr_child(ppr, tag):
    return _ordered_child(ppr, tag, PPR_ORDER)


def _set(el, **attrs):
    for k, v in attrs.items():
        el.set(qn("w:" + k), str(v))
    return el


def track(size_pt: float, em: float) -> int:
    """em tracking -> w:spacing value (1/20 pt)."""
    return int(round(em * size_pt * 20))


def fmt_run(run, *, font=None, size=None, bold=None, italic=None, color=None,
            tracking=None, caps=None, superscript=False, underline=None,
            shade=None, style=None):
    """Apply character formatting, writing rPr children in schema order."""
    rpr = run._element.get_or_add_rPr()
    if style:
        _set(rpr_child(rpr, "w:rStyle"), val=style)
    if font:
        f = rpr_child(rpr, "w:rFonts")
        for a in ("ascii", "hAnsi", "cs", "eastAsia"):
            f.set(qn("w:" + a), font)
    if bold is not None:
        _set(rpr_child(rpr, "w:b"), val="1" if bold else "0")
    if italic is not None:
        _set(rpr_child(rpr, "w:i"), val="1" if italic else "0")
    if caps is not None:
        _set(rpr_child(rpr, "w:caps"), val="1" if caps else "0")
    if color:
        _set(rpr_child(rpr, "w:color"), val=color)
    if tracking is not None and size is not None:
        _set(rpr_child(rpr, "w:spacing"), val=track(size, tracking))
    if size is not None:
        _set(rpr_child(rpr, "w:sz"), val=int(round(size * 2)))
        _set(rpr_child(rpr, "w:szCs"), val=int(round(size * 2)))
    if underline:
        _set(rpr_child(rpr, "w:u"), val="single")
    if shade:
        _set(rpr_child(rpr, "w:shd"), val="clear", color="auto", fill=shade)
    if superscript:
        _set(rpr_child(rpr, "w:vertAlign"), val="superscript")
    return run


def para_border(par, edge: str, *, color: str, size: int = 4, space: int = 6,
                val: str = "single"):
    """size is in 1/8 pt: 4 = 0.5pt hairline, 8 = 1pt, 12 = 1.5pt."""
    ppr = par._p.get_or_add_pPr()
    bdr = ppr_child(ppr, "w:pBdr")
    el = bdr.find(qn("w:" + edge))
    if el is None:
        el = OxmlElement("w:" + edge)
        order = ("top", "left", "bottom", "right", "between", "bar")
        idx = order.index(edge)
        placed = False
        for child in bdr:
            for i, name in enumerate(order):
                if child.tag == qn("w:" + name) and i > idx:
                    child.addprevious(el)
                    placed = True
                    break
            if placed:
                break
        if not placed:
            bdr.append(el)
    _set(el, val=val, sz=size, space=space, color=color)


def para_shading(par, fill: str):
    ppr = par._p.get_or_add_pPr()
    _set(ppr_child(ppr, "w:shd"), val="clear", color="auto", fill=fill)


def para_keep(par, *, keep_next=None, keep_lines=None, widow=True, page_break=None):
    ppr = par._p.get_or_add_pPr()
    if keep_next is not None:
        _set(ppr_child(ppr, "w:keepNext"), val="1" if keep_next else "0")
    if keep_lines is not None:
        _set(ppr_child(ppr, "w:keepLines"), val="1" if keep_lines else "0")
    if widow:
        _set(ppr_child(ppr, "w:widowControl"), val="1")
    if page_break:
        _set(ppr_child(ppr, "w:pageBreakBefore"), val="1")


def cell_shading(cell, fill: str):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = tcpr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tcpr.append(shd)
    _set(shd, val="clear", color="auto", fill=fill)


def cell_border(cell, edge: str, *, color: str, size: int = 4, val: str = "single"):
    tcpr = cell._tc.get_or_add_tcPr()
    bdrs = tcpr.find(qn("w:tcBorders"))
    if bdrs is None:
        bdrs = OxmlElement("w:tcBorders")
        tcpr.append(bdrs)
    el = bdrs.find(qn("w:" + edge))
    if el is None:
        el = OxmlElement("w:" + edge)
        bdrs.append(el)
    _set(el, val=val, sz=size, space="0", color=color)


def cell_margins(cell, *, left=None, right=None, top=None, bottom=None):
    tcpr = cell._tc.get_or_add_tcPr()
    mar = tcpr.find(qn("w:tcMar"))
    if mar is None:
        mar = OxmlElement("w:tcMar")
        tcpr.append(mar)
    for name, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        if v is None:
            continue
        el = mar.find(qn("w:" + name))
        if el is None:
            el = OxmlElement("w:" + name)
            mar.append(el)
        _set(el, w=int(v), type="dxa")


def row_repeat_header(row):
    trpr = row._tr.get_or_add_trPr()
    trpr.append(OxmlElement("w:tblHeader"))


def row_cant_split(row):
    trpr = row._tr.get_or_add_trPr()
    trpr.append(OxmlElement("w:cantSplit"))


def row_exact_height(row, twips: int):
    trpr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:trHeight")
    _set(el, val=int(twips), hRule="exact")
    trpr.append(el)


def add_field(par, instr: str, cached: str = ""):
    """A Word field, e.g. PAGE / NUMPAGES / TOC, with an optional cached result."""
    r1 = par.add_run()
    fc = OxmlElement("w:fldChar")
    _set(fc, fldCharType="begin", dirty="true")
    r1._element.append(fc)
    r2 = par.add_run()
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    r2._element.append(it)
    r3 = par.add_run()
    sep = OxmlElement("w:fldChar")
    _set(sep, fldCharType="separate")
    r3._element.append(sep)
    r4 = par.add_run(cached)
    r5 = par.add_run()
    end = OxmlElement("w:fldChar")
    _set(end, fldCharType="end")
    r5._element.append(end)
    return [r1, r2, r3, r4, r5]


def add_hyperlink(par, url: str):
    part = par.part
    rid = part.relate_to(url, RT.HYPERLINK, is_external=True)
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), rid)
    par._p.append(link)
    run = par.add_run()
    link.append(run._element)
    return run


def snapshot_chrome_refs(section):
    """python-docx reuses one sentinel sectPr for every new section, and a section
    without its own header/footer reference gets no running head in LibreOffice.
    Take a copy of the references once and stamp it onto every later section."""
    out = []
    for tag in ("w:headerReference", "w:footerReference"):
        out.extend(copy.deepcopy(el) for el in section._sectPr.findall(qn(tag)))
    return out


def apply_chrome_refs(section, refs):
    sect = section._sectPr
    for tag in ("w:headerReference", "w:footerReference"):
        for old in sect.findall(qn(tag)):
            sect.remove(old)
    for ref in reversed(refs):
        sect.insert(0, copy.deepcopy(ref))


# Word and LibreOffice pick a replacement for a missing font from this table.
# Without an entry they reach for a serif, and the brand carries no serif
# (source C, "Constraints"). swiss + a grotesque panose keeps the fallback sans;
# modern + fixed keeps the mono a mono.
FONT_TABLE = (
    (SANS, "swiss", "variable", "020B0604020202020204"),
    (MONO, "modern", "fixed", "020B0609020204030204"),
)


def register_fonts(doc):
    """fontTable.xml is an opaque blob in python-docx, so edit it as bytes."""
    target = None
    for p in doc.part.package.parts:
        if str(p.partname).endswith("fontTable.xml"):
            target = p
            break
    if target is None:
        return
    xml = target.blob.decode("utf-8")
    add = ""
    for name, family, pitch, panose in FONT_TABLE:
        if f'w:name="{name}"' in xml:
            continue
        add += (f'<w:font w:name="{name}">'
                f'<w:panose1 w:val="{panose}"/><w:charset w:val="00"/>'
                f'<w:family w:val="{family}"/><w:pitch w:val="{pitch}"/>'
                f'<w:sig w:usb0="E00002FF" w:usb1="4000205B" w:usb2="00000028" '
                f'w:usb3="00000000" w:csb0="0000019F" w:csb1="00000000"/></w:font>')
    if not add:
        return
    target._blob = xml.replace("</w:fonts>", add + "</w:fonts>").encode("utf-8")


def add_bookmark(par, name: str, bid: int):
    start = OxmlElement("w:bookmarkStart")
    _set(start, id=bid, name=name)
    end = OxmlElement("w:bookmarkEnd")
    _set(end, id=bid)
    par._p.insert(0, start)
    par._p.append(end)


def set_update_fields(doc):
    """Ask the reader to refresh fields on open (Word prompts; LibreOffice obeys)."""
    settings = doc.settings.element
    for tag in ("w:updateFields",):
        if settings.find(qn(tag)) is None:
            el = OxmlElement(tag)
            _set(el, val="true")
            settings.append(el)


# --------------------------------------------------------------------------
# 3. COVER ARTWORK (generated from the brand spec, not copied from 00-assets)
# --------------------------------------------------------------------------
def build_cover_art(outdir: Path) -> tuple[Path, Path]:
    """Void ground framed by the detection bracket (source D / source B §2.4),
    plus the copper bracket mark itself for the wordmark lockup."""
    from PIL import Image, ImageDraw

    outdir.mkdir(parents=True, exist_ok=True)
    ground = outdir / "cover-ground.png"
    mark = outdir / "mark-copper.png"

    def rgb(h):
        return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))

    if not ground.exists():
        dpi = 200
        w, h = int(8.5 * dpi), int(11 * dpi)
        im = Image.new("RGB", (w, h), rgb(VOID))
        d = ImageDraw.Draw(im)
        # The identity mark blown up to frame the page: four corner ticks only,
        # never a full rule around the box (source B §3.2). Quiet, at paper-20.
        inset = int(0.42 * dpi)
        tick = int(0.62 * dpi)
        lw = max(2, int(0.016 * dpi))
        col = rgb(PAPER_20)
        x0, y0, x1, y1 = inset, inset, w - inset, h - inset
        for (ax, ay, bx, by) in (
            (x0, y0, x0 + tick, y0), (x0, y0, x0, y0 + tick),
            (x1 - tick, y0, x1, y0), (x1, y0, x1, y0 + tick),
            (x0, y1, x0 + tick, y1), (x0, y1 - tick, x0, y1),
            (x1 - tick, y1, x1, y1), (x1, y1 - tick, x1, y1),
        ):
            d.line((ax, ay, bx, by), fill=col, width=lw)
        im.save(ground, dpi=(dpi, dpi))

    if not mark.exists():
        # icon.svg, rasterised: M6 13 V6 H13  M19 6 H26 V13  M26 19 V26 H19  M13 26 H6 V19
        s = 16          # 16 px per svg unit -> 512 px
        size = 32 * s
        im = Image.new("RGB", (size, size), rgb(VOID))
        d = ImageDraw.Draw(im)
        lw = int(2.4 * s)
        c = rgb(COPPER_BRIGHT)
        segs = [((6, 13), (6, 6)), ((6, 6), (13, 6)),
                ((19, 6), (26, 6)), ((26, 6), (26, 13)),
                ((26, 19), (26, 26)), ((26, 26), (19, 26)),
                ((13, 26), (6, 26)), ((6, 26), (6, 19))]
        for (a, b) in segs:
            d.line((a[0] * s, a[1] * s, b[0] * s, b[1] * s), fill=c, width=lw)
        im.save(mark)
    return ground, mark


def tighten_inline_picture(run):
    """python-docx omits distT/distB/distL/distR on wp:inline; LibreOffice then
    applies its own default gap and the picture no longer aligns with the text
    measure. Pin them to zero and add the (schema-ordered) empty effectExtent."""
    drawing = run._element.find(qn("w:drawing"))
    if drawing is None:
        return
    inline = drawing.find(qn("wp:inline"))
    if inline is None:
        return
    for a in ("distT", "distB", "distL", "distR"):
        inline.set(a, "0")
    if inline.find(qn("wp:effectExtent")) is None:
        ee = OxmlElement("wp:effectExtent")
        for k in ("l", "t", "r", "b"):
            ee.set(k, "0")
        inline.find(qn("wp:extent")).addnext(ee)


def anchor_behind_page(par, image_path: Path, width: Emu, height: Emu, name="ground"):
    """Float a picture behind the text, page-anchored at 0,0 — a full-bleed ground."""
    run = par.add_run()
    run.add_picture(str(image_path), width=width, height=height)
    inline = run._element.find(qn("w:drawing"))[0]
    graphic = copy.deepcopy(inline.find(qn("a:graphic")))
    docpr = copy.deepcopy(inline.find(qn("wp:docPr")))
    extent = copy.deepcopy(inline.find(qn("wp:extent")))

    anchor = OxmlElement("wp:anchor")
    for k, v in (("distT", "0"), ("distB", "0"), ("distL", "0"), ("distR", "0"),
                 ("simplePos", "0"), ("relativeHeight", "1"), ("behindDoc", "1"),
                 ("locked", "0"), ("layoutInCell", "1"), ("allowOverlap", "1")):
        anchor.set(k, v)
    sp = OxmlElement("wp:simplePos")
    sp.set("x", "0")
    sp.set("y", "0")
    anchor.append(sp)
    for tag, rel in (("wp:positionH", "page"), ("wp:positionV", "page")):
        pos = OxmlElement(tag)
        pos.set("relativeFrom", rel)
        off = OxmlElement("wp:posOffset")
        off.text = "0"
        pos.append(off)
        anchor.append(pos)
    anchor.append(extent)
    ee = OxmlElement("wp:effectExtent")
    for k in ("l", "t", "r", "b"):
        ee.set(k, "0")
    anchor.append(ee)
    anchor.append(OxmlElement("wp:wrapNone"))
    docpr.set("name", name)
    anchor.append(docpr)
    anchor.append(OxmlElement("wp:cNvGraphicFramePr"))
    anchor.append(graphic)

    drawing = run._element.find(qn("w:drawing"))
    drawing.remove(inline)
    drawing.append(anchor)
    return run


# --------------------------------------------------------------------------
# 4. STYLES
# --------------------------------------------------------------------------
def _pstyle(doc, name, *, base="Normal", font=SANS, size=10.5, bold=False,
            italic=False, color=ONYX, tracking=None, caps=False, space_before=0,
            space_after=6, line=1.30, align=None, keep_next=False, keep_lines=False,
            outline=None, indent_left=None, indent_hanging=None, quick=True):
    styles = doc.styles
    try:
        st = styles[name]
    except KeyError:
        st = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = styles[base]
    st.quick_style = quick
    f = st.font
    f.name = font
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = RGBColor.from_string(color)
    rpr = st.element.get_or_add_rPr()
    fonts = rpr_child(rpr, "w:rFonts")
    for a in ("ascii", "hAnsi", "cs", "eastAsia"):
        fonts.set(qn("w:" + a), font)
    if tracking is not None:
        _set(rpr_child(rpr, "w:spacing"), val=track(size, tracking))
    if caps:
        _set(rpr_child(rpr, "w:caps"), val="1")

    pf = st.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    if line:
        pf.line_spacing = line
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.widow_control = True
    pf.keep_together = keep_lines
    pf.keep_with_next = keep_next
    if align is not None:
        pf.alignment = align
    if indent_left is not None:
        pf.left_indent = indent_left
    if indent_hanging is not None:
        pf.first_line_indent = -indent_hanging
    if outline is not None:
        ppr = st.element.get_or_add_pPr()
        _set(ppr_child(ppr, "w:outlineLvl"), val=outline)
    return st


def _cstyle(doc, name, **kw):
    styles = doc.styles
    try:
        st = styles[name]
    except KeyError:
        st = styles.add_style(name, WD_STYLE_TYPE.CHARACTER)
    st.quick_style = True
    rpr = st.element.get_or_add_rPr()
    fonts = rpr_child(rpr, "w:rFonts")
    fam = kw.get("font", MONO)
    for a in ("ascii", "hAnsi", "cs", "eastAsia"):
        fonts.set(qn("w:" + a), fam)
    if kw.get("bold"):
        _set(rpr_child(rpr, "w:b"), val="1")
    if kw.get("italic"):
        _set(rpr_child(rpr, "w:i"), val="1")
    if kw.get("caps"):
        _set(rpr_child(rpr, "w:caps"), val="1")
    if kw.get("color"):
        _set(rpr_child(rpr, "w:color"), val=kw["color"])
    size = kw.get("size")
    if kw.get("tracking") is not None and size:
        _set(rpr_child(rpr, "w:spacing"), val=track(size, kw["tracking"]))
    if size:
        _set(rpr_child(rpr, "w:sz"), val=int(size * 2))
        _set(rpr_child(rpr, "w:szCs"), val=int(size * 2))
    if kw.get("shade"):
        _set(rpr_child(rpr, "w:shd"), val="clear", color="auto", fill=kw["shade"])
    return st


def build_styles(doc):
    """Real Word styles. Everything the renderer emits refers to one of these, so
    the document stays editable: change the style, change the document."""
    normal = doc.styles["Normal"]
    normal.font.name = SANS
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor.from_string(ONYX)
    rpr = normal.element.get_or_add_rPr()
    fonts = rpr_child(rpr, "w:rFonts")
    for a in ("ascii", "hAnsi", "cs", "eastAsia"):
        fonts.set(qn("w:" + a), SANS)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.30
    normal.paragraph_format.widow_control = True

    # Body — Inter, the human voice (source B §2.3)
    _pstyle(doc, "ISS Body", size=10.5, space_after=7, line=1.32)
    _pstyle(doc, "ISS Lead", size=12, color=GRAPHITE, space_after=10, line=1.36,
            tracking=TRACK_STATEMENT)

    # Headings. Inter 600 at tight tracking; the brand carries no serif and the
    # scale does the work (source C "Typography", source B §2.3 "Statement").
    h1 = _pstyle(doc, "Heading 1", size=17, bold=True, tracking=TRACK_MONUMENT,
                 space_before=2, space_after=10, line=1.14, keep_next=True,
                 keep_lines=True, outline=0)
    para_border_style(h1, "bottom", color=HAIRLINE, size=4, space=8)
    _pstyle(doc, "Heading 2", size=12.5, bold=True, tracking=TRACK_STATEMENT,
            space_before=17, space_after=5, line=1.18, keep_next=True,
            keep_lines=True, outline=1)
    _pstyle(doc, "Heading 3", size=10.5, bold=True, tracking=TRACK_STATEMENT,
            space_before=12, space_after=3, line=1.2, keep_next=True,
            keep_lines=True, outline=2)
    # H4 drops into the instrument voice: mono label register (source B §2.3 "Label / key")
    _pstyle(doc, "Heading 4", font=MONO, size=8, bold=False, color=GRAPHITE,
            tracking=TRACK_LABEL, caps=True, space_before=11, space_after=3,
            line=1.2, keep_next=True, keep_lines=True, outline=3)

    # The section index: "01" then a hairline to the edge of the column (source B §3.3)
    idx = _pstyle(doc, "ISS Section Index", font=MONO, size=8, color=COPPER,
                  tracking=0.24, caps=True, space_before=22, space_after=2,
                  line=1.0, keep_next=True)
    idx.quick_style = False

    # Eyebrow / kicker (source B §2.3)
    _pstyle(doc, "ISS Eyebrow", font=MONO, size=7.5, color=COPPER,
            tracking=TRACK_EYEBROW, caps=True, space_before=0, space_after=4, line=1.0)

    # Callout: the detection-box callout panel, flattened for paper — a copper
    # left rule, accent tint, italic Inter (source B §3.2, source C `callout`)
    cal = _pstyle(doc, "ISS Callout", size=10.5, italic=True, color=ONYX,
                  space_before=9, space_after=11, line=1.30,
                  indent_left=Inches(0.30), keep_lines=True)
    para_border_style(cal, "left", color=COPPER, size=12, space=10)
    para_shading_style(cal, ACCENT_TINT)
    cal.paragraph_format.right_indent = Inches(0.10)

    # Captions — instrument voice, uppercase mono (source B §2.3 "Fine / instrument line")
    _pstyle(doc, "ISS Caption", font=MONO, size=7.5, color=GRAPHITE,
            tracking=TRACK_FINE, caps=True, space_before=5, space_after=13, line=1.25)
    cap = doc.styles["Caption"]
    cap.font.name = MONO
    cap.font.size = Pt(7.5)
    cap.font.italic = False
    cap.font.color.rgb = RGBColor.from_string(GRAPHITE)

    # Table type
    _pstyle(doc, "ISS Table Header", font=MONO, size=7.5, color=GRAPHITE,
            tracking=TRACK_LABEL, caps=True, space_before=3, space_after=3,
            line=1.12, keep_next=True)
    _pstyle(doc, "ISS Table Cell", size=9, space_before=3, space_after=3, line=1.16)
    _pstyle(doc, "ISS Table Figure", font=MONO, size=8.5, tracking=TRACK_FIGURE,
            space_before=3, space_after=3, line=1.16,
            align=WD_ALIGN_PARAGRAPH.RIGHT)

    # Lists
    _pstyle(doc, "ISS Bullet", size=10.5, space_after=3, line=1.28)
    _pstyle(doc, "ISS Number", size=10.5, space_after=3, line=1.28)

    # Sources
    _pstyle(doc, "ISS Source", size=9, color=ONYX, space_after=7, line=1.25,
            indent_left=Inches(0.40), indent_hanging=Inches(0.40))

    # Code block
    code = _pstyle(doc, "ISS Code", font=MONO, size=8.5, color=ONYX, space_before=8,
                   space_after=10, line=1.28, indent_left=Inches(0.14))
    para_shading_style(code, PAPER_2)
    para_border_style(code, "left", color=HAIRLINE, size=6, space=8)

    # Header / footer
    for nm, sz in (("Header", 7.5), ("Footer", 7)):
        st = doc.styles[nm]
        st.font.name = MONO
        st.font.size = Pt(sz)
        st.font.color.rgb = RGBColor.from_string(GRAPHITE)
        st.paragraph_format.space_after = Pt(0)
        st.paragraph_format.space_before = Pt(0)
        st.paragraph_format.line_spacing = 1.0

    # Cover
    _pstyle(doc, "ISS Cover Wordmark", font=MONO, size=10, color=PAPER,
            tracking=TRACK_WORDMARK, caps=True, space_after=0, line=1.0, quick=False)
    _pstyle(doc, "ISS Cover Eyebrow", font=MONO, size=8, color=COPPER_BRIGHT,
            tracking=TRACK_EYEBROW, caps=True, space_after=13, line=1.0, quick=False)
    _pstyle(doc, "ISS Cover Title", size=30, bold=True, color=PAPER,
            tracking=TRACK_MONUMENT, space_after=12, line=1.06, quick=False)
    _pstyle(doc, "ISS Cover Subtitle", size=12.5, color=PAPER_72,
            tracking=TRACK_STATEMENT, space_after=0, line=1.35, quick=False)
    _pstyle(doc, "ISS Cover Key", font=MONO, size=7.5, color=PAPER_45,
            tracking=TRACK_LABEL, caps=True, space_after=1, line=1.0, quick=False)
    _pstyle(doc, "ISS Cover Value", font=MONO, size=9.5, color=PAPER,
            tracking=TRACK_FIGURE, space_after=9, line=1.0, quick=False)

    # TOC levels
    _pstyle(doc, "TOC 1", size=10, bold=True, space_before=9, space_after=2, line=1.15)
    _pstyle(doc, "TOC 2", size=9.5, color="2E3032", space_before=1, space_after=1,
            line=1.15, indent_left=Inches(0.26))
    _pstyle(doc, "TOC 3", size=9, color=GRAPHITE, space_before=0, space_after=0,
            line=1.15, indent_left=Inches(0.52))

    # Character styles
    _cstyle(doc, "ISS Figure", font=MONO, size=9.5, tracking=TRACK_FIGURE, color=ONYX)
    _cstyle(doc, "ISS Code Inline", font=MONO, size=9, color=ONYX, shade=PAPER_2)
    _cstyle(doc, "ISS Link", font=MONO, size=9, color=AZURE)
    _cstyle(doc, "ISS Ref", font=MONO, size=9, color=COPPER)
    _cstyle(doc, "ISS Wordmark", font=MONO, size=7.5, tracking=TRACK_WORDMARK,
            caps=True, color=GRAPHITE)
    build_table_style(doc)
    build_numbering(doc)


def para_border_style(style, edge, *, color, size=4, space=6):
    ppr = style.element.get_or_add_pPr()
    bdr = ppr_child(ppr, "w:pBdr")
    el = bdr.find(qn("w:" + edge))
    if el is None:
        el = OxmlElement("w:" + edge)
        bdr.append(el)
    _set(el, val="single", sz=size, space=space, color=color)


def para_shading_style(style, fill):
    ppr = style.element.get_or_add_pPr()
    _set(ppr_child(ppr, "w:shd"), val="clear", color="auto", fill=fill)


TABLE_STYLE_XML = f"""
<w:style xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
         w:type="table" w:styleId="ISSTable">
  <w:name w:val="ISS Table"/>
  <w:basedOn w:val="TableNormal"/>
  <w:uiPriority w:val="59"/>
  <w:qFormat/>
  <w:tblPr>
    <w:tblBorders>
      <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{HAIRLINE}"/>
    </w:tblBorders>
    <w:tblCellMar>
      <w:top w:w="64" w:type="dxa"/>
      <w:left w:w="0" w:type="dxa"/>
      <w:bottom w:w="64" w:type="dxa"/>
      <w:right w:w="170" w:type="dxa"/>
    </w:tblCellMar>
  </w:tblPr>
  <w:tblStylePr w:type="firstRow">
    <w:tcPr>
      <w:tcBorders>
        <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{COPPER}"/>
      </w:tcBorders>
    </w:tcPr>
  </w:tblStylePr>
</w:style>
"""


def build_table_style(doc):
    from docx.oxml import parse_xml
    styles = doc.styles.element
    if styles.find(qn("w:style") + "[@" + qn("w:styleId") + "='ISSTable']") is None:
        styles.append(parse_xml(TABLE_STYLE_XML.strip()))


BULLET_NUM_ID = 771
NUMBER_NUM_ID = 772


def build_numbering(doc):
    """Real multi-level list definitions so nesting and renumbering survive editing."""
    from docx.oxml import parse_xml
    num_el = doc.part.numbering_part.element
    W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

    def lvl(i, fmt, text, indent, hanging, *, font=None, color=None, size=None):
        rpr = ""
        if font or color or size:
            bits = []
            if font:
                bits.append(f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:cs="{font}"/>')
            if color:
                bits.append(f'<w:color w:val="{color}"/>')
            if size:
                bits.append(f'<w:sz w:val="{int(size*2)}"/>')
            rpr = "<w:rPr>" + "".join(bits) + "</w:rPr>"
        return (f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/>'
                f'<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/>'
                f'<w:pPr><w:ind w:left="{indent}" w:hanging="{hanging}"/></w:pPr>{rpr}</w:lvl>')

    # Copper bullets — one small copper mark per line is exactly the accent's job
    # (source A §1.5 proportion rule, source B §2.2).
    bullets = "".join([
        lvl(0, "bullet", "•", 288, 216, font=SANS, color=COPPER),
        lvl(1, "bullet", "–", 576, 216, font=SANS, color=GRAPHITE),
        lvl(2, "bullet", "·", 864, 216, font=SANS, color=GRAPHITE),
    ])
    numbers = "".join([
        lvl(0, "decimal", "%1.", 288, 216, font=MONO, color=COPPER, size=9.5),
        lvl(1, "lowerLetter", "%2.", 576, 216, font=MONO, color=GRAPHITE, size=9),
        lvl(2, "lowerRoman", "%3.", 864, 216, font=MONO, color=GRAPHITE, size=9),
    ])
    for abs_id, lvls in ((BULLET_NUM_ID, bullets), (NUMBER_NUM_ID, numbers)):
        if num_el.find(f'{{{qn("w:abstractNum").split("}")[0][1:]}}}abstractNum'
                       f'[@{qn("w:abstractNumId")}="{abs_id}"]') is not None:
            continue
        xml = (f'<w:abstractNum {W} w:abstractNumId="{abs_id}">'
               f'<w:multiLevelType w:val="hybridMultilevel"/>{lvls}</w:abstractNum>')
        el = parse_xml(xml)
        first_num = num_el.find(qn("w:num"))
        if first_num is not None:
            first_num.addprevious(el)
        else:
            num_el.append(el)
        num_xml = (f'<w:num {W} w:numId="{abs_id}">'
                   f'<w:abstractNumId w:val="{abs_id}"/></w:num>')
        num_el.append(parse_xml(num_xml))


def new_list_instance(doc, abstract_id: int, start_at: int = 8000) -> int:
    """A fresh w:num for one ordered list, so a later list restarts at 1 instead
    of continuing the previous one's count."""
    from docx.oxml import parse_xml
    num_el = doc.part.numbering_part.element
    used = {int(n.get(qn("w:numId"))) for n in num_el.findall(qn("w:num"))}
    num_id = max(list(used) + [start_at - 1]) + 1
    W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    overrides = "".join(
        f'<w:lvlOverride w:ilvl="{i}"><w:startOverride w:val="1"/></w:lvlOverride>'
        for i in range(3))
    num_el.append(parse_xml(
        f'<w:num {W} w:numId="{num_id}">'
        f'<w:abstractNumId w:val="{abstract_id}"/>{overrides}</w:num>'))
    return num_id


def apply_numbering(par, num_id: int, ilvl: int):
    ppr = par._p.get_or_add_pPr()
    numpr = ppr_child(ppr, "w:numPr")
    for tag, val in (("w:ilvl", ilvl), ("w:numId", num_id)):
        el = numpr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            numpr.append(el)
        _set(el, val=val)


# --------------------------------------------------------------------------
# 5. MARKDOWN PARSER
# --------------------------------------------------------------------------
@dataclass
class Block:
    kind: str
    text: str = ""
    level: int = 0
    items: list = field(default_factory=list)
    rows: list = field(default_factory=list)
    align: list = field(default_factory=list)
    meta: dict = field(default_factory=dict)


FM_LINE = re.compile(r"^([A-Za-z0-9_-]+)\s*:\s*(.*)$")


def parse_front_matter(text: str) -> tuple[dict, str]:
    if not text.startswith("---"):
        return {}, text
    lines = text.split("\n")
    end = None
    for i in range(1, len(lines)):
        if lines[i].strip() in ("---", "..."):
            end = i
            break
    if end is None:
        return {}, text
    meta = {}
    for line in lines[1:end]:
        line = line.rstrip()
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        m = FM_LINE.match(line.strip())
        if m:
            k, v = m.group(1).lower(), m.group(2).strip()
            if len(v) >= 2 and v[0] == v[-1] and v[0] in "\"'":
                v = v[1:-1]
            meta[k] = v
    return meta, "\n".join(lines[end + 1:])


HR_RE = re.compile(r"^\s{0,3}([-*_])\s*(\1\s*){2,}$")
HEAD_RE = re.compile(r"^(#{1,6})\s+(.*?)\s*#*\s*$")
UL_RE = re.compile(r"^(\s*)[-*+]\s+(.*)$")
OL_RE = re.compile(r"^(\s*)(\d+)[.)]\s+(.*)$")
IMG_RE = re.compile(r"^\s*!\[(.*?)\]\(([^)\s]+)(?:\s+\"(.*?)\")?\)\s*$")
TABLE_SEP = re.compile(r"^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)+\|?\s*$")
PAGEBREAK = re.compile(r"^\s*(\\newpage|\\pagebreak|<!--\s*newpage\s*-->)\s*$", re.I)
CAPTION_RE = re.compile(r"^\s*(?:Caption|Table|Figure)\s*:\s*(.*)$", re.I)


def split_row(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    out, cur, esc = [], "", False
    for ch in s:
        if esc:
            cur += ch
            esc = False
        elif ch == "\\":
            esc = True
        elif ch == "|":
            out.append(cur.strip())
            cur = ""
        else:
            cur += ch
    out.append(cur.strip())
    return out


def parse_markdown(text: str) -> list[Block]:
    lines = text.replace("\r\n", "\n").split("\n")
    blocks: list[Block] = []
    i, n = 0, len(lines)
    while i < n:
        raw = lines[i]
        line = raw.rstrip()

        if not line.strip():
            i += 1
            continue

        if PAGEBREAK.match(line):
            blocks.append(Block("pagebreak"))
            i += 1
            continue

        if line.lstrip().startswith("```") or line.lstrip().startswith("~~~"):
            fence = line.lstrip()[:3]
            lang = line.lstrip()[3:].strip()
            i += 1
            buf = []
            while i < n and not lines[i].lstrip().startswith(fence):
                buf.append(lines[i])
                i += 1
            i += 1
            blocks.append(Block("code", "\n".join(buf), meta={"lang": lang}))
            continue

        if HR_RE.match(line):
            blocks.append(Block("hr"))
            i += 1
            continue

        m = HEAD_RE.match(line)
        if m:
            blocks.append(Block("heading", m.group(2).strip(), level=min(len(m.group(1)), 4)))
            i += 1
            continue

        m = IMG_RE.match(line)
        if m:
            blocks.append(Block("image", m.group(1), meta={"src": m.group(2),
                                                           "title": m.group(3) or ""}))
            i += 1
            continue

        # table: a header row followed by a separator row
        if "|" in line and i + 1 < n and TABLE_SEP.match(lines[i + 1]):
            header = split_row(line)
            aligns = []
            for spec in split_row(lines[i + 1]):
                s = spec.strip()
                if s.startswith(":") and s.endswith(":"):
                    aligns.append("center")
                elif s.endswith(":"):
                    aligns.append("right")
                elif s.startswith(":"):
                    aligns.append("left")
                else:
                    aligns.append("")
            i += 2
            rows = []
            while i < n and lines[i].strip() and "|" in lines[i]:
                rows.append(split_row(lines[i]))
                i += 1
            caption = ""
            if i < n and lines[i].strip():
                cm = CAPTION_RE.match(lines[i])
                if cm:
                    caption = cm.group(1).strip()
                    i += 1
            blocks.append(Block("table", rows=[header] + rows, align=aligns,
                                meta={"caption": caption}))
            continue

        if line.lstrip().startswith(">"):
            buf = []
            while i < n and lines[i].lstrip().startswith(">"):
                buf.append(re.sub(r"^\s*>\s?", "", lines[i]))
                i += 1
            blocks.append(Block("quote", "\n".join(buf).strip()))
            continue

        if UL_RE.match(line) or OL_RE.match(line):
            items = []
            while i < n:
                cur = lines[i]
                mu, mo = UL_RE.match(cur), OL_RE.match(cur)
                if mu:
                    indent = len(mu.group(1).replace("\t", "    "))
                    items.append({"ordered": False, "level": indent // 2,
                                  "text": mu.group(2).strip()})
                    i += 1
                elif mo:
                    indent = len(mo.group(1).replace("\t", "    "))
                    items.append({"ordered": True, "level": indent // 2,
                                  "text": mo.group(3).strip()})
                    i += 1
                elif cur.strip() and items and cur.startswith((" ", "\t")) \
                        and not HEAD_RE.match(cur) and "|" not in cur:
                    items[-1]["text"] += " " + cur.strip()   # lazy continuation
                    i += 1
                else:
                    break
            # normalise indent levels to 0,1,2
            seen = sorted({it["level"] for it in items})
            remap = {lv: min(k, 2) for k, lv in enumerate(seen)}
            for it in items:
                it["level"] = remap[it["level"]]
            blocks.append(Block("list", items=items))
            continue

        buf = [line.strip()]
        i += 1
        while i < n and lines[i].strip() and not (
            HEAD_RE.match(lines[i]) or HR_RE.match(lines[i]) or
            UL_RE.match(lines[i]) or OL_RE.match(lines[i]) or
            lines[i].lstrip().startswith((">", "```", "~~~")) or
            PAGEBREAK.match(lines[i]) or IMG_RE.match(lines[i]) or
            ("|" in lines[i] and i + 1 < n and TABLE_SEP.match(lines[i + 1]))
        ):
            buf.append(lines[i].strip())
            i += 1
        blocks.append(Block("para", " ".join(buf)))
    return blocks


# --- inline ---------------------------------------------------------------
INLINE_RE = re.compile(
    r"(?P<code>`+[^`]+?`+)"
    r"|(?P<img>!\[[^\]]*\]\([^)]*\))"
    r"|(?P<link>\[[^\]]*\]\([^)]*\))"
    r"|(?P<ref>\[\^?\d{1,3}\](?!\())"
    r"|(?P<strong>\*\*[^\s*](?:[^*]|\*(?!\*))*?\*\*)"
    r"|(?P<strong2>__[^\s_](?:[^_]|_(?!_))*?__)"
    r"|(?P<em>\*[^\s*][^*]*?\*)"
    r"|(?P<em2>\b_[^\s_][^_]*?_\b)"
    r"|(?P<url>https?://[^\s<>)\]]+)"
)


@dataclass
class Tok:
    text: str
    bold: bool = False
    italic: bool = False
    code: bool = False
    link: str = ""
    ref: bool = False


def parse_inline(text: str, bold=False, italic=False) -> list[Tok]:
    out: list[Tok] = []
    pos = 0
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            out.append(Tok(unescape(text[pos:m.start()]), bold, italic))
        kind = m.lastgroup
        s = m.group()
        if kind == "code":
            inner = s.strip("`")
            out.append(Tok(inner, code=True))
        elif kind == "img":
            out.append(Tok(unescape(re.match(r"!\[([^\]]*)\]", s).group(1)), bold, italic))
        elif kind == "link":
            mm = re.match(r"\[([^\]]*)\]\(([^)\s]*)(?:\s+\"[^\"]*\")?\)", s)
            out.append(Tok(unescape(mm.group(1)), bold, italic, link=mm.group(2)))
        elif kind == "ref":
            out.append(Tok(s.replace("^", ""), ref=True))
        elif kind in ("strong", "strong2"):
            out.extend(parse_inline(s[2:-2], True, italic))
        elif kind in ("em", "em2"):
            out.extend(parse_inline(s[1:-1], bold, True))
        elif kind == "url":
            out.append(Tok(s, link=s))
        pos = m.end()
    if pos < len(text):
        out.append(Tok(unescape(text[pos:]), bold, italic))
    return [t for t in out if t.text != ""]


def unescape(s: str) -> str:
    return re.sub(r"\\([\\`*_{}\[\]()#+\-.!|>])", r"\1", s)


# --------------------------------------------------------------------------
# 6. RENDERER
# --------------------------------------------------------------------------
_NUM = r"[$€£]?\s*\d[\d,\s]*(?:\.\d+)?"
_UNIT = r"(?:%|bp|bps|x|B|M|K|T|bn|MW|GW|kV|kW|MWh|ac|acres|mi|km|ft)"
NUMERIC = re.compile(
    # a figure, optionally a range ("12–13", "4.6–5.8"), optionally a unit
    rf"^\s*[\(\-−+]?\s*{_NUM}\s*{_UNIT}?\s*(?:[–—-]\s*{_NUM}\s*{_UNIT}?)?\s*\)?\s*$")
DASHES = {"", "-", "–", "—", "n/a", "N/A", "TBD", "——"}


def is_numeric(s: str) -> bool:
    s = re.sub(r"\*\*|__|\*|`", "", s).strip()
    return bool(s) and s not in DASHES and bool(NUMERIC.match(s))


TOC_MARK = "ZTOCMARK{:03d}Z"


class Builder:
    def __init__(self, meta: dict, src_dir: Path, art_dir: Path, *,
                 headings=None, toc_pages=None, mark_headings=False):
        self.meta = meta
        self.src_dir = src_dir
        self.art_dir = art_dir
        self.headings = headings or []      # [(level, text)] for levels 1-3
        self.toc_pages = toc_pages or {}    # heading index -> page number
        self.mark_headings = mark_headings  # pass 1: stamp locator tokens
        self.toc_idx = 0
        self.bookmark_id = 1000
        self.doc = Document()
        self.h1_count = 0
        self.fig_count = 0
        self.tbl_count = 0
        self.in_sources = False
        self.landscape = False
        self.body_sec = None
        self.chrome_refs = []
        self.numbered = str(meta.get("numbered", "true")).lower() not in ("false", "no", "0")
        build_styles(self.doc)
        set_update_fields(self.doc)
        register_fonts(self.doc)
        self._doc_props()

    # ---- document chrome ------------------------------------------------
    def _doc_props(self):
        cp = self.doc.core_properties
        cp.title = self.meta.get("title", "")
        cp.subject = self.meta.get("subtitle", "")
        cp.author = self.meta.get("author", "ISS Mining, LLC")
        cp.category = self.meta.get("classification", "CONFIDENTIAL")
        cp.comments = "Generated by build_docx.py (ISS Mining document pipeline)."

    def cover_section(self):
        s = self.doc.sections[0]
        s.page_width, s.page_height = PAGE_W, PAGE_H
        s.orientation = WD_ORIENT.PORTRAIT
        s.top_margin, s.bottom_margin = Inches(1.20), Inches(0.85)
        s.left_margin, s.right_margin = Inches(0.95), Inches(0.95)
        s.header_distance, s.footer_distance = Inches(0.4), Inches(0.4)
        return s

    def body_section(self):
        s = self.doc.add_section(WD_SECTION.NEW_PAGE)
        s.page_width, s.page_height = PAGE_W, PAGE_H
        s.orientation = WD_ORIENT.PORTRAIT
        s.top_margin, s.bottom_margin = MARGIN["top"], MARGIN["bottom"]
        s.left_margin, s.right_margin = MARGIN["left"], MARGIN["right"]
        s.header_distance, s.footer_distance = Inches(0.45), Inches(0.5)
        s.different_first_page_header_footer = False
        self._chrome(s)
        self.body_sec = s
        self.chrome_refs = snapshot_chrome_refs(s)
        return s

    def _chrome(self, section):
        """Running header and footer as full-width 2-cell tables, so they adapt
        when a wide table flips the page to landscape."""
        section.header.is_linked_to_previous = False
        section.footer.is_linked_to_previous = False

        hdr = section.header
        for p in list(hdr.paragraphs):
            p._element.getparent().remove(p._element)
        t = hdr.add_table(1, 2, Inches(6.5))
        t.autofit = False
        self._pct_table(t, bottom_border=(HAIRLINE, 4))
        left = t.cell(0, 0).paragraphs[0]
        left.style = self.doc.styles["Header"]
        fmt_run(left.add_run("ISS MINING"), font=MONO, size=7.5, color=GRAPHITE,
                tracking=TRACK_WORDMARK, caps=True)
        right = t.cell(0, 1).paragraphs[0]
        right.style = self.doc.styles["Header"]
        right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        fmt_run(right.add_run(self.meta.get("title", "")), font=SANS, size=7.5,
                color=GRAPHITE, tracking=TRACK_STATEMENT)
        for c in t.columns:
            for cell in c.cells:
                cell_margins(cell, left=0, right=0, top=0, bottom=90)

        ftr = section.footer
        for p in list(ftr.paragraphs):
            p._element.getparent().remove(p._element)
        t2 = ftr.add_table(1, 2, Inches(6.5))
        t2.autofit = False
        self._pct_table(t2, top_border=(HAIRLINE, 4))
        lf = t2.cell(0, 0).paragraphs[0]
        lf.style = self.doc.styles["Footer"]
        cls = self.meta.get("classification", "CONFIDENTIAL")
        fmt_run(lf.add_run(cls), font=MONO, size=7, color=GRAPHITE,
                tracking=TRACK_FINE, caps=True)
        rf = t2.cell(0, 1).paragraphs[0]
        rf.style = self.doc.styles["Footer"]
        rf.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        fmt_run(rf.add_run("PAGE "), font=MONO, size=7, color=GRAPHITE,
                tracking=TRACK_FINE, caps=True)
        for r in add_field(rf, " PAGE "):
            fmt_run(r, font=MONO, size=7, color=ONYX, tracking=TRACK_FIGURE)
        fmt_run(rf.add_run(" OF "), font=MONO, size=7, color=GRAPHITE,
                tracking=TRACK_FINE, caps=True)
        for r in add_field(rf, " NUMPAGES "):
            fmt_run(r, font=MONO, size=7, color=ONYX, tracking=TRACK_FIGURE)
        for c in t2.columns:
            for cell in c.cells:
                cell_margins(cell, left=0, right=0, top=80, bottom=0)

    @staticmethod
    def _pct_table(t, *, top_border=None, bottom_border=None):
        tbl = t._tbl
        tblpr = tbl.tblPr
        w = tblpr.find(qn("w:tblW"))
        if w is None:
            w = OxmlElement("w:tblW")
            tblpr.append(w)
        _set(w, w=5000, type="pct")
        _set(_ordered_child(tblpr, "w:tblLayout", ("w:tblLayout",)), type="autofit")
        ind = OxmlElement("w:tblInd")
        _set(ind, w=0, type="dxa")
        tblpr.append(ind)
        bdrs = OxmlElement("w:tblBorders")
        for edge, spec in (("top", top_border), ("bottom", bottom_border)):
            if spec:
                el = OxmlElement("w:" + edge)
                _set(el, val="single", sz=spec[1], space="0", color=spec[0])
                bdrs.append(el)
        if len(bdrs):
            tblpr.append(bdrs)
        for cell in t.rows[0].cells:
            tcw = cell._tc.get_or_add_tcPr().find(qn("w:tcW"))
            if tcw is None:
                tcw = OxmlElement("w:tcW")
                cell._tc.get_or_add_tcPr().append(tcw)
            _set(tcw, w=2500, type="pct")

    # ---- cover ----------------------------------------------------------
    def render_cover(self):
        ground, mark = build_cover_art(self.art_dir)
        doc = self.doc
        first = doc.add_paragraph()
        first.paragraph_format.space_after = Pt(0)
        first.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        first.paragraph_format.line_spacing = Pt(1)
        anchor_behind_page(first, ground, PAGE_W, PAGE_H, name="cover-ground")

        t = doc.add_table(rows=3, cols=1)
        t.alignment = WD_TABLE_ALIGNMENT.LEFT
        t.autofit = False
        ind = OxmlElement("w:tblInd")
        _set(ind, w=0, type="dxa")
        t._tbl.tblPr.append(ind)
        grid = t._tbl.find(qn("w:tblGrid"))
        for gc in grid.findall(qn("w:gridCol")):
            _set(gc, w=int(6.6 * 1440))
        t.columns[0].width = Inches(6.6)
        for r in t.rows:
            row_cant_split(r)
            for c in r.cells:
                c.width = Inches(6.6)
                cell_margins(c, left=0, right=0, top=0, bottom=0)
        row_exact_height(t.rows[0], int(0.95 * 1440))
        row_exact_height(t.rows[1], int(4.65 * 1440))
        row_exact_height(t.rows[2], int(2.75 * 1440))
        t.rows[0].cells[0].vertical_alignment = WD_ALIGN_VERTICAL.TOP
        t.rows[1].cells[0].vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
        t.rows[2].cells[0].vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM

        # --- lockup: the bracket mark + ISS MINING in mono (source B §2.4)
        c0 = t.rows[0].cells[0]
        p = c0.paragraphs[0]
        p.style = doc.styles["ISS Cover Wordmark"]
        run = p.add_run()
        run.add_picture(str(mark), width=Inches(0.22), height=Inches(0.22))
        tighten_inline_picture(run)
        fmt_run(p.add_run("  "), font=MONO, size=10, color=PAPER)
        fmt_run(p.add_run("ISS MINING"), font=MONO, size=10, color=PAPER,
                tracking=TRACK_WORDMARK, caps=True)

        # --- statement block
        c1 = t.rows[1].cells[0]
        pe = c1.paragraphs[0]
        pe.style = doc.styles["ISS Cover Eyebrow"]
        eyebrow = self.meta.get("eyebrow") or self.meta.get("document_type") or "REPORT"
        fmt_run(pe.add_run(eyebrow), font=MONO, size=8, color=COPPER_BRIGHT,
                tracking=TRACK_EYEBROW, caps=True)

        pt = c1.add_paragraph()
        pt.style = doc.styles["ISS Cover Title"]
        title = self.meta.get("title", "Untitled")
        fmt_run(pt.add_run(title), font=SANS, size=30, bold=True, color=PAPER,
                tracking=TRACK_MONUMENT)
        # the terminal full stop is copper — one character, the cheapest brand
        # mark available (source B §2.3)
        fmt_run(pt.add_run("."), font=SANS, size=30, bold=True, color=COPPER_BRIGHT,
                tracking=TRACK_MONUMENT)

        sub = self.meta.get("subtitle", "")
        if sub:
            ps = c1.add_paragraph()
            ps.style = doc.styles["ISS Cover Subtitle"]
            fmt_run(ps.add_run(sub), font=SANS, size=12.5, color=PAPER_72,
                    tracking=TRACK_STATEMENT)

        # --- the register block: hairline on the left, header row, figure/label
        #     rows (source B §3.1). It forces the cover to state its basis.
        c2 = t.rows[2].cells[0]
        head = c2.paragraphs[0]
        head.paragraph_format.space_after = Pt(7)
        head.paragraph_format.space_before = Pt(0)
        head.paragraph_format.line_spacing = 1.0
        head.paragraph_format.left_indent = Inches(0.22)
        para_border(head, "left", color=COPPER, size=8, space=14)
        para_border(head, "bottom", color=PAPER_20, size=4, space=7)
        fmt_run(head.add_run("REGISTER"), font=MONO, size=7.5, color=COPPER,
                tracking=0.22, caps=True)

        rows = []
        if self.meta.get("date"):
            rows.append(("DATE", self.meta["date"]))
        if self.meta.get("version"):
            rows.append(("VERSION", self.meta["version"]))
        if self.meta.get("prepared_for"):
            rows.append(("PREPARED FOR", self.meta["prepared_for"]))
        if self.meta.get("classification"):
            rows.append(("CLASSIFICATION", self.meta["classification"]))
        for key, val in rows:
            pk = c2.add_paragraph()
            pk.style = doc.styles["ISS Cover Key"]
            pk.paragraph_format.left_indent = Inches(0.22)
            para_border(pk, "left", color=COPPER, size=8, space=14)
            fmt_run(pk.add_run(key), font=MONO, size=7, color=PAPER_45,
                    tracking=TRACK_LABEL, caps=True)
            pv = c2.add_paragraph()
            pv.style = doc.styles["ISS Cover Value"]
            pv.paragraph_format.left_indent = Inches(0.22)
            para_border(pv, "left", color=COPPER, size=8, space=14)
            fmt_run(pv.add_run(val), font=MONO, size=9.5, color=PAPER,
                    tracking=TRACK_FIGURE, caps=True)

        note = self.meta.get("confidentiality") or (
            "This document is confidential and is issued to the named recipient only. "
            "It is not an offer to sell or a solicitation of an offer to buy securities.")
        pn = c2.add_paragraph()
        pn.paragraph_format.space_before = Pt(13)
        pn.paragraph_format.space_after = Pt(0)
        pn.paragraph_format.line_spacing = 1.35
        pn.paragraph_format.right_indent = Inches(1.1)
        fmt_run(pn.add_run(note), font=SANS, size=7.5, color=PAPER_45)

    # ---- contents -------------------------------------------------------
    def render_toc(self):
        doc = self.doc
        p = doc.add_paragraph()
        p.style = doc.styles["ISS Eyebrow"]
        p.paragraph_format.space_after = Pt(5)
        fmt_run(p.add_run("CONTENTS"), font=MONO, size=7.5, color=COPPER,
                tracking=TRACK_EYEBROW, caps=True)
        para_border(p, "bottom", color=COPPER, size=8, space=6)

        # A live TOC field whose cached result is a real, rendered contents list.
        # Word rebuilds it on F9 / print; every other reader shows the cached one.
        instr = ' TOC \\o "1-3" \\h \\z \\u '
        anchor = doc.add_paragraph()
        anchor.paragraph_format.space_before = Pt(12)
        anchor.paragraph_format.space_after = Pt(0)
        anchor.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        anchor.paragraph_format.line_spacing = Pt(2)
        r1 = anchor.add_run()
        fc = OxmlElement("w:fldChar")
        _set(fc, fldCharType="begin", dirty="true")
        r1._element.append(fc)
        r2 = anchor.add_run()
        it = OxmlElement("w:instrText")
        it.set(qn("xml:space"), "preserve")
        it.text = instr
        r2._element.append(it)
        r3 = anchor.add_run()
        sep = OxmlElement("w:fldChar")
        _set(sep, fldCharType="separate")
        r3._element.append(sep)
        for r in (r1, r2, r3):
            fmt_run(r, size=2)

        if self.headings:
            for i, (level, text) in enumerate(self.headings):
                p = doc.add_paragraph(style=doc.styles[f"TOC {level}"])
                tabs = p.paragraph_format.tab_stops
                tabs.add_tab_stop(CONTENT_W, WD_TAB_ALIGNMENT.RIGHT,
                                  WD_TAB_LEADER.DOTS)
                self.emit_tokens(p, parse_inline(text),
                                 base_size={1: 10, 2: 9.5, 3: 9}[level],
                                 base_color=ONYX if level == 1 else GRAPHITE)
                for run in p.runs:
                    fmt_run(run, bold=(level == 1) or None)
                fmt_run(p.add_run("  "), font=SANS, size=8, color=PAPER)
                fmt_run(p.add_run("\t"), font=MONO, size=8,
                        color=HAIRLINE if level > 1 else GRAPHITE)
                page = self.toc_pages.get(i)
                fmt_run(p.add_run(str(page) if page else "–"), font=MONO,
                        size=8.5, color=ONYX if level == 1 else GRAPHITE,
                        tracking=TRACK_FIGURE)
        else:
            p = doc.add_paragraph()
            fmt_run(p.add_run("Update this field in Word to build the contents."),
                    font=SANS, size=9, color=GRAPHITE, italic=True)

        close = doc.add_paragraph()
        close.paragraph_format.space_before = Pt(0)
        close.paragraph_format.space_after = Pt(0)
        close.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        close.paragraph_format.line_spacing = Pt(2)
        r5 = close.add_run()
        end = OxmlElement("w:fldChar")
        _set(end, fldCharType="end")
        r5._element.append(end)
        fmt_run(r5, size=2)
        self.page_break()

    def page_break(self):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        p.add_run().add_break(WD_BREAK.PAGE)

    # ---- inline runs ----------------------------------------------------
    def emit_tokens(self, par, tokens, *, base_size=10.5, base_font=SANS,
                    base_color=ONYX, italic_base=False):
        for t in tokens:
            if t.code:
                fmt_run(par.add_run(t.text), font=MONO, size=base_size - 1.3,
                        color=ONYX, shade=PAPER_2)
            elif t.ref:
                num = t.text.strip("[]")
                fmt_run(par.add_run("[" + num + "]"), font=MONO,
                        size=base_size - 1.5, color=COPPER, superscript=True)
            elif t.link:
                run = add_hyperlink(par, t.link)
                run.text = t.text
                is_url = t.text.startswith("http")
                fmt_run(run, font=MONO if is_url else base_font,
                        size=base_size - (1.2 if is_url else 0),
                        color=AZURE, bold=t.bold or None,
                        underline=not is_url)
            else:
                fmt_run(par.add_run(t.text), font=base_font, size=base_size,
                        bold=t.bold or None, italic=(t.italic or italic_base) or None,
                        color=base_color)

    # ---- blocks ---------------------------------------------------------
    def render(self, blocks: list[Block]):
        for idx, b in enumerate(blocks):
            getattr(self, "_" + b.kind)(b)

    def _heading(self, b: Block):
        doc = self.doc
        text = b.text
        self.in_sources = bool(re.match(r"^(sources?|references?|bibliography)$",
                                        text.strip(), re.I))
        indexed = False
        if b.level == 1:
            if not self.in_sources:
                self.h1_count += 1
            if self.numbered and not self.in_sources:
                indexed = True
                pi = doc.add_paragraph()
                pi.style = doc.styles["ISS Section Index"]
                para_keep(pi, keep_next=True)
                fmt_run(pi.add_run(f"{self.h1_count:02d}"), font=MONO, size=8,
                        color=ONYX, tracking=0.24)
                fmt_run(pi.add_run("  —  "), font=MONO, size=8, color=COPPER,
                        tracking=0.24)
                fmt_run(pi.add_run(self.meta.get("section_label", "SECTION")),
                        font=MONO, size=8, color=COPPER, tracking=0.24, caps=True)
        p = doc.add_paragraph(style=doc.styles[f"Heading {b.level}"])
        self.emit_tokens(p, parse_inline(text),
                         base_size={1: 17, 2: 12.5, 3: 10.5, 4: 8}[b.level],
                         base_font=MONO if b.level == 4 else SANS,
                         base_color=GRAPHITE if b.level == 4 else ONYX)
        para_keep(p, keep_next=True, keep_lines=True)
        if b.level == 1 and not indexed:
            p.paragraph_format.space_before = Pt(24)   # the index normally carries it
        if b.level <= 3:
            self.bookmark_id += 1
            add_bookmark(p, f"_Toc{self.bookmark_id}", self.bookmark_id)
            if self.mark_headings:
                # pass-1 locator: uppercase/digits survive PDF text extraction
                fmt_run(p.add_run(" " + TOC_MARK.format(self.toc_idx)),
                        font=MONO, size=2, color=PAPER)
            self.toc_idx += 1

    def _para(self, b: Block):
        p = self.doc.add_paragraph(style=self.doc.styles["ISS Body"])
        self.emit_tokens(p, parse_inline(b.text))

    def _quote(self, b: Block):
        doc = self.doc
        parts = [x.strip() for x in b.text.split("\n\n") if x.strip()]
        for k, part in enumerate(parts):
            p = doc.add_paragraph(style=doc.styles["ISS Callout"])
            self.emit_tokens(p, parse_inline(part.replace("\n", " ")),
                             base_size=10.5, italic_base=True)
            if k < len(parts) - 1:
                p.paragraph_format.space_after = Pt(4)

    def _list(self, b: Block):
        doc = self.doc
        ordered_id = None
        for it in b.items:
            style = "ISS Number" if it["ordered"] else "ISS Bullet"
            if self.in_sources and it["ordered"]:
                self._source_item(it)
                continue
            if it["ordered"] and ordered_id is None:
                ordered_id = new_list_instance(doc, NUMBER_NUM_ID)
            p = doc.add_paragraph(style=doc.styles[style])
            apply_numbering(p, ordered_id if it["ordered"] else BULLET_NUM_ID,
                            it["level"])
            self.emit_tokens(p, parse_inline(it["text"]), base_size=10.5)
        if b.items:
            last = doc.paragraphs[-1]
            last.paragraph_format.space_after = Pt(9)

    def _source_item(self, it):
        doc = self.doc
        p = doc.add_paragraph(style=doc.styles["ISS Source"])
        self._src_n = getattr(self, "_src_n", 0) + 1
        fmt_run(p.add_run(f"[{self._src_n}]"), font=MONO, size=8.5, color=COPPER,
                tracking=TRACK_FIGURE)
        p.add_run("\t")
        tabs = p.paragraph_format.tab_stops
        tabs.add_tab_stop(Inches(0.40), WD_TAB_ALIGNMENT.LEFT)
        self.emit_tokens(p, parse_inline(it["text"]), base_size=9)

    def _hr(self, b: Block):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(10)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p.paragraph_format.line_spacing = Pt(1)
        para_border(p, "bottom", color=RULE_SOFT, size=4, space=0)

    def _pagebreak(self, b: Block):
        self.page_break()

    def _code(self, b: Block):
        doc = self.doc
        lines = b.text.split("\n")
        for k, line in enumerate(lines):
            p = doc.add_paragraph(style=doc.styles["ISS Code"])
            p.paragraph_format.space_before = Pt(7 if k == 0 else 0)
            p.paragraph_format.space_after = Pt(9 if k == len(lines) - 1 else 0)
            fmt_run(p.add_run(line if line else " "), font=MONO, size=8.5, color=ONYX)

    def _image(self, b: Block):
        from PIL import Image as PILImage
        doc = self.doc
        src = (self.src_dir / b.meta["src"]).resolve()
        if not src.exists():
            src2 = Path(b.meta["src"]).expanduser()
            if src2.exists():
                src = src2
            else:
                p = doc.add_paragraph(style=doc.styles["ISS Caption"])
                fmt_run(p.add_run(f"[MISSING IMAGE: {b.meta['src']}]"), font=MONO,
                        size=7.5, color=COPPER_DEEP, tracking=TRACK_FINE, caps=True)
                return
        avail = LAND_CONTENT_W if self.landscape else CONTENT_W
        with PILImage.open(src) as im:
            px_w, px_h = im.size
            dpi = im.info.get("dpi", (96, 96))[0] or 96
        nat_w = Inches(px_w / dpi)
        width = min(int(nat_w), int(avail))
        height = int(width * px_h / px_w)
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(0)
        para_keep(p, keep_next=True)
        pic_run = p.add_run()
        pic_run.add_picture(str(src), width=Emu(width), height=Emu(height))
        tighten_inline_picture(pic_run)
        self.fig_count += 1
        self._caption("FIGURE", self.fig_count, b.text)

    def _caption(self, kind: str, number: int, text: str):
        """Mono index in copper (the instrument voice), then the caption itself in
        sentence case — uppercase reads as shouting once it runs past a few words."""
        cap = self.doc.add_paragraph(style=self.doc.styles["ISS Caption"])
        cap.paragraph_format.space_before = Pt(6)
        fmt_run(cap.add_run(f"{kind} {number:02d}"), font=MONO, size=7.5,
                color=COPPER, tracking=TRACK_FINE, caps=True)
        if text:
            fmt_run(cap.add_run("   ·   "), font=MONO, size=7.5, color=HAIRLINE,
                    tracking=TRACK_FINE)
            start = len(cap.runs)
            self.emit_tokens(cap, parse_inline(text), base_size=7.5,
                             base_font=MONO, base_color=GRAPHITE)
            for run in cap.runs[start:]:
                fmt_run(run, caps=False, tracking=0.055, size=7.5)

    # ---- tables ---------------------------------------------------------
    def _table(self, b: Block):
        rows = b.rows
        ncols = max(len(r) for r in rows)
        rows = [r + [""] * (ncols - len(r)) for r in rows]
        aligns = (b.align + [""] * ncols)[:ncols]
        wide = ncols >= WIDE_TABLE_COLS
        if wide and not self.landscape:
            # Carry the table's own heading (and its lead-in) onto the landscape
            # page, so the turn does not leave a near-empty portrait page behind.
            carry = self._lookback_block()
            body = self.doc.element.body
            for el in carry:
                body.remove(el)
            self._begin_landscape()
            sentinel = body.find(qn("w:sectPr"))
            for el in carry:
                sentinel.addprevious(el)
        avail = LAND_CONTENT_W if self.landscape else CONTENT_W

        if ncols >= HUGE_TABLE_COLS:
            hsize, csize = 6.5, 7.5
        elif wide:
            hsize, csize = 7, 8
        else:
            hsize, csize = 7.5, 9

        # A column is a figure column only if it is nearly all figures AND the
        # stragglers are short. A column of numbers with one wrapping sentence in
        # it is prose, and right-aligning it looks like a mistake.
        numeric_cols = []
        for c in range(ncols):
            vals = [r[c] for r in rows[1:] if r[c].strip()]
            odd = [v for v in vals if not is_numeric(v)]
            numeric_cols.append(
                bool(vals)
                and (len(vals) - len(odd)) >= 0.7 * len(vals)
                and all(len(v) <= 34 for v in odd))

        widths = self._column_widths(rows, int(avail), csize, hsize, numeric_cols)

        t = self.doc.add_table(rows=len(rows), cols=ncols)
        t.style = self.doc.styles["ISS Table"]
        t.alignment = WD_TABLE_ALIGNMENT.LEFT
        t.autofit = False
        tblpr = t._tbl.tblPr
        lay = OxmlElement("w:tblLayout")
        _set(lay, type="fixed")
        tblpr.append(lay)
        w = OxmlElement("w:tblW")
        _set(w, w=sum(widths), type="dxa")
        tblpr.append(w)
        ind = OxmlElement("w:tblInd")
        _set(ind, w=0, type="dxa")
        tblpr.append(ind)
        # The grid, not tcW, is what a fixed-layout table actually measures by.
        grid = t._tbl.find(qn("w:tblGrid"))
        for col, gc in zip(widths, grid.findall(qn("w:gridCol"))):
            _set(gc, w=int(col))

        for r_i, row in enumerate(rows):
            tr = t.rows[r_i]
            row_cant_split(tr)
            if r_i == 0:
                row_repeat_header(tr)
            for c_i in range(ncols):
                cell = t.cell(r_i, c_i)
                cell.width = Emu(int(widths[c_i] * 635))   # twips -> EMU
                cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
                al = aligns[c_i] or ("right" if numeric_cols[c_i] else "left")
                p = cell.paragraphs[0]
                if r_i == 0:
                    p.style = self.doc.styles["ISS Table Header"]
                    cell_border(cell, "bottom", color=COPPER, size=8)
                    if al == "right":
                        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    elif al == "center":
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    self.emit_tokens(p, parse_inline(row[c_i]), base_size=hsize,
                                     base_font=MONO, base_color=GRAPHITE)
                    for run in p.runs:
                        fmt_run(run, caps=True, tracking=TRACK_LABEL, size=hsize)
                else:
                    # Alignment follows the column; the mono figure face follows
                    # the cell, so a note inside a figure column stays in Inter.
                    numeric_cell = is_numeric(row[c_i]) or (
                        numeric_cols[c_i] and row[c_i].strip() in DASHES)
                    p.style = self.doc.styles[
                        "ISS Table Figure" if numeric_cell else "ISS Table Cell"]
                    p.alignment = {"right": WD_ALIGN_PARAGRAPH.RIGHT,
                                   "center": WD_ALIGN_PARAGRAPH.CENTER,
                                   "left": WD_ALIGN_PARAGRAPH.LEFT}[al]
                    self.emit_tokens(
                        p, parse_inline(row[c_i]),
                        base_size=csize - (0.5 if numeric_cell else 0),
                        base_font=MONO if numeric_cell else SANS)
                    if r_i == len(rows) - 1:
                        cell_border(cell, "bottom", color=HAIRLINE, size=4)
                cell_margins(cell,
                             left=0 if c_i == 0 else 110,
                             right=60 if al == "right" else 170)

        self.tbl_count += 1
        self._caption("TABLE", self.tbl_count, b.meta.get("caption", ""))
        if wide:
            self._end_landscape()

    @staticmethod
    def _column_widths(rows, avail_emu: int, csize: float, hsize: float = 7.5,
                       numeric=None) -> list[int]:
        """Width in proportion to the widest thing each column has to hold, in
        points rather than characters: a tracked uppercase mono header is much
        wider per character than Inter body copy, and headers are what overflow.

        The exponent compresses the spread: a column holding a 300-character
        finding needs much more room than one holding a 30-character label, but
        not ten times as much, because the long one is allowed to wrap."""
        avail = int(avail_emu / 635)            # EMU -> twips
        ncols = len(rows[0])
        numeric = numeric or [False] * ncols
        weights = []
        for c in range(ncols):
            clean = [re.sub(r"\*\*|__|`|\[|\]", "", r[c]) for r in rows]
            head_pts = len(clean[0]) * hsize * 0.77          # mono + 0.17em tracking
            adv = 0.60 if numeric[c] else 0.52               # mono vs Inter advance
            longest = max((len(x) for x in clean[1:]), default=1)
            # the second-longest cell matters too: one outlier should not set the
            # column on its own
            rest = sorted((len(x) for x in clean[1:]), reverse=True)
            typical = rest[1] if len(rest) > 1 else longest
            body_pts = (0.7 * longest + 0.3 * typical) * csize * adv
            weights.append(max(head_pts, body_pts, 18) ** 0.58)
        total = sum(weights)
        widths = [max(int(avail * w / total), 1) for w in weights]
        min_w = int(0.58 * 1440) if ncols <= 6 else int(0.46 * 1440)
        if ncols <= 4:
            min_w = int(0.85 * 1440)
        deficit = 0
        surplus_idx = []
        for i, wd in enumerate(widths):
            if wd < min_w:
                deficit += min_w - wd
                widths[i] = min_w
            else:
                surplus_idx.append(i)
        if deficit and surplus_idx:
            pool = sum(widths[i] - min_w for i in surplus_idx) or 1
            for i in surplus_idx:
                widths[i] -= int(deficit * (widths[i] - min_w) / pool)
        drift = avail - sum(widths)
        widths[max(range(ncols), key=lambda i: widths[i])] += drift
        return widths

    def _lookback_block(self, limit: int = 4) -> list:
        """The trailing paragraphs back to (and including) the nearest heading."""
        body = self.doc.element.body
        out = []
        for el in reversed(list(body)):
            if el.tag == qn("w:sectPr"):
                continue
            if el.tag != qn("w:p") or len(out) > limit:
                return []
            ppr = el.find(qn("w:pPr"))
            style = None
            if ppr is not None:
                ps = ppr.find(qn("w:pStyle"))
                if ps is not None:
                    style = ps.get(qn("w:val"))
                if ppr.find(qn("w:sectPr")) is not None:
                    return []
            out.append(el)
            if style and style.startswith("Heading"):
                prev = el.getprevious()
                if prev is not None and prev.tag == qn("w:p"):
                    pppr = prev.find(qn("w:pPr"))
                    ps = pppr.find(qn("w:pStyle")) if pppr is not None else None
                    if ps is not None and ps.get(qn("w:val")) == "ISSSectionIndex":
                        out.append(prev)
                return list(reversed(out))
        return []

    def _begin_landscape(self):
        s = self.doc.add_section(WD_SECTION.NEW_PAGE)
        s.orientation = WD_ORIENT.LANDSCAPE
        s.page_width, s.page_height = PAGE_H, PAGE_W
        s.top_margin, s.bottom_margin = LAND_MARGIN["top"], LAND_MARGIN["bottom"]
        s.left_margin, s.right_margin = LAND_MARGIN["left"], LAND_MARGIN["right"]
        s.header_distance, s.footer_distance = Inches(0.4), Inches(0.42)
        apply_chrome_refs(s, self.chrome_refs)
        self.landscape = True

    def _end_landscape(self):
        s = self.doc.add_section(WD_SECTION.NEW_PAGE)
        s.orientation = WD_ORIENT.PORTRAIT
        s.page_width, s.page_height = PAGE_W, PAGE_H
        s.top_margin, s.bottom_margin = MARGIN["top"], MARGIN["bottom"]
        s.left_margin, s.right_margin = MARGIN["left"], MARGIN["right"]
        s.header_distance, s.footer_distance = Inches(0.45), Inches(0.5)
        apply_chrome_refs(s, self.chrome_refs)
        self.landscape = False

    # ---- finish ---------------------------------------------------------
    def finish(self, out: Path):
        # Empty paragraphs that only exist to carry a sectPr must not add height.
        body = self.doc.element.body
        for p in body.findall(qn("w:p")):
            ppr = p.find(qn("w:pPr"))
            if ppr is None or ppr.find(qn("w:sectPr")) is None:
                continue
            if p.findall(qn("w:r")):
                continue
            _set(ppr_child(ppr, "w:spacing"), before=0, after=0, line=20,
                 lineRule="exact")
            rpr = ppr_child(ppr, "w:rPr")
            _set(rpr_child(rpr, "w:sz"), val=2)
            _set(rpr_child(rpr, "w:szCs"), val=2)
        self.doc.save(str(out))


# --------------------------------------------------------------------------
# 7. CLI
# --------------------------------------------------------------------------
def _assemble(meta, blocks, src_dir, art_dir, out, *, cover, toc, headings,
              toc_pages=None, mark=False):
    b = Builder(meta, src_dir, art_dir, headings=headings, toc_pages=toc_pages,
                mark_headings=mark)
    b.cover_section()
    if cover:
        b.render_cover()
    b.body_section()
    if toc:
        b.render_toc()
    b.render(blocks)
    out.parent.mkdir(parents=True, exist_ok=True)
    b.finish(out)
    return b


def resolve_toc_pages(docx_path: Path, count: int) -> dict:
    """Render once with LibreOffice and read back which page each heading fell on,
    so the contents page is populated in the PDF as well as in Word."""
    import shutil
    import subprocess
    import tempfile
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return {}
    with tempfile.TemporaryDirectory() as td:
        try:
            subprocess.run([soffice, "--headless", "--convert-to", "pdf",
                            str(docx_path), "--outdir", td],
                           check=True, capture_output=True, timeout=240)
        except Exception:
            return {}
        pdfs = list(Path(td).glob("*.pdf"))
        if not pdfs:
            return {}
        try:
            from pypdf import PdfReader
            reader = PdfReader(str(pdfs[0]))
        except Exception:
            return {}
        pages = {}
        for pno, page in enumerate(reader.pages, start=1):
            try:
                txt = page.extract_text() or ""
            except Exception:
                continue
            txt = re.sub(r"\s+", "", txt)
            for i in range(count):
                if i in pages:
                    continue
                if TOC_MARK.format(i).replace("Z", "") in txt.replace("Z", ""):
                    pages[i] = pno
        return pages


def main(argv=None):
    ap = argparse.ArgumentParser(
        description="Build an ISS Mining branded .docx from a markdown report.")
    ap.add_argument("input", type=Path)
    ap.add_argument("output", type=Path)
    ap.add_argument("--no-cover", action="store_true", help="skip the cover page")
    ap.add_argument("--no-toc", action="store_true", help="skip the contents page")
    ap.add_argument("--no-toc-pages", action="store_true",
                    help="skip the LibreOffice pre-pass that fills TOC page numbers")
    args = ap.parse_args(argv)

    text = args.input.read_text(encoding="utf-8")
    meta, body = parse_front_matter(text)
    meta.setdefault("classification", "CONFIDENTIAL")
    configure_fonts(meta.get("font_sans"), meta.get("font_mono"))
    blocks = parse_markdown(body)
    headings = [(b.level, b.text) for b in blocks
                if b.kind == "heading" and b.level <= 3]

    src_dir = args.input.resolve().parent
    # Cover artwork is a build artefact of the pipeline, not of the output
    # folder, so it lives beside the script.
    art_dir = Path(__file__).resolve().parent / "_brandart"
    toc_pages = {}
    if headings and not args.no_toc and not args.no_toc_pages:
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            probe = Path(td) / "probe.docx"
            _assemble(meta, blocks, src_dir, art_dir, probe, cover=not args.no_cover,
                      toc=True, headings=headings, mark=True)
            toc_pages = resolve_toc_pages(probe, len(headings))

    b = _assemble(meta, blocks, src_dir, art_dir, args.output,
                  cover=not args.no_cover, toc=not args.no_toc,
                  headings=headings, toc_pages=toc_pages)
    note = "" if toc_pages else "  [TOC page numbers left to Word]"
    print(f"wrote {args.output}  "
          f"({len(blocks)} blocks, {b.h1_count} sections, "
          f"{b.tbl_count} tables, {b.fig_count} figures){note}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
