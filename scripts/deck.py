#!/usr/bin/env python3
"""Netpeak deck engine: read a source, build a deck from a JSON plan, check it, render it.

  deck.py read   SOURCE                    list slides and blocks with @refs (pptx docx pdf md txt)
  deck.py slots  BASE [--slides 3,5-7]     list editable slots of any template deck
  deck.py draft  BASE SOURCE -o plan.json  slide N -> slide N plan for a ready template
  deck.py build  plan.json -o out.pptx     build + check + before/after preview
  deck.py check  DECK [--plan plan.json]   run the checks again (after hand edits)
  deck.py sheet  DECK [-o prefix]          contact sheets with true slide numbers
  deck.py slim   OFFICIAL -o assets/netpeak-2026.pptx   refresh the bundled template

Needs python-pptx and Pillow. Rendering needs LibreOffice plus pymupdf or pdftoppm.
"""
from __future__ import annotations

import argparse, contextlib, copy, difflib, glob, hashlib, importlib.util, io, json, os, re, shutil, subprocess, sys, tempfile, unicodedata, zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from lxml import etree
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.oxml.ns import qn
from pptx.shapes.graphfrm import GraphicFrame
from pptx.util import Emu, Pt

HERE = Path(__file__).resolve().parent.parent
NETPEAK = HERE / "assets" / "netpeak-2026.pptx"
CATALOG = HERE / "references" / "catalog.json"
NOTE_FILL = "EEFF41"  # designers' sticky notes and "replace me" highlights, never a brand colour
PALETTE = {"5BACEA", "000000", "FFFFFF", "E3F3FF", "F3F3F3", "B7B7B7", "FF5223",
           "001323", "0E3352", "2C6290", "5C99C8", "444746", "111111", "252525", "EFEFEF", "EEEEEE", "D9D9D9", "999999", "17313B"}
CHART_COLORS = ["5BACEA", "001323", "2C6290", "B7B7B7", "0E3352", "5C99C8"]
PLACEHOLDER = re.compile(r"lorem ipsum|текст-заповнювач|приклад нейтрального тексту|титул пункту|імʼя (та )?прізвище|"
                         r"сюди пишемо|johnsmith|\[(client|insert|dep)[^\]]*\]|silpo\.com|\bXXX\b|підзаголовок слайду", re.I)
EMU = 914400
LONG = 90  # brand guide: short headings in caps, long ones in sentence case
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def die(msg):
    sys.exit("ERROR: " + msg)


def norm(s):
    s = unicodedata.normalize("NFKC", s or "").replace("**", "")
    return re.sub(r"\s+", " ", re.sub(r"[ʼ’`´]", "'", s)).strip(" •-–—\t").casefold()


# ---------------------------------------------------------------- geometry

class Box:
    """A shape with absolute slide coordinates (group scaling applied)."""

    def __init__(self, shape, key, x, y, w, h):
        self.s, self.key, self.x, self.y, self.w, self.h = shape, key, x, y, w, h

    @property
    def text(self):
        return self.s.text_frame.text if self.s.has_text_frame else ""

    @property
    def is_pic(self):
        return self.s._element.tag == qn("p:pic")

    @property
    def fill(self):
        pr = self.s._element.find(qn("p:spPr"))
        return pr.find(qn("a:solidFill")) if pr is not None else None

    def contains(self, o, pad=30000):
        return (self.x - pad <= o.x and self.y - pad <= o.y and self.x + self.w + pad >= o.x + o.w
                and self.y + self.h + pad >= o.y + o.h and self.w * self.h > o.w * o.h)


def boxes(slide):
    out, seen = [], {}

    def rec(shapes, kx, ky, ox, oy):
        for s in shapes:
            x, y = ox + (s.left or 0) * kx, oy + (s.top or 0) * ky
            w, h = (s.width or 0) * kx, (s.height or 0) * ky
            seen[s.shape_id] = seen.get(s.shape_id, 0) + 1
            key = str(s.shape_id) + (f"_{seen[s.shape_id]}" if seen[s.shape_id] > 1 else "")
            out.append(Box(s, key, x, y, w, h))
            if s._element.tag == qn("p:grpSp"):
                xf = s._element.find(qn("p:grpSpPr") + "/" + qn("a:xfrm"))
                off = xf.find(qn("a:chOff")) if xf is not None else None
                ext = xf.find(qn("a:chExt")) if xf is not None else None
                if off is None or ext is None:
                    rec(s.shapes, kx, ky, ox, oy)
                    continue
                gx = w / (int(ext.get("cx")) or 1)
                gy = h / (int(ext.get("cy")) or 1)
                rec(s.shapes, gx, gy, x - int(off.get("x")) * gx, y - int(off.get("y")) * gy)

    rec(slide.shapes, 1, 1, 0, 0)
    return out


def reading_order(bs):
    """Row by row, left to right. Boxes of similar height that overlap vertically share a row, even when they are not aligned."""
    rows = []
    for b in sorted(bs, key=lambda b: b.y):
        for r in reversed(rows):
            o, low = r[0], min(b.h, r[0].h)
            beside = all(min(b.x + b.w, q.x + q.w) - max(b.x, q.x) < 0.5 * min(b.w, q.w) for q in r)
            if beside and min(b.y + b.h, o.y + o.h) - b.y > 0.5 * low and low > 0.5 * max(b.h, o.h) or abs(b.y - o.y) < 0.05 * EMU:
                r.append(b)
                break
        else:
            rows.append([b])
    return [b for r in rows for b in sorted(r, key=lambda b: (b.x, b.y))]


def card_order(texts, everything, slide_area):
    """Reading order that finishes one card before it starts the next. -> {key: (card or loose text, place, in a card?)}"""
    plates = [o for o in everything if not o.text.strip() and o.s._element.tag != qn("p:grpSp") and 0 < o.w * o.h < slide_area * 0.6
              and sum(o.contains(t) for t in texts) > 1]
    inside = lambda o: [q for q in plates if q is not o and o.contains(q)]
    panels = [o for o in plates if len(inside(o)) > 1]  # holds several cards, so it is not a card itself
    plates = [o for o in plates if o not in panels]
    plates = reading_order([o for o in plates if not any(q is not o and q.contains(o) for q in plates)])
    home = {t.key: next((o for o in plates if o.contains(t)), t) for t in texts}
    place = {id(u): i for i, u in enumerate(reading_order(list({id(u): u for u in home.values()}.values())))}
    return {t.key: (place[id(home[t.key])], i, home[t.key] is not t) for i, t in enumerate(reading_order(texts))}


# ---------------------------------------------------------------- text metrics

FONT_FILES = {
    False: ["/System/Library/Fonts/Supplemental/Arial.ttf", "/Library/Fonts/Arial.ttf", "C:/Windows/Fonts/arial.ttf",
            "/usr/share/fonts/**/LiberationSans-Regular.ttf", "/usr/share/fonts/**/Arimo-Regular.ttf"],
    True: ["/System/Library/Fonts/Supplemental/Arial Bold.ttf", "/Library/Fonts/Arial Bold.ttf", "C:/Windows/Fonts/arialbd.ttf",
           "/usr/share/fonts/**/LiberationSans-Bold.ttf", "/usr/share/fonts/**/Arimo-Bold.ttf"],
}
_fonts, _glyphs, _chains = {}, {}, {}


def text_width(s, size, bold):
    """Width in EMU."""
    if bold not in _fonts:
        hit = next((f for p in FONT_FILES[bold] for f in glob.glob(p, recursive=True)), None)
        _fonts[bold] = ImageFont.truetype(hit, 100) if hit else None
    f = _fonts[bold]
    units = 0.0
    for ch in s:
        w = _glyphs.get((ch, bold))
        if w is None:
            w = _glyphs[ch, bold] = f.getlength(ch) / 100 if f else (0.6 if bold else 0.55)
        units += w
    return units * size * 12700


def chain(shape):
    """The shape element, then its layout and master placeholders."""
    if shape._element in _chains:
        return _chains[shape._element]
    els = _chains[shape._element] = [shape._element]
    if getattr(shape, "is_placeholder", False):
        try:
            base = shape._base_placeholder
            while base is not None:
                els.append(base._element)
                base = getattr(base, "_base_placeholder", None)
        except Exception:
            pass
    return els


def inherited(shape, path, attr):
    for el in chain(shape):
        hit = el.find(".//" + path)
        if hit is not None and hit.get(attr) is not None:
            return hit.get(attr)


def base_size(shape):
    v = inherited(shape, "/".join(qn(t) for t in ("a:lstStyle", "a:lvl1pPr", "a:defRPr")), "sz")
    return int(v) / 100 if v else 18.0


def base_bold(shape):
    return inherited(shape, "/".join(qn(t) for t in ("a:lstStyle", "a:lvl1pPr", "a:defRPr")), "b") == "1"


def p_text(p):
    return "".join((n.text or "") if n.tag == qn("a:t") else "\v" for n in p.iter(qn("a:t"), qn("a:br")))


def text_height(shape, width, scale=1.0):
    """(height, widest single word, longest line) of the shape's text in EMU at a font scale."""
    body = shape._element.find(qn("p:txBody"))
    dsz, dbold = base_size(shape), base_bold(shape)
    fit = body.find(qn("a:bodyPr") + "/" + qn("a:normAutofit"))
    shrink = int(fit.get("fontScale", 100000)) / 100000 if fit is not None else 1
    total, widest, longest = 0.0, 0.0, 0.0
    ps = body.findall(qn("a:p"))
    while len(ps) > 1 and not p_text(ps[-1]).strip():
        ps.pop()
    for i, p in enumerate(ps):
        rprs = [r.find(qn("a:rPr")) for r in p.findall(qn("a:r"))] or [p.find(qn("a:endParaRPr"))]
        rprs = [r for r in rprs if r is not None]
        size = max([int(r.get("sz")) / 100 for r in rprs if r.get("sz")] or [dsz]) * scale * shrink
        flags = [r.get("b") for r in rprs if r.get("b")]
        bold = "1" in flags if flags else dbold
        ppr = p.find(qn("a:pPr"))
        avail, spacing, before, after = width, 1.0, 0.0, 0.0
        if ppr is not None:
            avail -= max(0, int(ppr.get("marL", 0)))
            pct = ppr.find(qn("a:lnSpc") + "/" + qn("a:spcPct"))
            spacing = int(pct.get("val").rstrip("%")) / 100000 if pct is not None else 1.0
            for tag in ("a:spcBef", "a:spcAft"):
                pts = ppr.find(qn(tag) + "/" + qn("a:spcPts"))
                if pts is not None:
                    v = int(pts.get("val")) / 100 * 12700
                    before, after = (v, after) if tag == "a:spcBef" else (before, v)
        lines = 0
        for part in p_text(p).split("\v"):
            lines, cur = lines + 1, ""
            for word in re.split(r"[ \t\n]+|(?<=-)", part):
                widest = max(widest, text_width(word, size, bold))
                trial = f"{cur} {word}".strip()
                if cur and text_width(trial, size, bold) > avail:
                    longest = max(longest, text_width(cur, size, bold))
                    lines, cur = lines + 1, word
                else:
                    cur = trial
            longest = max(longest, text_width(cur, size, bold))
        total += lines * size * 1.15 * spacing * 12700
        total += (before if i else 0) + (after if i < len(ps) - 1 else 0)
    return total, widest, longest


def insets(shape):
    path = qn("a:bodyPr")
    return [int(inherited(shape, path, a) or d) for a, d in (("lIns", 91440), ("tIns", 45720), ("rIns", 91440), ("bIns", 45720))]


def anchor(shape):
    return inherited(shape, qn("a:bodyPr"), "anchor") or "t"


def text_rect(b, ink=False):
    """Where the text really is: (x0, y0, x1, y1), not the frame. ink: as wide as its longest line."""
    l, t, r, btm = insets(b.s)
    h, _, line = text_height(b.s, max(b.w - l - r, 1))
    a = anchor(b.s)
    y0 = b.y + t if a == "t" else b.y + b.h - btm - h if a == "b" else b.y + (b.h - h) / 2
    x0, x1 = b.x + l, b.x + b.w - r
    if ink and line < x1 - x0:
        ppr = b.s._element.find(".//" + qn("a:pPr"))
        side = (ppr.get("algn") if ppr is not None else None) or inherited(b.s, qn("a:lstStyle") + "/" + qn("a:lvl1pPr"), "algn") or "l"
        gap = x1 - x0 - line
        x0, x1 = (x0 + gap / 2, x1 - gap / 2) if side == "ctr" else (x0 + gap, x1) if side == "r" else (x0, x1 - gap)
    return x0, y0, x1, y0 + h


def visible(b):
    if b.s._element.tag == qn("p:grpSp"):
        return False
    return b.is_pic or bool(b.text.strip()) or b.fill is not None or b.s._element.tag == qn("p:graphicFrame")


def room(b, others, slide_h):
    """Vertical space this text may use before it hits a neighbour, its plate or the slide edge."""
    x0, y0, x1, y1 = text_rect(b)
    top, bottom = 0.1 * EMU, slide_h - 0.1 * EMU
    mid = (y0 + y1) / 2 if anchor(b.s) == "ctr" else (y0 if anchor(b.s) == "t" else y1)
    for o in others:
        if o is b or not visible(o):
            continue
        full_bleed = o.h > slide_h * 0.95
        if o.contains(b) or (o.fill is not None and not o.text.strip() and o.x <= x0 and o.x + o.w >= x1 and o.y <= mid <= o.y + o.h):
            if not full_bleed:
                top, bottom = max(top, o.y + 40000), min(bottom, o.y + o.h - 40000)
            continue
        ox0, oy0, ox1, oy1 = text_rect(o) if o.text.strip() and o.fill is None else (o.x, o.y, o.x + o.w, o.y + o.h)
        if min(x1, ox1) - max(x0, ox0) < 30000:
            continue
        if oy0 >= mid + 20000:
            bottom = min(bottom, oy0 - 30000)
        elif oy1 <= mid - 20000:
            top = max(top, oy1 + 30000)
    a = anchor(b.s)
    return bottom - y0 if a == "t" else y1 - top if a == "b" else 2 * min(mid - top, bottom - mid)


# ---------------------------------------------------------------- text writing

INLINE = re.compile(r"\*\*(.+?)\*\*|\[([^\]]+)\]\(((?:https?://|mailto:|tel:)[^)\s]+)\)")


def upper(s):
    """Caps for headings; links, e-mails and domains keep their case."""
    return re.sub(r"\S+", lambda m: m[0] if re.search(r"@|://|\w\.[a-z]{2,}\b", m[0]) else m[0].upper(), s)


def is_caps(s):
    letters = [c for c in s if c.isalpha()]
    return len(letters) > 3 and "".join(letters).isupper()


def style_of(shape):
    """(size, bold) of the main run: slots that look the same share it."""
    runs = [r for r in shape._element.iter(qn("a:r")) if (r.findtext(qn("a:t")) or "").strip()]
    pr = max(runs, key=lambda r: len(r.findtext(qn("a:t")))).find(qn("a:rPr")) if runs else None
    b = pr.get("b") if pr is not None else None
    return max_size(shape), b == "1" if b else base_bold(shape)


def set_text(shape, value, caps=True, all_caps=False):
    """Replace text, keep the template's look.

    str: line i uses the style of template paragraph i (the last style repeats).
    list: entry i uses style i, for all of its lines.
    """
    body = shape._element.find(qn("p:txBody"))
    styles, gap = [], []
    for p in body.findall(qn("a:p")):
        if not p_text(p).strip():
            gap.append(p)
            continue
        runs = p.findall(qn("a:r"))
        main = max(runs, key=lambda r: len(r.findtext(qn("a:t")) or "")) if runs else None
        styles.append((p, main.find(qn("a:rPr")) if main is not None else None, gap if styles else [], all_caps or is_caps(p_text(p))))
        gap = []
    if not styles:
        p = body.find(qn("a:p"))
        styles = [(p, p.find(qn("a:endParaRPr")) if p is not None else None, [], False)]
    chunks = value if isinstance(value, list) else None
    lines = [(i, ln) for i, c in enumerate(chunks) for ln in str(c).split("\n")] if chunks is not None else list(enumerate(str(value).split("\n")))
    blank = next((g for st in styles for g in st[2]), None)
    if chunks is None:  # a blank line has no style of its own
        n, out = 0, []
        for _, ln in lines:
            out.append((n, ln) if ln.strip() else (None, ln))
            n += bool(ln.strip())
        lines = out
    new, last = [], -1
    if len(lines) == 1:
        lines = [(0, re.sub(r"^• ", "", lines[0][1]))]
    for i, line in lines:
        if i is None:
            new.append(copy.deepcopy(blank) if blank is not None else etree.Element(qn("a:p")))
            continue
        k = min(i, len(styles) - 1)
        p0, rpr, gaps, cap = styles[k]
        if k != last and new and p_text(new[-1]).strip():
            new += [copy.deepcopy(g) for g in gaps]
        last = k
        p = etree.Element(qn("a:p"))
        if p0 is not None and p0.find(qn("a:pPr")) is not None:
            p.append(copy.deepcopy(p0.find(qn("a:pPr"))))
        if line.startswith("• "):
            line = line[2:]
            bullet(p)
        elif p.find(qn("a:pPr") + "/" + qn("a:buAutoNum")) is not None:
            line = re.sub(r"^\d+[.)] ", "", line)  # the paragraph numbers itself

        def add(txt, bold=False, url=None):
            for j, seg in enumerate(txt.split("\v")):
                if j:
                    etree.SubElement(p, qn("a:br"))
                if not seg:
                    continue
                r = etree.SubElement(p, qn("a:r"))
                pr = copy.deepcopy(rpr) if rpr is not None else etree.Element(qn("a:rPr"))
                pr.tag = qn("a:rPr")
                for tag in ("a:hlinkClick", "a:highlight"):
                    for el in pr.findall(qn(tag)):
                        pr.remove(el)
                if bold:
                    pr.set("b", "1")
                r.append(pr)
                if url:
                    rid = shape.part.relate_to(url, R_NS + "/hyperlink", is_external=True)
                    etree.SubElement(pr, qn("a:hlinkClick")).set(qn("r:id"), rid)
                etree.SubElement(r, qn("a:t")).text = upper(seg) if cap and caps and len(line) <= LONG else seg

        pos = 0
        for m in INLINE.finditer(line):
            add(line[pos:m.start()])
            add(m[1] or m[2], bold=bool(m[1]), url=m[3])
            pos = m.end()
        add(line[pos:])
        new.append(p)
    for p in body.findall(qn("a:p")):
        body.remove(p)
    for p in new:
        body.append(p)


def bullet(p):
    """Make the paragraph a list item, unless the template's style already is one."""
    ppr = p.find(qn("a:pPr"))
    if ppr is None:
        ppr = etree.SubElement(p, qn("a:pPr"))
    if any(ppr.find(qn(t)) is not None for t in ("a:buChar", "a:buAutoNum", "a:buBlip")):
        return
    for el in ppr.findall(qn("a:buNone")):
        ppr.remove(el)
    ppr.set("marL", "171450"), ppr.set("indent", "-171450")
    before = [qn(t) for t in ("a:lnSpc", "a:spcBef", "a:spcAft", "a:buClrTx", "a:buClr", "a:buSzTx", "a:buSzPct", "a:buSzPts", "a:buFontTx", "a:buFont")]
    el = etree.Element(qn("a:buChar"))
    el.set("char", "•")
    ppr.insert(sum(c.tag in before for c in ppr), el)


def scale_text(shape, k):
    body, dsz = shape._element.find(qn("p:txBody")), base_size(shape)
    for pr in body.iter(qn("a:rPr")):
        pr.set("sz", str(int(int(pr.get("sz", dsz * 100)) / 100 * k * 2 + 0.01) * 50))  # rounded down, or the text would not fit


def same_spacing(model, shape):
    first = model._element.find(".//" + qn("a:pPr"))
    for ppr in shape._element.iter(qn("a:pPr")) if first is not None and shape is not model else []:
        tags = [qn(t) for t in ("a:lnSpc", "a:spcBef", "a:spcAft")]
        for el in [c for c in ppr if c.tag in tags]:
            ppr.remove(el)
        for i, el in enumerate(c for c in first if c.tag in tags):
            ppr.insert(i, copy.deepcopy(el))


def max_size(shape):
    sizes = [int(r.get("sz")) / 100 for r in shape._element.iter(qn("a:rPr")) if r.get("sz")]
    return max(sizes or [base_size(shape)])


def fit(group, all_boxes, slide_h, need):
    """Shrink a set of sibling slots together, down to a readable floor. Returns the ones that still overflow."""
    def worst(k):
        bad = []
        for b in group:
            l, _, r, _ = insets(b.s)
            h, word, _ = text_height(b.s, max(b.w - l - r, 1), k)
            if h > need[b.key] + min(need[b.key] * 0.04, 10000) or word > (b.w - l - r) * 1.02:
                bad.append((b, h / max(need[b.key], 1), word > (b.w - l - r) * 1.02))
        return bad
    size = max(max_size(b.s) for b in group)
    floor = min(size, 24 if size >= 40 else 18 if size >= 24 else 10 if size >= 14 else 7.5)
    k = 1.0
    while worst(k) and size * k > floor:
        k = max(k - 0.04, floor / size)
    if k < 1:
        for b in group:
            scale_text(b.s, k)
    return worst(1.0)


# ---------------------------------------------------------------- sources and @refs

def paragraphs(text):
    """The numbering behind @slide.block#2: non-empty lines, soft breaks included."""
    return [p for p in re.split(r"[\n\v]", text) if p.strip()]


def web_links(slide):
    rids = {a.get(qn("r:id")) for a in slide._element.iter(qn("a:hlinkClick"))}
    return {r.target_ref for k, r in slide.part.rels.items() if k in rids and r.is_external}


class Source:
    """slides[n] = {"title", "blocks": {id: block}, "notes"}; block = {kind, text | rows | image | chart, box}."""

    def __init__(self, path):
        self.path, self.slides, self.size = Path(path), {}, (10 * EMU, 5.625 * EMU)
        if not self.path.exists():
            die(f"no such file: {path}")
        ext = self.path.suffix.lower()
        if ext in (".pptx", ".potx"):
            self._pptx()
        elif ext == ".pdf" and self._pdf():
            pass
        else:
            self._flat(self._lines(ext))

    def _lines(self, ext):
        if ext == ".docx":
            w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
            root = etree.fromstring(zipfile.ZipFile(self.path).read("word/document.xml"))
            out = []
            for el in root.find(w + "body"):
                if el.tag == w + "tbl":
                    out.append([["".join(t.text or "" for t in c.iter(w + "t")) for c in r.findall(w + "tc")] for r in el.findall(w + "tr")])
                    continue
                for p in ([el] if el.tag == w + "p" else el.iter(w + "p")):
                    st = p.find(f"{w}pPr/{w}pStyle")
                    head = st is not None and re.match(r"(heading ?|заголовок ?|)([12])$", st.get(w + "val", ""), re.I)
                    out.append(("# " if head else "") + "".join("\v" if n.tag == w + "br" else n.text or "" for n in p.iter(w + "t", w + "br")))
            return out
        if ext == ".pdf":
            try:
                import pymupdf
                pages = [re.sub(r"(?m)^[ \t]*([•●▪◦‣·])[ \t]*\n", r"\1 ", p.get_text()) for p in pymupdf.open(str(self.path))]
            except ImportError:
                if not shutil.which("pdftotext"):
                    die("reading PDF needs pymupdf (pip install pymupdf) or poppler")
                pages = subprocess.run(["pdftotext", "-layout", str(self.path), "-"], capture_output=True, text=True).stdout.split("\f")
            return [ln for i, t in enumerate(pages, 1) if t.strip() for ln in [f"Slide {i}"] + t.splitlines()]
        return self.path.read_text(encoding="utf-8").splitlines()

    def _pdf(self):
        """Every page becomes a slide with whole paragraphs, tables and pictures. False: use plain lines instead."""
        try:
            import pymupdf
        except ImportError:
            return False
        doc = pymupdf.open(str(self.path))
        if len(doc) == 0 or doc[0].rect.width < doc[0].rect.height or any(re.search(r"(?mi)^\W*(слайд|slide)\s*\d+", p.get_text()) for p in doc):
            return False  # a document, not slides
        for n, page in enumerate(doc, 1):
            W, H = page.rect.width, page.rect.height
            self.size, found = (W * 12700, H * 12700), []
            with contextlib.redirect_stdout(io.StringIO()):  # find_tables prints an advert
                tables = [t for t in page.find_tables().tables if t.row_count > 1 and t.col_count > 1]
            for t in tables:
                rows = [[re.sub(r"\s+", " ", c or "").strip() for c in row] for row in t.extract()]
                if sum(bool(c) for row in rows for c in row) >= 0.7 * t.row_count * t.col_count:
                    found.append((t.bbox, {"kind": "table", "rows": rows}))
            solid = [b for b, _ in found]
            group = []  # [box, size, lines]: lines under each other in the same size
            for ln in (ln for b in page.get_text("dict")["blocks"] for ln in b.get("lines", [])):
                x0, y0, x1, y1 = ln["bbox"]
                text, pt = "".join(sp["text"] for sp in ln["spans"]).strip(), max([sp["size"] for sp in ln["spans"]] or [0])
                bold = bool(ln["spans"] and ln["spans"][0]["flags"] & 16)
                if not text or any(a <= (x0 + x1) / 2 <= c and t <= (y0 + y1) / 2 <= d for a, t, c, d in solid):
                    continue
                side = next((g for g in group if abs(g[2][-1][1] - y0) < pt * 0.3 and x0 >= g[2][-1][2] - 1 and x0 - g[2][-1][2] < pt), None)
                near = next((g for g in group if abs(g[1] - pt) < 0.6 and -pt * 0.6 < y0 - g[0][3] < pt * 0.7
                             and (abs(g[0][0] - x0) < pt * 2.5 or abs(g[0][0] + g[0][2] - x0 - x1) < 6)), None)
                g = side or near
                if g is None:
                    group.append([[x0, y0, x1, y1], pt, [[text, y0, x1]], bold])
                    continue
                if side:
                    g[2][-1][0], g[2][-1][2] = f"{g[2][-1][0]} {text}", x1
                else:
                    g[2].append([text, y0, x1])
                g[0] = [min(g[0][0], x0), min(g[0][1], y0), max(g[0][2], x1), max(g[0][3], y1)]
            for box, pt, lines, bold in group:
                text = lines[0][0]
                for (was, _, right), (now, _, _) in zip(lines, lines[1:]):
                    full = right > box[0] + (box[2] - box[0]) * (0.6 if now[:1].islower() else 0.85)
                    joined = full and not re.match(r"[•●▪◦‣·✅]|\d+[.)]\s", now) and not re.search(r"[.;:!?]$", was)
                    text += (" " if joined else "\n") + now
                found.append((box, {"kind": "text", "text": re.sub(r"(?m)^[●▪◦‣·]\s*", "• ", text), "pt": round(pt, 1), "look": (round(pt, 1), bold)}))
            for im in page.get_image_info(hashes=True, xrefs=True):
                x0, y0, x1, y1 = im["bbox"]
                if im["xref"] and im["colorspace"] and (x1 - x0) * (y1 - y0) < 0.9 * W * H:
                    found.append((im["bbox"], {"kind": "image", "pdf": (doc, im["xref"]), "hash": im["digest"].hex()}))
            found.sort(key=lambda f: (round(f[0][1] / H * 20), f[0][0]))
            blocks = {str(i): dict(b, box=(x0 / W, y0 / H, (x1 - x0) / W, (y1 - y0) / H), order=(0, i, False))
                      for i, ((x0, y0, x1, y1), b) in enumerate(found, 1)}
            texts = [b for b in blocks.values() if b["kind"] == "text"]
            self.slides[n] = {"title": re.sub(r"\s+", " ", max(texts, key=lambda b: b["pt"])["text"]) if texts else "", "blocks": blocks, "notes": "",
                              "links": {ln["uri"] for ln in page.get_links() if re.match(r"https?:|mailto:|tel:", ln.get("uri", ""))}}
        return True

    def _flat(self, lines):
        n = 0
        numbered = any(isinstance(x, str) and re.match(r"\W*(слайд|slide)\s*\d+", x, re.I) for x in lines)
        for ln in lines:
            m = isinstance(ln, str) and re.match(r"\W*(?:слайд|slide)\s*(\d+)\W*(.*)$", ln, re.I)
            head = isinstance(ln, str) and re.match(r"#{1,2}\s+(.*)", ln)
            if m or (head and not numbered) or not self.slides:
                n = int(m[1]) if m else n + 1
                self.slides[n] = {"title": "", "blocks": {}, "notes": ""}
                ln = m[2] if m else ln
            if isinstance(ln, str):
                ln = re.sub(r"^\s*(#{1,6}\s|[-*]\s|[•●▪◦‣·])\s*", "", ln).strip()
                if not ln:
                    continue
            s = self.slides[n]
            s["blocks"][str(len(s["blocks"]) + 1)] = {"kind": "table", "rows": ln} if isinstance(ln, list) else {"kind": "text", "text": ln}
            if not s["title"] and isinstance(ln, str):
                s["title"] = ln

    def _pptx(self):
        prs = Presentation(str(self.path))
        self.size = (prs.slide_width, prs.slide_height)
        for n, sl in enumerate(prs.slides, 1):
            blocks, big, every = {}, (0, ""), boxes(sl)
            cards = card_order([b for b in every if b.text.strip()], every, self.size[0] * self.size[1])
            for b in reading_order(every):
                el, s = b.s._element, b.s
                if el.tag == qn("p:grpSp"):
                    continue
                kind = None
                if el.tag == qn("p:graphicFrame"):
                    if s.has_table:
                        kind = {"kind": "table", "rows": [[c.text for c in r.cells] for r in s.table.rows]}
                    elif s.has_chart:
                        kind = {"kind": "chart", "chart": s.chart}
                    else:
                        kind = {"kind": "unsupported", "text": "SmartArt / embedded object"}
                elif el.find(".//" + qn("a:videoFile")) is not None:
                    kind = {"kind": "unsupported", "text": "video"}
                elif el.find(".//" + qn("a:blip")) is not None and (b.is_pic or not b.text.strip()):
                    kind = {"kind": "image", "el": el, "part": sl.part}
                elif b.text.strip():
                    kind = {"kind": "text", "text": b.text.strip("\n"), "rich": rich_text(s)}
                    if max_size(s) > big[0]:
                        big = (max_size(s), b.text)
                if kind:
                    blocks[b.key] = dict(kind, box=(b.x / self.size[0], b.y / self.size[1], b.w / self.size[0], b.h / self.size[1]),
                                         pt=max_size(s) if b.text.strip() else 0, look=style_of(s) if b.text.strip() else None, order=cards.get(b.key))
            notes = sl.notes_slide.notes_text_frame.text if sl.has_notes_slide and sl.notes_slide.notes_text_frame else ""
            self.slides[n] = {"title": re.sub(r"\s+", " ", big[1]), "blocks": blocks, "notes": notes, "links": web_links(sl),
                              "hidden": sl._element.get("show") == "0"}

    def image(self, blk):
        if "pdf" in blk:
            import pymupdf
            doc, xref = blk["pdf"]
            px, mask = pymupdf.Pixmap(doc, xref), doc.extract_image(xref).get("smask")
            px = pymupdf.Pixmap(pymupdf.csRGB, px) if px.colorspace.n != 3 else px
            mask = pymupdf.Pixmap(doc, mask) if mask and not px.alpha else None
            if mask and (mask.width, mask.height) == (px.width, px.height):
                px = pymupdf.Pixmap(px, mask)
            return px.tobytes("png"), [0] * 4
        blip = blk["el"].find(".//" + qn("a:blip"))
        rid = blip.get(qn("r:embed"))
        if not rid:
            die("image is linked, not embedded: " + str(self.path))
        blob = blk["part"].related_part(rid).blob
        rect = blk["el"].find(".//" + qn("a:srcRect"))
        crop = [max(0, int(rect.get(a, 0))) / 100000 for a in "ltrb"] if rect is not None else [0] * 4
        return blob, crop

    def get(self, ref):
        """@slide.block, @slide.block#para, @slide.block#from-to, @slide.notes"""
        m = re.fullmatch(r"@(\d+)\.(\w+)(?:#(\d+)(?:-(\d+))?)?", ref)
        if not m:
            die(f"bad reference {ref!r}; use @slide.block or @slide.block#2 or @slide.block#2-4")
        sl = self.slides.get(int(m[1])) or die(f"{ref}: source has no slide {m[1]}")
        if m[2] == "notes":
            return sl["notes"]
        blk = sl["blocks"].get(m[2]) or die(f"{ref}: no such block on source slide {m[1]}")
        if m[3]:
            ps = paragraphs(blk.get("rich", blk["text"]))
            a, z = int(m[3]), int(m[4] or m[3])
            if not 1 <= a <= z <= len(ps):
                die(f"{ref}: block has {len(ps)} paragraphs")
            return "\n".join(ps[a - 1:z])
        return blk

    def repeated_images(self):
        """Logos and backgrounds: the same picture in the same place on 3+ slides."""
        seen = {}
        for n, s in self.slides.items():
            for k, b in s["blocks"].items():
                if b["kind"] == "image" and ("pdf" in b or b["el"].find(".//" + qn("a:blip")).get(qn("r:embed"))):
                    b["hash"] = b.get("hash") or hashlib.md5(self.image(b)[0]).hexdigest()
                    b["spot"] = (b["hash"], round(b["box"][0], 1), round(b["box"][1], 1))
                    seen.setdefault(b["spot"], set()).add(n)
        return {h for h, ns in seen.items() if len(ns) >= 3}


REF = re.compile(r"@\d+\.\w+(?:#\d+(?:-\d+)?)?")


def resolve_text(v, src):
    if isinstance(v, list):
        return [resolve_text(x, src) for x in v]
    if not isinstance(v, str) or "@" not in v:
        return v if v is None else str(v)

    def sub(m):
        if src is None:
            return m[0]
        got = src.get(m[0])
        if isinstance(got, dict):
            if got["kind"] != "text":
                die(f"{m[0]} is a {got['kind']}, not text")
            got = got.get("rich", got["text"])
        return got
    return re.sub(r"(?<![\w.])" + REF.pattern, sub, v)


# ---------------------------------------------------------------- pictures, tables, charts

def load_image(spec, src, root):
    """-> (PNG/JPEG BytesIO, width, height). Applies the source crop and keeps files small."""
    crop = [0] * 4
    m = re.fullmatch(r"netpeak:(\d+)", spec)
    if m:  # a branded photo from the bundled template
        pics = [b for b in boxes(Presentation(str(NETPEAK)).slides[int(m[1]) - 1]) if b.is_pic]
        big = max(pics, key=lambda b: b.w * b.h) if pics else die(f"{spec}: no picture on that template slide")
        blob = big.s.image.blob
    elif REF.fullmatch(spec):
        blk = src.get(spec) if src else die(f"{spec}: the plan has no source")
        if blk["kind"] != "image":
            die(f"{spec} is a {blk['kind']}, not an image")
        blob, crop = src.image(blk)
    else:
        p = Path(spec).expanduser()
        p = p if p.is_absolute() else root / p
        if not p.exists():
            die(f"image not found: {p}")
        blob = p.read_bytes()
    try:
        im = Image.open(io.BytesIO(blob))
        im.load()
    except Exception:
        die(f"cannot read image {spec} (EMF, WMF and SVG must be exported to PNG first)")
    if any(crop):
        w, h = im.size
        im = im.crop((int(w * crop[0]), int(h * crop[1]), int(w * (1 - crop[2])), int(h * (1 - crop[3]))))
    im.thumbnail((2000, 2000))
    return shrink(im) + im.size


def shrink(im):
    out = io.BytesIO()
    alpha = im.mode in ("RGBA", "LA") or "transparency" in im.info
    if alpha:
        im = im.convert("RGBA")
        alpha = im.getextrema()[3][0] < 255
    if alpha or im.width * im.height < 40000:
        im.save(out, "PNG", optimize=True)
    else:
        im.convert("RGB").save(out, "JPEG", quality=88)
    out.seek(0)
    return (out,)


def put_image(slide, box, spec, src, root, how=None, others=()):
    data, iw, ih = load_image(spec, src, root)
    el = box.s._element
    if box.is_pic:
        _, rid = slide.part.get_or_add_image_part(data)
        blip = el.find(".//" + qn("a:blip"))
        for ch in list(blip):  # drops the SVG twin and recolouring of the sample picture
            blip.remove(ch)
        blip.set(qn("r:embed"), rid)
        fill = el.find(qn("p:blipFill"))
        for r in fill.findall(qn("a:srcRect")):
            fill.remove(r)
        ln = el.find(qn("p:spPr") + "/" + qn("a:ln"))
        if ln is not None and any(c.get("val", "").upper() == NOTE_FILL for c in ln.iter(qn("a:srgbClr"))):
            ln.getparent().remove(ln)  # the designers' "replace me" outline
        s = box.s
        if (how or "cover") == "cover":
            want, have = box.w / box.h, iw / ih
            cx, cy = (max(0, (1 - want / have) / 2), 0) if have > want else (0, max(0, (1 - have / want) / 2))
            s.crop_left = s.crop_right = cx
            s.crop_top = s.crop_bottom = cy
        else:
            k = min(s.width / iw, s.height / ih)
            x, right = s.left, box.x > slide.part.package.presentation_part.presentation.slide_width / 2
            if box.h < 0.6 * EMU and el.getparent().tag == qn("p:spTree"):  # a logo keeps its height and grows into the free space beside it
                side = [o.x + o.w - box.x if o.x < box.x else o.x - box.x - box.w for o in others if o is not box and visible(o)
                        and min(o.y + o.h, box.y + box.h) > max(o.y, box.y) and (o.x < box.x) == right]
                free = max(0, min([abs(v) for v in side] + [1.2 * EMU]) - 0.1 * EMU)
                k = max(k, min(s.height / ih, (s.width + free) / iw))
            w, h = int(iw * k), int(ih * k)
            left = x + s.width - w if right and w > s.width else x if w > s.width else x + (s.width - w) // 2
            s.left, s.top, s.width, s.height = left, s.top + (s.height - h) // 2, w, h
        return
    pad = 0 if how == "cover" else 0.06 * EMU
    x, y, w, h = box.x + pad, box.y + pad, box.w - 2 * pad, box.h - 2 * pad
    k = max(w / iw, h / ih) if how == "cover" else min(w / iw, h / ih)
    pic = slide.shapes.add_picture(data, 0, 0)
    if how == "cover":
        pic.crop_left = pic.crop_right = (1 - w / (iw * k)) / 2
        pic.crop_top = pic.crop_bottom = (1 - h / (ih * k)) / 2
        pw, ph = w, h
    else:
        pw, ph = iw * k, ih * k
    pic.left, pic.top, pic.width, pic.height = [Emu(int(v)) for v in (x + (w - pw) / 2, y + (h - ph) / 2, pw, ph)]
    top = el
    while top.getparent().tag == qn("p:grpSp"):
        top = top.getparent()
    top.addnext(pic._element)  # directly above its plate, below everything else


def cell_text(tc, txt):
    class _C:  # set_text needs only _element, part is unused without links
        pass
    body = tc.find(qn("a:txBody"))
    fake = _C()
    wrap = etree.Element("x")
    holder = etree.SubElement(wrap, qn("p:txBody"))
    for ch in list(body):
        holder.append(ch)
    fake._element, fake.part = wrap, None
    set_text(fake, txt, caps=False)
    for ch in list(holder):
        body.append(ch)


def put_table(box, rows, slide_h, total=False):
    if not rows or len({len(r) for r in rows}) != 1:
        die("table rows must all have the same number of cells")
    tbl = box.s._element.find(".//" + qn("a:tbl"))
    trs, grid = tbl.findall(qn("a:tr")), tbl.find(qn("a:tblGrid"))
    width = max(box.w, sum(int(g.get("w")) for g in grid))
    head, body_row, last = trs[0], trs[1] if len(trs) > 1 else trs[0], trs[-1]
    made = []
    for i, row in enumerate(rows):
        tr = copy.deepcopy(head if i == 0 else last if total and i == len(rows) - 1 else body_row)
        tcs = tr.findall(qn("a:tc"))
        for j, val in enumerate(row):
            tc = tcs[j] if j < len(tcs) else copy.deepcopy(tcs[-1])
            if j >= len(tcs):
                tr.findall(qn("a:tc"))[-1].addnext(tc)
            for a in ("gridSpan", "rowSpan", "hMerge", "vMerge"):
                tc.attrib.pop(a, None)
            cell_text(tc, "" if val is None else str(val))
        for tc in tcs[len(row):]:
            tr.remove(tc)
        made.append(tr)
    for tr in trs:
        tbl.remove(tr)
    for tr in made:
        tbl.append(tr)
    # column widths follow the longest cell, between 0.6x and 2x of an equal share
    n = len(rows[0])
    want = [min(max(max(len(str(r[j] or "")) for r in rows), 6), 60) ** 0.6 for j in range(n)]
    for g in list(grid):
        grid.remove(g)
    for w in want:
        etree.SubElement(grid, qn("a:gridCol")).set("w", str(int(width * w / sum(want))))
    room_h = slide_h - 0.12 * EMU - box.y
    for size in (None, 9, 8, 7, 6.5):
        heights = []
        for tr in made:
            hs = [0]
            for tc, g in zip(tr.findall(qn("a:tc")), grid):
                rp = tc.find(".//" + qn("a:rPr"))
                pt = size or (int(rp.get("sz")) / 100 if rp is not None and rp.get("sz") else 10)
                if size:
                    for r in tc.iter(qn("a:rPr")):
                        r.set("sz", str(int(size * 100)))
                    tcpr = tc.find(qn("a:tcPr"))
                    if tcpr is not None:
                        tcpr.set("marT", "36000"), tcpr.set("marB", "36000")
                tcpr = tc.find(qn("a:tcPr"))
                mar = [int(tcpr.get(a, d)) if tcpr is not None else d for a, d in (("marL", 91440), ("marR", 91440), ("marT", 45720), ("marB", 45720))]
                avail, lines = max(int(g.get("w")) - mar[0] - mar[1], 1), 0
                for part in "".join(p_text(p) + "\v" for p in tc.iter(qn("a:p"))).rstrip("\v").split("\v"):
                    lines, cur = lines + 1, ""
                    for word in part.split():
                        trial = f"{cur} {word}".strip()
                        if cur and text_width(trial, pt, False) > avail:
                            lines, cur = lines + 1, word
                        else:
                            cur = trial
                hs.append(lines * pt * 1.17 * 12700 + mar[2] + mar[3])
            heights.append(max(hs))
        if sum(heights) <= room_h:
            break
    spare = max(0, min(room_h, box.h) - sum(heights)) / len(made)
    for tr, h in zip(made, heights):
        tr.set("h", str(int(h + spare)))
    box.s.height = Emu(int(sum(heights) + spare * len(made)))
    return sum(heights) <= room_h


CHARTS = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "hbar": XL_CHART_TYPE.BAR_CLUSTERED, "stacked": XL_CHART_TYPE.COLUMN_STACKED,
          "line": XL_CHART_TYPE.LINE_MARKERS, "area": XL_CHART_TYPE.AREA, "pie": XL_CHART_TYPE.PIE, "donut": XL_CHART_TYPE.DOUGHNUT}


def chart_spec(spec, src):
    if not isinstance(spec, str):
        return spec
    blk = src.get(spec) if src else die(f"{spec}: the plan has no source")
    if blk["kind"] != "chart":
        die(f"{spec} is a {blk['kind']}, not a chart")
    ch = blk["chart"]
    name = str(ch.chart_type).split(".")[-1].split(" ")[0]
    kind = ("donut" if "DOUGHNUT" in name else "pie" if "PIE" in name else "line" if "LINE" in name else "area" if "AREA" in name
            else "stacked" if name.startswith("COLUMN_STACKED") else "bar" if name.startswith("COLUMN") else "hbar" if name.startswith("BAR") else None)
    if kind is None or len(ch.plots) > 1:
        die(f"{spec}: chart type {name} cannot be rebuilt; put it in as an image or write the data in the plan")
    plot = ch.plots[0]
    return {"type": kind, "cats": [str(c) for c in plot.categories], "series": {s.name: list(s.values) for s in plot.series}}


def put_chart(slide, box, spec, dark=False):
    part = spec.get("value")  # {"type": "donut", "value": 70} = a progress ring
    if part is not None:
        if not 0 <= part <= 100:
            die("chart 'value' is a percentage, 0-100")
        spec = {"type": "donut", "cats": ["a", "b"], "series": {"%": [part, 100 - part]}}
    data = CategoryChartData()
    data.categories = spec["cats"]
    for name, vals in spec["series"].items():
        if len(vals) != len(spec["cats"]):
            die(f"chart series {name!r}: {len(vals)} values for {len(spec['cats'])} categories")
        data.add_series(name, vals)
    kind = spec.get("type", "bar")
    if kind not in CHARTS:
        die(f"chart type {kind!r}; use one of {', '.join(CHARTS)}")
    pad = 0.15 * EMU
    gf = slide.shapes.add_chart(CHARTS[kind], *[Emu(int(v)) for v in (box.x + pad, box.y + pad, box.w - 2 * pad, box.h - 2 * pad)], data)
    ch, ink = gf.chart, RGBColor.from_string("FFFFFF" if dark else "000000")
    ch.font.size, ch.font.name, ch.font.color.rgb = Pt(9), "Arial", ink
    round_ = kind in ("pie", "donut")
    ch.has_title = False
    ch.has_legend = part is None and (round_ or len(spec["series"]) > 1)
    if ch.has_legend:
        ch.legend.position, ch.legend.include_in_layout = XL_LEGEND_POSITION.BOTTOM, False
    plot = ch.plots[0]
    if round_:
        fills = [plot.series[0].points[i].format.fill for i in range(len(spec["cats"]))]
    else:
        fills = [s.format.line if kind == "line" else s.format.fill for s in plot.series]
        ch.value_axis.major_gridlines.format.line.color.rgb = RGBColor.from_string("444746" if dark else "D9D9D9")
        ch.value_axis.format.line.fill.background()
        ch.category_axis.format.line.color.rgb = RGBColor.from_string("B7B7B7")
    for i, f in enumerate(fills):
        c = RGBColor.from_string(CHART_COLORS[i % len(CHART_COLORS)])
        if kind == "line":
            f.color.rgb, f.width = c, Pt(2.25)
            m = plot.series[i].marker.format
            m.fill.solid()
            m.fill.fore_color.rgb = m.line.color.rgb = c
        else:
            f.solid()
            f.fore_color.rgb = c
    if kind in ("bar", "hbar", "stacked"):
        plot.gap_width = 60
    if kind == "donut":
        hole = ch._chartSpace.find(".//" + qn("c:holeSize"))
        if hole is not None:
            hole.set("val", "72" if part is not None else "55")
    if part is None and kind != "area" and (round_ or len(spec["cats"]) * len(spec["series"]) <= 16) and not (kind == "line" and len(spec["series"]) > 1):
        plot.has_data_labels = True
        plot.data_labels.font.size, plot.data_labels.font.bold = Pt(9), True
        if spec.get("format") or kind == "stacked" or round_:
            plot.data_labels.number_format, plot.data_labels.number_format_is_linked = spec.get("format", "General"), False
        if round_ or kind == "stacked":
            for i, _ in enumerate(fills):  # white labels on dark slices, black on light ones
                light = CHART_COLORS[i % len(CHART_COLORS)] in ("5BACEA", "B7B7B7")
                lab = plot.series[0].points[i].data_label if round_ else plot.series[i].data_labels
                lab.font.color.rgb, lab.font.size, lab.font.bold = RGBColor.from_string("000000" if light else "FFFFFF"), Pt(9), True
                if round_:
                    d = lab._dLbl
                    for tag, val in (("c:showLegendKey", 0), ("c:showVal", 1), ("c:showCatName", 0), ("c:showSerName", 0), ("c:showPercent", 0), ("c:showBubbleSize", 0)):
                        el = d.find(qn(tag))
                        if el is not None:
                            el.set("val", str(val))
                else:
                    lab.show_value = True
    el = box.s._element
    while el.getparent().tag == qn("p:grpSp"):
        el = el.getparent()
    el.addnext(gf._element)


# ---------------------------------------------------------------- slides

def clone(prs, src):
    new = prs.slides.add_slide(src.slide_layout)
    tree = new.shapes._spTree
    for ch in list(tree):
        tree.remove(ch)
    for ch in src.shapes._spTree:
        tree.append(copy.deepcopy(ch))
    c_new, c_old = tree.getparent(), src.shapes._spTree.getparent()
    if c_old.find(qn("p:bg")) is not None:
        c_new.insert(0, copy.deepcopy(c_old.find(qn("p:bg"))))
    for ch in list(new._element)[1:]:
        new._element.remove(ch)
    for ch in list(src._element)[1:]:
        if ch.tag in (qn("p:clrMapOvr"), qn("p:transition")):
            new._element.append(copy.deepcopy(ch))
    ids, jumps = {}, {}
    for rid, rel in src.part.rels.items():
        kind = rel.reltype.rsplit("/", 1)[-1]
        if kind in ("slideLayout", "notesSlide"):
            continue
        if kind == "slide":
            jumps[rid] = rel.target_part
        elif rel.is_external:
            ids[rid] = new.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else:
            ids[rid] = new.part.relate_to(rel.target_part, rel.reltype)
    pending = []
    for el in new._element.iter():
        for a, v in list(el.attrib.items()):
            if a.startswith("{" + R_NS + "}"):
                if v in ids:
                    el.set(a, ids[v])
                elif v in jumps:
                    pending.append((el, a, jumps[v]))
    return new, pending


def drop_shape(b):
    p = b.s._element.getparent()
    if p is not None:
        p.remove(b.s._element)


def lookup(bs, key, where):
    return bs.get(str(key)) or die(f"{where}: no shape {key} on this template slide (run: deck.py slots)")


def cover(b, above):
    """The shape that hides this text, if any."""
    x0, y0, x1, y1 = text_rect(b, ink=True)
    area = max((x1 - x0) * (y1 - y0), 1)
    for o in above:
        solid = (o.fill is not None and o.fill.find(".//" + qn("a:alpha")) is None) or (o.is_pic and b.is_pic)
        if solid and not is_note(o):
            if max(0, min(x1, o.x + o.w) - max(x0, o.x)) * max(0, min(y1, o.y + o.h) - max(y0, o.y)) / area > 0.3:
                return o


def is_note(b):
    c = b.fill.find(qn("a:srgbClr")) if b.fill is not None else None
    return c is not None and c.get("val", "").upper() == NOTE_FILL


def build(plan, plan_path, out):
    root = Path(plan_path).resolve().parent
    base = plan.get("base", "netpeak")
    netpeak = base == "netpeak"
    base_path = NETPEAK if netpeak else (root / Path(base).expanduser())
    if netpeak and not NETPEAK.exists():
        die("the Netpeak template is not in this public copy. Set \"base\" to your own .pptx, or make it: deck.py slim OFFICIAL.pptx -o assets/netpeak-2026.pptx")
    if not base_path.exists():
        die(f"template not found: {base_path}")
    if Path(out).resolve() == base_path.resolve():
        die("output would overwrite the template")
    cat = json.loads(CATALOG.read_text(encoding="utf-8")) if netpeak else {}
    src = Source(root / Path(plan["source"]).expanduser()) if plan.get("source") else None
    prs = Presentation(str(base_path))
    originals, slide_h, warn, made, jumps, links = list(prs.slides), prs.slide_height, [], {}, [], []
    if not plan.get("slides"):
        die("the plan has no slides")
    odd = set(plan) - {"base", "source", "label", "title", "caps", "omit", "skip", "translated", "slides"}
    if odd:
        die(f"unknown plan keys {sorted(odd)}")

    for n, sp in enumerate(plan["slides"], 1):
        frm, at = sp.get("from"), f"slide {n}"
        if not isinstance(frm, int) or not 1 <= frm <= len(originals):
            die(f"{at}: 'from' must be a template slide number 1-{len(originals)}")
        entry = cat.get(str(frm), {})
        if netpeak and not entry:
            die(f"{at}: template slide {frm} is a help or divider-label page, pick one from references/catalog.md")
        extra = set(sp) - {"from", "src", "set", "img", "del", "link", "notes", "note", "caps", "title", "subtitle", "label", "text", "button",
                           "items", "images", "keep", "table", "tables", "chart", "total", "fit"}
        if extra:
            die(f"{at}: unknown plan keys {sorted(extra)}")
        slide, pend = clone(prs, originals[frm - 1])
        made.setdefault(originals[frm - 1].part, slide.part)
        jumps += [(slide,) + p for p in pend]
        slide._element.attrib.pop("show", None)
        bl = boxes(slide)
        by = {b.key: b for b in bl}
        gone, texts, groups = set(), {}, []

        def kill(keys):
            for key in keys if isinstance(keys, list) else [keys]:
                if str(key) not in gone:
                    kill_one(key)

        def kill_one(key):
            b = lookup(by, key, at)
            drop_shape(b)
            inner = {id(e) for e in b.s._element.iter()}
            gone.update(k for k, o in by.items() if id(o.s._element) in inner)

        for b in bl:
            if is_note(b):
                kill(b.key)
        kill(entry.get("drop", []))
        for key, (x, y, w, h, *anc) in entry.get("geo", {}).items():
            b = by[key]
            b.x, b.y, b.w, b.h = [v * EMU for v in (x, y, w, h)]
            b.s.left, b.s.top, b.s.width, b.s.height = [Emu(int(v)) for v in (b.x, b.y, b.w, b.h)]
            if anc:
                b.s._element.find(qn("p:txBody") + "/" + qn("a:bodyPr")).set("anchor", anc[0])
        for key, other in entry.get("like", {}).items():
            old = by[key].s._element.find(qn("p:txBody"))
            old.getparent().replace(old, copy.deepcopy(by[str(other)].s._element.find(qn("p:txBody"))))
        imgs, tables = dict(sp.get("img", {})), {}
        sets = {str(k): v for k, v in sp.get("set", {}).items()}
        keep = entry.get("prefilled", False)
        charts = sp.get("chart") or []
        charts = charts if isinstance(charts, list) else [charts]

        def first(slot):  # [id, companions...] or id
            return str(slot[0] if isinstance(slot, list) else slot)

        # named slots (Netpeak catalogue)
        for role in ("title", "subtitle", "label", "text", "button"):
            ids = entry.get(role, [])
            vals = sp.get(role, plan.get("label") if role == "label" and ids else None)
            vals = [] if vals in (None, "") else vals if isinstance(vals, list) and role == "text" else [vals]
            if len(vals) > len(ids):
                die(f"{at}: layout {frm} has {len(ids)} '{role}' slot(s), the plan gives {len(vals)}")
            for i, slot in enumerate(ids):
                if first(slot) in sets:
                    continue
                if i < len(vals) and vals[i] not in (None, ""):
                    sets[first(slot)] = vals[i]
                elif not keep:
                    kill(slot)
        slots, items = entry.get("items", []), sp.get("items", [])
        if entry.get("agenda") and items:
            num, names = map(str, entry["agenda"])
            sets[num], sets[names] = "\n".join(f"{i:02}" for i in range(1, len(items) + 1)), "\n".join(map(str, items))
            groups.append([num, names])
            items = []
        if len(items) > len(slots):
            fam = [f"{k} ({v['n']})" for k, v in cat.items() if v.get("family") == entry.get("family") and v.get("n", 0) >= len(items)]
            die(f"{at}: layout {frm} holds {len(slots)} items, the plan has {len(items)}. "
                + (f"Use {', '.join(fam)}" if fam else "Split it over two slides") + ".")
        roles = {}
        for i, slot in enumerate(slots if items or not keep else []):
            if i >= len(items):
                for v in slot.values():
                    kill(v)
                continue
            it = items[i] if isinstance(items[i], dict) else {"body" if "body" in slot or "both" in slot else "title": items[i]}
            bad = set(it) - set(slot) - ({"title", "body"} if "both" in slot else set())
            if bad:
                die(f"{at}: items of layout {frm} have {sorted(k for k in slot if k != 'with')}, not {sorted(bad)}")
            if "both" in slot:
                roles.setdefault("both", []).append(str(slot["both"]))
                body = resolve_text(it.get("body") or "", src)
                body = body if isinstance(body, list) else body.split("\n")
                sets[str(slot["both"])] = [it.get("title") or ""] + [ln for ln in body if ln.strip()]
            for role, key in slot.items():
                if role in ("both", "with"):
                    continue
                if role == "image":
                    if it.get("image"):
                        imgs[str(key)] = it["image"]
                    else:
                        kill(key)
                        warn.append(f"{at}: item {i + 1} has no image, the sample picture was removed")
                elif it.get(role) not in (None, ""):
                    sets[str(key)] = it[role]
                    roles.setdefault(role, []).append(str(key))
                elif role != "labels":
                    kill(key)
        groups += list(roles.values())
        spots = entry.get("chart", [])
        if len(charts) > len(spots) and netpeak:
            die(f"{at}: layout {frm} has {len(spots)} chart area(s), the plan gives {len(charts)}")
        areas = [a for a in entry.get("images", []) if first(a) not in [str(k) for k in spots[:len(charts)]]]
        given = sp.get("images", [])
        if len(given) > len(areas) and netpeak:
            die(f"{at}: layout {frm} has {len(areas)} free image area(s), the plan gives {len(given)}")
        for i, slot in enumerate(areas):
            if i < len(given):
                imgs[first(slot)] = given[i]
            elif first(slot) not in imgs and not keep:
                kill(slot)
                if len(areas) == 1:
                    warn.append(f"{at}: no image given, the picture area was removed; the slide may look empty")
        if not keep or items:
            kill([k for k in entry.get("sample", []) if str(k) not in imgs])
        for key in spots[len(charts):]:
            if not any(first(a) == str(key) for a in entry.get("images", [])):
                kill(key)
                warn.append(f"{at}: chart area {key} is empty and was removed")
        tlist = sp.get("tables") or ([sp["table"]] if sp.get("table") else [])
        tkeys = entry.get("table") or [b.key for b in bl if b.s._element.tag == qn("p:graphicFrame") and b.s.has_table]
        if len(tlist) > len(tkeys):
            die(f"{at}: layout {frm} has {len(tkeys)} table(s), the plan gives {len(tlist)}")
        tables = dict(zip(map(str, tkeys), tlist))
        if netpeak and not keep:
            kill(list(tkeys[len(tlist):]))
        kill(sp.get("del", []))

        for i, b in enumerate(bl):
            if b.key not in gone and b.key not in sets and b.text.strip() and cover(b, [o for o in bl[i + 1:] if o.key not in gone]):
                kill(b.key)
                warn.append(f"{at}: removed template text that was hidden behind a shape: {b.text[:30]!r}")

        if src and not netpeak:
            known = " ".join(norm(b["text"]) for b in src.slides.get(sp.get("src") if isinstance(sp.get("src"), int) else 0, {"blocks": {}})["blocks"].values() if b["kind"] == "text")
            for b in bl:
                if b.key not in gone and b.key not in sets and b.key not in map(str, sp.get("keep", [])) and b.text.strip() and norm(b.text) not in known:
                    warn.append(f"{at}: template text is still in shape {b.key}: {b.text[:40]!r} ('set' it, or list {b.key} in 'keep' or 'del')")

        # template cleanup: a text frame ends where a plate on top of it starts, item siblings share size and spacing
        heads = [first(k) for k in entry.get("title", [])]
        for i, b in enumerate(bl):
            if b.key in sets and b.key not in gone:
                for o in bl[i + 1:] + bl[:i]:
                    plate = o.fill is not None and not is_note(o) and o.w * o.h > EMU * EMU
                    plate = plate and o in bl[i + 1:]  # below the text it is just a background
                    if (o.key not in gone and (plate or b.key in heads and o.key in sets) and not o.contains(b)
                            and b.x + EMU / 2 < o.x < b.x + b.w and o.y < b.y + b.h and b.y < o.y + o.h):
                        b.s.left, b.s.top, b.s.width, b.s.height = b.s.left, b.s.top, Emu(int(b.s.width * (o.x - 0.1 * EMU - b.x) / b.w)), b.s.height
                        b.w = o.x - 0.1 * EMU - b.x
        family = {}
        for key in roles.get("both", [])[1:] if netpeak else []:  # title + body in one box: every item takes the first one's paragraphs
            mine, model = [by[k].s._element.find(qn("p:txBody")) for k in (key, roles["both"][0])]
            for p in mine.findall(qn("a:p")):
                mine.remove(p)
            for p in model.findall(qn("a:p")):
                mine.append(copy.deepcopy(p))
        for role, g in roles.items() if netpeak else []:
            twins = [by[k] for k in g if k in by and k not in gone and by[k].s.has_text_frame]
            sizes = [max_size(b.s) for b in twins]
            caps_on = any(is_caps(b.text) for b in twins)
            for b, size in zip(twins, sizes):
                family[b.key] = caps_on
                if size != min(sizes) and size < min(sizes) * 1.3:
                    scale_text(b.s, min(sizes) / size)
                if role != "both":
                    same_spacing(twins[0].s, b.s)

        for key in sp.get("keep", []):  # template text that was checked and stays: drop the "replace me" highlight
            for r in lookup(by, key, at).s._element.iter(qn("a:rPr")):
                for el in r.findall(qn("a:highlight")):
                    r.remove(el)

        # write
        sets = {k: v for k, v in sets.items() if netpeak or not isinstance(v, str) or k not in by or not by[k].s.has_text_frame or v != rich_text(by[k].s)}
        need, looks = {}, {}
        for key in sets:
            if key in by and by[key].s.has_text_frame:
                looks.setdefault(style_of(by[key].s), []).append(is_caps(by[key].text))
        for key, val in sets.items():
            b = lookup(by, key, at)
            if key in gone or not b.s.has_text_frame:
                die(f"{at}: shape {key} is removed or holds no text")
            val = resolve_text(val, src)
            l, _, r, _ = insets(b.s)
            before = text_height(b.s, max(b.w - l - r, 1))[0]
            twins = looks.get(style_of(b.s), [False])
            set_text(b.s, val, sp.get("caps", plan.get("caps", True)), all_caps=len(b.s.text_frame.paragraphs) == 1
                     and family.get(key, sum(twins) * 2 > len(twins)))
            fitel = b.s._element.find(qn("p:txBody") + "/" + qn("a:bodyPr") + "/" + qn("a:normAutofit"))
            if fitel is not None:
                fitel.attrib.clear()
            texts[key], need[key] = b, before
        for key, rows in tables.items():
            if isinstance(rows, str):
                blk = src.get(rows) if src else die(f"{rows}: the plan has no source")
                rows = blk["rows"] if blk["kind"] == "table" else die(f"{rows} is not a table")
            rows = [[resolve_text(c, src) for c in r] for r in rows]
            if not put_table(lookup(by, key, at), rows, slide_h, sp.get("total", False)):
                warn.append(f"{at}: OVERFLOW table with {len(rows)} rows runs off the slide; split it")
        for key, spec in imgs.items():
            how = spec.get("fit") if isinstance(spec, dict) else sp.get("fit")
            put_image(slide, lookup(by, key, at), spec["path"] if isinstance(spec, dict) else spec, src, root, how,
                      [b for b in bl if b.key not in gone])
        for key, spec in zip(spots, charts):
            b = lookup(by, key, at)
            put_chart(slide, b, chart_spec(spec, src), entry.get("dark", False))
            if b.is_pic:
                kill(key)
        for key, url in sp.get("link", {}).items():
            links.append((slide, lookup(by, key, at), url))

        # fit
        live = [b for k, b in by.items() if k not in gone]
        live += [b for b in boxes(slide) if b.key not in by]
        def role(name):
            ids = entry.get(name, [])
            return texts.get(first(ids[0])) if ids else None

        head, sub = role("title"), role("subtitle")
        if head and sub and sub.y > head.y and anchor(head.s) == "t":  # a long title pushes its subtitle down
            line = max_size(head.s) * 1.15 * 12700
            space = room(head, [o for o in live if o is not sub], slide_h) - text_height(sub.s, sub.w)[0] - 0.12 * EMU
            need[head.key] = max(need[head.key], min(space, 3.1 * line))
            fit([head], live, slide_h, need)
            shift = text_rect(head)[3] + 0.07 * EMU - text_rect(sub)[1]
            if shift > 0:
                sub.y += shift
                sub.s.top = Emu(int(sub.s.top + shift))
        for key, b in texts.items():
            if not (b is head and sub):
                need[key] = max(need[key] * 0.85, room(b, live, slide_h))  # sample text may overflow its own slot a little
        grouped = {k for g in groups for k in g}
        for g in [g for g in groups if g] + [[k] for k in texts if k not in grouped]:
            for b, ratio, wide in fit([texts[k] for k in g if k in texts], live, slide_h, need):
                size = len(b.text)
                why = "has a word wider than its slot" if wide else f"has {size} characters, room for about {int(size / ratio)}"
                warn.append(f"{at}: OVERFLOW shape {b.key} {b.text[:40]!r} {why}")
        note = sp.get("notes")
        if note is None and src and sp.get("src"):
            note = "\n\n".join(src.slides[s]["notes"] for s in ([sp["src"]] if isinstance(sp["src"], int) else sp["src"]) if s in src.slides and src.slides[s]["notes"])
        if note is None and not netpeak and originals[frm - 1].has_notes_slide:
            tf = originals[frm - 1].notes_slide.notes_text_frame
            note = tf.text if tf is not None else None
        if note:
            slide.notes_slide.notes_text_frame.text = resolve_text(note, src)

    for slide, el, attr, target in jumps:
        if target in made:
            el.set(attr, slide.part.relate_to(made[target], R_NS + "/slide"))
        else:
            el.getparent().remove(el)
    for slide, b, url in links:
        b.s.click_action.hyperlink.address = url
    ids = prs.slides._sldIdLst
    for sid in list(ids)[:len(originals)]:
        prs.part.drop_rel(sid.rId)
        ids.remove(sid)
    for el in list(prs.part._element.iter()):
        if isinstance(el.tag, str) and el.tag.endswith(("}sectionLst", "}custShowLst")):
            el.getparent().remove(el)
    if plan.get("title"):
        prs.core_properties.title = plan["title"]
    prs.save(str(out))
    return warn


# ---------------------------------------------------------------- checks

def source_units(blk):
    if blk["kind"] == "text":
        return [p for p in re.split(r"[\n\v]", blk["text"]) if p.strip()]
    if blk["kind"] == "table":
        return [c for r in blk["rows"] for c in r if c and c.strip()]
    return []


def deck_text(slide):
    parts = []
    for b in boxes(slide):
        if b.s._element.tag == qn("p:graphicFrame") and b.s.has_table:
            parts += [c.text for r in b.s.table.rows for c in r.cells]
        elif b.text.strip():
            parts.append(b.text)
    return norm(" \n ".join(parts))


def uncovered(unit, hay):
    """Words of a source paragraph that are missing from the deck text, or None if it is all there."""
    u = norm(unit)
    if not u or u in hay:
        return None
    bits = [norm(x) for x in re.split(r"(?<=[.!?:;])\s+|\s[–—-]\s|:\s*", u)]
    miss = [x for x in bits if x and x not in hay]
    return "; ".join(miss) or None


def check(deck, plan=None, plan_path=None):
    """-> (errors, notes). Errors block delivery."""
    prs = Presentation(str(deck))
    netpeak = plan is not None and plan.get("base", "netpeak") == "netpeak"
    errs, notes, texts = [], [], []
    for n, sl in enumerate(prs.slides, 1):
        texts.append(deck_text(sl))
        if sl._element.get("show") == "0":
            errs.append(f"slide {n}: hidden")
        bs = boxes(sl)
        for i, b in enumerate(bs):
            if is_note(b):
                errs.append(f"slide {n}: designer note still there: {b.text[:40]!r}")
            t = b.text.strip()
            if not t:
                continue
            if PLACEHOLDER.search(unicodedata.normalize("NFC", t)):
                errs.append(f"slide {n}: placeholder text {t[:50]!r} (shape {b.key})")
            hl = b.s._element.find(".//" + qn("a:highlight") + "/" + qn("a:srgbClr"))
            if hl is not None and hl.get("val", "").upper() in (NOTE_FILL, "FFFF00"):
                errs.append(f"slide {n}: 'replace me' highlight on {t[:40]!r} (shape {b.key})")
            x0, y0, x1, y1 = text_rect(b)
            if y1 > prs.slide_height * 1.005 or y0 < -0.005 * prs.slide_height or b.x > prs.slide_width:
                errs.append(f"slide {n}: text runs off the slide: {t[:40]!r} (shape {b.key})")
            o = cover(b, bs[i + 1:])
            if o:
                errs.append(f"slide {n}: text {t[:40]!r} is covered by shape {o.key}")
            if netpeak:
                for el in b.s._element.iter(qn("a:latin")):
                    if el.get("typeface") not in ("Arial", "+mn-lt", "+mj-lt"):
                        errs.append(f"slide {n}: font {el.get('typeface')} on {t[:30]!r}, brand font is Arial")
                        break
        if netpeak:
            odd = {c.get("val").upper() for c in sl._element.iter(qn("a:srgbClr"))} - PALETTE - {NOTE_FILL}
            if odd:
                notes.append(f"slide {n}: colours outside the palette: {', '.join(sorted(odd))}")
        sizes = {round(max_size(b.s)) for b in bs if b.text.strip()}
        if not texts[-1] and not any(b.is_pic for b in bs):
            errs.append(f"slide {n}: empty")

    if plan and plan.get("source"):
        root = Path(plan_path).resolve().parent
        src = Source(root / Path(plan["source"]).expanduser())
        everything = " \n ".join(texts)
        raw = json.dumps(plan, ensure_ascii=False)
        used, omit, repeated = set(REF.findall(raw)), [norm(x) for x in plan.get("omit", [])], src.repeated_images()
        skip = set(plan.get("skip", []))
        links_out = set().union(*[web_links(sl) for sl in prs.slides])
        stayed = {hashlib.md5(part.blob).hexdigest() for sl in prs.slides for part in (r.target_part for r in sl.part.rels.values() if not r.is_external)
                  if part.content_type.startswith("image/")}  # pictures the template already had
        own = set()  # texts of the deck itself that the plan replaces on purpose
        if plan.get("base") == plan["source"]:
            own = {f"@{sp['src']}.{k}" for sp in plan["slides"] if sp.get("src") == sp["from"] for k in sp.get("set", {})}
        chart_ok = any(getattr(b.s, "has_chart", False) for sl in prs.slides for b in boxes(sl))
        home = {}
        for i, sp in enumerate(plan["slides"], 1):
            for s in ([sp["src"]] if isinstance(sp.get("src"), int) else sp.get("src", [])):
                home.setdefault(s, []).append(i)
        for n, sl in src.slides.items():
            if n in skip or sl.get("hidden") and n not in home:
                notes.append(f"source slide {n} is not carried over ({'skip list' if n in skip else 'hidden in the source'})")
                continue
            if n not in home and not re.search(rf"@{n}\.", raw) and sl["blocks"]:
                units = [u for blk in sl["blocks"].values() for u in source_units(blk)]
                if not units or not plan.get("translated") and sum(bool(uncovered(u, everything)) for u in units) > len(units) / 2:
                    errs.append(f"source slide {n} ({clip(sl['title'], 50)}) is not used; add it to the plan or list {n} in 'skip'")
                    continue
            hay = " \n ".join(texts[i - 1] for i in home.get(n, []))
            for url in sorted(sl.get("links", set()) - links_out):
                if norm(url) not in omit:
                    errs.append(f"source slide {n}: link is lost: {url} (use [text](url) or 'link' in the plan)")
            for k, blk in sl["blocks"].items():
                ref = f"@{n}.{k}"
                if ref in omit:
                    continue
                if blk["kind"] == "unsupported":
                    errs.append(f"{ref}: {blk['text']} cannot be carried over; rebuild it by hand, then add {ref} to 'omit'")
                elif blk["kind"] == "image" and blk.get("spot") not in repeated and ref not in used and blk.get("hash") not in stayed:
                    errs.append(f"{ref}: source image is not used")
                elif blk["kind"] == "chart" and not (ref in used and chart_ok):
                    errs.append(f"{ref}: source chart is not used")
                for u in source_units(blk):
                    if re.fullmatch(r"\W*\d*\s*(/|of|з)?\s*\d*\W*", u) and len(u) < 9 or norm(u) in omit:
                        continue
                    miss = uncovered(u, everything)
                    if plan.get("translated"):  # other words are expected: the numbers must survive, old sentences must not
                        lost = [x for x in re.findall(r"\d+", u) if x not in re.findall(r"\d+", everything)]
                        if lost:
                            errs.append(f"{ref}: missing number {', '.join(lost)}: {u[:60]!r}")
                        elif not miss and len(re.findall(r"[^\W\d_]{3,}", u)) > 2:
                            notes.append(f"{ref}: not translated: {u[:70]!r}")
                    elif miss and ref in own:
                        notes.append(f"{ref}: changed: {u[:70]!r}")
                    elif miss:
                        errs.append(f"{ref}: missing text: {miss[:90]!r}")
                    elif hay and uncovered(u, hay):
                        notes.append(f"{ref}: text landed on another slide: {u[:50]!r}")
    return errs, notes


# ---------------------------------------------------------------- rendering

def pdf_pages(pdf, width):
    try:
        import pymupdf
        out = []
        for p in pymupdf.open(str(pdf)):
            px = p.get_pixmap(matrix=pymupdf.Matrix(width / p.rect.width, width / p.rect.width), alpha=False)
            out.append(Image.frombytes("RGB", (px.width, px.height), px.samples))
        return out
    except ImportError:
        if not shutil.which("pdftoppm"):
            raise RuntimeError("needs pymupdf (pip install pymupdf) or poppler")
        with tempfile.TemporaryDirectory() as td:
            subprocess.run(["pdftoppm", "-jpeg", "-scale-to-x", str(width), "-scale-to-y", "-1", str(pdf), td + "/p"], check=True)
            return [Image.open(f).convert("RGB") for f in sorted(glob.glob(td + "/p-*.jpg"))]


def render(deck, width=900):
    """-> list of PIL images, one per slide, hidden slides included so numbers match."""
    if Path(deck).suffix.lower() == ".pdf":
        return pdf_pages(deck, width)
    office = shutil.which("soffice") or shutil.which("libreoffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    if not Path(office).exists():
        raise RuntimeError("LibreOffice is not installed (Mac: brew install --cask libreoffice)")
    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td) / "d.pptx"
        prs = Presentation(str(deck))
        for s in prs.slides:
            s._element.attrib.pop("show", None)
        prs.save(str(tmp))
        env = dict(os.environ, SAL_USE_VCLPLUGIN="svp")
        helper = Path(__file__).resolve().parents[2] / "pptx/scripts/office/soffice.py"
        if sys.platform == "linux" and helper.exists():  # the pptx skill knows how to start LibreOffice in a closed sandbox
            try:
                spec = importlib.util.spec_from_file_location("office_helper", helper)
                mod = importlib.util.module_from_spec(spec)
                spec.loader.exec_module(mod)
                env = mod.get_soffice_env()
            except Exception:
                pass
        subprocess.run([office, f"-env:UserInstallation=file://{td}/profile", "--headless", "--convert-to", "pdf", "--outdir", td, str(tmp)],
                       capture_output=True, timeout=180, env=env)
        pdf = Path(td) / "d.pdf"
        if not pdf.exists():
            raise RuntimeError("LibreOffice could not open the deck")
        return pdf_pages(pdf, width)


def sheet(cells, prefix, cols, per):
    """cells: [(caption, image or None)]"""
    out = []
    for f in glob.glob(glob.escape(str(prefix)) + "-[0-9]*.jpg"):
        os.remove(f)
    for page in range(0, len(cells), per):
        part = cells[page:page + per]
        w = max(i.width for _, i in part if i)
        h = max(i.height for _, i in part if i)
        im = Image.new("RGB", (cols * (w + 12), -(-len(part) // cols) * (h + 26)), "#888888")
        dr = ImageDraw.Draw(im)
        for k, (cap, pic) in enumerate(part):
            x, y = (k % cols) * (w + 12) + 6, (k // cols) * (h + 26)
            dr.text((x, y + 6), cap, fill="white")
            if pic:
                im.paste(pic, (x, y + 22))
        out.append(f"{prefix}-{page // per + 1}.jpg")
        im.save(out[-1], quality=80)
    return out


def render_source(path):
    """The source does not change between rebuilds, so its pictures are kept in the temp folder."""
    st = path.stat()
    box = Path(tempfile.gettempdir()) / ("deck-src-" + hashlib.md5(f"{path}{st.st_mtime_ns}{st.st_size}".encode()).hexdigest())
    if not (box / "done").exists():
        box.mkdir(exist_ok=True)
        for i, im in enumerate(render(path, 480)):
            im.save(box / f"{i:03}.jpg", quality=88)
        (box / "done").touch()
    return [Image.open(f) for f in sorted(box.glob("*.jpg"))]


def source_deck(plan, plan_path):
    p = plan and plan.get("source") and Path(plan_path).resolve().parent / Path(plan["source"]).expanduser()
    return p if p and p.suffix.lower() in (".pptx", ".potx", ".pdf") and p.exists() else None


def preview(deck, prefix, plan=None, plan_path=None, old=None):
    src_path = source_deck(plan, plan_path)
    if src_path:
        new, old = render(deck, 480), old.result() if old else render_source(src_path)
        cells = []
        for i, im in enumerate(new, 1):
            s = plan["slides"][i - 1].get("src")
            s = s[0] if isinstance(s, list) else s
            cells += [(f"BEFORE {s or '-'}", old[s - 1] if s and s <= len(old) else None), (f"AFTER {i}  (layout {plan['slides'][i - 1]['from']})", im)]
        return sheet(cells, prefix, 4, 24)
    return sheet([(str(i), im) for i, im in enumerate(render(deck, 560), 1)], prefix, 3, 18)


# ---------------------------------------------------------------- draft: slide N -> slide N

def rich_text(shape):
    """The text with bold words as **bold**, links as [text](url) and list marks as "• " or "1. "."""
    dbold, lines, num = base_bold(shape), [], 0
    runs = [r for r in shape._element.iter(qn("a:r")) if (r.findtext(qn("a:t")) or "").strip()]
    is_bold = lambda r: (r.find(qn("a:rPr")).get("b") if r.find(qn("a:rPr")) is not None else None) in (("1", None) if dbold else ("1",))
    mixed = len({is_bold(r) for r in runs}) > 1

    def address(run):
        a = run.find(qn("a:rPr") + "/" + qn("a:hlinkClick"))
        rel = shape.part.rels.get(a.get(qn("r:id"))) if a is not None else None
        url = rel.target_ref if rel is not None and rel.is_external else ""
        return url if re.match(r"(https?://|mailto:|tel:)[^)\s]+$", url) else None

    for p in shape._element.find(qn("p:txBody")).findall(qn("a:p")):
        spans = [["", False]]
        for el in p:
            if el.tag == qn("a:br"):
                spans += [["\v", None], ["", False]]
            elif el.tag in (qn("a:r"), qn("a:fld")):
                bold = address(el) or mixed and is_bold(el)
                if spans[-1][1] != bold:
                    spans.append(["", bold])
                spans[-1][0] += el.findtext(qn("a:t")) or ""
        wrap = lambda t, b: (t if not b or not t.strip() else re.sub(r"^(\s*)(.*?)(\s*)$", lambda m: f"{m[1]}[{m[2]}]({b}){m[3]}", t, flags=re.S) if isinstance(b, str) and "]" not in t
                             else re.sub(r"^(\s*)(.*?)(\s*)$", r"\1**\2**\3", t, flags=re.S) if "*" not in t else t)
        line = "".join(wrap(t, b) for t, b in spans)
        ppr = p.find(qn("a:pPr"))
        auto = ppr is not None and ppr.find(qn("a:buAutoNum")) is not None
        num = num + 1 if auto and line.strip() else 0
        if line.strip() and auto:
            line = f"{num}. {line}"
        elif line.strip() and ppr is not None and ppr.find(qn("a:buChar")) is not None:
            line = "• " + line.lstrip()
        lines.append(line)
    return "\n".join(lines).strip("\n")


def pieces(k, b):
    """Split "title + subtitle" and "intro / Task: / Solution:" boxes, so each part can fill its own slot."""
    ps = paragraphs(b["text"])
    starts = [i for i, p in enumerate(ps) if i == 0 or len(ps) == 2 or (len(p) <= 40 and p.rstrip().endswith(":"))]
    out, total = [], sum(map(len, ps)) or 1
    for i, a in enumerate(starts):
        z = starts[i + 1] if i + 1 < len(starts) else len(ps)
        part = dict(b, text="\n".join(ps[a:z]))
        if len(ps) == 2 and b.get("look"):
            part["look"] = b["look"] + (i,)  # names and roles are two different kinds of text
        if "box" in b:
            x, y, w, h = b["box"]
            share = lambda n: sum(map(len, ps[:n])) / total
            part.update(box=(x, y + h * share(a), w, h * (share(z) - share(a))), order=(b["order"][0], b["order"][1] + i / 100, b["order"][2]))
        out.append((f"{k}#{a + 1}-{z}", part))
    return out if len(out) > 1 else [(k, b)]


def rejoin(pairs, blks):
    """A part that found no slot goes back to the part next to it."""
    ids = [k for k, _ in blks]
    for near in (-1, 1):
        for k in ids if near < 0 else ids[::-1]:
            m = re.fullmatch(r"(\w+)#(\d+)-(\d+)", k)
            if not m or k in pairs:
                continue
            for o in [o for o in pairs if pairs[o]]:
                w = re.fullmatch(r"(\w+)#(\d+)-(\d+)", o)
                if w and w[1] == m[1] and (int(w[3]) + 1 == int(m[2]) if near < 0 else int(m[3]) + 1 == int(w[2])):
                    key = pairs.pop(o)
                    pairs[f"{m[1]}#{w[2]}-{m[3]}" if near < 0 else f"{m[1]}#{m[2]}-{w[3]}"] = key
                    pairs[k] = pairs[o] = None
                    break
    return {k: key for k, key in pairs.items() if key}, {k for k, key in pairs.items() if key is None}


def covers(whole, part):
    a, z = [[int(x) for x in v.split("#")[1].split("-")] for v in (whole, part)]
    return a[0] <= z[0] and z[1] <= a[1]


def pair_pictures(pics, spots, W, H):
    """Source pictures -> template pictures by place, size and shape. -> {shape id: block id}"""
    cand = []
    for k, b in pics:
        x, y, w, h = b["box"]
        for s in spots:
            sx, sy, sw, sh = s.x / W, s.y / H, s.w / W, s.h / H
            ratio = lambda a, z: min(a, z) / max(a, z, 1e-6)
            cand.append((1 - min(1, abs(x + w / 2 - sx - sw / 2) + abs(y + h / 2 - sy - sh / 2)) + ratio(w * h, sw * sh) + ratio(w / (h or 1), sw / (sh or 1)), k, s.key))
    out = {}
    for score, k, key in sorted(cand, key=lambda c: -c[0]):
        if score > 0.9 and k not in out.values() and key not in out:
            out[key] = k
    return out


def draft(base, source, out):
    """Slide N of the source fills slide N of the template. Pairs are scored over all slides that share a structure."""
    root = Path(out).resolve().parent
    if Path(base).resolve() == Path(source).resolve():  # edit or translate a deck: the plan lists its own texts
        name = os.path.relpath(Path(base).resolve(), root)
        plan = {"base": name, "source": name, "caps": False, "slides": [
            {"from": n, "src": n, "set": {b.key: rich_text(b.s) for b in boxes(sl) if b.s.has_text_frame and b.text.strip()}}
            for n, sl in enumerate(Presentation(str(base)).slides, 1)]}
        Path(out).write_text(json.dumps(plan, ensure_ascii=False, indent=1), encoding="utf-8")
        return ["same file twice: change the texts in the plan; what you leave as it is stays untouched"]
    src, prs = Source(source), Presentation(str(base))
    W, H, slides, report, pages, shared = prs.slide_width, prs.slide_height, [], [], [], {}
    repeated, seen, guessed = src.repeated_images(), {}, []
    for sl in prs.slides:  # the template's own logos sit on nearly every slide
        for h in {(b.s.image.sha1, round(b.x / W, 2)) for b in boxes(sl) if b.is_pic and b.s._element.find(".//" + qn("a:blip")).get(qn("r:embed"))}:
            seen[h] = seen.get(h, 0) + 1
    page_no = re.compile(r"\W*\d+\s*/\s*\d+\W*")
    sig = lambda x, y, look: (round(x * 40), round(y * 40), look)

    def roles(entries):
        """[(id, text, look, order)] -> {id: (look, which one of that look in its card)}"""
        role, cards = {}, {}
        for k, _, look, order in entries:
            cards.setdefault(order[0] if order[2] else None, []).append((order, k, look))
        for home, members in cards.items():
            count = {}
            for _, k, look in sorted(members):
                count[look] = count.get(look, 0) + 1
                role[k] = (look, 0 if home is None else count[look])
        return role

    def headings(spots):
        """{id: (text, x, y, w)} -> {id: the text right above it}"""
        out = {}
        for k, (_, x, y, w) in spots.items():
            up = [(y - v[2], v[0]) for o, v in spots.items() if o != k and 0 < y - v[2] < 0.25 and min(x + w, v[1] + v[3]) - max(x, v[1]) > 0.02]
            out[k] = norm(min(up)[1]) if up else ""
        return out

    for n, sl in enumerate(prs.slides, 1):
        slides.append({"from": n, "src": n, "set": {}})
        if n not in src.slides:
            report.append(f"slide {n}: no source slide, template text stays")
            continue
        every = boxes(sl)
        slots = [b for b in reading_order(every) if b.text.strip() and not is_note(b)]
        slots = [b for b in slots if not cover(b, every[every.index(b) + 1:])]
        blks = [(k, b) for k, b in src.slides[n]["blocks"].items() if b["kind"] == "text" and not page_no.fullmatch(b["text"])]
        if len(slots) > len(blks):
            blks = [part for k, b in blks for part in pieces(k, b)]
        looks, order = {s.key: style_of(s.s) for s in slots}, card_order(slots, every, W * H)
        pics = [(k, b) for k, b in src.slides[n]["blocks"].items() if b["kind"] == "image" and b.get("spot") and b["spot"] not in repeated]
        spots = [b for b in every if b.is_pic and b.s._element.find(".//" + qn("a:blip")).get(qn("r:embed"))
                 and seen.get((b.s.image.sha1, round(b.x / W, 2)), 0) < 0.8 * len(prs.slides)
                 and not any(o.text.strip() and o.fill is not None and o.contains(b) for o in every)]  # an icon on a button
        found = pair_pictures(pics, spots, W, H)
        if found:
            slides[-1]["img"] = {}
            guessed.append(n)
        for key, k in found.items():
            s, b = next(o for o in spots if o.key == key), src.slides[n]["blocks"][k]
            same = (s.w / s.h) / ((b["box"][2] * src.size[0]) / (b["box"][3] * src.size[1]))
            slides[-1]["img"][key] = f"@{n}.{k}" if 0.7 < same < 1.4 else {"path": f"@{n}.{k}", "fit": "contain"}
        big_b, big_s = max([b.get("pt") or 1 for _, b in blks] or [1]), max([v[0] for v in looks.values()] or [1])
        pages.append((n, slots, looks, order, blks))
        over_b = headings({k: (b["text"], b["box"][0], b["box"][1], b["box"][2]) for k, b in blks if "box" in b})
        over_s = headings({s.key: (s.text, s.x / W, s.y / H, s.w / W) for s in slots})
        for i, (k, b) in enumerate(blks):
            for j, s in enumerate(slots):
                a, z = norm(b["text"]), norm(s.text)
                sim = difflib.SequenceMatcher(None, a, z).ratio()
                score = 2.5 * sim + 1 - min(1, abs(len(a) - len(z)) / max(len(a), len(z), 1))
                lines = sorted(len([x for x in re.split(r"[\n\v]", t) if x.strip()]) for t in (b["text"], s.text))
                score += 0.5 * lines[0] / max(lines[1], 1)
                if over_b.get(k) and over_s[s.key]:  # both stand under the same heading
                    score += 2 * (difflib.SequenceMatcher(None, over_b[k], over_s[s.key]).ratio() > 0.8)
                if "box" in b:
                    score += 1 - min(1, abs(b["box"][0] - s.x / W) + abs(b["box"][1] - s.y / H))
                    score += 1 - abs((b.get("pt") or big_b) / big_b - looks[s.key][0] / big_s) + 0.5 * (b["look"][1] == looks[s.key][1])
                    twin = (sig(*b["box"][:2], b["look"]), sig(s.x / W, s.y / H, looks[s.key]))
                else:
                    score += 1 - abs(i / len(blks) - j / len(slots))
                    twin = (n, k, s.key)
                shared.setdefault(twin, []).append((score, n, k, s.key))

    scores = {}
    for group in shared.values():
        for _, n, k, key in group:
            scores.setdefault(n, []).append((sum(g[0] for g in group) / len(group), k, key))

    def in_order(ids, order):  # card by card, or plainly top to bottom when some are outside the cards
        return sorted(ids, key=lambda k: order[k] if all(order[x][2] for x in ids) else order[k][1])

    for n, slots, looks, order, blks in pages:
        pairs, by, table = {}, dict(blks), {(k, key): v for v, k, key in scores.get(n, [])}
        # 1. the template already shows the same words
        wording = {}
        for k, b in blks:
            wording.setdefault(norm(b["text"]), ([], []))[0].append(k)
        for s in slots:
            if norm(s.text) in wording:
                wording[norm(s.text)][1].append(s.key)
        src_order = {k: b["order"] if "box" in b else (0, i, False) for i, (k, b) in enumerate(blks)}
        for ks, keys in wording.values():
            if len(ks) == len(keys):
                pairs.update(zip(in_order(ks, src_order), in_order(keys, order)))
        fixed = set(pairs)
        spot = {k: b["box"][:2] for k, b in blks if "box" in b}
        spot.update({s.key + "s": (s.x / W, s.y / H) for s in slots})

        def match_up(ks, keys):
            """By place when every item has a close partner (staggered cards), otherwise in reading order."""
            grid = all(max(v) - min(v) > 0.15 for ids in (ks, [o + "s" for o in keys]) for v in zip(*[spot[i] for i in ids if i in spot]))
            near, out = sorted((abs(spot[k][0] - spot[o + "s"][0]) + abs(spot[k][1] - spot[o + "s"][1]), k, o) for k in ks for o in keys if k in spot), {}
            for d, k, o in near if grid else []:
                if d < 0.25 and k not in out and o not in out.values():
                    out[k] = o
            return list(out.items()) if len(out) == len(ks) else list(zip(in_order(ks, src_order), in_order(keys, order)))

        # 2. repeated elements: look-alike blocks fill look-alike slots, card by card, so a number never meets another item's label
        entries = [(k, b["text"], b["look"], b["order"]) for k, b in blks if "box" in b and k not in fixed]
        slot_entries = [(s.key, s.text, looks[s.key], order[s.key]) for s in slots if s.key not in pairs.values()]
        rb, rs = roles(entries), roles(slot_entries)
        groups = []
        for role in (rb, rs):
            g = {}
            for k, r in role.items():
                g.setdefault(r, []).append(k)
            groups.append(g)
        combos = []
        for x in groups[0].values():
            for y in groups[1].values():
                if len(x) == len(y) > 1:
                    match = match_up(x, y)
                    regret = sum(max([table[k, key]] + [table[k, o] for o in rs if o not in y]) + max([table[k, key]] + [table[o, key] for o in rb if o not in x])
                                 - 2 * table[k, key] for k, key in match) / len(match)  # how much better the outsiders fit
                    if regret < 2:
                        combos.append((regret, match))
        for _, match in sorted(combos, key=lambda c: c[0]):
            if not any(k in pairs or key in pairs.values() for k, key in match):
                pairs.update(match)
        # 3. everything else: wording, place, size
        for _, k, key in sorted(scores.get(n, []), key=lambda c: -c[0]):
            if k not in pairs and key not in pairs.values():
                pairs[k] = key
        # 4. look-alike blocks that landed in look-alike slots keep their reading order, and so do the parts of one box
        teams = {}
        for k, key in pairs.items():
            if "#" in k:
                teams.setdefault(k.split("#")[0], []).append(k)
        for k, key in pairs.items():
            if k in rb and "#" not in k:
                teams.setdefault((rb[k], rs[key]), []).append(k)
        for ks in teams.values():
            keys = [pairs[k] for k in ks]
            pairs.update(zip(sorted(ks, key=lambda k: src_order[k][1]), sorted(keys, key=lambda o: spot[o + "s"][::-1])) if "#" in ks[0] else match_up(ks, keys))
        pairs, joined = rejoin(pairs, blks)
        slides[n - 1]["set"] = {key: f"@{n}.{k}" for k, key in pairs.items()}
        report += [f"slide {n}: NOT PLACED @{n}.{k} {b['text'][:60]!r}" for k, b in blks
                   if k not in pairs and k not in joined and not any(k.split("#")[0] == o.split("#")[0] and k != o and covers(o, k) for o in pairs)]
        report += [f"slide {n}: template text stays in shape {s.key} {s.text[:50]!r}" for s in slots if s.key not in pairs.values()]
    extra = [n for n in src.slides if n > len(slides)]
    if extra:
        report.append(f"source slides without a template slide: {extra}")
    if guessed:
        report.append(f"pictures were matched by place and size, look at them in the preview: slides {guessed}")
    plan = {"base": os.path.relpath(Path(base).resolve(), root), "source": os.path.relpath(Path(source).resolve(), root), "slides": slides}
    Path(out).write_text(json.dumps(plan, ensure_ascii=False, indent=1), encoding="utf-8")
    return report


# ---------------------------------------------------------------- listings

def clip(s, n):
    s = s.replace("\n", " ⏎ ").replace("\v", " ")
    return s if n is None or len(s) <= n else s[:n] + f"… [{len(s)} chars]"


def cmd_read(a):
    src = Source(a.file)
    rep = src.repeated_images()
    print(f"# {src.path.name}: {len(src.slides)} slides")
    for n, s in src.slides.items():
        print(f"\n## {n}. {clip(s['title'], 80)}{' [HIDDEN]' if s.get('hidden') else ''}{' [notes]' if s.get('notes') else ''}")
        for k, b in s["blocks"].items():
            pos = " ({:.0f}%,{:.0f}% {:.0f}x{:.0f}%)".format(*[v * 100 for v in b["box"]]) if "box" in b else ""
            pt = f" {b['pt']:g}pt" if b.get("pt") else ""
            if b["kind"] == "text":
                ps = len([p for p in b["text"].split("\n") if p.strip()])
                print(f"@{n}.{k}{pos}{pt}{f' ¶{ps}' if ps > 1 else ''}: {clip(b['text'], None if a.full else 400)}")
            elif b["kind"] == "table":
                print(f"@{n}.{k}{pos} TABLE {len(b['rows'])}x{len(b['rows'][0])}: " + clip(" / ".join(" | ".join(r) for r in b["rows"]), None if a.full else 300))
            elif b["kind"] == "image":
                print(f"@{n}.{k}{pos} IMAGE{' (repeated: logo or background)' if b.get('spot') in rep else ''}")
            elif b["kind"] == "chart":
                print(f"@{n}.{k}{pos} CHART {str(b['chart'].chart_type)}")
            else:
                print(f"@{n}.{k}{pos} UNSUPPORTED {b['text']}")


def cmd_slots(a):
    prs = Presentation(a.file)
    pick = {n for r in (a.slides or f"1-{len(prs.slides)}").split(",") for n in range(int(r.split("-")[0]), int(r.split("-")[-1]) + 1)}
    for n, sl in enumerate(prs.slides, 1):
        if n not in pick:
            continue
        print(f"\n## {n}{' [HIDDEN]' if sl._element.get('show') == '0' else ''}")
        for b in reading_order(boxes(sl)):
            pos = f"({b.x / EMU:.1f},{b.y / EMU:.1f} {b.w / EMU:.1f}x{b.h / EMU:.1f}in)"
            if b.text.strip():
                print(f"{b.key} {pos} {max_size(b.s):g}pt{' NOTE' if is_note(b) else ''}: {clip(b.text, 140)}")
            elif b.is_pic:
                print(f"{b.key} {pos} picture")
            elif b.s._element.tag == qn("p:graphicFrame"):
                print(f"{b.key} {pos} table/chart")
            elif b.fill is not None and b.w > EMU and b.h > EMU:
                print(f"{b.key} {pos} plate")


def cmd_slim(a):
    """Shrink the official template: keep all 126 slide numbers, drop sticky notes, fonts and image weight."""
    prs = Presentation(a.file)
    for sl in prs.slides:
        for b in boxes(sl):
            if is_note(b):
                drop_shape(b)
        for el in list(sl._element.iter(qn("a:latin"), qn("a:ea"), qn("a:cs"), qn("a:sym"))):
            if el.get("typeface") in ("Roboto", "Montserrat", "Arimo"):
                el.set("typeface", "Arial")
    fonts = prs.part._element.find(qn("p:embeddedFontLst"))
    if fonts is not None:
        for el in list(fonts.iter()):
            for k, v in el.attrib.items():
                if k.startswith("{" + R_NS + "}"):
                    prs.part.drop_rel(v)
        prs.part._element.remove(fonts)
    done = set()
    for part in prs.part.package.iter_parts():
        if part.content_type not in ("image/png", "image/jpeg") or id(part) in done or len(part.blob) < 120000:
            continue
        done.add(id(part))
        im = Image.open(io.BytesIO(part.blob))
        im.load()
        im.thumbnail((1200, 1200))
        data = shrink(im)[0].getvalue()
        if data[:2] != b"\xff\xd8" and len(data) > 300000:  # soft see-through artwork: 256 colours are enough
            buf = io.BytesIO()
            im.convert("RGBA").quantize(256, method=Image.Quantize.FASTOCTREE).save(buf, "PNG", optimize=True)
            data = buf.getvalue()
        if len(data) < len(part.blob):
            jpg = data[:2] == b"\xff\xd8"
            part._blob = data
            part._content_type = "image/jpeg" if jpg else "image/png"
            part.partname = type(part.partname)(re.sub(r"\.\w+$", ".jpg" if jpg else ".png", str(part.partname)))
    prs.save(a.out)
    print(f"{a.out}: {os.path.getsize(a.out) / 1e6:.1f} MB")


def report(errs, notes, warn):
    for w in dict.fromkeys(warn):
        print(("FIX   " if "OVERFLOW" in w else "note  ") + w)
    for e in dict.fromkeys(errs):
        print("FIX   " + e)
    for x in dict.fromkeys(notes):
        print("note  " + x)
    bad = len(set(errs)) + sum("OVERFLOW" in w for w in set(warn))
    print(f"\n{'NOT READY: ' + str(bad) + ' to fix' if bad else 'CHECKS PASSED'}")
    return bad


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("read"); p.add_argument("file"); p.add_argument("--full", action="store_true")
    p = sub.add_parser("slots"); p.add_argument("file"); p.add_argument("--slides")
    p = sub.add_parser("draft"); p.add_argument("base"); p.add_argument("source"); p.add_argument("-o", "--out", required=True)
    p = sub.add_parser("build"); p.add_argument("plan"); p.add_argument("-o", "--out", required=True); p.add_argument("--no-preview", action="store_true")
    p = sub.add_parser("check"); p.add_argument("deck"); p.add_argument("--plan")
    p = sub.add_parser("sheet"); p.add_argument("deck"); p.add_argument("-o", "--out"); p.add_argument("--plan")
    p = sub.add_parser("slim"); p.add_argument("file"); p.add_argument("-o", "--out", required=True)
    a = ap.parse_args()
    if a.cmd == "read":
        return cmd_read(a)
    if a.cmd == "slots":
        return cmd_slots(a)
    if a.cmd == "slim":
        return cmd_slim(a)
    if a.cmd == "draft":
        for r in draft(a.base, a.source, a.out):
            print(r)
        return print(f"\nplan: {a.out}")
    if a.cmd == "sheet":
        plan = json.loads(Path(a.plan).read_text(encoding="utf-8")) if a.plan else None
        return print("\n".join(preview(a.deck, a.out or str(Path(tempfile.gettempdir()) / Path(a.deck).stem), plan, a.plan)))
    plan_path = a.plan
    plan = json.loads(Path(plan_path).read_text(encoding="utf-8")) if plan_path else None
    old = None
    if a.cmd == "build" and not a.no_preview and source_deck(plan, plan_path):
        old = ThreadPoolExecutor(1).submit(render_source, source_deck(plan, plan_path))
    warn = build(plan, plan_path, a.out) if a.cmd == "build" else []
    deck = a.out if a.cmd == "build" else a.deck
    bad = report(*check(deck, plan, plan_path), warn)
    sys.stdout.flush()  # a shell with a time limit still shows the result
    if a.cmd == "build" and not a.no_preview:
        try:
            print("preview: " + "\n         ".join(preview(deck, Path(plan_path).resolve().parent / (Path(deck).stem + "_preview"), plan, plan_path, old)))
        except (RuntimeError, OSError, subprocess.SubprocessError) as e:
            print(f"NO PREVIEW: {e}. The deck was not checked by eye.")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
