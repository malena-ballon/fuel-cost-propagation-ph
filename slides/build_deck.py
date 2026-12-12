"""Build the fuel-cost propagation deck as an editable PowerPoint (python-pptx).

Look follows the team's ECG template: navy / cyan / yellow on a pale blue field,
Poppins, an underlined one-line takeaway on top of every slide, numbered
highlight markers with matching numbered notes, and a section progress bar.
"""
import copy
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_UNDERLINE
from pptx.oxml.ns import qn

NAVY, CYAN, TEAL, YEL = "0E1A5C", "3FB3DD", "1A7FA8", "F5C518"
BG1, BG2, CARD, LINE = "F7FAFD", "E9F0F7", "FFFFFF", "D9E3EE"
LCYAN, INK2, MUTE, PALE, LYEL = "E3F4FB", "46527A", "8995B0", "C9D6E6", "FFF7DA"
FUEL, LFUEL = "E8742A", "FFF1E6"   # fuel: every fuel bill and direct effect is drawn in this amber
FONT = "Poppins"
SECTIONS = ["PROBLEM", "DATA", "METHOD", "RESULTS", "RELIABILITY", "CONCLUSION"]

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]


def rgb(h):
    return RGBColor.from_string(h)


def _nostyle(s):
    st = s._element.find(qn("p:style"))
    if st is not None:
        s._element.remove(st)


# ------------------------------------------------------------------ text
def _style_run(run, size, color, bold=False, italic=False, spc=None, under=False):
    f = run.font
    f.name, f.size, f.bold, f.italic = FONT, Pt(size), bold, italic
    f.color.rgb = rgb(color)
    rPr = run._r.get_or_add_rPr()
    if spc is not None:
        rPr.set("spc", str(spc))
    if under:
        f.underline = MSO_UNDERLINE.HEAVY_LINE
        ufill = etree.SubElement(rPr, qn("a:uFill"))
        sf = etree.SubElement(ufill, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr")).set("val", YEL)
        latin = rPr.find(qn("a:latin"))
        if latin is not None:  # schema order: ... uFill before latin
            rPr.remove(ufill)
            latin.addprevious(ufill)


def text(shapes, x, y, w, h, paras, size=12, color=INK2, bold=False, align="l",
         anchor="t", spc=None, line=1.0, bullets=False, space_after=0):
    """paras: str | list of paragraphs; a paragraph is str or list of runs
    (str or (str, dict(bold, color, size, under, italic)))."""
    tb = shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.0)
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    if isinstance(paras, str):
        paras = [paras]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        p.line_spacing = line
        if space_after:
            p.space_after = Pt(space_after)
        runs = [para] if isinstance(para, (str, tuple)) else para
        if bullets:
            pPr = p._p.get_or_add_pPr()
            pPr.set("marL", str(Emu(Inches(0.17))))
            pPr.set("indent", str(-Emu(Inches(0.17))))
            bc = etree.SubElement(pPr, qn("a:buClr"))
            etree.SubElement(bc, qn("a:srgbClr")).set("val", CYAN)
            etree.SubElement(pPr, qn("a:buFont")).set("typeface", "Arial")
            etree.SubElement(pPr, qn("a:buChar")).set("char", "•")
        for r in runs:
            s, o = (r, {}) if isinstance(r, str) else r
            run = p.add_run()
            run.text = s
            _style_run(run, o.get("size", size), o.get("color", color), o.get("bold", bold),
                       o.get("italic", False), o.get("spc", spc), o.get("under", False))
    return tb


# ------------------------------------------------------------------ shapes
def box(shapes, x, y, w, h, fill=CARD, line=LINE, lw=0.75, radius=0.06, shape=MSO_SHAPE.ROUNDED_RECTANGLE):
    s = shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = radius
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(fill)
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = rgb(line)
        s.line.width = Pt(lw)
    s.shadow.inherit = False
    _nostyle(s)
    s.text_frame.text = ""
    return s


def rect(shapes, x, y, w, h, fill, line=None):
    return box(shapes, x, y, w, h, fill=fill, line=line, shape=MSO_SHAPE.RECTANGLE)


def label_in(shapes, s, txt, size=12, color="FFFFFF", bold=True, align="c"):
    tf = s.text_frame
    tf.margin_left = tf.margin_right = Inches(0.04)
    tf.margin_top = tf.margin_bottom = Inches(0.0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
    r = p.add_run()
    r.text = txt
    _style_run(r, size, color, bold)
    return s


def marker(shapes, n, x, y, d=0.27, fill=NAVY, color="FFFFFF"):
    s = shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
    s.fill.solid()
    s.fill.fore_color.rgb = rgb(fill)
    s.line.color.rgb = rgb("FFFFFF")
    s.line.width = Pt(1.25)
    s.shadow.inherit = False
    _nostyle(s)
    return label_in(shapes, s, str(n), size=10.5, color=color)


def highlight(shapes, x, y, w, h, n, color=YEL, corner="tr"):
    hl = box(shapes, x, y, w, h, fill=None, line=color, lw=2.25, radius=0.08)
    mx = x + w - 0.14 if corner.endswith("r") else x - 0.13
    my = y - 0.14 if corner.startswith("t") else y + h - 0.14
    marker(shapes, n, mx, my)
    return hl


def card(shapes, x, y, w, h, lab=None, fill=CARD, line=LINE):
    box(shapes, x, y, w, h, fill=fill, line=line)
    if lab:
        text(shapes, x + 0.22, y + 0.17, w - 0.44, 0.25, lab, size=8.5, color=TEAL, bold=True, spc=150)


def note(shapes, n, x, y, w, head, body=None, size=11, hsize=12, bullets=False):
    marker(shapes, n, x, y + 0.01)
    text(shapes, x + 0.37, y, w - 0.37, 0.3, head, size=hsize, color=NAVY, bold=True)
    if body:
        text(shapes, x + 0.37, y + 0.3, w - 0.37, 0.9, body, size=size, color=INK2, line=1.05, bullets=bullets)


def arrow(shapes, x, y, w, h=0.22, color=PALE):
    s = shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = rgb(color)
    s.line.fill.background()
    s.shadow.inherit = False
    _nostyle(s)
    return s


def banner(shapes, x, y, w, h, pill, body):
    box(shapes, x, y, w, h, fill=NAVY, line=None, radius=0.12)
    pw = 0.3 + 0.105 * len(pill)
    p = box(shapes, x + 0.25, y + h / 2 - 0.15, pw, 0.3, fill=CYAN, line=None, radius=0.5)
    label_in(shapes, p, pill, size=8, color=NAVY)
    p.text_frame.word_wrap = False
    p.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().set("spc", "120")
    text(shapes, x + 0.45 + pw, y + 0.08, w - pw - 0.7, h - 0.16, body, size=12.5, color="FFFFFF",
         bold=False, anchor="m", line=1.05)


def group(shapes):
    return shapes.add_group_shape()


# ------------------------------------------------------------------ slide frame
def background(slide):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    s.fill.gradient()
    s.fill.gradient_angle = 90
    st = s.fill.gradient_stops
    st[0].color.rgb, st[0].position = rgb(BG1), 0.0
    st[1].color.rgb, st[1].position = rgb(BG2), 1.0
    s.line.fill.background()
    s.shadow.inherit = False
    _nostyle(s)


def drop(shapes, x, y, s=0.16, fill=FUEL):
    """A fuel drop: a teardrop turned to point up."""
    d = shapes.add_shape(MSO_SHAPE.TEAR, Inches(x), Inches(y), Inches(s), Inches(s))
    d.rotation = -45
    d.fill.solid(); d.fill.fore_color.rgb = rgb(fill)
    d.line.fill.background(); d.shadow.inherit = False
    _nostyle(d)
    return d


def progress(slide, active):
    sh = slide.shapes
    x0, wtot, y = 0.55, 12.23, 6.96
    seg = wtot / len(SECTIONS)
    rect(sh, x0, y, wtot, 0.055, "C3CDDB")              # the road
    k = 0.18
    while k < wtot - 0.1:                                 # its dashed centre line
        rect(sh, x0 + k, y + 0.022, 0.11, 0.012, "FFFFFF")
        k += 0.27
    for i, name in enumerate(SECTIONS):
        if i == active:
            rect(sh, x0 + i * seg + 0.1, y - 0.005, seg - 0.2, 0.065, FUEL)
            drop(sh, x0 + (i + 1) * seg - 0.32, y - 0.2, 0.15)
        text(sh, x0 + i * seg, y + 0.1, seg, 0.22, name, size=7.5, align="c",
             color=NAVY if i == active else "A3AEC4", bold=True, spc=150)


def frame(title_runs, section_idx, section_name):
    slide = prs.slides.add_slide(BLANK)
    background(slide)
    runs = [(t, {"under": u}) for t, u in title_runs]
    n = sum(len(t) for t, _ in title_runs)
    text(slide.shapes, 0.55, 0.36, 12.25, 0.55, [runs], size=23 if n <= 66 else 21, color=NAVY, bold=True, line=0.95)
    drop(slide.shapes, 0.58, 1.03, 0.15)
    text(slide.shapes, 0.8, 0.98, 6, 0.28, section_name, size=11.5, color=CYAN, bold=True)
    progress(slide, section_idx)
    return slide


def notes(slide, s):
    slide.notes_slide.notes_text_frame.text = s.strip()


# ------------------------------------------------------------------ animation (PowerPoint: fade in, one after another, on arrival)
def fade_sequence(slide, shapes_in_order, step_ms=450, gap_ms=150):
    ids = [s.shape_id for s in shapes_in_order]
    P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    nid = [2]

    def cid():
        nid[0] += 1
        return str(nid[0])

    def E(tag, parent=None, **attrs):
        el = etree.SubElement(parent, f"{{{P}}}{tag}") if parent is not None else etree.Element(f"{{{P}}}{tag}")
        for k, v in attrs.items():
            el.set(k, v)
        return el

    timing = E("timing")
    root = E("par", E("tnLst", timing))
    rc = E("cTn", root, id="1", dur="indefinite", restart="never", nodeType="tmRoot")
    seq = E("seq", E("childTnLst", rc), concurrent="1", nextAc="seek")
    ms = E("cTn", seq, id="2", dur="indefinite", nodeType="mainSeq")
    mcl = E("childTnLst", ms)
    outer = E("par", mcl)
    oc = E("cTn", outer, id=cid(), fill="hold")
    osc = E("stCondLst", oc)
    E("cond", osc, delay="indefinite")
    c2 = E("cond", osc, evt="onBegin", delay="0")
    E("tn", c2, val="2")
    ocl = E("childTnLst", oc)
    t = 0
    for sid in ids:
        par = E("par", ocl)
        pc = E("cTn", par, id=cid(), fill="hold")
        E("cond", E("stCondLst", pc), delay=str(t))
        ecl = E("childTnLst", pc)
        epar = E("par", ecl)
        ec = E("cTn", epar, id=cid(), presetID="10", presetClass="entr", presetSubtype="0",
               fill="hold", nodeType="afterEffect")
        E("cond", E("stCondLst", ec), delay="0")
        bl = E("childTnLst", ec)
        st = E("set", bl)
        cb = E("cBhvr", st)
        ct = E("cTn", cb, id=cid(), dur="1", fill="hold")
        E("cond", E("stCondLst", ct), delay="0")
        E("spTgt", E("tgtEl", cb), spid=str(sid))
        E("attrName", E("attrNameLst", cb)).text = "style.visibility"
        E("strVal", E("to", st), val="visible")
        ae = E("animEffect", bl, transition="in", filter="fade")
        cb2 = E("cBhvr", ae)
        E("cTn", cb2, id=cid(), dur=str(step_ms))
        E("spTgt", E("tgtEl", cb2), spid=str(sid))
        t += step_ms + gap_ms
    pcl = E("prevCondLst", seq)
    c = E("cond", pcl, evt="onPrev", delay="0")
    E("sldTgt", E("tgtEl", c))
    ncl = E("nextCondLst", seq)
    c = E("cond", ncl, evt="onNext", delay="0")
    E("sldTgt", E("tgtEl", c))
    sld = slide._element
    old = sld.find(f"{{{P}}}timing")
    if old is not None:
        sld.remove(old)
    ext = sld.find(f"{{{P}}}extLst")
    if ext is not None:
        ext.addprevious(timing)
    else:
        sld.append(timing)


# ====================================================================== SLIDES
# ---------------------------------------------------------------- 1. title
s = prs.slides.add_slide(BLANK)
background(s)
sh = s.shapes
pill = box(sh, 3.92, 1.05, 5.5, 0.34, fill="D6EEF9", line=None, radius=0.5)
label_in(sh, pill, "AI 211  ·  COMPUTATIONAL LINEAR ALGEBRA  ·  UP DILIMAN", size=8, color=TEAL)
pill.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().set("spc", "120")
text(sh, 1.0, 1.75, 11.33, 1.4, ["Propagation of Fuel-Cost Increases", "through Philippine Industries"],
     size=40, color=NAVY, bold=True, align="c", line=0.95)
text(sh, 1.0, 3.25, 11.33, 0.65, "A Structured Matrix Sensitivity Analysis", size=30, color=CYAN, bold=True, align="c")
# fuel-to-household flow: the whole project in one line
fy = 4.28
nodes = [("Transport", 4.35), ("Power", 5.6), ("Factories", 6.85), ("Food", 8.1)]
rect(sh, 3.62, fy - 0.01, 6.0, 0.025, PALE)
drop(sh, 3.15, fy - 0.2, 0.36)
text(sh, 2.6, fy + 0.2, 1.45, 0.25, "Fuel +10%", size=9, color=FUEL, bold=True, align="c")
for nm, nx in nodes:
    c_ = sh.add_shape(MSO_SHAPE.OVAL, Inches(nx), Inches(fy - 0.11), Inches(0.22), Inches(0.22))
    c_.fill.solid(); c_.fill.fore_color.rgb = rgb(CYAN); c_.line.fill.background(); c_.shadow.inherit = False; _nostyle(c_)
    text(sh, nx - 0.5, fy + 0.2, 1.22, 0.25, nm, size=9, color=INK2, align="c")
hh = sh.add_shape(MSO_SHAPE.OVAL, Inches(9.45), Inches(fy - 0.17), Inches(0.34), Inches(0.34))
hh.fill.solid(); hh.fill.fore_color.rgb = rgb(NAVY); hh.line.fill.background(); hh.shadow.inherit = False; _nostyle(hh)
text(sh, 9.0, fy + 0.2, 1.25, 0.25, "Households", size=9, color=NAVY, bold=True, align="c")
people = [("Malena Riz C. Ballon", "mcballon1@up.edu.ph"), ("[Member 2 name]", "[email]"), ("[Member 3 name]", "[email]")]
for i, (nm, em) in enumerate(people):
    x = 1.45 + i * 3.6
    text(sh, x, 4.95, 3.2, 0.3, nm, size=14, color=NAVY, bold=True, align="c")
    text(sh, x, 5.27, 3.2, 0.9, ["National Graduate School of Engineering", "University of the Philippines Diliman", em],
         size=9.5, color=INK2, align="c", line=1.0)
text(sh, 1.0, 6.55, 11.33, 0.3, "Data: Philippine Statistics Authority, 2018 Input–Output Accounts", size=9.5,
     color=MUTE, align="c")
notes(s, """
WHAT TO SAY (20 seconds)
Good [morning]. Our project asks a simple question with a matrix behind it: when fuel gets more expensive in the Philippines, how much more do other things cost, and how sure can we be of that answer?

WORDS TO KNOW BEFORE PRESENTING
- Input–output table: the government's spreadsheet of which industry buys what from which industry, in pesos.
- Propagation: the cost increase spreading from one industry to the next.
- Sensitivity analysis: checking how much the answer moves if the input data are a bit wrong.
""")

# ---------------------------------------------------------------- 2. why it matters
s = frame([("Fuel price increases spread past the pump ", False), ("into what every industry buys", True)],
          0, "Problem")
sh = s.shapes
card(sh, 0.55, 1.45, 7.75, 3.9, "HOW THE COST TRAVELS")
chain = [("Fuel", "refined petroleum"), ("Fuel-heavy industries", "transport, power, steel"),
         ("Their customers", "factories, farms, shops"), ("Households", "food, fares, power bills")]
steps = []
bx, bw, gapw = 0.8, 1.55, 0.32
for i, (h1, h2) in enumerate(chain):
    g = group(sh)
    x = bx + i * (bw + gapw)
    fill = FUEL if i == 0 else (LCYAN if i == 3 else "F2F6FB")
    b = box(g.shapes, x, 2.15, bw, 1.1, fill=fill, line=None if i == 0 else LINE)
    text(g.shapes, x + 0.08, 2.33, bw - 0.16, 0.4, h1, size=12, bold=True, align="c",
         color="FFFFFF" if i == 0 else NAVY, line=0.95)
    text(g.shapes, x + 0.08, 2.82, bw - 0.16, 0.3, h2, size=9, align="c", color="FFE9D9" if i == 0 else INK2)
    if i < 3:
        arrow(g.shapes, x + bw + 0.04, 2.59, gapw - 0.08, color=CYAN)
        marker(g.shapes, i + 1, x + bw + gapw / 2 - 0.135, 2.12)
    steps.append(g)
heads = [("Direct", ["Industries that burn fuel", "pay more at once"]),
         ("Indirect", ["Their customers pay more", "for transport and power"]),
         ("Households", ["Higher prices for food,", "fares and electricity"])]
for i, (hd, body) in enumerate(heads):
    note(sh, i + 1, 0.85 + i * 2.45, 3.85, 2.35, hd, body, size=10.5)
card(sh, 8.55, 1.45, 4.23, 3.9, "WHAT WE ASK")
qs = [("Q1", "How far does it spread?", "Price rise in each of 80 industries and for households"),
      ("Q2", "How much can we trust it?", "Every number in the table is an estimate. How much can errors move the answer?"),
      ("Q3", "Who is most exposed?", "Which industries are hit hardest, and does that ranking hold?")]
for i, (q, h1, b1) in enumerate(qs):
    y = 1.9 + i * 1.12
    pq = box(sh, 8.8, y, 0.42, 0.27, fill=LCYAN, line=None, radius=0.5)
    label_in(sh, pq, q, size=9, color=TEAL)
    text(sh, 9.35, y - 0.02, 3.25, 0.3, h1, size=12, color=NAVY, bold=True)
    text(sh, 9.35, y + 0.29, 3.25, 0.7, b1, size=10, color=INK2, line=1.05)
banner(sh, 0.55, 5.6, 12.23, 0.95, "RESEARCH QUESTION",
       "When fuel prices rise 10%, how much do prices rise across Philippine industries and for households, and how far can we trust those numbers?")
fade_sequence(s, steps)
notes(s, """
TAKEAWAY: A fuel price increase does not stop at gasoline stations. It moves through the economy because almost every business buys fuel, transport or electricity.

WHAT TO SAY
- Follow the arrows. (1) Industries that burn fuel, like jeepneys, airlines and power plants, pay more right away. That is the direct effect.
- (2) Then their customers pay more, because transport and electricity now cost more. That is the indirect effect.
- (3) In the end, households see it in food prices, fares and power bills.
- We ask three things: how far it spreads, how much we can trust the numbers, and who is most exposed.

IN SIMPLE TERMS
Think of a price increase as a ripple. The fuel price is the stone. The input–output table tells us how the ripple moves from one industry to the next.

IF ASKED "Why 10%?"
Any size works. The model is linear: a 20% fuel increase gives exactly twice the effects of a 10% increase. We use 10% because it is easy to scale.
""")

# ---------------------------------------------------------------- 3. data
s = frame([("PSA’s input–output table maps ", False), ("who buys from whom, in pesos", True)],
          1, "Data")
sh = s.shapes
card(sh, 0.55, 1.45, 7.85, 5.05, "PSA 2018 INPUT–OUTPUT TABLE, ₱ MILLION  ·  4 OF 80 INDUSTRIES SHOWN")
cols = ["Sells ↓   Buys →", "Fuel", "Land transport", "Electricity", "Food products", "Total output"]
rows = [["Fuel", "226,862", "133,587", "126,287", "70,598", "872,082"],
        ["Land transport", "4,911", "68,772", "1,344", "40,326", "822,145"],
        ["Electricity", "11,095", "11,984", "14,435", "84,169", "743,969"],
        ["Food products", "1,327", "196", "649", "1,050,113", "4,942,069"]]
cw = [1.75, 1.0, 1.2, 1.05, 1.1, 1.15]
tx, ty, rh = 0.8, 1.95, 0.46
gt = sh.add_table(5, 6, Inches(tx), Inches(ty), Inches(sum(cw)), Inches(rh * 5))
tbl = gt.table
tblPr = tbl._tbl.tblPr
for a in ("firstRow", "bandRow"):
    tblPr.set(a, "0")
sty = tblPr.find(qn("a:tableStyleId"))
if sty is not None:
    sty.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # "No Style, No Grid"
for j, wv in enumerate(cw):
    tbl.columns[j].width = Inches(wv)
for i in range(5):
    tbl.rows[i].height = Inches(rh)
    for j in range(6):
        c = tbl.cell(i, j)
        c.margin_left = c.margin_right = Inches(0.06)
        c.margin_top = c.margin_bottom = Inches(0.02)
        c.vertical_anchor = MSO_ANCHOR.MIDDLE
        val = cols[j] if i == 0 else rows[i - 1][j]
        c.text = ""
        p = c.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT
        r = p.add_run()
        r.text = val
        head = i == 0 or j == 0
        _style_run(r, 9.5 if i == 0 else 10.5, (FUEL if (i == 1 and j == 0) else NAVY) if head else INK2, bold=head)
        c.fill.solid()
        c.fill.fore_color.rgb = rgb("F2F6FB" if i == 0 else (LFUEL if i == 1 else ("FFFFFF" if i % 2 else "F8FAFD")))
xs = [tx + sum(cw[:j]) for j in range(7)]
highlight(sh, xs[2] - 0.03, ty + rh - 0.03, cw[2] + 0.06, rh + 0.06, 1)
highlight(sh, xs[5] - 0.03, ty + rh - 0.03, cw[5] + 0.06, rh * 4 + 0.06, 2)
note(sh, 1, 0.8, 4.6, 3.6, "Read across a row",
     ["Land transport bought ₱133.6 billion", "of fuel in 2018"], size=10.5)
note(sh, 2, 4.5, 4.6, 3.7, "Total output",
     ["Everything the industry produced:", "₱822 billion for land transport"], size=10.5)
card(sh, 8.65, 1.45, 4.13, 5.05, "THE DATA")
text(sh, 8.87, 1.9, 3.7, 4.3, [
    [("Source: ", {"bold": True, "color": NAVY}), "Philippine Statistics Authority, 2018 Input–Output Accounts (released 2021)"],
    [("Size: ", {"bold": True, "color": NAVY}), "80 × 80 industries = 6,400 numbers"],
    [("Fuel: ", {"bold": True, "color": NAVY}), "“Coke and refined petroleum products”, industry 36"],
    [("Checks: ", {"bold": True, "color": NAVY}), "the 240- and 16-industry versions, and the 2012 table"],
    [("Validated: ", {"bold": True, "color": NAVY}), "our recomputed tables match PSA’s published ones to 8 decimal places"]],
     size=10.5, color=INK2, bullets=True, line=1.05, space_after=7)
notes(s, """
TAKEAWAY: Our data is the PSA input–output table. It shows, in pesos, how much each industry buys from every other industry.

HOW TO READ IT
- Each ROW is a seller. Each COLUMN is a buyer.
- (1) Go along the "Fuel" row to the "Land transport" column: land transport bought 133,587 million pesos (about 133.6 billion) of fuel in 2018.
- (2) The last column is total output: everything that industry produced in the year. Land transport produced about 822 billion pesos.
- The real table has 80 industries, so 80 x 80 = 6,400 numbers like these.

WHERE IT COMES FROM
psa.gov.ph > Supply and Use / Input-Output > Tables. File: "80-Industry Transaction Table, 2018". We did not change any number.

HOW WE KNOW WE READ IT RIGHT
PSA also publishes the finished matrices (technical coefficients and the inverse). We computed them ourselves from the raw table and compared: the largest difference was 0.000000006. That is rounding.

IF ASKED "Why 2018?"
It is the latest input–output table PSA has released (Dec 2021). The 2012 table is older and uses a slightly different method, so we use it only as a check.
""")

# ---------------------------------------------------------------- 4. recipe
s = frame([("Dividing by output turns the table into ", False), ("a cost recipe for every industry", True)],
          2, "Method")
sh = s.shapes
card(sh, 0.55, 1.45, 7.75, 5.05, "WHAT EVERY ₱1 OF AIR TRANSPORT OUTPUT IS MADE OF")
bx0, bw0, by, bh = 0.85, 7.1, 2.05, 0.62
parts = [("Fuel  ₱0.23", 0.2269, FUEL, "FFFFFF"), ("Other inputs  ₱0.54", 0.5389, CYAN, NAVY),
         ("Wages, profit, taxes  ₱0.23", 0.2342, "C7D3E5", NAVY)]
x = bx0
for lab, val, fc, tc in parts:
    r_ = rect(sh, x, by, bw0 * val, bh, fc)
    label_in(sh, r_, lab, size=10.5, color=tc)
    x += bw0 * val
text(sh, bx0, by + bh + 0.08, bw0, 0.25, "₱0.00", size=8.5, color=MUTE)
text(sh, bx0, by + bh + 0.08, bw0, 0.25, "₱1.00", size=8.5, color=MUTE, align="r")
highlight(sh, bx0 - 0.06, by - 0.06, bw0 * 0.2269 + 0.12, bh + 0.12, 1)
fb = box(sh, bx0, 3.25, bw0, 0.7, fill=LCYAN, line=None, radius=0.15)
label_in(sh, fb, "₱100,337 M of fuel   ÷   ₱442,123 M of output   =   ₱0.23 of fuel per ₱1", size=12.5, color=NAVY)
highlight(sh, bx0 - 0.06, 3.19, bw0 + 0.12, 0.82, 2)
note(sh, 1, 0.85, 4.35, 3.4, "Fuel’s share of cost",
     ["Air transport spends 23 centavos", "on fuel for every peso it earns"], size=10.5)
note(sh, 2, 4.4, 4.35, 3.75, "Same rule for all 6,400 cells",
     ["Divide each column by that industry’s", "output. The result is the matrix A"], size=10.5)
text(sh, 0.85, 5.75, 7.1, 0.5, [[("In symbols:  ", {"bold": True, "color": NAVY}), "aᵢⱼ = Zᵢⱼ / xⱼ.  Each column of A plus the value-added share equals ₱1.00 (checked for all 80 industries)"]],
     size=9.5, color=INK2)
card(sh, 8.55, 1.45, 4.23, 5.05, "TWO MORE INGREDIENTS")
text(sh, 8.8, 1.88, 3.8, 0.3, "Imports", size=12.5, color=NAVY, bold=True)
text(sh, 8.8, 2.2, 3.8, 1.6, ["44% of the fuel used here is imported",
                              "A world oil shock raises imported fuel too, so we count all of it",
                              "Other imports keep their price, so only the locally made part passes on"],
     size=10.5, bullets=True, line=1.05, space_after=4)
rect(sh, 8.8, 4.0, 3.75, 0.015, LINE)
text(sh, 8.8, 4.15, 3.8, 0.3, "Household basket", size=12.5, color=NAVY, bold=True)
text(sh, 8.8, 4.47, 3.8, 1.6, ["Fuel bought directly: 1.9% of household spending",
                               "Food products: 25.1%",
                               "Turns 80 industry prices into one consumer price"],
     size=10.5, bullets=True, line=1.05, space_after=4)
notes(s, """
TAKEAWAY: We turn the peso table into "recipes": how many centavos of each input an industry needs to make one peso of output.

WHAT TO SAY
- (1) Take air transport. For every peso it produces, 23 centavos go to fuel, 54 centavos to other inputs (airport services, maintenance, food on board and so on) and 23 centavos stay as wages, profit and taxes.
- (2) The calculation is simple: fuel bought (100,337 million pesos) divided by total output (442,123 million pesos) = 0.23.
- We do this for all 6,400 numbers. The result is called the technical coefficient matrix, A.

TWO EXTRA INGREDIENTS
- Imports: 44% of fuel used in the country is imported. When world oil prices rise, imported fuel gets more expensive too, so we count all fuel. But if a factory imports, say, machine parts, those parts do not get pricier because of Philippine fuel, so for other inputs we pass on only the locally made share.
- Household basket: to get one consumer price, we weight each product by how much households spend on it. Food products are 25.1% of spending; fuel bought directly is only 1.9%.

WHY THE "₱1.00 CHECK" MATTERS
Inputs plus wages/profit/taxes must add up to exactly one peso for every industry. We checked: they do, for all 80. This is also what makes the math work later (slide 5).
""")

# ---------------------------------------------------------------- 5. rounds
s = frame([("The shock travels in rounds, and ", False), ("each round is smaller than the last", True)],
          2, "Method")
sh = s.shapes
card(sh, 0.55, 1.45, 8.05, 4.0, "SHARE OF THE INDIRECT CONSUMER-PRICE EFFECT, BY ROUND")
rounds = [("62%", 0.621, "Round 1", "Industries that buy fuel"), ("24%", 0.238, "Round 2", "Their customers"),
          ("9%", 0.090, "Round 3", "Customers of customers"), ("3%", 0.032, "Round 4", "Next layer"),
          ("2%", 0.019, "Round 5+", "All later rounds")]
base, maxh, colw, gapc, x0r = 4.55, 2.2, 1.05, 0.42, 1.0
bars = []
for i, (pct, val, rn, desc) in enumerate(rounds):
    g = group(sh)
    x = x0r + i * (colw + gapc)
    h = max(maxh * val / 0.621, 0.05)
    rect(g.shapes, x, base - h, colw, h, FUEL if i == 0 else (CYAN if i < 3 else "9FD6EC"))
    text(g.shapes, x - 0.2, base - h - 0.36, colw + 0.4, 0.3, pct, size=14, color=NAVY, bold=True, align="c")
    text(g.shapes, x - 0.2, base + 0.08, colw + 0.4, 0.25, rn, size=10.5, color=NAVY, bold=True, align="c")
    text(g.shapes, x - 0.25, base + 0.33, colw + 0.5, 0.45, desc, size=8.5, color=INK2, align="c", line=0.95)
    bars.append(g)
rect(sh, 0.85, base, 7.45, 0.015, "B9C6D8")
highlight(sh, x0r - 0.1, base - maxh - 0.42, colw + 0.2, maxh + 0.42, 1)
hx = x0r + 2 * (colw + gapc) - 0.12
highlight(sh, hx + 0.02, base - 0.85, 3 * colw + 2 * gapc + 0.2, 0.85, 2)
card(sh, 8.85, 1.45, 3.93, 4.0, "WHAT THIS MEANS")
note(sh, 1, 9.05, 1.95, 3.6, "Most of it arrives early", ["62% in the first round", "86% within two rounds"], size=10.5)
note(sh, 2, 9.05, 3.2, 3.6, "Later rounds fade out",
     ["Each industry keeps part of every peso", "as wages and profit, so less passes on", "4 rounds already cover 98%"], size=10.5)
banner(sh, 0.55, 5.65, 12.23, 0.9, "THE MATH",
       "Price rise = direct + round 2 + round 3 + …  =  a (I + B + B² + …)  =  a (I − B)⁻¹.   The last form, the Leontief inverse, adds every round in one step.")
fade_sequence(s, bars, step_ms=400, gap_ms=100)
notes(s, """
TAKEAWAY: The cost increase travels in rounds. Each round is smaller, so the total settles to a fixed number.

WHAT TO SAY
- Round 1: industries that buy fuel directly pass on their higher costs. This is already 62% of the effect that reaches consumers through other industries.
- Round 2: their customers pass on what they paid extra. Another 24%.
- (1) Most of the effect arrives early: 86% within two rounds.
- (2) Later rounds get tiny. After 4 rounds we already have 98%.
- Why does it fade? Because at every step, part of each peso stays as wages and profit and is not passed on as input cost. (Remember the ₱1.00 check on slide 4: inputs are always less than ₱1.)

THE MATH IN PLAIN WORDS (bottom bar)
- a = the first-round cost push (fuel price change times each industry's fuel recipe).
- B = the recipe matrix (who buys from whom, locally made part).
- a x B = round 2, a x B x B = round 3, and so on.
- Adding all rounds forever has a shortcut: (I - B) inverse. This is the famous Leontief inverse. The computer solves it in one step instead of adding rounds.

IF ASKED "How do you know the sum is finite?"
Every column of B adds to less than 1 (at most 0.68). So each round is at most 68% of the previous one, and the sum converges, like 1 + 0.68 + 0.68^2 + ... In our data each round actually shrinks to about half (the spectral radius is 0.51).
""")

# ---------------------------------------------------------------- 6. who pays
s = frame([("Six industries take the biggest hit, with ", False), ("prices up 1.8% to 2.8%", True)],
          3, "Results")
sh = s.shapes
card(sh, 0.55, 1.45, 8.3, 5.1, "PRICE INCREASE PER 10% FUEL INCREASE (%)")
lg = rect(sh, 6.0, 1.66, 0.16, 0.16, FUEL); text(sh, 6.22, 1.6, 0.9, 0.25, "Direct", size=9, color=INK2)
rect(sh, 6.95, 1.66, 0.16, 0.16, CYAN); text(sh, 7.17, 1.6, 1.2, 0.25, "Indirect", size=9, color=INK2)
ind = [("Basic metals (iron & steel)", 2.471, 2.757), ("Air transport", 2.269, 2.695),
       ("Non-metallic minerals", 2.085, 2.324), ("Land transport", 1.625, 1.875),
       ("Water transport", 1.652, 1.822), ("Electricity", 1.697, 1.785),
       ("Quarrying & other mining", 1.075, 1.207), ("Warehousing & transport support", 0.916, 1.190),
       ("Fabricated metal products", 0.635, 1.054), ("Paper products", 0.642, 0.982),
       None, ("Food products  (rank 33 of 79)", 0.141, 0.341)]
lx, bx_, scale, y0, rh_ = 0.8, 3.45, 1.62, 2.0, 0.355
groups = [group(sh), group(sh), group(sh)]
for i, row in enumerate(ind):
    if row is None:
        continue
    nm, d, t_ = row
    gsh = groups[0 if i < 6 else (1 if i < 10 else 2)].shapes
    y = y0 + i * rh_
    text(gsh, lx, y, 2.55, rh_, nm, size=10, color=NAVY if i < 6 or i == 11 else INK2, bold=i < 6 or i == 11,
         align="r", anchor="m")
    rect(gsh, bx_, y + 0.07, scale * d, rh_ - 0.14, FUEL)
    rect(gsh, bx_ + scale * d, y + 0.07, scale * (t_ - d), rh_ - 0.14, CYAN)
    text(gsh, bx_ + scale * t_ + 0.07, y, 0.7, rh_, f"{t_:.2f}%", size=10, color=NAVY, bold=True, anchor="m")
highlight(sh, 0.72, y0 - 0.04, 7.95, 6 * rh_ + 0.08, 1)
highlight(sh, 0.72, y0 + 6 * rh_ + 0.02, 7.95, 4 * rh_ + 0.02, 2)
highlight(sh, 0.72, y0 + 11 * rh_ - 0.02, 7.95, rh_ + 0.04, 3)
card(sh, 9.1, 1.45, 3.68, 5.1, "READING THE CHART")
note(sh, 1, 9.3, 1.9, 3.35, "The top six", ["Fuel is a big part of their costs", "Air transport: 23 centavos per peso"], size=10.5)
note(sh, 2, 9.3, 3.12, 3.35, "Further down, more is indirect", ["Fabricated metals: 40% of its rise", "comes through its suppliers"], size=10.5)
note(sh, 3, 9.3, 4.34, 3.35, "Food: small rise, wide reach", ["+0.34%, and 58% is indirect", "Food is 25% of household spending"], size=10.5)
text(sh, 9.3, 5.75, 3.35, 0.6, "Basic metals tops the list because iron and steel making uses coke, which PSA counts with refined fuel",
     size=8.5, color=MUTE, line=1.0)
fade_sequence(s, groups, step_ms=450, gap_ms=150)
notes(s, """
TAKEAWAY: For a 10% fuel price increase, six industries see their prices rise by 1.8% to 2.8%. Everyone else is lower.

HOW TO READ THE BARS
- Orange = direct: the industry's own fuel bill going up.
- Light blue = indirect: its suppliers charging more.
- The number at the end is the total price increase for that industry.

WHAT TO SAY
- (1) The top six: basic metals, air transport, non-metallic minerals (cement, glass), land transport, water transport and electricity. These burn a lot of fuel, so most of their increase is direct.
- (2) Lower down, more of the increase is indirect. For fabricated metal products, 40% of the increase comes from suppliers, not from its own fuel use.
- (3) Food products only rise 0.34%, but 58% of that is indirect: transport, electricity and packaging. And food is a quarter of what households spend, so this small number matters a lot (next slide).

IF ASKED "Why is basic metals number one? Steel does not use diesel."
PSA's "coke and refined petroleum products" industry includes coke, which steel mills burn in furnaces. In the 240-industry table this coefficient belongs to "basic iron and steel": 0.247 pesos of coke and fuel per peso of steel.

IF ASKED "What about imports?"
These are the import-adjusted numbers (only locally made inputs pass on cost). If every imported input also got pricier, numbers are a bit higher: basic metals 3.00%, fabricated metals 1.49%.
""")

# ---------------------------------------------------------------- 7. households
s = frame([("Households pay 0.6% more, ", False), ("two-thirds of it through other industries", True)],
          3, "Results")
sh = s.shapes
card(sh, 0.55, 1.45, 5.35, 5.1, "CONSUMER PRICES, PER 10% FUEL INCREASE")
text(sh, 0.8, 1.85, 4.9, 1.0, "+0.61%", size=54, color=NAVY, bold=True)
text(sh, 0.82, 2.85, 4.9, 0.3, "rise in the average household’s cost of living", size=11, color=INK2)
bx1, bw1, by1 = 0.85, 4.75, 3.5
dshare = 0.1916 / 0.6069
d_ = rect(sh, bx1, by1, bw1 * dshare, 0.6, FUEL); label_in(sh, d_, "0.19", size=12)
i_ = rect(sh, bx1 + bw1 * dshare, by1, bw1 * (1 - dshare), 0.6, CYAN); label_in(sh, i_, "0.42", size=12, color=NAVY)
text(sh, bx1, by1 + 0.68, 1.6, 0.6, ["Direct:", "fuel households buy"], size=9.5, color=INK2, line=1.0)
text(sh, bx1 + bw1 * dshare + 0.05, by1 + 0.68, 3.0, 0.6, ["Indirect: passed on through", "other industries’ prices"], size=9.5, color=INK2, line=1.0)
highlight(sh, bx1 + bw1 * dshare - 0.05, by1 - 0.06, bw1 * (1 - dshare) + 0.11, 0.72, 1)
rect(sh, 0.85, 4.95, 4.75, 0.015, LINE)
text(sh, 0.85, 5.1, 4.8, 1.2, [[("Upper bound: ", {"bold": True, "color": NAVY}), "0.68% if imported inputs also got pricier"],
                                [("Units: ", {"bold": True, "color": NAVY}), "percentage points (pts) of the consumer price level"]],
     size=10, color=INK2, bullets=True, space_after=5)
card(sh, 6.15, 1.45, 6.63, 5.1, "WHERE THE INDIRECT 0.42 POINTS COME FROM")
src = [("Food products", 20.6), ("Air transport", 19.2), ("Land transport", 13.2), ("Retail trade", 5.8),
       ("Electricity", 5.5), ("Restaurants & food service", 3.3), ("Fishing & aquaculture", 3.2), ("All other products", 29.2)]
ys, rh2 = 1.95, 0.36
for i, (nm, pc) in enumerate(src):
    y = ys + i * rh2
    text(sh, 6.35, y, 2.35, rh2, nm, size=10, color=NAVY if i < 3 else INK2, bold=i < 3, align="r", anchor="m")
    rect(sh, 8.85, y + 0.07, 0.11 * pc, rh2 - 0.14, NAVY if i == 0 else (CYAN if i < 7 else "C7D3E5"))
    text(sh, 8.85 + 0.11 * pc + 0.07, y, 0.8, rh2, f"{pc:.1f}%", size=10, color=NAVY, bold=True, anchor="m")
highlight(sh, 6.28, ys - 0.03, 6.35, rh2 + 0.06, 2)
highlight(sh, 6.28, ys + rh2 + 0.07, 6.35, 2 * rh2 - 0.1, 3, corner="br")
note(sh, 2, 6.4, 5.0, 3.1, "Food", ["Small price rise × big", "share of the budget"], size=10)
note(sh, 3, 9.55, 5.0, 3.1, "Transport fares", ["Big price rise × smaller", "share of the budget"], size=10)
notes(s, """
TAKEAWAY: A 10% fuel price increase raises the average household's cost of living by about 0.61%. Only a third of that is the fuel households buy themselves. Two-thirds comes through everything else.

WHAT TO SAY
- 0.19 points: the fuel households buy directly (gasoline, LPG and so on). It is 1.9% of their spending, times 10%.
- (1) 0.42 points: the indirect part. Industries pass on their higher costs in the prices of everything else.
- On the right, where those 0.42 points come from:
- (2) Food products are the biggest channel. Their price rises only 0.34%, but households spend 25% of their budget on food.
- (3) Air and land transport come next. Their prices rise a lot (2.7% and 1.9%), but they are a smaller part of the budget.

HOW THE PERCENTAGES ON THE RIGHT ARE COMPUTED
Contribution of a product = (its share of household spending) x (its price increase). Example: food = 0.251 x 0.341% = 0.086 points, which is 20.6% of the 0.42.

IF ASKED "Is 0.6% a forecast of inflation?"
No. It is the cost pressure if every business passes on the full cost increase and nobody changes how they produce. Real inflation also depends on demand, wages, the peso and subsidies. Think of it as a benchmark.
""")

# ---------------------------------------------------------------- 8. reliability setup
s = frame([("The textbook check says “safe”, ", False), ("but allows 588% error for small industries", True)],
          4, "Reliability")
sh = s.shapes
card(sh, 0.55, 1.45, 5.85, 3.95, "THE TEXTBOOK CHECK: THE CONDITION NUMBER")
text(sh, 0.8, 1.9, 5.4, 3.3, [
    [("One number for the whole system: ", {"bold": True, "color": NAVY}), "κ = 4.07, which counts as small and safe"],
    [("What it bounds: ", {"bold": True, "color": NAVY}), "the error relative to the largest price change"],
    [("The catch: ", {"bold": True, "color": NAVY}), "price changes run from 0.03% (cassava) to 2.76% (basic metals), about 100× apart"],
    [("Result: ", {"bold": True, "color": NAVY}), "for small industries, the bound says almost nothing"]],
     size=11, color=INK2, bullets=True, line=1.05, space_after=8)
an = box(sh, 0.8, 4.2, 5.35, 0.95, fill=LYEL, line=None, radius=0.12)
text(sh, 1.0, 4.3, 5.0, 0.8, [[("Like quoting one error size ", {"bold": True, "color": NAVY}), "for a ₱1,000 phone and a ₱1 candy:"],
                              "“give or take ₱6” is fine for the phone, useless for the candy"], size=10.5, color=INK2, line=1.05)
card(sh, 6.65, 1.45, 6.13, 3.95, "IF THE DATA ARE 1% OFF, HOW FAR OFF CAN A RESULT BE?")
bb_x, bb_w = 6.95, 4.7
text(sh, bb_x, 1.95, 5.5, 0.3, "Textbook bound, least exposed industry", size=10.5, color=INK2)
r1 = rect(sh, bb_x, 2.3, bb_w - 0.2, 0.55, "9AA6BF")
text(sh, bb_x + bb_w - 0.12, 2.3, 1.0, 0.55, "588%", size=20, color=NAVY, bold=True, anchor="m")
text(sh, bb_x, 3.1, 5.5, 0.3, "Our bound, any industry", size=10.5, color=INK2)
r2 = rect(sh, bb_x, 3.5, max(bb_w * 3.7 / 588, 0.06), 0.55, NAVY)
text(sh, bb_x + 0.2, 3.5, 1.2, 0.55, "3.7%", size=20, color=NAVY, bold=True, anchor="m")
highlight(sh, bb_x - 0.07, 2.23, bb_w + 0.95, 0.69, 1)
highlight(sh, bb_x - 0.07, 3.43, 1.3, 0.69, 2, corner="br")
note(sh, 1, bb_x, 4.35, 2.8, "160× too pessimistic", None, hsize=10.5)
note(sh, 2, bb_x + 2.85, 4.35, 2.9, "From our main result", None, hsize=10.5)
text(sh, bb_x + 0.37, 4.65, 2.4, 0.5, "same data, same 1% error", size=9.5, color=INK2)
text(sh, bb_x + 3.22, 4.65, 2.5, 0.5, "explained on the next slide", size=9.5, color=INK2)
banner(sh, 0.55, 5.65, 12.23, 0.9, "SO WE ASKED",
       "Can we bound the error industry by industry, with a number that tells a decision-maker something?")
notes(s, """
TAKEAWAY: The standard way to check a matrix calculation (the condition number) says our model is safe. But it hides a problem: for small industries it allows huge errors.

FIRST, WHY WORRY AT ALL?
Every number in the PSA table is an estimate from surveys. If some numbers are a bit off, our price increases will be a bit off too. We want to know how much.

WHAT TO SAY
- The textbook tool is the condition number. It is one number for the whole system. Ours is 4.07, which is small, so a textbook would say "safe".
- But it measures the error relative to the BIGGEST price change in the economy (2.76% for basic metals).
- Small industries have price changes 100 times smaller (cassava: 0.03%). An error that is small next to 2.76% can be huge next to 0.03%.
- (1) So if the data are off by just 1%, the textbook bound allows the least exposed industry's result to be off by 588%. That is useless.
- (2) With our own bound (next slide), the worst case for ANY industry is 3.7%.

ANALOGY
Saying "the error is at most 6 centavos" is fine for a 1,000-peso item, but useless for a 10-centavo candy. The condition number gives one error size for all items.

FOR THE MATH-MINDED (if asked)
Normwise bound: relative error in the infinity norm <= kappa (r + eps) / (1 - kappa r). Dividing by the smallest component of y gives 588% at eps = 1%.
""")

# ---------------------------------------------------------------- 9. main result
s = frame([("Our result: error grows with ", False), ("the steps fuel takes to reach an industry", True)],
          4, "Reliability")
sh = s.shapes
card(sh, 0.55, 1.45, 8.1, 3.05, "AVERAGE NUMBER OF SUPPLY-CHAIN STEPS FROM FUEL TO EACH INDUSTRY")
ax0, ax1, ayy = 1.0, 8.1, 3.05
unit = (ax1 - ax0) / 3.0
rect(sh, ax0, ayy, ax1 - ax0, 0.02, "B9C6D8")
for t_ in (1, 2, 3, 4):
    xx = ax0 + (t_ - 1) * unit
    rect(sh, xx - 0.005, ayy - 0.06, 0.012, 0.14, "B9C6D8")
    text(sh, xx - 0.4, ayy + 0.12, 0.8, 0.22, f"{t_} step" + ("" if t_ == 1 else "s"), size=8.5, color=MUTE, align="c")
pts = [("Electricity", 1.07, "up"), ("Air transport", 1.20, "down"),
       ("Food products", 2.00, "up"), ("Restaurants", 2.17, "down"), ("Livestock", 3.67, "up")]
for nm, v_, pos in pts:
    xx = ax0 + (v_ - 1) * unit
    d = sh.add_shape(MSO_SHAPE.OVAL, Inches(xx - 0.09), Inches(ayy - 0.08), Inches(0.18), Inches(0.18))
    d.fill.solid(); d.fill.fore_color.rgb = rgb(NAVY if nm != "Livestock" else CYAN)
    d.line.color.rgb = rgb("FFFFFF"); d.line.width = Pt(1); d.shadow.inherit = False
    yl = ayy - 0.62 if pos == "up" else ayy + 0.36
    text(sh, xx - 0.75, yl, 1.5, 0.45, [[(nm, {"bold": True, "color": NAVY})], f"{v_:.2f}"], size=9.5, align="c", line=0.95)
highlight(sh, ax0 + 0.68 * unit, ayy - 0.75, 0.82 * unit, 1.6, 2)
highlight(sh, ax0 + 2.4 * unit, ayy - 0.75, 0.55 * unit, 1.05, 3)
card(sh, 0.55, 4.7, 8.1, 1.85, "THE RULE")
rb = box(sh, 0.8, 5.12, 7.6, 0.6, fill=LYEL, line=None, radius=0.15)
label_in(sh, rb, "Possible error in an industry’s result  ≤  error in the data  ×  its number of steps", size=13, color=NAVY)
highlight(sh, 0.74, 5.06, 7.72, 0.72, 1)
text(sh, 0.8, 5.92, 7.7, 0.5, "Example: data 1% off → electricity at most 1.07% off, food products 2.0%, livestock 3.7%",
     size=10.5, color=INK2)
card(sh, 8.9, 1.45, 3.88, 5.1, "WHY IT HOLDS")
note(sh, 1, 9.1, 1.9, 3.55, "Errors add up along the chain", ["A data error enters once", "for each step it travels"], size=10.5)
note(sh, 2, 9.1, 3.05, 3.55, "Food sits two steps away", ["fuel → transport and power", "→ food makers"], size=10.5)
note(sh, 3, 9.1, 4.2, 3.55, "Livestock is farthest", ["3.7 steps, the longest of", "the 79 industries"], size=10.5)
text(sh, 9.1, 5.35, 3.5, 1.1, [[("For the record: ", {"bold": True, "color": NAVY}),
                                "componentwise (Bauer–Skeel) condition number of industry j = APLⱼ = (aL²)ⱼ / (aL)ⱼ. Proven for any such table; checked on our data to 10⁻¹⁰"]],
     size=8.5, color=MUTE, line=1.0)
notes(s, """
TAKEAWAY: How reliable an industry's number is depends on how far it sits from fuel along the supply chain. We proved this exactly.

KEY IDEA: "AVERAGE PROPAGATION LENGTH" (APL)
- Some of the cost increase reaches an industry in 1 step (it buys fuel), some in 2 steps (it buys transport, which buys fuel), and so on.
- APL = the average number of steps, weighted by how much arrives at each step.
- Electricity: 1.07 steps (almost all direct). Food products: 2.00. Livestock: 3.67 (the farthest).

WHAT TO SAY
- (1) The rule: if the data are off by some percent, an industry's result can be off by at most that percent TIMES its number of steps.
- Example: data 1% off. Electricity's result is at most 1.07% off. Food 2%. Livestock 3.7%. That is where the 3.7% on the last slide came from.
- (2) Why: every step reuses the table's numbers, so an error has more chances to enter the longer the chain.
- (3) Livestock is the extreme case.

WHY THIS IS NEW
Mathematicians already had a tool for "error per component" (the componentwise or Bauer–Skeel condition number). Economists already had APL. We proved they are the same number for this model. So an economic quantity tells you the numerical reliability.

THE PROOF IN ONE SENTENCE (if asked)
If every number in the table is between (1 - e) and (1 + e) times its true value, the answer is squeezed between two versions of the model with all numbers scaled down or up. Since all numbers are positive, everything moves the same way (monotone), so the bounds are exact. Taking the derivative gives the APL.

IF ASKED "Is the bound always reached?"
Only if every number is wrong in the same direction, for example when an old table is used years later. Random errors cancel a lot (next slide).
""")

# ---------------------------------------------------------------- 10. simulation
s = frame([("In 2,000 simulated tables the top six always stay, ", False), ("but #1 changes", True)],
          4, "Reliability")
sh = s.shapes
card(sh, 0.55, 1.45, 7.6, 5.1, "HOW OFTEN EACH INDUSTRY STAYS IN THE TOP 10 (DATA ERRORS OF ABOUT 10%)")
top = [("Basic metals", 1.0), ("Air transport", 1.0), ("Non-metallic minerals", 1.0), ("Land transport", 1.0),
       ("Water transport", 1.0), ("Electricity", 1.0), ("Quarrying & other mining", 0.997),
       ("Warehousing & transport support", 0.998), ("Fabricated metal products", 0.964), ("Paper products", 0.757),
       ("Nickel ores", 0.132), ("Postal & courier", 0.060)]
yy0, rr, bxx, bww = 1.93, 0.27, 3.55, 3.6
for i, (nm, p_) in enumerate(top):
    y = yy0 + i * rr
    text(sh, 0.75, y, 2.7, rr, nm, size=9.5, color=NAVY if i < 6 else INK2, bold=i < 6, align="r", anchor="m")
    rect(sh, bxx, y + 0.06, bww, rr - 0.12, "EEF2F7")
    rect(sh, bxx, y + 0.06, max(bww * p_, 0.03), rr - 0.12, NAVY if i < 6 else (CYAN if p_ > 0.9 else "9FD6EC"))
    text(sh, bxx + bww + 0.07, y, 0.6, rr, f"{100 * p_:.0f}%", size=9.5, color=NAVY, bold=True, anchor="m")
highlight(sh, 0.68, yy0 - 0.03, 7.3, 6 * rr + 0.05, 1)
highlight(sh, 0.68, yy0 + 8 * rr + 0.0, 7.3, 4 * rr + 0.03, 2)
note(sh, 1, 0.8, 5.35, 3.4, "Top six: in every run", None)
note(sh, 2, 4.3, 5.35, 3.7, "Ranks 9–12 swap places", None)
text(sh, 1.17, 5.68, 3.0, 0.6, "a stable group to report", size=10, color=INK2)
text(sh, 4.67, 5.68, 3.3, 0.6, "a second, softer tier", size=10, color=INK2)
card(sh, 8.4, 1.45, 4.38, 2.65, "WHICH INDUSTRY RANKS #1?")
stk = [("Basic metals 55%", 0.554, NAVY, "FFFFFF"), ("Air 40%", 0.405, CYAN, NAVY), ("", 0.042, "9FD6EC", NAVY)]
xx = 8.65
for lab, f_, fc, tc in stk:
    r_ = rect(sh, xx, 1.95, 3.9 * f_, 0.55, fc)
    if lab:
        label_in(sh, r_, lab, size=10, color=tc)
    xx += 3.9 * f_
text(sh, 11.9, 2.55, 0.9, 0.25, "4% other", size=8.5, color=MUTE)
highlight(sh, 8.59, 1.89, 4.02, 0.67, 3)
note(sh, 3, 8.65, 2.9, 3.95, "Too close to call", ["2.76% vs 2.69%: report a tier", "of six, not a single winner"], size=10)
card(sh, 8.4, 4.3, 4.38, 2.25, "THE HOUSEHOLD EFFECT HOLDS UP")
text(sh, 8.65, 4.7, 4.0, 0.6, "0.39% to 0.44%", size=24, color=NAVY, bold=True)
text(sh, 8.65, 5.3, 4.0, 1.1, ["Indirect consumer effect in 90% of runs (baseline 0.42%)",
                               "Ranking agreement with baseline: 0.96 (1 = same order)"],
     size=10, color=INK2, bullets=True, space_after=3)
notes(s, """
TAKEAWAY: We made 2,000 "what-if" versions of the table with random errors. The six most exposed industries stay in the top ten every time, but which one is number one changes.

WHAT IS THE SIMULATION? (Monte Carlo)
- We take the real table and nudge every one of its 6,083 non-zero numbers up or down at random, by about 10% on average.
- We recompute all price increases. Then we do it again, 2,000 times.
- If a result barely moves across the 2,000 runs, we can trust it.

WHAT TO SAY
- (1) The top six (basic metals, air, non-metallic minerals, land and water transport, electricity) are in the top ten in 100% of runs. That is a result we can stand behind.
- (2) Ranks 9 to 12 swap around. Paper products is in the top ten 76% of the time, nickel ores 13%. Treat them as a softer second tier.
- (3) Number one is a coin toss between basic metals (55% of runs) and air transport (40%). Their values, 2.76% and 2.69%, are too close. So we say "these six", not "basic metals is the most exposed".
- The household effect is stable: the indirect part stays between 0.39% and 0.44% in 90% of runs.

DOES THIS MATCH THE THEORY?
Yes. Our formula (from the rank-one result on the next slide) predicted each industry's spread to within 4% of what the 2,000 runs gave.

IF ASKED "Why are the simulation errors smaller than the 3.7% worst case?"
Random errors partly cancel: some numbers go up, others down. The worst case needs ALL numbers wrong in the same direction.
""")

# ---------------------------------------------------------------- 11. few numbers matter
s = frame([("Only 10 of the table’s 6,083 numbers ", False), ("drive half of the answer", True)],
          4, "Reliability")
sh = s.shapes
card(sh, 0.55, 1.45, 6.6, 5.1, "WHICH NUMBERS THE HOUSEHOLD EFFECT DEPENDS ON")
sx, sw, sy = 0.85, 6.0, 2.0
segs = [("Top 10: 52%", 0.517, NAVY, "FFFFFF"), ("Next 90: 32%", 0.321, CYAN, NAVY), ("Other 5,983: 16%", 0.162, "C7D3E5", NAVY)]
xx = sx
for lab, f_, fc, tc in segs:
    r_ = rect(sh, xx, sy, sw * f_, 0.62, fc)
    label_in(sh, r_, lab, size=10, color=tc)
    xx += sw * f_
highlight(sh, sx - 0.06, sy - 0.06, sw * 0.517 + 0.12, 0.74, 1)
text(sh, 0.85, 2.95, 6.0, 0.25, "THE TOP FOUR, ALL FUEL PURCHASES (SHARE OF SENSITIVITY)", size=8.5, color=TEAL, bold=True, spc=150)
tops = [("Fuel bought by air transport", 11.3), ("Fuel bought by land transport", 11.1),
        ("Fuel bought by power plants", 9.2), ("Fuel bought by food manufacturers", 7.6)]
for i, (nm, pc) in enumerate(tops):
    y = 3.3 + i * 0.5
    text(sh, 0.85, y, 3.4, 0.4, nm, size=10.5, color=NAVY, bold=True, anchor="m")
    rect(sh, 4.3, y + 0.1, 0.17 * pc, 0.2, FUEL)
    text(sh, 4.3 + 0.17 * pc + 0.08, y, 0.8, 0.4, f"{pc:.1f}%", size=10.5, color=NAVY, bold=True, anchor="m")
highlight(sh, 0.75, 3.25, 6.2, 2.05, 2)
text(sh, 0.85, 5.55, 6.1, 0.8, "Share of sensitivity = how much the household effect changes, in %, when that one number changes by 1%",
     size=9, color=MUTE, line=1.0)
card(sh, 7.4, 1.45, 5.38, 5.1, "WHAT IT MEANS")
note(sh, 1, 7.6, 1.9, 5.0, "A handful of numbers matter", ["10 numbers carry 52% of the effect’s sensitivity,", "100 numbers carry 84%"], size=10.5)
note(sh, 2, 7.6, 3.05, 5.0, "They are fuel purchases", ["8 of the top 10 are how much fuel an industry", "buys per peso of output"], size=10.5)
rect(sh, 7.6, 4.2, 4.95, 0.015, LINE)
text(sh, 7.6, 4.32, 5.0, 1.3, [[("95%", {"bold": True, "color": NAVY, "size": 20}), "  of the uncertainty in the household effect"],
                               "comes from fuel-purchase numbers alone"], size=11, color=INK2, line=1.0)
text(sh, 7.6, 5.4, 5.0, 1.0, [[("For PSA: ", {"bold": True, "color": NAVY}), "measure fuel use by transport, power and food makers most carefully"],
                              [("For the record: ", {"bold": True, "color": MUTE}), ("the sensitivity matrix is rank one (y zᵀ), so all 6,083 values come from two vectors", {"color": MUTE})]],
     size=9.5, color=INK2, line=1.0, space_after=4)
notes(s, """
TAKEAWAY: Not all 6,083 numbers in the table matter equally. Just 10 of them explain about half of how sensitive the household result is, and they are mostly fuel purchases.

WHAT "SENSITIVITY" MEANS HERE
For each number in the table we ask: if this number were 1% higher, by what % would the household effect change? That is its elasticity. Adding all elasticities gives 100%; the chart shows how that 100% is shared.

WHAT TO SAY
- (1) The top 10 numbers carry 52%. The top 100 carry 84%. The other 5,983 numbers together carry only 16%.
- (2) The top four are all fuel purchases: how much fuel air transport, land transport, power plants and food manufacturers buy per peso of output.
- 95% of the uncertainty in the household effect comes from fuel-purchase numbers alone.
- Practical message for the Philippine Statistics Authority: if you want better estimates of fuel pass-through, measure fuel use in these few industries very carefully.

THE MATH (only if asked)
The derivative of the household effect with respect to every coefficient forms a matrix that is "rank one": it equals one column vector times one row vector (y times z transposed). So we get all 6,083 sensitivities from just two vectors, instead of 12,166 separate recalculations. The next slide shows how.
""")


# ---------------------------------------------------------------- 11b. AI link: backpropagation
s = frame([("We found them with ", False), ("the same trick that trains neural networks", True)],
          4, "Reliability")
sh = s.shapes
card(sh, 0.55, 1.45, 7.6, 5.1, "TWO WAYS TO GET ALL 6,083 SENSITIVITIES")
text(sh, 0.85, 1.9, 3.2, 0.4, "Nudge each number, re-solve", size=10.5, color=INK2, anchor="m")
rect(sh, 4.1, 1.99, 3.0, 0.22, PALE)
text(sh, 4.1, 2.3, 3.0, 0.3, "12,166 solves", size=10.5, color=INK2, bold=True)
text(sh, 0.85, 2.7, 3.2, 0.4, "Forward + backward pass", size=10.5, color=NAVY, bold=True, anchor="m")
rect(sh, 4.1, 2.79, 0.05, 0.22, NAVY)
text(sh, 4.25, 2.7, 1.6, 0.4, "2 solves", size=10.5, color=NAVY, bold=True, anchor="m")
highlight(sh, 0.75, 2.64, 5.2, 0.52, 1)
rect(sh, 0.85, 3.4, 7.0, 0.015, LINE)
fl = [("FORWARD", "Fuel shock a", "(I − B)ᵀ y = a", "Price rises y"),
      ("BACKWARD", "Household weights w", "(I − B) z = w", "Weights carried back z")]
for i, (lab, a1, a2, a3) in enumerate(fl):
    yy = 3.6 + i * 0.85
    text(sh, 0.85, yy, 1.1, 0.5, lab, size=8.5, color=TEAL, bold=True, spc=150, anchor="m")
    for j, t_ in enumerate((a1, a2, a3)):
        xx = 1.95 + j * 1.95
        b_ = box(sh, xx, yy, 1.65, 0.5, fill=LCYAN if j != 1 else NAVY, line=None, radius=0.2)
        label_in(sh, b_, t_, size=9, color=NAVY if j != 1 else "FFFFFF")
        if j < 2:
            arrow(sh, xx + 1.67, yy + 0.17, 0.26, h=0.16, color=CYAN)
res_ = box(sh, 1.95, 5.35, 5.55, 0.5, fill=LYEL, line=None, radius=0.2)
label_in(sh, res_, "Sensitivity of every number = y × zᵀ  (one column times one row)", size=10, color=NAVY)
highlight(sh, 1.88, 5.29, 5.69, 0.62, 2, corner="br")
text(sh, 0.85, 6.05, 7.1, 0.4, "Checked against brute force: they agree to 8 digits (largest gap 2 × 10⁻⁹)", size=9, color=MUTE)
card(sh, 8.4, 1.45, 4.38, 5.1, "THE SAME IDEA IN AI")
note(sh, 1, 8.6, 1.9, 4.05, "Two solves, not 12,166", ["One pass forward and one pass back", "give every derivative at once"], size=10.5)
note(sh, 2, 8.6, 3.12, 4.05, "Backpropagation does this", ["A network's weight gradient is also", "(signal in) × (error sent back)"], size=10.5)
rect(sh, 8.6, 4.35, 3.95, 0.015, LINE)
text(sh, 8.6, 4.5, 4.0, 1.9, [[("Rounds work like layers. ", {"bold": True, "color": NAVY}),
                               "Each round multiplies by B. Its largest eigenvalue is 0.51, below 1, so the signal fades, the same condition behind fading signals in deep networks."]],
     size=10, color=INK2, line=1.05)
text(sh, 8.6, 5.95, 4.0, 0.45, "AI 211 link: Jacobians and backpropagation (weeks 12–13), eigenvalues (week 6)", size=8.5, color=MUTE, line=1.0)
notes(s, """
TAKEAWAY: To find the 10 numbers that matter, we needed the sensitivity of the household result to all 6,083 numbers. We got all of them from just two calculations, using the same idea that trains neural networks (backpropagation).

THE SLOW WAY
- Nudge one number up a little, re-solve; nudge it down, re-solve; compare. That is 2 solves per number, so 12,166 solves for 6,083 numbers.

THE FAST WAY (what we did)
- Forward pass: solve for the price rises y (the model itself).
- Backward pass: solve one more system with the household weights w. This carries the households' spending back up the supply chain (z).
- (2) The sensitivity to every number is y times z transposed: one column times one row, a rank-one matrix.
- (1) Two solves instead of 12,166. We checked it against the slow way: they agree to 8 digits.

WHY THIS IS AN AI 211 TOPIC
- This is reverse-mode differentiation, which is what backpropagation is. In a neural network layer, the gradient of the weights is (input signal) times (error sent back), also one column times one row.
- The rounds behave like layers of a linear network. Because the largest eigenvalue of B is 0.51 (below 1), each layer shrinks the signal. In deep networks the same eigenvalue condition explains why signals fade (vanishing gradients).

IF ASKED "Is this really backpropagation?"
Yes in the mathematical sense: both compute all derivatives of one output with respect to many inputs with one forward and one backward pass. Our "network" is linear and its layers all share the same matrix B.
""")

# ---------------------------------------------------------------- 12. resolution
s = frame([("Finer tables change little, but ", False), ("the 16-industry table is 39% too low", True)],
          4, "Reliability")
sh = s.shapes
card(sh, 0.55, 1.45, 7.6, 5.1, "CONSUMER-PRICE EFFECT, % PER 10% FUEL INCREASE, BY TABLE")
colsx = [("2018", "80 industries", 0.192, 0.415), ("2018", "240 industries", 0.192, 0.409),
         ("2018", "16 industries*", None, 0.370), ("2012", "65 sectors", 0.349, 0.370)]
basey, sc = 5.35, 3.6
cx0, cwid, cg = 1.1, 1.15, 0.6
for i, (yr, nm, d, ind_) in enumerate(colsx):
    x = cx0 + i * (cwid + cg)
    if d is None:
        h = ind_ * sc
        b_ = box(sh, x, basey - h, cwid, h, fill="EEF2F7", line="9AA6BF", lw=1, shape=MSO_SHAPE.RECTANGLE)
        tot = ind_
    else:
        rect(sh, x, basey - d * sc, cwid, d * sc, FUEL)
        rect(sh, x, basey - (d + ind_) * sc, cwid, ind_ * sc, CYAN)
        tot = d + ind_
    text(sh, x - 0.2, basey - tot * sc - 0.38, cwid + 0.4, 0.3, f"{tot:.2f}", size=14, color=NAVY, bold=True, align="c")
    text(sh, x - 0.3, basey + 0.08, cwid + 0.6, 0.45, [[(yr, {"bold": True, "color": NAVY})], nm], size=9.5, align="c", line=0.95)
rect(sh, 0.85, basey, 7.0, 0.015, "B9C6D8")
rect(sh, 0.85, 1.98, 0.16, 0.16, FUEL); text(sh, 1.07, 1.92, 0.8, 0.25, "Direct", size=9, color=INK2)
rect(sh, 1.8, 1.98, 0.16, 0.16, CYAN); text(sh, 2.02, 1.92, 1.0, 0.25, "Indirect", size=9, color=INK2)
highlight(sh, cx0 - 0.12, basey - 0.61 * sc - 0.48, 2 * cwid + cg + 0.24, 0.61 * sc + 0.56, 1)
x16 = cx0 + 2 * (cwid + cg)
highlight(sh, x16 - 0.12, basey - 0.37 * sc - 0.48, cwid + 0.24, 0.37 * sc + 0.56, 2)
x12 = cx0 + 3 * (cwid + cg)
highlight(sh, x12 - 0.12, basey - 0.72 * sc - 0.48, cwid + 0.24, 0.72 * sc + 0.56, 3)
text(sh, 0.85, 6.05, 7.0, 0.35, "* fuel is merged into Manufacturing, so the shock is approximated as 10% × fuel’s 8% share of it",
     size=8.5, color=MUTE)
card(sh, 8.4, 1.45, 4.38, 5.1, "WHAT WE LEARN")
note(sh, 1, 8.6, 1.9, 4.05, "80 industries is enough", ["240 industries: 0.60% vs 0.61%", "No industry moves more than 0.04 pts"], size=10.5)
note(sh, 2, 8.6, 3.12, 4.05, "Too little detail hides fuel", ["At 16 industries the shock is spread", "over all manufacturing: 0.37%"], size=10.5)
note(sh, 3, 8.6, 4.34, 4.05, "2012 → 2018", ["Direct part fell: fuel was 3.5% of", "household spending, now 1.9%",
                                               "Indirect part grew: 0.37 → 0.42 pts"], size=10.5)
text(sh, 8.97, 5.95, 3.7, 0.5, "2012 used a different method; read as indicative", size=8.5, color=MUTE)
notes(s, """
TAKEAWAY: Using the bigger 240-industry table changes almost nothing. Using the small 16-industry table gives the wrong answer, because fuel disappears inside "Manufacturing".

WHAT TO SAY
- (1) 80 vs 240 industries: 0.61% vs 0.60%. Industry by industry, the biggest difference is 0.04 percentage points. So the 80-industry table is detailed enough.
- (2) PSA's 16-industry table has no separate fuel industry. It is merged into Manufacturing. The best we can do there is to raise all manufacturing prices by a small amount. That spreads the shock thinly and gives 0.37%, 39% too low.
- Lesson: the level of detail must keep the thing you are shocking (fuel) separate.
- (3) 2012 vs 2018: households bought more fuel directly in 2012 (3.5% of spending) than in 2018 (1.9%), so the direct part fell. But the indirect part grew from 0.37 to 0.42 points: more of the fuel cost now reaches households through other products.
- Careful: PSA built the 2012 table with a different method, so treat this comparison as a hint, not proof.

HOW WE CHECKED 80 vs 240
PSA's classification file says which of the 240 industries belong to each of the 80. Adding up the 240-industry table this way reproduces the 80-industry table exactly (difference 2 x 10^-16).
""")

# ---------------------------------------------------------------- 13. policy
s = frame([("Fuel-efficient transport beats less transport: ", False), ("3.6% vs 1.4%", True)],
          5, "Conclusion")
sh = s.shapes
card(sh, 0.55, 1.45, 7.75, 5.1, "CUT IN THE INDIRECT CONSUMER-PRICE EFFECT FROM A 20% IMPROVEMENT (%)")
rect(sh, 0.85, 1.9, 0.16, 0.16, FUEL); text(sh, 1.07, 1.84, 2.2, 0.25, "Uses 20% less fuel", size=9, color=INK2)
rect(sh, 3.3, 1.9, 0.16, 0.16, CYAN); text(sh, 3.52, 1.84, 3.5, 0.25, "Others buy 20% less of its service", size=9, color=INK2)
pol = [("Land transport", 3.56, 1.43), ("Air transport", 3.63, 0.46), ("Electricity", 2.94, 1.97)]
py0, scl = 2.4, 1.2
for i, (nm, f_, l_) in enumerate(pol):
    y = py0 + i * 1.25
    text(sh, 0.85, y, 1.9, 0.75, nm, size=11, color=NAVY, bold=True, anchor="m")
    rect(sh, 2.85, y, scl * f_, 0.34, FUEL)
    text(sh, 2.85 + scl * f_ + 0.08, y, 0.8, 0.34, f"{f_:.1f}%", size=10.5, color=NAVY, bold=True, anchor="m")
    rect(sh, 2.85, y + 0.41, scl * l_, 0.34, CYAN)
    text(sh, 2.85 + scl * l_ + 0.08, y + 0.41, 0.8, 0.34, f"{l_:.1f}%", size=10.5, color=NAVY, bold=True, anchor="m")
highlight(sh, 2.78, py0 - 0.06, scl * 3.56 + 0.85, 0.44, 1)
highlight(sh, 2.78, py0 + 0.36, scl * 1.43 + 0.85, 0.44, 2, corner="br")
text(sh, 0.85, 6.0, 7.2, 0.4, "Same model, one number changed at a time; results are exact, not estimates", size=9, color=MUTE)
card(sh, 8.55, 1.45, 4.23, 3.0, "TWO KINDS OF IMPROVEMENT")
note(sh, 1, 8.75, 1.9, 3.9, "Fuel efficiency", ["The industry needs 20% less fuel", "per peso of output"], size=10.5)
note(sh, 2, 8.75, 3.05, 3.9, "Logistics efficiency", ["Other industries buy 20% less", "transport or power per peso"], size=10.5)
card(sh, 8.55, 4.65, 4.23, 1.9, "TESTING SCENARIOS IS CHEAP")
text(sh, 8.8, 5.0, 3.8, 0.55, "60× faster", size=22, color=NAVY, bold=True)
text(sh, 8.8, 5.55, 3.8, 0.9, "A shortcut formula (Sherman–Morrison) updates the answer in 9 microseconds instead of 575",
     size=10, color=INK2, line=1.05)
notes(s, """
TAKEAWAY: If the goal is to soften fuel price shocks, making transport use less fuel helps more than making the economy use less transport.

WHAT TO SAY
- We tested two kinds of improvement, 20% each, for land transport, air transport and electricity.
- (1) Fuel efficiency: the industry needs 20% less fuel to produce the same output (for example, more efficient vehicles or power plants). For land transport, this cuts the indirect consumer-price effect by 3.6%.
- (2) Logistics efficiency: other industries buy 20% less land transport per peso of output (shorter routes, better warehousing). This cuts it by only 1.4%.
- Why? Slide 11: the answer depends mostly on fuel-purchase numbers. Fuel efficiency changes exactly those numbers.
- Electricity is the exception where both levers are similar (2.9% vs 2.0%), because so many industries buy power.

HOW WE COMPUTE SCENARIOS FAST
- Fuel efficiency only changes the first-round numbers, so the answer changes in a straight line: no new matrix calculation needed.
- Logistics efficiency changes one row of the matrix. The Sherman–Morrison formula updates the answer for a one-row change without re-solving the whole system: 9 microseconds instead of 575, about 60 times faster. That lets you test thousands of policy scenarios.

IF ASKED "Are 3.6% and 1.4% big?"
They are percentage cuts of the indirect effect (0.42 points). 3.6% of 0.42 is about 0.015 points. Small for one measure, but these are the relative strengths of the two levers.
""")

# ---------------------------------------------------------------- 14. conclusion
s = frame([("Fuel costs reach households mostly ", False), ("through other industries’ prices", True)],
          5, "Conclusion")
sh = s.shapes
big = [("Size", "0.61%", "rise in consumer prices; two-thirds comes through other industries"),
       ("Who", "6 industries", "a stable top tier, with prices up 1.8% to 2.8%"),
       ("Trust", "10 of 6,083", "numbers drive half the answer, and most are fuel purchases")]
for i, (hd, num, body) in enumerate(big):
    x = 0.55 + i * 4.14
    card(sh, x, 1.45, 3.95, 2.25)
    text(sh, x + 0.25, 1.65, 3.0, 0.3, hd, size=12, color=NAVY, bold=True)
    marker(sh, i + 1, x + 3.5, 1.65)
    text(sh, x + 0.25, 2.0, 3.5, 0.75, num, size=32, color=CYAN, bold=True)
    text(sh, x + 0.25, 2.8, 3.5, 0.8, body, size=10.5, color=INK2, line=1.05)
card(sh, 0.55, 3.9, 12.23, 1.5, "LIMITS", fill="F2F6FB", line=None)
lims = [("Fixed recipes: ", "firms cannot switch away from fuel"), ("Full pass-through: ", "no firm absorbs the cost"),
        ("Average household: ", "not yet low-income households"), ("One year: ", "2018 data; 2012 only as a check")]
for i, (a_, b_) in enumerate(lims):
    x = 0.8 + (i % 2) * 6.0
    y = 4.3 + (i // 2) * 0.48
    text(sh, x, y, 5.8, 0.4, [[(a_, {"bold": True, "color": NAVY}), b_]], size=11, color=INK2, bullets=True)
banner(sh, 0.55, 5.6, 12.23, 0.95, "TAKEAWAY",
       "Watch fuel use in transport, power and food making: those few numbers set both the size of the price shock and how far we can trust it. Next: low-income households (FIES weights) and oil and gas shocks together.")
notes(s, """
TAKEAWAY: Three numbers to remember.

WHAT TO SAY
- (1) Size: a 10% fuel price increase raises consumer prices by about 0.61%. Two-thirds of that comes through other industries, not the fuel households buy themselves.
- (2) Who: six industries carry the biggest increases, 1.8% to 2.8%. That group survives 2,000 simulations; the exact #1 does not.
- (3) Trust: 10 of the table's 6,083 numbers drive half of the answer, and they are mostly fuel purchases. And how reliable each industry's number is depends on how many supply-chain steps separate it from fuel.

LIMITS (say them before someone asks)
- Recipes are fixed: in reality firms may switch to other energy when fuel gets expensive.
- Full pass-through: in reality some firms absorb part of the cost.
- We used the average household. Low-income households spend more of their budget on food and fares, so their increase may be different. This is our next step, using PSA's Family Income and Expenditure Survey.
- 2018 is one year.

CLOSING LINE
"If you only measure a few numbers well, measure how much fuel transport, power plants and food manufacturers use."
""")

# ---------------------------------------------------------------- 15. backup: how the code works
s = frame([("Backup: from PSA spreadsheet to results ", False), ("in five steps", True)], -1, "Backup")
sh = s.shapes
pipe = [("Read the table", "load_psa2018", "PSA .xlsx → Z, x, imports, household spending"),
        ("Make recipes", "coefficients", "A = Z / x and value-added shares"),
        ("Split imports", "import_shares", "m = imports / domestic use"),
        ("Solve", "cost_push", "(I − B)ᵀ y = a: price rise of every industry"),
        ("Test it", "monotone_bounds · monte_carlo · cpi_gradient", "bounds, 2,000 simulations, sensitivities, scenarios")]
pw_, pg = 2.25, 0.22
for i, (h1, fn, desc) in enumerate(pipe):
    x = 0.55 + i * (pw_ + pg)
    card(sh, x, 1.5, pw_, 2.6)
    marker(sh, i + 1, x + 0.2, 1.7)
    text(sh, x + 0.55, 1.68, pw_ - 0.65, 0.35, h1, size=12, color=NAVY, bold=True)
    fb_ = box(sh, x + 0.18, 2.2, pw_ - 0.36, 0.55, fill=NAVY, line=None, radius=0.2)
    label_in(sh, fb_, fn, size=8.5, color="FFFFFF")
    text(sh, x + 0.2, 2.9, pw_ - 0.4, 1.1, desc, size=10, color=INK2, line=1.05)
    if i < 4:
        arrow(sh, x + pw_ + 0.02, 2.7, pg - 0.04, h=0.16, color=CYAN)
card(sh, 0.55, 4.3, 12.23, 2.25, "HOW TO RUN IT AND CHECK IT")
text(sh, 0.8, 4.7, 5.8, 1.8, ["pip install numpy scipy pandas matplotlib openpyxl",
                              "python code/run_all.py data_raw my_outputs",
                              "About 15 seconds; writes tables T1–T8 and data/"],
     size=10.5, color=INK2, bullets=True, space_after=4)
text(sh, 6.8, 4.7, 5.8, 1.8, [[("Built-in checks: ", {"bold": True, "color": NAVY}), "our A and Leontief inverse match PSA’s published ones to 6 × 10⁻⁹"],
                              [("Theorem check: ", {"bold": True, "color": NAVY}), "steps (APL) = error factor, to 10⁻¹⁰"],
                              [("Same seeds: ", {"bold": True, "color": NAVY}), "simulation results repeat exactly"]],
     size=10.5, color=INK2, bullets=True, space_after=4)
notes(s, """
USE THIS SLIDE ONLY IF ASKED ABOUT THE CODE.

THE FIVE STEPS (function names are in code/fuelio.py)
1. load_psa2018 reads the PSA spreadsheet: the 80 x 80 block of purchases (Z), total output (x), imports, exports and household spending.
2. coefficients divides each column by output: A = Z / x. Also value-added shares v = (wages + profit + taxes) / output.
3. import_shares computes, for each product, the share of domestic use that is imported: m = imports / (output - exports + imports). Fuel: 44%.
4. cost_push builds the first-round push a (10% x each industry's fuel recipe) and the matrix B (locally made inputs among the other 79 industries), then solves (I - B) transposed times y = a. y is the price increase of each industry.
5. The tests: monotone_bounds (the sharp error bounds), monte_carlo (2,000 simulated tables), cpi_sensitivity and cpi_gradient (the rank-one sensitivities from a forward and a backward solve), sherman_morrison_row_scale (fast scenarios).

HOW TO SHOW IT LIVE
Run: python code/run_all.py data_raw my_outputs. It prints the PSA validation (6e-09), the household effect (0.192% direct, 0.415% indirect) and the two theorem checks.
""")


# ---------------------------------------------------------------- 15b. backup: syllabus map
s = frame([("Backup: every method comes from ", False), ("an AI 211 topic", True)], -1, "Backup")
sh = s.shapes
card(sh, 0.55, 1.45, 12.23, 5.1)
rowsS = [("What we did", "AI 211 topic", "Week"),
         ("Solve (I − B)ᵀ y = a for every price rise", "Ax = b; LU decomposition with row swaps", "1, 4"),
         ("Cost recipes A = Z ÷ x; check 240 → 80 by S Z Sᵀ", "Matrix multiplication", "1"),
         ("Rounds a + aB + aB² + … = a (I − B)⁻¹", "Inverses, matrix powers and series", "4, 6"),
         ("Spectral radius 0.51: why the rounds shrink", "Eigenvalues; computing eigenvalues", "6, 10–11"),
         ("κ₂ = 2.69, largest over smallest singular value", "Singular value decomposition", "8"),
         ("‖B‖₁ = 0.68 and the 1- and ∞-norms", "Norms", "9"),
         ("Condition number 4.07 vs our per-industry rule", "Stability and conditioning", "10–11"),
         ("Policy scenarios in 9 μs", "Sherman–Morrison–Woodbury", "10–11"),
         ("All 6,083 sensitivities from 2 solves (y zᵀ)", "Jacobians; backpropagation; rank one", "2, 12–13"),
         ("Error rule = steps from fuel (our theorem)", "Extension of conditioning, tested by experiment", "16–17")]
cxs, cws = (0.85, 6.6, 11.35), (5.6, 4.6, 1.2)
for i, row in enumerate(rowsS):
    yy = 1.62 + i * 0.4
    if i == 0:
        rect(sh, 0.75, yy - 0.02, 11.83, 0.38, NAVY)
    elif i % 2 == 0:
        rect(sh, 0.75, yy - 0.02, 11.83, 0.38, "F2F6FB")
    for c_, (xx, ww) in enumerate(zip(cxs, cws)):
        text(sh, xx, yy, ww, 0.34, row[c_], size=10 if i else 9.5, color="FFFFFF" if i == 0 else (NAVY if c_ == 0 else INK2),
             bold=(i == 0 or c_ == 0), anchor="m")
highlight(sh, 0.7, 1.62 + 10 * 0.4 - 0.06, 11.93, 0.46, 1, corner="br")
marker(sh, 1, 0.85, 6.04)
text(sh, 1.22, 6.1, 11.4, 0.35, [[
     "Weeks 16–17 ask to extend a class topic and test it with computational experiments. Statistics (Kendall's τ, the delta method) only summarise the simulations."]],
     size=9.5, color=INK2)
notes(s, """
USE THIS SLIDE IF ASKED HOW THE PROJECT FITS THE COURSE.

WHAT TO SAY
- Every linear algebra method we used is in the AI 211 syllabus: solving Ax = b with LU, matrix powers and inverses, eigenvalues, the SVD, norms, conditioning, Sherman-Morrison, and Jacobians / backpropagation.
- (1) Our own contribution extends the conditioning topic: we proved that the per-industry error factor equals the number of supply-chain steps from fuel (APL), and tested it numerically. That is what the group project asks: extend a class topic and investigate it with computational experiments.
- What is not linear algebra: input-output economics is the application; Kendall's tau and the delta method are statistics we used only to summarise the 2,000 simulations.
""")

# ---------------------------------------------------------------- 16. references
s = frame([("References", False)], -1, "Sources")
sh = s.shapes
refs = [
    "Philippine Statistics Authority (2021). 2018 Input–Output Accounts of the Philippines. psa.gov.ph",
    "Leontief, W. (1936). Quantitative input and output relations in the economic systems of the United States. Rev. Econ. Stat. 18(3)",
    "Miller, R. E., Blair, P. D. (2009). Input–Output Analysis: Foundations and Extensions, 2nd ed. Cambridge University Press",
    "Dietzenbacher, E., Romero, I. (2007). Production chains in an interregional framework: average propagation lengths. Int. Reg. Sci. Rev. 30(4)",
    "Skeel, R. D. (1979). Scaling for numerical stability in Gaussian elimination. J. ACM 26(3)",
    "Higham, N. J. (2002). Accuracy and Stability of Numerical Algorithms, 2nd ed. SIAM",
    "Sonis, M., Hewings, G. J. D. (1992). Coefficient change in input–output models. Econ. Syst. Res. 4(2)",
    "Sherman, J., Morrison, W. J. (1950). Adjustment of an inverse matrix. Ann. Math. Stat. 21(1)",
    "Lenzen, M., Wood, R., Wiedmann, T. (2010). Uncertainty analysis for multi-region input–output models. Econ. Syst. Res. 22(1)",
    "Valadkhani, A., Mitchell, W. F. (2002). Petroleum prices, inflation and household expenditures in Australia. Aust. Econ. Rev. 35(2)",
]
card(sh, 0.55, 1.45, 12.23, 5.1)
text(sh, 0.85, 1.75, 11.7, 4.7, [f"[{i + 1}]  {r}" for i, r in enumerate(refs)], size=10.5, color=INK2, space_after=6)
notes(s, "Full reference list with DOIs is in the paper draft.")

out = "/home/claude/deck/Fuel_Cost_Propagation_Deck.pptx"
prs.save(out)
print("saved", out, len(prs.slides), "slides")
