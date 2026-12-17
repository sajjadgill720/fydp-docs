"""Knovera mid-defence deck, story edition.

Keeps the title slide and the thank-you slide from Knovera_Mid_Defence_v3.pptx exactly,
and replaces everything between them with a picture-led story:
problem -> what changed -> the voyage -> island 1 -> transfer -> Asta -> evidence ->
requirements -> architecture -> decisions -> testing -> demo -> feasibility -> progress -> docs.

    python -I fydp/build/build_story_deck.py      (writes fydp/out/Knovera_Mid_Defence_v4.pptx)
"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", ".."))
A = lambda *p: os.path.join(HERE, "assets", *p)
SRC = os.path.join(ROOT, "fydp", "out", "Knovera_Mid_Defence_v3.pptx")
OUT = os.path.join(ROOT, "fydp", "out", "Knovera_Mid_Defence_v6.pptx")

DEEP = "123B37"; TEAL = "1F6F66"; TEAL2 = "2E8C80"; MINT = "E4F1EE"; MIST = "F4F8F7"
HONEY = "E9A23B"; HONEYL = "FCEBC8"; TERRA = "C2563B"; TERRAL = "F8DED6"
RIVER = "2F7FA0"; RIVERL = "DCEDF4"; PLUM = "6B4C8A"; PLUML = "ECE5F3"
INK = "18302D"; MUTED = "56706B"; WHITE = "FFFFFF"; LINE = "C9DAD6"; SAND = "FBF6EC"
HEAD = "Georgia"; BODY = "Segoe UI"
SW, SH = 13.333, 7.5

prs = Presentation(SRC)
BLANK = prs.slide_layouts[6]
rgb = RGBColor.from_string

# ---------------------------------------------------------------- keep slide 1 and the thank-you slide
lst = prs.slides._sldIdLst
ids = list(lst)
thanks_id = None
for i, sid in enumerate(ids):
    s = prs.slides[i]
    txt = " ".join(sh.text_frame.text for sh in s.shapes if sh.has_text_frame)
    if i != 0 and "Thank you" in txt and thanks_id is None:
        thanks_id = sid
for i, sid in enumerate(ids):
    if i == 0 or sid is thanks_id:
        continue
    prs.part.drop_rel(sid.rId)
    lst.remove(sid)
assert thanks_id is not None and len(lst) == 2
from pptx.opc.packuri import PackURI
for _i, _sid in enumerate(list(lst)):          # give kept slides names new slides can never collide with
    _part = prs.part.related_part(_sid.rId)
    _part.partname = PackURI(f"/ppt/slides/slide{900 + _i}.xml")


# ---------------------------------------------------------------- helpers
def set_alpha(shape, alpha):
    clr = shape.fill._xPr.find(qn("a:solidFill"))[0]
    etree.SubElement(clr, qn("a:alpha")).set("val", str(int(alpha * 1000)))


def shadow(shape, blur=14, dist=4, alpha=22):
    spPr = shape._element.spPr
    eff = etree.SubElement(spPr, qn("a:effectLst"))
    sh = etree.SubElement(eff, qn("a:outerShdw"), blurRad=str(int(blur * 12700)), dist=str(int(dist * 12700)),
                          dir="5400000", algn="t", rotWithShape="0")
    c = etree.SubElement(sh, qn("a:srgbClr"), val="000000")
    etree.SubElement(c, qn("a:alpha"), val=str(alpha * 1000))


def box(s, x, y, w, h, fill=WHITE, line=None, r=None, shape=None, lw=1.0, alpha=None, sh=False):
    kind = shape or (MSO_SHAPE.ROUNDED_RECTANGLE if r is not None else MSO_SHAPE.RECTANGLE)
    b = s.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    if r is not None and kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        b.adjustments[0] = r
    if fill is None:
        b.fill.background()
    else:
        b.fill.solid(); b.fill.fore_color.rgb = rgb(fill)
        if alpha is not None:
            set_alpha(b, alpha)
    if line:
        b.line.color.rgb = rgb(line); b.line.width = Pt(lw)
    else:
        b.line.fill.background()
    if sh:
        shadow(b)
    b.text_frame.text = ""
    return b


def grad(s, x, y, w, h, color, a0, a1, angle=0):
    """Rectangle with a one-colour gradient from opacity a0 to a1 (percent), angle in degrees."""
    b = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    b.line.fill.background()
    spPr = b._element.spPr
    for tag in ("a:solidFill", "a:noFill", "a:gradFill"):
        for e in spPr.findall(qn(tag)):
            spPr.remove(e)
    g = etree.fromstring(
        f'<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" rotWithShape="1"><a:gsLst>'
        f'<a:gs pos="0"><a:srgbClr val="{color}"><a:alpha val="{a0 * 1000}"/></a:srgbClr></a:gs>'
        f'<a:gs pos="100000"><a:srgbClr val="{color}"><a:alpha val="{a1 * 1000}"/></a:srgbClr></a:gs>'
        f'</a:gsLst><a:lin ang="{angle * 60000}" scaled="0"/></a:gradFill>')
    prst = spPr.find(qn("a:prstGeom"))
    prst.addnext(g)
    return b


def text(s, x, y, w, h, content, size=14, color=INK, bold=False, font=BODY, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, italic=False, margin=0, spacing=None, shape=None, line=None):
    tb = shape if shape is not None else s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(margin); tf.margin_top = tf.margin_bottom = Inches(margin * 0.6)
    tf.vertical_anchor = anchor
    paras = content if isinstance(content, list) else [content]
    for i, pc in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if spacing:
            p.space_after = Pt(spacing)
        if line:
            p.line_spacing = line
        runs = pc if isinstance(pc, list) else [(pc, {})]
        for rt, o in runs:
            r = p.add_run(); r.text = rt
            f = r.font; f.size = Pt(o.get("size", size)); f.color.rgb = rgb(o.get("color", color))
            f.bold = o.get("bold", bold); f.italic = o.get("italic", italic); f.name = o.get("font", font)
    return tb


def rounded(pic, adj=0.06):
    prst = pic._element.spPr.find(qn("a:prstGeom"))
    prst.set("prst", "roundRect")
    av = prst.find(qn("a:avLst"))
    if av is None:
        av = etree.SubElement(prst, qn("a:avLst"))
    etree.SubElement(av, qn("a:gd"), name="adj", fmla=f"val {int(adj * 100000)}")


def img(s, path, x, y, w=None, h=None, r=None, sh=False, border=None):
    pic = s.shapes.add_picture(path, Inches(x), Inches(y), Inches(w) if w else None, Inches(h) if h else None)
    if r is not None:
        rounded(pic, r)
    if border:
        pic.line.color.rgb = rgb(border); pic.line.width = Pt(2.5)
    if sh:
        shadow(pic)
    return pic


def cover(s, path, x, y, w, h, r=None, sh=False, focus=(0.5, 0.5), border=None):
    """Picture cropped to fill the box; focus picks which part survives the crop."""
    iw, ih = Image.open(path).size
    pic = s.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
    ab, ai = w / h, iw / ih
    if ai > ab:
        keep = ab / ai; c = 1 - keep
        pic.crop_left = c * focus[0]; pic.crop_right = c * (1 - focus[0])
    else:
        keep = ai / ab; c = 1 - keep
        pic.crop_top = c * focus[1]; pic.crop_bottom = c * (1 - focus[1])
    if r is not None:
        rounded(pic, r)
    if border:
        pic.line.color.rgb = rgb(border); pic.line.width = Pt(2.5)
    if sh:
        shadow(pic)
    return pic


def icon(s, key, x, y, d, fill=TEAL, col="w", ring=None):
    c = box(s, x, y, d, d, fill=fill, shape=MSO_SHAPE.OVAL, line=ring, lw=2 if ring else 1)
    pad = d * 0.24
    p = img(s, A("icons", f"{key}_{col}.png"), x + pad, y + pad, d - 2 * pad, d - 2 * pad)
    return c, p


def pill(s, x, y, w, h, label, fill=TEAL, color=WHITE, size=11, bold=True, line=None, alpha=None):
    b = box(s, x, y, w, h, fill=fill, r=0.5, line=line, alpha=alpha)
    text(s, 0, 0, 0, 0, label, size=size, color=color, bold=bold, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE, shape=b)
    return b


def arrow(s, x1, y1, x2, y2, color=MUTED, w=2.0, dash=False, head=True):
    c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = rgb(color); c.line.width = Pt(w)
    ln = c.line._get_or_add_ln()
    if dash:
        etree.SubElement(ln, qn("a:prstDash"), val=dash if isinstance(dash, str) else "sysDash")
    if head:
        etree.SubElement(ln, qn("a:tailEnd"), type="triangle", w="med", len="med")
    return c


# animation engine (entrance effects, played automatically in order)
ANIMS, NEW, TRIGS = {}, [], {}


def on_click(s, trigger, shapes, kind="zoom", step=120, dur=450):
    """Reveal shapes when the presenter clicks `trigger` during the show (a PowerPoint trigger)."""
    L = []
    for i, sh in enumerate(shapes):
        for sub in (sh if isinstance(sh, tuple) else (sh,)):
            L.append((sub, kind, i * step, dur))
    TRIGS.setdefault(s.slide_id, []).append((trigger, L))


def anim(s, shapes, kind="fade", delay=0, step=0, dur=500):
    if not isinstance(shapes, (list, tuple)):
        shapes = [shapes]
    L = ANIMS.setdefault(s.slide_id, [])
    for i, sh in enumerate(shapes):
        for sub in (sh if isinstance(sh, tuple) else (sh,)):
            L.append((sub, kind, delay + i * step, dur))


def _eff(spid, kind, delay, dur, ids):
    n = lambda: str(next(ids))
    vis = (f'<p:set><p:cBhvr><p:cTn id="{n()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
           f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>'
           f'</p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>')

    def prop(attr, a, b):
        return (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{n()}" dur="{dur}" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr>'
                f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="{a}"/></p:val></p:tav>'
                f'<p:tav tm="100000"><p:val><p:strVal val="{b}"/></p:val></p:tav></p:tavLst></p:anim>')

    def filt(f):
        return (f'<p:animEffect transition="in" filter="{f}"><p:cBhvr><p:cTn id="{n()}" dur="{dur}"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>')
    if kind == "fade":
        pre, sub, body = 10, 0, vis + filt("fade")
    elif kind == "rise":
        pre, sub, body = 42, 0, vis + filt("fade") + prop("ppt_x", "#ppt_x", "#ppt_x") + prop("ppt_y", "#ppt_y+.06", "#ppt_y")
    elif kind == "zoom":
        pre, sub, body = 53, 16, vis + prop("ppt_w", "0", "#ppt_w") + prop("ppt_h", "0", "#ppt_h") + filt("fade")
    elif kind == "wipe":
        pre, sub, body = 22, 8, vis + filt("wipe(left)")
    else:
        raise ValueError(kind)
    o = n()
    return (f'<p:par><p:cTn id="{o}" presetID="{pre}" presetClass="entr" presetSubtype="{sub}" fill="hold" '
            f'nodeType="withEffect"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>{body}'
            f'</p:childTnLst></p:cTn></p:par>')


NS = ('xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"')


def apply_motion():
    for s in NEW:
        el = s._element
        el.append(etree.fromstring(f'<p:transition {NS} spd="med"><p:fade/></p:transition>'))
        effs = ANIMS.get(s.slide_id) or []
        trigs = TRIGS.get(s.slide_id) or []
        if not effs and not trigs:
            continue

        def gen():
            i = 5
            while True:
                yield i; i += 1
        ids = gen()
        inner = "".join(_eff(sh.shape_id, k, d, du, ids) for sh, k, d, du in effs)
        interactive = ""
        for trig, L in trigs:
            tid = trig.shape_id
            seq_id, a, b = next(ids), next(ids), next(ids)
            body = "".join(_eff(sh.shape_id, k, d, du, ids) for sh, k, d, du in L)
            body = body.replace('nodeType="withEffect"', 'nodeType="clickEffect"', 1)
            cond = f'<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{tid}"/></p:tgtEl></p:cond>'
            interactive += (
                f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="{seq_id}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">'
                f'<p:stCondLst>{cond}</p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst>'
                f'<p:par><p:cTn id="{a}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
                f'<p:par><p:cTn id="{b}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{body}'
                f'</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>'
                f'<p:nextCondLst>{cond}</p:nextCondLst></p:seq>')
        el.append(etree.fromstring(
            f'<p:timing {NS}><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
            f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
            f'<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>'
            f'<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            f'{inner}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
            f'</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
            f'{interactive}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'))


RUBRIC = {1: ("Requirements", "GA-3", TERRA), 2: ("Architecture", "GA-4", TEAL), 3: ("Testing", "GA-4", RIVER),
          4: ("MVS", "GA-4", HONEY), 5: ("Progress", "GA-6", PLUM), 6: ("Documentation", "GA-7", DEEP)}
NUM = [1]


# Slides go in one at a time, after the owner approves each preview.
# Build:   python -I fydp/build/build_story_deck.py              -> the deck with approved slides only
# Preview: python -I fydp/build/build_story_deck.py <key>        -> fydp/out/preview.pptx with that slide added
import sys
# owner, 17 Dec: v3/v4 look, 15-20 slides, Excellent on every rubric row, approve slide by slide
ORDER = ["voyage", "hook", "v6_problem", "v6_loop", "v6_req_sources", "v6_req_constraints", "v6_c4", "v6_design", "v6_test", "v6_trace", "v6_mvs", "v6_risk", "v6_gantt", "v6_team", "v6_docs"]   # owner 17 Dec: no overview slide; the map slide is the overview of the platform
APPROVED = ["voyage", "hook", "v6_problem", "v6_loop", "v6_req_sources", "v6_req_constraints", "v6_c4", "v6_design", "v6_test", "v6_trace", "v6_mvs", "v6_risk", "v6_gantt", "v6_team", "v6_docs"]   # owner approved, 17 Dec
PREVIEW = sys.argv[1].split(",") if len(sys.argv) > 1 else []
KEEP = [k for k in ORDER if k in APPROVED or k in PREVIEW]
KEYED = {}
NUMBOX = {}


def new_slide(key, bg=WHITE):
    s = prs.slides.add_slide(BLANK)
    s.background.fill.solid(); s.background.fill.fore_color.rgb = rgb(bg)
    NEW.append(s)
    KEYED[s.slide_id] = key
    if key in KEEP:
        NUM[0] += 1
    return s


def chapter(s, n, name, dark=False):
    """Small story-chapter marker, top left."""
    c = WHITE if dark else TEAL
    t = text(s, 0.6, 0.36, 7, 0.3, [[(f"CHAPTER {n}  ", {"bold": True, "color": HONEY if dark else TERRA}),
                                    (name.upper(), {"bold": True, "color": c})]], size=11)
    return t


def title(s, t, dark=False, x=0.6, y=0.64, w=9.4, size=30):
    return text(s, x, y, w, 0.9, t, size=size, color=WHITE if dark else INK, font=HEAD)


def rubric(s, crit, dark=False):
    name, ga, col = RUBRIC[crit]
    p = box(s, 10.9, 0.4, 1.85, 0.4, fill=col, r=0.5)
    text(s, 0, 0, 0, 0, [[(f"Rubric {crit} ", {"bold": True}), (f"· {name}", {})]], size=9.5, color=WHITE,
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=p)


def footer(s, dark=False):
    col = "9FB8B3" if dark else "8AA19C"
    text(s, 0.6, 7.1, 6, 0.25, "Knovera · FYDP Mid Defence · 18 Dec 2026", size=9, color=col)
    NUMBOX[s.slide_id] = text(s, 12.1, 7.1, 0.65, 0.25, str(NUM[0]), size=9, color=col, align=PP_ALIGN.RIGHT)


import copy
_NOTE_BODY = [sh for sh in prs.slides[0].notes_slide.placeholders if sh.placeholder_format.type == 2][0]._element


def notes(s, t):
    ns = s.notes_slide
    if ns.notes_text_frame is None:
        el = copy.deepcopy(_NOTE_BODY)
        ns.shapes._spTree.append(el)
    ns.notes_text_frame.text = t


SHOT = lambda n: A("shots", n)
ART = lambda n: A("art", n)
AV = lambda n: A("av", n)

# ======================================================================
# 2. YOU DECIDE: an interactive opener (click a pack, then click the rain)
# ======================================================================
s = new_slide("hook", DEEP)
bg = cover(s, ART("voyage-market.png"), 0, 0, SW, SH, focus=(0.5, 0.45))
veil = box(s, 0, 0, SW, SH, fill=DEEP, alpha=72)
g = grad(s, 0, 0, SW, 2.6, DEEP, 85, 0, angle=90)
ch = chapter(s, 1, "You decide", dark=True)
h = text(s, 0.6, 0.72, 8.6, 1.4, [[("Six friends. Ten shells.", {})],
                                   [("Which pack would you buy?", {"color": HONEY})]],
         size=34, color=WHITE, font=HEAD, line=1.05)
cue = pill(s, 9.55, 1.25, 3.15, 0.4, "Click a pack to choose", fill=WHITE, color=INK, size=11, alpha=92)
sunny_tag = pill(s, 9.55, 0.62, 3.15, 0.46, "\u2600  Today: sunny, 6 friends", fill=HONEY, color=INK, size=12)

PACKS = [("bag", "Bag", "3 sweets", "3 shells", ("+3", "Sold out. 3 friends left with nothing.", TEAL2),
          ("+1", "1 sweet got soaked.", TEAL2)),
         ("jar", "Jar", "6 sweets", "5 shells", ("+7", "Every friend got one. None left over.", TEAL),
          ("\u22121", "4 sweets got soaked.", TERRA)),
         ("crate", "Crate", "10 sweets", "7 shells", ("+5", "Cheapest each, but 4 melted.", TEAL2),
          ("\u22123", "8 sweets wasted.", TERRA))]
CREAM = "FFF8E7"
cw, chh, cy = 2.55, 2.95, 3.05
sun_res, rain_res, hots = [], [], []
for i, (key, name, n, cost, sun, rain) in enumerate(PACKS):
    x = 0.6 + i * (cw + 0.35)
    card = box(s, x, cy, cw, chh, fill=CREAM, r=0.08, sh=True, line=HONEY, lw=1.5)
    pw = Image.open(ART(f"pack_{key}.png")).size
    ih = 1.55; iw = ih * pw[0] / pw[1]
    if iw > cw - 0.4:
        iw = cw - 0.4; ih = iw * pw[1] / pw[0]
    pic = img(s, ART(f"pack_{key}.png"), x + (cw - iw) / 2, cy + 0.18 + (1.55 - ih) / 2, iw, ih)
    t = text(s, x, cy + 1.85, cw, 1.0, [[(name, {"bold": True, "size": 17, "font": HEAD})],
                                       [(f"{n} for {cost}", {"size": 12.5, "color": MUTED})]],
             color=INK, align=PP_ALIGN.CENTER)
    # sunny result, appears over the top of the card
    d, msg, col = sun
    rb = box(s, x + 0.12, cy - 0.85, cw - 0.24, 0.72, fill=WHITE, r=0.25, sh=True)
    rv = pill(s, x + 0.22, cy - 0.76, 0.85, 0.54, d, fill=col, size=18)
    rt = text(s, x + 1.13, cy - 0.83, cw - 1.33, 0.7, msg, size=10.5, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    sun_res.append((rb, rv, rt))
    # rainy result, appears under the card
    d, msg, col = rain
    wb = box(s, x + 0.12, cy + chh + 0.13, cw - 0.24, 0.62, fill=RIVERL, r=0.25, sh=True)
    wv = pill(s, x + 0.22, cy + chh + 0.2, 0.85, 0.48, d, fill=col, size=16)
    wt = text(s, x + 1.13, cy + chh + 0.13, cw - 1.33, 0.62, msg, size=10.5, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    rain_res.append((wb, wv, wt))
    hot = box(s, x, cy, cw, chh, fill=WHITE, r=0.08, alpha=0)   # invisible click target over the card
    hot.name = f"Choose {name}"
    hots.append(hot)

# right column: the twist
rx = 9.55
rain_btn = box(s, rx, 3.05, 3.15, 1.15, fill=RIVER, r=0.2, sh=True)
rain_ic = img(s, A("icons", "cloud_w.png"), rx + 0.22, 3.33, 0.6, 0.6)
rain_t = text(s, rx + 0.95, 3.1, 2.1, 1.05, [[("Tomorrow it rains", {"bold": True, "size": 15})],
                                             [("Only 2 friends. Click to see.", {"size": 10.5, "color": "D8ECF3"})]],
              color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
rain_hot = box(s, rx, 3.05, 3.15, 1.15, fill=WHITE, r=0.2, alpha=0)
rain_hot.name = "Tomorrow it rains"
rain_tag = pill(s, rx, 0.62, 3.15, 0.46, "\u2601  Tomorrow: rain, 2 friends", fill=RIVER, size=12)
punch = box(s, rx, 4.4, 3.15, 1.95, fill=WHITE, r=0.1, sh=True)
pt = text(s, rx + 0.22, 4.5, 2.75, 1.8, [[("No pack is right every time.", {"bold": True, "size": 15, "font": HEAD})],
                                          [("The best choice changed when the day changed. Reading the situation is the skill. "
                                            "Knovera lets children practise it before life asks.", {"size": 11, "color": MUTED})]],
         color=INK, spacing=5)
footer(s, dark=True)

# opening motion (plays by itself)
anim(s, [veil], "fade", 0, dur=600); anim(s, [ch, h], "rise", 200, 250); anim(s, [sunny_tag], "zoom", 700)
anim(s, [cue], "fade", 1000)
# clicks
for hot, res in zip(hots, sun_res):
    on_click(s, hot, [res], kind="zoom")
on_click(s, rain_hot, [(rain_tag,)] + rain_res + [(punch, pt)], kind="rise", step=350)
notes(s, "Speaker: Sajjad (1:00). Start with a question, not a slide about us. "
         "Ask the panel: six friends, 10 shells, which pack would you buy? Click the pack they pick (or all three): "
         "bag +3 but three friends go home empty, jar +7, crate +5 but four melt. "
         "Then click 'Tomorrow it rains': only two friends, and the jar now loses 1, the crate loses 3, the small bag wins. "
         "Line: 'No pack is right every time. That is exactly what we teach: reading the situation, not memorising an answer.' "
         "The clicks are PowerPoint triggers, so click on the cards, not the space bar. These are the game engine's real numbers.")

# ======================================================================
# 3. WHAT CHANGED SINCE PD
# ======================================================================
s = new_slide("listened", SAND)
chapter(s, 1, "We listened")
title(s, "We listened: one voyage, told in pictures")
rubric(s, 1)
L = cover(s, SHOT("old_treasurewise.png"), 0.6, 1.75, 5.55, 3.12, r=0.04, sh=True)
fade_old = box(s, 0.6, 1.75, 5.55, 3.12, fill="FFFFFF", r=0.04, alpha=35)
R = cover(s, SHOT("s_01.png"), 7.15, 1.75, 5.55, 3.12, r=0.04, sh=True, border=HONEY)
bl = pill(s, 0.8, 1.95, 1.1, 0.36, "BEFORE", fill=MUTED, size=10)
nl = pill(s, 7.35, 1.95, 1.0, 0.36, "NOW", fill=TERRA, size=10)
ar = arrow(s, 6.3, 3.31, 7.0, 3.31, color=TERRA, w=3)
before = ["Three games in parallel", "Text cards to read", "Mood & personality profile"]
now = ["One Lantern Voyage, island by island", "Pictures, motion and Asta's voice", "Task evidence only: what was done"]
bs, ns = [], []
for i, t in enumerate(before):
    y = 5.12 + i * 0.52
    bs.append((box(s, 0.6, y, 0.3, 0.3, fill=LINE, shape=MSO_SHAPE.OVAL),
               text(s, 1.05, y - 0.04, 4.9, 0.4, t, size=14, color=MUTED)))
for i, t in enumerate(now):
    y = 5.12 + i * 0.52
    c, p = icon(s, "check", 7.15, y - 0.02, 0.34, fill=TEAL)
    ns.append((c, p, text(s, 7.62, y - 0.04, 5.1, 0.4, t, size=14, bold=True, color=INK)))
footer(s)
anim(s, [L, fade_old, bl], "fade", 0); anim(s, bs, "fade", 300, 150)
anim(s, [ar], "wipe", 900); anim(s, [R, nl], "zoom", 1200); anim(s, ns, "rise", 1600, 200)
notes(s, "Speaker: Sajjad (0:50). What we heard: too many games, too much text, and a profile that scored feelings. "
         "What we did: one game (Treasurewise) as one voyage; decisions shown with pictures, motion and Asta's voice; "
         "mood and personality scoring removed, we only record what the learner did. This is our change log in one picture.")

# ======================================================================
# 3. THE VOYAGE: that was one stop; here is the whole route
# ======================================================================
s = new_slide("voyage", DEEP)
bgv = cover(s, ART("lantern-cay.png"), 0, 0, SW, SH, focus=(0.5, 0.5))
veil = box(s, 0, 0, SW, SH, fill=DEEP, alpha=84)
ch = text(s, 0.6, 0.36, 7, 0.3, "OVERVIEW", size=11, bold=True, color=HONEY)
h = text(s, 0.6, 0.72, 11, 1.4, [[("Knovera", {})],
                                  [("A learning platform where children practise money and people decisions.", {"color": HONEY, "size": 22})]],
         size=34, color=WHITE, font=HEAD, line=1.05)
ISL = [("harbor.png", "game", "Story games", "Real decisions, visible results", True),
       ("supply-cove.png", "chat", "Asta, the AI guide", "Speaks, listens, never the answer", True),
       ("storm-rock.png", "route", "Adaptive next step", "Rules choose, with a reason", True),
       ("lenders-quay.png", "cal", "Weeks and nudges", "Rest built in, no guilt", True),
       ("whisper-reef.png", "home", "Family play", "Pass-and-play, pretend money", True),
       ("voyage-market.png", "parent", "Adult view", "Parents and teachers see summaries", True)]
D = 1.55
xs = [0.95 + i * 2.08 for i in range(6)]
ys = [2.55 if i % 2 == 0 else 3.85 for i in range(6)]
route = []
for i in range(5):
    route.append(arrow(s, xs[i] + D / 2, ys[i] + D / 2, xs[i + 1] + D / 2, ys[i + 1] + D / 2, color=HONEY, w=3, dash=True, head=False))
stops = []
for i, (pic, ic, name, idea, built) in enumerate(ISL):
    x, y = xs[i], ys[i]
    ring = box(s, x - 0.07, y - 0.07, D + 0.14, D + 0.14, fill=HONEY if built else "5E7C77", shape=MSO_SHAPE.OVAL)
    p_ = cover(s, ART(pic), x, y, D, D, r=0.5)
    parts = [ring, p_, box(s, x, y, D, D, fill=DEEP, shape=MSO_SHAPE.OVAL, alpha=38),
             img(s, A("icons", f"{ic}_w.png"), x + 0.45, y + 0.45, 0.65, 0.65)]
    if not built:
        parts.append(box(s, x, y, D, D, fill=DEEP, shape=MSO_SHAPE.OVAL, alpha=45))
    num = pill(s, x - 0.05, y - 0.05, 0.44, 0.44, str(i + 1), fill=TERRA if built else "5E7C77", size=12)
    lab = text(s, x + D / 2 - 1.15, y + D + 0.12, 2.3, 0.8,
               [[(name, {"bold": True, "size": 13.5, "font": HEAD})], [(idea, {"size": 11, "color": "CFE3DE"})]],
               color=WHITE, align=PP_ALIGN.CENTER)
    stops.append(tuple(parts) + (num, lab))
ship = img(s, A("icons", "ship_h.png"), xs[0] - 0.72, ys[0] + 0.48, 0.6, 0.6)
k1 = pill(s, 0.6, 6.45, 2.6, 0.4, "Web app today, works offline", fill=HONEY, color=INK, size=11)
k2 = pill(s, 3.35, 6.45, 2.3, 0.4, "Android next, then iPhone", fill="5E7C77", size=11)
k3 = text(s, 5.9, 6.45, 6.8, 0.4, "Pretend money only. Private by default. All six built; playtests with children next.",
          size=12, color="CFE3DE", italic=True, anchor=MSO_ANCHOR.MIDDLE)
footer(s, dark=True)
anim(s, [veil], "fade", 0, dur=500); anim(s, [ch, h], "rise", 200, 250)
seq = []
for i in range(6):
    seq.append(("stop", stops[i]))
    if i < 5:
        seq.append(("route", route[i]))
t0 = 900
for kind, obj in seq:
    if kind == "stop":
        anim(s, [obj], "zoom", t0, dur=400); t0 += 330
    else:
        anim(s, [obj], "wipe", t0, dur=300); t0 += 200
anim(s, [ship], "zoom", t0); anim(s, [k1, k2, k3], "fade", t0 + 300, 150)
notes(s, "Speaker: Sajjad (0:50). Knovera is a learning platform, shown as a route. Story games give real money and people decisions with results the learner can see. Asta, the AI guide, speaks and listens and explains without giving the answer. Rules pick the next step and always give a reason. Weeks, not days, with rest built in. Family play uses pretend money at home. Parents and teachers see summaries, never private words. Web app today, Android next. All six parts are built and browser-tested; playtests with children come next.")

# ======================================================================
# 5. ISLAND 1: a whole money story in five taps
# ======================================================================
s = new_slide("island1", SAND)
chapter(s, 3, "Island 1 · Market Harbor")
title(s, "A whole money story, told in pictures")
rubric(s, 4)
frames = [("05_rope_stall.png", "Earn", "Coil ropes: 2 shells each", (0.6, 1.6)),
          ("s_01.png", "Buy", "Three packs, one purse", (4.72, 1.6)),
          ("s_03.png", "Sell", "Hand each friend a sweet", (8.84, 1.6)),
          ("s_17.png", "Count", "Money in, money out", (2.66, 4.28)),
          ("14_market_end.png", "Look back", "Your story, in coins", (6.78, 4.28))]
fw, fh = 3.9, 2.19
fr = []
for i, (f, lab, cap_, (x, y)) in enumerate(frames):
    p = cover(s, SHOT(f), x, y, fw, fh, r=0.05, sh=True)
    band = box(s, x, y + fh - 0.55, fw, 0.55, fill=DEEP, alpha=78)
    n = pill(s, x + 0.12, y + fh - 0.47, 0.4, 0.4, str(i + 1), fill=HONEY, color=INK, size=12)
    t = text(s, x + 0.62, y + fh - 0.55, fw - 0.7, 0.55, [[(lab + "  ", {"bold": True, "size": 14}), (cap_, {"size": 11, "color": "D6E8E3"})]],
             color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    fr.append((p, band, n, t))
a1 = arrow(s, 4.55, 2.7, 4.68, 2.7, color=TERRA, w=3); a2 = arrow(s, 8.67, 2.7, 8.8, 2.7, color=TERRA, w=3)
side = text(s, 10.95, 4.45, 1.85, 2.0, [[("Between the days", {"bold": True, "color": TERRA})],
                                       "a gull offers “5 now, 10 tomorrow”", "then it rains"],
            size=12, color=INK, spacing=4)
footer(s)
anim(s, fr[:3], "rise", 0, 350); anim(s, [a1, a2], "wipe", 500, 350)
anim(s, fr[3:], "rise", 1500, 350); anim(s, [side], "fade", 2300)
notes(s, "Speaker: Nafeel (1:00). One encounter, start to finish. Earn by coiling ropes, buy one of three packs, hand each friend a sweet, "
         "count money in and money out, then see your whole story as coins. Between the days a gull asks for 5 shells now for 10 tomorrow, and then it rains. "
         "Almost no reading: the coins, the melting sweets and the gull flying off carry the meaning.")

# ======================================================================
# 6. TRANSFER: same choice, different day
# ======================================================================
s = new_slide("transfer", WHITE)
chapter(s, 3, "Transfer, our research angle")
title(s, "The pack that wins on a sunny day loses in the rain", w=12)
pic = cover(s, SHOT("s_15.png"), 0.6, 1.75, 5.2, 4.9, r=0.04, sh=True, focus=(1.0, 0.5))


def outcome(x, y, w, label, deal, delta, note, good):
    b = box(s, x, y, w, 0.86, fill=MINT if good else TERRAL, r=0.2)
    t = text(s, x + 0.2, y + 0.08, w - 1.7, 0.75, [[(label + "  ", {"bold": True, "size": 14}), (note, {"size": 11, "color": TEAL if good else TERRA, "bold": True})], [(deal, {"size": 11, "color": MUTED})]], color=INK)
    v = pill(s, x + w - 1.35, y + 0.2, 1.15, 0.46, delta, fill=TEAL if good else TERRA, size=15)
    return (b, t, v)


cols = []
for j, (sky, ic, n, rows) in enumerate([
        ("Sunny day", "star", "6 friends come", [("Jar", "6 sweets for 5", "+7", "all sold", True),
                                                ("Crate", "10 sweets for 7", "+5", "4 melt", True)]),
        ("Rainy day", "cloud", "2 friends come", [("Bag", "3 sweets for 3", "+1", "1 soaked", True),
                                                  ("Crate", "10 sweets for 7", "−3", "8 wasted", False)])]):
    x = 6.3 + j * 3.3
    hdr = icon(s, ic, x, 1.8, 0.56, fill=HONEY if j == 0 else RIVER)
    ht = text(s, x + 0.68, 1.78, 2.4, 0.6, [[(sky, {"bold": True, "size": 15})], [(n, {"size": 11, "color": MUTED})]], color=INK)
    items = [hdr[0], hdr[1], ht]
    for i, r_ in enumerate(rows):
        items.extend(outcome(x, 2.6 + i * 1.02, 3.1, *r_))
    cols.append(tuple(items))
gull = box(s, 6.3, 4.85, 6.4, 0.86, fill=PLUML, r=0.2)
gt = text(s, 6.5, 4.88, 4.7, 0.8, [[("The gull: “5 shells now, 10 tomorrow”", {"bold": True, "size": 14})],
                                   [("Give, and he flies off with them. He never comes back.", {"size": 11, "color": MUTED})]], color=INK)
gv = pill(s, 11.35, 5.05, 1.15, 0.46, "−5", fill=PLUM, size=15)
msg = text(s, 6.3, 5.95, 6.4, 0.7, "No answer is right every time. The learner has to read the situation, which is what real life asks.",
           size=13, color=TEAL, italic=True)
footer(s)
anim(s, [pic], "fade", 0); anim(s, cols, "rise", 400, 600); anim(s, [gull, gt, gv], "rise", 1700); anim(s, [msg], "fade", 2300)
notes(s, "Speaker: Nafeel (0:50). Transfer is our research angle. On a sunny day six friends come: the jar makes 7, the crate makes 5 but four sweets melt. "
         "On a rainy day two friends come: the bag makes 1, the same crate loses 3. The gull's offer is a classic too-good-to-be-true trap. "
         "These numbers are computed by the engine and checked by unit tests.")

# ======================================================================
# 7. ASTA: explains, never gives the answer, and listens
# ======================================================================
s = new_slide("asta", MIST)
chapter(s, 4, "The guide")
title(s, "Asta explains, never gives the answer, and listens")
rubric(s, 2)
ap = cover(s, SHOT("15_asta_explains.png"), 0.6, 1.75, 6.4, 3.6, r=0.04, sh=True)
ap2 = cover(s, SHOT("05b_idea_card.png"), 0.6, 5.45, 3.15, 1.45, r=0.06, focus=(0.5, 0.55))
ap3 = cover(s, SHOT("06_market_choice.png"), 3.85, 5.45, 3.15, 1.45, r=0.06, focus=(0.1, 0.95))
rungs = [("1", "A hint", "Points to what to look at, never the answer"),
         ("2", "A worked example, other numbers", "Same thinking, never today's sums"),
         ("3", "Read aloud, any time", "Every line, so reading is never a barrier")]
rs = []
for i, (n, h_, d) in enumerate(rungs):
    y = 1.8 + i * 0.92
    x = 7.5 + i * 0.25
    b = box(s, x, y, 5.25 - i * 0.25, 0.78, fill=WHITE, r=0.22, sh=True)
    nn = pill(s, x + 0.14, y + 0.17, 0.44, 0.44, n, fill=PLUM, size=12)
    t = text(s, x + 0.72, y + 0.07, 4.3 - i * 0.25, 0.7, [[(h_, {"bold": True, "size": 13})], [(d, {"size": 11, "color": MUTED})]], color=INK)
    rs.append((b, nn, t))
vb = box(s, 7.5, 4.72, 5.25, 2.15, fill=DEEP, r=0.08)
mic = icon(s, "chat", 7.72, 4.92, 0.62, fill=HONEY, col="w")
vt = text(s, 8.5, 4.9, 4.1, 0.7, [[("Talk to Asta", {"bold": True, "size": 15, "color": WHITE})],
                                 [("by voice or typing, about the scene on screen", {"size": 11, "color": "CFE3DE"})]])
safe = []
for i, (ic, t_) in enumerate([("shield", "Names, phones, schools removed on the device"),
                              ("lock", "Safety check on the question and the reply"),
                              ("server", "Key stays on our server; nothing is stored"),
                              ("sync", "No server or consent: scripted help")]):
    y = 5.72 + (i // 2) * 0.52
    x = 7.72 + (i % 2) * 2.55
    c, p_ = icon(s, ic, x, y, 0.36, fill=TEAL2)
    safe.append((c, p_, text(s, x + 0.44, y - 0.04, 2.1, 0.5, t_, size=9.5, color="E3F0ED")))
footer(s)
anim(s, [ap], "fade", 0); anim(s, [ap2, ap3], "zoom", 400, 200); anim(s, rs, "rise", 900, 300)
anim(s, [vb, mic[0], mic[1], vt], "fade", 2000); anim(s, safe, "fade", 2400, 150)
notes(s, "Speaker: Sajjad (0:55). Asta is the learner's companion. She speaks every line, explains with picture cards, "
         "and climbs a three-step hint ladder that never reveals today's answer. Learners can talk to her by voice. "
         "Personal details are stripped on the device, both sides pass a safety filter, the API key stays on our relay, chat is never stored, "
         "and without a server or consent she falls back to scripted help. The live model run still needs owner approval for API spend.")

# ======================================================================
# 8. EVIDENCE -> NEXT STEP
# ======================================================================
s = new_slide("evidence", WHITE)
chapter(s, 5, "What we learn from a tap")
title(s, "Each tap is evidence; each next step has a reason", w=10)
rubric(s, 2)
nodes = [("game", "A decision", "in any island", TERRA),
         ("list", "An evidence record", "kept in five kinds", RIVER),
         ("cogs", "Rules decide", "states per idea, revisits", TEAL),
         ("route", "Next step + reason", "shown and read aloud", HONEY)]
nd = []
for i, (ic, h_, d, c) in enumerate(nodes):
    x = 0.75 + i * 3.15
    b = box(s, x, 1.85, 2.75, 1.75, fill=MIST, r=0.1)
    ci = icon(s, ic, x + 0.98, 2.0, 0.8, fill=c)
    t = text(s, x + 0.1, 2.85, 2.55, 0.75, [[(h_, {"bold": True, "size": 14})], [(d, {"size": 11, "color": MUTED})]],
             color=INK, align=PP_ALIGN.CENTER)
    nd.append((b, ci[0], ci[1], t))
    if i < 3:
        nd.append(arrow(s, x + 2.8, 2.72, x + 3.1, 2.72, color=MUTED, w=2.5))
kinds = [("First try", TEAL), ("Retry", RIVER), ("Help used", PLUM), ("Repair", HONEY), ("New situation", TERRA)]
kk = []
for i, (k, c) in enumerate(kinds):
    kk.append(pill(s, 0.75 + i * 2.4, 3.95, 2.2, 0.46, k, fill=c, size=12))
kn = text(s, 0.75, 4.5, 12, 0.4, "Kept apart, never added into one score: one right answer is never called mastery.", size=12, color=MUTED, italic=True)
ex = box(s, 0.75, 5.1, 6.0, 1.45, fill=HONEYL, r=0.1)
ext = text(s, 1.0, 5.2, 5.6, 1.45, [[("Example suggestion", {"bold": True, "color": TERRA, "size": 11})],
                                    [("“Try Supply Cove next: you planned the stall's costs well on your own.”", {"font": HEAD, "size": 15})],
                                    [("Illustrative wording; real reasons come from the rules engine.", {"size": 10, "color": MUTED, "italic": True})]], color=INK, spacing=3)
ad = box(s, 7.0, 5.1, 5.73, 1.45, fill=DEEP, r=0.1)
adi = icon(s, "parent", 7.2, 5.32, 0.62, fill=TEAL2)
adt = text(s, 8.0, 5.22, 4.4, 1.4, [[("Adults see summaries only", {"bold": True, "size": 14, "color": WHITE})],
                                    [("Per idea: first tries, help, retries, new situations and the next step. Never chat text or private reflections. "
                                      "The learner model only advises adults.", {"size": 11, "color": "CFE3DE"})]])
footer(s)
anim(s, nd, "rise", 0, 220); anim(s, kk, "zoom", 1500, 120); anim(s, [kn], "fade", 2200)
anim(s, [ex, ext], "rise", 2500); anim(s, [ad, adi[0], adi[1], adt], "rise", 2800)
notes(s, "Speaker: Sajjad (0:50). Every decision becomes an evidence record in one shared format across games: first try, retry, help used, repair, new situation, kept apart. "
         "The adaptive rules in packages/adaptive choose the next step and always attach a one-sentence reason. "
         "Adults see summaries per objective; no chat text, no reflections. The learner model is a second opinion for adults only.")

# ======================================================================
# 9. REQUIREMENTS (Rubric 1)
# ======================================================================
s = new_slide("reqs", SAND)
chapter(s, 6, "Who asked for what")
title(s, "Requirements came from four people")
rubric(s, 1)
people = [("learner.png", "Learner", "“Help me, don't tell me the answer.”", "FR-SUP-1 · optional help", TERRA),
          ("parent.png", "Parent", "“Show progress, not my child's private words.”", "FR-ADU-2 · summaries", RIVER),
          ("teacher.png", "Teacher", "“Show first tries and help, kept apart.”", "FR-ADU-3 · evidence report", TEAL),
          ("family.png", "Family", "“Let us play together on one phone.”", "Family play · designed", PLUM)]
pp = []
for i, (av, who, q, fr_, c) in enumerate(people):
    x = 0.6 + i * 3.08
    card = box(s, x, 1.75, 2.88, 3.25, fill=WHITE, r=0.08, sh=True)
    ring = box(s, x + 0.84, 1.92, 1.2, 1.2, fill=c, shape=MSO_SHAPE.OVAL)
    face = img(s, AV(av), x + 0.89, 1.97, 1.1, 1.1)
    t = text(s, x + 0.2, 3.22, 2.48, 1.4, [[(who, {"bold": True, "size": 15, "font": HEAD})], [(q, {"size": 12.5, "italic": True})]],
             color=INK, align=PP_ALIGN.CENTER, spacing=4)
    ch_ = pill(s, x + 0.2, 4.42, 2.48, 0.38, fr_, fill=c, size=10)
    pp.append((card, ring, face, t, ch_))
stats = [("55", "functional requirements, each with priority, built or designed status, and its test"),
         ("3", "measurable quality groups: performance, safety, security"),
         ("1", "change log since PD: what we removed, and why")]
st = []
for i, (n, d) in enumerate(stats):
    x = 0.6 + i * 4.1
    nn = text(s, x, 5.35, 1.1, 0.8, n, size=34, color=TERRA, font=HEAD, bold=True)
    dd = text(s, x + 1.1, 5.45, 2.8, 0.9, d, size=12, color=INK)
    st.append((nn, dd))
footer(s)
anim(s, pp, "rise", 0, 250); anim(s, st, "fade", 1300, 250)
notes(s, "Speaker: Awais (0:50). We gathered requirements from four stakeholder groups and traced each need to IDs in the SRS. "
         "The SRS v1.0 lists 55 functional requirements, each with priority, Implemented or Designed status and the test that verifies it, plus performance, safety and security requirements. Update these counts if the Thursday SRS revision changes them.")

# ======================================================================
# 10. ARCHITECTURE (Rubric 2)
# ======================================================================
s = new_slide("arch", WHITE)
chapter(s, 7, "How it is built")
title(s, "Layered: the engine never touches the screen", size=26)
rubric(s, 2)
arch = img(s, os.path.join(ROOT, "fydp", "diagrams", "09_functional_architecture.png"), 0.95, 1.35, h=5.65)
footer(s)
anim(s, [arch], "fade", 0, dur=700)
notes(s, "Speaker: Awais (1:10). Standard layered component view. Actors on the left. Inside the web client: presentation in apps/mobile, "
         "the domain in packages/* as pure TypeScript with no browser APIs, a data-access layer with an injected storage port, and local storage plus a service worker for offline play. "
         "Our own server runs only the Asta relay; Supabase and the Claude API are external. The Python research tool exports model weights at build time. "
         "Dependencies only point downward, which is why the same engines can later run on Android.")

# ======================================================================
# 11. DESIGN DECISIONS
# ======================================================================
s = new_slide("decisions", MIST)
chapter(s, 7, "Why these choices")
title(s, "Four decisions, each against an alternative")
rubric(s, 2)
dec = [("mobile", "Expo + React Native Web", "instead of Unity", "One TypeScript codebase: web today, Android next, accessible by default.", TEAL),
       ("puzzle", "Pure engines in packages/*", "instead of logic in screens", "Tested without a browser; reused unchanged by the Android app.", RIVER),
       ("db", "Browser saves + Supabase", "instead of server-first", "Plays offline; child data stays on the device; accounts use row-level security.", HONEY),
       ("server", "A relay for the AI", "instead of a key in the app", "The API key never ships; redaction and safety run on both sides.", PLUM)]
dd = []
for i, (ic, h_, alt, why, c) in enumerate(dec):
    x = 0.6 + (i % 2) * 6.15
    y = 2.0 + (i // 2) * 2.25
    b = box(s, x, y, 5.95, 1.95, fill=WHITE, r=0.08, sh=True)
    ci = icon(s, ic, x + 0.3, y + 0.5, 0.95, fill=c)
    t = text(s, x + 1.5, y + 0.3, 4.25, 1.9, [[(h_, {"bold": True, "size": 17, "font": HEAD})], [(alt, {"size": 12, "color": c, "bold": True})],
                                              [(why, {"size": 13})]], color=INK, spacing=5)
    dd.append((b, ci[0], ci[1], t))
footer(s)
anim(s, dd, "rise", 0, 300)
notes(s, "Speaker: Awais (0:45). Each choice was made against an alternative. Expo and React Native Web give one codebase for web now and Android next. "
         "Engines are pure TypeScript so they are testable and portable. Saves stay in the browser so the game works offline and child data stays local; "
         "parent accounts use Supabase with row-level security. The AI goes through our relay so the key never ships in the app.")

# ======================================================================
# 12. TESTING (Rubric 3)
# ======================================================================
s = new_slide("testing", WHITE)
chapter(s, 8, "Proof it works")
title(s, "We test it the way a child plays it")
rubric(s, 3)
levels = [("System · Playwright", "28 specs, desktop + 390 px phone, keyboard only", TEAL, 6.2),
          ("Accessibility · axe-core", "WCAG 2.1 A/AA on 14 pages, both widths", PLUM, 5.6),
          ("Integration · live Supabase", "check:rls: one family cannot read another", HONEY, 5.0),
          ("Parity · Python = TypeScript", "442 learner-model rows match to 1e-9", TERRA, 4.4),
          ("Unit · Vitest", "486 tests in 35 files · 484 pass", RIVER, 3.8),
          ("Static · TypeScript strict", "type-checks every app and package", DEEP, 3.2)]
lv = []
for i, (h_, d, c, w) in enumerate(levels):
    y = 1.75 + i * 0.83
    x = 0.6 + (6.2 - w) / 2
    b = box(s, x, y, w, 0.72, fill=c, r=0.25)
    t = text(s, 0, 0, 0, 0, [[(h_, {"bold": True, "size": 12.5})], [(d, {"size": 10, "color": "EAF3F1"})]], color=WHITE,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=b)
    lv.append(b)
bugs = [("coins", "A double tap never pays twice", "Tapping a rope twice, or reloading mid-story, leaves the purse exact.", TEAL),
        ("db", "A broken save is kept, not wiped", "Unreadable saves show “kept safe on this device” and offer recovery.", RIVER),
        ("keyboard", "The whole story works by keyboard", "Every scene, from ropes to the kite, without a mouse.", PLUM)]
bb = []
bt = text(s, 7.3, 1.72, 5.4, 0.4, "Real checks from the Sweet Stall suite", size=13, bold=True, color=TERRA)
for i, (ic, h_, d, c) in enumerate(bugs):
    y = 2.2 + i * 1.22
    b = box(s, 7.3, y, 5.45, 1.08, fill=MIST, r=0.15)
    ci = icon(s, ic, 7.48, y + 0.22, 0.64, fill=c)
    t = text(s, 8.3, y + 0.1, 4.3, 0.95, [[(h_, {"bold": True, "size": 13.5})], [(d, {"size": 11, "color": MUTED})]], color=INK)
    bb.append((b, ci[0], ci[1], t))
hon = box(s, 7.3, 5.95, 5.45, 0.78, fill=HONEYL, r=0.15)
ht = text(s, 7.5, 5.98, 5.1, 0.72, "Honest status, 17 Dec: 2 unit checks fail on this week's new wording (line length and one hint). Fixed at the cause, never by weakening a test.",
          size=10.5, color=INK, anchor=MSO_ANCHOR.MIDDLE)
footer(s)
anim(s, lv[::-1], "rise", 0, 200); anim(s, [bt], "fade", 1200); anim(s, bb, "rise", 1400, 250); anim(s, [hon, ht], "fade", 2300)
notes(s, "Speaker: Nafeel (1:00). Six test levels. Strict TypeScript; 486 Vitest unit tests across 35 files, 484 passing today; "
         "a parity test proving the TypeScript learner model matches Python on 442 rows; live Supabase checks for row-level security; "
         "axe-core accessibility on 14 pages at two widths; and Playwright journeys at desktop and phone width, keyboard only. "
         "Two unit checks broke on this week's new wording; say they are being fixed at the cause. Re-check these numbers just before presenting.")

# ======================================================================
# 13. MVS DEMO (Rubric 4)
# ======================================================================
s = new_slide("demo", DEEP)
chapter(s, 9, "Live demo", dark=True)
title(s, "Island 1, from Asta's welcome to the sea arch", dark=True)
rubric(s, 4, dark=True)
path = [("01_intro.png", "Asta's welcome"), ("04_harbor.png", "Walk to Nia"), ("06_market_choice.png", "Decide"), ("15_asta_explains.png", "Asta explains, gate opens")]
pw_, ph_ = 2.85, 1.6
dm = []
for i, (f, lab) in enumerate(path):
    x = 0.6 + i * (pw_ + 0.23)
    y = 1.9 + (0.45 if i % 2 else 0)
    p = cover(s, SHOT(f), x, y, pw_, ph_, r=0.06, sh=True, border=HONEY if i == 2 else None)
    n = pill(s, x + 0.1, y + 0.1, 0.4, 0.4, str(i + 1), fill=HONEY, color=INK, size=12)
    t = text(s, x, y + ph_ + 0.08, pw_, 0.4, lab, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    dm.append((p, n, t))
checks = ["Pretend shells only", "Reload: purse unchanged", "Keyboard only", "Phone width (390 px)"]
ck = []
for i, c_ in enumerate(checks):
    x = 0.6 + i * 3.08
    ck.append(pill(s, x, 4.95, 2.88, 0.5, c_, fill=TEAL2, size=12))
cue = text(s, 0.6, 5.75, 12.1, 0.8, [[("Now, live in the browser.  ", {"bold": True, "color": HONEY}),
                                     ("Backup: a recorded run and a built copy that works offline.", {"color": "CFE3DE"})]], size=16)
footer(s, dark=True)
anim(s, dm, "rise", 0, 300); anim(s, ck, "zoom", 1400, 150); anim(s, [cue], "fade", 2100)
notes(s, "Speaker: Nafeel drives, Sajjad narrates (4:00). Open /?game=treasurewise. Asta's welcome, walk to Nia, earn, buy, sell, the gull, the rain, your story, "
         "Asta explains, the sea arch opens. Show a reload keeps the purse, switch to keyboard only, then phone width. If the network fails, use the offline build or the recording.")

# ======================================================================
# 14. FEASIBILITY: the learner model
# ======================================================================
s = new_slide("feasibility", WHITE)
chapter(s, 9, "Technical feasibility")
title(s, "The learner model works, and we report its limit")
rubric(s, 4)
ch_img = img(s, os.path.join(ROOT, "research", "learner-model", "figures", "01_log_loss.png"), 0.6, 1.7, w=7.2, sh=True)
pts = [("chart", "3.7% better", "than the best single signal (95% CI 2.2 to 5.3%), on simulated learners", TEAL),
       ("flask", "Short of our 10% target", "and it shrinks when we drop one assumption, so we say so", TERRA),
       ("cogs", "So rules decide", "the model only advises adults, until real pilot data says otherwise", RIVER),
       ("shield", "Real data waits", "for ethics approval, consent and assent", PLUM)]
pq = []
for i, (ic, h_, d, c) in enumerate(pts):
    y = 1.8 + i * 1.18
    ci = icon(s, ic, 8.2, y, 0.66, fill=c)
    t = text(s, 9.0, y - 0.05, 3.75, 1.1, [[(h_, {"bold": True, "size": 15})], [(d, {"size": 11.5, "color": MUTED})]], color=INK)
    pq.append((ci[0], ci[1], t))
footer(s)
anim(s, [ch_img], "fade", 0); anim(s, pq, "rise", 600, 300)
notes(s, "Speaker: Sajjad (0:50). The riskiest AI part is built and measured. On simulated learners the combined model beats both baselines by 3.7% in log loss, "
         "but misses our 10% target, and the gain shrinks when help use carries no information. We fixed the simulation before seeing results and did not tune it. "
         "That is why the rules decide and the model only advises adults. Real data needs ethics approval.")

# ======================================================================
# 15. PROGRESS + TEAM (Rubric 5)
# ======================================================================
s = new_slide("progress", SAND)
chapter(s, 10, "The voyage so far")
title(s, "Where we are, and who built what")
rubric(s, 5)
road = arrow(s, 0.8, 2.75, 12.5, 2.75, color=LINE, w=6, head=False)
miles = [("Oct", "PD and corrections", True), ("Nov", "Engines, games, saves", True), ("14 Dec", "Product direction", True),
         ("16 Dec", "One voyage, pictures first", True), ("18 Dec", "Mid defence", True), ("End Dec", "Web launch", False),
         ("Jan–Mar", "Islands 4–6, Urdu, playtests", False), ("May", "Pilot results, final", False)]
mm = []
for i, (d, lab, done) in enumerate(miles):
    x = 0.8 + i * 1.65
    dot = box(s, x - 0.17, 2.58, 0.34, 0.34, fill=TEAL if done else WHITE, line=TEAL, lw=2.5, shape=MSO_SHAPE.OVAL)
    dt = text(s, x - 0.8, 1.95, 1.6, 0.4, d, size=12, bold=True, color=TERRA if i == 4 else INK, align=PP_ALIGN.CENTER)
    lt = text(s, x - 0.8, 3.0, 1.6, 0.8, lab, size=10.5, color=MUTED if not done else INK, align=PP_ALIGN.CENTER)
    mm.append((dot, dt, lt))
here = pill(s, 7.2, 1.6, 1.4, 0.32, "we are here", fill=TERRA, size=9.5)
team = [("SR", "Sajjad Ur Rehman", "AI, data & game", "Treasurewise voyage and engines, evidence and adaptive rules, learner model, Asta chat and relay", TEAL),
        ("MA", "Muhammad Awais Abdullah", "Backend & accounts", "Supabase schema and row-level security, consent, edge functions, parent sign-up", RIVER),
        ("NM", "Nafeel Mannan", "Testing & accessibility", "Browser test suite and demo, accessibility audit, usability testing", PLUM)]
tm = []
for i, (ini, name, role, did, c) in enumerate(team):
    x = 0.6 + i * 4.1
    b = box(s, x, 4.25, 3.9, 2.3, fill=WHITE, r=0.08, sh=True)
    av_ = box(s, x + 0.25, 4.45, 0.85, 0.85, fill=c, shape=MSO_SHAPE.OVAL)
    text(s, 0, 0, 0, 0, ini, size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=av_)
    t = text(s, x + 1.25, 4.47, 2.55, 0.9, [[(name, {"bold": True, "size": 13.5})], [(role, {"size": 11, "color": c, "bold": True})]], color=INK)
    d_ = text(s, x + 0.25, 5.45, 3.45, 1.05, did, size=11.5, color=INK, line=1.1)
    tm.append((b, av_, t, d_))
footer(s)
anim(s, [road], "wipe", 0, dur=900); anim(s, mm, "zoom", 300, 150); anim(s, [here], "zoom", 1600); anim(s, tm, "rise", 1900, 250)
notes(s, "Speaker: each member (0:30 each). CHECK: show evidence for Nafeel's part (test-run logs, task board) since he has few commits under his own identity. Timeline from PD in October to the final in May; the 16 December supervisor review moved us to one voyage, pictures first. "
         "Each member states their own module in one sentence and points to their commits.")

# ======================================================================
# 16. DOCUMENTATION (Rubric 6)
# ======================================================================
s = new_slide("docs", MIST)
chapter(s, 11, "Written down")
title(s, "Everything is documented, in one vocabulary")
rubric(s, 6)
docs = [("SRS.png", "SRS"), ("SDS.png", "SDS"), ("Test_Report.png", "Test plan & report")]
dc = []
for i, (f, lab) in enumerate(docs):
    x = 0.8 + i * 1.95
    y = 1.85 + i * 0.25
    p = img(s, A("docs", f), x, y, h=4.1, sh=True, border=LINE)
    dc.append(p)
labs = text(s, 0.8, 6.35, 6.0, 0.4, "SRS · SDS · Test plan and report (21, 14 and 8 pages)", size=12, color=MUTED, italic=True)
more = [("map", "Project guide", "routes, saves, what's built, known gaps"),
        ("game", "Game guide", "every island, rule and save"),
        ("book", "Curriculum", "16 missions, 32 objectives"),
        ("star", "Art provenance", "author and AI assistance per asset"),
        ("git", "Version history", "every change in git, with reasons")]
mo = []
for i, (ic, h_, d) in enumerate(more):
    y = 1.85 + i * 0.9
    ci = icon(s, ic, 7.55, y, 0.62, fill=DEEP)
    t = text(s, 8.35, y - 0.02, 4.4, 0.75, [[(h_, {"bold": True, "size": 14})], [(d, {"size": 11.5, "color": MUTED})]], color=INK)
    mo.append((ci[0], ci[1], t))
footer(s)
anim(s, dc, "rise", 0, 250); anim(s, [labs], "fade", 800); anim(s, mo, "rise", 900, 180)
notes(s, "Speaker: Awais (0:30). SRS, SDS and the test report follow the department templates and share one vocabulary with the code. "
         "Living guides in the repository record routes, saves, what is built and what is not, curriculum, art provenance and version history.")

# ======================================================================
# FORMAL STYLE (owner, 17 Dec): white page, thin rules, diagram first.
# ======================================================================
from pptx.util import Emu
import math
DIAG = lambda n: A("diagrams", n + ".png")


def formal(key, section, title_text, crit=None):
    s = new_slide(key, WHITE)
    text(s, 0.6, 0.34, 8, 0.3, section.upper(), size=10.5, bold=True, color=TEAL)
    text(s, 0.6, 0.6, 10.4, 0.7, title_text, size=26, color=INK, font=HEAD)
    if crit:
        name, ga, col = RUBRIC[crit]
        text(s, 9.0, 0.36, 3.73, 0.3, f"Rubric {crit} · {name} ({ga})", size=10, color=MUTED, align=PP_ALIGN.RIGHT)
    rule = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0.6), Inches(1.38), Inches(12.73), Inches(1.38))
    rule.line.color.rgb = rgb(TEAL); rule.line.width = Pt(1.25)
    fr = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0.6), Inches(7.0), Inches(12.73), Inches(7.0))
    fr.line.color.rgb = rgb(LINE); fr.line.width = Pt(0.75)
    text(s, 0.6, 7.06, 8, 0.28, "Knovera  ·  FYDP Mid Defence  ·  NUST SEECS  ·  18 December 2026", size=9, color=MUTED)
    NUMBOX[s.slide_id] = text(s, 11.9, 7.06, 0.83, 0.28, str(NUM[0]), size=9, color=MUTED, align=PP_ALIGN.RIGHT)
    return s


def fit(s, path, x, y, w, h, border=True):
    """Picture scaled to fit inside the box, centred; thin frame."""
    iw, ih = Image.open(path).size
    sc = min(w / iw, h / ih)
    pw, ph = iw * sc, ih * sc
    px, py = x + (w - pw) / 2, y + (h - ph) / 2
    pic = s.shapes.add_picture(path, Inches(px), Inches(py), Inches(pw), Inches(ph))
    if border:
        pic.line.color.rgb = rgb(LINE); pic.line.width = Pt(0.75)
    return pic


def points(s, x, y, w, items, head=None, gap=0.2, size=12):
    out = []
    if head:
        out.append(text(s, x, y, w, 0.35, head, size=11, bold=True, color=TERRA)); y += 0.42
    for i, it in enumerate(items):
        h_, d = it if isinstance(it, tuple) else (it, None)
        n = box(s, x, y + 0.04, 0.3, 0.3, fill=TEAL)
        text(s, 0, 0, 0, 0, str(i + 1), size=10, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=n)
        runs = [[(h_, {"bold": True})]] + ([[(d, {"color": MUTED, "size": size - 1})]] if d else [])
        tb = text(s, x + 0.45, y, w - 0.45, 1.0, runs, size=size, color=INK)
        tw = w - 0.45
        lines = math.ceil(len(h_) / (tw * 10.5)) + (math.ceil(len(d) / (tw * 12.5)) if d else 0)
        out.append((n, tb)); y += 0.205 * lines * (size / 12) + 0.12 + gap
    return out


def caption(s, t, y=6.62):
    return text(s, 0.6, y, 12.1, 0.3, t, size=10, color=MUTED, italic=True)


def table(s, x, y, w, rows, widths, size=11, head_fill=DEEP, row_h=0.5):
    nr, nc = len(rows), len(rows[0])
    gt = s.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(row_h * nr))
    tb = gt.table
    for j, cw in enumerate(widths):
        tb.columns[j].width = Inches(cw)
    for i, r in enumerate(rows):
        tb.rows[i].height = Inches(row_h)
        for j, v in enumerate(r):
            c = tb.cell(i, j); c.text = ""
            c.margin_left = c.margin_right = Inches(0.08); c.margin_top = c.margin_bottom = Inches(0.04)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = c.text_frame.paragraphs[0]; r_ = p.add_run(); r_.text = v
            f = r_.font; f.size = Pt(size if i else size - 0.5); f.name = BODY
            f.bold = (i == 0) or (j == 0); f.color.rgb = rgb(WHITE if i == 0 else INK)
            c.fill.solid(); c.fill.fore_color.rgb = rgb(head_fill if i == 0 else (MIST if i % 2 else WHITE))
    # plain style: no banding from the default table style
    tblPr = gt._element.graphic.graphicData.tbl.tblPr
    tblPr.set("bandRow", "0"); tblPr.set("firstRow", "0")
    return gt


# ---------------------------------------------------------------------- A1 drivers
s = formal("arch_drivers", "Architecture · 1 of 10", "Architectural drivers: what shaped every design decision", 2)
rows = [["Quality driver", "Why it matters for Knovera", "Architectural tactic", "Shown in"],
        ["Child privacy", "Learners are minors; nothing should leave the device by default", "Device-first saves · redaction before any request · RLS in the cloud", "Context, Asta sequence, ER"],
        ["Offline, low cost", "Many learners lack steady internet or a new phone", "Static PWA + service worker; play needs no server", "Containers, Deployment"],
        ["Portability", "Web now, Android next, iPhone later", "Domain in pure TypeScript; storage injected via a port", "Layered view"],
        ["Correct pretend money", "Shells must always add up", "Whole units · repeat actions ignored · versioned saves", "Decision sequence, Save states"],
        ["Safe AI help", "Open chat with children", "Server-held key · two-sided safety filter · answer guard · scripted fallback", "Asta sequence"],
        ["Testability", "Evidence and money rules must be trustworthy", "Engines run in Vitest under Node, with no DOM", "Layered view"]]
table(s, 0.6, 1.65, 12.13, rows, [2.0, 3.6, 4.33, 2.2], size=11, row_h=0.66)
caption(s, "Views follow the C4 model (context, container, component) plus UML sequence, deployment, ER and state diagrams; all drawn in Mermaid from the repository.")
notes(s, "Speaker: Awais (0:50). Architecture starts from quality drivers, not features. Six drivers; each maps to a tactic and to the view where you can see it. "
         "The rest of the section walks the views from the outside in.")

# ---------------------------------------------------------------------- A2 context
s = formal("arch_context", "Architecture · 2 of 10 · C4 level 1", "System context: who uses Knovera and what it depends on", 2)
fit(s, DIAG("01_system_context"), 0.6, 1.65, 8.6, 4.85)
points(s, 9.55, 1.7, 3.2, [("One system, three roles", "Learner, parent or teacher, family"),
                            ("Two external systems", "Supabase for accounts; Claude for open questions"),
                            ("Play needs neither", "Games run fully in the browser; externals are optional")], head="Reading the view")
caption(s, "Notation: C4 model, level 1. Persons in dark teal, our system in teal, external systems in grey.")
notes(s, "Speaker: Awais (0:40). The boundary: three kinds of people use one system. Only two external dependencies, and the games work without either.")

# ---------------------------------------------------------------------- A3 containers
s = formal("arch_containers", "Architecture · 3 of 10 · C4 level 2", "Containers: one web client, one small server", 2)
fit(s, DIAG("02_containers"), 0.6, 1.6, 8.9, 4.95)
points(s, 9.8, 1.7, 2.95, [("Four containers", "Web client, service worker, browser storage, Asta relay"),
                            ("Only one server", "The relay exists to keep the API key off the device"),
                            ("Honest status", "Relay partly implemented (dashed): tested with a stub, not yet run on the live model"),
                            ("Cloud saves", "Schema ready; sync not wired yet")], head="Reading the view", size=11.5)
caption(s, "Notation: C4 model, level 2. Dashed border = partly implemented. Labels give purpose and [technology / protocol].")
notes(s, "Speaker: Awais (0:50). Inside the boundary: the web client with its engines, the service worker for offline play, browser storage, and the relay. "
         "Supabase handles accounts. Be explicit about status: relay partly implemented; cloud save sync designed, not wired.")

# ---------------------------------------------------------------------- A4 layers
s = formal("arch_layers", "System architecture", "Layered architecture: the engine never touches the screen", 2)
fit(s, DIAG("03_layered_components"), 0.6, 1.52, 12.13, 4.3)
RULES = [("Strict layers", "each depends only on the layer below"),
         ("Pure domain", "no window, document or localStorage: same engines on Android"),
         ("Ports and adapters", "engines get a KeyStore; adapter validates and migrates"),
         ("One writer per save", "journey and adult views only read"),
         ("Proven by tests", "engines run in Vitest under Node, no DOM")]
for i, (h_, d) in enumerate(RULES):
    x = 0.6 + i * 2.45
    b_ = box(s, x, 5.95, 2.33, 0.92, fill=MIST, line=LINE)
    text(s, 0, 0, 0, 0, [[(h_, {"bold": True, "color": TEAL})], [(d, {"color": INK, "size": 10})]], size=11.5,
         anchor=MSO_ANCHOR.MIDDLE, shape=b_, margin=0.1)
notes(s, "Speaker: Sajjad (1:15). The central slide. Four layers. The UI asks the domain for a transition and renders the result; scoring and save rules live only in packages. "
         "The domain reads and writes through an injected KeyStore port; the browser adapter implements it. This is why the engines are testable without a browser and portable to Android.")

# ---------------------------------------------------------------------- A5 decision sequence
s = formal("arch_seq_decision", "Architecture · 5 of 10 · Dynamic view", "One decision, end to end", 2)
fit(s, DIAG("04_seq_decision"), 0.6, 1.55, 12.13, 4.6)
for i, (h_, d) in enumerate([("Idempotent", "a repeated tap or reload changes nothing"),
                             ("Pure engine", "returns a new save; the screen writes it"),
                             ("Evidence kept apart", "first try, retry, help, repair, transfer")]):
    x = 0.6 + i * 4.1
    b = box(s, x, 6.22, 3.95, 0.48, fill=MIST, line=LINE)
    text(s, 0, 0, 0, 0, [[(h_ + ": ", {"bold": True}), (d, {"color": MUTED})]], size=11, color=INK, anchor=MSO_ANCHOR.MIDDLE, shape=b)
notes(s, "Speaker: Sajjad (0:50). Walk the numbers: tap, applyToSave, the alt frame shows a repeat charges nothing, the screen writes the versioned save, "
         "the consequence and Asta's explanation, then evidence and the rule-based next step with its reason.")

# ---------------------------------------------------------------------- A6 Asta sequence
s = formal("arch_seq_asta", "Architecture · 6 of 10 · Dynamic view", "Asking Asta: privacy and safety on both sides", 2)
fit(s, DIAG("05_seq_asta"), 0.6, 1.5, 7.0, 5.3)
points(s, 7.95, 1.65, 4.8, [("Redact on the device first", "Names, phone numbers, addresses and schools are removed before anything is sent"),
                             ("Check twice", "The question and the reply pass a safety filter on the device and on the server"),
                             ("Never the answer", "The server never receives the answer key; the device checks the reply against it"),
                             ("Nothing stored", "No chat text is logged or kept; adults see only that chat was used"),
                             ("Always some help", "No consent or no server: scripted hints and worked examples")], head="Safeguards", size=12)
notes(s, "Speaker: Sajjad (0:50). Four alternative paths: harm goes to a fixed trusted-adult message, unsafe or off-topic to a kind redirect, no consent to scripted help, "
         "and only then the relay. Defence in depth: redaction and classification on both sides. The safeguarding wording still needs ethics approval before launch.")

# ---------------------------------------------------------------------- A7 deployment
s = formal("arch_deploy", "Architecture · 7 of 10 · Physical view", "Deployment: where each part runs", 2)
fit(s, DIAG("06_deployment"), 0.6, 1.55, 12.13, 4.3)
for i, (h_, d) in enumerate([("Today", "dev server + relay on a laptop; Supabase project live"),
                             ("Launch, end of December", "static host for the PWA, small Node host for the relay"),
                             ("Keys", "API key only in the relay's environment; RLS on every table")]):
    x = 0.6 + i * 4.1
    b = box(s, x, 6.05, 3.95, 0.62, fill=MIST, line=LINE)
    text(s, 0, 0, 0, 0, [[(h_, {"bold": True})], [(d, {"color": MUTED, "size": 10.5})]], size=11.5, color=INK, anchor=MSO_ANCHOR.MIDDLE, shape=b, margin=0.1)
notes(s, "Speaker: Awais (0:40). The browser runs the bundle, the cache and the saves. Supabase is managed. The relay is the only node we operate. Dashed nodes are planned for the end-of-December launch.")

# ---------------------------------------------------------------------- A8 data
s = formal("arch_data", "Architecture · 8 of 10 · Data view", "Accounts data model in Supabase Postgres", 2)
fit(s, DIAG("07_er_accounts"), 0.6, 1.55, 8.4, 5.0)
points(s, 9.35, 1.65, 3.4, [("Row-level security", "A parent sees only their own family; checked live by npm run check:rls"),
                             ("Reflections are private", "No parent policy exists on learner_reflection (rule 5)"),
                             ("Support band, not age", "Foundation, Developing or Advanced"),
                             ("Save sync later", "learner_save schema is ready; the client does not sync yet")], head="Reading the view", size=11.5)
caption(s, "Source: supabase/migrations/20261213000001_accounts_schema.sql and 20261213000002_accounts_rls.sql. Crow's-foot notation.")
notes(s, "Speaker: Awais (0:50). Eight tables. Parent owns a family; children belong to a family with recorded consent. RLS enforces that a parent only sees their family, "
         "and there is deliberately no parent policy on reflections. learner_save is ready for cloud backup, which is launch work.")

# ---------------------------------------------------------------------- A9 save states
s = formal("arch_states", "Architecture · 9 of 10 · Behaviour view", "A save is never silently reset", 2)
fit(s, DIAG("08_state_save"), 0.6, 1.7, 12.13, 2.5)
rows = [["Situation", "What the system does", "Verified by"],
        ["Old save version", "Migrates to the new version, keeps every value", "Vitest: old-version case per engine"],
        ["Corrupted or unknown save", "Kept under a backup key; shows “progress unavailable”", "Vitest + Playwright: unreadable save kept"],
        ["Double tap or reload", "Nothing is charged or paid twice", "Vitest + Playwright: double click and reload"],
        ["“Play from the start”", "Opens a new slot; the old one stays", "Vitest: play again keeps earlier runs"]]
table(s, 0.6, 4.45, 12.13, rows, [3.0, 5.3, 3.83], size=11, row_h=0.46)
notes(s, "Speaker: Nafeel (0:40). The save life cycle as a state machine. Children's progress is never wiped: old versions migrate, unreadable saves are kept aside, repeats are ignored. Each row has a test.")

# ---------------------------------------------------------------------- A10 decisions
s = formal("arch_decisions", "Architecture · 10 of 10 · Decision record", "Key design decisions and the alternatives we rejected", 2)
rows = [["Decision", "Rejected alternative", "Consequence"],
        ["Expo + React Native Web", "Unity, or native apps first", "One TypeScript codebase: web now, Android next"],
        ["Ports and adapters for storage", "Engines read localStorage directly", "Testable without a browser; portable"],
        ["Device-first saves, cloud optional", "Server-first database", "Works offline and private by default; sync is later work"],
        ["One writer per save key", "Shared writes across games", "No cross-game corruption; journey and adults only read"],
        ["Relay for the AI", "API key inside the app", "Key never ships; safety checks on both sides"],
        ["Rules decide, model advises", "Model-driven adaptation", "Every next step has a reason; the model waits for real data"]]
table(s, 0.6, 1.65, 12.13, rows, [3.4, 3.6, 5.13], size=11.5, row_h=0.62)
caption(s, "To be added to the SDS decisions log (section 10) in this week's update. Each decision is enforced by code structure or by tests.")
notes(s, "Speaker: Awais (0:45). Six decisions, each against a real alternative, with its consequence, good and bad: device-first means sync is extra work.")

# ======================================================================
# FORMAL DECK BODY (rubric order)
# ======================================================================
def card(s, x, y, w, h, head, body, accent=TEAL, size=11.5):
    b = box(s, x, y, w, h, fill=WHITE, line=LINE)
    bar = box(s, x, y, 0.07, h, fill=accent)
    text(s, x + 0.22, y + 0.12, w - 0.35, h - 0.2, [[(head, {"bold": True, "size": size + 1.5})], [(body, {"color": MUTED, "size": size})]],
         color=INK, spacing=3)
    return b

# ---------------------------------------------------------------------- problem & objectives
s = formal("f_problem", "Problem and objectives", "Knowing money words is not the same as choosing well")
text(s, 0.6, 1.62, 5.7, 0.35, "PROBLEM", size=11, bold=True, color=TERRA)
probs = [("Choices come early", "Children spend, save, share and get tempted by offers long before money is taught."),
         ("Lessons stop at definitions", "Most apps quiz terms; a right answer in one fixed case does not show a good choice in a new one."),
         ("People are left out", "Listening, asking for help, honesty and repair sit inside real money choices, not in a separate module.")]
for i, (h_, d) in enumerate(probs):
    card(s, 0.6, 2.05 + i * 1.45, 5.75, 1.3, h_, d, accent=TERRA)
text(s, 6.85, 1.62, 5.9, 0.35, "OBJECTIVES", size=11, bold=True, color=TEAL)
objs = [("O1", "Practise money and people decisions inside short stories with a visible consequence"),
        ("O2", "Build transfer: vary amounts, weather and characters so the best choice changes"),
        ("O3", "Explain without giving the answer: Asta, read aloud, voice, worked examples"),
        ("O4", "Record task evidence and suggest the next step with a one-sentence reason"),
        ("O5", "Stay accessible, offline-capable and private; pretend money only")]
for i, (k, d) in enumerate(objs):
    y = 2.05 + i * 0.86
    t = box(s, 6.85, y, 0.62, 0.62, fill=TEAL)
    text(s, 0, 0, 0, 0, k, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=t)
    text(s, 7.62, y, 5.1, 0.7, d, size=12.5, color=INK, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "Speaker: Sajjad (0:45). Tie back to slide 2: the panel just saw that the best pack changed with the weather. "
         "Problem: early choices, definition-only teaching, people left out. Five objectives from our PD proposal; every later slide maps to them.")

# ---------------------------------------------------------------------- solution
s = formal("f_solution", "Proposed solution", "One voyage, six islands, one money idea each")
ISL = [("harbor.png", "1  Market Harbor", "Money in is not profit", True),
       ("supply-cove.png", "2  Supply Cove", "Needs first", True),
       ("storm-rock.png", "3  Storm Rock", "Save for surprises", True),
       ("lenders-quay.png", "4  Lender's Quay", "Borrowing costs more", False),
       ("whisper-reef.png", "5  Whisper Reef", "Check before you trust", False),
       (None, "6  Orchard Isle", "Spread the risk", False)]
for i, (pic, name, idea, built) in enumerate(ISL):
    x = 0.6 + i * 2.04
    if pic:
        cover(s, ART(pic), x, 1.65, 1.9, 1.5, border=LINE)
    else:
        ph = box(s, x, 1.65, 1.9, 1.5, fill=MIST, line=LINE)
        text(s, 0, 0, 0, 0, "painting to come", size=10, italic=True, color=MUTED, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=ph)
    text(s, x, 3.22, 1.9, 0.6, [[(name, {"bold": True, "size": 12})], [(idea, {"size": 10.5, "color": MUTED})]], color=INK)
    pill(s, x, 3.88, 1.9, 0.3, "Playable" if built else "Being built", fill=TEAL if built else "D9E2E0",
         color=WHITE if built else MUTED, size=9.5)
text(s, 0.6, 4.5, 12, 0.35, "EVERY ACTIVITY FOLLOWS ONE LOOP", size=11, bold=True, color=TEAL)
loop = ["Story", "A real decision", "Visible consequence", "Asta explains", "Optional reflection", "Next step"]
for i, st in enumerate(loop):
    x = 0.6 + i * 2.04
    b = box(s, x, 4.92, 1.86, 0.62, fill=MINT if i != 3 else HONEYL, line=LINE)
    text(s, 0, 0, 0, 0, st, size=12, bold=True, color=INK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=b)
    if i < 5:
        arrow(s, x + 1.88, 5.23, x + 2.02, 5.23, color=MUTED, w=1.5)
text(s, 0.6, 5.85, 12.1, 0.9, [[("Users: ", {"bold": True}), ("learners play; parents and teachers see evidence summaries; families play together. ", {}),
                               ("Platform: ", {"bold": True}), ("web first (installable, works offline), Android next. Money is always pretend: shells.", {})]],
     size=12, color=INK)
notes(s, "Speaker: Sajjad (0:45). The product is one voyage. Islands 1 to 3 playable today, 4 and 5 painted and being built, 6 designed. "
         "Every activity uses the same loop, which is also how evidence is collected.")

# ---------------------------------------------------------------------- requirements
s = formal("f_reqs", "Requirements", "Requirements traced from stakeholders to tests", 1)
rows = [["Stakeholder", "Need", "Requirement (SRS ID)", "Status", "Verified by"],
        ["Learner", "Help without being told the answer", "FR-SUP-1  optional hint, worked example, read aloud", "Implemented", "asta.spec.ts"],
        ["Learner", "Progress is never lost", "FR-PATH-2  unreadable save kept, never reset", "Implemented", "journey.test.ts"],
        ["Parent", "See progress, not private words", "FR-ADU-2  summaries only", "Implemented", "crossing.spec.ts"],
        ["Teacher", "Honest picture of learning", "FR-ADU-3  first try, retries, help, repair kept apart", "Implemented", "crossing.spec.ts"],
        ["Teacher", "Choose what a learner practises", "FR-ADU-4  assign an encounter", "Implemented", "crossing.test.ts"],
        ["Advisors, ethics", "No real child data before approval", "FR-LM-4  learner model on simulated learners only", "Implemented", "research/learner-model"]]
table(s, 0.6, 1.62, 12.13, rows, [1.6, 2.75, 4.3, 1.4, 2.08], size=10.5, row_h=0.5)
for i, (n, d) in enumerate([("55", "functional requirements, each with priority, status and its test"),
                            ("3", "quality groups: performance, safety, security"),
                            ("4", "stakeholder groups, each with its own requirements")]):
    x = 0.6 + i * 4.1
    text(s, x, 5.35, 1.0, 0.7, n, size=30, bold=True, color=TERRA, font=HEAD)
    text(s, x + 1.0, 5.42, 2.95, 0.7, d, size=11.5, color=INK)
caption(s, "Selected rows. Full tables with priorities and statuses (Implemented / Designed) are in SRS v1.0.")
notes(s, "Speaker: Awais (0:50). Each requirement traces from a stakeholder need to an SRS ID and to the test that verifies it. "
         "Update the counts if Thursday's SRS revision changes them. CHECK the 'interviewed' claim matches what you actually did; if not, change it to 'identified'.")

# ---------------------------------------------------------------------- MVS
s = formal("f_mvs", "Minimum viable system", "What is built and working today", 4)
frames = [("05_rope_stall.png", "Earn"), ("s_01.png", "Buy"), ("s_03.png", "Sell"), ("s_17.png", "Count"), ("14_market_end.png", "Look back")]
for i, (f, lab) in enumerate(frames):
    x = 0.6 + i * 2.45
    cover(s, SHOT(f), x, 1.62, 2.33, 1.31, border=LINE)
    text(s, x, 2.97, 2.33, 0.3, f"{i + 1}. {lab}", size=11, bold=True, color=INK, align=PP_ALIGN.CENTER)
rows = [["Module", "Status", "Notes"],
        ["Lantern Voyage, islands 1–3", "Implemented", "Full-screen story, keyboard and phone width"],
        ["Asta guide", "Implemented", "Speaks every line, voice input, scripted help"],
        ["Evidence + adaptive next step", "Implemented", "Five evidence kinds; next step with a reason"],
        ["Parent accounts (Supabase)", "Implemented", "Sign-up, learner logins, row-level security"],
        ["Installable, offline (PWA)", "Implemented", "Service worker caches the app"],
        ["Asta open chat via relay", "Partly", "Tested with a stub; live model run pending"],
        ["Islands 4–6, cloud save sync", "Designed", "Next milestone"]]
gt = table(s, 0.6, 3.45, 12.13, rows, [4.0, 1.6, 6.53], size=10.5, row_h=0.42)
tb = gt.table
for i in range(1, len(rows)):
    st = rows[i][1]; c = tb.cell(i, 1)
    r_ = c.text_frame.paragraphs[0].runs[0]
    r_.font.color.rgb = rgb(TEAL if st == "Implemented" else (HONEY if st == "Partly" else MUTED)); r_.font.bold = True
notes(s, "Speaker: Nafeel (0:45). The MVS is island 1 end to end plus the platform pieces around it. Be precise about status: open chat is partly done, islands 4 to 6 designed.")

# ---------------------------------------------------------------------- demo
s = formal("f_demo", "Live demonstration", "Demo: island 1, from Asta's welcome to the next island", 4)
path = [("01_intro.png", "Asta's welcome"), ("04_harbor.png", "Walk to Nia"), ("06_market_choice.png", "Decide"), ("15_asta_explains.png", "Asta explains")]
for i, (f, lab) in enumerate(path):
    x = 0.6 + i * 3.08
    cover(s, SHOT(f), x, 1.65, 2.95, 1.66, border=LINE)
    text(s, x, 3.36, 2.95, 0.3, f"{i + 1}. {lab}", size=12, bold=True, color=INK, align=PP_ALIGN.CENTER)
rows = [["What we will show", "Requirement it proves"],
        ["Decisions change the purse; a reload keeps it exact", "Correct pretend money, no double charge"],
        ["Asta explains the idea, never the answer", "FR-SUP-1"],
        ["Whole flow with the keyboard only, then at phone width", "Accessibility (rule 9)"],
        ["Adult view shows summaries, no private text", "FR-ADU-2, FR-ADU-3"]]
table(s, 0.6, 3.9, 12.13, rows, [6.6, 5.53], size=11, row_h=0.45)
caption(s, "Backup: a recorded run and an offline build, in case the network fails.")
notes(s, "Speaker: Nafeel drives, Sajjad narrates (4:00). Open /?game=treasurewise and follow the table top to bottom.")

# ---------------------------------------------------------------------- testing
s = formal("f_testing", "Testing", "How we know it works", 3)
rows = [["Level", "Tool", "Scope", "Result (17 Dec)"],
        ["Static", "TypeScript strict", "Every app and package", "Clean"],
        ["Unit", "Vitest (Node, no DOM)", "501 tests in 36 files: engines, saves, evidence, rules", "497 pass, 4 fail*"],
        ["Parity", "Vitest", "TypeScript learner model = Python, 442 rows to 1e-9", "Pass"],
        ["Integration", "npm run check:rls", "Live Supabase: one family cannot read another", "Pass at last run"],
        ["Accessibility", "axe-core in Playwright", "WCAG 2.1 A/AA on 14 pages, desktop and 390 px", "Full run before the defence"],
        ["System", "Playwright", "28 specs: whole stories, keyboard only, both widths", "Full run before the defence"]]
table(s, 0.6, 1.62, 12.13, rows, [1.7, 2.6, 5.1, 2.73], size=11, row_h=0.5)
for i, (h_, d) in enumerate([("Every engine rule", "has cases for an empty, corrupted and old-version save, a repeated action and boundary amounts"),
                             ("Real defects caught", "double charge on a double tap; a broken save that would have reset progress"),
                             ("No weakened tests", "a failing test is fixed at its cause")]):
    card(s, 0.6 + i * 4.1, 5.3, 3.95, 1.15, h_, d, accent=RIVER, size=10.5)
caption(s, "* The 4 failures are new wording added this week (line length, one hint, text ratchet); they are being fixed at the cause.", y=6.6)
notes(s, "Speaker: Nafeel (1:00). Six levels. Read the result column honestly. Re-run both suites the night before and update this column. "
         "Name the two caught defects with their tests: sweet-stall double click, unreadable save kept.")

# ---------------------------------------------------------------------- learner model
s = formal("f_model", "Technical feasibility", "The learner model works, and we report its limit", 4)
fit(s, os.path.join(ROOT, "research", "learner-model", "figures", "01_log_loss.png"), 0.6, 1.6, 7.0, 4.9)
points(s, 7.95, 1.7, 4.8, [("3.7% lower log loss", "than the best single signal (95% CI 2.2 to 5.3%), on simulated learners"),
                            ("Short of our 10% target", "and the gain shrinks when one assumption is removed"),
                            ("So rules decide", "the model only advises adults until real pilot data shows it beats the rules"),
                            ("Real data waits", "for ethics approval, consent and assent")], head="Result", size=12)
notes(s, "Speaker: Sajjad (0:50). We fixed the simulation before looking at results and did not tune it. Honest limit: 3.7%, not 10%. That is why the rules decide.")

# ---------------------------------------------------------------------- progress
s = formal("f_progress", "Progress", "Timeline and contribution", 5)
miles = [("Oct", "PD and corrections", True), ("Nov", "Engines, games, saves", True), ("14 Dec", "Product direction", True),
         ("16 Dec", "One voyage, pictures first", True), ("18 Dec", "Mid defence", True), ("End Dec", "Web launch", False),
         ("Jan–Mar", "Islands 4–6, playtests", False), ("May", "Pilot results, final", False)]
arrow(s, 0.9, 2.5, 12.4, 2.5, color=LINE, w=4, head=False)
for i, (d, lab, done) in enumerate(miles):
    x = 0.9 + i * 1.64
    box(s, x - 0.14, 2.36, 0.28, 0.28, fill=TEAL if done else WHITE, line=TEAL, lw=2, shape=MSO_SHAPE.OVAL)
    text(s, x - 0.8, 1.85, 1.6, 0.35, d, size=11.5, bold=True, color=TERRA if i == 4 else INK, align=PP_ALIGN.CENTER)
    text(s, x - 0.8, 2.75, 1.6, 0.6, lab, size=10.5, color=INK if done else MUTED, align=PP_ALIGN.CENTER)
rows = [["Member", "Role", "Delivered"],
        ["Sajjad Ur Rehman (460525)", "AI, data, game", "Voyage and engines, evidence and adaptive rules, learner model, Asta chat and relay"],
        ["Muhammad Awais Abdullah (456276)", "Backend, accounts", "Supabase schema and row-level security, consent, edge functions, parent sign-up"],
        ["Nafeel Mannan (455323)", "Testing, accessibility", "Browser test suite and demo, accessibility audit, usability testing"]]
table(s, 0.6, 3.7, 12.13, rows, [3.4, 2.2, 6.53], size=11, row_h=0.62)
notes(s, "Speaker: each member (0:30 each). CHECK: bring evidence for Nafeel's part (test logs, task board); he has few commits under his own identity.")

# ---------------------------------------------------------------------- documentation
s = formal("f_docs", "Documentation", "Documents delivered", 6)
for i, (f, lab) in enumerate([("SRS.png", "Software Requirements Specification"), ("SDS.png", "Software Design Specification"), ("Test_Report.png", "Test Plan and Report")]):
    x = 0.6 + i * 2.35
    fit(s, A("docs", f), x, 1.65, 2.15, 2.9)
    text(s, x, 4.62, 2.15, 0.6, lab, size=10.5, bold=True, color=INK, align=PP_ALIGN.CENTER)
points(s, 7.85, 1.7, 4.9, [("Project guide", "routes, saves, what is built, known gaps"),
                            ("Game guide", "every island, rule and save"),
                            ("Curriculum", "16 missions, 32 objectives"),
                            ("Asset provenance", "author and AI assistance for every picture"),
                            ("Version history", "every change in git with its reason")], head="In the repository", size=12)
caption(s, "SRS, SDS and test report follow the department templates and use the same terms as the code.")
notes(s, "Speaker: Awais (0:30). Three formal documents plus living guides in the repository.")

# ======================================================================
# v6 INTRO
# ======================================================================
s = new_slide("v6_overview", DEEP)
bgo = cover(s, ART("harbor.png"), 0, 0, SW, SH, focus=(0.5, 0.5))
veil = box(s, 0, 0, SW, SH, fill=DEEP, alpha=80)
lab = text(s, 0.6, 0.4, 6, 0.3, "OVERVIEW", size=11, bold=True, color=HONEY)
h = text(s, 0.6, 0.72, 9.2, 1.6, [[("A learning platform where children practise", {})],
                                  [("money and people decisions.", {"color": HONEY})]],
         size=32, color=WHITE, font=HEAD, line=1.05)
asta = img(s, AV("asta2.png"), 10.25, 0.55, h=3.3)
TILES = [("users", "Who", "Learners play. Parents and teachers see summaries. Families play together."),
         ("game", "What", "Story games, Asta the AI guide, adaptive next steps and family activities."),
         ("chat", "How", "Decide, see what happens, then Asta explains. Never the answer.")]
tiles = []
for i, (ic, hd, d) in enumerate(TILES):
    x = 0.6 + i * 3.25
    b = box(s, x, 2.75, 3.05, 1.75, fill=WHITE, r=0.08, alpha=10, line="4F7A73")
    c, pi = icon(s, ic, x + 0.22, 2.95, 0.62, fill=HONEY, col="w")
    t = text(s, x + 0.98, 2.92, 1.95, 0.4, hd, size=17, bold=True, color=WHITE, font=HEAD)
    d_ = text(s, x + 0.22, 3.68, 2.7, 0.8, d, size=11.5, color="DCEBE8")
    tiles.append((b, c, pi, t, d_))
facts = [pill(s, 0.6 + i * 3.25, 4.75, 3.05, 0.4, f, fill=TEAL, size=11) for i, f in
         enumerate(["Installable web app, works offline", "Pretend money only: shells", "Private by default"])]
text(s, 0.6, 5.5, 6, 0.3, "TODAY'S ROUTE", size=10.5, bold=True, color=HONEY)
AG = ["Problem", "Requirements", "Architecture", "Testing", "MVS and demo", "Progress", "Documents"]
ag = []
for i, a_ in enumerate(AG):
    x = 0.6 + i * 1.75
    n_ = pill(s, x, 5.88, 0.42, 0.42, str(i + 1), fill=HONEY, color=INK, size=11)
    t_ = text(s, x + 0.5, 5.86, 1.25, 0.46, a_, size=11.5, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    ag.append((n_, t_))
    if i < 6:
        arrow(s, x + 0.42, 6.09, x + 0.5, 6.09, color="4F7A73", w=1, head=False)
footer(s, dark=True)
anim(s, [veil], "fade", 0, dur=500); anim(s, [lab, h], "rise", 150, 200); anim(s, [asta], "zoom", 600)
anim(s, tiles, "rise", 900, 220); anim(s, facts, "fade", 1700, 120); anim(s, ag, "fade", 2100, 110)
notes(s, "Speaker: Sajjad (0:40). Knovera in one breath: a learning platform for young learners: story games, Asta the AI guide, adaptive next steps and family activities. They make money and people decisions, see what happens, "
         "and Asta, our guide, explains the idea without giving the answer. Parents and teachers see summaries, never private words. "
         "It is a web app that installs and works offline; money is always pretend. Then the route for today: seven stops, the rubric in order.")

# ---------------------------------------------------------------------- problem
s = new_slide("v6_problem", SAND)
chapter(s, 2, "The problem")
title(s, "Children meet money choices before money lessons", w=12.2)
PB = [("coins", TERRA, "Choices start early", "Spending, saving, sharing and offers, long before school teaches money."),
      ("book", TERRA, "Apps quiz words", "A right answer in one fixed case does not show a good choice in a new one."),
      ("hands", TERRA, "People are left out", "Listening, asking and repairing sit inside money choices.")]
pbs = []
for i, (ic, col, hd, d) in enumerate(PB):
    y = 1.75 + i * 1.55
    b = box(s, 0.6, y, 6.0, 1.35, fill=WHITE, r=0.08, sh=True)
    c, pi = icon(s, ic, 0.85, y + 0.3, 0.75, fill=col)
    t = text(s, 1.85, y + 0.17, 4.6, 1.1, [[(hd, {"bold": True, "size": 16, "font": HEAD})], [(d, {"size": 11.5, "color": MUTED})]], color=INK, spacing=3)
    pbs.append((b, c, pi, t))
ar = arrow(s, 6.8, 4.0, 7.35, 4.0, color=TERRA, w=3)
text(s, 7.55, 1.72, 5.2, 0.35, "SO KNOVERA AIMS TO", size=11, bold=True, color=TEAL)
OB = [("O1", "Practise decisions inside short stories"),
      ("O2", "Change the situation so the best choice changes"),
      ("O3", "Explain without giving the answer"),
      ("O4", "Record what was done, suggest a next step"),
      ("O5", "Stay accessible, offline and private")]
obs = []
for i, (k, d) in enumerate(OB):
    y = 2.15 + i * 0.86
    b = box(s, 7.55, y, 5.2, 0.7, fill=MINT, r=0.2)
    k_ = pill(s, 7.65, y + 0.12, 0.62, 0.46, k, fill=TEAL, size=12)
    t_ = text(s, 8.42, y, 4.25, 0.7, d, size=13, bold=True, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    obs.append((b, k_, t_))
footer(s)
anim(s, pbs, "rise", 0, 250); anim(s, [ar], "wipe", 900); anim(s, obs, "rise", 1100, 160)
notes(s, "Speaker: Sajjad (0:45). Tie to the pack slide: the panel just saw the best choice change with the weather. "
         "Three problems: choices come early, most apps quiz definitions, and people are left out of money lessons. "
         "Five objectives from the PD proposal; every later slide maps back to them.")

# ---------------------------------------------------------------------- one loop
s = new_slide("v6_loop", SAND)
chapter(s, 3, "The solution")
title(s, "One loop in every activity")
LOOP = [("04_harbor.png", "Story", "Meet Nia at the harbor"),
        ("06_market_choice.png", "Decide", "Pick a pack with your shells"),
        ("07_profit_board.png", "See it", "Coins in, coins out"),
        ("15_asta_explains.png", "Asta explains", "The idea, not the answer"),
        ("16_supply_cove.png", "Next island", "A new place, a new rule")]
fw = 2.3; frs = []
for i, (f, hd, d) in enumerate(LOOP):
    x = 0.6 + i * 2.48
    pic = cover(s, SHOT(f), x, 2.0, fw, 3.0, r=0.05, sh=True, border=HONEY if i == 3 else None)
    n_ = pill(s, x + 0.12, 2.12, 0.42, 0.42, str(i + 1), fill=TERRA, size=12)
    t = text(s, x, 5.15, fw, 0.9, [[(hd, {"bold": True, "size": 15, "font": HEAD})], [(d, {"size": 11, "color": MUTED})]],
             color=INK, align=PP_ALIGN.CENTER)
    frs.append((pic, n_, t))
    if i < 4:
        arrow(s, x + fw + 0.02, 3.5, x + 2.46, 3.5, color=TERRA, w=2)
cap = text(s, 0.6, 6.25, 12.1, 0.4, "Each step also records evidence: first try, retry, help used, repair, new situation.",
           size=12.5, italic=True, color=TEAL, align=PP_ALIGN.CENTER)
footer(s)
anim(s, frs, "rise", 0, 260); anim(s, [cap], "fade", 1500)
notes(s, "Speaker: Sajjad (0:40). The same loop on every island: a short story, a real decision, a consequence the learner can see, "
         "Asta explains the idea, then the next island changes the situation. Each step is also how we collect evidence, which the adult view summarises.")

def docref(s, t, dark=False):
    """Small tag, bottom right: where the full detail lives."""
    b = box(s, 7.9, 7.04, 3.75, 0.32, fill=WHITE if not dark else "2B5550", r=0.5, line=LINE if not dark else None)
    text(s, 0, 0, 0, 0, [[("→  Details: ", {"bold": True, "color": TERRA if not dark else HONEY}), (t, {})]], size=9.5,
         color=INK if not dark else WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=b)
    return b


# ======================================================================
# v6 REQUIREMENTS (rubric 1)
# ======================================================================
s = new_slide("v6_req_sources", SAND)
chapter(s, 4, "Requirements")
title(s, "Where our requirements come from", w=10.2)
rubric(s, 1)
# left: the survey, the strongest source
sv = box(s, 0.6, 1.62, 4.15, 5.2, fill=WHITE, r=0.05, sh=True)
fp = Image.open(SHOT("survey_form.png")); cw_ = 3.75; ch_ = 3.3
crop = fp.crop((0, 0, fp.size[0], int(fp.size[0] * ch_ / cw_))); crop.save(SHOT("survey_form_crop.png"))
fimg = img(s, SHOT("survey_form_crop.png"), 0.8, 1.82, cw_, ch_, border=LINE)
big = text(s, 0.8, 5.2, 1.5, 0.8, "15", size=44, bold=True, color=TERRA, font=HEAD)
bt = text(s, 2.15, 5.28, 2.5, 0.75, [[("responses", {"bold": True, "size": 15})], [("learners and parents", {"size": 12, "color": MUTED})]], color=INK)
bq = text(s, 0.8, 6.0, 3.8, 0.75, "No names or emails collected.",
          size=10.5, color=MUTED, italic=True)
# middle: the other sources
SRCS = [("file", "PD proposal", "October"),
        ("clip", "PD panel corrections", "October"),
        ("teacher", "Advisor reviews", "December"),
        ("shield", "Standards", "WCAG 2.2, Children's Code"),
        ("book", "Research", "Financial literacy, transfer")]
rows_ = []
for i, (ic, hd, d) in enumerate(SRCS):
    y = 1.68 + i * 1.03
    b = box(s, 5.05, y, 4.0, 0.88, fill=WHITE, r=0.12, sh=True)
    c, pi = icon(s, ic, 5.17, y + 0.14, 0.6, fill=TEAL)
    t = text(s, 5.9, y + 0.06, 3.1, 0.8, [[(hd, {"bold": True, "size": 13})], [(d, {"size": 10.5, "color": MUTED})]], color=INK, anchor=MSO_ANCHOR.MIDDLE)
    rows_.append((b, c, pi, t))
ar1 = arrow(s, 9.15, 4.2, 9.5, 4.2, color=TERRA, w=3)
# right: what came out
out = box(s, 9.6, 1.62, 3.13, 5.2, fill=DEEP, r=0.05, sh=True)
o1 = text(s, 9.8, 1.75, 2.8, 0.35, "SRS v1.0", size=11, bold=True, color=HONEY)
o2 = text(s, 9.8, 2.05, 2.8, 0.75, [[("53", {"size": 34, "bold": True, "font": HEAD})], ], color=WHITE)
o2b = text(s, 10.85, 2.2, 1.8, 0.6, "functional requirements", size=11.5, color="DCEBE8")
# priority bar
tot = 53; bx = 9.8; bw = 2.73
segs = [(38, "High", TERRA), (13, "Med", HONEY), (2, "", "9FB8B3")]
pb = []
for n_, lab_, col in segs:
    w_ = bw * n_ / tot
    seg = box(s, bx, 2.95, w_, 0.36, fill=col)
    if lab_:
        text(s, 0, 0, 0, 0, f"{lab_} {n_}", size=9.5, bold=True, color=WHITE if col == TERRA else INK,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=seg)
    pb.append(seg); bx += w_
o3 = text(s, 9.8, 3.36, 2.8, 0.3, "Priority (Low 2)   ·   Implemented 40, Designed 13", size=9, color="9FB8B3")
o4 = text(s, 9.8, 3.85, 2.8, 0.75, [[("20", {"size": 34, "bold": True, "font": HEAD})]], color=WHITE)
o4b = text(s, 10.85, 4.0, 1.8, 0.6, "non-functional: speed, safety, security, quality", size=11.5, color="DCEBE8")
EX = ["Each one measurable", "e.g. a step in under 50 ms"]
exs = [text(s, 9.8, 4.75 + i * 0.42, 2.8, 0.4, [[("•  ", {"color": HONEY, "bold": True}), (e, {})]], size=11, color=WHITE) for i, e in enumerate(EX)]
footer(s)
anim(s, [sv, fimg], "rise", 0); anim(s, [big, bt, bq], "fade", 300)
anim(s, rows_, "rise", 600, 140); anim(s, [ar1], "wipe", 1400); anim(s, [out, o1, o2, o2b] + pb + [o3], "zoom", 1600)
anim(s, [o4, o4b] + exs, "fade", 2100, 100)
notes(s, "Speaker: Awais (1:00). Requirements were derived from stakeholders, not invented. "
         "First, people: our Game Preferences Survey got 15 responses from learners and parents. It asked what they play on, whether they read alone or prefer read aloud, and what games they enjoy; "
         "that is where read aloud, phone-first layouts and offline play came from. No names or emails were collected. "
         "Second, the PD proposal and the panel's corrections, which removed mood and personality scoring. Third, advisor reviews in December. "
         "Fourth, standards for accessibility and children's privacy, and fifth, financial-literacy research. "
         "The result is SRS v1.0: 53 functional requirements, prioritised (38 high), each marked implemented or designed with its test, and 20 non-functional requirements (performance, safety, security, quality) with measurable targets such as under 50 ms per step and zero lost saves. "
         "Be honest: teachers were not surveyed; their needs came from the advisors and the PD. Every requirement, priority and test is in the SRS, sections 4 and 5.")
docref(s, "SRS v1.0, sections 4–5")

# ---------------------------------------------------------------------- constraints + change log
s = new_slide("v6_req_constraints", SAND)
chapter(s, 4, "Requirements")
title(s, "Constraints validated, every change logged", w=10.2)
rubric(s, 1)
text(s, 0.6, 1.6, 7, 0.32, "CONSTRAINTS WE CHECK", size=10.5, bold=True, color=TEAL)
CONS = [("lock", "Privacy", "Nickname only, nothing personal sent", "Tested", True),
        ("coins", "Safety", "Pretend money, no pressure", "Tested", True),
        ("shield", "Security", "Key on server, data locked per family", "Checked live", True),
        ("access", "Accessibility", "Keyboard, read aloud, reduced motion", "Tested", True),
        ("balance", "Ethics", "Real-child data only after approval", "In review", False)]
crs = []
for i, (ic, hd, rule, chk, ok) in enumerate(CONS):
    y = 2.0 + i * 0.95
    b = box(s, 0.6, y, 7.35, 0.82, fill=WHITE, r=0.12, sh=True)
    c, pi = icon(s, ic, 0.72, y + 0.12, 0.58, fill=TEAL)
    t = text(s, 1.45, y + 0.04, 3.9, 0.76, [[(hd, {"bold": True, "size": 13})], [(rule, {"size": 10.5, "color": MUTED})]], color=INK, anchor=MSO_ANCHOR.MIDDLE)
    st = pill(s, 6.0, y + 0.2, 1.8, 0.42, ("✓  " if ok else "…  ") + chk, fill=TEAL if ok else HONEY,
              color=WHITE if ok else INK, size=9.5)
    crs.append((b, c, pi, t, st))
# change log
text(s, 8.35, 1.6, 4.4, 0.32, "CHANGE LOG SINCE PD", size=10.5, bold=True, color=TERRA)
LOG = [("Oct", "SRS v0.1 → v0.2", "PD scope, then the panel's corrections"),
       ("Dec", "SRS v1.0", "Every requirement traced to a test"),
       ("Dec", "New direction", "Asta chat, family play, accounts"),
       ("Dec", "Survey", "15 learners and parents")]
lx = 8.5
line_ = box(s, lx + 0.07, 2.15, 0.04, 3.4, fill=LINE)
lg = []
for i, (d, k, w_) in enumerate(LOG):
    y = 2.1 + i * 1.1
    dot = box(s, lx, y + 0.07, 0.18, 0.18, fill=TERRA if k.startswith("SRS") else TEAL, shape=MSO_SHAPE.OVAL)
    t = text(s, lx + 0.35, y - 0.06, 3.95, 0.8, [[(f"{d}  ", {"bold": True, "color": TERRA}), (k, {"bold": True})],
                                                  [(w_, {"size": 12, "color": MUTED})]], size=14, color=INK)
    lg.append((dot, t))
docref(s, "SRS revision history, SDS section 10")
footer(s)
anim(s, crs, "rise", 0, 160); anim(s, [line_], "wipe", 900); anim(s, lg, "fade", 1000, 130)
notes(s, "Speaker: Awais (0:50). Left: the constraints that matter for a children's product, each with how we check it. "
         "Privacy: only a nickname, and names, phone numbers and schools are stripped before anything reaches Asta's server, checked in tests. "
         "Safety: pretend money only; every line of story text is checked for real money and pressure words. Security: the AI key never ships in the app; Supabase row-level security is checked live. "
         "Accessibility: automated axe audit on 14 pages at desktop and phone width. Ethics and law: still in progress, so it is amber, real-child data waits for approval. "
         "Right: the change log since the PD, every change dated, the same entries as the SRS revision history.")

# ======================================================================
# v6 ARCHITECTURE (rubric 2)
# ======================================================================
s = new_slide("v6_arch", WHITE)
chapter(s, 5, "Architecture")
title(s, "System architecture", w=10.2)
rubric(s, 2)
# Google Cloud diagram conventions: zones, white product cards, numbered flows with a legend
G_BLUE, G_GREEN, G_YEL, G_RED, G_GREY = "1A73E8", "1E8E3E", "F9AB00", "D93025", "5F6368"
G_INK, G_SUB, G_LINE = "202124", "5F6368", "DADCE0"


def zone(x, y, w, h, label, fill, line=G_LINE, dash=False):
    z = box(s, x, y, w, h, fill=fill, line=line, r=0.03, lw=1)
    if dash:
        z.line.dash_style = 4
    t = text(s, x + 0.1, y + 0.04, w - 0.2, 0.28, label, size=9.5, bold=True, color=G_SUB)
    return z, t


def gcard(x, y, w, h, ic, col, name, sub, tag=None, dashed=False):
    c = box(s, x, y, w, h, fill=WHITE, line=G_RED if dashed else G_LINE, r=0.06, sh=True, lw=1.25 if dashed else 1)
    if dashed:
        c.line.dash_style = 4
    d = 0.42
    ci, pi = icon(s, ic, x + 0.1, y + (h - d) / 2, d, fill=col)
    lines = [[(name, {"bold": True, "size": 10.5, "color": G_INK})], [(sub, {"size": 8.5, "color": G_SUB})]]
    if tag:
        lines.append([(tag, {"size": 8, "italic": True, "color": "B06000" if col == G_YEL else col})])
    t = text(s, x + 0.6, y, w - 0.65, h, lines, anchor=MSO_ANCHOR.MIDDLE, line=0.95)
    return (c, ci, pi, t)


def step(n, x, y):
    c = box(s, x - 0.15, y - 0.15, 0.3, 0.3, fill=G_BLUE, shape=MSO_SHAPE.OVAL)
    text(s, 0, 0, 0, 0, str(n), size=9, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=c)
    return c


L1, L2, L3, CH = 2.35, 3.55, 4.75, 0.92
c1, c2, c3 = L1 + CH / 2, L2 + CH / 2, L3 + CH / 2
zones = [zone(0.6, 1.62, 1.7, 4.33, "Users", "F1F3F4"),
         zone(2.5, 1.62, 6.5, 4.33, "Learner's device · web browser (installable, works offline)", "E8F0FE", line="AECBFA"),
         zone(2.65, 1.95, 4.6, 3.88, "Knovera web app · Expo, React Native Web", WHITE),
         zone(7.4, 1.95, 1.45, 1.45, "Browser storage", "E6F4EA", line="A8DAB5"),
         zone(9.2, 1.62, 1.65, 4.33, "Knovera server", "FEF7E0", line="FDE293"),
         zone(11.05, 1.62, 1.68, 4.33, "External services", "FCE8E6", line="F6AEA9")]
cards = [gcard(0.72, L1, 1.46, L2 + CH - L1, "child", G_GREY, "Learner", "plays alone or with family"),
         gcard(0.72, L3, 1.46, CH, "parent", G_GREY, "Parent or teacher", "sees summaries"),
         gcard(2.78, L1, 1.9, CH, "game", G_BLUE, "Game screens", "Voyage, stall, journey", "FR-TW · FR-TM · FR-PATH"),
         gcard(5.15, L1, 1.95, CH, "cogs", G_BLUE, "Engines and rules", "Pure TypeScript", "FR-TW · FR-TR · FR-ADU"),
         gcard(2.78, L2, 1.9, CH, "chat", G_BLUE, "Asta panel", "Speaks, listens, types", "FR-SUP"),
         gcard(5.15, L2, 1.95, CH, "shield", G_BLUE, "Asta chat rules", "Redact, then classify", "FR-SUP · NFR-SEC-1"),
         gcard(2.78, L3, 1.9, CH, "eye", G_BLUE, "Adult view", "Summaries, sign-in", "FR-ADU · FR-CON"),
         gcard(5.15, L3, 1.95, CH, "sync", G_BLUE, "Supabase client", "Auth and consent", "FR-CON"),
         gcard(7.48, L1, 1.3, CH, "db", G_GREEN, "Saves", "localStorage", "FR-SAVE"),
         gcard(9.3, L2, 1.45, CH, "server", G_YEL, "Asta relay", "Node, partly built", "NFR-SEC-1", dashed=True),
         gcard(11.15, L2, 1.48, CH, "robot", G_RED, "Claude API", "Anthropic"),
         gcard(11.15, L3, 1.48, CH, "db", G_RED, "Supabase", "Auth, Postgres", "NFR-SEC-3")]
AR = G_GREY
flows = []
def flow(n, x1, x2, y, label=None, ly=None, cx=None, lx=None):
    a_ = arrow(s, x1, y, x2, y, color=AR, w=1.5)
    st = step(n, cx if cx else (x1 + x2) / 2, y) if n else None
    parts = [a_] + ([st] if st else [])
    if label:
        l0, l1 = lx if lx else (x1, x2)
        parts.append(text(s, l0, (ly if ly else y - 0.36), l1 - l0, 0.22, label, size=8, italic=True, color=G_SUB, align=PP_ALIGN.CENTER))
    flows.append(tuple(parts))
flow(1, 2.18, 2.78, c1)
flow(2, 4.68, 5.15, c1)
flow(3, 7.1, 7.48, c1)
flow(4, 2.18, 2.78, c2)
flow(None, 4.68, 5.15, c2)
flow(5, 7.1, 9.3, c2, "redacted question · HTTPS", cx=8.1, lx=(7.2, 9.1))
flow(6, 10.75, 11.15, c2)
flow(7, 2.18, 2.78, c3)
flow(None, 4.68, 5.15, c3)
flow(8, 7.1, 11.15, c3, "HTTPS + JWT", cx=8.1, lx=(7.2, 9.1))
# legend: numbered steps
LEGEND = ["Learner makes a choice", "Screen asks the engine for a transition", "Result saved, versioned, via the KeyStore",
          "Learner asks Asta, by voice or text", "Redacted question goes to our relay", "Relay calls Claude; key stays on server",
          "Parent or teacher signs in", "Family data kept apart by row-level security"]
leg = []
for i, t_ in enumerate(LEGEND):
    x = 0.6 + (i % 4) * 3.05; y = 6.1 + (i // 4) * 0.36
    c = step(i + 1, x + 0.15, y + 0.15)
    leg.append((c, text(s, x + 0.38, y, 2.65, 0.32, t_, size=9.5, color=G_INK, anchor=MSO_ANCHOR.MIDDLE)))
docref(s, "SDS section 3 and Appendix A")
footer(s)
anim(s, zones, "fade", 0, 80); anim(s, cards, "zoom", 500, 60); anim(s, flows, "wipe", 1300, 120); anim(s, leg, "fade", 2500, 50)
notes(s, "Speaker: Sajjad (1:30). Drawn the way Google Cloud draws architecture: zones for where things run, one card per component, numbered flows. "
         "Steps 1 to 3, playing: the learner makes a choice, the screen asks a pure TypeScript engine for a transition, and the result is saved through the KeyStore port, versioned and validated, in the browser. No server is needed to play, so it works offline. "
         "Steps 4 to 6, asking Asta: names, phones and schools are stripped and the message is classified on the device; only then does it go to our relay, which holds the API key and calls Claude. Dashed red means partly built: tested with a stub, not yet run against the live model. "
         "Steps 7 and 8, adults: parents and teachers sign in through Supabase, and row-level security keeps each family's data separate. "
         "Each card names the SRS requirement groups it implements. Layers, deployment and data design are in the SDS, section 3 and Appendix A.")

# ---------------------------------------------------------------------- C4 level 2: containers (whole project)
s = new_slide("v6_c4", WHITE)
chapter(s, 5, "Architecture")
title(s, "C4 Level 2: Container diagram", w=9.5, size=26)
rubric(s, 2)
C_BLUE, C_GREEN, C_YEL, C_RED, C_GREY, C_PLUM = "1A73E8", "1E8E3E", "F9AB00", "D93025", "5F6368", "8E24AA"
C_INK, C_SUB, C_LINE = "202124", "5F6368", "DADCE0"
ALL = []


def zone_(x, y, w, h, label, fill, line=C_LINE):
    z = box(s, x, y, w, h, fill=fill, line=line, r=0.03)
    t = text(s, x + 0.08, y + 0.03, w - 0.16, 0.26, label, size=9, bold=True, color=C_SUB)
    ALL.append((z, t))


def card_(x, y, w, ic, col, name, sub, tag=None, planned=False, h=0.72):
    c = box(s, x, y, w, h, fill=WHITE, line=C_RED if planned else C_LINE, r=0.08, sh=True, lw=1.5 if planned else 1)
    if planned:
        c.line.dash_style = 4
    ci, pi = icon(s, ic, x + 0.07, y + 0.08, 0.32, fill=col)
    lines = [[(name, {"bold": True, "size": 10.5, "color": C_INK})], [(sub, {"size": 8.5, "color": C_SUB})]]
    if tag:
        lines.append([(tag, {"size": 8, "italic": True, "color": "B06000" if col == C_YEL else col})])
    t = text(s, x + 0.45, y + 0.02, w - 0.5, h - 0.04, lines, anchor=MSO_ANCHOR.MIDDLE, line=0.92)
    ALL.append((c, ci, pi, t))


def num_(n, x, y):
    c = box(s, x - 0.11, y - 0.11, 0.22, 0.22, fill=C_BLUE, shape=MSO_SHAPE.OVAL)
    text(s, 0, 0, 0, 0, str(n), size=7.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=c)
    return c


FLOWS = []
def line_(n, pts, kind="req", nx=None):
    """pts: list of (x, y); arrowhead on the last segment. kind: req (solid), reply (dashed), fallback (dotted)."""
    dash = {"req": False, "reply": "dash", "fallback": "sysDot"}[kind]
    col = C_GREY if kind != "fallback" else C_BLUE
    segs = []
    for i in range(len(pts) - 1):
        (x1, y1), (x2, y2) = pts[i], pts[i + 1]
        segs.append(arrow(s, x1, y1, x2, y2, color=col, w=1.4, dash=dash, head=(i == len(pts) - 2)))
    if n:
        (x1, y1), (x2, y2) = pts[-2], pts[-1]
        cx, cy = nx if nx else ((x1 + x2) / 2, (y1 + y2) / 2)
        segs.append(num_(n, cx, cy))
    FLOWS.append(tuple(segs))


# grid: four rows, full slide width
R = [1.95, 2.83, 3.71, 4.59]; H = 0.74; CY = [r + H / 2 for r in R]
X1, X2, CW = 2.2, 4.5, 1.85            # web app columns
XR, RW = 6.68, 1.45                    # browser runtime column
XS, SW_ = 8.68, 1.5                    # Knovera hosting
XE, EW = 10.68, 1.95                   # external services
zone_(0.6, 1.25, 1.3, 4.25, "People", "F1F3F4")
zone_(2.02, 1.25, 6.28, 4.25, "Learner's device · browser now, Android app planned", "E8F0FE", line="AECBFA")
zone_(2.1, 1.55, 4.36, 3.88, "Web app [Expo PWA, TypeScript]", WHITE)
zone_(6.6, 2.55, 1.62, 1.98, "Browser runtime", "E6F4EA", line="A8DAB5")
zone_(8.6, 1.25, 1.66, 4.25, "Knovera hosting", "FEF7E0", line="FDE293")
zone_(10.6, 1.25, 2.15, 4.25, "External services", "FCE8E6", line="F6AEA9")
# people
card_(0.67, (R[0] + R[1]) / 2, 1.16, "child", C_GREY, "Learner", "alone or with family")
card_(0.67, R[3], 1.16, "parent", C_GREY, "Parent, teacher", "sees summaries")
# web app components
card_(X1, R[0], CW, "chat", C_BLUE, "Asta panel", "speaks, listens, types", "FR-SUP")
card_(X2, R[0], CW, "shield", C_BLUE, "Asta chat rules", "app: redact, classify, leak guard", "FR-SUP · NFR-SEC-1")
card_(X1, R[1], CW, "game", C_BLUE, "Game screens", "voyage, stall, family play", "FR-TW · FR-TM")
card_(X2, R[1], CW, "cogs", C_BLUE, "Engines", "rules, money, next step", "FR-TW · FR-TR · FR-LM")
card_(X1, R[2], CW, "route", C_BLUE, "Journey", "evidence, read-only", "FR-PATH")
card_(X2, R[2], CW, "layer", C_BLUE, "KeyStore port", "Zod, versions, migrations", "FR-SAVE")
card_(X1, R[3], CW, "eye", C_BLUE, "Adult view", "summaries only", "FR-ADU")
card_(X2, R[3], CW, "sync", C_BLUE, "Supabase client", "auth, consent; sync planned", "FR-CON")
# browser runtime
card_(XR, R[1], RW, "wifi", C_GREEN, "Service worker", "offline shell", "NFR-PERF-3")
card_(XR, R[2], RW, "db", C_GREEN, "Saves", "localStorage", "FR-SAVE")
# hosting and external
card_(XS, R[0], SW_, "server", C_YEL, "Asta relay", "Node: checks both ways", "NFR-SEC-1", planned=True)
card_(XS, R[1], SW_, "cloud", C_YEL, "Web host", "CDN, static PWA", "NFR-PERF-4", planned=True)
card_(XE, R[0], EW, "robot", C_RED, "Claude API", "LLM, called by the relay", "FR-SUP")
card_(XE, R[3], EW, "db", C_RED, "Supabase", "Auth, Edge, Postgres", "NFR-SEC-3")
# trust boundaries
TB = []
for x, top, bot, bx in [(8.45, "redacted text only, no IDs", "JWT only", 8.45 - 0.62), (10.43, "API key stays here", "row-level security", 10.43 - 1.3)]:
    ln_ = arrow(s, x, 1.23, x, 5.52, color=C_PLUM, w=2.25, dash="lgDash", head=False)
    t1 = pill(s, x - 0.78, 1.57, 1.56, 0.26, top, fill=C_PLUM, size=8)
    t2 = pill(s, bx, 5.2, 1.24, 0.24, bot, fill=C_PLUM, size=8)
    TB.append((ln_, t1, t2))
# flows
LX = 1.83; ly = (R[0] + R[1]) / 2 + H / 2
EL = [arrow(s, LX, CY[0], LX, CY[1], color=C_GREY, w=1.4, head=False)]
line_(12, [(LX, CY[0]), (X1, CY[0])], nx=(2.02, CY[0]))
line_(1, [(LX, CY[1]), (X1, CY[1])], nx=(2.02, CY[1]))
FLOWS.append(tuple(EL))
g = (X1 + CW + X2) / 2
line_(13, [(X1 + CW, CY[0] - 0.2), (X2, CY[0] - 0.2)], nx=(g, CY[0] - 0.2))
line_(18, [(X2, CY[0]), (X1 + CW, CY[0])], kind="reply", nx=(g, CY[0]))
line_(19, [(X2, CY[0] + 0.2), (X1 + CW, CY[0] + 0.2)], kind="fallback", nx=(g, CY[0] + 0.2))
line_(14, [(X2 + CW, CY[0] - 0.12), (XS, CY[0] - 0.12)], nx=(7.55, CY[0] - 0.12))
line_(17, [(XS, CY[0] + 0.14), (X2 + CW, CY[0] + 0.14)], kind="reply", nx=(7.55, CY[0] + 0.14))
line_(15, [(XS + SW_, CY[0] - 0.12), (XE, CY[0] - 0.12)], nx=(10.56, CY[0] - 0.12))
line_(16, [(XE, CY[0] + 0.14), (XS + SW_, CY[0] + 0.14)], kind="reply", nx=(10.56, CY[0] + 0.14))
line_(2, [(X1 + CW, CY[1]), (X2, CY[1])])
line_(3, [(X2 + CW / 2, R[1] + H), (X2 + CW / 2, R[2])], nx=(X2 + CW / 2 + 0.2, (R[1] + H + R[2]) / 2))
line_(4, [(X2 + CW, CY[2] - 0.12), (XR, CY[2] - 0.12)])
line_(5, [(XR, CY[2] + 0.14), (X2 + CW, CY[2] + 0.14)], kind="reply")
line_(6, [(X2, CY[2]), (X1 + CW, CY[2])])
line_(7, [(X1 + CW / 2, R[2] + H), (X1 + CW / 2, R[3])], nx=(X1 + CW / 2 + 0.2, (R[2] + H + R[3]) / 2))
line_(8, [(0.67 + 1.16, CY[3]), (X1, CY[3])])
line_(9, [(X1 + CW, CY[3]), (X2, CY[3])])
line_(10, [(X2 + CW, CY[3] - 0.12), (XE, CY[3] - 0.12)], nx=(7.45, CY[3] - 0.12))
line_(11, [(XE, CY[3] + 0.14), (X2 + CW, CY[3] + 0.14)], kind="reply", nx=(7.45, CY[3] + 0.14))
line_(20, [(XS, CY[1]), (XR + RW, CY[1])])
# numbered flows key (under the diagram, 5 columns)
KEY = ["Learner makes a choice", "Screen asks engine for a transition", "Engine returns the new save",
       "Saved, versioned, one writer", "Saves read back", "Journey builds evidence, read-only", "Summaries to the adult view",
       "Parent or teacher opens it", "Sign in and consent", "HTTPS request with JWT", "Session, family data back",
       "Learner asks Asta, voice or text", "App redacts and classifies", "Redacted question to relay",
       "Relay checks again, calls Claude API", "Claude API reply", "Relay filters the reply", "App blocks answer leaks",
       "No server or consent: scripted help", "Host serves app; worker caches it"]
keys = []
for i, k_ in enumerate(KEY):
    col, row = i // 4, i % 4
    x = 0.6 + col * 2.45; y = 5.57 + row * 0.205
    c = num_(i + 1, x + 0.11, y + 0.1)
    keys.append((c, text(s, x + 0.27, y, 2.15, 0.21, k_, size=8, color=C_INK, anchor=MSO_ANCHOR.MIDDLE)))
# legend (two short rows, bottom right of the key area is full, so legend sits on its own line)
lg = []
yA = 6.44
LG1 = [("F1F3F4", C_LINE, "People"), ("E8F0FE", "AECBFA", "Device"), ("E6F4EA", "A8DAB5", "Browser runtime"),
       ("FEF7E0", "FDE293", "Our hosting"), ("FCE8E6", "F6AEA9", "External")]
xx = 0.6
for f_, l_, t_ in LG1:
    lg.append((box(s, xx, yA + 0.05, 0.24, 0.16, fill=f_, line=l_), text(s, xx + 0.29, yA, 1.0, 0.26, t_, size=8, color=C_INK, anchor=MSO_ANCHOR.MIDDLE)))
    xx += 0.36 + len(t_) * 0.062
b1 = box(s, xx, yA + 0.05, 0.24, 0.16, fill=WHITE, line=C_LINE)
lg.append((b1, text(s, xx + 0.29, yA, 0.5, 0.26, "Built", size=8, color=C_INK, anchor=MSO_ANCHOR.MIDDLE))); xx += 0.75
b2 = box(s, xx, yA + 0.05, 0.24, 0.16, fill=WHITE, line=C_RED, lw=1.5); b2.line.dash_style = 4
lg.append((b2, text(s, xx + 0.29, yA, 1.5, 0.26, "Planned or partly built", size=8, color=C_INK, anchor=MSO_ANCHOR.MIDDLE))); xx += 1.75
xx = 0.6; yA = 6.72
AL = [(False, C_GREY, "Request"), ("dash", C_GREY, "Reply"), ("sysDot", C_BLUE, "Offline fallback"), ("lgDash", C_PLUM, "Trust boundary")]
for d_, c_, t_ in AL:
    lg.append((arrow(s, xx, yA + 0.13, xx + 0.32, yA + 0.13, color=c_, w=1.5 if d_ != "lgDash" else 2.2, dash=d_, head=d_ != "lgDash"),
               text(s, xx + 0.38, yA, 1.1, 0.26, t_, size=8, color=C_INK, anchor=MSO_ANCHOR.MIDDLE)))
    xx += 0.5 + len(t_) * 0.062
IC = [("child", C_GREY, "Person"), ("game", C_BLUE, "Screen"), ("cogs", C_BLUE, "Logic"), ("db", C_GREEN, "Data"), ("server", C_YEL, "Server")]
for ic, col, t_ in IC:
    c, p_ = icon(s, ic, xx, yA + 0.02, 0.22, fill=col)
    lg.append((c, p_, text(s, xx + 0.26, yA, 0.6, 0.26, t_, size=8, color=C_INK, anchor=MSO_ANCHOR.MIDDLE)))
    xx += 0.36 + len(t_) * 0.062
footer(s)
anim(s, ALL[:6], "fade", 0, 60); anim(s, ALL[6:], "zoom", 400, 40); anim(s, TB, "wipe", 1400, 150)
anim(s, FLOWS, "fade", 1800, 50); anim(s, keys + lg, "fade", 2900, 15)
notes(s, "Speaker: Sajjad (1:45). This is the whole project as a C4 level 2 container diagram, built and planned parts together; dashed red borders are planned or partly built. "
         "Read the numbers. 1 to 7, playing and progress: the learner makes a choice, the screen asks a pure TypeScript engine for a transition, the new save goes through the KeyStore port, versioned, into browser storage; saves are read back, Journey builds evidence read-only and gives the adult view summaries. "
         "8 to 11, adults: sign in and consent through Supabase; only a JWT crosses the boundary, and row-level security keeps families apart. Cloud save sync is planned. "
         "12 to 19, Asta: the app redacts names, phones and schools and classifies the question; only redacted text crosses the trust boundary to our relay, which checks again, holds the API key and calls Claude. "
         "The reply is filtered by the relay, then the app blocks any answer leak before Asta speaks. With no server or no consent, the dotted path gives scripted help, so no learner loses support. "
         "20: a static host will serve the app and the service worker caches it for offline play. The Android app will reuse the same engines. Full detail is in the SDS, section 3 and Appendix A.")

# ---------------------------------------------------------------------- design: detail, decisions, quality
s = new_slide("v6_design", SAND)
chapter(s, 5, "Architecture")
title(s, "Designed in detail, chosen against alternatives", w=10.2)
rubric(s, 2)
# column 1: detailed design models (thumbnails of the SDS diagrams)
text(s, 0.6, 1.6, 3.9, 0.32, "DETAILED DESIGN", size=10.5, bold=True, color=TEAL)
TH = [("07_er_accounts", "Data model: 8 tables"), ("04_seq_decision", "Sequence: one decision"), ("08_state_save", "Save states: never reset")]
ths = []
for i, (f_, cap) in enumerate(TH):
    y = 2.0 + i * 1.6
    b = box(s, 0.6, y, 3.9, 1.42, fill=WHITE, r=0.06, sh=True)
    pic = fit(s, A("diagrams", f_ + ".png"), 0.72, y + 0.1, 2.45, 1.22)
    t_ = text(s, 3.27, y + 0.1, 1.18, 1.22, cap, size=11, bold=True, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    ths.append((b, pic, t_))
# column 2: decisions vs alternatives
text(s, 4.85, 1.6, 4.1, 0.32, "DECISIONS AND THE ALTERNATIVE WE REJECTED", size=10.5, bold=True, color=TERRA)
DEC = [("One codebase: Expo web", "not native apps first", "Web now, Android next"),
       ("Engines behind a port", "not direct localStorage", "Testable and portable"),
       ("Saves on the device", "not server-first", "Offline and private"),
       ("AI through our relay", "not a key in the app", "The key never ships")]
dcs = []
for i, (ch_, alt, why) in enumerate(DEC):
    y = 2.0 + i * 1.2
    b = box(s, 4.85, y, 4.1, 1.05, fill=WHITE, r=0.08, sh=True)
    t_ = text(s, 5.0, y + 0.06, 3.85, 0.95, [[(ch_, {"bold": True, "size": 13})],
                                              [("✕ " + alt, {"size": 10.5, "color": TERRA})],
                                              [("→ " + why, {"size": 10.5, "color": TEAL})]], color=INK, spacing=1)
    dcs.append((b, t_))
# column 3: quality requirements met by the design
text(s, 9.3, 1.6, 3.45, 0.32, "QUALITY BUILT INTO THE DESIGN", size=10.5, bold=True, color=TEAL)
Q = [("wifi", "Offline", "Service worker"), ("lock", "Privacy", "Redacted on device"), ("shield", "Security", "Row-level security"),
     ("history", "Reliability", "Versioned saves"), ("flask", "Testability", "Pure engines"), ("access", "Access", "Keyboard, read aloud")]
qs = []
for i, (ic, hd, how) in enumerate(Q):
    y = 2.0 + i * 0.8
    b = box(s, 9.3, y, 3.45, 0.68, fill=MINT, r=0.2)
    c, pi = icon(s, ic, 9.38, y + 0.07, 0.54, fill=TEAL)
    t_ = text(s, 10.02, y, 2.7, 0.68, [[(hd + "  ", {"bold": True}), (how, {"color": MUTED, "size": 10.5})]], size=12, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    qs.append((b, c, pi, t_))
docref(s, "SDS sections 4–5 and Appendix D")
footer(s)
anim(s, ths, "rise", 0, 180); anim(s, dcs, "rise", 700, 180); anim(s, qs, "fade", 1500, 100)
notes(s, "Speaker: Awais (1:00). Left: the detailed design behind the diagram, all in the SDS: the accounts data model (8 tables in Supabase), "
         "the sequence of one decision from tap to saved evidence, and the save state machine that never silently resets progress. "
         "Middle: four key decisions, each against the alternative we rejected and why. "
         "Right: how the non-functional requirements live in the design, not on top of it. "
         "And the design matches the MVS: what you will see in the demo runs on exactly these layers. The traceability matrix from requirement to component to test is SDS Appendix D.")

# ======================================================================
# v6 TESTING (rubric 3)
# ======================================================================
s = new_slide("v6_test", SAND)
chapter(s, 6, "Testing")
title(s, "Test strategy: seven levels, each with a pass rule", w=10.2)
rubric(s, 3)
LV = [("Static", "TypeScript strict", "0 type errors", "Pass", "today", "ok"),
      ("Unit", "Vitest, 36 files", "Every rule: empty, corrupt, old save, repeat, boundary", "497 / 501", "today", "warn"),
      ("Integration", "Live RLS check, relay stub", "One family can never read another", "Pass", "14 Dec", "ok"),
      ("System", "Playwright, Chrome", "Whole journeys, keyboard only, desktop and phone", "153 / 154", "9 Dec", "ok"),
      ("Accessibility", "axe, WCAG A/AA", "0 serious issues on 15 pages", "28 / 30", "today", "warn"),
      ("Usability", "Peer test, SUS", "SUS score of 70 or more", "Planned", "", "plan"),
      ("Performance", "Mid-range phone", "Step under 50 ms, load under 5 s", "Planned", "", "plan")]
hdr = [("LEVEL", 0.6, 1.75), ("TOOL", 2.4, 2.2), ("PASS RULE", 4.65, 4.6), ("RESULT", 9.35, 1.5), ("RUN", 10.9, 0.9)]
for h_, x, w in hdr:
    text(s, x, 1.6, w, 0.3, h_, size=10, bold=True, color=TEAL)
rws = []
for i, (lv, tool, rule, res, when, st) in enumerate(LV):
    y = 1.95 + i * 0.62
    b = box(s, 0.6, y, 12.13, 0.54, fill=WHITE, r=0.12, sh=True)
    col = {"ok": TEAL, "warn": HONEY, "plan": "9FB8B3"}[st]
    bar = box(s, 0.6, y, 0.08, 0.54, fill=col)
    t1 = text(s, 0.8, y, 1.6, 0.54, lv, size=13, bold=True, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    t2 = text(s, 2.4, y, 2.2, 0.54, tool, size=11, color=MUTED, anchor=MSO_ANCHOR.MIDDLE)
    t3 = text(s, 4.65, y, 4.6, 0.54, rule, size=11, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    rp = pill(s, 9.35, y + 0.1, 1.4, 0.34, res, fill=col, color=WHITE if st != "warn" else INK, size=11)
    t4 = text(s, 10.9, y, 0.9, 0.54, when, size=10, italic=True, color=MUTED, anchor=MSO_ANCHOR.MIDDLE)
    rws.append((b, bar, t1, t2, t3, rp, t4))
foot_ = text(s, 0.6, 6.38, 12.1, 0.5, [[("Open today: ", {"bold": True, "color": TERRA}),
         ("4 unit failures in this week's new story text, 1 contrast issue on the new Teamwork side quests. Both tracked, fixed at the cause.", {})]],
         size=11, color=INK)
docref(s, "Test Report, sections 2–4")
footer(s)
anim(s, rws, "rise", 0, 120); anim(s, [foot_], "fade", 1100)
notes(s, "Speaker: Nafeel (1:00). Seven levels, each with a pass rule written before the run. Static and integration pass. "
         "Unit: 501 tests, 497 pass today; the 4 failures are new story lines added this week that break our own word rules, such as line length. "
         "System: 153 of 154 browser runs passed on 9 December, one skipped by design. Accessibility: run today, 28 of 30 runs pass, 15 pages at two widths; the Teamwork side-quest panel has small text with low contrast, being fixed. "
         "Usability and device performance are planned and marked so. Results, environment and how to reproduce are in the Test Report. "
         "Before presenting: re-run npm test and the browser suite tonight and update the result column.")

# ---------------------------------------------------------------------- traceability + defects
s = new_slide("v6_trace", SAND)
chapter(s, 6, "Testing")
title(s, "Every requirement traced to a test; defects tracked", w=10.2)
rubric(s, 3)
# coverage gauge
cv = box(s, 0.6, 1.65, 3.6, 4.95, fill=DEEP, r=0.05, sh=True)
c1_ = text(s, 0.8, 1.8, 3.2, 0.3, "COVERAGE MATRIX", size=10.5, bold=True, color=HONEY)
c2_ = text(s, 0.8, 2.2, 3.2, 1.0, [[("39", {"size": 46, "bold": True, "font": HEAD}), (" / 40", {"size": 22, "color": "9FB8B3"})]], color=WHITE)
c3_ = text(s, 0.8, 3.2, 3.2, 0.9, "built requirements have a named automated test", size=12.5, color="DCEBE8")
gw = 3.2
g0 = box(s, 0.8, 4.05, gw, 0.22, fill="2B5550", r=0.5)
g1 = box(s, 0.8, 4.05, gw * 39 / 40, 0.22, fill=HONEY, r=0.5)
c4_ = text(s, 0.8, 4.45, 3.2, 1.9, [[("The 40th, ", {"bold": True}), ("content export, is checked by a script.", {})],
                                     [("13 designed requirements get tests when built.", {})]], size=11, color="DCEBE8", spacing=6)
# sample rows of the matrix
text(s, 4.55, 1.65, 4.3, 0.3, "FROM THE MATRIX", size=10.5, bold=True, color=TEAL)
MX = [("FR-TW-2", "No double charge on a repeat", "coral-market.test"),
      ("FR-PATH-2", "Unreadable save kept, never reset", "journey.test"),
      ("FR-SUP-1", "Hint never gives the answer", "asta.spec"),
      ("NFR-SEC-1", "Names and phones redacted", "asta-chat.test"),
      ("NFR-SAF-1", "No real money in story text", "voyage.test"),
      ("NFR-SEC-3", "Families kept apart", "check:rls")]
mx = []
for i, (rid, what, tst) in enumerate(MX):
    y = 2.02 + i * 0.75
    b = box(s, 4.55, y, 4.3, 0.64, fill=WHITE, r=0.12, sh=True)
    rp = pill(s, 4.65, y + 0.15, 1.15, 0.34, rid, fill=TEAL if rid.startswith("FR") else RIVER, size=9.5)
    t_ = text(s, 5.9, y + 0.02, 2.9, 0.62, [[(what, {"bold": True, "size": 11})], [(tst + "  ✓", {"size": 9.5, "color": MUTED})]],
              color=INK, anchor=MSO_ANCHOR.MIDDLE)
    mx.append((b, rp, t_))
# defects
text(s, 9.2, 1.65, 3.55, 0.3, "DEFECTS", size=10.5, bold=True, color=TERRA)
d1 = box(s, 9.2, 2.02, 3.55, 1.55, fill=WHITE, r=0.06, sh=True)
d1t = text(s, 9.35, 2.08, 3.3, 1.45, [[("7", {"size": 30, "bold": True, "font": HEAD, "color": TEAL}), ("  found and fixed", {"size": 13, "bold": True})],
                                      [("each with a regression test, e.g. Asta checks that never ran", {"size": 10.5, "color": MUTED})]], color=INK)
d2 = box(s, 9.2, 3.72, 3.55, 1.55, fill=WHITE, r=0.06, sh=True)
d2t = text(s, 9.35, 3.78, 3.3, 1.45, [[("5", {"size": 30, "bold": True, "font": HEAD, "color": HONEY}), ("  open, tracked", {"size": 13, "bold": True})],
                                      [("4 story-text rule breaks, 1 contrast issue; found by our own tests", {"size": 10.5, "color": MUTED})]], color=INK)
d3 = box(s, 9.2, 5.42, 3.55, 1.18, fill=MINT, r=0.06)
d3t = text(s, 9.35, 5.47, 3.3, 1.1, [[("Rule: ", {"bold": True}), ("a failing test is fixed at its cause, never weakened.", {})]], size=11, color=INK, anchor=MSO_ANCHOR.MIDDLE)
docref(s, "SRS section 4, Test Report sections 5–7")
footer(s)
anim(s, [cv, c1_, c2_, c3_, g0], "fade", 0); anim(s, [g1], "wipe", 400, dur=800); anim(s, [c4_], "fade", 900)
anim(s, mx, "rise", 1100, 120); anim(s, [(d1, d1t), (d2, d2t), (d3, d3t)], "rise", 2000, 200)
notes(s, "Speaker: Nafeel (1:00). Traceability: every built requirement in the SRS names the automated test that proves it; 39 of 40. "
         "The 40th, exporting content, is checked by running its script. Designed requirements get their tests when they are built. "
         "The middle shows real rows, including non-functional ones: redaction, no real money, families kept apart. "
         "Defects: 7 found and fixed during development, each with a regression test, for example desktop-only Asta checks that silently never ran because of a wrong project name. "
         "5 are open and tracked today, all found by our own tests. Full matrix in the SRS test column; cases, defects and known issues in the Test Report.")

# ======================================================================
# v6 MVS AND FEASIBILITY (rubric 4)
# ======================================================================
s = new_slide("v6_mvs", SAND)
chapter(s, 7, "MVS")
title(s, "MVS: one voyage you can play end to end today", w=10.2)
rubric(s, 4)
# islands strip
ISL6 = [("harbor.png", "Market Harbor", "Money in is not profit", 1), ("supply-cove.png", "Supply Cove", "Needs before wants", 1),
        ("storm-rock.png", "Storm Rock", "Save for surprises", 1), ("lenders-quay.png", "Lender's Quay", "Borrowing costs more", 0),
        ("whisper-reef.png", "Whisper Reef", "Check before you trust", 0), (None, "Orchard Isle", "Spread the risk", 0)]
isl = []
for i, (pic, nm, idea, built) in enumerate(ISL6):
    x = 0.6 + i * 2.04
    if pic:
        ph = cover(s, ART(pic), x, 1.6, 1.92, 1.08, r=0.06, sh=True, border=HONEY if built else None)
        if not built:
            set_alpha(box(s, x, 1.6, 1.92, 1.08, fill=WHITE, r=0.06), 45)
    else:
        ph = box(s, x, 1.6, 1.92, 1.08, fill=MIST, line=LINE, r=0.06)
        text(s, 0, 0, 0, 0, "designed", size=10, italic=True, color=MUTED, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=ph)
    nb = box(s, x + 0.08, 1.68, 0.3, 0.3, fill=TEAL if built else "9FB8B3", shape=MSO_SHAPE.OVAL)
    text(s, 0, 0, 0, 0, str(i + 1), size=10, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=nb)
    t_ = text(s, x, 2.73, 1.92, 0.5, [[(nm, {"bold": True, "size": 11.5})], [(idea, {"size": 9.5, "color": MUTED})]], color=INK)
    isl.append((ph, nb, t_))
pb = pill(s, 0.6, 3.3, 6.0, 0.3, "Islands 1–3 playable now", fill=TEAL, size=10)
pd = pill(s, 6.72, 3.3, 6.0, 0.3, "Islands 4–6 painted or designed, next", fill="D9E2E0", color=MUTED, size=10)
# demo path
text(s, 0.6, 3.82, 6.5, 0.3, "THE 4-MINUTE LIVE DEMO", size=10.5, bold=True, color=TEAL)
DEMO = [("04_harbor.png", "Asta meets you in the harbor"), ("06_market_choice.png", "Choose Nia's stock: a real trade-off"),
        ("s_18.png", "See it: takings minus cost = profit"), ("s_21.png", "Asta explains the idea, not the answer"),
        ("16_supply_cove.png", "Gate opens: sail to island 2")]
dm = []
for i, (f, cap) in enumerate(DEMO):
    x = 0.6 + i * 1.62
    pic = cover(s, SHOT(f), x, 4.18, 1.5, 0.95, r=0.05, sh=True)
    nb = box(s, x + 0.05, 4.23, 0.26, 0.26, fill=HONEY, shape=MSO_SHAPE.OVAL)
    text(s, 0, 0, 0, 0, str(i + 1), size=9, bold=True, color=INK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=nb)
    t_ = text(s, x, 5.17, 1.5, 0.55, cap, size=9.5, color=INK)
    dm.append((pic, nb, t_))
# what else ships in the MVS
wb = box(s, 8.85, 3.82, 3.88, 2.05, fill=WHITE, r=0.05, sh=True)
wt = text(s, 9.05, 3.9, 3.5, 1.95, [[("ALSO IN THE MVS", {"bold": True, "size": 10.5, "color": TEAL})],
     [("3 games, 15 levels: ", {"bold": True}), ("wand fair, harbor, garden", {})],
     [("Asta: ", {"bold": True}), ("hints, voice, chat with scripted fallback", {})],
     [("Journey and adult view: ", {"bold": True}), ("summaries only", {})],
     [("Sign-in and consent: ", {"bold": True}), ("Supabase, live", {})],
     [("Works offline, ", {"bold": True}), ("keyboard and phone width", {})]], size=10.5, color=INK, spacing=5)
bk = text(s, 0.6, 5.82, 8.1, 0.5, [[("Backup: ", {"bold": True, "color": TERRA}),
     ("offline build on a USB drive and a recorded run. If anything fails, we play the video, no live debugging.", {})]], size=10.5, color=INK)
docref(s, "Demo script, Project guide section 5")
footer(s)
anim(s, isl, "rise", 0, 100); anim(s, [pb, pd], "fade", 700); anim(s, dm, "rise", 1000, 150); anim(s, [(wb, wt)], "fade", 1900); anim(s, [bk], "fade", 2200)
notes(s, "Speaker: Nafeel (0:45, then 4:00 live demo). The MVS is the money world as one voyage of six islands, one real money idea each. "
         "Islands 1 to 3 are playable end to end today; 4 and 5 are painted, 6 is designed. The demo follows the loop: Asta meets you, you choose Nia's stock, "
         "you see takings minus cost, Asta explains the idea without the answer, and the gate opens to island 2. "
         "The MVS also includes the other two games, Asta, the journey and adult summaries, live sign-in and consent, and offline play. "
         "Backup: offline build and a recorded run. Re-record the video tonight on the current build.")

# ---------------------------------------------------------------------- feasibility + risks
s = new_slide("v6_risk", SAND)
chapter(s, 7, "Feasibility")
title(s, "Feasible: risky parts have a tested fallback", w=10.2)
rubric(s, 4)
RK = [("chat", "AI chat says something unsafe or gives the answer", "High",
       "Checks on device and on the relay, both ways; no server or no consent → scripted help", "asta-chat.test", "Tested, stub"),
      ("db", "Browser storage cleared or a save corrupted", "Med",
       "Bad save kept and recovery offered, never reset; consented cloud sync next", "journey.test", "Tested"),
      ("shield", "Ethics approval comes late", "Med",
       "No child data before approval; peers test first; pilot after approval", "SRS TBD-3", "In review"),
      ("parent", "Three people, a big scope", "Med",
       "MVS cut to islands 1–3; module owners; islands 4–6 reuse one island engine", "Git history", "On track"),
      ("wifi", "Live demo fails on the day", "Low",
       "Offline build on USB plus a recorded run", "Demo script", "Ready"),
      ("mobile", "Slow on low-cost phones", "Med",
       "Pure engines, static app, service worker; measure on a mid-range phone", "NFR-PERF", "Planned")]
for h_, x, w in [("RISK", 0.6, 4.0), ("LEVEL", 4.75, 0.8), ("MITIGATION, FALLBACK", 5.65, 4.45), ("CHECKED BY", 10.15, 1.3), ("STATUS", 11.5, 1.2)]:
    text(s, x, 1.55, w, 0.3, h_, size=10, bold=True, color=TEAL)
rr = []
for i, (ic, risk, lvl, mit, chk, st) in enumerate(RK):
    y = 1.9 + i * 0.7
    b = box(s, 0.6, y, 12.13, 0.62, fill=WHITE, r=0.1, sh=True)
    ci, pi = icon(s, ic, 0.7, y + 0.11, 0.4, fill=TERRA if lvl == "High" else TEAL)
    t1 = text(s, 1.2, y, 3.5, 0.62, risk, size=11, bold=True, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    lp = pill(s, 4.75, y + 0.17, 0.7, 0.28, lvl, fill={"High": TERRA, "Med": HONEY, "Low": "9FB8B3"}[lvl], color=WHITE if lvl != "Med" else INK, size=9.5)
    t2 = text(s, 5.65, y, 4.45, 0.62, mit, size=10, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    t3 = text(s, 10.15, y, 1.3, 0.62, chk, size=9.5, italic=True, color=MUTED, anchor=MSO_ANCHOR.MIDDLE)
    sp = pill(s, 11.5, y + 0.15, 1.15, 0.32, st, fill=TEAL if st in ("Tested", "Ready", "On track") else ("D9E2E0" if st == "Planned" else HONEYL),
              color=WHITE if st in ("Tested", "Ready", "On track") else INK, size=9.5)
    rr.append((b, ci, pi, t1, lp, t2, t3, sp))
FE = [("Technical", "Stack built and running; engines are pure, so Android reuses them"),
      ("Economic", "Free tiers; the AI key is paid per use and only on our relay"),
      ("Schedule", "Islands 4–6 reuse the island engine; see the timeline next"),
      ("Operational", "Web first, offline, no install; works on shared devices")]
fe = []
for i, (h_, d_) in enumerate(FE):
    x = 0.6 + i * 3.06
    b = box(s, x, 6.17, 2.95, 0.72, fill=MINT, r=0.1)
    t_ = text(s, x + 0.1, 6.17, 2.75, 0.72, [[(h_ + "  ", {"bold": True, "color": TEAL}), (d_, {})]], size=9.5, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    fe.append((b, t_))
docref(s, "SDS section 10, Test Report section 7")
footer(s)
anim(s, rr, "rise", 0, 130); anim(s, fe, "fade", 1100, 120)
notes(s, "Speaker: Awais (1:00). Riskiest component: the AI chat with children. It is checked on the device and again on our relay, in both directions, "
         "and without the server or consent it falls back to scripted help; tested against a stub, not yet the live model. "
         "Storage: a bad save is kept and recovery offered, never reset; consented sync is next. Ethics: no child data before approval. "
         "Scope: we cut the MVS to three islands and the rest reuse one island engine. Demo: offline build and recording. Performance on low-cost phones is planned to be measured. "
         "Feasibility in four lines at the bottom; full risk log in SDS section 10.")

# ======================================================================
# v6 PROGRESS AND TEAM (rubric 5)
# ======================================================================
import datetime as _dt
s = new_slide("v6_gantt", SAND)
chapter(s, 8, "Progress")
title(s, "Timeline: planned against done", w=10.2)
rubric(s, 5)
D0, D1 = _dt.date(2026, 10, 1), _dt.date(2027, 6, 1)
GX0, GX1 = 4.35, 12.73
def gx(d):
    return GX0 + (GX1 - GX0) * (d - D0).days / (D1 - D0).days
def dt(m, d):
    return _dt.date(2026 if m >= 10 else 2027, m, d)
# month header
mh = []
for i, (m, nm) in enumerate([(10, "Oct"), (11, "Nov"), (12, "Dec"), (1, "Jan"), (2, "Feb"), (3, "Mar"), (4, "Apr"), (5, "May")]):
    x0 = gx(dt(m, 1)); x1 = gx(dt(m + 1, 1) if m not in (12,) else _dt.date(2027, 1, 1)) if m != 5 else GX1
    b = box(s, x0, 1.52, x1 - x0 - 0.02, 0.28, fill=DEEP if m in (10, 11, 12) else "9FB8B3")
    text(s, 0, 0, 0, 0, nm + (" 2026" if m == 10 else (" 2027" if m == 1 else "")), size=9.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=b)
    mh.append(b)
    if i:
        ln_ = arrow(s, x0 - 0.01, 1.82, x0 - 0.01, 6.18, color="E3DED3", w=0.75, head=False)
G = [("PD proposal, panel corrections", "Team", (10, 1), (10, 26), 1),
     ("Unity prototype, then web app", "S", (10, 17), (11, 23), 1),
     ("Curriculum: 16 missions", "S", (11, 20), (11, 24), 1),
     ("Wand of Good Choices", "S", (10, 18), (11, 30), 1),
     ("Harbor, garden, journey pages", "S", (12, 7), (12, 10), 1),
     ("SRS, SDS, Test Report v1.0", "Team", (11, 25), (12, 9), 1),
     ("Accounts: Supabase, RLS, sign-in", "A", (12, 11), (12, 14), 1),
     ("Asta chat, adaptive, family, weeks", "S", (12, 12), (12, 15), 1),
     ("Sky Archipelago homepage", "N", (12, 15), (12, 16), 1),
     ("Lantern Voyage, islands 1–3", "S", (12, 16), (12, 17), 1),
     ("Fix open tests, axe, SUS, phone timing", "N", (12, 19), (1, 20), 0),
     ("Ethics application and approval", "Team", (1, 5), (2, 28), 0),
     ("Islands 4–6", "S", (1, 4), (2, 15), 0),
     ("Host the relay, live AI test, save sync", "A", (1, 15), (2, 28), 0),
     ("Android app", "Team", (3, 1), (4, 15), 0),
     ("Pilot with learners, after approval", "Team", (4, 1), (5, 20), 0)]
RH = 0.272; gr = []
OWN = {"S": ("Sajjad", TEAL), "A": ("Awais", RIVER), "N": ("Nafeel", TERRA), "Team": ("Team", "5F6B69")}
for i, (lab, own, a_, b_, done) in enumerate(G):
    y = 1.88 + i * RH
    if i % 2 == 0:
        set_alpha(box(s, 0.6, y, GX1 - 0.6, RH, fill=WHITE), 55)
    t_ = text(s, 0.65, y, 3.0, RH, lab, size=9.5, color=INK if done else MUTED, bold=bool(done), anchor=MSO_ANCHOR.MIDDLE)
    nm, col = OWN[own]
    op = pill(s, 3.62, y + 0.04, 0.66, RH - 0.08, nm, fill=col, size=7.5)
    x0, x1 = gx(dt(*a_)), gx(dt(*b_)); x1 = max(x1, x0 + 0.07)
    bar = box(s, x0, y + 0.06, x1 - x0, RH - 0.12, fill=col if done else WHITE, line=None if done else col, r=0.3, lw=1.25)
    if not done:
        bar.line.dash_style = 4
    gr.append((t_, op, bar))
# milestones
ms = []
for d_, lab, col in [(_dt.date(2026, 12, 18), "Mid defence, 18 Dec", HONEY)]:
    x = gx(d_)
    tl = arrow(s, x, 1.2, x, 6.25, color=TERRA, w=2.0, head=False)
    tp = pill(s, x - 0.78, 1.12, 1.56, 0.26, "Today · Mid defence", fill=TERRA, size=8.5)
    ms.append((tl, tp))
# re-plan note and legend
rp = text(s, 0.6, 6.33, 6.2, 0.6, [[("Re-planned: ", {"bold": True, "color": TERRA}),
     ("backend and consent moved to Feb on 9 Dec, then delivered early, 14 Dec. Emotion profile replaced by a task-evidence model (no labels).", {})]],
     size=9.5, color=INK)
lg = []
for i, (lab, fill, ln) in enumerate([("Done", TEAL, None), ("Planned", WHITE, TEAL)]):
    x = 9.2 + i * 1.25
    b = box(s, x, 6.62, 0.36, 0.14, fill=fill, line=ln, r=0.3)
    if ln:
        b.line.dash_style = 4
    lg.append((b, text(s, x + 0.42, 6.55, 0.8, 0.28, lab, size=9, color=INK, anchor=MSO_ANCHOR.MIDDLE)))
docref(s, "SRS section 8 (TBD dates), SDS section 10")
footer(s)
anim(s, mh, "fade", 0); anim(s, gr[:10], "wipe", 300, 90); anim(s, ms, "fade", 1300); anim(s, gr[10:], "wipe", 1600, 120); anim(s, [rp] + lg, "fade", 2400)
notes(s, "Speaker: Sajjad (1:00). Solid bars are done, dashed are planned, each with an owner. October: proposal, panel corrections and a Unity prototype; "
         "we moved to one web codebase in November and built the Wand game and the curriculum. December: the other two games, the SRS, SDS and Test Report, "
         "Awais's accounts with row-level security, the platform features, Nafeel's homepage, and the Lantern Voyage. "
         "After today: fix open tests and run the usability and phone tests, ethics approval, islands 4 to 6, hosting the relay and live AI testing, then Android and a pilot after approval. "
         "Re-plan: on 9 December we moved the backend to February; it was delivered on 14 December.")

# ---------------------------------------------------------------------- team: who built what, from GitHub
s = new_slide("v6_team", SAND)
chapter(s, 8, "Team")
title(s, "Who built what: evidence on GitHub", w=10.2)
rubric(s, 5)
TM = [("SR", "Sajjad Ur Rehman", "460525 · AI and data lead", TEAL, "113",
       ["Game engines, saves, migrations", "Treasurewise, Wand, Teamwork", "Asta chat rules and relay, adaptive next step", "SRS, SDS, Test Report"],
       "Add the Lantern Voyage and island engines"),
      ("MA", "Muhammad Awais Abdullah", "456276 · Backend and accounts", RIVER, "9",
       ["Supabase schema, row-level security", "Edge Functions, live checks", "Parent sign-up, sign-in, consent", "Account test report, check:rls"],
       "Add Supabase accounts schema, RLS policies and app client"),
      ("NM", "Nafeel Mannan", "455323 · Testing and accessibility", TERRA, "4",
       ["Sky Archipelago homepage", "Learner pages in the new look", "Merged pull request #1", "Accessibility run, SUS and phone tests next"],
       "Build the Sky Archipelago homepage")]
tm = []
for i, (ini, nm, role, col, cm, items, ex) in enumerate(TM):
    x = 0.6 + i * 2.75
    b = box(s, x, 1.6, 2.62, 4.25, fill=WHITE, r=0.05, sh=True)
    hd = box(s, x, 1.6, 2.62, 0.1, fill=col)
    av = box(s, x + 0.15, 1.85, 0.62, 0.62, fill=col, shape=MSO_SHAPE.OVAL)
    text(s, 0, 0, 0, 0, ini, size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=av)
    t1 = text(s, x + 0.86, 1.8, 1.72, 0.75, [[(nm, {"bold": True, "size": 11.5})], [(role, {"size": 9, "color": MUTED})]], color=INK, anchor=MSO_ANCHOR.MIDDLE)
    t2 = text(s, x + 0.15, 2.65, 2.35, 0.6, [[(cm, {"size": 26, "bold": True, "font": HEAD, "color": col}), ("  commits", {"size": 11, "color": MUTED})]], color=INK)
    t3 = text(s, x + 0.15, 3.3, 2.35, 1.7, [[("• " + it, {})] for it in items], size=10, color=INK, spacing=3)
    t4 = text(s, x + 0.15, 5.0, 2.35, 0.8, [[("e.g. ", {"bold": True, "color": col}), ("“" + ex + "”", {"italic": True})]], size=9, color=MUTED)
    tm.append((b, hd, av, t1, t2, t3, t4))
# repo evidence panel
rb = box(s, 8.95, 1.6, 3.78, 4.25, fill=DEEP, r=0.05, sh=True)
r1 = text(s, 9.15, 1.72, 3.4, 0.3, "GITHUB · sajjadgill720/knovera", size=10, bold=True, color=HONEY)
r2 = text(s, 9.15, 2.05, 3.4, 0.7, [[("126", {"size": 32, "bold": True, "font": HEAD}), ("  commits since 17 Oct", {"size": 11, "color": "DCEBE8"})]], color=WHITE)
WK = [("Oct", 17), ("", 8), ("", 7), ("", 0), ("Nov", 3), ("", 23), ("", 6), ("", 1), ("Dec", 29), ("", 32)]
bars = []
for i, (lab, n) in enumerate(WK):
    x = 9.2 + i * 0.33; h = 1.2 * n / 32
    if n:
        bars.append(box(s, x, 4.15 - h, 0.24, h, fill=HONEY if i >= 8 else "6FA39B", r=0.2))
    if lab:
        text(s, x - 0.05, 4.18, 0.6, 0.22, lab, size=8.5, color="DCEBE8")
r3 = text(s, 9.15, 2.72, 3.4, 0.25, "commits per week", size=8.5, italic=True, color="9FB8B3")
r4 = text(s, 9.15, 4.5, 3.4, 1.3, [[("Branches: ", {"bold": True}), ("main, unity (prototype), feature branches", {})],
     [("Pull request #1: ", {"bold": True}), ("Sky Archipelago homepage, merged 16 Dec", {})],
     [("Unity branch: ", {"bold": True}), ("October prototype kept as history", {})]], size=9.5, color="DCEBE8", spacing=4)
hn = text(s, 0.6, 6.0, 8.2, 0.6, [[("Honest note: ", {"bold": True, "color": TERRA}),
     ("commit counts are uneven; testing, reviews and survey work are not commits. From January each member owns a module with its own branch and pull requests.", {})]],
     size=9.5, color=INK)
docref(s, "GitHub history, Test Report account section")
footer(s)
anim(s, tm, "rise", 0, 200); anim(s, [rb, r1, r2, r3], "fade", 800); anim(s, bars, "rise", 1000, 50); anim(s, [r4, hn], "fade", 1600)
notes(s, "Each member speaks to their own card (0:20 each). Sajjad: engines, the three games, Asta's rules and relay, and the documents. "
         "Awais: the Supabase accounts, row-level security, Edge Functions with live checks, parent sign-up and sign-in, and the account test report. "
         "Nafeel: the Sky Archipelago homepage and learner pages through pull request number 1, and testing and accessibility, including today's axe run. "
         "Evidence is the GitHub history: 126 commits since 17 October, rising in December. Commit counts are uneven, and we say so; from January each member owns a module with its own pull requests.")

# ======================================================================
# v6 DOCUMENTATION (rubric 6)
# ======================================================================
s = new_slide("v6_docs", SAND)
chapter(s, 9, "Documentation")
title(s, "Documents that grew with the project", w=10.2)
rubric(s, 6)
# covers
cv = []
for i, (f, lab, ver) in enumerate([("SRS.png", "SRS", "v1.0 · IEEE 830"), ("SDS_final_top.png", "SDS", "v1.0 · SEECS template"),
                                   ("Test_Report.png", "Test Report", "v1.0 · 9 Dec")]):
    x = 0.6 + i * 1.72
    pic = cover(s, A("docs", f), x, 1.6, 1.58, 1.95, r=0.03, sh=True, border=LINE, focus=(0.5, 0.18))
    t_ = text(s, x, 3.6, 1.58, 0.5, [[(lab, {"bold": True, "size": 11.5})], [(ver, {"size": 9, "color": MUTED})]], color=INK)
    cv.append((pic, t_))
rv = img(s, A("docs", "SRS_revisions.png"), 0.6, 4.25, w=5.04, sh=True, border=LINE)
rc = text(s, 0.6, 5.95, 5.04, 0.3, "The SRS's own revision history, page 5", size=9, italic=True, color=MUTED)
# version timeline
text(s, 6.0, 1.55, 4.0, 0.3, "VERSION HISTORY", size=10.5, bold=True, color=TEAL)
VH = [("1 Oct", "SRS v0.1", "requirements from the PD proposal"),
      ("26 Oct", "SRS v0.2", "panel corrections: mood scoring removed"),
      ("22 Nov", "Curriculum v2", "16 missions, 32 objectives"),
      ("9 Dec", "SRS, SDS, Test Report v1.0", "traced to code and tests"),
      ("17 Dec", "SDS on SEECS template", "as-built, commit dff9620"),
      ("17 Dec", "Survey forms, 15 replies", "learners and parents")]
vt = []
ax = arrow(s, 6.17, 2.0, 6.17, 5.95, color=TEAL, w=2.0, head=False)
for i, (d_, nm, why) in enumerate(VH):
    y = 1.92 + i * 0.66
    dot = box(s, 6.06, y + 0.1, 0.22, 0.22, fill=HONEY if i >= 3 else TEAL, shape=MSO_SHAPE.OVAL, line=WHITE, lw=1.5)
    t_ = text(s, 6.42, y, 3.4, 0.6, [[(d_ + "  ", {"bold": True, "color": TERRA, "size": 10}), (nm, {"bold": True, "size": 11})],
                                     [(why, {"size": 9.5, "color": MUTED})]], color=INK)
    vt.append((dot, t_))
# living docs and sources
lb = box(s, 9.95, 1.6, 2.78, 2.05, fill=WHITE, r=0.05, sh=True)
lt = text(s, 10.1, 1.68, 2.5, 1.95, [[("LIVE IN THE REPO", {"bold": True, "size": 10, "color": TEAL})],
     [("README, project guide", {})], [("3 game guides", {})], [("Team rules (CLAUDE.md)", {})], [("Art provenance file", {})],
     [("Each feature marked ", {}), ("implemented, designed or human-tested", {"bold": True})]], size=10, color=INK, spacing=3)
sb = box(s, 9.95, 3.8, 2.78, 2.05, fill=DEEP, r=0.05, sh=True)
st_ = text(s, 10.1, 3.88, 2.5, 1.95, [[("SOURCES CITED", {"bold": True, "size": 10, "color": HONEY})],
     [("IEEE 830 · WCAG 2.2", {})], [("UK ICO Children's Code", {})], [("OECD/INFE · CASEL", {})],
     [("Kaiser et al. 2022", {})], [("Barnett and Ceci 2002", {})]], size=10, color="DCEBE8", spacing=3)
docref(s, "fydp/out: SRS, SDS, Test Report")
footer(s)
anim(s, cv, "rise", 0, 150); anim(s, [rv, rc], "fade", 600); anim(s, [ax], "wipe", 900); anim(s, vt, "fade", 1100, 130)
anim(s, [(lb, lt), (sb, st_)], "rise", 2000, 200)
notes(s, "Speaker: Sajjad (0:45). Three formal documents in the SEECS formats: SRS to IEEE 830, SDS on the SEECS template, and a Test Report. "
         "They grew with the project: SRS 0.1 from the PD proposal on 1 October, 0.2 after the panel corrections on 26 October, the curriculum in November, "
         "version 1.0 of all three on 9 December, and the SDS rebuilt on the SEECS template from the as-built code today. "
         "Living documents in the repository are updated in the same change as the code, and every feature says whether it is implemented, designed or human-tested. "
         "Sources include IEEE 830, WCAG 2.2, the Children's Code, OECD/INFE, CASEL, and research on financial education and transfer.")

# ---------------------------------------------------------------- order: title, new slides, thank you
apply_motion()
by_key = {KEYED[int(el.get("id"))]: el for el in list(lst) if int(el.get("id")) in KEYED}
for key, el in by_key.items():
    if key not in KEEP:
        prs.part.drop_rel(el.rId)
        lst.remove(el)
for key in KEEP:                      # kept slides in story order, then the thank-you slide
    lst.remove(by_key[key]); lst.append(by_key[key])
lst.remove(thanks_id)
lst.append(thanks_id)
for pos, el in enumerate(lst, start=1):           # page numbers follow the final slide order
    box_ = NUMBOX.get(int(el.get("id")))
    if box_ is not None:
        box_.text_frame.paragraphs[0].runs[0].text = str(pos)
if PREVIEW:
    OUT = os.path.join(ROOT, "fydp", "out", "preview.pptx")
try:
    prs.save(OUT)
except PermissionError:                  # the file is open in PowerPoint: save beside it
    import time
    OUT = OUT.replace(".pptx", time.strftime("_%H%M.pptx")); prs.save(OUT)
print("saved", OUT, "slides:", len(prs.slides))
