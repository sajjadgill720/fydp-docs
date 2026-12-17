# Knovera FYDP Mid Defence deck generator (python-pptx + raw OOXML for animations)
import copy, os, sys
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.oxml.ns import qn
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
P = lambda *a: os.path.join(HERE, *a)
OUT = sys.argv[1] if len(sys.argv) > 1 else P("Knovera_Mid_Defence.pptx")

# ---------- palette (from Asta's cloak and the sunlit-village art) ----------
DEEP = "123B37"; TEAL = "1F6F66"; TEAL2 = "2E8C80"; MINT = "E4F1EE"; MIST = "F4F8F7"
HONEY = "E9A23B"; HONEYL = "FCEBC8"; TERRA = "C2563B"; TERRAL = "F8DED6"
RIVER = "2F7FA0"; RIVERL = "DCEDF4"; PLUM = "6B4C8A"; PLUML = "ECE5F3"
INK = "18302D"; MUTED = "56706B"; WHITE = "FFFFFF"; LINE = "C9DAD6"
HEAD = "Georgia"; BODY = "Segoe UI"

prs = Presentation()
prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
SW, SH = 13.333, 7.5

def rgb(h): return RGBColor.from_string(h)

# ---------- low-level helpers ----------
def set_alpha(shape, alpha):  # alpha 0..100 (opacity %)
    sp = shape.fill._xPr.find(qn("a:solidFill"))
    clr = sp[0]
    a = etree.SubElement(clr, qn("a:alpha")); a.set("val", str(int(alpha * 1000)))

def shadow(shape, blur=10, dist=3, alpha=18):
    spPr = shape._element.spPr
    eff = etree.SubElement(spPr, qn("a:effectLst"))
    sh = etree.SubElement(eff, qn("a:outerShdw"), blurRad=str(int(blur * 12700)), dist=str(int(dist * 12700)),
                          dir="5400000", algn="t", rotWithShape="0")
    c = etree.SubElement(sh, qn("a:srgbClr"), val="000000"); etree.SubElement(c, qn("a:alpha"), val=str(alpha * 1000))

def box(s, x, y, w, h, fill=WHITE, line=None, r=None, shape=None, lw=1.0, alpha=None, sh=False, name=None):
    kind = shape or (MSO_SHAPE.ROUNDED_RECTANGLE if r is not None else MSO_SHAPE.RECTANGLE)
    b = s.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    if r is not None and kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        b.adjustments[0] = r
    if fill is None:
        b.fill.background()
    else:
        b.fill.solid(); b.fill.fore_color.rgb = rgb(fill)
        if alpha is not None: set_alpha(b, alpha)
    if line: b.line.color.rgb = rgb(line); b.line.width = Pt(lw)
    else: b.line.fill.background()
    if sh: shadow(b)
    if name: b.name = name
    b.text_frame.text = ""
    return b

def para_fmt(p, size, color, bold, font, align, italic=False):
    p.alignment = align
    for r in p.runs:
        r.font.size = Pt(size); r.font.color.rgb = rgb(color); r.font.bold = bold
        r.font.name = font; r.font.italic = italic

def text(s, x, y, w, h, content, size=14, color=INK, bold=False, font=BODY, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, italic=False, margin=0, spacing=None, shape=None, name=None):
    """content: str | list of paragraphs; paragraph = str | list of runs (text, {opts})"""
    tb = shape if shape is not None else s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(margin); tf.margin_top = tf.margin_bottom = Inches(margin * 0.6)
    tf.vertical_anchor = anchor
    paras = content if isinstance(content, list) else [content]
    for i, pc in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if spacing: p.space_after = Pt(spacing)
        runs = pc if isinstance(pc, list) else [(pc, {})]
        for rt, o in runs:
            r = p.add_run(); r.text = rt
            f = r.font; f.size = Pt(o.get("size", size)); f.color.rgb = rgb(o.get("color", color))
            f.bold = o.get("bold", bold); f.italic = o.get("italic", italic); f.name = o.get("font", font)
    if name: tb.name = name
    return tb

def img(s, path, x, y, w=None, h=None, name=None):
    pic = s.shapes.add_picture(path, Inches(x), Inches(y), Inches(w) if w else None, Inches(h) if h else None)
    if name: pic.name = name
    return pic

def img_cover(s, path, x, y, w, h):
    """picture cropped to fill the box (object-fit: cover)"""
    from PIL import Image
    iw, ih = Image.open(path).size
    pic = s.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
    ar_box, ar_img = w / h, iw / ih
    if ar_img > ar_box:
        c = (1 - ar_box / ar_img) / 2; pic.crop_left = c; pic.crop_right = c
    else:
        c = (1 - ar_img / ar_box) / 2; pic.crop_top = c; pic.crop_bottom = c
    return pic

def icon(s, key, x, y, d, fill=TEAL, col="w", ring=None):
    c = box(s, x, y, d, d, fill=fill, shape=MSO_SHAPE.OVAL, line=ring, lw=2 if ring else 1)
    pad = d * 0.24
    p = img(s, P("icons", f"{key}_{col}.png"), x + pad, y + pad, d - 2 * pad, d - 2 * pad)
    return c, p

def pill(s, x, y, w, h, label, fill=TEAL, color=WHITE, size=11, bold=True, line=None):
    b = box(s, x, y, w, h, fill=fill, r=0.5, line=line)
    text(s, 0, 0, 0, 0, label, size=size, color=color, bold=bold, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE, shape=b)
    return b

def arrow(s, x1, y1, x2, y2, color=MUTED, w=1.75, head=True, dash=False):
    c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = rgb(color); c.line.width = Pt(w)
    ln = c.line._get_or_add_ln()
    if dash:
        etree.SubElement(ln, qn("a:prstDash"), val="dash")
    if head:
        etree.SubElement(ln, qn("a:tailEnd"), type="triangle", w="med", len="med")
    return c

# ---------- animation + transition engine ----------
ANIMS = {}   # slide -> list of (shape, kind, delay_ms, dur)
def anim(s, shapes, kind="fade", delay=0, step=0, dur=500):
    if not isinstance(shapes, (list, tuple)): shapes = [shapes]
    lst = ANIMS.setdefault(s.slide_id, [])
    for i, sh in enumerate(shapes):
        if isinstance(sh, tuple):
            for sub in sh: lst.append((sub, kind, delay + i * step, dur))
        else:
            lst.append((sh, kind, delay + i * step, dur))

TRANS = {}
def transition(s, kind="fade"): TRANS[s.slide_id] = kind

def _effect_xml(spid, kind, delay, dur, ids):
    n = lambda: str(next(ids))
    vis = (f'<p:set><p:cBhvr><p:cTn id="{n()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
           f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>'
           f'</p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>')
    def prop(attr, frm, to):
        return (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{n()}" dur="{dur}" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr>'
                f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="{frm}"/></p:val></p:tav>'
                f'<p:tav tm="100000"><p:val><p:strVal val="{to}"/></p:val></p:tav></p:tavLst></p:anim>')
    def filt(f):
        return (f'<p:animEffect transition="in" filter="{f}"><p:cBhvr><p:cTn id="{n()}" dur="{dur}"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>')
    if kind == "fade":
        preset, sub, body = 10, 0, vis + filt("fade")
    elif kind == "rise":
        preset, sub, body = 42, 0, vis + filt("fade") + prop("ppt_x", "#ppt_x", "#ppt_x") + prop("ppt_y", "#ppt_y+.06", "#ppt_y")
    elif kind == "zoom":
        preset, sub, body = 53, 16, vis + prop("ppt_w", "0", "#ppt_w") + prop("ppt_h", "0", "#ppt_h") + filt("fade")
    elif kind == "wipe":
        preset, sub, body = 22, 8, vis + filt("wipe(left)")
    elif kind == "wipedown":
        preset, sub, body = 22, 1, vis + filt("wipe(up)")
    else:
        raise ValueError(kind)
    outer = n()
    return (f'<p:par><p:cTn id="{outer}" presetID="{preset}" presetClass="entr" presetSubtype="{sub}" fill="hold" '
            f'nodeType="withEffect"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>{body}'
            f'</p:childTnLst></p:cTn></p:par>')

NS = ('xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"')

def apply_motion():
    for s in prs.slides:
        el = s._element
        kind = TRANS.get(s.slide_id, "fade")
        tx = etree.fromstring(f'<p:transition {NS} spd="med"><p:{kind}/></p:transition>')
        el.append(tx)
        effs = ANIMS.get(s.slide_id)
        if not effs: continue
        def gen():
            i = 5
            while True: yield i; i += 1
        ids = gen()
        inner = "".join(_effect_xml(sh.shape_id, k, d, du, ids) for sh, k, d, du in effs)
        timing = (f'<p:timing {NS}><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
                  f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
                  f'<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>'
                  f'<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
                  f'{inner}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
                  f'</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
                  f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
                  f'</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>')
        el.append(etree.fromstring(timing))

# ---------- slide chrome ----------
RUBRIC = {1: ("1", "Requirements specification", "GA-3", TERRA),
          2: ("2", "Architecture & system design", "GA-4", TEAL),
          3: ("3", "Test strategy & traceability", "GA-4", RIVER),
          4: ("4", "MVS & technical feasibility", "GA-4", HONEY),
          5: ("5", "Progress & individual contribution", "GA-6", PLUM),
          6: ("6", "Technical documentation", "GA-7", DEEP)}
COUNTER = [0]

def new_slide(bg=WHITE):
    s = prs.slides.add_slide(BLANK)
    s.background.fill.solid(); s.background.fill.fore_color.rgb = rgb(bg)
    return s

def chrome(s, title, kicker=None, crit=None, dark=False):
    COUNTER[0] += 1
    tcol = WHITE if dark else INK
    if kicker:
        text(s, 0.6, 0.38, 8.5, 0.3, kicker.upper(), size=11, bold=True,
             color=HONEY if dark else TEAL, font=BODY)
    t = text(s, 0.6, 0.66, 9.3, 0.8, title, size=30, color=tcol, font=HEAD)
    if crit:
        n, name, ga, col = RUBRIC[crit]
        p = box(s, 10.05, 0.42, 2.7, 0.46, fill=col, r=0.5)
        short = {1: "Requirements", 2: "Architecture", 3: "Testing", 4: "MVS", 5: "Progress", 6: "Documentation"}[crit]
        text(s, 0, 0, 0, 0, [[(f"Rubric {n}  ", {"bold": True}), (f"{short} · {ga}", {})]],
             size=10, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=p)
    text(s, 0.6, 7.08, 6, 0.25, "Knovera · FYDP Mid Defence · 18 Dec 2026", size=9,
         color="9FB8B3" if dark else "8AA19C")
    text(s, 12.1, 7.08, 0.65, 0.25, str(len(prs.slides)), size=9, color="9FB8B3" if dark else "8AA19C",
         align=PP_ALIGN.RIGHT)
    return t

def notes(s, t): s.notes_slide.notes_text_frame.text = t

# ======================================================================
# 1. TITLE
# ======================================================================
s = new_slide(DEEP); transition(s, "fade")
bgp = img_cover(s, P("img", "home_world.png"), 0, 0, SW, SH)
veil = box(s, 0, 0, 7.6, SH, fill=DEEP, alpha=88)
veil2 = box(s, 7.6, 0, SW - 7.6, SH, fill=DEEP, alpha=25)
k = text(s, 0.75, 1.0, 6.5, 0.35, "FINAL YEAR DESIGN PROJECT · MID DEFENCE", size=12, bold=True, color=HONEY)
t = text(s, 0.75, 1.45, 6.6, 1.3, "Knovera", size=66, color=WHITE, font=HEAD)
st = text(s, 0.75, 2.75, 6.4, 1.0, "Practising money and people decisions through story games, so young learners choose well in situations they have never seen",
          size=17, color="DCEBE7")
chips = []
for i, (lbl, c) in enumerate([("3 games · 15 levels", HONEY), ("410 unit tests pass", TEAL2), ("Pretend money only", TERRA)]):
    chips.append(pill(s, 0.75 + i * 2.15, 4.05, 2.0, 0.42, lbl, fill=c, size=11))
team = text(s, 0.75, 4.85, 6.6, 1.4, [
    [("Sajjad Ur Rehman ", {"bold": True}), ("460525    ", {"color": "A9C6C0"}),
     ("Muhammad Awais Abdullah ", {"bold": True}), ("456276", {"color": "A9C6C0"})],
    [("Nafeel Mannan ", {"bold": True}), ("455323", {"color": "A9C6C0"})],
    [("Advisor: Dr. Farzana Jabeen  ·  Co-Advisor: Dr. Tahira Leshari", {"color": "DCEBE7"})],
    [("NUST SEECS · Department of Computing · 18 December 2026", {"color": "A9C6C0", "size": 12})],
], size=14, color=WHITE, spacing=4)
asta = img(s, P("av", "asta0.png"), 9.2, 1.6, h=5.4)
bubble = box(s, 7.9, 0.95, 3.0, 0.95, fill=WHITE, r=0.3, sh=True)
text(s, 0, 0, 0, 0, [[("Hi, I'm Asta.", {"bold": True, "color": TEAL})], "I explain, I never give the answer."],
     size=12, color=INK, shape=bubble, margin=0.12, anchor=MSO_ANCHOR.MIDDLE)
anim(s, [veil], "fade", 0, dur=600)
anim(s, [k, t], "rise", 200, 200)
anim(s, [st], "fade", 700)
anim(s, chips, "zoom", 1000, 150)
anim(s, [team], "fade", 1500)
anim(s, [asta], "rise", 600, dur=800)
anim(s, [bubble], "zoom", 1600)
notes(s, "Speaker: Sajjad (0:20). Introduce the team and the one-line promise. Asta is our original guide character.")

# ======================================================================
# 2. PROBLEM -> ANSWER
# ======================================================================
s = new_slide(WHITE)
chrome(s, "Knowing about saving is not choosing well", "The problem")
cards = []
probs = [("coins", TERRA, TERRAL, "Money decisions come early",
          "Children share, save and spend (game purchases, family needs) with no safe place to practise."),
         ("book", RIVER, RIVERL, "Lessons stop at definitions",
          "Classroom programmes teach the words. A new price, fee or deadline still catches learners out."),
         ("hands", PLUM, PLUML, "People are inside money choices",
          "Listening, pausing, asking for help and repairing a promise are actions, not scores.")]
for i, (ic, c, cl, h, b) in enumerate(probs):
    y = 1.75 + i * 1.6
    card = box(s, 0.6, y, 6.3, 1.38, fill=cl, r=0.14)
    ci = icon(s, ic, 0.85, y + 0.3, 0.78, fill=c)
    tt = text(s, 1.85, y + 0.22, 4.85, 1.0, [[(h, {"bold": True, "size": 16})], b], size=13, color=INK, spacing=3)
    cards.append((card, ci[0], ci[1], tt))
ans = box(s, 7.35, 1.75, 5.4, 4.58, fill=DEEP, r=0.08)
lr = img(s, P("av", "learner.png"), 7.7, 2.05, 1.25, 1.25)
at = text(s, 9.15, 2.1, 3.4, 1.2, [[("Our answer", {"color": HONEY, "bold": True, "size": 12})],
                                   [("Practise, then transfer", {"font": HEAD, "size": 22})]], color=WHITE)
ab = text(s, 7.7, 3.55, 4.8, 2.6, [
    "Short story games: a real decision, a visible consequence, and a guide who explains without giving the answer.",
    [("Transfer: ", {"bold": True, "color": HONEY}),
     ("the same people return with one changed fact, so yesterday's right choice can be wrong today.", {})],
    [("Evidence: ", {"bold": True, "color": HONEY}),
     ("first try, retries, help used, repairs and new-situation answers are kept apart.", {})]],
    size=14, color="E3F0ED", spacing=8)
anim(s, cards, "rise", 100, 250)
anim(s, [ans], "fade", 900); anim(s, [lr], "zoom", 1100); anim(s, [at, ab], "fade", 1300, 200)
notes(s, "Speaker: Sajjad (0:50). The gap is practice and transfer. Product direction (owner decision 14 Dec): inclusive, adaptive, Asta chat, active weeks and nudges, family learning.")

# ======================================================================
# 3. LEARNING LOOP
# ======================================================================
s = new_slide(MIST)
chrome(s, "Every activity follows one learning loop", "Method")
import math
cx, cy, R = 4.4, 4.3, 2.05
steps = [("Story", "book", TEAL), ("Real decision", "balance", TERRA), ("Visible consequence", "eyeo", RIVER),
         ("Asta explains", "chat", PLUM), ("Optional reflection", "heart", HONEY), ("Next level", "route", TEAL2)]
ring = box(s, cx - R, cy - R, 2 * R, 2 * R, fill=None, line=LINE, shape=MSO_SHAPE.OVAL, lw=2.5)
nodes = []
for i, (lbl, ic, c) in enumerate(steps):
    a = -math.pi / 2 + i * 2 * math.pi / 6
    x, y = cx + R * math.cos(a), cy + R * math.sin(a)
    ci = icon(s, ic, x - 0.42, y - 0.42, 0.84, fill=c, ring=WHITE)
    left_side = math.cos(a) < -0.2
    tx = x - 2.1 if left_side else x + 0.55
    lt = text(s, tx, y - 0.2, 1.6, 0.45, lbl, size=14, bold=True, color=INK,
              align=PP_ALIGN.RIGHT if left_side else PP_ALIGN.LEFT)
    nodes.append((ci[0], ci[1], lt))
am = img(s, P("av", "asta2.png"), cx - 0.85, cy - 1.05, h=2.1)
side = box(s, 8.6, 1.65, 4.15, 4.95, fill=WHITE, r=0.06, sh=True)
sd = text(s, 8.85, 1.85, 3.7, 4.6, [
    [("Why this loop", {"font": HEAD, "size": 20, "color": TEAL})],
    [("Decision first. ", {"bold": True}), ("The learner commits before any explanation.", {})],
    [("Consequence is visible. ", {"bold": True}), ("The harbor, garden or fair changes on screen.", {})],
    [("Asta never gives the bare answer. ", {"bold": True}), ("Hint ladder: nudge → worked example on other numbers → walkthrough.", {})],
    [("Reflection is optional and private. ", {"bold": True}), ("Never scored, never shown to adults.", {})],
    [("Transfer by design. ", {"bold": True}), ("Amounts, constraints and characters vary, e.g. growersBudget in Treasurewise.", {})]],
    size=13, color=INK, spacing=9)
anim(s, [ring], "fade", 0); anim(s, [am], "zoom", 200)
anim(s, nodes, "zoom", 500, 300)
anim(s, [side], "fade", 2400); anim(s, [sd], "fade", 2500)
notes(s, "Speaker: Sajjad (0:50). One loop across all three games. Transfer is the research angle: the same choice can be right once and wrong next time.")

# ======================================================================
# 4. AGENDA mapped to rubric
# ======================================================================
s = new_slide(WHITE)
chrome(s, "Today's defence follows your six rubric criteria", "Agenda")
ag = []
slides_of = {1: "Slides 5–8", 2: "Slides 9–13 · click-through architecture", 3: "Slides 14–17",
             4: "Slides 18–20 · live demo", 5: "Slides 21–22", 6: "Slide 23"}
claims = {1: "Measurable, prioritised, stakeholder-derived, constraints validated, change log since PD",
          2: "Layered design, every FR mapped to a component, decisions vs alternatives, NFRs in the design",
          3: "Test levels, cases linked to IDs, NFR tests executed, coverage matrix, defects fixed",
          4: "Core use case end to end on real input, riskiest parts working, fallbacks tested",
          5: "Dated milestones, planned vs done, re-planning with contingencies, contribution evidence",
          6: "SRS, SDS, test report and guides with one vocabulary and version history"}
for i in range(6):
    n, name, ga, col = RUBRIC[i + 1]
    x = 0.6 + (i % 3) * 4.1; y = 1.75 + (i // 3) * 2.55
    c = box(s, x, y, 3.85, 2.3, fill=MIST, r=0.08)
    num = box(s, x + 0.25, y + 0.25, 0.62, 0.62, fill=col, shape=MSO_SHAPE.OVAL)
    text(s, 0, 0, 0, 0, n, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=num, font=HEAD)
    tt = text(s, x + 1.05, y + 0.22, 2.65, 0.75, [[(name, {"bold": True, "size": 15})], [(ga + " · " + slides_of[i + 1], {"size": 10, "color": MUTED})]], color=INK)
    tb = text(s, x + 0.25, y + 1.1, 3.4, 1.1, claims[i + 1], size=12, color=INK)
    ag.append((c, num, tt, tb))
anim(s, ag, "rise", 0, 180)
notes(s, "Each section opens with the rubric tag in the top-right corner, so examiners can mark as we go.")

# ======================================================================
# 5. STAKEHOLDERS -> REQUIREMENTS (Rubric 1)
# ======================================================================
s = new_slide(WHITE)
chrome(s, "Requirements come from four stakeholder groups", "Who we build for", crit=1)
sk = [("learner", "Learner", TEAL, MINT, "Primary",
       [("Help me, don't tell me the answer", "FR-SUP-1, FR-WAND-2"),
        ("I play on a shared phone with little data", "NFR-PERF-3, UI-6"),
        ("Mistakes should be safe", "NFR-SAF-2")]),
      ("parent", "Parent / guardian", HONEY, HONEYL, "Secondary",
       [("Show progress, not my child's private words", "FR-ADU-2, BR-2"),
        ("I decide who signs in and consents", "FR-ACC-1, FR-CON-1"),
        ("No real money, no ads", "NFR-SAF-1, BR-5")]),
      ("teacher", "Teacher", RIVER, RIVERL, "Secondary",
       [("One-minute view of what each learner did", "FR-ADU-3"),
        ("Assign the next encounter", "FR-ADU-4"),
        ("First try kept apart from help", "FR-SUP-2")]),
      ("family", "Family", TERRA, TERRAL, "Secondary",
       [("Play together on one device", "FR-FAM-1"),
        ("Never ask about our income or home", "FR-FAM-2"),
        ("Fit households like ours", "FR-FAM-4")])]
grp = []
for i, (av, name, c, cl, imp, needs) in enumerate(sk):
    x = 0.6 + i * 3.1
    card = box(s, x, 1.7, 2.9, 4.65, fill=cl, r=0.06)
    a = img(s, P("av", f"{av}.png"), x + 0.85, 1.9, 1.2, 1.2)
    nm = text(s, x + 0.15, 3.15, 2.6, 0.6, [[(name, {"bold": True, "size": 16})], [(imp + " user", {"size": 10, "color": MUTED})]],
              color=INK, align=PP_ALIGN.CENTER)
    rows = []
    for j, (need, ids) in enumerate(needs):
        yy = 3.9 + j * 0.8
        rows.append(text(s, x + 0.2, yy, 2.55, 0.75, [[("“" + need + "”", {"italic": True, "size": 12})],
                                                    [("→ " + ids, {"bold": True, "size": 11, "color": c})]], color=INK))
    grp.append((card, a, nm) + tuple(rows))
src = text(s, 0.6, 6.48, 12.1, 0.5, [[("Sources of input: ", {"bold": True}),
    ("PD committee corrections (26 Oct) · advisor reviews · teacher-pilot facilitator sheet · owner product decision (14 Dec). "
     "Interviews with children wait for ethics approval, so needs are stated by adults on their behalf.", {})]], size=11, color=MUTED)
anim(s, grp, "rise", 0, 250); anim(s, [src], "fade", 1200)
notes(s, "Rubric 1, 'Very good': requirements derived from stakeholder input. Be honest that we have not interviewed children yet (ethics).")

# ======================================================================
# 6. FUNCTIONAL REQUIREMENTS CATALOGUE
# ======================================================================
s = new_slide(WHITE)
chrome(s, "16 functional features, each with IDs and a status", "SRS v1.1 · functional", crit=1)
FR = [("Onboarding & profile", "FR-ONB-1…3", "H", "3/3", "Nickname and motion setting only"),
      ("Learner path (Today, Map, Journey)", "FR-PATH-1…5", "H", "5/5", "Read-only from the game saves"),
      ("Wand of Good Choices", "FR-WAND-1…6", "H", "6/6", "Keepers, lessons, real-time duel"),
      ("Treasurewise harbor", "FR-TW-1…7", "H", "7/7", "Maths and reasoning judged apart"),
      ("A Little Teamwork", "FR-TM-1…5", "H", "5/5", "Ask before you plan; repair"),
      ("Transfer variants", "FR-TR-1…3", "H", "3/3", "One changed fact changes the fit"),
      ("Saves & recovery", "FR-SAVE-1…4", "H", "4/4", "Versioned, migrated, never reset"),
      ("Guided support", "FR-SUP-1…3", "H", "3/3", "Hints never contain the answer"),
      ("Adult workspace", "FR-ADU-1…5", "M", "5/5", "Summaries only, behind a PIN"),
      ("Adaptive next step", "FR-ADP-1…3", "H", "3/3", "Rules plus a one-sentence reason"),
      ("Asta chat", "FR-CHAT-1…5", "M", "5/5*", "*Live model run pending"),
      ("Accounts & consent", "FR-ACC-1…4, FR-CON-1…5", "H", "6/9", "Sync outbox and deletion designed"),
      ("Learner model", "FR-LM-1…4", "M", "4/4*", "*Synthetic learners only"),
      ("Active weeks & nudges", "FR-MOT-1…3", "M", "3/3", "No broken streaks, ever"),
      ("Family play", "FR-FAM-1…4", "M", "4/4", "Pass-and-play, own save"),
      ("Sourced parent tips", "FR-TIP-1…3", "L", "0/3", "Designed for the final release")]
rows, cols = len(FR) + 1, 5
tbl = s.shapes.add_table(rows, cols, Inches(0.6), Inches(1.6), Inches(12.15), Inches(5.3)).table
widths = [3.45, 2.9, 0.75, 1.05, 4.0]
for i, w in enumerate(widths): tbl.columns[i].width = Inches(w)
hdr = ["Feature", "Requirement IDs", "Priority", "Built", "Note"]
def cell(c, t, size=11, bold=False, color=INK, fill=None, align=PP_ALIGN.LEFT):
    c.text = ""; tf = c.text_frame; p = tf.paragraphs[0]; r = p.add_run(); r.text = t
    r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = rgb(color); r.font.name = BODY; p.alignment = align
    c.margin_left = c.margin_right = Inches(0.08); c.margin_top = c.margin_bottom = Inches(0.03)
    c.vertical_anchor = MSO_ANCHOR.MIDDLE
    if fill: c.fill.solid(); c.fill.fore_color.rgb = rgb(fill)
for j, h in enumerate(hdr): cell(tbl.cell(0, j), h, 11, True, WHITE, TEAL)
for i, (f, ids, pr, bl, nt) in enumerate(FR, start=1):
    z = MIST if i % 2 else WHITE
    cell(tbl.cell(i, 0), f, 11, True, INK, z); cell(tbl.cell(i, 1), ids, 10.5, False, TEAL, z)
    cell(tbl.cell(i, 2), pr, 11, True, {"H": TERRA, "M": HONEY, "L": MUTED}[pr], z, PP_ALIGN.CENTER)
    done = bl.split("/")[0] == bl.split("/")[1].rstrip("*")
    cell(tbl.cell(i, 3), bl, 11, True, "2E7D4F" if done else (TERRA if bl.startswith("0") else HONEY), z, PP_ALIGN.CENTER)
    cell(tbl.cell(i, 4), nt, 10.5, False, MUTED, z)
for r_ in range(rows): tbl.rows[r_].height = Inches(0.3)
gf = s.shapes[-1]
anim(s, [gf], "wipedown", 0, dur=900)
notes(s, "Status = implemented and covered by an automated test. IDs from SRS v1.0 (9 Dec) plus the v1.1 additions for the 14 Dec product direction (ADP, CHAT, ACC, MOT, FAM). H = needed for the MVS.")

# ======================================================================
# 7. NFRs measurable
# ======================================================================
s = new_slide(MIST)
chrome(s, "Non-functional requirements, measured", "SRS v1.1 · non-functional", crit=1)
NFR = [("bolt", "NFR-PERF-1", "H", "Engine transition < 50 ms", "Met at unit level · phone timing pending", "ok"),
       ("wifi", "NFR-PERF-3", "H", "Every route works offline after first load", "Met · service worker, network off in Chrome", "ok"),
       ("mobile", "NFR-PERF-4", "M", "Treasurewise page weight; first load < 5 s on 4G", "14.6 MB → 2.3 MB · 13 s at 400 kbit/s", "part"),
       ("access", "NFR-A11Y-1", "H", "0 serious WCAG 2.1 A/AA violations", "Met · axe on 14 pages × 2 widths", "ok"),
       ("lock", "NFR-SEC-1", "H", "No identifiers, mood or free text in logs", "Met · chat text never stored", "ok"),
       ("heart", "NFR-SAF-2", "H", "No streak loss, countdowns or guilt wording", "Met · test fails pressure words", "ok"),
       ("sync", "NFR-REL-1", "H", "0 lost saves across migration and corruption", "Met · v1→v3 and corrupt-read tests", "ok"),
       ("users", "NFR-USE-1", "M", "SUS ≥ 70 in a peer usability test", "Pending · TBD-5", "todo")]
cs = []
for i, (ic, idn, pr, req, cur, st_) in enumerate(NFR):
    x = 0.6 + (i % 2) * 6.15; y = 1.65 + (i // 2) * 1.3
    c = box(s, x, y, 5.95, 1.12, fill=WHITE, r=0.1)
    if ic == "bolt": ic = "chart"
    ci = icon(s, ic, x + 0.2, y + 0.2, 0.72, fill={"ok": TEAL, "part": HONEY, "todo": MUTED}[st_])
    tt = text(s, x + 1.1, y + 0.13, 3.55, 0.95, [[(idn + "  ", {"bold": True, "color": TEAL, "size": 11}), (pr, {"bold": True, "color": TERRA, "size": 11})],
                                               [(req, {"bold": True, "size": 13})], [(cur, {"size": 11, "color": MUTED})]], color=INK)
    lab = {"ok": ("Met", "2E7D4F"), "part": ("Partly", HONEY), "todo": ("Pending", MUTED)}[st_]
    pl = pill(s, x + 4.75, y + 0.36, 1.0, 0.38, lab[0], fill=lab[1], size=10)
    cs.append((c, ci[0], ci[1], tt, pl))
anim(s, cs, "rise", 0, 140)
notes(s, "Be explicit about the two not met: first load on a slow network (13 s, next step is splitting the bundle per game) and SUS (not run yet).")

# ======================================================================
# 8. CONSTRAINTS validated + change log
# ======================================================================
s = new_slide(WHITE)
chrome(s, "Constraints validated by tests; changes logged", "Security · privacy · ethics", crit=1)
CON = [("coins", "No real money anywhere", "Content linter fails real currency; shells, stars, tokens only"),
       ("eye", "Nickname only; no photos, location or mood", "Onboarding spec; chat strips names, phones, addresses, schools"),
       ("lock", "Parents never read a child's saves or reflections", "check:rls 23/23 against the live Supabase project"),
       ("server", "API key stays on the server", "Relay holds it; the app bundle has none"),
       ("brain", "No personality, IQ, EQ or mood scores", "Learner model outputs only 'may need support'"),
       ("flask", "No real-child study before ethics approval", "Learner model trained on simulated learners only")]
cl = []
for i, (ic, h, v) in enumerate(CON):
    y = 1.65 + i * 0.86
    ci = icon(s, ic, 0.6, y + 0.04, 0.62, fill=TERRA)
    tt = text(s, 1.4, y, 5.6, 0.8, [[(h, {"bold": True, "size": 14})], [("Validated: " + v, {"size": 11, "color": MUTED})]], color=INK)
    cl.append((ci[0], ci[1], tt))
logbg = box(s, 7.45, 1.6, 5.3, 5.3, fill=MIST, r=0.05)
lt = text(s, 7.75, 1.78, 4.8, 0.4, "Change log since PD", size=18, color=TEAL, font=HEAD)
LOG = [("01 Oct", "v0.1", "Requirements as in the PD proposal"),
       ("26 Oct", "v0.2", "PD corrections: audience fixed, mood monitoring and personality scoring removed"),
       ("09 Dec", "v1.0", "Full SRS; every requirement traced to code and a test"),
       ("13 Dec", "v1.0a", "Accounts, consent and RLS built (was milestone M2)"),
       ("14 Dec", "v1.1", "Owner decision: Asta chat, active weeks and nudges, family play, adaptive engine"),
       ("15 Dec", "v1.1a", "Everyday choices; 'A new day' version 2 answers")]
line_ = box(s, 8.02, 2.4, 0.04, 4.2, fill=LINE)
lg = []
for i, (d, v, w) in enumerate(LOG):
    y = 2.3 + i * 0.72
    dot = box(s, 7.93, y + 0.07, 0.22, 0.22, fill=HONEY if i < 3 else TEAL, shape=MSO_SHAPE.OVAL)
    tt = text(s, 8.3, y, 4.3, 0.7, [[(d + "  ", {"bold": True, "color": TERRA}), (v, {"bold": True, "color": TEAL})], [(w, {"size": 11})]], size=12, color=INK)
    lg.append((dot, tt))
anim(s, cl, "rise", 0, 150); anim(s, [logbg, lt, line_], "fade", 900); anim(s, lg, "fade", 1100, 180)
notes(s, "Rubric 1, 'Excellent': project-relevant constraints validated and a change log since PD. Every row on the left names the test that proves it.")

# ======================================================================
# 9. INTERACTIVE ARCHITECTURE (Rubric 2)
# ======================================================================
ARCH = prs.slides.add_slide(BLANK); s = ARCH
s.background.fill.solid(); s.background.fill.fore_color.rgb = rgb(WHITE)
chrome(s, "Architecture: click any block to open its detail", "System architecture · functional requirements mapped", crit=2)
HOT = {}  # key -> hotspot shape on architecture slide

LAYERS = [("People", 1.48, 0.62, MIST),
          ("Presentation · apps/mobile · Expo + React Native Web", 2.28, 1.22, MINT),
          ("Domain engines · packages/* · pure TypeScript, no browser APIs", 3.78, 1.22, HONEYL),
          ("Data & services", 5.28, 1.22, RIVERL)]
for name, y, h, c in LAYERS:
    box(s, 0.6, y, 10.55, h, fill=c, r=0.08)
    if name != "People":
        text(s, 0.75, y + 0.04, 10, 0.25, name.upper(), size=9, bold=True, color=MUTED)

people = [("learner", "Learner"), ("parent", "Parent"), ("teacher", "Teacher"), ("family", "Family")]
ppl = []
for i, (av, nm) in enumerate(people):
    x = 1.0 + i * 2.55
    a = img(s, P("av", f"{av}.png"), x, 1.53, 0.52, 0.52)
    t_ = text(s, x + 0.62, 1.6, 1.6, 0.4, nm, size=13, bold=True, color=INK)
    ppl.append((a, t_))
ppl_lbl = text(s, 9.3, 1.62, 1.75, 0.35, "PEOPLE", size=9, bold=True, color=MUTED, align=PP_ALIGN.RIGHT)

BLOCKS = {
 # key: (layer_row, index, n_in_row, title, icon, colour, FR chip)
 "learner": (1, 0, 6, "Learner pages", "map", TEAL, "FR-ONB · FR-PATH"),
 "games":   (1, 1, 6, "Three game worlds", "game", TEAL, "FR-WAND · TW · TM"),
 "choices": (1, 2, 6, "Everyday choices & Season", "balance", TEAL, "FR-TR · FR-SIM"),
 "family":  (1, 3, 6, "Family play", "parent", TEAL, "FR-FAM 1–4"),
 "adult":   (1, 4, 6, "Adult workspace", "teacher", TEAL, "FR-ADU · FR-ACC"),
 "chatui":  (1, 5, 6, "Ask Asta panel", "chat", TEAL, "FR-CHAT · FR-SUP"),
 "engines": (2, 0, 6, "Game engines", "cogs", HONEY, "FR-TW-1…5 · FR-WAND-3"),
 "evidence":(2, 1, 6, "Journey & evidence", "route", HONEY, "FR-PATH-1,2 · BR-3"),
 "adaptive":(2, 2, 6, "Adaptive & learner model", "brain", HONEY, "FR-ADP · FR-LM"),
 "content": (2, 3, 6, "Content & linter", "list", HONEY, "32 objectives · 41 misc."),
 "motivation":(2, 4, 6, "Active weeks & nudges", "star", HONEY, "FR-MOT 1–3"),
 "chatrules":(2, 5, 6, "Asta safety rules", "shield", HONEY, "FR-CHAT-1…3"),
 "saves":   (3, 0, 3, "Browser saves & offline", "db", RIVER, "FR-SAVE 1–4 · NFR-PERF-3"),
 "cloud":   (3, 1, 3, "Supabase accounts", "cloud", RIVER, "FR-ACC · FR-CON-1,4"),
 "relay":   (3, 2, 3, "Asta relay → Claude", "server", RIVER, "FR-CHAT-4,5 · NFR-SEC"),
}
POS = {}
arch_shapes = []
for k_, (row, idx, n_, title, ic, col, chip) in BLOCKS.items():
    ly = LAYERS[row][1]
    gx, gw = 0.75, 10.25
    w = (gw - (n_ - 1) * 0.12) / n_
    x = gx + idx * (w + 0.12); y = ly + 0.33; h = 0.8
    b = box(s, x, y, w, h, fill=WHITE, r=0.12, line=col, lw=1.25)
    ci = icon(s, ic, x + 0.08, y + 0.1, 0.42, fill=col)
    tt = text(s, x + 0.56, y + 0.06, w - 0.6, 0.45, title, size=10.5 if n_ == 6 else 12, bold=True, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    cp = text(s, x + 0.08, y + 0.55, w - 0.14, 0.22, chip, size=8.5 if n_ == 6 else 9.5, color=col if col != HONEY else "9A6512", bold=True)
    POS[k_] = (x, y, w, h)
    arch_shapes.append((b, ci[0], ci[1], tt, cp))

# arrows between layers
ar = []
for x in (5.2, 7.6, 9.9):
    ar.append(arrow(s, x, 2.12, x, 2.6, color=MUTED))
ar.append(arrow(s, 6.6, 3.42, 6.6, 4.1, color=MUTED)); ar.append(arrow(s, 9.4, 3.42, 9.4, 4.1, color=MUTED))
ar.append(arrow(s, 6.6, 4.92, 6.6, 5.6, color=MUTED)); ar.append(arrow(s, 9.4, 4.92, 9.4, 5.6, color=MUTED))
lab1 = text(s, 6.7, 3.5, 2.6, 0.26, "asks the engine for a transition", size=9, italic=True, color=MUTED)
lab2 = text(s, 6.7, 5.0, 2.6, 0.26, "reads / writes via an injected store", size=9, italic=True, color=MUTED)

# Inclusion layer (cross-cutting)
inc = box(s, 11.3, 1.48, 1.45, 5.02, fill=PLUM, r=0.1)
POS["inclusion"] = (11.3, 1.48, 1.45, 5.02)
incl_icons = []
text(s, 11.35, 1.58, 1.35, 0.6, [[("Inclusion", {"bold": True, "size": 13})], [("cross-cutting", {"size": 9})]], color=WHITE, align=PP_ALIGN.CENTER)
for i, (ic, lb) in enumerate([("keyboard", "Keyboard"), ("sound", "Read aloud"), ("motion", "Reduced motion"),
                              ("mobile", "390 px phone"), ("lang", "Urdu / RTL ready"), ("layer", "Support bands"), ("wifi", "Low data")]):
    y = 2.3 + i * 0.58
    img(s, P("icons", f"{ic}_w.png"), 11.45, y, 0.3, 0.3)
    text(s, 11.8, y - 0.02, 0.95, 0.4, lb, size=8.5, color=WHITE, bold=True)
hint = box(s, 0.6, 6.6, 6.2, 0.38, fill=HONEYL, r=0.5)
text(s, 0, 0, 0, 0, [[("☞  Click a block to open its detail; each detail slide has a Back button", {"bold": True})]], size=10.5, color="7A4E0A",
     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=hint)
legend = text(s, 7.0, 6.62, 4.2, 0.35, "Chips show the SRS IDs each block satisfies", size=10, italic=True, color=MUTED)

anim(s, ppl, "fade", 0, 120)
anim(s, arch_shapes[:6], "rise", 500, 110)
anim(s, ar[:3], "wipedown", 450)
anim(s, arch_shapes[6:12], "rise", 1300, 110)
anim(s, ar[3:5] + [lab1], "wipedown", 1200)
anim(s, arch_shapes[12:], "rise", 2100, 140)
anim(s, ar[5:] + [lab2], "wipedown", 2000)
anim(s, [inc], "wipedown", 2700, dur=700)
anim(s, [hint], "zoom", 3200)
notes(s, "Speaker: Sajjad (1:30). In slide show, click a block to jump to its detail (hidden slide), then Back. "
         "Three layers: the UI never computes a score; it asks a pure engine for a transition. Engines have no browser APIs, so the same code runs in the Android build. Storage is injected. One writer per save.")

# ======================================================================
# Detail slides (hidden) for each block
# ======================================================================
SHOT = lambda n: P("shots", n + ".png")
DETAIL = {
 "learner": dict(layer="Presentation", title="Learner pages", path="apps/mobile/src/learner",
   what=["Today, Map, Journey and Games are built from the learner's own saves, read-only.",
         "Meet Asta asks only for a nickname and a motion preference."],
   frs=[("FR-ONB-1", "Ask only for a nickname and reduced-motion choice"), ("FR-PATH-1", "Level states computed only by reading game saves"),
        ("FR-PATH-2", "Unreadable save → 'progress unavailable', never locked or reset"), ("FR-PATH-3", "Every game exit returns to /?page=map&from=<game>"),
        ("FR-PATH-4", "Compared only with the learner's earlier self, never ranked")],
   inc=[("mobile", "Sidebar becomes a chip row at 390 px"), ("heart", "No ranking, no other players"), ("keyboard", "Menu closes on Escape; visible focus")],
   tests="learner.spec · journey.test · today.test · journey-log.test", status="Implemented · browser-tested", pic=SHOT("today")),
 "games": dict(layer="Presentation", title="Three game worlds", path="apps/mobile/src/{wandfair,treasurewise,adventures}",
   what=["Wand of Good Choices (keepers, lessons, real-time duels), Treasurewise (harbor, merchants, ledger) and A Little Teamwork (garden, swap days).",
         "Each world has its own currency and save; nothing converts across games."],
   frs=[("FR-WAND-1", "Answer checked against a stored key; first try / retry / assisted"), ("FR-WAND-5", "Learner chooses duel pace and can pause"),
        ("FR-TW-1", "Calculation and reasoning judged separately"), ("FR-TM-2", "First plan, friends asked, hints and repair stored apart"),
        ("FR-TR-1", "'A new day' and notices change one constraint")],
   inc=[("layer", "Pace: Foundation · Developing · Advanced"), ("hand", "Lane tap zones plus keyboard"), ("sound", "Read-aloud on decision screens")],
   tests="wandfair · treasurewise · adventures · keeper-duels · new-day specs", status="Implemented · browser-tested", pic=SHOT("treasurewise")),
 "choices": dict(layer="Presentation", title="Everyday choices & Harbor Season", path="apps/mobile/src/choices · src/season",
   what=["17 short stories and 18 variants put a people action inside a money decision.",
         "Harbor Season: eight weeks of pretend shells, 'what if' replays, set-a-rule and teach Asta."],
   frs=[("FR-TR-1", "Variants change a constraint so a different choice fits"), ("FR-TR-2", "Variant answers stored as new-context evidence"),
        ("FR-SIM-1", "Same world always gives the same story; whole-unit money"), ("FR-SIM-2", "What-if replays never change first-try evidence"),
        ("FR-SUP-3", "Optional private thought, never scored")],
   inc=[("hands", "Saving circles, giving to family, cash first"), ("coins", "Interest-free option wherever interest appears"), ("home", "Optional try-at-home idea")],
   tests="choices.test · season.test · choices.spec · season.spec", status="Implemented · not human-tested", pic=SHOT("choices")),
 "family": dict(layer="Presentation", title="Family play", path="apps/mobile/src/learner/Family.tsx · packages/family",
   what=["Pass-and-play rounds for 2–4 players: choose in secret, reveal, then a 'What if…?' twist and a talk prompt.",
         "Six try-at-home cards with household items; an adult only ticks 'We did it'."],
   frs=[("FR-FAM-1", "Players are numbered, never named; nothing is scored"), ("FR-FAM-2", "Nothing about the family, home or income is stored"),
        ("FR-FAM-3", "Own save knovera.family.v1; never writes a game save"), ("FR-FAM-4", "Six household kinds, interest-free choices included")],
   inc=[("parent", "One shared device is enough"), ("coins", "Pretend tokens only"), ("hands", "Irregular income and shared money")],
   tests="family.test · family.spec", status="Implemented · not human-tested", pic=SHOT("family")),
 "adult": dict(layer="Presentation", title="Adult workspace & parent accounts", path="apps/mobile/src/treasurewise · src/account",
   what=["Behind a 6-digit device PIN: parent summary, teacher report, the garden-to-harbor lesson and assignments.",
         "Parent sign-up and sign-in through Supabase Auth."],
   frs=[("FR-ADU-1", "PIN stored as salted SHA-256, pause after failures"), ("FR-ADU-2", "Summaries only, never a child's reflections"),
        ("FR-ADU-3", "First try, retries, help and repair kept separate"), ("FR-ADU-4", "Teacher assigns an encounter; learner sees it first"),
        ("FR-ACC-1", "Parent registers with consent; signs a child in")],
   inc=[("clip", "One-minute card in plain language"), ("eye", "No free text or chat text shown"), ("brain", "Model is a labelled second opinion")],
   tests="crossing.spec · progress.spec · second-opinion.spec · accounts.test", status="Implemented · browser-tested", pic=SHOT("adult")),
 "chatui": dict(layer="Presentation", title="Ask Asta panel", path="Treasurewise encounters → packages/asta-chat",
   what=["'Ask Asta a question' under each harbor encounter.",
         "Scripted help works with no server: glossary, first hint, then a worked example on other numbers."],
   frs=[("FR-CHAT-1", "Stays on Knovera topics; never the current answer"), ("FR-CHAT-2", "Names, phones, addresses, schools stripped on device"),
        ("FR-CHAT-3", "Unsafe or off-topic → fixed, kind redirect"), ("FR-CHAT-4", "Online helper only after an adult turns it on"),
        ("FR-CHAT-5", "No server or no consent → scripted help")],
   inc=[("sound", "Read-aloud for every reply"), ("shield", "Possible harm → 'talk to a trusted adult'"), ("eye", "Adults see only that chat was used")],
   tests="asta-chat.test (44) · asta-chat.spec", status="Implemented · live model not yet run", pic=P("av", "asta1.png")),
 "engines": dict(layer="Domain engines", title="Game engines", path="packages/wandfair · treasurewise · teamwork",
   what=["Pure TypeScript state machines: the UI asks for a transition and renders the result.",
         "No window, document or localStorage, so the same engines will run in the Android app."],
   frs=[("FR-TW-1", "Arithmetic and reasoning credited separately"), ("FR-TW-2", "recordAttempt ignores an ID it has already stored"),
        ("FR-WAND-3", "Repeat, reload or double click never double-awards"), ("FR-TW-4", "Money in whole units of a declared unit"),
        ("FR-TW-5", "A changed answer key = a new scenario version")],
   inc=[("layer", "Support bands, never ages"), ("sync", "Mistakes recoverable; repair recorded"), ("chart", "Seeded duel: fair across bands")],
   tests="treasurewise · wandfair · wand-duel (20) · teamwork-season · ownership tests", status="Implemented · unit-tested", pic=P("img", "t_wandfair_glade.png")),
 "evidence": dict(layer="Domain engines", title="Journey & shared evidence", path="packages/journey · packages/evidence",
   what=["One evidence record shape read from all three games' saves, with the curriculum's six evidence labels.",
         "15 levels across three islands computed read-only."],
   frs=[("FR-PATH-1", "Level states only from reading saves (journeyStatus(store))"), ("FR-PATH-2", "Unreadable → 'unavailable', not locked"),
        ("BR-3", "Shells, stars and energy never convert or become credit"), ("BR-4", "One right answer is never shown as mastery")],
   inc=[("heart", "Describes what the learner did, never who they are"), ("history", "You vs earlier you"), ("eye", "No reflections in adult views")],
   tests="journey.test (19) · evidence.test · journey-insights.test", status="Implemented · unit-tested", pic=SHOT("map")),
 "adaptive": dict(layer="Domain engines", title="Adaptive engine & learner model", path="packages/adaptive · packages/learner-model",
   what=["Rules choose the next activity and give a one-sentence reason; worked examples fade; revisits at 7 and 21 days.",
         "Learner model (logistic regression, ported from Python) is only an adult-facing second opinion."],
   frs=[("FR-ADP-1", "Every suggestion carries a one-sentence reason"), ("FR-ADP-2", "Adapts on task evidence only, never speed or mood"),
        ("FR-LM-1", "Predicts 'may need support' on the next encounter"), ("FR-LM-3", "Never outputs personality, mood or ability labels"),
        ("FR-LM-4", "Simulated learners only until ethics approval")],
   inc=[("hand", "The learner's own choice always comes first"), ("sync", "After 3 misses, not the main suggestion"), ("bulb", "Help can always be asked for")],
   tests="adaptive.test · learner-model.test (442 rows match Python to 1e-9)", status="Implemented · synthetic data", pic=P("av", "asta3.png")),
 "content": dict(layer="Domain engines", title="Content & linter", path="packages/content",
   what=["Every scenario is a card: objective (M01–M16), trade-off, consequence, misconception, variant, hint ladder, authorship.",
         "npm test fails any card that breaks the rules."],
   frs=[("CNT-1", "Each wrong option names one of 41 misconceptions"), ("CNT-2", "Four-part feedback never contains the answer"),
        ("CNT-3", "Linter fails age ranges and real currency"), ("CNT-4", "Every taught objective has a new-situation card"),
        ("CNT-5", "Authorship and AI assistance recorded per card")],
   inc=[("font", "Short, plain sentences"), ("book", "Worked example with different numbers"), ("star", "Original characters and art only")],
   tests="content-lint.test · feedback.test · design-system.test", status="Implemented · needs human content review", pic=P("img", "t_treasurewise_characters.png")),
 "motivation": dict(layer="Domain engines", title="Active weeks & nudges", path="packages/motivation",
   what=["Counts active weeks as a total, with rest built in; nothing counts weeks in a row.",
         "Lantern styles light at 2, 4, 8 and 12 weeks: decoration only."],
   frs=[("FR-MOT-1", "No lost or broken streak, countdown or guilt wording"), ("FR-MOT-2", "Rewards never a currency, evidence or credit"),
        ("FR-MOT-3", "One positive in-app nudge per session; can be turned off")],
   inc=[("cal", "No daily device needed"), ("heart", "No fear or loss wording (tested)"), ("check", "Turning nudges off changes nothing else")],
   tests="motivation.test · settings.spec", status="Implemented · not human-tested", pic=SHOT("settings")),
 "chatrules": dict(layer="Domain engines", title="Asta safety rules", path="packages/asta-chat",
   what=["Runs on the device before anything leaves it, and again on every reply.",
         "Blocks any reply that contains the answer, points at the right option or asks for personal details."],
   frs=[("FR-CHAT-1", "Answer-leak guard on every reply"), ("FR-CHAT-2", "Privacy redaction before sending"),
        ("FR-CHAT-3", "Safety filter on message and reply"), ("NFR-SEC-1", "Chat text never logged, stored, scored or shown")],
   inc=[("shield", "Safeguarding wording awaits ethics review"), ("hands", "Kind redirect, never shaming"), ("lock", "No personal questions, ever")],
   tests="asta-chat.test: 44 cases incl. a model that keeps trying to leak", status="Implemented · stand-in models", pic=P("av", "asta2.png")),
 "saves": dict(layer="Data & services", title="Browser saves & offline", path="localStorage via injected store · public/sw.js",
   what=["Each game owns versioned keys with active, recovery and replay slots; Zod validates every read.",
         "Service worker: network first for pages, cache when offline."],
   frs=[("FR-SAVE-1", "Every save validated by a schema when read"), ("FR-SAVE-2", "Unreadable save kept, recovery offered"),
        ("FR-SAVE-3", "Schema change = new version + migration (wand v1→v3)"), ("FR-SAVE-4", "'Play from the start' makes a new slot"),
        ("NFR-PERF-3", "Every route works offline after first load")],
   inc=[("wifi", "Plays with the network off"), ("file", "Download a copy of my progress"), ("mobile", "Shared phones: nothing leaves the device")],
   tests="wand-transfer · teamwork-season · journey (corrupt reads) · i18n tests", status="Implemented · tested in Chrome", pic=P("img", "t_treasurewise_harbor.png")),
 "cloud": dict(layer="Data & services", title="Supabase accounts", path="supabase/migrations · supabase/functions",
   what=["Postgres with row-level security; Edge Functions create-learner, learner-sign-in, reset-learner-password.",
         "A child has a username and a hidden address, no email."],
   frs=[("FR-ACC-1", "Parent registers with family name and consent"), ("FR-ACC-2", "Only a parent creates or resets a child"),
        ("FR-CON-1", "Consent recorded only for one's own child"), ("FR-CON-4", "RLS: each family sees only its own rows"),
        ("BR-2", "Parent never reads a save or reflection")],
   inc=[("lock", "Signed-out clients read nothing"), ("users", "Archived child cannot sign in"), ("eye", "No service key in the client")],
   tests="check:rls 23/23 · check:functions 29/29 · accounts.test · edge-functions.test", status="Implemented · live project checks", pic=P("av", "parent.png")),
 "relay": dict(layer="Data & services", title="Asta relay → Claude", path="server/asta-relay.ts (npm run asta:relay)",
   what=["The only server: holds the API key from its environment and calls Claude with a fixed system prompt.",
         "Accepts one origin, 12 requests a minute per address, redacts and checks again."],
   frs=[("FR-CHAT-4", "Used only with adult consent and a configured relay"), ("FR-CHAT-5", "Relay missing or failing → scripted help"),
        ("NFR-SEC-2", "API key never in the app bundle or git"), ("NFR-SEC-1", "Stores and logs nothing")],
   inc=[("shield", "The scenario's answer is never sent"), ("wifi", "Works without it: no learner loses support"), ("lock", "Rate limit and single origin")],
   tests="asta-chat.test (fallback, leaks) · asta-chat.spec", status="Implemented · not yet run against the live model", pic=P("av", "asta0.png")),
 "inclusion": dict(layer="Cross-cutting", title="Inclusion layer", path="every page · tests/browser/a11y.spec.ts",
   what=["Accessibility is a requirement, not a feature: keyboard with visible focus, touch, phone width, text alternatives, announced feedback, reduced motion, optional sound.",
         "Accessibility settings never reduce evidence."],
   frs=[("NFR-A11Y-1", "0 serious axe violations, 14 pages × 2 widths"), ("UI-6", "390 px layouts, 44 px targets, focus rings"),
        ("FR-SUP-1", "Hint, worked example and read-aloud on every decision"), ("NFR-I18N", "lang and dir switch ready; Urdu awaits a translator"),
        ("NFR-PERF-4", "Low-data pages: 14.6 MB → 2.3 MB")],
   inc=[("layer", "Support bands, never ages"), ("hands", "Many kinds of households"), ("star", "Diverse original characters")],
   tests="a11y.spec · read-aloud.spec · visual.spec · homepage.spec", status="Implemented · human audit pending", pic=P("img", "t_home_family-learning.png")),
}
DSL = {}
for key, d in DETAIL.items():
    s = new_slide(MIST); transition(s, "zoom")
    s._element.set("show", "0")  # hidden: reached only by clicking
    DSL[key] = s
    col = {"Presentation": TEAL, "Domain engines": HONEY, "Data & services": RIVER, "Cross-cutting": PLUM}[d["layer"]]
    left = box(s, 0, 0, 4.55, SH, fill=DEEP)
    crumb = text(s, 0.55, 0.5, 3.8, 0.3, "ARCHITECTURE  ›  " + d["layer"].upper(), size=10, bold=True, color=HONEY)
    ic = BLOCKS.get(key, (0, 0, 0, 0, "access"))[4]
    ci = icon(s, ic, 0.55, 1.0, 0.95, fill=col)
    tt = text(s, 0.55, 2.1, 3.8, 1.1, d["title"], size=28, color=WHITE, font=HEAD)
    pth = text(s, 0.55, 3.25, 3.8, 0.5, d["path"], size=10, color="A9C6C0", font="Consolas")
    stp = pill(s, 0.55, 3.85, 3.4, 0.38, d["status"], fill=col, size=10)
    pic = d["pic"]
    from PIL import Image as _I
    iw, ih = _I.open(pic).size
    if pic.endswith(("asta0.png", "asta1.png", "asta2.png", "asta3.png", "parent.png")):
        ph = img(s, pic, 1.25, 4.45, h=2.45)
    else:
        ph = img_cover(s, pic, 0.55, 4.5, 3.45, 2.3)
    # right side
    w1 = text(s, 5.0, 0.5, 7.8, 0.3, "WHAT IT DOES", size=10, bold=True, color=col if col != HONEY else "9A6512")
    w2 = text(s, 5.0, 0.82, 7.8, 1.1, d["what"], size=13, color=INK, spacing=4)
    f1 = text(s, 5.0, 2.05, 7.8, 0.3, "FUNCTIONAL REQUIREMENTS MAPPED", size=10, bold=True, color=col if col != HONEY else "9A6512")
    frsh = []
    for i, (idn, txt) in enumerate(d["frs"]):
        y = 2.4 + i * 0.5
        chip = pill(s, 5.0, y, 1.35, 0.36, idn, fill=WHITE, color=col if col != HONEY else "9A6512", size=10, line=col)
        tx = text(s, 6.5, y + 0.02, 6.3, 0.36, txt, size=12.5, color=INK, anchor=MSO_ANCHOR.MIDDLE)
        frsh.append((chip, tx))
    iy = 2.45 + len(d["frs"]) * 0.5 + 0.15
    i1 = text(s, 5.0, iy, 7.8, 0.3, "INCLUSIVE BY DESIGN", size=10, bold=True, color=PLUM)
    incs = []
    for i, (ik, lb) in enumerate(d["inc"]):
        x = 5.0 + i * 2.62
        c = box(s, x, iy + 0.35, 2.48, 0.85, fill=PLUML, r=0.15)
        ii = icon(s, ik, x + 0.12, iy + 0.5, 0.52, fill=PLUM)
        lt = text(s, x + 0.72, iy + 0.4, 1.68, 0.75, lb, size=10.5, color=INK, anchor=MSO_ANCHOR.MIDDLE)
        incs.append((c, ii[0], ii[1], lt))
    vb = text(s, 5.0, 6.45, 5.6, 0.5, [[("Verified by: ", {"bold": True}), (d["tests"], {})]], size=10.5, color=MUTED)
    back = box(s, 10.75, 6.42, 2.0, 0.5, fill=TERRA, r=0.5, sh=True)
    text(s, 0, 0, 0, 0, "←  Back to architecture", size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE, shape=back)
    back.click_action.target_slide = ARCH
    anim(s, [ci[0], ci[1]], "zoom", 0); anim(s, [tt, pth, stp], "fade", 150, 100)
    anim(s, [ph], "fade", 400)
    anim(s, [w1, w2], "fade", 300, 100)
    anim(s, [f1], "fade", 600); anim(s, frsh, "rise", 700, 140)
    anim(s, [i1], "fade", 1500); anim(s, incs, "zoom", 1600, 140)
    notes(s, f"Detail for '{d['title']}'. Hidden slide: reached by clicking the block on the architecture slide; Back returns there.")

# hotspots on architecture (transparent, on top)
for key, (x, y, w, h) in POS.items():
    hs = ARCH.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    hs.fill.solid(); hs.fill.fore_color.rgb = rgb(WHITE); set_alpha(hs, 0); hs.line.fill.background()
    hs.name = f"Open detail: {DETAIL[key]['title']}"
    hs.click_action.target_slide = DSL[key]
# people -> stakeholder slide
STAKE = prs.slides[4]
for i in range(4):
    hs = ARCH.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.0 + i * 2.55), Inches(1.5), Inches(2.1), Inches(0.58))
    hs.fill.solid(); hs.fill.fore_color.rgb = rgb(WHITE); set_alpha(hs, 0); hs.line.fill.background()
    hs.click_action.target_slide = STAKE

# Move detail slides to the end later (keep creation order for now, reorder at the end)

# ======================================================================
# 10. KEY DECISIONS vs ALTERNATIVES
# ======================================================================
s = new_slide(WHITE)
chrome(s, "Key decisions, justified against alternatives", "Design rationale", crit=2)
DEC = [("Expo + React Native Web", "Flutter · Unity (prototyped, kept on its own branch)", "One TypeScript codebase for web now, Android next; real accessible text; small download", "NFR-PORT, UI-6"),
       ("Pure engines in packages/*", "Logic inside React components", "Testable without a browser; reusable in native apps; UI cannot score", "FR-TW-1, NFR-PORT"),
       ("Browser saves + injected store", "Server-first database", "No child data leaves the device before consent; works offline", "NFR-PERF-3, FR-CON-1"),
       ("Zod runtime schemas", "TypeScript types only", "localStorage is editable by anyone; types vanish at runtime", "FR-SAVE-1"),
       ("Rules decide, model advises", "Let the ML model choose", "Model has not beaten the rules on real data; every step needs a reason", "FR-ADP-1, FR-LM"),
       ("Supabase (Auth + RLS)", "Custom Node backend", "Row-level security proved by live checks; managed auth", "FR-ACC, FR-CON-4"),
       ("Server relay for Claude", "API key in the app", "Key stays secret; redaction and limits on both sides", "NFR-SEC-2")]
tbl = s.shapes.add_table(len(DEC) + 1, 4, Inches(0.6), Inches(1.6), Inches(12.15), Inches(5.2)).table
for i, w in enumerate([2.75, 3.0, 4.75, 1.65]): tbl.columns[i].width = Inches(w)
for j, h in enumerate(["We chose", "Instead of", "Because", "Serves"]): cell(tbl.cell(0, j), h, 12, True, WHITE, TEAL)
for i, row in enumerate(DEC, start=1):
    z = MIST if i % 2 else WHITE
    cell(tbl.cell(i, 0), row[0], 12, True, INK, z); cell(tbl.cell(i, 1), row[1], 11.5, False, MUTED, z)
    cell(tbl.cell(i, 2), row[2], 11.5, False, INK, z); cell(tbl.cell(i, 3), row[3], 10.5, True, TEAL, z)
for r_ in range(len(DEC) + 1): tbl.rows[r_].height = Inches(0.62)
anim(s, [s.shapes[-1]], "wipedown", 0, dur=1000)
notes(s, "Rubric 2, 'Very good': key decisions justified against alternatives, requirements mapped to components.")

# ======================================================================
# 11. SEQUENCE DIAGRAM
# ======================================================================
s = new_slide(WHITE)
chrome(s, "Detailed design: one decision, end to end", "Sequence diagram · Treasurewise encounter", crit=2)
LL = [("Learner", "learner"), ("Game UI", "game"), ("Engine", "cogs"), ("Save store", "db"), ("Evidence & adaptive", "brain"), ("Asta", "chat")]
lx = [1.5 + i * 2.06 for i in range(6)]
heads = []
for (nm, ic), x in zip(LL, lx):
    c = box(s, x - 0.9, 1.55, 1.8, 0.62, fill=DEEP, r=0.3)
    text(s, 0, 0, 0, 0, nm, size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=c)
    ln_ = arrow(s, x, 2.17, x, 6.85, color=LINE, w=1.5, head=False, dash=True)
    heads.append((c, ln_))
MSG = [(0, 1, "1  enters amount, picks an option and a reason"),
       (1, 2, "2  evaluate(attempt)"),
       (2, 1, "3  result: arithmetic ✓ / reasoning ✗ (judged apart)"),
       (1, 3, "4  recordAttempt(): repeated ID ignored, ledger once"),
       (3, 3, "5  Zod-validated, versioned write"),
       (1, 4, "6  evidence: first try · help · new context"),
       (4, 5, "7  misconception → four-part feedback"),
       (5, 0, "8  explains why, never the bare answer"),
       (4, 0, "9  next step + one-sentence reason")]
ms = []
for i, (a, b, lbl) in enumerate(MSG):
    y = 2.6 + i * 0.47
    if a == b:
        loop = box(s, lx[a], y - 0.12, 0.45, 0.3, fill=None, line=RIVER, lw=1.5)
        t_ = text(s, lx[a] + 0.55, y - 0.16, 3.0, 0.3, lbl, size=10.5, color=INK)
        ms.append((loop, t_)); continue
    col = [TEAL, HONEY, RIVER, TERRA, PLUM, TEAL2, PLUM, TERRA, TEAL][i]
    ar_ = arrow(s, lx[a], y, lx[b], y, color=col, w=2)
    xm = min(lx[a], lx[b]); wd = abs(lx[b] - lx[a])
    t_ = text(s, xm + 0.1, y - 0.3, 4.6, 0.28, lbl, size=10.5, color=INK, bold=False,
              align=PP_ALIGN.LEFT)
    ms.append((ar_, t_))
anim(s, heads, "fade", 0, 100)
anim(s, ms, "wipe", 700, 450, dur=400)
notes(s, "Walk the nine messages. Point out idempotency (4), schema validation (5), evidence separation (6) and Asta never giving the answer (8).")

# ======================================================================
# 12. DATA MODEL / SAVE OWNERSHIP
# ======================================================================
s = new_slide(MIST)
chrome(s, "Data model: one writer per save", "Data design", crit=2)
SV = [("knovera.repair-wands.v1", "Wand game", "v3 · migrates v1, v2", TEAL),
      ("treasurewise.harbor.v1", "Treasurewise", "attempts, ledger, assignments", TEAL),
      ("knovera.teamwork.v1", "Teamwork garden", "v2 · swap-day seasons", TEAL),
      ("knovera.choices.<game>.v1", "Each game's choices page", "every try in order", TEAL2),
      ("knovera.season.v1", "Harbor Season", "plans, replays, teach Asta", TEAL2),
      ("knovera.family.v1", "Family play", "rounds finished, ticks", TERRA),
      ("knovera.adventures.profile.v1", "Homepage + Meet Asta", "alias, reduced motion", HONEY),
      ("knovera.prefs.v1", "Settings", "v2 · nudges, lantern style", HONEY),
      ("knovera.asta-chat.v1", "Chat consent switch", "consent + use count, never text", PLUM)]
cards = []
for i, (k_, own, nt, c) in enumerate(SV):
    x = 0.6 + (i % 3) * 2.62; y = 1.65 + (i // 3) * 1.22
    cd = box(s, x, y, 2.48, 1.05, fill=WHITE, r=0.1)
    t1 = text(s, x + 0.15, y + 0.1, 2.25, 0.9, [[(k_, {"font": "Consolas", "size": 9.5, "bold": True, "color": c})],
                                               [("Writer: " + own, {"size": 10.5, "bold": True})], [(nt, {"size": 9.5, "color": MUTED})]], color=INK)
    cards.append((cd, t1))
rd = box(s, 0.6, 5.42, 7.62, 1.4, fill=DEEP, r=0.08)
rt = text(s, 0.85, 5.55, 7.2, 1.2, [[("Read-only consumers", {"bold": True, "color": HONEY})],
    "Learner pages, journey, evidence, adaptive, adult views and Settings' 'download a copy' only read these keys. "
    "An unreadable save is kept and offered recovery; it is never overwritten."], size=12, color=WHITE)
cl_ = box(s, 8.55, 1.65, 4.2, 5.17, fill=WHITE, r=0.05)
ct = text(s, 8.8, 1.8, 3.8, 0.4, "Supabase tables (RLS on)", size=16, font=HEAD, color=RIVER)
TB = [("families", "one row per family"), ("parents", "auth user, consent"), ("learners", "username, hidden address"),
      ("consents", "own child only"), ("saves", "child reads/writes own"), ("reflections", "child only; parent 0 rows")]
tl = []
for i, (tn, d_) in enumerate(TB):
    y = 2.35 + i * 0.7
    ii = icon(s, "db", 8.8, y, 0.45, fill=RIVER)
    tx = text(s, 9.38, y - 0.04, 3.2, 0.6, [[(tn, {"font": "Consolas", "bold": True, "size": 12})], [(d_, {"size": 10.5, "color": MUTED})]], color=INK)
    tl.append((ii[0], ii[1], tx))
anim(s, cards, "rise", 0, 90); anim(s, [rd, rt], "fade", 1000); anim(s, [cl_, ct], "fade", 1300); anim(s, tl, "rise", 1400, 120)
notes(s, "Single-owner rule is the main integrity control: the homepage, learner pages and adult views only read.")

# ======================================================================
# 13. NFRs addressed in the design
# ======================================================================
s = new_slide(WHITE)
chrome(s, "NFRs are built into the design", "Design matches the MVS", crit=2)
ND = [("wifi", "Offline (NFR-PERF-3)", "Local saves + service worker, network-first pages"),
      ("sync", "Reliability (NFR-REL-1)", "Versioned schemas, migrations, recovery slots, idempotent IDs"),
      ("lock", "Privacy (NFR-SEC-1)", "On-device redaction; RLS; chat text never stored"),
      ("mobile", "Portability (NFR-PORT)", "Engines free of browser APIs; storage injected"),
      ("access", "Accessibility (NFR-A11Y-1)", "Shared motion module honours reduced motion; ARIA live feedback"),
      ("chart", "Performance (NFR-PERF-4)", "WebP art: Treasurewise 14.6 MB → 2.3 MB")]
nd = []
for i, (ic, h, d_) in enumerate(ND):
    x = 0.6 + (i % 2) * 6.15; y = 1.7 + (i // 2) * 1.55
    c = box(s, x, y, 5.95, 1.35, fill=MIST, r=0.1)
    ci = icon(s, ic, x + 0.25, y + 0.3, 0.75, fill=TEAL)
    tt = text(s, x + 1.25, y + 0.22, 4.5, 1.0, [[(h, {"bold": True, "size": 15})], d_], size=12.5, color=INK, spacing=3)
    nd.append((c, ci[0], ci[1], tt))
foot = text(s, 0.6, 6.45, 12, 0.5, [[("Design matches the MVS: ", {"bold": True, "color": TERRA}),
          ("every block on the architecture slide exists in the repository today; only sourced parent tips and the sync outbox are design-only.", {})]], size=12.5, color=INK)
anim(s, nd, "zoom", 0, 160); anim(s, [foot], "fade", 1200)

# ======================================================================
# 14. TEST STRATEGY (Rubric 3)
# ======================================================================
s = new_slide(WHITE)
chrome(s, "Seven test levels, each with a pass/fail rule", "Test strategy", crit=3)
LV = [("System · Playwright", "26 specs · 113 tests × desktop + 390 px, keyboard-only paths", "Every journey passes at both widths", RIVER, 5.0),
      ("Accessibility · axe-core", "WCAG 2.1 A/AA on 14 pages × 2 widths", "0 violations", PLUM, 6.0),
      ("Visual regression", "20 screenshot baselines, artwork-ready wait", "No unexpected pixel change", TEAL2, 7.0),
      ("Integration · live Supabase", "check:rls 23 · check:functions 29 · Deno type check", "All pass; test users removed", HONEY, 8.0),
      ("Parity · Python ↔ TypeScript", "442 learner-model feature rows", "Every probability within 1e-9", TERRA, 9.0),
      ("Unit / domain · Vitest", "410 tests in 31 files: empty, corrupt, old, repeated, boundary", "410 / 410 pass", TEAL, 10.0),
      ("Static · tsc --noEmit", "Strict TypeScript across apps and packages", "0 errors", DEEP, 11.0)]
lv = []
for i, (h, what, crit_, c, w) in enumerate(LV):
    y = 1.6 + i * 0.73
    bw = 5.0 + i * 0.5; x = 4.75 - bw / 2
    b = box(s, x, y, bw, 0.64, fill=c, r=0.25)
    t1 = text(s, x + 0.2, y + 0.04, bw - 0.3, 0.56, [[(h, {"bold": True, "size": 13})], [(what, {"size": 10})]], color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    t2 = text(s, 9.15, y + 0.14, 3.6, 0.4, [[("✓ ", {"bold": True, "color": "2E7D4F"}), (crit_, {"bold": True})]], size=12, color=INK)
    lv.append((b, t1, t2))
hdrp = text(s, 9.15, 1.28, 3.6, 0.3, "PASS / FAIL RULE", size=10, bold=True, color=MUTED)
anim(s, list(reversed(lv)), "rise", 0, 200)
anim(s, [hdrp], "fade", 0)
notes(s, "Numbers from today's run: npm test 410/410 (15 Dec). check:rls and check:functions from the 13 Dec account test report. Browser suite takes 10+ minutes; last full run recorded in the project guide.")

# ======================================================================
# 15. Requirement -> test coverage matrix
# ======================================================================
s = new_slide(WHITE)
chrome(s, "Requirement-to-test coverage matrix", "Traceability", crit=3)
MX = [("FR-ONB-1…3", "journey.test", "learner.spec", "●", "●"),
      ("FR-PATH-1…5", "journey · records · today", "learner.spec", "●", "●"),
      ("FR-WAND-1…6", "wandfair · wand-lessons · wand-duel · wand-transfer", "wandfair · keeper-duels · new-day", "●", "●"),
      ("FR-TW-1…7", "treasurewise · coral-market · crossing", "treasurewise · notices · coral-market", "●", "●"),
      ("FR-TM-1…5", "teamwork · teamwork-season", "adventures · garden-swap", "●", "●"),
      ("FR-SAVE-1…4", "wand-transfer · teamwork-season · journey", "ownership · adventures", "●", "●"),
      ("FR-ADU-1…5", "recentPractice · adaptive (adult)", "crossing · progress · second-opinion", "●", "●"),
      ("FR-ADP-1…3", "adaptive.test", "next-step.spec", "●", "●"),
      ("FR-CHAT-1…5", "asta-chat.test (44)", "asta-chat.spec", "●", "◐"),
      ("FR-ACC / FR-CON", "accounts · edge-functions · check:rls · check:functions", "sign-in, sign-up screens (manual)", "●", "◐"),
      ("FR-LM-1…4", "learner-model.test (parity)", "second-opinion.spec", "●", "●"),
      ("FR-MOT · FR-FAM", "motivation · family", "settings · family", "●", "●"),
      ("NFR-A11Y · SAF · REL", "content-lint · motivation · migrations", "a11y · visual · read-aloud", "●", "●")]
tbl = s.shapes.add_table(len(MX) + 1, 5, Inches(0.6), Inches(1.55), Inches(12.15), Inches(5.0)).table
for i, w in enumerate([2.0, 4.6, 3.75, 0.9, 0.9]): tbl.columns[i].width = Inches(w)
for j, h in enumerate(["Requirement", "Unit / integration tests", "Browser specs", "Unit", "System"]): cell(tbl.cell(0, j), h, 11, True, WHITE, RIVER)
for i, r in enumerate(MX, start=1):
    z = MIST if i % 2 else WHITE
    cell(tbl.cell(i, 0), r[0], 10.5, True, TEAL, z); cell(tbl.cell(i, 1), r[1], 10, False, INK, z)
    cell(tbl.cell(i, 2), r[2], 10, False, INK, z)
    cell(tbl.cell(i, 3), r[3], 13, True, "2E7D4F", z, PP_ALIGN.CENTER); cell(tbl.cell(i, 4), r[4], 13, True, "2E7D4F" if r[4] == "●" else HONEY, z, PP_ALIGN.CENTER)
for r_ in range(len(MX) + 1): tbl.rows[r_].height = Inches(0.35)
leg = text(s, 0.6, 6.62, 12, 0.3, "● automated and passing    ◐ partly: live Claude model not yet run; account screens checked by hand    Designed-only items (tips, sync outbox) have no tests yet",
           size=10.5, color=MUTED)
anim(s, [s.shapes[-2]], "wipedown", 0, dur=1000); anim(s, [leg], "fade", 900)

# ======================================================================
# 16. Selected test cases incl. NFR
# ======================================================================
s = new_slide(MIST)
chrome(s, "Test cases linked to IDs, with results", "Executed tests", crit=3)
TC = [("TC-02", "FR-TW-2/3", "Submit the same order twice", "One ledger entry; first response kept"),
      ("TC-06", "FR-PATH-2", "Corrupt a game save", "Shows 'unavailable', never locked"),
      ("TC-14", "FR-TM-4", "Load a version 1 garden save", "Migrated; corrupt ones still rejected"),
      ("TC-16", "FR-TR-1", "Same plan in spring and autumn", "Fits spring, not autumn"),
      ("TC-22", "FR-WAND-2", "Scan every hint string", "No hint contains the answer"),
      ("TC-31", "FR-CHAT-1", "Stand-in model keeps leaking the answer", "Reply blocked → scripted help"),
      ("TC-34", "BR-2", "Parent queries a child's reflection", "0 rows (live RLS)"),
      ("TC-40", "NFR-A11Y-1", "axe on 14 pages, 2 widths", "0 violations after 2 fixes"),
      ("TC-41", "NFR-PERF-3", "Built app, network off, reload", "Loads from cache"),
      ("TC-42", "NFR-SAF-2", "Scan nudge and week strings", "No pressure or loss wording")]
tbl = s.shapes.add_table(len(TC) + 1, 5, Inches(0.6), Inches(1.6), Inches(12.15), Inches(5.0)).table
for i, w in enumerate([0.9, 1.6, 4.0, 4.3, 1.35]): tbl.columns[i].width = Inches(w)
for j, h in enumerate(["Case", "Requirement", "Input / steps", "Expected", "Result"]): cell(tbl.cell(0, j), h, 11, True, WHITE, RIVER)
for i, r in enumerate(TC, start=1):
    z = WHITE if i % 2 else "EEF4F2"
    cell(tbl.cell(i, 0), r[0], 11, True, INK, z); cell(tbl.cell(i, 1), r[1], 11, True, TEAL, z)
    cell(tbl.cell(i, 2), r[2], 11, False, INK, z); cell(tbl.cell(i, 3), r[3], 11, False, INK, z)
    cell(tbl.cell(i, 4), "Pass", 11, True, "2E7D4F", z, PP_ALIGN.CENTER)
for r_ in range(len(TC) + 1): tbl.rows[r_].height = Inches(0.42)
anim(s, [s.shapes[-1]], "wipedown", 0, dur=1000)
notes(s, "TC-01…25 are in the Test Plan and Report (9 Dec). TC-31…42 are the NFR and newer cases to add to the report v1.1.")

# ======================================================================
# 17. Defects tracked and fixed
# ======================================================================
s = new_slide(WHITE)
chrome(s, "Defects: traced, fixed, one still open", "Defect log", crit=3)
DF = [("D-5", "Desktop-only Asta checks never ran", "Spec gated on a project name that did not exist", "asta.spec"),
      ("D-6", "A daily streak encouraged fear of loss", "Retention mechanic (design defect)", "motivation.test"),
      ("D-7", "Villain practice not counted on the journey", "Journey ignored the practice slot", "journey.test"),
      ("D-8", "Menu and back-link names missed visible text", "WCAG 2.5.3 label-in-name", "a11y.spec"),
      ("D-9", "Visual baselines failed on Treasurewise", "Screenshot taken before artwork loaded", "visual.spec"),
      ("D-10", "Treasurewise page downloaded 14.6 MB", "2–4 MB PNG backgrounds", "slow-network profile"),
      ("D-11", "A 'mood' field still in the harbor save", "Early prototype field; conflicts with hard rule 4", "OPEN: needs save v2 + migration")]
dl = []
for i, (id_, d_, cause, t_) in enumerate(DF):
    y = 1.6 + i * 0.72
    bug = icon(s, "bug", 0.6, y + 0.05, 0.52, fill=TERRA)
    idt = text(s, 1.25, y + 0.1, 0.7, 0.4, id_, size=13, bold=True, color=TERRA)
    tt = text(s, 1.95, y, 5.4, 0.68, [[(d_, {"bold": True, "size": 13})], [("Cause: " + cause, {"size": 10.5, "color": MUTED})]], color=INK)
    op = t_.startswith("OPEN")
    fx = pill(s, 7.6, y + 0.12, 1.05, 0.38, "Open" if op else "Fixed", fill=HONEY if op else "2E7D4F", size=10)
    if op: t_ = t_[6:]
    rt_ = text(s, 8.85, y + 0.13, 3.9, 0.4, [[("Plan: " if op else "Regression: ", {"color": MUTED}), (t_, {"bold": True, "font": "Consolas", "size": 11})]], size=11, color=INK)
    dl.append((bug[0], bug[1], idt, tt, fx, rt_))
anim(s, dl, "rise", 0, 150)
notes(s, "D-1…D-7 are in the 9 Dec test report. D-11 is open: packages/treasurewise/model.ts still has mood: string. Removing it needs a new save version and a migration (CLAUDE.md).")

# ======================================================================
# 18. MVS end to end (Rubric 4)
# ======================================================================
s = new_slide(DEEP)
chrome(s, "MVS: the core use case, end to end", "Minimum viable solution · live demo", crit=4, dark=True)
FLOW = [("home", "1  Choose 'I'm here to play'"), ("treasurewise", "2  Meet Asta, set support band"),
        ("map", "3  Pick the next stone on the map"), ("choices", "4  Decide: amount, option, reason"),
        ("today", "5  See the consequence and your next step"), ("adult", "6  Adult sees a summary behind a PIN")]
fl = []
for i, (sh_, lb) in enumerate(FLOW):
    x = 0.6 + (i % 3) * 4.1; y = 1.65 + (i // 3) * 2.62
    fr = box(s, x - 0.04, y - 0.04, 3.93, 2.06, fill=WHITE, r=0.04)
    p_ = img_cover(s, SHOT(sh_), x, y, 3.85, 1.98)
    lb_ = text(s, x, y + 2.05, 3.85, 0.4, lb, size=12.5, bold=True, color=WHITE)
    fl.append((fr, p_, lb_))
real = text(s, 0.6, 6.78, 12, 0.3, "Inputs are typed and chosen live; the engine computes results from the authored curriculum. Nothing is hard-coded for the demo.",
            size=11, italic=True, color=HONEY)
anim(s, fl, "zoom", 0, 300); anim(s, [real], "fade", 2000)
notes(s, "Speaker: Nafeel (4:00). Follow 06_DEMO_SCRIPT.md. Backup video if anything fails, within 10 seconds. Screens captured from the running app on 15 Dec.")

# ======================================================================
# 19. Riskiest components working
# ======================================================================
s = new_slide(WHITE)
chrome(s, "The riskiest parts are implemented and measured", "Technical feasibility", crit=4)
lp = box(s, 0.6, 1.6, 5.9, 5.25, fill=MIST, r=0.05)
lt_ = text(s, 0.9, 1.78, 5.4, 4.9, [
    [("1  Trustworthy evidence", {"font": HEAD, "size": 18, "color": TEAL})],
    "First try, retry, help, repair and new-context answers never merge; repeated IDs are ignored; saves migrate v1→v3 without loss.",
    [("2  Safe Asta chat", {"font": HEAD, "size": 18, "color": TEAL})],
    "44 tests: no answer leaks, personal details stripped, unsafe → kind redirect, scripted fallback with no server.",
    [("3  Row-level security", {"font": HEAD, "size": 18, "color": TEAL})],
    "Live checks: a parent reads 0 saves and 0 reflections; another family is refused (403)."],
    size=13, color=INK, spacing=6)
cd = CategoryChartData()
cd.categories = ["Prevalence", "Best single signal", "Combined model"]
cd.add_series("Held-out log loss (lower is better)", (0.6882, 0.6661, 0.6412))
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6.85), Inches(1.95), Inches(5.9), Inches(3.6), cd)
ch = gf.chart
ch.has_legend = False; ch.has_title = True
ch.chart_title.text_frame.text = "4  Learner model, simulated learners: held-out log loss"
for p in ch.chart_title.text_frame.paragraphs:
    for r in p.runs: r.font.size = Pt(12); r.font.bold = True; r.font.color.rgb = rgb(INK); r.font.name = BODY
pl_ = ch.plots[0]; pl_.gap_width = 70; pl_.has_data_labels = True
dl_ = pl_.data_labels; dl_.number_format = "0.000"; dl_.number_format_is_linked = False
dl_.position = XL_LABEL_POSITION.OUTSIDE_END; dl_.font.size = Pt(11); dl_.font.bold = True; dl_.font.color.rgb = rgb(INK)
ser = pl_.series[0]
for i, c in enumerate([LINE, "9DB9B3", TEAL]):
    pt = ser.points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(c)
va = ch.value_axis; va.minimum_scale = 0.6; va.maximum_scale = 0.7; va.has_major_gridlines = True
va.major_gridlines.format.line.color.rgb = rgb("E3ECEA"); va.tick_labels.font.size = Pt(10); va.tick_labels.font.color.rgb = rgb(MUTED)
va.format.line.fill.background()
ca = ch.category_axis; ca.tick_labels.font.size = Pt(11); ca.tick_labels.font.color.rgb = rgb(INK)
cap = box(s, 6.85, 5.7, 5.9, 1.15, fill=HONEYL, r=0.1)
text(s, 0, 0, 0, 0, [[("3.7% better than the best single signal (95% CI 2.2–5.3%). ", {"bold": True}),
                      ("Target was 10%: not met. So the model only advises adults; rules decide.", {})]],
     size=12, color="5C3B05", shape=cap, margin=0.15, anchor=MSO_ANCHOR.MIDDLE)
anim(s, [lp, lt_], "fade", 0); anim(s, [gf], "wipedown", 600, dur=900); anim(s, [cap], "zoom", 1500)
notes(s, "Synthetic data only: 600 simulated learners × 5 seeds. Do not present as findings about children.")

# ======================================================================
# 20. Remaining risks with tested fallbacks
# ======================================================================
s = new_slide(MIST)
chrome(s, "Every remaining risk has a tested fallback", "Risk register", crit=4)
RK = [("Claude relay down or slow", "Scripted help: glossary → first hint → worked example", "asta-chat.test (fallback)"),
      ("A save is corrupted or edited", "Kept unchanged; 'progress unavailable' + recovery", "journey.test · TC-06"),
      ("No network on a shared phone", "Service worker serves the built app from cache", "Offline check in Chrome"),
      ("Learner model is wrong", "Rules decide; model is a labelled adult-only opinion", "second-opinion.spec"),
      ("Supabase unavailable", "Learners keep playing on local saves", "Games need no server"),
      ("Ethics approval is late", "Evaluation stays on simulated learners", "learner-model results labelled synthetic"),
      ("Slow first load on 2G/3G", "WebP art done; next: split the bundle per game", "Throttled profile (not yet met)")]
rk = []
for i, (r_, f_, t_) in enumerate(RK):
    y = 1.6 + i * 0.74
    w_ = icon(s, "warn", 0.6, y + 0.07, 0.5, fill=TERRA)
    a1 = text(s, 1.25, y + 0.1, 3.4, 0.55, r_, size=13, bold=True, color=INK)
    ar1 = arrow(s, 4.6, y + 0.32, 5.1, y + 0.32, color=TEAL, w=2)
    ok = icon(s, "shield", 5.2, y + 0.07, 0.5, fill=TEAL)
    a2 = text(s, 5.85, y + 0.1, 4.3, 0.55, f_, size=12, color=INK)
    a3 = text(s, 10.25, y + 0.12, 2.5, 0.55, t_, size=10, color=MUTED, italic=True)
    rk.append((w_[0], w_[1], a1, ar1, ok[0], ok[1], a2, a3))
anim(s, rk, "rise", 0, 150)

# ======================================================================
# 21. Timeline planned vs completed (Rubric 5)
# ======================================================================
s = new_slide(WHITE)
chrome(s, "Planned vs completed, Oct 2026 – May 2027", "Dated milestones · tracked in GitHub", crit=5)
MON = ["Oct", "Nov", "Dec", "Jan", "Feb", "Mar", "Apr", "May"]
gx0, gw_, mw = 3.6, 9.15, 9.15 / 8
for i, m in enumerate(MON):
    text(s, gx0 + i * mw, 1.55, mw, 0.3, m, size=11, bold=True, color=MUTED, align=PP_ALIGN.CENTER)
    if i: arrow(s, gx0 + i * mw, 1.9, gx0 + i * mw, 6.45, color="E3ECEA", w=1, head=False)
today_x = gx0 + 2 * mw + mw * 15 / 31
TL = [("Research, PD & corrections", 0, 1.0, 0, 1.0, "done"),
      ("Curriculum: 16 missions, 32 objectives", 0.6, 1.9, 0.6, 1.8, "done"),
      ("Three games (MVS)", 0.5, 2.5, 0.5, 2.45, "done"),
      ("Learner path & journey", 1.5, 2.5, 2.1, 2.4, "done"),
      ("Backend, login, consent (M2)", 2.0, 2.9, 2.4, 2.45, "moved"),
      ("Learner model (synthetic)", 2.0, 3.5, 2.4, 2.45, "done"),
      ("Asta chat, adaptive, family", 2.4, 4.0, 2.4, 2.48, "done"),
      ("Live model run · Urdu · SUS", 3.0, 4.0, None, None, "plan"),
      ("Ethics approval", 3.0, 5.0, None, None, "plan"),
      ("Pilot with learners", 5.0, 6.5, None, None, "plan"),
      ("Android build", 6.0, 7.5, None, None, "plan"),
      ("Final defence", 7.4, 8.0, None, None, "plan")]
tl_ = []
for i, (nm, ps, pe, ds, de, st_) in enumerate(TL):
    y = 2.0 + i * 0.37
    lb = text(s, 0.6, y - 0.02, 2.95, 0.33, nm, size=10.5, bold=st_ != "plan", color=INK if st_ != "plan" else MUTED)
    pb = box(s, gx0 + ps * mw, y + 0.04, (pe - ps) * mw, 0.24, fill=None, line=MUTED, r=0.5, lw=1)
    grp = [lb, pb]
    if ds is not None:
        db = box(s, gx0 + ds * mw, y + 0.04, (de - ds) * mw, 0.24, fill=TEAL if st_ == "done" else HONEY, r=0.5)
        grp.append(db)
    tl_.append(tuple(grp))
tx_ = arrow(s, today_x, 1.85, today_x, 6.5, color=TERRA, w=2, head=False)
tlb = pill(s, today_x - 0.55, 6.5, 1.1, 0.32, "15 Dec", fill=TERRA, size=10)
lg = text(s, 0.6, 6.55, 6.0, 0.35, [[("▬ ", {"color": TEAL, "bold": True}), ("done   ", {}), ("▬ ", {"color": HONEY, "bold": True}),
                                    ("done after re-plan   ", {}), ("▭ ", {"color": MUTED, "bold": True}), ("planned", {})]], size=10.5, color=MUTED)
anim(s, tl_, "wipe", 0, 120, dur=400); anim(s, [tx_, tlb], "wipedown", 1700); anim(s, [lg], "fade", 1900)
notes(s, "Git history is the tracking evidence (54 commits on main, dated). M2 was missed in its first plan and delivered on 13 Dec after re-planning.")

# ======================================================================
# 22. Contribution & coordination
# ======================================================================
s = new_slide(MIST)
chrome(s, "Who built what, and how we re-planned", "Individual contribution", crit=5)
TM = [("SR", "Sajjad Ur Rehman", "AI, data & games", TEAL,
       ["Three game engines and worlds", "Evidence, adaptive engine, learner model", "Asta chat rules and relay"], "45 commits on main"),
      ("MA", "Muhammad Awais Abdullah", "Backend & accounts", RIVER,
       ["Supabase schema, RLS, consent policy", "Edge Functions (create, sign-in, reset)", "Parent sign-up and sign-in screens"], "9 commits · account test report"),
      ("NM", "Nafeel Mannan", "App testing & accessibility", PLUM,
       ["Owns the browser test runs and the demo", "Owns the accessibility audit (axe)", "Owns the usability test (SUS)"], "Demo and test-run owner")]
tm = []
for i, (ini, nm, role, c, items, ev) in enumerate(TM):
    x = 0.6 + i * 3.05
    cd = box(s, x, 1.6, 2.9, 4.0, fill=WHITE, r=0.06)
    av = box(s, x + 0.2, 1.8, 0.8, 0.8, fill=c, shape=MSO_SHAPE.OVAL)
    text(s, 0, 0, 0, 0, ini, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=av, font=HEAD)
    t1 = text(s, x + 1.12, 1.8, 1.7, 0.85, [[(nm, {"bold": True, "size": 13})], [(role, {"size": 10.5, "color": c})]], color=INK)
    t2 = text(s, x + 0.2, 2.8, 2.55, 1.9, [[("• " + it, {})] for it in items], size=11.5, color=INK, spacing=5)
    t3 = pill(s, x + 0.2, 4.95, 2.5, 0.4, ev, fill=MIST, color=c, size=9.5)
    tm.append((cd, av, t1, t2, t3))
rp = box(s, 9.85, 1.6, 2.9, 5.25, fill=DEEP, r=0.05)
rpt = text(s, 10.05, 1.75, 2.55, 5.0, [
    [("Re-planning", {"font": HEAD, "size": 17, "color": HONEY})],
    [("M2 missed (Dec): ", {"bold": True}), ("backend moved to Awais with a 5-day slice; delivered 13 Dec with live checks.", {})],
    [("Objective 2 revised: ", {"bold": True}), ("emotion profile → task-evidence model, agreed with the advisor.", {})],
    [("Contingency: ", {"bold": True}), ("every online feature has an offline fallback.", {})],
    [("Coordination: ", {"bold": True}), ("one owner per save and module; shared rules in CLAUDE.md; tests gate merges.", {})]],
    size=11.5, color=WHITE, spacing=7)
wk = text(s, 0.6, 5.85, 9.0, 1.0, [[("Each member explains the others' modules: ", {"bold": True}),
     ("rehearsed in the Q&A drill (05_PRESENTATION_SCRIPT.md).", {})]], size=12, color=INK)
anim(s, tm, "rise", 0, 220); anim(s, [rp, rpt], "fade", 900); anim(s, [wk], "fade", 1300)
notes(s, "Each member presents their own part. CHECK before the defence: Nafeel has no commits under his own git identity yet; add his task board, test-run logs or commits as evidence, or the committee may mark him down.")

# ======================================================================
# 23. Documentation (Rubric 6)
# ======================================================================
s = new_slide(WHITE)
chrome(s, "Documentation with one vocabulary and history", "Technical documentation", crit=6)
DOCS = [("file", "SRS", "v1.0 · 9 Dec → v1.1 draft", "Requirement IDs, priorities, status, TBD list"),
        ("layer", "SDS", "v1.0 · 9 Dec", "Architecture, data model, sequence and state diagrams"),
        ("clip", "Test plan & report", "v1.0 · 9 Dec; accounts 13 Dec", "Levels, TC-01…25, defects, untested areas"),
        ("book", "Project guide", "readme/project", "Routes, saves, what is built, known gaps"),
        ("game", "Game guides", "WAND_FAIR · TREASUREWISE · ADVENTURES", "Play, rules and verification per game"),
        ("list", "Curriculum v3", "readme/curriculum", "16 missions, 32 objectives, evidence contract"),
        ("star", "Art provenance", "readme/art/provenance", "Author, licence, AI assistance per asset"),
        ("history", "Version history", "git: 54 commits on main", "Revision tables in every document")]
dd = []
for i, (ic, h, v, d_) in enumerate(DOCS):
    x = 0.6 + (i % 4) * 3.07; y = 1.65 + (i // 4) * 2.05
    c = box(s, x, y, 2.9, 1.85, fill=MIST, r=0.08)
    ci = icon(s, ic, x + 0.2, y + 0.2, 0.6, fill=DEEP)
    tt = text(s, x + 0.95, y + 0.2, 1.85, 0.7, [[(h, {"bold": True, "size": 14})], [(v, {"size": 9.5, "color": TEAL})]], color=INK)
    t2 = text(s, x + 0.2, y + 0.98, 2.55, 0.8, d_, size=11, color=INK)
    dd.append((c, ci[0], ci[1], tt, t2))
gl = box(s, 0.6, 5.85, 12.15, 1.0, fill=HONEYL, r=0.1)
glt = text(s, 0, 0, 0, 0, [[("Shared glossary: ", {"bold": True}), ("support band · transfer / new context · first try · assisted · repair · keeper · lantern · slot · shells are pretend.  ", {}),
                           ("AI disclosure: ", {"bold": True}), ("Claude assisted parts of the code and documents; every change was reviewed and tested, and AI use is recorded per asset.", {})]],
           size=11.5, color="5C3B05", shape=gl, margin=0.2, anchor=MSO_ANCHOR.MIDDLE)
anim(s, dd, "zoom", 0, 120); anim(s, [gl], "fade", 1200)

# ======================================================================
# 24. Thank you
# ======================================================================
s = new_slide(DEEP); transition(s, "fade")
bg2 = img_cover(s, P("img", "teamwork_garden.png"), 0, 0, SW, SH)
v2 = box(s, 0, 0, SW, SH, fill=DEEP, alpha=78)
a1 = img(s, P("av", "asta3.png"), 9.3, 1.4, h=5.4)
t1 = text(s, 0.8, 2.0, 8.0, 1.2, "Thank you", size=60, color=WHITE, font=HEAD)
t2 = text(s, 0.8, 3.25, 7.8, 1.2, "Questions, then the live demo. Ask Asta anything, except the answer.", size=20, color="DCEBE7")
chips = []
for i, (lbl, c) in enumerate([("Pretend money only", TERRA), ("Rules decide, model advises", TEAL2), ("Every fallback tested", HONEY)]):
    chips.append(pill(s, 0.8 + i * 2.75, 4.6, 2.6, 0.45, lbl, fill=c, size=11.5))
anim(s, [v2], "fade", 0); anim(s, [t1, t2], "rise", 300, 250); anim(s, chips, "zoom", 900, 150); anim(s, [a1], "rise", 500, dur=800)
COUNTER[0] += 1

# ---------- move hidden detail slides to the end ----------
sldIdLst = prs.slides._sldIdLst
ids = list(sldIdLst)
detail_ids = [x for x in ids if prs.slides.get(int(x.get("id"))) in DSL.values()]
for x in detail_ids:
    sldIdLst.remove(x); sldIdLst.append(x)

# slide numbers in footers were assigned at creation; fix them to final order
for i, s in enumerate(prs.slides, start=1):
    for sh in s.shapes:
        if sh.has_text_frame and sh.left == Inches(12.1) and sh.top == Inches(7.08):
            sh.text_frame.paragraphs[0].runs[0].text = str(i)

apply_motion()
prs.core_properties.title = "Knovera — FYDP Mid Defence"
prs.core_properties.author = "Knovera team"
prs.save(OUT)
print("saved", OUT, len(prs.slides), "slides")
