"""Builds fydp/out/*.docx from the Markdown sources and the slide deck .pptx.

Run from the repo root:  python fydp/build/build_docs.py
Needs python-docx and python-pptx. Diagrams must exist (make_diagrams.py).
Supports the small Markdown subset used in fydp/*.md: headings, paragraphs,
bullets, numbered lists, tables, images, **bold**, `code`, block quotes and
a <!-- cover --> ... <!-- /cover --> title page.
"""
import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Inches, Cm

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "out"
OUT.mkdir(exist_ok=True)
NAVY = RGBColor(0x1F, 0x3A, 0x5F)


def inline(par, text, size=None):
    for part in re.split(r"(\*\*[^*]+\*\*|`[^`]+`|\*[^*\s][^*]*\*)", text):
        if not part:
            continue
        if part.startswith("**"):
            r = par.add_run(part[2:-2]); r.bold = True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            r = par.add_run(part[1:-1]); r.italic = True
        elif part.startswith("`"):
            r = par.add_run(part[1:-1]); r.font.name = "Consolas"; r.font.size = Pt(9)
        else:
            r = par.add_run(part)
        if size and not part.startswith("`"):
            r.font.size = Pt(size)


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def add_toc(doc):
    p = doc.add_paragraph()
    r = p.add_run()
    for tag, text in (("begin", None), (None, 'TOC \\o "1-3" \\h \\z \\u'), ("separate", None), ("end", None)):
        if tag:
            el = OxmlElement("w:fldChar"); el.set(qn("w:fldCharType"), tag); r._r.append(el)
            if tag == "separate":
                t = OxmlElement("w:t"); t.text = "Right-click and choose Update Field to build the table of contents."
                r._r.append(t)
        else:
            el = OxmlElement("w:instrText"); el.set(qn("xml:space"), "preserve"); el.text = text; r._r.append(el)


def table(doc, rows):
    cells = [[c.strip() for c in r.strip().strip("|").split("|")] for r in rows]
    cells = [r for r in cells if not all(re.fullmatch(r":?-{2,}:?", c) for c in r)]
    n = max(len(r) for r in cells)
    t = doc.add_table(rows=len(cells), cols=n)
    t.style = "Table Grid"
    for i, r in enumerate(cells):
        for j in range(n):
            c = t.cell(i, j)
            c.text = ""
            inline(c.paragraphs[0], r[j] if j < len(r) else "", 8.5)
            if i == 0:
                for run in c.paragraphs[0].runs:
                    run.bold = True
                shade(c, "DCE6F0")
    doc.add_paragraph()


def md_to_docx(src: Path, dst: Path):
    doc = Document()
    st = doc.styles["Normal"]; st.font.name = "Cambria"; st.font.size = Pt(11)
    for lvl, size in ((1, 16), (2, 13), (3, 11.5)):
        h = doc.styles[f"Heading {lvl}"]; h.font.color.rgb = NAVY; h.font.size = Pt(size); h.font.name = "Cambria"
    for s in doc.sections:
        s.left_margin = s.right_margin = Inches(1)
    lines = src.read_text(encoding="utf-8").splitlines()
    i, in_cover, toc_done, code = 0, False, False, False
    while i < len(lines):
        ln = lines[i]
        if ln.strip() == "<!-- cover -->":
            in_cover = True; i += 1; continue
        if ln.strip() == "<!-- /cover -->":
            in_cover = False
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
            h = doc.add_paragraph(); h.add_run("Table of Contents").bold = True
            add_toc(doc)
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
            toc_done = True; i += 1; continue
        if in_cover:
            if ln.strip():
                p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                big = ln.strip() in ("Software Requirements Specification", "Software Design Specification",
                                     "Test Plan and Initial Verification Report")
                r = p.add_run(ln.strip()); r.font.color.rgb = NAVY
                r.font.size = Pt(22 if big else 15 if ln.startswith("KNOVERA") else 12)
                r.bold = big or ln.strip() == "Annex-B"
                if ln.strip() == "Final Year Project":
                    p.paragraph_format.space_before = Pt(60)
            i += 1; continue
        if ln.startswith("```"):
            code = not code; i += 1; continue
        if code:
            p = doc.add_paragraph(); r = p.add_run(ln); r.font.name = "Consolas"; r.font.size = Pt(9)
            i += 1; continue
        m = re.match(r"^(#{1,4}) (.*)", ln)
        if m:
            doc.add_heading(m.group(2), level=min(len(m.group(1)), 3)); i += 1; continue
        if ln.startswith("|"):
            rows = []
            while i < len(lines) and lines[i].startswith("|"):
                rows.append(lines[i]); i += 1
            table(doc, rows); continue
        m = re.match(r"^!\[(.*?)\]\((.*?)\)", ln.strip())
        if m:
            img = ROOT / m.group(2)
            if img.exists():
                doc.add_picture(str(img), width=Inches(6.3))
                doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
                cap = doc.add_paragraph(); cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = cap.add_run("Figure: " + m.group(1)); r.italic = True; r.font.size = Pt(9)
            i += 1; continue
        m = re.match(r"^(\s*)[-*] (.*)", ln)
        if m:
            p = doc.add_paragraph(style="List Bullet"); inline(p, m.group(2)); i += 1; continue
        m = re.match(r"^(\s*)(\d+)\. (.*)", ln)
        if m:
            p = doc.add_paragraph(); p.paragraph_format.left_indent = Cm(0.9)
            p.paragraph_format.first_line_indent = Cm(-0.6)
            inline(p, f"{m.group(2)}.  {m.group(3)}"); i += 1; continue
        if ln.startswith(">"):
            p = doc.add_paragraph(); p.paragraph_format.left_indent = Cm(1); inline(p, ln.lstrip("> "))
            for r in p.runs: r.italic = True
            i += 1; continue
        if ln.strip() in ("---", ""):
            i += 1; continue
        if ln.strip().startswith("<!--"):
            i += 1; continue
        inline(doc.add_paragraph(), ln.strip()); i += 1
    doc.save(dst)
    print("wrote", dst)


# --- Slide deck --------------------------------------------------------------
def deck(dst: Path):
    from pptx import Presentation
    from pptx.util import Inches as I, Pt as P
    from pptx.dml.color import RGBColor as C
    from pptx.enum.shapes import MSO_SHAPE

    prs = Presentation()
    prs.slide_width, prs.slide_height = I(13.333), I(7.5)
    blank = prs.slide_layouts[6]
    navy, teal, ink, grey, gold = C(0x1F, 0x3A, 0x5F), C(0x0F, 0x76, 0x6E), C(0x1F, 0x2A, 0x37), C(0x6B, 0x72, 0x80), C(0xB7, 0x79, 0x1F)

    def base(title, kicker=None, notes=""):
        s = prs.slides.add_slide(blank)
        bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, I(0.12))
        bar.fill.solid(); bar.fill.fore_color.rgb = teal; bar.line.fill.background()
        if kicker:
            tb = s.shapes.add_textbox(I(0.6), I(0.35), I(12), I(0.4)).text_frame
            tb.text = kicker.upper(); r = tb.paragraphs[0].runs[0]; r.font.size = P(12); r.font.bold = True; r.font.color.rgb = gold
        tb = s.shapes.add_textbox(I(0.6), I(0.7), I(12.2), I(0.9)).text_frame
        tb.word_wrap = True; tb.text = title
        r = tb.paragraphs[0].runs[0]; r.font.size = P(30); r.font.bold = True; r.font.color.rgb = navy
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        return s

    def bullets(s, items, x=0.6, y=1.75, w=12.1, h=5.3, size=19):
        tf = s.shapes.add_textbox(I(x), I(y), I(w), I(h)).text_frame; tf.word_wrap = True
        for k, it in enumerate(items):
            p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
            sub = it.startswith("  ")
            p.level = 1 if sub else 0
            txt = it.strip()
            for part in re.split(r"(\*\*[^*]+\*\*)", "• " + txt if not sub else "– " + txt):
                if not part: continue
                r = p.add_run(); r.text = part.strip("*") if part.startswith("**") else part
                r.font.bold = part.startswith("**"); r.font.size = P(size - 3 if sub else size); r.font.color.rgb = ink
            p.space_after = P(8)

    def grid(s, rows, x=0.6, y=1.75, w=12.1, size=13, col_w=None):
        t = s.shapes.add_table(len(rows), len(rows[0]), I(x), I(y), I(w), I(0.45 * len(rows))).table
        if col_w:
            for j, cw in enumerate(col_w): t.columns[j].width = I(cw)
        for i, row in enumerate(rows):
            for j, val in enumerate(row):
                c = t.cell(i, j); c.text = val
                for p in c.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = P(size); r.font.bold = i == 0
                        r.font.color.rgb = C(255, 255, 255) if i == 0 else ink
                c.fill.solid(); c.fill.fore_color.rgb = navy if i == 0 else (C(0xF3, 0xF6, 0xF9) if i % 2 else C(255, 255, 255))

    def picture(s, name, x=0.9, y=1.6, h=5.6, w=None):
        p = ROOT / "diagrams" / name
        if p.exists():
            if w:
                s.shapes.add_picture(str(p), I(x), I(y), width=I(w))
            else:
                s.shapes.add_picture(str(p), I(x), I(y), height=I(h))

    # 1 Title
    s = prs.slides.add_slide(blank)
    bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg.fill.solid(); bg.fill.fore_color.rgb = navy; bg.line.fill.background()
    tf = s.shapes.add_textbox(I(0.9), I(2.0), I(11.5), I(4)).text_frame; tf.word_wrap = True
    for k, (txt, sz, b, col) in enumerate([
        ("KNOVERA", 54, True, C(255, 255, 255)),
        ("Practising money and people decisions through story games", 24, False, C(0xE6, 0xF4, 0xF1)),
        ("FYDP Mid Defense · 18 December 2026", 16, False, C(0xFD, 0xF3, 0xE1)),
        ("Sajjad Ur Rehman (460525) · Muhammad Awais Abdullah (456276) · Nafeel Mannan (455323)", 14, False, C(255, 255, 255)),
        ("Advisor: Dr. Farzana Jabeen · Co-Advisor: Dr. Tahira Leshari · SEECS, NUST", 14, False, C(255, 255, 255))]):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        r = p.add_run(); r.text = txt; r.font.size = P(sz); r.font.bold = b; r.font.color.rgb = col
        p.space_after = P(14)
    s.notes_slide.notes_text_frame.text = "0:20 Sajjad. At PD we proposed KNOVERA; today: what works, what changed, why."

    s = base("Young learners meet money decisions with nowhere safe to practise", "Problem",
             "0:50 Sajjad. The gap is practice and transfer, not definitions.")
    bullets(s, ["Game purchases, saving for something, sharing with family: real decisions, no rehearsal",
                "Classroom programmes teach **what** saving means, rarely **how to decide** when numbers change",
                "SBP Financial Education Roadmap 2025–29 still cites the **2014** literacy measure (26% of adults); K-FIS 2024 uses a different index (not directly comparable)",
                "Decisions involve **people**: listening, asking before committing, repairing a plan",
                "Our goal: **transfer**, making a good choice in a situation never seen before"])

    s = base("Objectives: what we proposed at PD and where we are", "Scope revision (agreed with advisor)",
             "1:30 Sajjad. Most important slide. Own the gap. Mention the advisor approval date.")
    grid(s, [["PD objective", "Status 18 Dec", "Why"],
             ["1. Interactive money education", "BUILT: 3 games, 15 levels, transfer variants", "—"],
             ["2. Financial + emotional + cognitive profile", "REVISED → task-evidence learner model (designed)", "Clicks cannot validly reveal feelings; PD ethics: \"no labels\""],
             ["3. Research-grounded advice ≥90%", "PARTLY: teacher & parent summaries; sourced tips designed", "Advice must rest on reviewed evidence"],
             ["M2: backend, login, consent (Dec)", "NOT MET → designed, Feb 2027", "No child data leaves the device before consent + ethics"]],
         size=14, col_w=[3.4, 4.4, 4.3])

    s = base("Method: one learning loop, built in two-week sprints", "Methodology", "0:50 Sajjad.")
    picture(s, "03_learning_loop.png", x=0.6, y=1.6, h=5.6)
    bullets(s, ["**Agile**, 2-week sprints, each ends with a tested route",
                "**Transfer variants:** one changed fact makes yesterday's right answer wrong",
                "Help explains the **method**, never the answer",
                "Difficulty = support band (Foundation · Developing · Advanced)"], x=7.0, y=2.0, w=5.8, size=17)

    s = base("Architecture: pure engines, injected storage, one writer per save", "System architecture",
             "1:30 Sajjad. UI asks engine for a transition; engines have no browser APIs -> Android reuse.")
    picture(s, "01_architecture.png", x=0.4, y=1.55, w=8.9)
    bullets(s, ["TypeScript 5.9", "React Native Web + Expo 55 (web → Android)", "Zod 4: validate every save",
                "Vitest 5 · Playwright 1.56"], x=9.4, y=2.0, w=3.7, size=15)

    s = base("Engineering for evidence you can trust", "Key design decisions", "1:00 Sajjad.")
    bullets(s, ["**Idempotent actions:** repeat ID, double-click or reload never double-awards (`recordAttempt`)",
                "**Versioned saves + migrations:** Wand v1→v2, Teamwork v1→v2",
                "**Unreadable save kept**, never overwritten: \"progress unavailable\" + recovery",
                "**Evidence separation:** first try · retry · help · repair · new-context",
                "**Versioned answer keys:** a changed key = new scenario ID; old answers still resolve",
                "**Whole-unit money math** with a declared unit (shells)"])

    s = base("MVS live demo (4 minutes)", "Minimum viable solution", "4:00 Nafeel. Follow 06_DEMO_SCRIPT.md. Backup video if anything fails.")
    bullets(s, ["Today → Map: 15 levels across three games, read-only from three saves",
                "Treasurewise budget: hint on different numbers, right sum with wrong plan",
                "Reload: no double charge",
                "Notice board: one changed fact → a different right choice (transfer)",
                "Teacher view: first try / retries / help / repair, never reflections → assign",
                "Phone width + keyboard only"])

    s = base("Implementation status against PD modules", "Progress", "0:50 Nafeel. Honest status.")
    grid(s, [["PD module", "Status"],
             ["M1 Child app + scenarios", "Implemented, browser-tested"],
             ["M2 Weekly real-life tasks, animations", "Animations done · weekly tasks designed"],
             ["M3 Backend, login, consent", "Designed (SDS §6.4)"],
             ["M4 Activity tracking", "Implemented on device (attempt records) · sync designed"],
             ["M5 Profile engine", "Revised → task-evidence learner model, designed"],
             ["M6 Advice engine", "Designed: sourced tips, no AI text for children"],
             ["M7 Parent dashboard", "Local parent + teacher views implemented · login designed"],
             ["M8 Pilot", "Awaiting ethics approval"]], size=15, col_w=[5.0, 7.1])

    s = base("Testing and verification", "Initial testing", "1:10 Nafeel. Add coverage / axe / SUS if done.")
    grid(s, [["Suite", "Result (9 Dec 2026)"],
             ["TypeScript strict typecheck", "0 errors"],
             ["Vitest unit / domain tests", "155 / 155 pass (15 files)"],
             ["Playwright browser tests", "153 / 154 runs pass, 1 skipped (desktop + 390 px, keyboard)"],
             ["Coverage · axe · SUS", "Pending, 12–13 Dec"],
             ["Children · devices · network", "Not tested yet (ethics approval)"]], size=16, col_w=[5.0, 7.1], y=1.7)
    bullets(s, ["Every engine rule: empty · corrupt · old-version · repeated action · boundary amounts"], y=5.0, size=17)

    s = base("Data design and the Phase 2 backend", "Data", "1:00 Awais.")
    picture(s, "05_data_model.png", x=0.4, y=1.55, h=5.4)
    bullets(s, ["Supabase Postgres + RLS", "families · consents · attempt_events · tips · tip_reviews",
                "Outbox sync, upsert on event_id", "No nickname or free text sent", "Parent can delete everything"],
            x=8.6, y=1.9, w=4.5, size=15)

    s = base("Objective 2: a task-evidence learner model", "Design", "0:40 Sajjad.")
    bullets(s, ["**Predict:** will this learner need support on the next encounter of the same idea?",
                "**Features:** first try, retries, help used, transfer result (no mood, no speed)",
                "**Baselines:** prevalence and each single signal; combined logistic regression",
                "**Evaluation:** split by learner and by time; log loss with 95% CI; target ≥10% relative gain",
                "**Synthetic learners** until ethics approval, labelled as such",
                "Output is a teacher suggestion, never a label on the child"])

    s = base("Privacy, ethics and AI disclosure", "Responsible design", "0:30 Awais.")
    bullets(s, ["Pretend money only. No banking, no payments, no pocket money assumed",
                "Nickname only. No photos, location, mood polls or personality scores",
                "Adults see summaries; a child's reflections never leave the child's view",
                "Adult PIN: salted SHA-256, local screen gate, **not** authentication",
                "AI assistance (Claude) was used for parts of the code and documents; the team reviewed and tested every change",
                "Original characters and art; provenance recorded"])

    s = base("Plan to the final defense", "Schedule and risks", "0:40 Awais.")
    picture(s, "08_timeline.png", x=0.5, y=1.6, h=4.2)
    bullets(s, ["Risk: ethics approval timing → apply in January",
                "Risk: browser storage loss → consented sync",
                "Risk: capacity → one owner per module"], x=0.6, y=5.9, w=12, size=15)

    s = base("Thank you. Questions?", None, "")
    bullets(s, ["Documents: SRS v1.0 · SDS v1.0 · Test Plan and Report v1.0",
                "Code: TypeScript monorepo, 4 domain packages, 155 unit + 99 browser tests, all passing"], y=3.0)
    prs.save(dst)
    print("wrote", dst)


if __name__ == "__main__":
    md_to_docx(ROOT / "02_SRS.md", OUT / "Knovera_SRS.docx")
    md_to_docx(ROOT / "03_SDS.md", OUT / "Knovera_SDS.docx")
    md_to_docx(ROOT / "04_TEST_PLAN_AND_REPORT.md", OUT / "Knovera_Test_Report.docx")
    md_to_docx(ROOT / "01_BRUTAL_REVIEW_AND_7_DAY_PLAN.md", OUT / "Knovera_Review_and_Plan.docx")
    deck(OUT / "Knovera_Mid_Defense.pptx")
