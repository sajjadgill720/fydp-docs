"""Draws every FYDP diagram as a PNG in fydp/diagrams.

Run from the repo root:  python fydp/build/make_diagrams.py
Only matplotlib is needed. Every diagram is drawn from the real code layout
(apps/mobile, packages/*) as of 9 December 2026.
"""
from pathlib import Path
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Ellipse, FancyArrowPatch

OUT = Path(__file__).resolve().parent.parent / "diagrams"
OUT.mkdir(exist_ok=True)

INK = "#1f2a37"
TEAL = "#0f766e"
GOLD = "#b7791f"
ROSE = "#b4434b"
SKY = "#2b6cb0"
GREY = "#6b7280"
FILL = {"teal": "#e6f4f1", "gold": "#fdf3e1", "rose": "#fbe9ea", "sky": "#e8f0fb", "grey": "#f1f2f4"}
EDGE = {"teal": TEAL, "gold": GOLD, "rose": ROSE, "sky": SKY, "grey": GREY}


def canvas(w, h):
    fig, ax = plt.subplots(figsize=(w, h), dpi=160)
    ax.set_xlim(0, w * 10)
    ax.set_ylim(0, h * 10)
    ax.axis("off")
    return fig, ax


def box(ax, x, y, w, h, text, tone="teal", size=9, bold=False, dashed=False):
    ax.add_patch(
        FancyBboxPatch(
            (x, y), w, h,
            boxstyle="round,pad=0.4,rounding_size=1.2",
            linewidth=1.4, edgecolor=EDGE[tone], facecolor=FILL[tone],
            linestyle="--" if dashed else "-",
        )
    )
    ax.text(x + w / 2, y + h / 2, text, ha="center", va="center", fontsize=size,
            color=INK, fontweight="bold" if bold else "normal", wrap=True)
    return (x, y, w, h)


def arrow(ax, p, q, text="", color=INK, style="-|>", dashed=False, size=7.5, curve=0.0):
    ax.add_patch(FancyArrowPatch(p, q, arrowstyle=style, mutation_scale=12, color=color,
                                 linewidth=1.2, linestyle="--" if dashed else "-",
                                 connectionstyle=f"arc3,rad={curve}"))
    if text:
        ax.text((p[0] + q[0]) / 2, (p[1] + q[1]) / 2 + 1.0, text, fontsize=size,
                ha="center", va="bottom", color=GREY, style="italic")


def title(ax, w, h, t, sub=""):
    ax.text(w * 5, h * 10 - 2.5, t, ha="center", va="top", fontsize=13, fontweight="bold", color=INK)
    if sub:
        ax.text(w * 5, h * 10 - 6.0, sub, ha="center", va="top", fontsize=8.5, color=GREY)


def save(fig, name):
    fig.savefig(OUT / name, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("wrote", OUT / name)


# 1. Layered architecture ----------------------------------------------------
def architecture():
    W, H = 12, 9.6
    fig, ax = canvas(W, H)
    title(ax, W, H, "Knovera system architecture (implemented)",
          "Browser-only. Presentation asks a pure engine for a transition and renders the result.")
    # layer bands
    bands = [
        (62, "PRESENTATION  apps/mobile  (Expo + React Native Web)", "sky"),
        (36, "DOMAIN  packages/*  (pure TypeScript, no browser APIs)", "teal"),
        (13, "PERSISTENCE  (injected KeyStore -> browser localStorage)", "gold"),
    ]
    for y, label, tone in bands:
        ax.add_patch(FancyBboxPatch((2, y), 116, 20, boxstyle="round,pad=0.3,rounding_size=1.5",
                                    facecolor=FILL[tone], edgecolor=EDGE[tone], linewidth=1, alpha=0.45))
        ax.text(4, y + 18.2, label, fontsize=8.5, fontweight="bold", color=EDGE[tone], va="top")
    # presentation
    box(ax, 5, 64, 18, 11, "App.tsx\nquery-parameter\nrouter", "sky", 8)
    box(ax, 27, 64, 20, 11, "Learner pages\nToday · Map ·\nJourney · Games", "sky", 8)
    box(ax, 51, 64, 20, 11, "Game UIs\nWandGame · Treasurewise\n· Teamwork garden", "sky", 8)
    box(ax, 75, 64, 19, 11, "Adult workspace\n(PIN gate, parent &\nteacher summaries)", "sky", 8)
    box(ax, 98, 64, 17, 11, "Shared UI\nmotion · brand ·\nAsta guide", "sky", 8)
    # domain
    box(ax, 5, 38, 24, 11, "wandfair\nengine · duel (seeded)\nownership · transfer", "teal", 8)
    box(ax, 33, 38, 25, 11, "treasurewise\ncurriculum · finance · engine\nassessment · notices", "teal", 8)
    box(ax, 62, 38, 22, 11, "teamwork\nengine · season\n· crossing", "teal", 8)
    box(ax, 88, 38, 27, 11, "journey (read-only)\nregistry · slots · records\n· insights", "teal", 8)
    # persistence
    box(ax, 5, 15, 33, 10, "Zod schemas + versioned\nmigrations (v1 -> v2)", "gold", 8)
    box(ax, 42, 15, 33, 10, "Save slots: active · recovery ·\nreplay (one owner per key)", "gold", 8)
    box(ax, 79, 15, 36, 10, "window.localStorage\n(this browser only, no server)", "gold", 8)
    # arrows
    for x in (62, 38):
        pass
    arrow(ax, (61, 64), (45, 49.6))
    ax.text(40, 56.5, "transition(state, action)", fontsize=7.5, color=GREY, style="italic", ha="right")
    arrow(ax, (37, 64), (100, 49.6), curve=-0.12)
    ax.text(92, 58.5, "journeyStatus(store)", fontsize=7.5, color=GREY, style="italic")
    arrow(ax, (84, 64), (45, 49.6), "", dashed=True, curve=0.15)
    arrow(ax, (45, 38), (22, 25.6), "parse / migrate")
    arrow(ax, (73, 38), (58, 25.6), "write own key")
    arrow(ax, (101, 38), (97, 25.6), "read all keys")
    arrow(ax, (75, 20), (78.5, 20), "")
    ax.text(60, 4.5, "Rule: packages/* never import apps/* and never touch window, document or localStorage. "
            "Storage is passed in, so the same engines can run in a later Android build.",
            ha="center", fontsize=7.8, color=GREY)
    save(fig, "01_architecture.png")


# 2. Use cases --------------------------------------------------------------
def usecases():
    W, H = 12, 8.4
    fig, ax = canvas(W, H)
    title(ax, W, H, "Use case diagram", "Solid = implemented and browser-tested.  Dashed = designed, not built.")
    ax.add_patch(FancyBboxPatch((22, 4), 76, 70, boxstyle="round,pad=0.3,rounding_size=2",
                                facecolor="white", edgecolor=GREY, linewidth=1.2))
    ax.text(60, 72, "Knovera (browser app)", ha="center", fontsize=9, fontweight="bold", color=GREY)

    def actor(x, y, name):
        ax.add_patch(plt.Circle((x, y + 7), 2.0, fill=False, color=INK, lw=1.3))
        ax.plot([x, x], [y + 5, y], color=INK, lw=1.3)
        ax.plot([x - 3, x + 3], [y + 3.5, y + 3.5], color=INK, lw=1.3)
        ax.plot([x, x - 2.5], [y, y - 4], color=INK, lw=1.3)
        ax.plot([x, x + 2.5], [y, y - 4], color=INK, lw=1.3)
        ax.text(x, y - 7, name, ha="center", fontsize=9, fontweight="bold")

    actor(9, 52, "Learner")
    actor(111, 55, "Parent")
    actor(111, 25, "Teacher")

    def uc(x, y, t, dashed=False, tone="teal"):
        ax.add_patch(Ellipse((x, y), 30, 7.5, facecolor=FILL[tone], edgecolor=EDGE[tone], lw=1.2,
                             linestyle="--" if dashed else "-"))
        ax.text(x, y, t, ha="center", va="center", fontsize=7.6)
        return (x, y)

    L = [uc(42, 65, "Create nickname (Meet Asta)"), uc(42, 56, "Follow learner path (Today/Map)"),
         uc(42, 47, "Play a game level (decide)"), uc(42, 38, "Ask Asta for a hint / example"),
         uc(42, 29, "Try a changed-context variant"), uc(42, 20, "Review own Journey"),
         uc(42, 11, "Recover an unreadable save")]
    for (x, y) in L:
        arrow(ax, (13, 52), (x - 15, y), style="-")
    P = [uc(80, 63, "Unlock adults' area (local PIN)", tone="sky"), uc(80, 53, "View parent summary", tone="sky"),
         uc(80, 43, "Read sourced parent tips", True, "rose"), uc(80, 33, "View teacher report", tone="sky"),
         uc(80, 23, "Assign a follow-up encounter", tone="sky"), uc(80, 13, "Give consent / sync devices", True, "rose")]
    for i, (x, y) in enumerate(P):
        if i in (0, 1, 2, 5):
            arrow(ax, (108, 57), (x + 15, y), style="-")
        if i in (0, 3, 4):
            arrow(ax, (108, 27), (x + 15, y), style="-")
    save(fig, "02_use_cases.png")


# 3. Learning loop -----------------------------------------------------------
def loop():
    import math
    W, H = 9, 8
    fig, ax = canvas(W, H)
    title(ax, W, H, "The learning loop every activity follows")
    steps = [("1  Story", "a person, a place,\na need", "sky"),
             ("2  Real decision", "trade-off with\npretend money", "teal"),
             ("3  Visible consequence", "world / ledger\nchanges", "gold"),
             ("4  Asta explains", "method, never\nthe bare answer", "teal"),
             ("5  Optional reflection", "private, unscored", "grey"),
             ("6  Next level / variant", "changed constraint\n(transfer)", "rose")]
    cx, cy, r = 45, 36, 24
    pts = []
    for i, (t, s, tone) in enumerate(steps):
        a = math.pi / 2 - i * 2 * math.pi / len(steps)
        x, y = cx + r * math.cos(a), cy + r * math.sin(a)
        pts.append((x, y))
        box(ax, x - 11, y - 5.5, 22, 11, f"{t}\n{s}", tone, 7.6)
    for i in range(len(pts)):
        p, q = pts[i], pts[(i + 1) % len(pts)]
        arrow(ax, (p[0] + (q[0] - p[0]) * 0.33, p[1] + (q[1] - p[1]) * 0.33),
              (p[0] + (q[0] - p[0]) * 0.67, p[1] + (q[1] - p[1]) * 0.67), color=GREY)
    ax.text(cx, cy, "first try, retries,\nhelp used, repairs and\nnew-context answers\nare stored separately",
            ha="center", va="center", fontsize=8, color=INK, style="italic")
    save(fig, "03_learning_loop.png")


# 4. Sequence ---------------------------------------------------------------
def sequence():
    W, H = 12, 8
    fig, ax = canvas(W, H)
    title(ax, W, H, "Sequence: learner answers a Treasurewise budget encounter")
    lanes = [("Learner", 10), ("Encounter UI\n(Treasurewise.tsx)", 34), ("Engine\n(treasurewise/engine.ts)", 60),
             ("Zod schema\n(model.ts)", 84), ("localStorage\n(treasurewise.harbor.v1)", 108)]
    for name, x in lanes:
        box(ax, x - 9, 66, 18, 8, name, "sky" if x < 40 else "teal" if x < 90 else "gold", 7.5, True)
        ax.plot([x, x], [3, 66], color=GREY, lw=0.9, ls=":")
    msgs = [
        (10, 34, 61, "enter amount, pick option + reason"),
        (34, 60, 55, "evaluate(scenario, answer, option, reason, variation, assisted)"),
        (60, 60, 49, "arithmetic? reasoning? -> Attempt {id, correct, assisted}"),
        (60, 34, 43, "Attempt"),
        (34, 60, 37, "recordAttempt(save, attempt)  -- same id twice = no change"),
        (60, 60, 31, "correct first time -> apply chapter ledger effect once"),
        (60, 84, 25, "SaveSchema.parse on next read"),
        (60, 34, 19, "next Save"),
        (34, 108, 13, "setItem(key, JSON)  -- UI layer only"),
        (34, 10, 7, "show consequence + Asta explanation (announced)"),
    ]
    for a, b, y, t in msgs:
        if a == b:
            ax.add_patch(FancyArrowPatch((a, y + 1.5), (a, y - 1.5), connectionstyle="arc3,rad=-1.6",
                                         arrowstyle="-|>", mutation_scale=10, color=INK, lw=1))
            ax.text(a + 5, y, t, fontsize=7.4, va="center", color=INK)
        else:
            arrow(ax, (a, y), (b, y), "", dashed=(b < a))
            ax.text((a + b) / 2, y + 0.8, t, fontsize=7.4, ha="center", va="bottom", color=INK)
    save(fig, "04_sequence_answer.png")


# 5. Data model --------------------------------------------------------------
def data_model():
    W, H = 12, 8
    fig, ax = canvas(W, H)
    title(ax, W, H, "Data model: browser save keys and their owners",
          "Each game writes only its own key. Journey and adult views only read.")

    def entity(x, y, w, name, fields, tone):
        h = 4 + 3.0 * len(fields)
        ax.add_patch(FancyBboxPatch((x, y - h), w, h, boxstyle="round,pad=0.2,rounding_size=0.8",
                                    facecolor=FILL[tone], edgecolor=EDGE[tone], lw=1.3))
        ax.add_patch(FancyBboxPatch((x, y - 4), w, 4, boxstyle="round,pad=0.2,rounding_size=0.8",
                                    facecolor=EDGE[tone], edgecolor=EDGE[tone]))
        ax.text(x + w / 2, y - 2, name, ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")
        for i, f in enumerate(fields):
            ax.text(x + 1.2, y - 6 - i * 3.0, f, fontsize=7, va="center", color=INK, family="monospace")
        return (x, y - h, w, h)

    entity(3, 70, 36, "knovera.repair-wands.v1  (schema 2)",
           ["version: 2", "energy / stars / seals", "keepers[budget|...]: freed", "answers[]: first|retry|transfer",
            "assisted: boolean", "awardKeys[] (no double award)"], "rose")
    entity(43, 70, 36, "treasurewise.harbor.v1",
           ["attempts[]: scenarioId@version", "  amount, option, reason", "  supported, retry", "transactions[] (shells)",
            "assignments[] (teacher)", "helpExposure{}"], "teal")
    entity(83, 70, 34, "knovera.teamwork.v1  (schema 2)",
           ["version: 2 (v1 migrated)", "actions[] (repeat-safe ids)", "plan: reuse|pause", "crossing booking",
            "seasons[spring|autumn]", "reflection (never shown to adults)"], "gold")
    entity(3, 30, 36, "knovera.adventures.profile.v1",
           ["alias (nickname only)", "reducedMotion: boolean", "writers: homepage, Meet Asta"], "sky")
    entity(43, 30, 36, "*.active-slot / .recovery.* / replay",
           ["pointer to the live slot", "unreadable save kept here", "'Play from start' = new slot"], "grey")
    entity(83, 30, 34, "knovera.local-adult-pin.v1",
           ["salt + SHA-256(pin)", "local screen gate only", "not authentication"], "grey")
    box(ax, 40, 4, 40, 7, "packages/journey  readGameSaves(store)  -> 15 levels, quests, records", "teal", 7.6)
    for x in (21, 61, 100):
        arrow(ax, (x, 46), (60, 11.6), "", color=GREY, dashed=True)
    save(fig, "05_data_model.png")


# 6. Save lifecycle state machine -------------------------------------------
def save_states():
    W, H = 12, 6.5
    fig, ax = canvas(W, H)
    title(ax, W, H, "State diagram: reading a save (every game)")
    box(ax, 3, 30, 16, 9, "raw string\nfrom store", "grey", 8)
    box(ax, 27, 30, 16, 9, "JSON.parse +\nZod safeParse", "teal", 8)
    box(ax, 53, 48, 20, 9, "current version\n-> use as is", "teal", 8)
    box(ax, 53, 30, 20, 9, "old version\n-> migrate (v1 -> v2)", "gold", 8)
    box(ax, 53, 11, 20, 9, "unreadable\n-> keep original", "rose", 8)
    box(ax, 83, 48, 20, 9, "game state\n(rendered)", "sky", 8)
    box(ax, 83, 11, 32, 9, "recovery slot + 'progress unavailable'\n(never overwritten, never reset)", "rose", 8)
    box(ax, 3, 11, 16, 9, "empty\n-> fresh save", "grey", 8)
    arrow(ax, (19, 34.5), (27, 34.5))
    arrow(ax, (43, 36), (53, 51), "valid")
    arrow(ax, (43, 34.5), (53, 34.5), "older")
    arrow(ax, (43, 33), (53, 16), "invalid")
    arrow(ax, (73, 52.5), (83, 52.5))
    arrow(ax, (73, 36), (83, 50), "validated")
    arrow(ax, (73, 15.5), (83, 15.5))
    arrow(ax, (11, 30), (11, 20), "null")
    save(fig, "06_save_states.png")


# 7. Deployment ---------------------------------------------------------------
def deployment():
    W, H = 12, 5.6
    fig, ax = canvas(W, H)
    title(ax, W, H, "Deployment view", "Implemented: local dev + static export.  Dashed: planned.")
    box(ax, 3, 26, 22, 14, "Developer PC\nNode 24 · npm ci\nnpm run dev :8081", "grey", 8)
    box(ax, 33, 26, 22, 14, "expo export\n-> apps/mobile/dist\n(static HTML/JS/assets)", "teal", 8)
    box(ax, 63, 26, 22, 14, "Static host\n(any: GitHub Pages /\nNetlify / school LAN)", "sky", 8, dashed=True)
    box(ax, 93, 26, 24, 14, "Learner's browser\nChrome / Edge, phone\nor laptop\nlocalStorage saves", "gold", 8)
    box(ax, 63, 4, 22, 12, "Android build (Expo)\nPhase 2 - not started", "rose", 8, dashed=True)
    box(ax, 93, 4, 24, 12, "Sync + consent service\nPhase 2 - designed only", "rose", 8, dashed=True)
    arrow(ax, (25, 33), (33, 33))
    arrow(ax, (55, 33), (63, 33))
    arrow(ax, (85, 33), (93, 33), "HTTPS")
    arrow(ax, (44, 26), (63, 10), "", dashed=True)
    arrow(ax, (105, 26), (105, 16), "", dashed=True)
    save(fig, "07_deployment.png")


# 8. Timeline ----------------------------------------------------------------
def timeline():
    import datetime as dt
    rows = [
        ("Research + proposal (PD)", "2026-10-01", "2026-10-26", "done"),
        ("Engines: Wand / Treasurewise / Teamwork", "2026-10-18", "2026-12-09", "done"),
        ("Learner path + journey + adult views", "2026-11-20", "2026-12-09", "done"),
        ("SRS / SDS / test report (Mid)", "2026-12-09", "2026-12-17", "now"),
        ("Mid defense", "2026-12-18", "2026-12-19", "now"),
        ("Consent + optional sync service", "2027-01-04", "2027-02-15", "plan"),
        ("Parent tips with reviewed sources", "2027-01-15", "2027-02-28", "plan"),
        ("Android build (Expo)", "2027-02-01", "2027-03-15", "plan"),
        ("Ethics approval + pilot", "2027-02-15", "2027-04-15", "plan"),
        ("Analysis, report, final defense", "2027-04-01", "2027-05-31", "plan"),
    ]
    color = {"done": TEAL, "now": GOLD, "plan": "#9ca3af"}
    fig, ax = plt.subplots(figsize=(11, 4.6), dpi=160)
    for i, (name, a, b, st) in enumerate(rows):
        s, e = dt.date.fromisoformat(a), dt.date.fromisoformat(b)
        ax.barh(i, (e - s).days, left=s.toordinal(), color=color[st], height=0.55)
        ax.text(s.toordinal() - 3, i, name, ha="right", va="center", fontsize=8)
    ax.axvline(dt.date(2026, 12, 9).toordinal(), color=ROSE, lw=1.2, ls="--")
    ax.text(dt.date(2026, 12, 9).toordinal() + 2, -0.9, "today 9 Dec", color=ROSE, fontsize=8)
    ax.set_yticks([])
    ax.invert_yaxis()
    ticks = [dt.date(2026, m, 1) for m in (10, 11, 12)] + [dt.date(2027, m, 1) for m in (1, 2, 3, 4, 5, 6)]
    ax.set_xticks([t.toordinal() for t in ticks])
    ax.set_xticklabels([t.strftime("%b %y") for t in ticks], fontsize=8)
    ax.set_xlim(dt.date(2026, 7, 20).toordinal(), dt.date(2027, 6, 5).toordinal())
    for s in ("top", "right", "left"):
        ax.spines[s].set_visible(False)
    ax.set_title("Schedule: done (teal), this week (gold), planned (grey)", fontsize=11, fontweight="bold")
    fig.savefig(OUT / "08_timeline.png", bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("wrote", OUT / "08_timeline.png")


if __name__ == "__main__":
    architecture(); usecases(); loop(); sequence(); data_model(); save_states(); deployment(); timeline()
