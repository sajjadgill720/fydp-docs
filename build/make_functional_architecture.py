"""Knovera functional architecture: layered component view (UML component / C4 container style).

Writes fydp/diagrams/09_functional_architecture.png and .svg.
Every box maps to a real folder in the repository (checked 16 Dec 2026).
"""

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.patches import Ellipse, FancyArrowPatch, FancyBboxPatch, Rectangle  # noqa: E402

OUT = Path(__file__).resolve().parents[1] / "diagrams"
INK, INK2, LINE = "#1d2733", "#5a6675", "#3b4756"
BANDS = {
    "pres": ("#e8f1fb", "#9cbfe6"),
    "dom": ("#fdf3e1", "#e7c27d"),
    "data": ("#e7f5ee", "#8fc9aa"),
    "infra": ("#eef0f3", "#b4bcc6"),
}
EXT = "#f4f4f6"
FONT = "DejaVu Sans"

W, H = 160, 92
fig = plt.figure(figsize=(16, 9.2), dpi=200)
ax = fig.add_axes([0, 0, 1, 1])
ax.set_xlim(0, W)
ax.set_ylim(0, H)
ax.axis("off")


def rbox(x, y, w, h, fc="white", ec=LINE, lw=1.1, ls="-", r=0.6, z=2):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle=f"round,pad=0,rounding_size={r}",
                                fc=fc, ec=ec, lw=lw, ls=ls, zorder=z))


def t(x, y, s, size=8.5, color=INK, weight="normal", ha="left", va="top", style="normal", z=5):
    ax.text(x, y, s, fontsize=size, color=color, weight=weight, ha=ha, va=va,
            style=style, family=FONT, zorder=z, linespacing=1.35)


def component(x, y, w, h, title, body, stereo="«component»", ls="-", fc="white"):
    rbox(x, y, w, h, fc=fc, ls=ls)
    # UML component glyph, top right
    gx, gy = x + w - 2.6, y + h - 2.6
    ax.add_patch(Rectangle((gx, gy - 1.2), 1.8, 1.6, fc="white", ec=LINE, lw=0.8, zorder=6))
    for dy in (0.05, -0.75):
        ax.add_patch(Rectangle((gx - 0.45, gy + dy - 0.2), 0.9, 0.42, fc="white", ec=LINE, lw=0.8, zorder=7))
    t(x + 1.0, y + h - 0.8, stereo, size=6.8, color=INK2)
    t(x + 1.0, y + h - 2.6, title, size=9.6, weight="bold")
    t(x + 1.0, y + h - 5.3, body, size=7.9, color=INK2)


def band(key, x, y, w, h, label):
    fc, ec = BANDS[key]
    ax.add_patch(Rectangle((x, y), w, h, fc=fc, ec=ec, lw=1.0, zorder=1))
    t(x + 0.8, y + h - 0.6, label, size=7.6, color=INK2, weight="bold")


def arrow(p, q, label=None, lx=None, ly=None, dashed=False, color=LINE, rad=0.0, lw=1.2,
          ha="left", both=False):
    style = "<|-|>" if both else "-|>"
    ax.add_patch(FancyArrowPatch(p, q, arrowstyle=style, mutation_scale=11, lw=lw, color=color,
                                 ls=(0, (4, 3)) if dashed else "-",
                                 connectionstyle=f"arc3,rad={rad}", zorder=8))
    if label:
        mx = (p[0] + q[0]) / 2 if lx is None else lx
        my = (p[1] + q[1]) / 2 if ly is None else ly
        ax.text(mx, my, label, fontsize=7, color=INK2, ha=ha, va="center", style="italic",
                family=FONT, zorder=9,
                bbox=dict(fc="white", ec="none", pad=0.6, alpha=0.92))


def poly(points, dashed=False, color=LINE, lw=1.2):
    """Orthogonal connector: a polyline with an arrowhead on the last segment."""
    xs, ys = zip(*points)
    ax.plot(xs[:-1], ys[:-1], color=color, lw=lw, ls=(0, (4, 3)) if dashed else "-", zorder=8,
            solid_capstyle="butt")
    arrow(points[-2], points[-1], dashed=dashed, color=color, lw=lw)


def actor(cx, cy, name):
    ax.add_patch(Ellipse((cx, cy + 3.1), 1.9, 1.9, fc="white", ec=LINE, lw=1.2, zorder=6))
    ax.plot([cx, cx], [cy + 2.15, cy - 0.4], color=LINE, lw=1.2, zorder=6)
    ax.plot([cx - 1.5, cx + 1.5], [cy + 1.3, cy + 1.3], color=LINE, lw=1.2, zorder=6)
    ax.plot([cx - 1.2, cx, cx + 1.2], [cy - 2.2, cy - 0.4, cy - 2.2], color=LINE, lw=1.2, zorder=6)
    t(cx, cy - 2.8, name, size=8.4, weight="bold", ha="center")


def cylinder(x, y, w, h, title, body):
    e = 1.6
    ax.add_patch(Rectangle((x, y + e / 2), w, h - e, fc="white", ec="none", zorder=2))
    ax.plot([x, x], [y + e / 2, y + h - e / 2], color=LINE, lw=1.1, zorder=3)
    ax.plot([x + w, x + w], [y + e / 2, y + h - e / 2], color=LINE, lw=1.1, zorder=3)
    ax.add_patch(Ellipse((x + w / 2, y + e / 2), w, e, fc="white", ec=LINE, lw=1.1, zorder=2))
    ax.add_patch(Rectangle((x + 0.05, y + e / 2), w - 0.1, 0.9, fc="white", ec="none", zorder=2.5))
    ax.add_patch(Ellipse((x + w / 2, y + h - e / 2), w, e, fc="white", ec=LINE, lw=1.1, zorder=4))
    t(x + 1.0, y + h - 2.0, title, size=8.8, weight="bold")
    t(x + 1.0, y + h - 4.3, body, size=7.3, color=INK2)


# ---------------------------------------------------------------- title + legend
t(2, 90.6, "Knovera — functional architecture (layered component view)", size=15, weight="bold")
t(2, 87.4, "UML component notation · dependencies point downward only · each block is a real module in the repository",
  size=8.6, color=INK2)

lg_x, lg_y = 112, 90.4
t(lg_x, lg_y, "Legend", size=7.6, weight="bold", color=INK2)
arrow((lg_x, lg_y - 2.4), (lg_x + 5, lg_y - 2.4))
t(lg_x + 5.8, lg_y - 1.75, "call / dependency", size=7)
arrow((lg_x + 22, lg_y - 2.4), (lg_x + 27, lg_y - 2.4), dashed=True)
t(lg_x + 27.8, lg_y - 1.75, "build-time / offline", size=7)
rbox(lg_x, lg_y - 6.6, 4.4, 2.2, ls=(0, (4, 3)))
t(lg_x + 5.8, lg_y - 4.9, "partly implemented", size=7)
rbox(lg_x + 22, lg_y - 6.6, 4.4, 2.2, fc=EXT)
t(lg_x + 27.8, lg_y - 4.9, "external system", size=7)

# ---------------------------------------------------------------- actors
def actor_with(cx, cy, name, uses):
    actor(cx, cy, name)
    t(cx, cy - 2.8 - 1.5 * (name.count("\n") + 1), uses, size=6.8, color=INK2, ha="center", style="italic")


actor_with(8, 73, "Learner", "learner pages · games\nAsta panel")
actor_with(8, 55, "Parent /\nTeacher", "adult workspace")
actor_with(8, 36, "Family\n(pass-and-play)", "family play")

# ---------------------------------------------------------------- client boundary
CX, CW = 17, 101
rbox(CX, 7.4, CW, 76.6, fc="none", ec=INK, lw=1.6, ls=(0, (6, 3)), r=1.0, z=0.5)
t(CX + 1, 83.5, "«system» Knovera web client — Expo + React Native Web, installable PWA (apps/mobile + packages/*)",
  size=8.4, weight="bold")

# Presentation layer
band("pres", CX + 1, 60, CW - 2, 21.4, "PRESENTATION LAYER · apps/mobile · React components, query-parameter router")
px, pw, pg, py, ph = CX + 2, 17.6, 2.25, 61.6, 16.2
pres = [
    ("Learner pages", "Today · Map · Journey\nGames · Settings\nnext step + reason"),
    ("Game screens", "Wand · Treasurewise\nTeamwork · Choices\nHarbor Season"),
    ("Ask Asta panel", "hint ladder · glossary\nconsent switch\nscripted fallback"),
    ("Family play", "pass-and-play rounds\ntry-at-home cards\nadult \"we did it\""),
    ("Adult workspace", "PIN gate · parent\nsign-in / sign-up\nsummaries only"),
]
for i, (a, b) in enumerate(pres):
    component(px + i * (pw + pg), py, pw, ph, a, b)

# Domain layer
band("dom", CX + 1, 29, CW - 2, 26.6, "DOMAIN LAYER · packages/* · pure TypeScript, no browser APIs, storage injected")
dy, dh = 30.0, 22.6
dom = [
    ("Gameplay",
     "game engines: wandfair,\ntreasurewise, teamwork,\nchoices, season\n(seeded economy)\n\ncontent: scenario cards,\nlinter, 41 misconceptions,\nfour-part feedback"),
    ("Evidence",
     "evidence: one record type\nfrom every game save\n(first try · retry · help\n· repair · new situation)\n\njourney: levels, path,\nactivity records"),
    ("Adaptation",
     "adaptive rules: state per\nobjective, fading worked\nexamples, 7/21-day revisits,\none-sentence reason\n\nlearner-model: logistic\nestimate, advises adults\nonly"),
    ("Engagement",
     "motivation: active weeks\n(never in a row), cosmetic\nlanterns, one nudge per\nsession\n\nfamily: rounds and cards,\nown save, never touches\nlearner evidence"),
    ("Asta & platform",
     "asta-chat: scripted answers,\nname/phone/school\nredaction, safety rules,\nanswer-leak guard\n\naccounts: roles, consent\nrules · i18n: strings, RTL"),
]
for i, (a, b) in enumerate(dom):
    component(px + i * (pw + pg), dy, pw, dh, a, b, stereo="«subsystem»")

# Domain-internal flows between neighbouring subsystems
for i, lab in [(0, "saves"), (1, "evidence"), (2, "next step")]:
    x0 = px + i * (pw + pg) + pw
    yy = dy + dh - 8.0
    arrow((x0 + 0.05, yy), (x0 + pg - 0.05, yy))
    ax.text(x0 + pg / 2, yy - 3.2, lab, fontsize=6.3, color=INK2, ha="center", va="center",
            style="italic", family=FONT, zorder=9, rotation=90)

# Data-access layer
band("data", CX + 1, 18.4, CW - 2, 9.2, "DATA ACCESS LAYER · ports and adapters")
ay, ah = 19.1, 6.6
KW, SBX, SBW, RLX, RLW = 50, px + 52.5, 20.0, px + 74.6, 22.4
rbox(px, ay, KW, ah)
t(px + 1, ay + ah - 0.8, "KeyStore port (injected into engines)", size=8.6, weight="bold")
t(px + 1, ay + ah - 3.1, "read/write by key · one writing owner per save\nversioned schemas + migrations",
  size=7.2, color=INK2)
rbox(SBX, ay, SBW, ah)
t(SBX + 1, ay + ah - 0.8, "Supabase client", size=8.6, weight="bold")
t(SBX + 1, ay + ah - 3.1, "account/supabase.ts\nauth session · RLS calls", size=7.2, color=INK2)
rbox(RLX, ay, RLW, ah, ls=(0, (4, 3)))
t(RLX + 1, ay + ah - 0.8, "Relay client", size=8.6, weight="bold")
t(RLX + 1, ay + ah - 3.1, "redacted question +\nscenario context only", size=7.2, color=INK2)

# Local infrastructure
band("infra", CX + 1, 8.4, CW - 2, 9.0, "LOCAL INFRASTRUCTURE · on the learner's device")
cylinder(px, 8.9, 33, 6.9, "Browser storage (localStorage)",
         "game saves · profile · preferences\nunreadable saves kept, never overwritten")
rbox(px + 35, 9.1, 15.0, 6.5)
t(px + 36, 15.0, "Service worker", size=8.6, weight="bold")
t(px + 36, 12.8, "offline play\nnetwork-first", size=7.2, color=INK2)

# Layer-to-layer dependencies (one arrow per layer boundary)
arrow((60, py), (60, dy + dh), "requests a transition · renders the result", lx=61, ly=57.6)
arrow((47, dy), (47, ay + ah), "reads / writes saves", lx=48, ly=28.3)
arrow((25, ay), (25, 16.5))

# Actors -> presentation layer edge
for (yy, ty) in ((73, 75.5), (55, 70.0), (36, 64.5)):
    arrow((11.4, yy + 1.3), (CX + 1, ty))

# ---------------------------------------------------------------- server side + external
SX = 123
rbox(SX - 1.4, 53.5, 37.6, 30.5, fc="none", ec=INK, lw=1.4, ls=(0, (6, 3)), r=1.0, z=0.5)
t(SX - 0.4, 83.5, "«system» Knovera server", size=8.4, weight="bold")
component(SX, 66, 35, 15.2, "Asta relay",
          "server/asta-relay.ts · Node\nredaction + safety filter, both ways\nAPI key in server environment only\nno chat text logged or stored",
          stereo="«service»", ls=(0, (4, 3)))
t(SX + 0.4, 64.6, "partly implemented: not yet run\nagainst the live model", size=6.8, color=INK2, style="italic")

component(SX, 37.5, 35, 12.4, "Anthropic Claude API",
          "language model for open questions\nreceives no names or identifiers",
          stereo="«external system»", fc=EXT)
component(SX, 17.5, 35, 17.0, "Supabase",
          "Auth (parents, learner logins)\nPostgres + Row Level Security\nconsent records\nEdge Functions: create-learner,\nlearner-sign-in, reset-password",
          stereo="«external system · managed backend»", fc=EXT)
component(SX, 2.4, 35, 12.0, "Offline research (Python)",
          "research/learner-model\nsimulated learners · evaluation\nexports model weights",
          stereo="«tool»", fc=EXT)

# Relay client -> Asta relay (vertical in the gap at x=119.6)
poly([(RLX + RLW, ay + 3.3), (119.6, ay + 3.3), (119.6, 72.0), (SX, 72.0)])
ax.text(119.6, 45, "HTTPS", fontsize=6.8, color=INK2, ha="center", va="center", style="italic",
        rotation=90, family=FONT, zorder=9, bbox=dict(fc="white", ec="none", pad=0.4))
# Asta relay -> Claude
arrow((SX + 29, 66), (SX + 29, 49.9), "HTTPS · server-held key", lx=SX + 28.2, ly=57.5, ha="right")
# Supabase client -> Supabase (under the data band, separate vertical at x=121.4)
sbm = SBX + SBW / 2
poly([(sbm, ay), (sbm, 17.9), (121.4, 17.9), (121.4, 26.0), (SX, 26.0)])
t(sbm + 1, 17.4, "HTTPS · auth + RLS", size=6.8, color=INK2, style="italic")
# Research tool -> Adaptation (build time), through the gap between KeyStore and Supabase client
gx = px + KW + 1.25
poly([(SX, 9.8), (gx, 9.8), (gx, dy)], dashed=True)
t(gx + 1.0, 13.2, "weights.ts, exported\nat build time", size=6.8, color=INK2, style="italic")

# Cross-cutting concerns
rbox(CX + 0.2, 0.8, CW - 0.4, 5.4, fc="#f3eefb", ec="#b9a6dc")
t(CX + 1.2, 5.2, "Cross-cutting (all layers)", size=7.6, weight="bold", color="#4b3a78")
t(CX + 1.2, 3.3, "accessibility: keyboard, read-aloud, reduced motion, 390 px phone · i18n / RTL · support bands, no ages\n"
  "privacy: no identifiers, mood or free text in logs · pretend money only · first try, help, repair and new situation kept separate",
  size=7.0, color="#4b3a78")

OUT.mkdir(exist_ok=True)
fig.savefig(OUT / "09_functional_architecture.png", facecolor="white")
fig.savefig(OUT / "09_functional_architecture.svg", facecolor="white")
print(OUT / "09_functional_architecture.png")
