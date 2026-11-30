"""Infographic primitives for the PnL walkthrough deck: boxes, arrows, calculator tapes and badges.

Same house style as the project's peer decks (charts.py): RBC Life blue, grey peers, Inter body text,
categorical colours from the dataviz reference palette. Diagrams are inline SVG; calculators are HTML.
"""
import math

from charts import BLUE, C1, C2, C3, C4, GRID, INK, REF, SUB, esc, svg

# light fills for diagram boxes (one hue family per meaning)
F_BLUE, S_BLUE = "#e8f0fa", "#9dbbe0"      # RBC Life positions
F_ORNG, S_ORNG = "#fdeee5", "#f3b48f"      # funding / derivatives / counterparties
F_GRN, S_GRN = "#e3f6f1", "#8fd9c6"        # earnings / carry
F_GREY, S_GREY = "#f3f4f6", "#c9ced6"      # neutral / accounting
F_RED, S_RED = "#fbeaea", "#e0a3a0"        # risk / cost
GOOD, BAD = "#00875a", "#c4524d"


def box(x, y, w, h, title, lines=(), fill=F_GREY, stroke=S_GREY, r=8, fs=13.5, sub_fs=11.5, bold=True, tcol=INK,
        align="middle", sw=1.3):
    """Rounded box with a title and optional sub-lines, centred vertically."""
    n = 1 + len(lines)
    lh_t, lh_s = fs * 1.25, sub_fs * 1.3
    block = lh_t + len(lines) * lh_s
    ty = y + (h - block) / 2 + fs * 0.95
    tx = x + w / 2 if align == "middle" else x + 12
    g = [f'<rect x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" rx="{r}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}"/>',
         f'<text x="{tx:.1f}" y="{ty:.1f}" text-anchor="{align}" font-size="{fs}" font-weight="{700 if bold else 500}" fill="{tcol}">{esc(title)}</text>']
    for i, ln in enumerate(lines):
        g.append(f'<text x="{tx:.1f}" y="{ty + lh_t - 2 + i * lh_s:.1f}" text-anchor="{align}" font-size="{sub_fs}" fill="{SUB}">{esc(ln)}</text>')
    _ = n
    return "".join(g)


def arrow(x1, y1, x2, y2, label="", col=REF, w=1.8, dash=False, lx=None, ly=None, anchor="middle", lcol=None, lfs=11.5,
          head=9, label_bg=True, bold=False):
    """Straight arrow with a drawn head (no markers, so colours never clash between SVGs)."""
    ang = math.atan2(y2 - y1, x2 - x1)
    bx, by = x2 - head * math.cos(ang), y2 - head * math.sin(ang)
    px, py = math.sin(ang) * head * 0.5, -math.cos(ang) * head * 0.5
    d = ' stroke-dasharray="5 4"' if dash else ""
    g = [f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{bx:.1f}" y2="{by:.1f}" stroke="{col}" stroke-width="{w}"{d}/>',
         f'<path d="M{x2:.1f},{y2:.1f} L{bx + px:.1f},{by + py:.1f} L{bx - px:.1f},{by - py:.1f} Z" fill="{col}"/>']
    if label:
        lx = (x1 + x2) / 2 if lx is None else lx
        ly = (y1 + y2) / 2 - 7 if ly is None else ly
        cls = ' class="halo"' if label_bg else ""
        for i, part in enumerate(label.split("\n")):
            g.append(f'<text x="{lx:.1f}" y="{ly + i * lfs * 1.3:.1f}" text-anchor="{anchor}" font-size="{lfs}" '
                     f'font-weight="{700 if bold else 500}" fill="{lcol or col}"{cls}>{esc(part)}</text>')
    return "".join(g)


def elbow(points, col=REF, w=1.8, dash=False, head=9):
    """Poly-line arrow through points, head at the last point."""
    d = ' stroke-dasharray="5 4"' if dash else ""
    (xa, ya), (xb, yb) = points[-2], points[-1]
    ang = math.atan2(yb - ya, xb - xa)
    bx, by = xb - head * math.cos(ang), yb - head * math.sin(ang)
    px, py = math.sin(ang) * head * 0.5, -math.cos(ang) * head * 0.5
    pts = points[:-1] + [(bx, by)]
    path = "M" + " L".join(f"{x:.1f},{y:.1f}" for x, y in pts)
    return (f'<path d="{path}" fill="none" stroke="{col}" stroke-width="{w}"{d} stroke-linejoin="round"/>'
            f'<path d="M{xb:.1f},{yb:.1f} L{bx + px:.1f},{by + py:.1f} L{bx - px:.1f},{by - py:.1f} Z" fill="{col}"/>')


def text(x, y, s, fs=12, col=INK, anchor="start", bold=False, italic=False, halo=False):
    cls = ' class="halo"' if halo else ""
    it = ' font-style="italic"' if italic else ""
    out = []
    for i, part in enumerate(str(s).split("\n")):
        out.append(f'<text x="{x:.1f}" y="{y + i * fs * 1.3:.1f}" text-anchor="{anchor}" font-size="{fs}" '
                   f'font-weight="{700 if bold else 400}" fill="{col}"{it}{cls}>{esc(part)}</text>')
    return "".join(out)


def pill(x, y, s, fill=C2, col="#fff", fs=11, h=20, pad=9, anchor="start"):
    w = len(s) * fs * 0.6 + 2 * pad
    x0 = x - w / 2 if anchor == "middle" else x
    return (f'<rect x="{x0:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h}" rx="{h / 2}" fill="{fill}"/>'
            f'<text x="{x0 + w / 2:.1f}" y="{y + h / 2 + fs * 0.36:.1f}" text-anchor="middle" font-size="{fs}" font-weight="700" fill="{col}">{esc(s)}</text>')


def circle_num(x, y, n, col=BLUE, r=13):
    return (f'<circle cx="{x}" cy="{y}" r="{r}" fill="{col}"/>'
            f'<text x="{x}" y="{y + 4.5}" text-anchor="middle" font-size="13" font-weight="700" fill="#fff">{esc(str(n))}</text>')


# ---------------------------------------------------------------- HTML pieces
def ill(t="Illustrative"):
    return f'<span class="tag ill">{esc(t)}</span>'


def pub(t="Public, fiscal 2025"):
    return f'<span class="tag pub">{esc(t)}</span>'


def calc(rows, title=None, foot=None, tag=None, width=None):
    """Calculator tape. rows = (op, label, value, kind) with kind '', 'res', 'big', 'info', 'gap'.
    op is one of + − × = → or ''. Values are strings already formatted."""
    out = []
    for r in rows:
        op, lab, val = r[0], r[1], r[2]
        kind = r[3] if len(r) > 3 else ""
        if kind == "gap":
            out.append('<tr class="gap"><td colspan="3"></td></tr>')
            continue
        if kind == "head":
            out.append(f'<tr class="hd"><td colspan="3">{esc(lab)}</td></tr>')
            continue
        opc = {"+": "op plus", "−": "op minus", "=": "op eq", "×": "op", "→": "op", "÷": "op"}.get(op, "op")
        out.append(f'<tr class="{kind}"><td class="{opc}">{esc(op)}</td><td class="lab">{lab}</td><td class="val">{val}</td></tr>')
    t = f'<div class="ctitle">{esc(title)}{(" " + tag) if tag else ""}</div>' if title else ""
    f = f'<p class="cap">{foot}</p>' if foot else ""
    st = f' style="flex:0 0 {width}px"' if width else ""
    return f'<div class="card calc"{st}>{t}<table class="tape">{"".join(out)}</table>{f}</div>'


def kv(items, cls=""):
    """Small fact list: (big value, label)."""
    return f'<div class="facts {cls}">' + "".join(
        f'<div class="fact"><b>{v}</b><span>{lab}</span></div>' for v, lab in items) + "</div>"


def mark(kind):
    """Channel and offset marks as inline SVG (font glyphs for half-filled circles are unreliable)."""
    if kind in ("full", "part", "none"):
        body = {"full": f'<circle cx="9" cy="9" r="7" fill="{BLUE}"/>',
                "part": f'<circle cx="9" cy="9" r="6.3" fill="#fff" stroke="{BLUE}" stroke-width="1.6"/><path d="M9,2.7 A6.3,6.3 0 0 1 9,15.3 Z" fill="{BLUE}"/>',
                "none": '<line x1="4" y1="9" x2="14" y2="9" stroke="#c9ccd2" stroke-width="2"/>'}[kind]
        return f'<svg class="mk" width="18" height="18" viewBox="0 0 18 18">{body}</svg>'
    return {"yes": '<span class="mk yes">✓</span>', "no": '<span class="mk no">✗</span>'}[kind]
