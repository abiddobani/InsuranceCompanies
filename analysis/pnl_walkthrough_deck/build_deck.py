"""How PnL is generated in RBC Insurance Investments: walkthrough deck (meeting of Jan 6, 2027).

Follows Abid's outline (email "Meeting with Neil", Nov 30, 2026): 1 Credit leverage, 2 Relative value
transactions, 3 CSM, 4 Surplus, then an appendix (risk limits with a peer comparison, key rate duration,
competitor discount curves). Primarily visual: infographics, worked "calculator math" and charts.

Two kinds of numbers, tagged on every slide:
- Public: RBC Life and peer figures from the cdn-life-insurer-alm study (MooseDragon/cdn-life-insurer-alm,
  OSFI returns and 2025 annual reports) and the project's analyses built on it (inputs/).
- Illustrative: round spreads, yields, durations and positions chosen to show the mechanics. They are not
  RBCI positions, limits or results; the last slide lists them for the team to replace.

    uv run --with pandas --with python-pptx python build_deck.py

Every slide is an HTML page (1280 x 720) with inline-SVG graphics, printed to PDF with the preinstalled
Playwright Chromium; the .pptx carries native title and source text with the slide body as a 2x image.
The build prints OVERFLOW [...] with any slide whose body overflows; it should be empty.
"""
import math
import os
import shutil
import subprocess
import tempfile
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from charts import (BLUE, C1, C2, C3, C4, FADED, FOCUS, FOCUS_BG, GRID, INK, MARK, MUTED, REF, RISK, SUB, b,
                    band_lines, dotstrip, esc, hbar, isnum, legend, svg, table)
from diagrams import (BAD, F_BLUE, F_GREY, F_GRN, F_ORNG, F_RED, GOOD, S_BLUE, S_GREY, S_GRN, S_ORNG, S_RED, arrow,
                      box, calc, circle_num, elbow, ill, kv, mark, pill, pub, text)

HERE = Path(__file__).resolve().parent
IN = HERE / "inputs"
PDF_OUT = HERE / "rbci-pnl-walkthrough.pdf"
PPTX_OUT = HERE / "rbci-pnl-walkthrough.pptx"
TAX = 0.265          # statutory rate used across the project's after-tax figures
EAR_LIMIT = 35.0     # C$MM after-tax earnings risk limit (Abid's framing, 2026-10-23)


def card(h2, inner, cap=None, style="", cls=""):
    """Card whose heading may carry a tag badge (HTML, not escaped)."""
    c = f'<p class="cap">{cap}</p>' if cap else ""
    return f'<div class="card {cls}" style="{style}"><h2>{h2}</h2>{c}{inner}</div>'


def rd(name, **kw):
    return pd.read_csv(IN / name, **kw)


def m(v, d=1):
    """C$MM; negatives as −$x."""
    return f"{'−' if v < 0 else ''}${abs(v):,.{d}f}MM"


def pct(v, d=2):
    return f"{v:.{d}f}%"


# ================================================================= public inputs
LIC = rd("licat_required_capital_2025q4.csv").set_index("short_id")
R = LIC.loc["RBC"]
RES, BSB = R.capital_resources / 1000, R.bsb / 1000                  # C$MM
NIR, PBT = R.net_investment_result / 1000, R.profit_before_tax / 1000
CRED, MKT = R.credit_risk / 1000, R.market_risk / 1000
LICAT = R.total_ratio
assert abs(RES / BSB * 100 - LICAT) < 0.1, "capital resources / buffer must tie to the filed LICAT ratio"


def licat_after(add_req_mm):
    return RES / (BSB + add_req_mm) * 100


LS = rd("landscape.csv").set_index("id")
ST = rd("peer_stats.csv").set_index("metric")
rbc = LS.loc["RBC"]
st = lambda k: ST.loc[k]
HL = rd("headline_fy2025.csv").set_index("id")
TR = rd("trend.csv")
ULT = rd("ultimates_and_basis.csv").set_index("id")
DUR = rd("results.csv").set_index("peer").loc["RBC"]
FVO = rd("fvoci.csv")
FVO = FVO[FVO.key == "RBC-2025"].iloc[0]
RUN = rd("csm_runoff_rbc.csv")
RUN = RUN[RUN.contract_type == "total"].drop_duplicates("band").set_index("band").value_mm.abs()
RUN_TOTAL = RUN.sum()
assert round(RUN_TOTAL) == 1802, "RBC insurance segment CSM, net of reinsurance, is C$1,802MM at Oct 31, 2025"

CSM_ABL, CSM_TOT = DUR.csm_abl_mm, DUR.csm_total_mm
NONPAR_ICL = HL.loc["RBC", "nonpar_liabilities_bn"] * 1000
SURPLUS = DUR.surplus_mm
GOV_SHARE = FVO.mix_government_bonds        # % of RBC Life investments, Oct 31, 2025 (OSFI LF2)
REL_RATE = 15.9                              # RBC CSM release rate 2025 (csm_runoff_summary)

SRC_ALM = "cdn-life-insurer-alm study (OSFI LF1 / LF2 / LF3 / LCQ returns, 2025 annual reports)"
FYE = "RBC Life fiscal 2025 = Oct 31, 2025"
ILL_NOTE = "Illustrative inputs are round numbers chosen to show the mechanics, not RBCI positions or limits."

SLIDES = []


def slide(title, body, source, sec="", cls="", fill=False):
    assert len(title) <= 150, f"title too long ({len(title)}): {title}"
    SLIDES.append(dict(title=title, body=body, source=source, sec=sec, cls=cls, fill=fill))


S1, S2, S3, S4, SA = ("1 · Credit leverage", "2 · Relative value transactions", "3 · CSM", "4 · Surplus", "Appendix")

# ================================================================= 1. Title
kpis = [
    ("Invested assets, RBC Life", f"${rbc.invested_bn:.1f}BN", "General Account excl. par / seg fund $" + f"{rbc.genacct_bn:.1f}BN"),
    ("Net investment result, fiscal 2025", m(NIR, 0), f"{NIR / PBT * 100:.0f}% of profit before tax ({m(PBT, 0)})"),
    ("Credit + market risk capital", m(CRED + MKT, 0), f"net investment result = {NIR / (CRED + MKT) * 100:.1f}% of it (peer median {st('nir_cm')['median']:.1f}%)"),
    ("LICAT total ratio", f"{LICAT:.1f}%", f"{rbc.pts_above_floor:.0f} pts above the study's 125% floor"),
    ("Repos, % of General Account", f"{rbc.repos_ga:.1f}%", f"{m(rbc.repos_mm, 0)}; peer median {st('repos_ga')['median']:.1f}%"),
]
slide("How PnL is generated in RBC Insurance Investments",
      '<div style="display:flex;flex-direction:column;gap:20px;width:100%">'
      '<p class="lead">A visual walkthrough for Neil, Maria and Yaniv, January 6, 2027: credit leverage, relative value '
      'transactions, the CSM portfolio and the surplus portfolio, with risk limits, key rate duration and competitor '
      'discount curves in the appendix.</p>'
      '<div class="kpis">' + "".join(f'<div class="kpi"><span>{esc(a)}</span><b>{esc(v)}</b><small>{esc(s)}</small></div>' for a, v, s in kpis) + "</div>"
      f'<p class="cap" style="font-size:12px;max-width:1100px">Figures above are public, RBC Life legal entity, {FYE}. '
      f'Every slide tags its numbers: {pub("Public")} from OSFI returns and annual reports via the {esc(SRC_ALM)}; '
      f'{ill()} round inputs that show the mechanics and are to be replaced with RBCI figures (list on the last slide). '
      '$MM and $BN are Canadian dollars; bp = basis point; pre-tax unless stated; after-tax at 26.5%.</p></div>',
      f"Source: {SRC_ALM}; project analyses built on it (investment risk benchmark, discount curves, CSM and surplus durations). Prepared Nov 30, 2026.",
      cls="title")

# ================================================================= 2. The PnL map
ENG = [
    ("1", "Credit leverage", "Repo government bonds we already hold; buy spread assets with the cash",
     ["full", "part", "part", "none", "full"], "Funding and liquidity: repo roll, haircuts, margin"),
    ("2", "Relative value", "Swap lower-spread assets for higher-spread ones of similar risk",
     ["full", "full", "part", "none", "full"], "Defaults and downgrades; the curve effect is front-loaded"),
    ("3", "CSM portfolio", "Assets held against unearned profit; earn yield, pay locked-in accretion",
     ["full", "none", "none", "full", "part"], "Run-off shortens it; economic duration gap"),
    ("4", "Surplus portfolio", "Assets with no liability against them: the whole yield is ours",
     ["full", "none", "full", "full", "part"], "Mark-to-market noise, FX without hedge accounting"),
]
COLS = ["Carry (net interest)", "Discount curve (reserve release)", "Mark-to-market in P&L", "OCI", "LICAT capital used"]
rows = "".join(
    f'<tr><td class="l eng"><span class="num">{n}</span><b>{esc(t)}</b><br><span class="how">{esc(h)}</span></td>'
    + "".join(f"<td>{mark(k)}</td>" for k in ks) + f'<td class="l risk">{esc(rk)}</td></tr>' for n, t, h, ks, rk in ENG)
mtx = (f'<table class="mtx"><thead><tr><th class="l">Engine and how it earns</th>' + "".join(f"<th>{esc(c)}</th>" for c in COLS)
       + '<th class="l">What can go wrong</th></tr></thead><tbody>' + rows + "</tbody></table>"
       + f'<p class="cap" style="margin-top:8px">{mark("full")} main channel &nbsp; {mark("part")} sometimes, depending on accounting class or '
       'whether the asset sits in the reference portfolio behind the discount curve &nbsp; ' + mark("none") + ' not a channel</p>')
ifrs = (f'<div class="card" style="flex:0 0 330px;gap:10px"><h2>Where it lands under IFRS 17 {pub()}</h2>'
        + kv([(m(NIR, 0), "net investment result = investment income less insurance finance expense"),
              (f"{NIR / PBT * 100:.0f}%", f"of RBC Life profit before tax ({m(PBT, 0)})"),
              (f"{NIR / (CRED + MKT) * 100:.1f}%", f"return on credit + market capital; peer median {st('nir_cm')['median']:.1f}%"),
              (f"{rbc.fvoci:.1f}%", f"of invested assets at FVOCI (peer median {st('fvoci')['median']:.1f}%): the CSM and surplus book")])
        + '<p class="note">Insurance finance expense unwinds the liabilities at the IFRS 17 discount curve. RBC builds that curve '
          'top-down from asset yields, so asset decisions move both lines.</p></div>')
slide("Four engines generate the investment PnL, and each one lands in a different line of the statements",
      card("The PnL map", mtx, style="flex:1") + ifrs,
      f"Source: {SRC_ALM}, {FYE}; RBC 2025 Annual Report Note 15 (top-down discount rates). Channels are the general IFRS 17 / IFRS 9 mechanics.",
      fill=True)

# ================================================================= 3. 1a single currency
NOT, A_SPR, REPO, CDR_A5, F_A5 = 100.0, 110, 20, 10, 2.00
gross = A_SPR - REPO
net = gross - CDR_A5
cap = NOT * F_A5 / 100
roc = NOT * net / 1e4 / cap * 100
per_bn, cap_bn = 1000 * net / 1e4, 1000 * F_A5 / 100
licat_bn = licat_after(cap_bn) - LICAT
W, H = 700, 470
g = [box(30, 40, 230, 92, "Government bonds", ["provincials / Canadas we already own", "keep backing the liabilities"], F_BLUE, S_BLUE),
     box(440, 40, 230, 92, "Repo counterparty", ["bank dealer", "lends cash against the bonds"], F_ORNG, S_ORNG),
     box(440, 300, 230, 92, "Cash $100MM", ["term repo, rolled every 1-3 months", "we pay CORRA + 20 bp"], F_ORNG, S_ORNG),
     box(30, 300, 230, 92, "A-rated corporate, 5y", ["$100MM, fixed coupon", "swapped to CORRA + 110 bp"], F_GRN, S_GRN),
     arrow(262, 72, 438, 72, "$102MM pledged (2% haircut)", REF, lx=350, ly=62),
     arrow(555, 134, 555, 298, "cash out", REF, lx=565, ly=220, anchor="start"),
     arrow(438, 346, 262, 346, "buy", REF, lx=350, ly=336),
     arrow(145, 298, 145, 134, "", REF, dash=True),
     text(155, 222, "bonds return\nat maturity of\neach repo", 11, SUB),
     f'<rect x="250" y="168" width="200" height="98" rx="10" fill="#fff" stroke="{GOOD}" stroke-width="1.6"/>',
     text(350, 196, "Spread captured", 12.5, GOOD, "middle", True),
     text(350, 226, f"{gross} bp", 26, GOOD, "middle", True),
     text(350, 252, "no new interest-rate risk", 11, SUB, "middle"),
     text(30, 440, "Both legs float on CORRA, so the trade adds credit spread and funding risk, not duration.", 12, INK),
     text(30, 460, "The pledged bonds still hedge the liabilities; only their use as collateral elsewhere is lost.", 12, SUB)]
tape = calc([
    ("", "Notional", m(NOT, 0)),
    ("+", "Asset yield, swapped to floating", f"CORRA + {A_SPR} bp"),
    ("−", "Repo funding cost", f"CORRA + {REPO} bp"),
    ("=", "Gross carry", f"{gross} bp &nbsp;→&nbsp; {m(NOT * gross / 1e4, 2)}", "res"),
    ("−", "Credit default reserve (A, 5y)", f"{CDR_A5} bp &nbsp;→&nbsp; {m(NOT * CDR_A5 / 1e4, 2)}"),
    ("=", "Net carry, pre-tax, per year", f"{net} bp &nbsp;→&nbsp; {m(NOT * net / 1e4, 2)}", "big"),
    ("", "", "", "gap"),
    ("×", "LICAT credit factor, A, 5y (guideline 3.1.2)", f"{F_A5:.2f}% &nbsp;→&nbsp; {m(cap, 1)}"),
    ("=", "Pre-tax return on capital", f"{roc:.0f}%", "res"),
    ("", "", "", "gap"),
    ("→", "Per $1BN", f"{m(per_bn)} a year; {m(cap_bn, 0)} capital"),
    ("→", f"LICAT ratio effect per $1BN (from {LICAT:.1f}%)", f"{licat_bn:+.2f} pts"),
], title="Calculator: $100MM, single currency", tag=ill(), width=470,
    foot=f"LICAT effect uses RBC Life's public capital resources ({m(RES, 0)}) and buffer ({m(BSB, 0)}) at Oct 31, 2025; the factor is the OSFI guideline's. "
         "Repo counterparty and encumbrance charges are left out.")
slide("Credit leverage, single currency: repo the bonds we already own and earn the spread between the new asset and the repo rate",
      card("How the trade works " + ill(), svg(W, H, g), style="flex:1") + tape,
      f"Spreads, haircut and credit default reserve are illustrative. LICAT factor: OSFI LICAT guideline 2025, 3.1.2. Capital: OSFI LCQ, {FYE}.",
      sec=S1, fill=True)

# ================================================================= 4. 1b cross currency
U_SPR, BASIS, CAD_EQ = 135, 15, 110
cad_syn = U_SPR - BASIS
gross_x = cad_syn - REPO
net_x = gross_x - CDR_A5
W, H = 720, 470
yb = 70
g = [box(10, yb, 160, 100, "USD corporate", ["A-rated, 5y", "fixed USD coupon"], F_GRN, S_GRN),
     box(195, yb, 160, 100, "USD asset swap", ["fixed → SOFR", f"SOFR + {U_SPR} bp"], F_GREY, S_GREY),
     box(380, yb, 160, 100, "Cross-currency swap", ["USD SOFR → CAD CORRA", f"basis cost {BASIS} bp"], F_ORNG, S_ORNG),
     box(565, yb, 150, 100, "CAD-equivalent", ["asset yield", f"CORRA + {cad_syn} bp"], F_BLUE, S_BLUE, tcol=BLUE),
     arrow(171, yb + 50, 193, yb + 50), arrow(356, yb + 50, 378, yb + 50), arrow(541, yb + 50, 563, yb + 50),
     box(565, 260, 150, 90, "CAD repo", ["on government bonds", f"CORRA + {REPO} bp"], F_ORNG, S_ORNG),
     arrow(640, 258, 640, 172, "funds", REF, lx=648, ly=220, anchor="start"),
     f'<rect x="10" y="250" width="500" height="110" rx="10" fill="#fff" stroke="{S_GREY}"/>',
     text(26, 276, "Why go to USD", 13, INK, bold=True),
     text(26, 298, f"• Same name in CAD: CORRA + {CAD_EQ} bp; in USD, swapped: CORRA + {cad_syn} bp", 11.5),
     text(26, 318, "• Deeper market, more issuers and tenors, so better diversification", 11.5),
     text(26, 338, "• FX is hedged away: principal and coupons are locked in CAD at inception", 11.5),
     text(10, 400, "What the swap adds", 13, BAD, bold=True),
     text(10, 422, "• Collateral (CSA): a 10% move in USD/CAD calls about $10MM per $100MM, in cash or bonds", 11.5),
     text(10, 442, "• P&L noise: the swap is marked to market; without hedge accounting it does not offset the bond (see 4b)", 11.5),
     text(10, 462, "• Counterparty credit and a LICAT charge on the swap exposure", 11.5)]
tape = calc([
    ("", "Notional, CAD equivalent", m(NOT, 0)),
    ("+", "USD asset, swapped to floating", f"SOFR + {U_SPR} bp"),
    ("−", "Cross-currency basis (USD → CAD)", f"{BASIS} bp"),
    ("=", "CAD-equivalent asset yield", f"CORRA + {cad_syn} bp", "res"),
    ("→", "Pick-up over the same name in CAD", f"+{cad_syn - CAD_EQ} bp"),
    ("−", "Repo funding cost", f"CORRA + {REPO} bp"),
    ("=", "Gross carry", f"{gross_x} bp &nbsp;→&nbsp; {m(NOT * gross_x / 1e4, 2)}", "res"),
    ("−", "Credit default reserve (A, 5y)", f"{CDR_A5} bp"),
    ("=", "Net carry, pre-tax, per year", f"{net_x} bp &nbsp;→&nbsp; {m(NOT * net_x / 1e4, 2)}", "big"),
    ("", "", "", "gap"),
    ("→", "Liquidity to hold for a 10% FX move", m(NOT * 0.10, 0)),
    ("→", "Per $1BN, net carry", f"{m(1000 * net_x / 1e4)} a year"),
], title="Calculator: $100MM, cross currency", tag=ill(), width=450,
    foot="Spreads and basis are illustrative and move daily; the pick-up must cover the basis, the collateral and the P&L noise of the swap.")
slide("Credit leverage, cross currency: buy USD credit, swap it back to CAD floating, and keep the pick-up the basis leaves",
      card("How the trade works " + ill(), svg(W, H, g), style="flex:1") + tape,
      "Spreads, basis and collateral are illustrative. The swap mechanics are standard; hedge accounting is covered in section 4b.",
      sec=S1, fill=True)

# ================================================================= 5. 1c asset base vs funding
W, H = 700, 480
sc = 3.1          # px per unit (balance sheet of 100 before)
x0, yb0 = 40, 430


def col(x, parts, w=120):
    out, y = [], yb0
    for v, lab, fill, stroke, hatch in parts:
        h = v * sc
        y -= h
        out.append(f'<rect x="{x}" y="{y:.1f}" width="{w}" height="{h:.1f}" fill="{fill}" stroke="{stroke}"/>')
        if hatch:
            out.append(f'<rect x="{x}" y="{y:.1f}" width="{w}" height="{h:.1f}" fill="url(#hatch)"/>')
        out.append(text(x + w / 2, y + h / 2 + 4, lab, 11.5, INK, "middle", True))
    return "".join(out)


g = ['<defs><pattern id="hatch" width="7" height="7" patternUnits="userSpaceOnUse" patternTransform="rotate(45)">'
     f'<line x1="0" y1="0" x2="0" y2="7" stroke="{S_BLUE}" stroke-width="2"/></pattern></defs>',
     text(150, 22, "Before", 14, INK, "middle", True), text(470, 22, "After: repo 16 of 100", 14, INK, "middle", True),
     col(30, [(50, "Gov bonds 50", F_BLUE, S_BLUE, False), (50, "Credit 50", F_GRN, S_GRN, False)], 110),
     col(150, [(88, "Liabilities 88", F_GREY, S_GREY, False), (12, "Capital 12", "#fff", S_GREY, False)], 110),
     col(350, [(50, "Gov bonds 50", F_BLUE, S_BLUE, True), (50, "Credit 50", F_GRN, S_GRN, False), (16, "New credit 16", "#c8eee3", S_GRN, False)], 110),
     col(470, [(88, "Liabilities 88", F_GREY, S_GREY, False), (12, "Capital 12", "#fff", S_GREY, False), (16, "Repo 16", F_ORNG, S_ORNG, False)], 110),
     text(85, yb0 + 20, "Assets", 11.5, SUB, "middle"), text(205, yb0 + 20, "Funding", 11.5, SUB, "middle"),
     text(405, yb0 + 20, "Assets", 11.5, SUB, "middle"), text(525, yb0 + 20, "Funding", 11.5, SUB, "middle"),
     f'<line x1="0" y1="{yb0}" x2="680" y2="{yb0}" stroke="{REF}"/>',
     elbow([(590, yb0 - 108 * sc), (615, yb0 - 108 * sc), (615, yb0 - 75 * sc), (590, yb0 - 75 * sc)], C2, 1.6),
     text(624, yb0 - 94 * sc, "floats\nwith\nCORRA", 11, C2),
     text(30, yb0 + 42, "Hatched = pledged to the repo: still ours, still hedging the liabilities.", 11.5, SUB)]
facts = kv([(f"{rbc.repos_ga:.1f}%", f"of RBC Life's General Account funded by repos ({m(rbc.repos_mm, 0)}); {rbc.repos_ga_fy24:.1f}% a year earlier"),
            (f"{st('repos_ga')['median']:.1f}%", "median of the eleven other OSFI peers; only Sun Life (4.3%) uses repos at scale"),
            (f"{rbc.liquid_unenc:.0f}%", f"liquid assets after repo collateral, % of invested; peer median {st('liquid_unenc')['median']:.0f}%")])
side_html = (f'<div class="card" style="flex:0 0 470px;gap:9px"><h2>The asset base and its funding are separate decisions {pub()}</h2>{facts}'
             '<ul class="tight">'
             f'<li>{b("Duration")} comes from the government bonds; the repo does not change it.</li>'
             f'<li>{b("Spread")} comes from the new credit; any rating or tenor, swapped to floating.</li>'
             f'<li>{b("Funding")} is short and floating: it re-prices and must be rolled.</li>'
             f'<li>{b("Limits that bind")}: liquidity after collateral, encumbrance (LICAT deducts encumbered assets above an allowable amount, 2.1.2), repo roll and haircut stress, not credit capital.</li></ul></div>')
slide("The repo lets the asset base differ from what funds it: the bonds keep hedging the liabilities while the cash buys spread",
      card("Balance sheet before and after, per 100 of assets " + ill("Illustrative proportions"), svg(W, H, g), style="flex:1") + side_html,
      f"Source: {SRC_ALM}; investment risk benchmark (landscape.csv), {FYE}; peers at their fiscal 2025 year-ends. LICAT guideline 2025, 2.1.2 and 3.5.",
      sec=S1, fill=True)

# ================================================================= 6. 2a credit default reserve
RF, SPR, CDR_EL, CDR_UL = 3.30, 1.40, 0.15, 0.10
W, H = 520, 470
sy = lambda v: 420 - v * 64
g = [f'<line x1="60" y1="420" x2="210" y2="420" stroke="{REF}"/>']
for t in range(0, 6):
    g.append(f'<line x1="60" y1="{sy(t):.1f}" x2="210" y2="{sy(t):.1f}" stroke="{GRID}"/>')
    g.append(text(52, sy(t) + 4, f"{t}%", 10.5, SUB, "end"))
bx = 80
g += [f'<rect x="{bx}" y="{sy(RF):.1f}" width="110" height="{RF * 64:.1f}" fill="{F_GREY}" stroke="{S_GREY}"/>',
      text(bx + 55, sy(RF / 2) + 4, f"Risk-free {RF:.2f}%", 12, INK, "middle", True),
      f'<rect x="{bx}" y="{sy(RF + SPR):.1f}" width="110" height="{SPR * 64:.1f}" fill="{F_GRN}" stroke="{S_GRN}"/>',
      text(bx + 55, sy(RF + SPR / 2) + 4, f"Spread {SPR:.2f}%", 12, INK, "middle", True),
      text(bx + 55, sy(RF + SPR) - 8, f"Asset yield {RF + SPR:.2f}%", 12.5, INK, "middle", True)]
# zoomed spread column: 1.40% drawn over 330px
zt, zb = 60, 390
zs = (zb - zt) / SPR
x2 = 262
g += [f'<path d="M{bx + 110},{sy(RF + SPR):.1f} L{x2},{zt} M{bx + 110},{sy(RF):.1f} L{x2},{zb}" stroke="{S_GREY}" stroke-dasharray="4 3" fill="none"/>',
      text(x2 + 40, zt - 12, "The spread, enlarged", 12.5, INK, "middle", True)]
yb_ = zb
for v, lab, fill, stroke, tc in [(CDR_EL, f"Expected default {CDR_EL * 100:.0f} bp", "#f5d3d1", S_RED, BAD),
                                 (CDR_UL, f"Unexpected loss {CDR_UL * 100:.0f} bp", F_RED, S_RED, BAD),
                                 (SPR - CDR_EL - CDR_UL, f"Earned / credited {(SPR - CDR_EL - CDR_UL) * 100:.0f} bp", F_GRN, S_GRN, GOOD)]:
    h = v * zs
    g.append(f'<rect x="{x2}" y="{yb_ - h:.1f}" width="80" height="{h:.1f}" fill="{fill}" stroke="{stroke}"/>')
    g.append(text(x2 + 88, yb_ - h / 2 + 4, lab, 11.5, tc, bold=True))
    yb_ -= h
g += [f'<path d="M{x2 + 104},{zb - 2} L{x2 + 104},{zb - (CDR_EL + CDR_UL) * zs + 2:.1f}" stroke="{BAD}" stroke-width="0"/>',
      text(x2 + 88, zb - (CDR_EL + CDR_UL) * zs - 8, f"= CDR {(CDR_EL + CDR_UL) * 100:.0f} bp", 11.5, BAD),
      text(20, 448, "Example: BBB corporate, 10 years. The credit default reserve (CDR) is the part", 11.5, SUB),
      text(20, 464, "of the spread we hold back instead of recognising as income.", 11.5, SUB)]
CDR_TBL = [("AA", 5), ("A", 10), ("BBB", 25), ("BB", 85)]
cdr_rows = "".join(f"<tr><td class='l'>{r}</td><td>{v} bp</td><td>{v / 100 * 10:.2f}%</td></tr>" for r, v in CDR_TBL)
right = (f'<div class="card" style="flex:1;gap:10px"><h2>How the reserve works {ill()}</h2>'
         '<div class="steps">'
         f'<div class="step">{svg(30, 30, [circle_num(15, 15, 1)])}<p>{b("Discount rate, top-down")}: reference portfolio yield <b>less</b> the credit default reserve. '
         'RBC builds its IFRS 17 curve this way (2025 Annual Report, Note 15).</p></div>'
         f'<div class="step">{svg(30, 30, [circle_num(15, 15, 2)])}<p>{b("Expected default")}: probability of default × loss given default, by rating and term. {b("Unexpected loss")}: a margin for the bad years.</p></div>'
         f'<div class="step">{svg(30, 30, [circle_num(15, 15, 3)])}<p>{b("What we keep")}: spread above the reserve. It is credited to the discount rate (lower reserves) or earned as carry.</p></div>'
         '</div>'
         '<table class="mini"><thead><tr><th class="l">Rating</th><th>CDR per year</th><th>Over 10 years</th></tr></thead>'
         f'<tbody>{cdr_rows}</tbody></table>'
         '<p class="cap">The jump from BBB to BB is the cliff: the reserve more than triples, and LICAT capital rises too (2c).</p></div>')
slide("The credit default reserve is the slice of every spread we set aside for defaults; only the rest is earned or credited to the discount curve",
      card("One bond's yield, split " + ill(), svg(W, H, g), style="flex:0 0 560px") + right,
      "Reserve levels are illustrative round numbers, not RBC's IFRS 17 or actuarial assumptions. Top-down approach: RBC 2025 Annual Report, Note 15.",
      sec=S2, fill=True)

# ================================================================= 7. 2b spread ladder
LAD = [  # name, public spread, illiquidity, complexity, LICAT factor, capital per $100, illustrative?
    ("Government bonds", 0.0, 0.0, 0.0, 0.0, 0.0, False),
    ("Public IG corporates", 0.79, 0.0, 0.0, 3.9, 3.91, False),
    ("IG private placements", 0.79, 0.45, 0.0, 3.9, 3.91, False),
    ("IG asset-based / structured", 0.79, 0.45, 0.50, 3.9, 3.91, True),
    ("Commercial mortgages", 0.79, 1.00, 0.0, 6.0, 6.05, False),
]
W, H = 700, 300
lx0, lx1 = 200, 600
sxl = lambda v: lx0 + v / 2.0 * (lx1 - lx0)
g = []
for t in [0, 0.5, 1.0, 1.5, 2.0]:
    g.append(f'<line x1="{sxl(t):.1f}" x2="{sxl(t):.1f}" y1="26" y2="{30 + len(LAD) * 52}" stroke="{GRID}"/>')
    g.append(text(sxl(t), 18, f"{t:.1f}%", 10.5, SUB, "middle"))
for i, (nme, a, l, c, f, cp, illus) in enumerate(LAD):
    y = 34 + i * 52
    g.append(text(lx0 - 12, y + 24, nme, 12.5, INK, "end", True))
    x = lx0
    for v, colr in [(a, C1), (l, C3), (c, C2)]:
        if v > 0:
            g.append(f'<rect x="{x:.1f}" y="{y + 8}" width="{sxl(v) - lx0 - 2:.1f}" height="28" rx="3" fill="{colr}"{" fill-opacity=\"0.55\"" if (illus and colr == C2) else ""}/>')
            g.append(text(x + (sxl(v) - lx0) / 2, y + 26, f"{v:.2f}", 11, "#fff", "middle", True))
            x = sxl(v) + (x - lx0)
    tot = a + l + c
    g.append(text(x + 8, y + 27, f"{tot:.2f}%" + (" (ill.)" if illus else "") if tot else "base", 12, INK, bold=True))
lad_svg = svg(W, H, g)
tb = [[n, f"{a + l + c:.2f}%", f"{f:.1f}%", f"${cp:.2f}", f"{(a + l + c) / cp * 100:.0f}%" if cp else "n/a"] for n, a, l, c, f, cp, _ in LAD]
slide("Relative value: each step from public to private to complex credit adds a premium, and IG private credit costs no more capital than public",
      card("Spread over government bonds, pre-tax, before the credit default reserve " + pub("Public est") + " " + ill("Complexity"),
           legend([("Public credit spread", C1), ("Illiquidity premium (private)", C3), ("Complexity premium", C2)]) + lad_svg
           + '<p class="cap">Public spread: Canadian government to public IG corporates, 0.79% (est, from ivari\'s filed yields, weighted to RBC Life\'s government mix). '
             'Illiquidity: 0.45% for IG private placements (SOA study via Voya), 1.0% for commercial mortgages (J.P. Morgan LTCMA). '
             'Complexity premium (asset-based / structured finance) is illustrative.</p>', style="flex:1")
      + card("What each premium costs in capital", table(["Asset", "Premium", "LICAT factor", "Capital per $100", "Return on capital"], tb, left=1, cls="wrap roomy lad")
             + '<p class="cap">IG private placements carry the same LICAT factor as public IG bonds of the same rating and term, so the illiquidity premium comes '
               'without extra capital; it is paid for in liquidity instead. Return on capital = premium / capital per $100, pre-tax.</p>', style="flex:0 0 440px"),
      "Source: cdn-life-insurer-alm research/deck_v3_inputs.md, section 5 (pre-tax, arithmetic, switch out of government bonds); LICAT guideline 2025, 3.1.2 and 3.1.6 "
      "(A/BBB 10-year average 3.9%). Return on capital = premium / capital per $100.",
      sec=S2, fill=True)

# ================================================================= 8. 2b RV trade: carry vs curve
PREM, CDR_PP, DUR_L, DISC = 1.20, 0.20, 10, 4.5
net_pp = PREM - CDR_PP
ann = NOT * net_pp / 100
pv = sum(ann / (1 + DISC / 100) ** t for t in range(1, 11))
yrs = list(range(0, 11))
path_a = [sum(ann * (1 + DISC / 100) ** (t - k) for k in range(1, t + 1)) for t in yrs]
path_b = [pv * (1 + DISC / 100) ** t for t in yrs]
assert abs(path_a[-1] - path_b[-1]) < 0.05, "both paths must end at the same value"
chart = band_lines(yrs, [("Top-down curve: day-1 release", path_b, BLUE, 3), ("Carry only", path_a, C1 if False else "#7c838e", 2.4)],
                   W=640, H=340, yfmt=lambda v: f"${v:.0f}MM", xlab="Years after the switch", step=2, right=210, y0=0, y1=14)
cap_pp = NOT * 3.91 / 100
tape = calc([
    ("", "Sell provincial bonds, buy IG private placement", m(NOT, 0)),
    ("+", "Premium over government (public est)", pct(PREM)),
    ("−", "Credit default reserve (A−/BBB+, 10y)", pct(CDR_PP)),
    ("=", "Net spread, per year", f"{pct(net_pp)} → {m(ann, 1)}", "res"),
    ("", "", "", "gap"),
    ("head", "A. Asset not in the discount curve (e.g. surplus)", "", "head"),
    ("→", "P&L each year, for 10 years", m(ann, 1)),
    ("head", "B. Asset in the reference portfolio (top-down)", "", "head"),
    ("→", f"Day 1: discount rate rises, liability ({DUR_L}y) falls", m(pv, 1), "big"),
    ("→", "Later years: the higher curve unwinds through insurance finance expense", "≈ nil"),
    ("", "", "", "gap"),
    ("×", f"LICAT capital 0% → 3.9%: {m(cap_pp, 1)}", f"{licat_after(cap_pp) - LICAT:+.2f} pts"),
], title="Calculator: one relative value switch", tag=ill(), width=470,
    foot=f"Day-1 value = present value of 10 years of net spread at {DISC}%. Same economics, different timing.")
slide("A relative value switch pays twice as fast when the asset backs liabilities: the top-down curve books years of spread on day 1",
      card("Cumulative pre-tax P&L from the switch, $MM, reinvested at 4.5% " + ill(), chart, style="flex:1") + tape,
      "Premium over government: cdn-life-insurer-alm research (est). Reserve, duration and reinvestment rate are illustrative. "
      "Mechanics simplified: RBC's reference-portfolio rules decide how much of a switch reaches the curve.",
      sec=S2, fill=True)

# ================================================================= 9. 2c downgrades
FAC = {"A": (0.75, 2.00, 3.00), "BBB": (1.50, 4.00, 4.75), "BB": (3.75, 8.00, 8.00)}
W, H = 420, 300
gx0, gy0, gw = 50, 260, 330
sy2 = lambda v: gy0 - v * 26
g = []
for t in range(0, 10, 2):
    g.append(f'<line x1="{gx0}" x2="{gx0 + gw}" y1="{sy2(t):.1f}" y2="{sy2(t):.1f}" stroke="{GRID}"/>')
    g.append(text(gx0 - 8, sy2(t) + 4, f"{t}%", 10.5, SUB, "end"))
for i, (r, fs) in enumerate(FAC.items()):
    cx = gx0 + 20 + i * 108
    for j, (v, colr) in enumerate(zip(fs, ["#cce3fd", "#6aabf1", BLUE])):
        x = cx + j * 26
        g.append(f'<rect x="{x}" y="{sy2(v):.1f}" width="22" height="{v * 26:.1f}" rx="2" fill="{colr}"/>')
        g.append(text(x + 11, sy2(v) - 5, f"{v:g}", 10, INK, "middle"))
    g.append(text(cx + 37, gy0 + 18, r, 13, INK, "middle", True))
g.append(f'<line x1="{gx0}" x2="{gx0 + gw}" y1="{gy0}" y2="{gy0}" stroke="{REF}"/>')
fac_svg = svg(W, H, g)
BN, WID, SD = 1000.0, 150, 7.5
cdr_up = 85 - 25
cap_up = BN * (FAC["BB"][2] - FAC["BBB"][2]) / 100
mtm = -BN * WID / 1e4 * SD
offset = BN * (WID - cdr_up) / 1e4 * SD
net_l = mtm + offset
tape = calc([
    ("", "Position: 10y BBB corporates downgraded to BB", f"${BN / 1000:.0f}BN"),
    ("head", "Capital", "", "head"),
    ("+", "Required capital: LICAT factor 4.75% → 8.00%", m(cap_up)),
    ("=", f"LICAT ratio, from {LICAT:.1f}%", f"{licat_after(cap_up):.1f}% ({licat_after(cap_up) - LICAT:+.1f} pts)", "res"),
    ("head", "P&L, if the bonds back liabilities (top-down curve)", "", "head"),
    ("−", f"Spread widens {WID} bp × {SD} duration (FVTPL)", m(mtm)),
    ("+", f"Discount rate rises by {WID} − {cdr_up} bp of extra reserve", m(offset)),
    ("=", f"Net: the reserve increase × duration; after tax {m(net_l * (1 - TAX))}", m(net_l), "big"),
    ("head", "P&L, if the bonds sit in surplus", "", "head"),
    ("=", f"Full mark-to-market (FVTPL), or OCI + lifetime ECL (FVOCI); after tax {m(mtm * (1 - TAX))}", m(mtm), "res"),
], title="Calculator: $1BN falls from BBB to BB", tag=ill(), width=520,
    foot=f"Compare: the earnings risk limit is ${EAR_LIMIT:.0f}MM after tax. LICAT effect on RBC Life's public resources and buffer, {FYE}.")
left = (f'<div class="card" style="flex:1;gap:8px"><h2>LICAT credit factor by rating and term {pub("OSFI guideline")}</h2>'
        + legend([("1 year", "#cce3fd"), ("5 years", "#6aabf1"), ("10 years", BLUE)]) + fac_svg
        + kv([(f"{rbc.below_ig_bonds:.2f}%", f"of RBC Life bonds are below investment grade; peer median {st('below_ig_bonds')['median']:.2f}%"),
              (f"{rbc.credit_cap_ga:.2f}%", f"credit risk capital, % of own General Account; median {st('credit_cap_ga')['median']:.2f}%")])
        + '<p class="cap">A downgrade costs twice: more required capital, and a loss that is mostly permanent because the default reserve resets.</p></div>')
slide("Downgrades cost twice: required capital jumps at the investment-grade line, and the higher default reserve turns into a P&L loss",
      left + tape,
      f"LICAT factors: OSFI LICAT guideline 2025, 3.1.2. RBC Life and peers: investment risk benchmark on the {SRC_ALM}, {FYE}. Spread move and duration are illustrative.",
      sec=S2, fill=True)

# ================================================================= 10. 3a CSM over-assets
over = CSM_ABL / NONPAR_ICL * 100
t_ = list(range(0, 21))
calm = [0] + [60 + 40 * (1 - 0.85 ** t) / (1 - 0.85 ** 20) for t in t_[1:]]
calm[0] = 60
ifrs = [100 * (1 - (1 - REL_RATE / 100) ** t) / (1 - (1 - REL_RATE / 100) ** 20) for t in t_]
emerg = band_lines(t_, [("Legacy (CALM): gain at issue", calm, C2, 2.6), ("IFRS 17: CSM released", ifrs, BLUE, 3)],
                   band=(ifrs, calm, "front-loaded under CALM"), W=560, H=300, yfmt=lambda v: f"{v:.0f}%", step=20, y0=0, y1=100,
                   xlab="Years since issue", right=200, xticks=[0, 5, 10, 15, 20])
runb = [("Within 1 year", RUN["Within 1 year"]), ("1 to 5 years", RUN["1 to 5 year"]), ("5 to 10 years", RUN["5 to 10 years"]), ("After 10 years", RUN["Thereafter"])]
run_svg = hbar(runb, lambda v: f"${v:,.0f}MM", W=300, rowh=30, label_w=96, right_w=62, tick_fmt=lambda v: f"{v:,.0f}", ntick=3)
bs_w, bs_h = 260, 300
bsy = lambda v: 270 - v * 2.4
g = [f'<rect x="20" y="{bsy(100):.1f}" width="90" height="{100 * 2.4:.1f}" fill="{F_BLUE}" stroke="{S_BLUE}"/>',
     text(65, bsy(50) + 4, "Assets", 12.5, INK, "middle", True),
     f'<rect x="130" y="{bsy(100 - over):.1f}" width="90" height="{(100 - over) * 2.4:.1f}" fill="{F_GREY}" stroke="{S_GREY}"/>',
     text(175, bsy(48) - 6, "Best estimate", 11.5, INK, "middle", True), text(175, bsy(48) + 9, "+ risk adj.", 11.5, INK, "middle", True),
     f'<rect x="130" y="{bsy(100):.1f}" width="90" height="{over * 2.4:.1f}" fill="{BLUE}"/>',
     text(232, bsy(100 - over / 2) + 4, f"CSM {over:.1f}%", 12, BLUE, bold=True),
     text(20, 292, "Non-par liabilities = 100", 11, SUB)]
bs_svg = svg(bs_w, bs_h, g)
slide(f"The CSM is a liability with no cash flows, so {over:.1f}% of non-par assets sit above what the policies will pay: legacy front-loaded earnings now held back",
      card("Why the assets exceed the cash-flow liabilities " + pub("Public, Oct 31, 2025 (est)"), bs_svg
           + kv([(m(CSM_ABL, 0), "General Account CSM (ABL), RBC Life"), (m(CSM_TOT, 0), "total CSM incl. seg fund and par")]), style="flex:0 0 300px")
      + card("Share of a policy's lifetime profit recognised, by year " + ill("Illustrative cohort"), emerg
             + '<p class="cap">Under CALM, new business booked most of its profit at issue. At IFRS 17 transition, unearned profit on in-force '
               f'business was taken back out of equity into the CSM. It now comes back at about {REL_RATE:.0f}% a year (2025 release rate).</p>', style="flex:1")
      + card("CSM release schedule " + pub("Public, RBC insurance"), run_svg
             + f'<p class="cap">RBC insurance segment CSM, net of reinsurance, {m(RUN_TOTAL, 0)} (RBC 2025 Annual Report, Note 15). '
               f'Weighted average life {DUR.csm_runoff_wal:.1f} years.</p>', style="flex:0 0 330px"),
      f"Source: {SRC_ALM}; CSM split per the study's METHODOLOGY (est); non-par insurance contract liabilities {m(NONPAR_ICL, 0)} (OSFI LF3). "
      "CSM and surplus durations analysis (csm_runoff). Profit curves illustrative.",
      sec=S3, fill=True)

# ================================================================= 11. 3b average yield
Y_CSM, ACC = 4.25, 3.25
inc, accr = CSM_ABL * Y_CSM / 100, CSM_ABL * ACC / 100
rel = CSM_ABL * REL_RATE / 100
W, H = 600, 330
items = [("Income on the CSM portfolio", inc, BLUE), ("Locked-in accretion on the CSM", -accr, BAD), ("Investment spread", inc - accr, GOOD)]
sxw = lambda v: 230 + v / 50 * 320
g = []
for t in range(-40, 51, 10):
    if t >= -40:
        pass
for t in [0, 10, 20, 30, 40, 50]:
    g.append(f'<line x1="{sxw(t):.1f}" x2="{sxw(t):.1f}" y1="20" y2="250" stroke="{GRID}"/>')
    g.append(text(sxw(t), 14, f"${t}MM", 10.5, SUB, "middle"))
run_ = 0
for i, (lab, v, colr) in enumerate(items):
    y = 36 + i * 72
    g.append(text(220, y + 26, lab, 12.5, INK, "end", True))
    if i == 0:
        xa, xb = sxw(0), sxw(v)
    elif i == 1:
        xa, xb = sxw(inc + v), sxw(inc)
    else:
        xa, xb = sxw(0), sxw(v)
    g.append(f'<rect x="{xa:.1f}" y="{y + 8}" width="{xb - xa:.1f}" height="30" rx="3" fill="{colr}"/>')
    g.append(text(xb + 8, y + 28, m(v), 12.5, colr, "start", True))
g.append(f'<line x1="{sxw(0):.1f}" x2="{sxw(0):.1f}" y1="20" y2="250" stroke="{REF}"/>')
g.append(text(20, 290, f"Separately, the CSM release itself ({REL_RATE:.0f}% a year ≈ {m(rel, 0)}) is insurance service result,", 11.5, SUB))
g.append(text(20, 306, "not investment income. The portfolio's job is to out-earn the accretion and to match the run-off.", 11.5, SUB))
wf = svg(W, H, g)
tape = calc([
    ("", f"Assets backing the General Account CSM {pub('Public')}", m(CSM_ABL, 0)),
    ("×", "Average portfolio yield", pct(Y_CSM)),
    ("=", "Investment income", m(inc), "res"),
    ("−", f"CSM accretion at locked-in rates, {pct(ACC)} (insurance finance expense)", m(accr)),
    ("=", "Investment spread on the CSM, pre-tax", m(inc - accr), "big"),
    ("", "", "", "gap"),
    ("→", "Each 10 bp of extra yield", m(CSM_ABL * 0.001, 2)),
    ("→", f"Released each year (about {REL_RATE:.0f}%): assets to reinvest or move to surplus", m(rel, 0)),
], title="Calculator: CSM portfolio yield vs accretion", tag=ill("Yield and accretion illustrative"), width=500,
    foot="Accretion uses each cohort's locked-in curve (transition or issue date), so it does not move with today's rates; the yield does.")
slide("The CSM portfolio earns its yield but pays locked-in accretion on the CSM: the spread between the two is the investment PnL",
      card("CSM portfolio, one year, pre-tax " + ill(), wf, style="flex:1") + tape,
      f"CSM: {SRC_ALM} (ABL CSM, est), {FYE}; release rate from the CSM and surplus durations analysis. Yield and accretion rate are illustrative.",
      sec=S3, fill=True)

# ================================================================= 12. 3c KRDs
KT = [1, 2, 3, 5, 7, 10, 15, 20]
flows = {1: RUN["Within 1 year"]}
for t in range(2, 6):
    flows[t] = RUN["1 to 5 year"] / 4
for t in range(6, 11):
    flows[t] = RUN["5 to 10 years"] / 5
for t in range(11, 21):
    flows[t] = RUN["Thereafter"] / 10           # assumption: after-10-year bucket spread over years 11 to 20 (est)
r0 = 0.035


def krd_profile(fl):
    """PV01 by key tenor: each flow's PV01 split between the two bracketing key tenors (triangular)."""
    out = {k: 0.0 for k in KT}
    for t, cf in fl.items():
        pv01 = cf * t / (1 + r0) ** (t + 1) * 1e-4
        if t <= KT[0]:
            out[KT[0]] += pv01
            continue
        for a, b_ in zip(KT, KT[1:]):
            if a <= t <= b_:
                w = (t - a) / (b_ - a)
                out[a] += pv01 * (1 - w)
                out[b_] += pv01 * w
                break
    return out


liab_k = krd_profile(flows)
pv_l = sum(cf / (1 + r0) ** t for t, cf in flows.items())
dur_l = sum(liab_k.values()) / pv_l * 1e4
asset_fl = {}
for t in range(1, 9):                     # illustrative ladder sized to the public duration estimate (4.1y)
    asset_fl[t] = 1.0
asset_k = krd_profile(asset_fl)
pv_a = sum(cf / (1 + r0) ** t for t, cf in asset_fl.items())
dur_a = sum(asset_k.values()) / pv_a * 1e4
scale = CSM_ABL / pv_a
la = {k: liab_k[k] / pv_l * 1e4 for k in KT}           # KRD contribution, years
aa = {k: asset_k[k] / pv_a * 1e4 for k in KT}
W, H = 700, 330
kx = lambda i: 80 + i * 76
ky = lambda v: 270 - v * 105
g = []
for t in [0, 0.5, 1.0, 1.5, 2.0]:
    g.append(f'<line x1="50" x2="690" y1="{ky(t):.1f}" y2="{ky(t):.1f}" stroke="{GRID}"/>')
    g.append(text(44, ky(t) + 4, f"{t:.1f}", 10.5, SUB, "end"))
for i, k in enumerate(KT):
    g.append(f'<rect x="{kx(i):.1f}" y="{ky(aa[k]):.1f}" width="24" height="{aa[k] * 105:.1f}" rx="2" fill="{BLUE}"/>')
    g.append(f'<rect x="{kx(i) + 26:.1f}" y="{ky(la[k]):.1f}" width="24" height="{la[k] * 105:.1f}" rx="2" fill="{C2}"/>')
    g.append(text(kx(i) + 25, 288, f"{k}y", 11, INK, "middle"))
g.append(f'<line x1="50" x2="690" y1="270" y2="270" stroke="{REF}"/>')
g.append(text(380, 318, "Key rate (each bar = years of duration contributed at that tenor)", 11, SUB, "middle"))
krd_svg = svg(W, H, g)
gap_pub = DUR.duration_gap_csm
three = [("CSM portfolio assets (est)", f"{DUR.csm_portfolio_duration:.1f}y", f"range {DUR.csm_portfolio_duration_low:.1f} to {DUR.csm_portfolio_duration_high:.1f}; FVOCI and amortized cost book", BLUE),
         ("CSM run-off, economic", f"{DUR.csm_runoff_wal:.1f}y", "weighted average life of the release schedule (disclosed)", C2),
         ("CSM under IFRS 17 accounting", "0y", "measured at locked-in rates: today's curve does not move it", REF)]
tri = "".join(f'<div class="fact"><b style="color:{c}">{v}</b><span><b>{esc(a)}</b><br>{esc(s)}</span></div>' for a, v, s, c in three)
side_html = (f'<div class="card" style="flex:0 0 400px;gap:10px"><h2>Three durations for one CSM {pub("Public est")}</h2><div class="facts">{tri}</div>'
             f'<p class="note"><b>Economic gap: {gap_pub:+.1f} years</b> (assets shorter than the run-off). If rates fall, the value of future CSM rises more than the assets.</p>'
             '<p class="note"><b>Accounting gap: the full asset duration.</b> At FVOCI, asset moves go to OCI, not P&L; at amortized cost, nowhere. '
             'Lengthening the CSM portfolio is an accounting-class decision first (4c).</p></div>')
slide("The CSM portfolio is about 4 years long while the CSM runs off over about 8: the KRDs show where the gap sits",
      card(f"Key rate durations, CSM portfolio vs CSM run-off " + ill("Shapes illustrative, totals public est"),
           legend([(f"CSM portfolio: equal ladder 1-8y, duration {dur_a:.1f}y", BLUE), (f"CSM run-off: release schedule, duration {dur_l:.1f}y (WAL {DUR.csm_runoff_wal:.1f}y)", C2)]) + krd_svg, style="flex:1")
      + side_html,
      f"Durations: CSM and surplus durations analysis (v2, ALM-repo basis): portfolio from realised OCI sensitivity of the FVOCI book (est), run-off from RBC 2025 AR Note 15. "
      f"KRD shapes: release schedule with the after-10-year bucket spread over years 11-20, discounted at {r0 * 100:.1f}%; asset ladder illustrative.",
      sec=S3, fill=True)

# ================================================================= 13. 4a NII
Y_S = 4.0
nii = SURPLUS * Y_S / 100
oci50 = SURPLUS * DUR.surplus_portfolio_duration * 0.005
W, H = 700, 440
g = [box(20, 170, 170, 100, "Surplus portfolio", [f"{m(SURPLUS, 0)} (est)", f"duration {DUR.surplus_portfolio_duration:.1f}y (est)"], F_BLUE, S_BLUE),
     box(260, 30, 170, 92, "FVTPL", ["fair value through P&L"], F_GREY, S_GREY),
     box(260, 174, 170, 92, "FVOCI", ["fair value through OCI"], F_GREY, S_GREY),
     box(260, 318, 170, 92, "Amortized cost", ["hold to collect"], F_GREY, S_GREY),
     elbow([(190, 205), (225, 205), (225, 76), (258, 76)], REF), arrow(192, 220, 258, 220), elbow([(190, 235), (225, 235), (225, 364), (258, 364)], REF),
     box(520, 40, 160, 150, "P&L (NII)", [], F_GRN, S_GRN, fs=15), box(520, 250, 160, 120, "OCI", [], F_GREY, S_GREY, fs=15),
     arrow(432, 66, 518, 80, "interest", GOOD, lx=470, ly=62), arrow(432, 90, 518, 120, "price moves", BAD, lx=470, ly=118),
     arrow(432, 200, 518, 150, "interest", GOOD, lx=476, ly=168), arrow(432, 232, 518, 290, "price moves", REF, lx=470, ly=280),
     arrow(600, 248, 600, 192, "", C2, dash=True), text(608, 228, "recycled\nwhen sold", 11, C2),
     arrow(432, 352, 518, 176, "interest, ECL", GOOD, lx=500, ly=330, anchor="end")]
flow_svg = svg(W, H, g)
tape = calc([
    ("", "Surplus portfolio (ALM study Surplus)", f"{m(SURPLUS, 0)} {pub('Public est')}"),
    ("×", "Book yield", pct(Y_S, 1)),
    ("=", "Net investment income, pre-tax", m(nii), "big"),
    ("→", "Each 10 bp of yield", m(SURPLUS * 0.001, 2)),
    ("", "", "", "gap"),
    ("head", "What else reaches P&L or OCI", "", "head"),
    ("→", f"50 bp rate move at {DUR.surplus_portfolio_duration:.1f}y duration", f"{m(oci50)} in OCI if FVOCI; in P&L if FVTPL"),
    ("→", "Selling an FVOCI bond", "crystallises its OCI as a realised gain or loss"),
    ("→", "FX on non-CAD assets", "P&L, offset only partly by the hedge (4b)"),
], title="Calculator: surplus NII", tag=ill("Yield illustrative"), width=470,
    foot="No liability sits against surplus, so there is no insurance finance expense: the whole yield is NII. Surplus still carries credit and market capital.")
slide("Surplus has no liability against it, so its whole yield is NII; the accounting class decides where the price moves go",
      card("How surplus income is realised", flow_svg, style="flex:1") + tape,
      f"Surplus size and duration: CSM and surplus durations analysis (v2, ALM-repo basis, est), {FYE}. FVOCI {rbc.fvoci:.1f}% of invested assets vs peer median "
      f"{st('fvoci')['median']:.1f}% (investment risk benchmark). Yield illustrative.",
      sec=S4, fill=True)

# ================================================================= 14. 4b FX hedge accounting
USD, FXR, SDUR = 500.0, 1.38, 6.0
cad = USD * FXR
pv01 = cad * SDUR * 1e-4
mv_rate, mv_basis = 25, 10
pnl_rate, pnl_basis = pv01 * mv_rate, pv01 * mv_basis
tot = pnl_rate + pnl_basis
ROWS = [("USD/CAD spot", "P&L (on amortized cost)", "P&L", "yes", "yes"),
        ("USD rates and spreads", "OCI", "P&L (USD leg)", "no", "yes"),
        ("CAD rates", "nothing", "P&L (CAD leg)", "no", "yes"),
        ("Cross-currency basis", "nothing", "P&L", "no", "part")]
th = "".join(f"<th>{h}</th>" for h in ["Bond (FVOCI)", "Swap (FVTPL)", "Offset today", "With hedge accounting"])
trs = "".join(f'<tr><td class="l"><b>{esc(a)}</b></td><td>{esc(bb)}</td><td>{esc(c)}</td><td>{mark(d)}</td><td>{mark(e if e != "part" else "part")}</td></tr>' for a, bb, c, d, e in ROWS)
mt = f'<table class="mtx roomy"><thead><tr><th class="l">Market move</th>{th}</tr></thead><tbody>{trs}</tbody></table>'
W, H = 640, 150
g = [box(10, 30, 180, 80, "USD bond", ["FVOCI, in surplus"], F_GRN, S_GRN),
     box(240, 30, 180, 80, "Cross-currency swap", ["pay USD, receive CAD", "always FVTPL"], F_ORNG, S_ORNG),
     box(470, 30, 160, 80, "Synthetic CAD bond", ["economically hedged"], F_BLUE, S_BLUE),
     text(215, 76, "+", 22, INK, "middle", True), text(445, 76, "=", 22, INK, "middle", True)]
dia = svg(W, H, g)
tape = calc([
    ("", "USD bond position", f"US${USD:,.0f}MM ≈ {m(cad, 0)}"),
    ("×", f"Swap rate sensitivity, {SDUR:.0f}y duration", f"{m(pv01, 2)} per bp"),
    ("", "", "", "gap"),
    ("→", f"CAD rates move {mv_rate} bp: swap P&L, no offset", m(pnl_rate)),
    ("→", f"Basis moves {mv_basis} bp", m(pnl_basis)),
    ("=", "P&L swing, pre-tax", m(tot), "res"),
    ("=", "After tax", f"{m(tot * (1 - TAX))} = {tot * (1 - TAX) / EAR_LIMIT * 100:.0f}% of the ${EAR_LIMIT:.0f}MM limit", "big"),
    ("", "", "", "gap"),
    ("→", "With cash-flow hedge accounting", "effective part to OCI; P&L only the ineffective part"),
], title="Calculator: the noise without hedge accounting", tag=ill(), width=470,
    foot="Economically the package is flat to USD; the volatility is accounting, but it uses the earnings limit all the same.")
slide("Without FX hedge accounting the swap is marked through P&L while the bond is not, so a fully hedged USD bond still moves earnings",
      f'<div class="card" style="flex:1;gap:10px"><h2>What moves where {ill("Mechanics: IFRS 9")}</h2>{dia}{mt}'
      '<p class="cap">FX on the bond\'s amortized cost goes to P&L and offsets the swap\'s FX. Everything else on the swap lands in P&L with nothing against it.</p></div>'
      + tape,
      "Position size, duration and market moves are illustrative. IFRS 9: FX on monetary FVOCI assets in P&L, fair value changes in OCI; derivatives at FVTPL unless designated in a hedge.",
      sec=S4, fill=True)

# ================================================================= 15. 4c HTC
D0, D1, TP, PP_SH, ILQ = DUR.surplus_portfolio_duration, 7.0, 0.35, 0.30, 0.45
lever1 = SURPLUS * TP / 100
lever2 = SURPLUS * PP_SH * ILQ / 100
fvtpl_hit = SURPLUS * D1 * 0.005
CMP = [("Interest and credit spread income", "P&L", "P&L", "P&L"),
       ("Rate and spread price moves", "P&L", "OCI", "not recognised"),
       ("Expected credit loss", "in the price", "P&L (12-month or lifetime)", "P&L (12-month or lifetime)"),
       ("Selling before maturity", "free", "free; OCI recycled", "restricted: infrequent or insignificant"),
       ("LICAT interest-rate and credit risk", "charged", "charged", "charged (capital is economic)")]
ct = table(["", "FVTPL", "FVOCI", "Amortized cost (HTC)"], CMP, left=1, cls="wrap roomy cmp")
W, H = 520, 210
items = [("Extend 2.9y → 7y: term premium", lever1, C1), (f"Move {PP_SH * 100:.0f}% into IG private placements", lever2, C3)]
sxh = lambda v: 250 + v / 18 * 250
g = []
acc_ = 0
for i, (lab, v, colr) in enumerate(items + [("Additional carry, pre-tax", lever1 + lever2, GOOD)]):
    y = 20 + i * 52
    g.append(text(240, y + 22, lab, 12, INK, "end", i == 2))
    xa = sxh(acc_) if i < 2 else sxh(0)
    xb = sxh(acc_ + v) if i < 2 else sxh(v)
    g.append(f'<rect x="{xa:.1f}" y="{y + 4}" width="{xb - xa:.1f}" height="28" rx="3" fill="{colr}"/>')
    g.append(text(xb + 6, y + 23, m(v), 12.5, INK, bold=True))
    if i < 2:
        acc_ += v
g.append(text(10, 190, f"Why not today: at 7y, a 50 bp move is {m(fvtpl_hit, 0)} pre-tax ({m(fvtpl_hit * (1 - TAX), 0)} after tax) through", 11.5, BAD))
g.append(text(10, 206, f"FVTPL, beyond the ${EAR_LIMIT:.0f}MM limit. Under hold to collect it never reaches P&L or OCI.", 11.5, BAD))
carry_svg = svg(W, H, g)
slide("A hold-to-collect book takes price moves out of P&L and OCI, which lets surplus run longer and more illiquid for more carry",
      card("What each accounting class does", ct + '<p class="cap">Hold to collect is an IFRS 9 business model chosen per portfolio at purchase; existing assets move only if the business model itself changes. '
           'Non-CAD assets in it still need FX hedge accounting (4b).</p>', style="flex:1")
      + card("Additional carry on surplus " + ill(), carry_svg
             + f'<p class="cap">Surplus {m(SURPLUS, 0)} and today\'s {D0:.1f}y duration are public estimates. Term premium {TP * 100:.0f} bp is illustrative; '
               f'the {ILQ * 100:.0f} bp illiquidity premium is the ALM study\'s IG private placement figure.</p>', style="flex:0 0 552px"),
      "IFRS 9 classification and measurement (business model and SPPI tests). Surplus and duration: CSM and surplus durations analysis (est); illiquidity premium: cdn-life-insurer-alm research. "
      f"After tax at {TAX * 100:.1f}%.",
      sec=S4, fill=True)

# ================================================================= 16. Appendix divider
slide("Appendix",
      '<div class="toc">' + "".join(f'<div class="tocrow"><span class="tn">{n}</span><div><b>{esc(t)}</b><br><span>{esc(s)}</span></div></div>' for n, t, s in [
          ("A1", "Market risk limit construct", "How the earnings and capital limits break down into factor limits"),
          ("A2", "Comparative analysis", "Where RBC Life sits on each risk measure against Canadian peers"),
          ("A3", "Key rate duration: how we measure it", "Bumping one point of the curve at a time"),
          ("A4", "Key rate duration: earnings risk", "Why a parallel hedge can still breach on a twist; the unhedged long end"),
          ("A5", "Competitor discount curves", "Actual curves against the risk-free reference, and the approach each insurer uses"),
          ("A6", "Relying on 12-13 bp of curve shift a year", "Where we are now and where that leads"),
          ("A7", "Inputs to replace", "Every illustrative number in this deck, slide by slide")]) + "</div>",
      "", sec=SA, cls="divider")

# ================================================================= 17. A1 limit construct
W, H = 1150, 500
g = [box(420, 10, 310, 64, "Board risk appetite", ["RBC Insurance, within the Bank's appetite"], F_BLUE, S_BLUE, fs=15),
     box(120, 120, 300, 84, "Earnings at risk", [f"1-in-10 year: ${EAR_LIMIT:.0f}MM after tax", "severe 1-in-40: $105MM (proposed)"], F_GRN, S_GRN, fs=14.5),
     box(730, 120, 300, 84, "Capital at risk", ["1-in-10: ≤ 3 LICAT points (proposed)", "severe: LICAT ≥ internal target"], F_GRN, S_GRN, fs=14.5),
     elbow([(575, 74), (575, 97), (270, 97), (270, 118)], REF), elbow([(575, 74), (575, 97), (880, 97), (880, 118)], REF)]
FCT = [("Interest rates", ["KRD / PV01 by bucket", "parallel and twist tests"]),
       ("Credit spread", ["CS01, rating mix", "issuer and sector caps"]),
       ("Equity and alternatives", ["delta, % of surplus", "LICAT 30-40% factors"]),
       ("FX", ["net open position", "hedge ratio"]),
       ("Liquidity and funding", ["repo % of GA", "liquidity after collateral"]),
       ("Accounting", ["OCI on FVOCI", "HTC sales"])]
fw = 176
for i, (t, ls) in enumerate(FCT):
    x = 10 + i * (fw + 12)
    g.append(box(x, 270, fw, 86, t, ls, F_GREY, S_GREY, fs=13.5, sub_fs=11))
    g.append(elbow([(x + fw / 2, 245), (x + fw / 2, 268)], REF, 1.4))
g.append(f'<line x1="{10 + fw / 2}" x2="{10 + 5 * (fw + 12) + fw / 2}" y1="245" y2="245" stroke="{REF}" stroke-width="1.4"/>')
g.append(elbow([(270, 206), (270, 245)], REF, 1.4, head=0.1))
g.append(elbow([(880, 206), (880, 245)], REF, 1.4, head=0.1))
g.append(text(575, 236, "allocated to factor sub-limits", 11.5, SUB, "middle", halo=True))
g += [box(10, 392, 1130, 92, "", [], "#fff", S_GREY),
      text(30, 420, "How it runs", 13, INK, bold=True),
      text(30, 444, "• Each sub-limit is sized so that the 1-in-10 shocks, combined with a correlation matrix, fit inside the earnings and capital limits", 12),
      text(30, 466, "• Early-warning triggers at 75%; breaches escalate to the CIO and Market Risk; the limit use is reported monthly with the KRD and CS01 profile", 12)]
slide(f"The market risk limit construct: two top-level limits, an after-tax earnings limit of ${EAR_LIMIT:.0f}MM and a capital limit, cascade into six factor limits",
      card("Market risk limit construct " + ill("Structure and levels to confirm"), svg(W, H, g), style="flex:1"),
      f"The ${EAR_LIMIT:.0f}MM after-tax limit is Abid's; the 1-in-40, LICAT-point and trigger levels are proposals from the Oct 2026 CIO risk appetite draft, "
      "to be replaced with the approved limit set. No peer publishes numeric market risk limits (CSM and surplus durations analysis).",
      sec=SA, fill=True)

# ================================================================= 18. A2 comparative
OSFI12 = ["RBC", "BMO", "MFC", "SLF", "CLF", "EMP", "IVA", "EQL", "COP", "IOF", "WAW", "BLU"]
ALLCAN9 = ["RBC", "BMO", "EMP", "IVA", "EQL", "COP", "IOF", "WAW", "BLU"]
WORD = {8: "eight", 9: "nine", 10: "ten", 11: "eleven"}
strip_rows = []
for mm_, r in ST[ST.strip == 1].sort_values("order").iterrows():
    ids = ALLCAN9 if "all-Canada" in r.peer_set else OSFI12
    vals = [LS.loc[i, mm_] for i in ids if i != "RBC"]
    f = (lambda d: (lambda v: f"{v:.{d}f}%"))(int(r.decimals))
    kind = "all-Canada filers" if "all-Canada" in r.peer_set else "OSFI peers"
    n_ = len([v for v in vals if isnum(v)])
    hint = f"{r.group}; the {WORD.get(n_, n_)} other {kind}" + (f"; {r.hint}" if isinstance(r.hint, str) else "")
    strip_rows.append(dict(metric=r.label, hint=hint, values=vals, median=r["median"], focus=r.rbc, fmt=f))
ORD = {1: "lowest", 2: "second-lowest", 3: "third-lowest"}
prof = (f'<div class="side" style="flex:0 0 300px">'
        f'<p>{b("Low on risk taken.")} Market and credit risk capital are both {ORD[int(st("market_cap_ga")["rank_from_low"])]} of nine all-Canada filers.</p>'
        f'<p>{b("High on private credit for its size.")} Private credit and mortgages are {rbc.private_credit:.1f}% of invested assets against {st("private_credit")["median"]:.1f}%.</p>'
        f'<p>{b("Alone on repo funding.")} Repos fund {rbc.repos_ga:.1f}% of the General Account; the median is nil. Liquid assets after collateral: {rbc.liquid_unenc:.1f}%.</p>'
        f'<p>{b("Thin on cushion.")} LICAT {rbc.licat_pct:.1f}% and a {rbc.buffer_pct:.1f}% buffer are both below the medians.</p>'
        f'<p class="cap">Sensitivities are not combined across risks, and no peer publishes limit levels, so the comparison is on exposures and capital, not on limits.</p></div>')
slide("Against Canadian peers, RBC Life takes little market and credit risk, runs a thinner capital cushion, and is alone in funding with repos",
      card("Where RBC Life sits on each measure " + pub(), dotstrip(strip_rows, W=840, rowh=41, label_w=330),
           "Each row is one measure on its own scale, lowest to highest. Grey dots are the other peers, the tick is their median, the blue dot is RBC Life.", style="flex:1")
      + prof,
      f"Source: investment risk benchmark (peer_stats.csv, landscape.csv) on the {SRC_ALM}. {FYE}; peers at their fiscal 2025 year-ends.",
      sec=SA, fill=True)

# ================================================================= 19. A3 KRD measure
KB = ["1y", "2y", "5y", "10y", "20y", "30y", "40y+"]
KA = [300, 650, 1900, 3550, 4550, 4150, 0]
KL = [250, 550, 1700, 3300, 4600, 4400, 300]
KN = [a - l for a, l in zip(KA, KL)]
assert sum(KN) == 0, "illustrative book is built flat to a parallel move"
W, H = 470, 330
cx_ = lambda t: 40 + t / 40 * 400
cy_ = lambda v: 260 - (v - 2.0) * 70
base = [(t, 2.5 + 1.6 * (1 - math.exp(-t / 9))) for t in [0, 1, 2, 3, 5, 7, 10, 15, 20, 25, 30, 35, 40]]
bump = [(t, v + (0.45 * max(0, 1 - abs(t - 10) / 5))) for t, v in base]
g = [f'<line x1="40" x2="440" y1="260" y2="260" stroke="{REF}"/>',
     f'<path d="M' + " L".join(f"{cx_(t):.1f},{cy_(v):.1f}" for t, v in base) + f'" fill="none" stroke="{REF}" stroke-width="2.4"/>',
     f'<path d="M' + " L".join(f"{cx_(t):.1f},{cy_(v):.1f}" for t, v in bump) + f'" fill="none" stroke="{C2}" stroke-width="2.4" stroke-dasharray="6 4"/>',
     arrow(cx_(10), cy_(dict(base)[10]) - 2, cx_(10), cy_(dict(bump)[10]) + 6, "", C2, 1.6, head=7),
     text(cx_(10) + 8, cy_(dict(bump)[10]) - 6, "bump the 10y point only", 11.5, C2, bold=True),
     text(cx_(5) - 4, 282, "5y", 11, SUB, "middle"), text(cx_(10), 282, "10y", 11, SUB, "middle"), text(cx_(15), 282, "15y", 11, SUB, "middle"),
     text(cx_(30), 282, "30y", 11, SUB, "middle"), text(cx_(40), 282, "40y", 11, SUB, "middle"),
     text(40, 312, "Revalue assets and liabilities; the change is the 10y key rate PV01.", 11.5, SUB),
     text(40, 326, "Repeat for each key tenor; the bumps add up to a parallel move.", 11.5, SUB)]
bump_svg = svg(W, H, g)
W2, H2 = 640, 330
kx2 = lambda i: 60 + i * 82
ky2 = lambda v: 250 - v / 5000 * 210
g = []
for t in [0, 1000, 2000, 3000, 4000, 5000]:
    g.append(f'<line x1="50" x2="630" y1="{ky2(t):.1f}" y2="{ky2(t):.1f}" stroke="{GRID}"/>')
    g.append(text(44, ky2(t) + 4, f"{t / 1000:.0f}", 10.5, SUB, "end"))
for i, k in enumerate(KB):
    g.append(f'<rect x="{kx2(i):.1f}" y="{ky2(KA[i]):.1f}" width="26" height="{KA[i] / 5000 * 210:.1f}" rx="2" fill="{BLUE}"/>')
    g.append(f'<rect x="{kx2(i) + 28:.1f}" y="{ky2(KL[i]):.1f}" width="26" height="{KL[i] / 5000 * 210:.1f}" rx="2" fill="{C2}"/>')
    g.append(text(kx2(i) + 27, 268, k, 11.5, INK, "middle", True))
    colr = GOOD if KN[i] > 0 else BAD if KN[i] < 0 else SUB
    g.append(text(kx2(i) + 27, 290, f"{KN[i]:+,}" if KN[i] else "0", 12, colr, "middle", True))
g.append(f'<line x1="50" x2="630" y1="250" y2="250" stroke="{REF}"/>')
g.append(text(50, 290, "Net", 12, INK, "end", True))
g.append(text(340, 318, "PV01, $ thousands per bp. Net = assets less liabilities (gain if that rate falls 1 bp).", 11, SUB, "middle"))
prof_svg = svg(W2, H2, g)
slide("Key rate duration: bump one point of the curve at a time and revalue both sides; the net by tenor is the exposure the hedge has to cover",
      card("How it is measured " + ill(), bump_svg
           + '<p class="cap">Liabilities are revalued on the IFRS 17 curve, illiquidity premium included. RBC holds the ultimate risk-free rate constant in its rate sensitivity '
             '(2025 AR, Note 15), so beyond the last liquid point the liability barely moves with market rates.</p>', style="flex:0 0 500px")
      + card("Key rate profile, assets vs liabilities " + ill("Illustrative book"),
             legend([("Assets", BLUE), ("Liabilities", C2)]) + prof_svg
             + f'<p class="cap">Total PV01 matches ({sum(KA) / 1000:.2f} vs {sum(KL) / 1000:.2f} $MM per bp): flat to a parallel move, long the belly, short the long end.</p>', style="flex:1"),
      "Illustrative profile, not RBCI's. Method is the standard key rate duration (Ho, 1992) as used in ALM; ultimate-rate treatment from the discount curves analysis (ultimates_and_basis.csv).",
      sec=SA, fill=True)

# ================================================================= 20. A4 KRD earnings risk
def scen(shifts):
    return sum(n * s for n, s in zip(KN, shifts)) / 1000    # $MM pre-tax; shifts = bp fall per bucket


SC = [("Parallel, rates −50 bp", [50] * 7), ("Parallel, rates +50 bp", [-50] * 7),
      ("Long end −50 bp (20y and beyond)", [0, 0, 0, 0, 50, 50, 50]),
      ("Flattener: ≤10y +50, ≥20y −50", [-50, -50, -50, -50, 50, 50, 50]),
      ("Steepener: ≤10y −50, ≥20y +50", [50, 50, 50, 50, -50, -50, -50]),
      ("Beyond 30y only −25 bp", [0, 0, 0, 0, 0, 0, 25])]
sc_items = [(n, scen(s) * (1 - TAX)) for n, s in SC]
sc_svg = hbar(sc_items, lambda v: f"{'−' if v < 0 else '+'}${abs(v):.1f}MM", W=760, rowh=46, label_w=250, right_w=80,
              vmin=-50, vmax=50, refs=[(-EAR_LIMIT, f"−${EAR_LIMIT:.0f}MM limit", RISK)], tick_fmt=lambda v: f"{v:+.0f}" if v else "0")
side_html = (f'<div class="side" style="flex:0 0 360px">'
             f'<p>{b("Earnings risk")} = Σ (net PV01 at each tenor × that tenor\'s move). Assets at FVTPL and liabilities on the current curve both run through P&L, so the net is the P&L.</p>'
             f'<p>{b("A parallel hedge is not enough.")} The book on A3 is flat to a parallel move, yet a flattener costs {m(abs(sc_items[3][1]))} after tax, beyond the ${EAR_LIMIT:.0f}MM limit.</p>'
             f'<p>{b("The primary unhedged risk is the long end.")} Liability cash flows run past 30 years, where bonds are scarce and the curve is extrapolated. Falling long rates, or a '
             'change to the ultimate rate, raise liabilities with nothing on the asset side to offset.</p>'
             f'<p>{b("Hedges")}: long provincials, receive-fixed swaps at 30y, and KRD limits by bucket rather than one duration limit.</p></div>')
slide("Earnings risk comes from the key rate gaps, not the total duration: a twist at the long end can breach a limit that a parallel move never touches",
      card("After-tax P&L by rate scenario, on the illustrative book of A3 " + ill(), sc_svg, style="flex:1") + side_html,
      f"Illustrative profile and scenarios; after tax at {TAX * 100:.1f}%. The ${EAR_LIMIT:.0f}MM after-tax earnings risk limit is Abid's framing (Oct 2026).",
      sec=SA, fill=True)

# ================================================================= 21. A5 competitor curves
TEN = [1, 5, 10, 20, 30]
hr = lambda i: [HL.loc[i, f"dr_{t}y"] for t in TEN]
bmo_rf = [HL.loc["BMO", f"dr_{t}y"] - HL.loc["BMO", f"lp_{t}y"] for t in TEN]
curves = band_lines(TEN, [("RBC Life, spot (est)", hr("RBC"), BLUE, 3.2), ("Peer median, 16", hr("MEDIAN"), REF, 2.2),
                          ("MFC (highest premium)", hr("MFC"), "#a3a9b3", 1.6), ("Risk-free: BMO Life", bmo_rf, C3, 2.2)],
                    W=560, H=330, yfmt=lambda v: f"{v:.1f}%", xlab="Tenor, years", step=1, y0=2, y1=7, right=170, xticks=TEN)
peer_ids = [i for i in HL.index if i not in ("MEDIAN",)]
lp_items = sorted([(HL.loc[i, "insurer"], HL.loc[i, "lp_30y"]) for i in peer_ids], key=lambda t: -t[1])
APPR = {r.insurer: r.approach for _, r in HL.iterrows()}
short = {"top-down": "TD", "bottom-up": "BU", "hybrid": "hybrid", "top-down where asset-backed; bottom-up otherwise": "TD/BU",
         "bottom-up (Fiera IFRS 17 curve)": "BU"}
notes = {n: short.get(APPR.get(n), "") for n, _ in lp_items}
lp_svg = hbar(lp_items, lambda v: f"{v:.2f}%", W=560, rowh=19.5, label_w=118, right_w=90, refs=[(HL.loc["MEDIAN", "lp_30y"], "median", REF)],
              whisk={"RBC Life": (2.00, HL.loc["RBC", "lp_30y"])}, notes=notes, tick_fmt=lambda v: f"{v:.1f}%")
slide("Competitor discount curves: RBC Life's 30-year premium over risk-free is the highest in the peer set, even on the least favourable reference curve",
      card("Actual curves vs the risk-free reference, Canadian non-par, fiscal 2025 " + pub(), curves
           + '<p class="cap">RBC Life files 1-year forwards and no risk-free curve: spot is compounded from the forwards (est). Its ultimate rate is 4.10% against 5.15% at most peers.</p>', style="flex:1")
      + card("30-year illiquidity premium over risk-free " + pub(), lp_svg
             + '<p class="cap">RBC Life measured over BMO Life\'s risk-free curve at Oct 31, 2025; whisker = 2.00% to 2.49% across the TD Life, CIBC Life and BMO Life reference curves. '
               'TD = top-down, BU = bottom-up (own disclosures; blank = not stated).</p>', style="flex:0 0 590px"),
      "Source: discount curve analysis on the ALM repo basis (headline_fy2025.csv, ultimates_and_basis.csv): OSFI LF2 most illiquid bucket; AMF filers and Assumption from annual reports. "
      "RBC and BMO Oct 31, 2025; others Dec 31, 2025.",
      sec=SA, fill=True)

# ================================================================= 22. A6 12-13 bp a year
t30 = TR[TR.tenor == 30].set_index("pair")
now = t30.loc["mid2026"]
hx = [2024.83, 2025.83, 2026.58]
hrbc = [t30.loc["fy2024", "rbc_premium"], t30.loc["fy2025", "rbc_premium"], now.rbc_premium]
px = [2026.58] + [2027.83 + k for k in range(9)]
proj = [now.rbc_premium] + [now.rbc_premium + 0.125 * (x - 2026.58) for x in px[1:]]
lo_ = [now.rbc_premium] + [now.rbc_premium + 0.12 * (x - 2026.58) for x in px[1:]]
hi_ = [now.rbc_premium] + [now.rbc_premium + 0.13 * (x - 2026.58) for x in px[1:]]
W, H = 660, 360
cxp = lambda x: 56 + (x - 2024.5) / 11.0 * 450
cyp = lambda v: 320 - (v - 1.0) / 2.5 * 300
g = []
for t in [1.0, 1.5, 2.0, 2.5, 3.0, 3.5]:
    g.append(f'<line x1="56" x2="506" y1="{cyp(t):.1f}" y2="{cyp(t):.1f}" stroke="{GRID}"/>')
    g.append(text(48, cyp(t) + 4, f"{t:.1f}%", 10.5, SUB, "end"))
for x in [2025, 2027, 2029, 2031, 2033, 2035]:
    g.append(text(cxp(x), 340, str(x), 10.5, SUB, "middle"))
g.append(f'<line x1="56" x2="506" y1="320" y2="320" stroke="{REF}"/>')
g.append(f'<rect x="{cxp(2026.58):.1f}" y="14" width="{506 - cxp(2026.58):.1f}" height="306" fill="#f6f7f9"/>')
g.append(text(cxp(2026.58) + 6, 28, "projection", 10.5, SUB))
band = ("M" + " L".join(f"{cxp(x):.1f},{cyp(v):.1f}" for x, v in zip(px, hi_))
        + " L" + " L".join(f"{cxp(x):.1f},{cyp(v):.1f}" for x, v in zip(reversed(px), reversed(lo_))) + " Z")
g.append(f'<path d="{band}" fill="#9dc8f7" fill-opacity="0.45"/>')
pl = lambda xs, vs: "M" + " L".join(f"{cxp(x):.1f},{cyp(v):.1f}" for x, v in zip(xs, vs))
med_h = [t30.loc["fy2024", "peer_median"], t30.loc["fy2025", "peer_median"], now.peer_median]
max_h = [t30.loc["fy2024", "peer_max"], t30.loc["fy2025", "peer_max"], now.peer_max]
for vs, colr in [(med_h, REF), (max_h, "#a3a9b3")]:
    g.append(f'<path d="{pl(hx, vs)}" fill="none" stroke="{colr}" stroke-width="2"/>')
    g.append(f'<path d="{pl([hx[-1], 2035.83], [vs[-1], vs[-1]])}" fill="none" stroke="{colr}" stroke-width="1.6" stroke-dasharray="3 4"/>')
g.append(f'<path d="{pl(px, proj)}" fill="none" stroke="{BLUE}" stroke-width="2.4" stroke-dasharray="7 4"/>')
g.append(f'<path d="{pl(hx, hrbc)}" fill="none" stroke="{BLUE}" stroke-width="3.2"/>')
for x, v in zip(hx, hrbc):
    g.append(f'<circle cx="{cxp(x):.1f}" cy="{cyp(v):.1f}" r="4.5" fill="{BLUE}" stroke="#fff" stroke-width="1.5"/>')
g += [text(cxp(hx[1]), cyp(hrbc[1]) - 10, f"{hrbc[1]:.2f}%", 11.5, BLUE, "middle", True),
      text(cxp(hx[2]) + 4, cyp(hrbc[2]) + 18, f"now {hrbc[2]:.2f}%", 11.5, BLUE, "start", True),
      f'<circle cx="{cxp(px[-1]):.1f}" cy="{cyp(proj[-1]):.1f}" r="4.5" fill="{BLUE}"/>',
      text(cxp(px[-1]) + 8, cyp(proj[-1]) + 4, f"{proj[-1]:.2f}%", 12.5, BLUE, bold=True),
      text(cxp(px[-1]) + 8, cyp(proj[-1]) + 20, "RBC Life at", 11, BLUE),
      text(cxp(px[-1]) + 8, cyp(proj[-1]) + 34, "+12.5 bp a year", 11, BLUE),
      text(cxp(2035.83) + 8, cyp(max_h[-1]) + 4, f"Peer max {max_h[-1]:.2f}%", 11.5, "#7c838e", bold=True),
      text(cxp(2035.83) + 8, cyp(med_h[-1]) + 4, f"Peer median {med_h[-1]:.2f}%", 11.5, REF, bold=True),
      text(cxp(2031.2), cyp(2.45), "band: 12 to 13 bp a year", 10.5, SUB, "start")]
path = svg(W, H, g)
end_val = proj[-1]
NETPP = 1.00
need = 0.125 / NETPP * 100
gov = [GOV_SHARE]
while gov[-1] > 0:
    gov.append(max(gov[-1] - need, 0))
yrs_out = len(gov) - 1
gv_items = [(f"Fiscal {2025 + i}" + (" (Oct 31)" if i == 0 else ""), v) for i, v in enumerate(gov)]
gv_svg = hbar(gv_items, lambda v: f"{v:.0f}%", W=470, rowh=25, label_w=140, right_w=50, vmin=0, vmax=50, tick_fmt=lambda v: f"{v:.0f}%")
L_SC, D_SC = 10_000, 10
gain = L_SC * D_SC * 0.00125
slide(f"Relying on 12-13 bp of discount-curve lift a year takes RBC Life's 30-year premium from {now.rbc_premium:.2f}% to about {end_val:.1f}% by 2035, above every peer today",
      card("RBC Life 30-year premium over risk-free: history and +12.5 bp a year " + pub("History public (est)") + " " + ill("Projection"), path
           + f'<p class="cap">History: Oct 31 of 2024 and 2025, then Jul 31, 2026 (latest filing), on BMO Life\'s risk-free curve. Peers at Dec 31 and Jun 30. '
             f'Each 12.5 bp is worth roughly in-scope liabilities × duration × 0.125%: $10BN × 10 years ≈ {m(gain, 0)} pre-tax (illustrative).</p>', style="flex:1")
      + card("What funds it: government bonds left, % of investments " + ill(), gv_svg
             + calc([("", "Curve lift needed each year", "12.5 bp"),
                     ("÷", "Net spread of a government → IG private switch (after the default reserve)", pct(NETPP)),
                     ("=", "Share of the portfolio to switch, every year", f"{need:.1f}%", "res"),
                     ("→", f"Government bonds today {GOV_SHARE:.0f}% {pub('Public')}: years until they run out", f"about {yrs_out}", "big")])
             + '<p class="cap">After that, each further step needs riskier assets (mortgages, below-IG credit) or a change in method.</p>', style="flex:0 0 520px"),
      "History: discount curve analysis (trend.csv), OSFI LF2, est. Government share: OSFI LF2 via the CSM and surplus durations analysis. Projection and switch arithmetic illustrative.",
      sec=SA, fill=True)

# ================================================================= 23. A7 inputs to replace
REP = [
    ("3", "1a single currency", "Asset spread CORRA+110, repo CORRA+20, 2% haircut, credit default reserve 10 bp", "Current repo book: rates, haircuts, tenor; asset swap spreads"),
    ("4", "1b cross currency", "SOFR+135, basis 15 bp, CAD comparable CORRA+110", "USD holdings, CCS book, CSA terms"),
    ("5", "1c asset base vs funding", "Balance sheet proportions 50 / 50 / 16", "Repo-funded asset list by class"),
    ("6", "2a credit default reserve", "Reserve 5 / 10 / 25 / 85 bp by rating; example bond", "Actuarial credit default assumptions by rating and term"),
    ("7", "2b spread ladder", "Complexity premium 0.50%", "Spreads on recent ABF / structured purchases"),
    ("8", "2b relative value switch", "Reserve 20 bp, 10-year duration, 4.5% reinvestment", "Reference-portfolio rules; recent switch P&L"),
    ("9", "2c downgrades", "+150 bp spread move, 7.5 duration, $1BN position", "BBB book by sector; downgrade watch list"),
    ("10", "3a CSM over-assets", "Profit emergence curves", "Transition CSM by cohort"),
    ("11", "3b CSM yield", "Portfolio yield 4.25%, locked-in accretion 3.25%", "CSM portfolio book yield; locked-in curves"),
    ("12", "3c CSM KRDs", "1-8y asset ladder; run-off spread after year 10", "CSM portfolio KRDs; CSM release by year"),
    ("13", "4a surplus NII", "Book yield 4.0%", "Surplus book yield and NII"),
    ("14", "4b FX hedge accounting", "US$500MM, 6y swap, 25 bp / 10 bp moves", "USD surplus assets and CCS notional"),
    ("15", "4c hold to collect", "Term premium 35 bp; 30% to private placements", "Target duration and private share"),
    ("17", "A1 limit construct", "1-in-40 $105MM, 3 LICAT pts, 75% triggers", "Approved market risk limit set"),
    ("19-20", "A3-A4 key rate duration", "Seven-bucket PV01 profile", "Month-end KRD report"),
    ("22", "A6 curve lift", "$10BN × 10 years in scope; 1.00% net switch spread", "Liabilities on the top-down curve; DC shift attribution"),
]
rt = table(["Slide", "Topic", "Illustrative input", "Replace with (internal source)"], REP, left=4, cls="wrap rep")
slide("Inputs to replace before January 6: every illustrative number, by slide, and the internal figure that should stand in its place",
      card("Illustrative inputs " + ill(), rt, style="flex:1"),
      f"Public figures (tagged Public) come from the {SRC_ALM} and the project's analyses built on it, and need no replacement. {ILL_NOTE}",
      sec=SA, fill=True)

# ---------------------------------------------------------------- HTML document
CSS = f"""
@page {{ size: 1280px 720px; margin: 0; }}
* {{ box-sizing: border-box; }}
html, body {{ margin: 0; padding: 0; background: #fff; }}
body {{ font-family: Inter, "Helvetica Neue", Arial, "Liberation Sans", sans-serif; color: {INK}; font-size: 12.5px; line-height: 1.4; }}
.slide {{ position: relative; width: 1280px; height: 720px; padding: 30px 44px 0; overflow: hidden; break-after: page; }}
.slide:last-child {{ break-after: auto; }}
.sec {{ position: absolute; top: 12px; left: 44px; font-size: 11px; font-weight: 700; letter-spacing: .06em; text-transform: uppercase; color: {BLUE}; }}
h1 {{ font-family: Georgia, "Liberation Serif", "DejaVu Serif", serif; font-weight: 400; font-size: 23.5px; line-height: 1.22; margin: 0; max-width: 1180px; letter-spacing: -0.005em; }}
.slide.title h1 {{ font-size: 42px; max-width: 1000px; margin-top: 96px; }}
.slide.divider h1 {{ font-size: 40px; margin-top: 60px; }}
.body {{ position: absolute; top: 106px; left: 44px; width: 1192px; height: 554px; display: flex; gap: 16px; align-items: flex-start; }}
.body.fill {{ align-items: stretch; }}
.slide.title .body {{ top: 240px; height: 420px; }}
.slide.divider .body {{ top: 150px; height: 500px; }}
.foot {{ position: absolute; left: 44px; right: 44px; bottom: 14px; display: flex; justify-content: space-between; gap: 30px; font-size: 10px; color: {SUB}; line-height: 1.35; }}
.foot .pg {{ flex: 0 0 auto; }}
.card {{ background: #fff; border: 1px solid #e1e4e8; border-radius: 6px; padding: 12px 14px; display: flex; flex-direction: column; gap: 6px; min-width: 0; }}
.card h2 {{ font-size: 14px; font-weight: 600; margin: 0; display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }}
.card svg {{ max-width: 100%; height: auto; flex: 0 0 auto; }}
.step svg {{ max-width: none; }}
.cap {{ font-size: 11px; color: {SUB}; line-height: 1.4; margin: 0; }}
.note {{ font-size: 12.5px; line-height: 1.45; margin: 0; }}
.lead {{ font-size: 19px; line-height: 1.42; margin: 0; max-width: 1080px; color: {INK}; }}
.side {{ display: flex; flex-direction: column; gap: 12px; font-size: 13px; line-height: 1.45; min-width: 0; }}
.side p {{ margin: 0; }}
ul.tight {{ margin: 2px 0 0; padding-left: 18px; font-size: 12.5px; line-height: 1.45; }}
ul.tight li {{ margin: 0 0 6px; }}
.tag {{ display: inline-block; font-size: 9.5px; font-weight: 700; letter-spacing: .05em; text-transform: uppercase; border-radius: 3px; padding: 2px 6px; vertical-align: 1px; white-space: nowrap; }}
.tag.ill {{ background: #fdeee5; color: #b8521c; border: 1px solid #f3b48f; }}
.tag.pub {{ background: {FOCUS_BG}; color: {BLUE}; border: 1px solid #9dbbe0; }}
.kpis {{ display: flex; gap: 12px; }}
.kpi {{ flex: 1; border: 1px solid #e1e4e8; border-radius: 6px; padding: 12px 14px; }}
.kpi span {{ font-size: 12px; color: {SUB}; display: block; min-height: 34px; }}
.kpi b {{ display: block; font-size: 30px; font-weight: 600; margin: 4px 0 4px; letter-spacing: -0.01em; }}
.kpi small {{ font-size: 11.5px; color: {SUB}; display: block; line-height: 1.35; }}
.facts {{ display: flex; flex-direction: column; gap: 9px; }}
.fact {{ display: flex; gap: 12px; align-items: baseline; }}
.fact b {{ flex: 0 0 92px; font-size: 22px; font-weight: 600; letter-spacing: -0.01em; text-align: right; }}
.fact span {{ font-size: 12px; color: {SUB}; line-height: 1.35; }}
.fact span b {{ font-size: 12.5px; color: {INK}; flex: none; text-align: left; letter-spacing: 0; }}
.calc {{ background: #fbfcfd; }}
.ctitle {{ font-size: 14px; font-weight: 600; display: flex; align-items: center; gap: 8px; flex-wrap: wrap; margin-bottom: 2px; }}
table.tape {{ border-collapse: collapse; width: 100%; font-variant-numeric: tabular-nums; }}
table.tape td {{ padding: 5.5px 6px; border-bottom: 1px dotted #d5d9df; font-size: 12.5px; vertical-align: middle; }}
table.tape td.op {{ width: 20px; text-align: center; font-weight: 700; color: {SUB}; font-size: 14px; }}
table.tape td.plus {{ color: {GOOD}; }}
table.tape td.minus {{ color: {BAD}; }}
table.tape td.eq {{ color: {INK}; }}
table.tape td.lab {{ color: {INK}; text-align: left; white-space: normal; }}
table.tape td.val {{ text-align: right; white-space: normal; font-weight: 600; max-width: 230px; }}
table.tape tr.res td {{ border-top: 1.5px solid {REF}; border-bottom: 1px solid #d5d9df; background: #fff; }}
table.tape tr.big td {{ border-top: 1.5px solid {REF}; background: #e3f6f1; font-weight: 700; }}
table.tape tr.big td.val {{ font-size: 14px; color: #006b47; }}
table.tape tr.gap td {{ border: 0; padding: 3px; }}
table.tape tr.hd td {{ text-align: left; border: 0; padding: 8px 6px 2px; font-size: 11px; font-weight: 700; color: {SUB}; text-transform: uppercase; letter-spacing: .04em; }}
.lg {{ display: flex; flex-wrap: wrap; gap: 3px 14px; font-size: 11px; color: {INK}; margin: 0; }}
.lg i {{ display: inline-block; width: 10px; height: 10px; border-radius: 3px; vertical-align: -1px; margin-right: 5px; }}
.lg i.dash {{ width: 18px; height: 0; border-radius: 0; vertical-align: 3px; border-top: 2px dashed {REF}; }}
table {{ border-collapse: collapse; width: 100%; font-variant-numeric: tabular-nums; font-size: 12px; }}
th {{ font-weight: 600; color: {SUB}; text-align: right; border-bottom: 1px solid #9aa0a8; padding: 5px 7px; font-size: 11px; vertical-align: bottom; }}
td {{ text-align: right; padding: 5px 7px; border-bottom: 1px solid {GRID}; white-space: nowrap; vertical-align: middle; }}
th.l, td.l {{ text-align: left; }}
table.wrap td {{ white-space: normal; vertical-align: top; }}
table.roomy td {{ padding: 6px 8px; }}
table.cmp td {{ text-align: left; font-size: 14px; padding: 11px 9px; line-height: 1.4; }}
table.cmp th {{ text-align: left; font-size: 13px; color: {INK}; }}
table.lad td {{ font-size: 13px; padding: 9px 7px; }}
table.lad th {{ font-size: 11.5px; }}
table.cmp td:first-child {{ font-weight: 600; }}
table.rep td {{ text-align: left; font-size: 11.5px; padding: 4.2px 7px; }}
table.rep th {{ text-align: left; }}
table.mini td, table.mini th {{ padding: 5px 8px; font-size: 12.5px; }}
table.mtx th {{ text-align: center; font-size: 11.5px; color: {INK}; padding: 6px 6px; }}
table.mtx th.l {{ text-align: left; }}
table.mtx td {{ text-align: center; padding: 12px 6px; font-size: 12.5px; white-space: normal; }}
table.mtx td.l {{ text-align: left; }}
table.mtx td.eng {{ width: 330px; line-height: 1.45; }}
table.mtx td.eng .num {{ display: inline-block; width: 22px; height: 22px; border-radius: 50%; background: {BLUE}; color: #fff; text-align: center; line-height: 22px; font-weight: 700; margin-right: 8px; font-size: 12px; }}
table.mtx td.eng b {{ font-size: 14.5px; }}
table.mtx td.eng .how {{ color: {SUB}; font-size: 12px; display: inline-block; margin: 3px 0 0 30px; }}
table.mtx td.risk {{ color: {SUB}; font-size: 12px; width: 190px; }}
.mk {{ font-size: 19px; line-height: 1; vertical-align: middle; }}
.mk.full {{ color: {BLUE}; }}
.mk.part {{ color: #6aabf1; }}
.mk.none {{ color: #c9ccd2; }}
.mk.yes {{ color: {GOOD}; font-weight: 700; }}
.mk.no {{ color: {BAD}; font-weight: 700; }}
.steps {{ display: flex; flex-direction: column; gap: 10px; }}
.step {{ display: flex; gap: 10px; align-items: flex-start; }}
.step svg {{ flex: 0 0 30px; }}
.step p {{ margin: 3px 0 0; font-size: 13px; line-height: 1.45; }}
.toc {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px 40px; width: 100%; align-content: start; }}
.tocrow {{ display: flex; gap: 14px; align-items: flex-start; font-size: 15px; line-height: 1.4; }}
.tocrow .tn {{ flex: 0 0 44px; height: 30px; border-radius: 6px; background: {FOCUS_BG}; color: {BLUE}; font-weight: 700; text-align: center; line-height: 30px; }}
.tocrow span {{ color: {SUB}; font-size: 13px; }}
svg text {{ font-family: Inter, "Helvetica Neue", Arial, sans-serif; fill: {INK}; }}
svg text.tk {{ font-size: 10.5px; fill: {SUB}; }}
svg text.lb {{ font-size: 12px; }}
svg text.sl {{ font-size: 11px; fill: {INK}; }}
svg text.vl {{ font-size: 11.5px; }}
svg text.halo {{ paint-order: stroke; stroke: #fff; stroke-width: 3.5px; stroke-linejoin: round; }}
"""
# text() helper sets fill via attribute; CSS above sets INK on svg text, so attribute fills must win
CSS = CSS.replace(f"svg text {{ font-family: Inter, \"Helvetica Neue\", Arial, sans-serif; fill: {INK}; }}",
                  'svg text { font-family: Inter, "Helvetica Neue", Arial, sans-serif; }')

pages = []
for i, s in enumerate(SLIDES, start=1):
    sec = f'<div class="sec">{esc(s["sec"])}</div>' if s["sec"] else ""
    pages.append(f'<section class="slide {s["cls"]}">{sec}<h1>{esc(s["title"])}</h1><div class="body {"fill" if s["fill"] else ""}" data-shot="{i:02d}">{s["body"]}</div>'
                 f'<div class="foot"><span>{esc(s["source"])}</span><span class="pg">{i} / {len(SLIDES)}</span></div></section>')
DOC = f'<!doctype html><html><head><meta charset="utf-8"><title>RBCI PnL walkthrough</title><style>{CSS}</style></head><body>{"".join(pages)}</body></html>'

NODE = """
const { chromium } = require('playwright');
(async () => {
  const [html, pdf, shots] = process.argv.slice(2);
  const b = await chromium.launch();
  const p = await b.newPage({ viewport: { width: 1280, height: 720 }, deviceScaleFactor: 2 });
  await p.goto('file://' + html);
  await p.evaluate(() => document.fonts.ready);
  const over = await p.evaluate(() => [...document.querySelectorAll('.slide')].map((s, i) => {
    const body = s.querySelector('.body'), foot = s.querySelector('.foot'), h1 = s.querySelector('h1');
    const bb = body.getBoundingClientRect(), fb = foot.getBoundingClientRect(), hb = h1.getBoundingClientRect();
    let bottom = 0, right = 0;
    body.querySelectorAll('*').forEach(e => { const r = e.getBoundingClientRect(); if (r.width && r.height) { bottom = Math.max(bottom, r.bottom); right = Math.max(right, r.right); } });
    const issues = [];
    if (bottom > fb.top - 4) issues.push('body runs into the footer by ' + Math.round(bottom - fb.top + 4) + 'px');
    if (right > bb.right + 1) issues.push('body is ' + Math.round(right - bb.right) + 'px too wide');
    if (hb.bottom > bb.top - 2) issues.push('title runs into the body by ' + Math.round(hb.bottom - bb.top + 2) + 'px');
    if (fb.height > 30) issues.push('footer too tall');
    return issues.length ? (i + 1) + ': ' + issues.join('; ') : null;
  }).filter(Boolean));
  console.log('OVERFLOW ' + JSON.stringify(over));
  await p.pdf({ path: pdf, width: '1280px', height: '720px', printBackground: true, preferCSSPageSize: true,
                margin: { top: 0, right: 0, bottom: 0, left: 0 } });
  for (const el of await p.$$('[data-shot]')) {
    await el.screenshot({ path: shots + '/' + (await el.getAttribute('data-shot')) + '.png' });
  }
  await b.close();
})();
"""

with tempfile.TemporaryDirectory() as tmp:
    html_path = os.path.join(tmp, "deck.html")
    js_path = os.path.join(tmp, "print.js")
    shots = os.path.join(tmp, "shots")
    os.makedirs(shots)
    Path(html_path).write_text(DOC, encoding="utf-8")
    Path(js_path).write_text(NODE)
    env = dict(os.environ)
    env.setdefault("NODE_PATH", "/opt/node-tools/node_modules")
    subprocess.run(["node", js_path, html_path, str(PDF_OUT), shots], check=True, env=env)
    if os.environ.get("KEEP_HTML"):
        shutil.copy(html_path, os.environ["KEEP_HTML"])
    if os.environ.get("KEEP_SHOTS"):
        shutil.copytree(shots, os.environ["KEEP_SHOTS"], dirs_exist_ok=True)

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    PX = 1 / 96
    for i, s in enumerate(SLIDES, start=1):
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        big = s["cls"] in ("title", "divider")
        if s["sec"]:
            sb = sl.shapes.add_textbox(Inches(44 * PX), Inches(10 * PX), Inches(600 * PX), Inches(18 * PX))
            sb.text_frame.margin_left = sb.text_frame.margin_top = 0
            r = sb.text_frame.paragraphs[0].add_run()
            r.text = s["sec"].upper()
            r.font.name, r.font.size, r.font.bold = "Arial", Pt(8), True
            r.font.color.rgb = RGBColor(0x1F, 0x5F, 0xA8)
        ty = {"title": 126, "divider": 90}.get(s["cls"], 30)
        tb = sl.shapes.add_textbox(Inches(44 * PX), Inches(ty * PX), Inches(1180 * PX), Inches((110 if big else 70) * PX))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.TOP
        r = tf.paragraphs[0].add_run()
        r.text = s["title"]
        r.font.name, r.font.size, r.font.bold = "Georgia", Pt(30 if big else 17), False
        r.font.color.rgb = RGBColor(0x1F, 0x23, 0x29)
        top = {"title": 240, "divider": 150}.get(s["cls"], 106)
        sl.shapes.add_picture(os.path.join(shots, f"{i:02d}.png"), Inches(44 * PX), Inches(top * PX), width=Inches(1192 * PX))
        if s["source"]:
            ft = sl.shapes.add_textbox(Inches(44 * PX), Inches(672 * PX), Inches(1120 * PX), Inches(36 * PX))
            ft.text_frame.word_wrap = True
            ft.text_frame.margin_left = ft.text_frame.margin_right = ft.text_frame.margin_top = 0
            r = ft.text_frame.paragraphs[0].add_run()
            r.text = s["source"]
            r.font.name, r.font.size = "Arial", Pt(7.5)
            r.font.color.rgb = RGBColor(0x5D, 0x64, 0x70)
        pg = sl.shapes.add_textbox(Inches(1180 * PX), Inches(672 * PX), Inches(56 * PX), Inches(30 * PX))
        pg.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
        r = pg.text_frame.paragraphs[0].add_run()
        r.text = f"{i} / {len(SLIDES)}"
        r.font.name, r.font.size = "Arial", Pt(7.5)
        r.font.color.rgb = RGBColor(0x5D, 0x64, 0x70)
    prs.save(PPTX_OUT)
print("wrote", PDF_OUT.name, "and", PPTX_OUT.name, "slides:", len(SLIDES))
