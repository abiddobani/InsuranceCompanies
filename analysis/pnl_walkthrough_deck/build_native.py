"""How PnL is generated in RBC Insurance Investments: walkthrough deck in native PowerPoint.

Same content as the first (image-based) version, rebuilt at Abid's request (Dec 1, 2026) so that every
element is an editable PowerPoint object: text boxes, autoshapes and connectors for the infographics,
native tables for the calculators, and native charts (bar, column, XY) for the data.

Outline (Abid's email "Meeting with Neil", Nov 30, 2026): 1 Credit leverage, 2 Relative value
transactions, 3 CSM, 4 Surplus, appendix (risk limits with a peer comparison, key rate duration,
competitor discount curves, the 12-13 bp a year curve lift, inputs to replace).

Two kinds of numbers, tagged on every slide:
- Public: RBC Life and peer figures from the cdn-life-insurer-alm study and the project's analyses on it.
- Illustrative: round inputs that show the mechanics; slide 23 lists each with its internal replacement.

    uv run --with pandas --with python-pptx python build_native.py
    soffice --headless --convert-to pdf rbci-pnl-walkthrough.pptx      # PDF copy
"""
import math
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.enum.chart import XL_LABEL_POSITION
from pptx.util import Inches, Pt

from pptx_kit import (BAD, BLUE, C1, C2, C3, CARD_LINE, F_BLUE, F_GREY, F_GRN, F_ORNG, F_RED, FADED, GOOD, GRID, INK,
                      MUTED, REF, RISK, S_BLUE, S_GREY, S_GRN, S_ORNG, S_RED, SUB, TITLE_FONT, L, R, T, bar_chart, box,
                      card, circle, path, point_label, rgb, table, tag, tape, xy_chart)

HERE = Path(__file__).resolve().parent
IN = HERE / "inputs"
OUT = HERE / "rbci-pnl-walkthrough.pptx"
TAX = 0.265
EAR_LIMIT = 35.0


def rd(name, **kw):
    return pd.read_csv(IN / name, **kw)


def m(v, d=1):
    return f"{'−' if v < 0 else ''}${abs(v):,.{d}f}MM"


def pct(v, d=2):
    return f"{v:.{d}f}%"


# ================================================================= public inputs
LIC = rd("licat_required_capital_2025q4.csv").set_index("short_id")
Rr = LIC.loc["RBC"]
RES, BSB = Rr.capital_resources / 1000, Rr.bsb / 1000
NIR, PBT = Rr.net_investment_result / 1000, Rr.profit_before_tax / 1000
CRED, MKT = Rr.credit_risk / 1000, Rr.market_risk / 1000
LICAT = Rr.total_ratio
assert abs(RES / BSB * 100 - LICAT) < 0.1, "capital resources / buffer must tie to the filed LICAT ratio"


def licat_after(add_req_mm):
    return RES / (BSB + add_req_mm) * 100


LS = rd("landscape.csv").set_index("id")
ST = rd("peer_stats.csv").set_index("metric")
rbc = LS.loc["RBC"]
st = lambda k: ST.loc[k]
HL = rd("headline_fy2025.csv").set_index("id")
TR = rd("trend.csv")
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
GOV_SHARE = FVO.mix_government_bonds
REL_RATE = 15.9

SRC_ALM = "cdn-life-insurer-alm study (OSFI LF1 / LF2 / LF3 / LCQ returns, 2025 annual reports)"
FYE = "RBC Life fiscal 2025 = Oct 31, 2025"
ILL, PUB = "ill", "pub"
S1, S2, S3, S4, SA = ("1 · Credit leverage", "2 · Relative value transactions", "3 · CSM", "4 · Surplus", "Appendix")

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]
PAGES = []
TOP, BOT = 106, 660           # body area
H_BODY = BOT - TOP


def new_slide(title, source, sec="", big=False):
    s = prs.slides.add_slide(BLANK)
    if sec:
        T(s, 44, 10, 600, 16, f"**{sec.upper()}**", 8, BLUE)
    if big:
        T(s, 44, 110, 1150, 110, title, 34, INK, font=TITLE_FONT, line=0.95, anchor="b")
    else:
        T(s, 44, 28, 1180, 64, title, 18, INK, font=TITLE_FONT, line=1.0)
    if source:
        T(s, 44, 674, 1110, 34, source, 7.5, SUB)
    pg = T(s, 1170, 674, 66, 16, "", 7.5, SUB, align="r")
    PAGES.append(pg)
    s.notes_slide.notes_text_frame.text = f"{title}\n\nSource: {source}" if source else title
    return s


def facts(s, x, y, w, items, vsize=18, vw=86, gap=8, lsize=8.5, row=None):
    """Big value + label rows. Returns the y after the last row."""
    for v, lab in items:
        rh = row or max(34, 12 * math.ceil(len(lab) * lsize * 0.55 / (w - vw - 10)) + 6)
        T(s, x, y, vw, 26, f"**{v}**", vsize, INK, align="r")
        T(s, x + vw + 10, y + 3, w - vw - 10, rh, lab, lsize, SUB)
        y += rh + gap
    return y


# ================================================================= 1. Title
s = new_slide("How PnL is generated in RBC Insurance Investments",
              f"Source: {SRC_ALM}; project analyses built on it (investment risk benchmark, discount curves, CSM and surplus durations). Prepared Nov 30, 2026; native PowerPoint version Dec 1, 2026.",
              big=True)
T(s, 44, 236, 1100, 60, "A visual walkthrough for Neil, Maria and Yaniv, January 6, 2027: credit leverage, relative value transactions, "
  "the CSM portfolio and the surplus portfolio, with risk limits, key rate duration and competitor discount curves in the appendix.", 14)
kpis = [
    ("Invested assets, RBC Life", f"${rbc.invested_bn:.1f}BN", f"General Account excl. par / seg fund ${rbc.genacct_bn:.1f}BN"),
    ("Net investment result, fiscal 2025", m(NIR, 0), f"{NIR / PBT * 100:.0f}% of profit before tax ({m(PBT, 0)})"),
    ("Credit + market risk capital", m(CRED + MKT, 0), f"net investment result = {NIR / (CRED + MKT) * 100:.1f}% of it (peer median {st('nir_cm')['median']:.1f}%)"),
    ("LICAT total ratio", f"{LICAT:.1f}%", f"{rbc.pts_above_floor:.0f} pts above the study's 125% floor"),
    ("Repos, % of General Account", f"{rbc.repos_ga:.1f}%", f"{m(rbc.repos_mm, 0)}; peer median {st('repos_ga')['median']:.1f}%"),
]
kw = (1192 - 4 * 12) / 5
for i, (a, v, sub) in enumerate(kpis):
    x = 44 + i * (kw + 12)
    R(s, x, 340, kw, 128, "FFFFFF", CARD_LINE, 0.75, round_=0.04)
    T(s, x + 12, 350, kw - 24, 30, a, 9, SUB)
    T(s, x + 12, 382, kw - 24, 36, f"**{v}**", 24)
    T(s, x + 12, 424, kw - 24, 40, sub, 8.5, SUB)
T(s, 44, 488, 1150, 60,
  f"Figures above are public, RBC Life legal entity, {FYE}. Every slide tags its numbers: {{{{c:1F5FA8|PUBLIC}}}} from OSFI returns and annual "
  f"reports via the {SRC_ALM}; {{{{c:B8521C|ILLUSTRATIVE}}}} round inputs that show the mechanics, to be replaced with RBCI figures (list on the "
  "last slide). $MM and $BN are Canadian dollars; bp = basis point; pre-tax unless stated; after-tax at 26.5%. All charts, tables and diagrams are editable.", 9, SUB)

# ================================================================= 2. PnL map
s = new_slide("Four engines generate the investment PnL, and each one lands in a different line of the statements",
              f"Source: {SRC_ALM}, {FYE}; RBC 2025 Annual Report Note 15 (top-down discount rates). Channels are the general IFRS 17 / IFRS 9 mechanics.")
top = card(s, 44, TOP, 830, H_BODY, "The PnL map")
FULL, PART, NONE = "●", "○", "–"
ENG = [
    ("1", "Credit leverage", "Repo government bonds we already hold; buy spread assets with the cash", [FULL, PART, PART, NONE, FULL], "Funding and liquidity: repo roll, haircuts, margin"),
    ("2", "Relative value", "Swap lower-spread assets for higher-spread ones of similar risk", [FULL, FULL, PART, NONE, FULL], "Defaults and downgrades; the curve effect is front-loaded"),
    ("3", "CSM portfolio", "Assets held against unearned profit; earn yield, pay locked-in accretion", [FULL, NONE, NONE, FULL, PART], "Run-off shortens it; economic duration gap"),
    ("4", "Surplus portfolio", "Assets with no liability against them: the whole yield is ours", [FULL, NONE, FULL, FULL, PART], "Mark-to-market noise, FX without hedge accounting"),
]
rows = [["Engine and how it earns", "Carry (net interest)", "Discount curve (reserve release)", "Mark-to-market in P&L", "OCI", "LICAT capital used", "What can go wrong"]]
for n, t, how, ks, rk in ENG:
    rows.append([f"**{n}  {t}**\n{{{{c:5D6470|{how}}}}}".replace("{{c:5D6470|", "").replace("}}", "") if False else f"**{n}  {t}**\n{how}", *ks, rk])
gf = table(s, 56, top + 4, 806, [3.1, 0.9, 1.1, 1.0, 0.6, 0.9, 1.9], rows, size=9.5, row_h=82,
           aligns=["l", "c", "c", "c", "c", "c", "l"], head_size=8.5)
tb = gf.table
tb.rows[0].height = Pt(30)
for i in range(1, 5):
    p2 = tb.cell(i, 0).text_frame.paragraphs[1]
    for r_ in p2.runs:
        r_.font.size = Pt(8.5)
        r_.font.color.rgb = rgb(SUB)
    for j in range(1, 6):
        r_ = tb.cell(i, j).text_frame.paragraphs[0].runs[0]
        mk = r_.text
        r_.font.size = Pt(18 if mk != NONE else 12)
        r_.font.color.rgb = rgb(BLUE if mk != NONE else "C9CCD2")
    for r_ in tb.cell(i, 6).text_frame.paragraphs[0].runs:
        r_.font.size = Pt(8.5)
        r_.font.color.rgb = rgb(SUB)
T(s, 56, top + 4 + 40 + 4 * 82 + 14, 800, 30, "● main channel     ○ sometimes, depending on accounting class or whether the asset sits in the reference "
  "portfolio behind the discount curve     – not a channel", 8.5, SUB)
top = card(s, 890, TOP, 346, H_BODY, "Where it lands under IFRS 17", [("Public, fiscal 2025", PUB)])
y = facts(s, 902, top + 8, 322, [
    (m(NIR, 0), "net investment result = investment income less insurance finance expense"),
    (f"{NIR / PBT * 100:.0f}%", f"of RBC Life profit before tax ({m(PBT, 0)})"),
    (f"{NIR / (CRED + MKT) * 100:.1f}%", f"return on credit + market capital; peer median {st('nir_cm')['median']:.1f}%"),
    (f"{rbc.fvoci:.1f}%", f"of invested assets at FVOCI (peer median {st('fvoci')['median']:.1f}%): the CSM and surplus book")], gap=12, vw=104)
T(s, 902, y + 6, 322, 90, "Insurance finance expense unwinds the liabilities at the IFRS 17 discount curve. RBC builds that curve top-down "
  "from asset yields, so asset decisions move both lines.", 9.5)

# ================================================================= 3. 1a single currency
NOT, A_SPR, REPO, CDR_A5, F_A5 = 100.0, 110, 20, 10, 2.00
gross = A_SPR - REPO
net = gross - CDR_A5
cap = NOT * F_A5 / 100
roc = NOT * net / 1e4 / cap * 100
per_bn, cap_bn = 1000 * net / 1e4, 1000 * F_A5 / 100
licat_bn = licat_after(cap_bn) - LICAT
s = new_slide("Credit leverage, single currency: repo the bonds we already own and earn the spread between the new asset and the repo rate",
              f"Spreads, haircut and credit default reserve are illustrative. LICAT factor: OSFI LICAT guideline 2025, 3.1.2. Capital: OSFI LCQ, {FYE}.", S1)
top = card(s, 44, TOP, 660, H_BODY, "How the trade works", [("Illustrative", ILL)])
ox, oy = 70, top + 30
box(s, ox, oy, 210, 84, "Government bonds", "provincials / Canadas we already own\nkeep backing the liabilities", F_BLUE, S_BLUE)
box(s, ox + 400, oy, 210, 84, "Repo counterparty", "bank dealer\nlends cash against the bonds", F_ORNG, S_ORNG)
box(s, ox + 400, oy + 250, 210, 84, "Cash $100MM", "term repo, rolled every 1-3 months\nwe pay CORRA + 20 bp", F_ORNG, S_ORNG)
box(s, ox, oy + 250, 210, 84, "A-rated corporate, 5y", "$100MM, fixed coupon\nswapped to CORRA + 110 bp", F_GRN, S_GRN)
L(s, ox + 212, oy + 30, ox + 398, oy + 30, arrow=True)
T(s, ox + 215, oy + 8, 180, 16, "$102MM pledged (2% haircut)", 8.5, align="c")
L(s, ox + 505, oy + 86, ox + 505, oy + 248, arrow=True)
T(s, ox + 512, oy + 160, 80, 16, "cash out", 8.5)
L(s, ox + 398, oy + 292, ox + 212, oy + 292, arrow=True)
T(s, ox + 215, oy + 272, 180, 16, "buy", 8.5, align="c")
L(s, ox + 105, oy + 248, ox + 105, oy + 86, arrow=True, dash=True)
T(s, ox + 114, oy + 140, 90, 50, "bonds return at the end of each repo", 8.5, SUB)
cb = R(s, ox + 215, oy + 120, 180, 92, "FFFFFF", GOOD, 1.5, round_=0.1)
T(s, ox + 215, oy + 128, 180, 16, "**Spread captured**", 10, GOOD, align="c")
T(s, ox + 215, oy + 146, 180, 34, f"**{gross} bp**", 24, GOOD, align="c")
T(s, ox + 215, oy + 186, 180, 16, "no new interest-rate risk", 8.5, SUB, align="c")
T(s, ox - 10, oy + 360, 620, 50, "**Both legs float on CORRA**, so the trade adds credit spread and funding risk, not duration.\n"
  "The pledged bonds still hedge the liabilities; only their use as collateral elsewhere is lost.", 10)
tape(s, 716, TOP, 520, [
    ("", "Notional", m(NOT, 0)),
    ("+", "Asset yield, swapped to floating", f"CORRA + {A_SPR} bp"),
    ("−", "Repo funding cost", f"CORRA + {REPO} bp"),
    ("=", "Gross carry", f"{gross} bp → {m(NOT * gross / 1e4, 2)}", "res"),
    ("−", "Credit default reserve (A, 5y)", f"{CDR_A5} bp → {m(NOT * CDR_A5 / 1e4, 2)}"),
    ("=", "Net carry, pre-tax, per year", f"{net} bp → {m(NOT * net / 1e4, 2)}", "big"),
    ("", "", "", "gap"),
    ("×", "LICAT credit factor, A, 5y (guideline 3.1.2)", f"{F_A5:.2f}% → {m(cap, 1)}"),
    ("=", "Pre-tax return on capital", f"{roc:.0f}%", "res"),
    ("", "", "", "gap"),
    ("→", "Per $1BN: net carry a year; capital", f"{m(per_bn)}; {m(cap_bn, 0)}"),
    ("→", f"LICAT ratio effect per $1BN (from {LICAT:.1f}%)", f"{licat_bn:+.2f} pts"),
], "Calculator: $100MM, single currency", [("Illustrative", ILL)], h=H_BODY, row_h=26)
T(s, 728, 590, 496, 60, f"LICAT effect uses RBC Life's public capital resources ({m(RES, 0)}) and buffer ({m(BSB, 0)}) at Oct 31, 2025; "
  "the factor is the OSFI guideline's. Repo counterparty and encumbrance charges are left out.", 8.5, SUB)

# ================================================================= 4. 1b cross currency
U_SPR, BASIS, CAD_EQ = 135, 15, 110
cad_syn = U_SPR - BASIS
gross_x = cad_syn - REPO
net_x = gross_x - CDR_A5
s = new_slide("Credit leverage, cross currency: buy USD credit, swap it back to CAD floating, and keep the pick-up the basis leaves",
              "Spreads, basis and collateral are illustrative. The swap mechanics are standard; hedge accounting is covered in section 4b.", S1)
top = card(s, 44, TOP, 680, H_BODY, "How the trade works", [("Illustrative", ILL)])
ox, oy, bw = 58, top + 30, 148
for i, (t, sub, f, l_) in enumerate([("USD corporate", "A-rated, 5y\nfixed USD coupon", F_GRN, S_GRN),
                                     ("USD asset swap", f"fixed → SOFR\nSOFR + {U_SPR} bp", F_GREY, S_GREY),
                                     ("Cross-currency swap", f"USD SOFR → CAD CORRA\nbasis cost {BASIS} bp", F_ORNG, S_ORNG),
                                     ("CAD-equivalent", f"asset yield\nCORRA + {cad_syn} bp", F_BLUE, S_BLUE)]):
    box(s, ox + i * (bw + 16), oy, bw, 92, t, sub, f, l_, tcol=BLUE if i == 3 else INK)
    if i:
        L(s, ox + i * (bw + 16) - 15, oy + 46, ox + i * (bw + 16) - 1, oy + 46, arrow=True)
xr = ox + 3 * (bw + 16)
box(s, xr, oy + 180, bw, 80, "CAD repo", f"on government bonds\nCORRA + {REPO} bp", F_ORNG, S_ORNG)
L(s, xr + bw / 2, oy + 178, xr + bw / 2, oy + 94, arrow=True)
T(s, xr + bw / 2 + 6, oy + 128, 60, 16, "funds", 8.5)
R(s, ox, oy + 170, 470, 104, "FFFFFF", S_GREY, 0.75, round_=0.06)
T(s, ox + 12, oy + 178, 450, 92, ["**Why go to USD**", f"• Same name in CAD: CORRA + {CAD_EQ} bp; in USD, swapped: CORRA + {cad_syn} bp",
                                  "• Deeper market, more issuers and tenors: better diversification",
                                  "• FX is hedged away: principal and coupons locked in CAD at inception"], 9.5, space=3)
T(s, ox, oy + 300, 640, 120, ["{{c:C4524D|What the swap adds}}",
                              "• Collateral (CSA): a 10% move in USD/CAD calls about $10MM per $100MM, in cash or bonds",
                              "• P&L noise: the swap is marked to market; without hedge accounting it does not offset the bond (4b)",
                              "• Counterparty credit and a LICAT charge on the swap exposure"], 9.5, space=3)
tape(s, 736, TOP, 500, [
    ("", "Notional, CAD equivalent", m(NOT, 0)),
    ("+", "USD asset, swapped to floating", f"SOFR + {U_SPR} bp"),
    ("−", "Cross-currency basis (USD → CAD)", f"{BASIS} bp"),
    ("=", "CAD-equivalent asset yield", f"CORRA + {cad_syn} bp", "res"),
    ("→", "Pick-up over the same name in CAD", f"+{cad_syn - CAD_EQ} bp"),
    ("−", "Repo funding cost", f"CORRA + {REPO} bp"),
    ("=", "Gross carry", f"{gross_x} bp → {m(NOT * gross_x / 1e4, 2)}", "res"),
    ("−", "Credit default reserve (A, 5y)", f"{CDR_A5} bp"),
    ("=", "Net carry, pre-tax, per year", f"{net_x} bp → {m(NOT * net_x / 1e4, 2)}", "big"),
    ("", "", "", "gap"),
    ("→", "Liquidity to hold for a 10% FX move", m(NOT * 0.10, 0)),
    ("→", "Per $1BN, net carry a year", m(1000 * net_x / 1e4)),
], "Calculator: $100MM, cross currency", [("Illustrative", ILL)], h=H_BODY, row_h=26)
T(s, 748, 590, 476, 50, "Spreads and basis are illustrative and move daily; the pick-up must cover the basis, the collateral and the P&L noise of the swap.", 8.5, SUB)

# ================================================================= 5. 1c asset base vs funding
s = new_slide("The repo lets the asset base differ from what funds it: the bonds keep hedging the liabilities while the cash buys spread",
              f"Source: {SRC_ALM}; investment risk benchmark (landscape.csv), {FYE}; peers at their fiscal 2025 year-ends. LICAT guideline 2025, 2.1.2 and 3.5.", S1)
top = card(s, 44, TOP, 640, H_BODY, "Balance sheet before and after, per 100 of assets", [("Illustrative proportions", ILL)])
cats = ["Before: assets", "Before: funding", "After: assets", "After: funding"]
ser = [("Government bonds", [50, 0, 50, 0], "C9DBF2"), ("Credit", [50, 0, 50, 0], "BFEADF"),
       ("New credit, repo-funded", [0, 0, 16, 0], C3), ("Insurance liabilities", [0, 88, 0, 88], "D5D9DF"),
       ("Capital", [0, 12, 0, 12], "F3F4F6"), ("Repo", [0, 0, 0, 16], C2)]
bar_chart(s, 56, top, 616, 420, cats, ser, horizontal=False, stacked=True, fmt="0;;;", legend="b", gap=40, val_axis=False,
          label_color=INK)
T(s, 56, top + 430, 610, 40, "After the repo, the government bonds are pledged: still ours, still hedging the liabilities. The repo floats with CORRA "
  "and re-prices every roll.", 9, SUB)
top = card(s, 700, TOP, 536, H_BODY, "The asset base and its funding are separate decisions", [("Public, fiscal 2025", PUB)])
y = facts(s, 712, top + 6, 512, [
    (f"{rbc.repos_ga:.1f}%", f"of RBC Life's General Account funded by repos ({m(rbc.repos_mm, 0)}); {rbc.repos_ga_fy24:.1f}% a year earlier"),
    (f"{st('repos_ga')['median']:.1f}%", "median of the eleven other OSFI peers; only Sun Life (4.3%) uses repos at scale"),
    (f"{rbc.liquid_unenc:.0f}%", f"liquid assets after repo collateral, % of invested; peer median {st('liquid_unenc')['median']:.0f}%")])
T(s, 712, y + 6, 512, 200, ["• **Duration** comes from the government bonds; the repo does not change it.",
                            "• **Spread** comes from the new credit: any rating or tenor, swapped to floating.",
                            "• **Funding** is short and floating: it re-prices and must be rolled.",
                            "• **Limits that bind**: liquidity after collateral, encumbrance (LICAT deducts encumbered assets above an allowable "
                            "amount, 2.1.2), repo roll and haircut stress, not credit capital."], 10, space=6)

# ================================================================= 6. 2a credit default reserve
RF, SPR, CDR_EL, CDR_UL = 3.30, 1.40, 0.15, 0.10
s = new_slide("The credit default reserve is the slice of every spread we set aside for defaults; only the rest is earned or credited to the discount curve",
              "Reserve levels are illustrative round numbers, not RBC's IFRS 17 or actuarial assumptions. Top-down approach: RBC 2025 Annual Report, Note 15.", S2)
top = card(s, 44, TOP, 560, H_BODY, "One bond's yield, split: BBB corporate, 10 years", [("Illustrative", ILL)])
ch = bar_chart(s, 52, top, 230, 400, ["Asset yield"], [("Risk-free", [RF], "D5D9DF"), ("Spread", [SPR], "BFEADF")],
               horizontal=False, stacked=True, fmt='0.00"%"', mn=0, mx=5, unit=1, legend="b", gap=50)
ch = bar_chart(s, 318, top, 270, 400, ["The spread, enlarged (bp)"],
               [("Expected default", [CDR_EL * 100], "F5D3D1"), ("Unexpected loss", [CDR_UL * 100], F_RED),
                ("Earned / credited", [(SPR - CDR_EL - CDR_UL) * 100], C3)],
               horizontal=False, stacked=True, fmt='0" bp"', mn=0, mx=140, unit=20, legend="b", gap=50)
L(s, 286, top + 200, 318, top + 200, arrow=True)
T(s, 56, top + 410, 530, 40, f"The credit default reserve (CDR) is the part of the spread held back instead of recognised as income: "
  f"here {(CDR_EL + CDR_UL) * 100:.0f} bp of {SPR * 100:.0f} bp.", 9, SUB)
top = card(s, 620, TOP, 616, H_BODY, "How the reserve works", [("Illustrative", ILL)])
for i, txt in enumerate(["**Discount rate, top-down**: reference portfolio yield **less** the credit default reserve. RBC builds its IFRS 17 curve this way (2025 Annual Report, Note 15).",
                         "**Expected default**: probability of default × loss given default, by rating and term. **Unexpected loss**: a margin for the bad years.",
                         "**What we keep**: spread above the reserve. It is credited to the discount rate (lower reserves) or earned as carry."]):
    y = top + 6 + i * 62
    circle(s, 646, y + 12, 12, BLUE)
    T(s, 634, y + 4, 24, 16, f"**{i + 1}**", 10, "FFFFFF", align="c")
    T(s, 668, y, 552, 56, txt, 10)
CDR_TBL = [("AA", 5), ("A", 10), ("BBB", 25), ("BB", 85)]
table(s, 634, top + 200, 588, [1, 1, 1], [["Rating", "CDR per year", "Over 10 years"]] + [[r_, f"{v} bp", f"{v / 10:.2f}%"] for r_, v in CDR_TBL],
      size=10, row_h=26)
T(s, 634, top + 345, 588, 40, "The jump from BBB to BB is the cliff: the reserve more than triples, and LICAT capital rises too (2c).", 9, SUB)

# ================================================================= 7. 2b spread ladder
LAD = [("Government bonds", 0.0, 0.0, 0.0, 0.0, 0.0, False), ("Public IG corporates", 0.79, 0.0, 0.0, 3.9, 3.91, False),
       ("IG private placements", 0.79, 0.45, 0.0, 3.9, 3.91, False), ("IG asset-based / structured", 0.79, 0.45, 0.50, 3.9, 3.91, True),
       ("Commercial mortgages", 0.79, 1.00, 0.0, 6.0, 6.05, False)]
s = new_slide("Relative value: each step from public to private to complex credit adds a premium, and IG private credit costs no more capital than public",
              "Source: cdn-life-insurer-alm research/deck_v3_inputs.md, section 5 (pre-tax, arithmetic, switch out of government bonds); LICAT guideline 2025, "
              "3.1.2 and 3.1.6 (A/BBB 10-year average 3.9%). Return on capital = premium / capital per $100.", S2)
top = card(s, 44, TOP, 700, H_BODY, "Spread over government bonds, %, before the credit default reserve", [("Public est", PUB), ("Complexity illustrative", ILL)])
bar_chart(s, 52, top, 684, 380, [n for n, *_ in LAD],
          [("Public credit spread", [a for _, a, *_ in LAD], C1), ("Illiquidity premium (private)", [l for _, _, l, *_ in LAD], C3),
           ("Complexity premium", [c for _, _, _, c, *_ in LAD], C2)],
          horizontal=True, stacked=True, fmt='0.00;;;', mn=0, mx=2.0, unit=0.5, legend="t", gap=45, label_color="FFFFFF", cat_size=9.5)
T(s, 56, top + 390, 676, 60, "Public spread: Canadian government to public IG corporates, 0.79% (est, from ivari's filed yields, weighted to RBC Life's "
  "government mix). Illiquidity: 0.45% for IG private placements (SOA study via Voya), 1.0% for commercial mortgages (J.P. Morgan LTCMA). "
  "Complexity premium (asset-based / structured finance) is illustrative.", 8.5, SUB)
top = card(s, 760, TOP, 476, H_BODY, "What each premium costs in capital")
tb_rows = [["Asset", "Premium", "LICAT factor", "Capital per $100", "Return on capital"]] + [
    [n, f"{a + l + c:.2f}%" + (" (ill.)" if il else ""), f"{f:.1f}%", f"${cp:.2f}", f"{(a + l + c) / cp * 100:.0f}%" if cp else "n/a"]
    for n, a, l, c, f, cp, il in LAD]
table(s, 772, top + 4, 452, [1.6, 1.0, 0.8, 0.9, 0.9], tb_rows, size=9.5, row_h=40, head_size=8.5)
T(s, 772, top + 260, 452, 90, "IG private placements carry the same LICAT factor as public IG bonds of the same rating and term, so the illiquidity "
  "premium comes without extra capital; it is paid for in liquidity instead.", 9.5)

# ================================================================= 8. RV trade timing
PREM, CDR_PP, DUR_L, DISC = 1.20, 0.20, 10, 4.5
net_pp = PREM - CDR_PP
ann = NOT * net_pp / 100
pv = sum(ann / (1 + DISC / 100) ** t for t in range(1, 11))
yrs = list(range(0, 11))
path_a = [sum(ann * (1 + DISC / 100) ** (t - k) for k in range(1, t + 1)) for t in yrs]
path_b = [pv * (1 + DISC / 100) ** t for t in yrs]
assert abs(path_a[-1] - path_b[-1]) < 0.05
cap_pp = NOT * 3.91 / 100
s = new_slide("A relative value switch pays faster when the asset backs liabilities: the top-down curve books years of spread on day 1",
              "Premium over government: cdn-life-insurer-alm research (est). Reserve, duration and reinvestment rate are illustrative. "
              "Mechanics simplified: RBC's reference-portfolio rules decide how much of a switch reaches the curve.", S2)
top = card(s, 44, TOP, 700, H_BODY, "Cumulative pre-tax P&L from a $100MM switch, $MM, reinvested at 4.5%", [("Illustrative", ILL)])
ch = xy_chart(s, 52, top, 684, 420, [("Top-down curve: day-1 release", yrs, path_b, BLUE, 3, False, 6),
                                     ("Carry only", yrs, path_a, "7C838E", 2.25, False, 5)],
              0, 10, 0, 14, xfmt="0", yfmt='"$"0"MM"', xunit=1, yunit=2)
point_label(ch.plots[0].series[0], 1, f"{m(pv, 1)} on day 1", 9, BLUE, pos=XL_LABEL_POSITION.ABOVE)
point_label(ch.plots[0].series[0], 9, f"both reach {m(path_a[-1], 1)}", 9, INK, pos=XL_LABEL_POSITION.ABOVE)
T(s, 56, top + 428, 676, 20, "Years after the switch. Same economics, different timing.", 9, SUB)
tape(s, 760, TOP, 476, [
    ("", "Sell provincial bonds, buy IG private placement", m(NOT, 0)),
    ("+", "Premium over government (public est)", pct(PREM)),
    ("−", "Credit default reserve (A−/BBB+, 10y)", pct(CDR_PP)),
    ("=", "Net spread, per year", f"{pct(net_pp)} → {m(ann, 1)}", "res"),
    ("head", "A. Asset not in the discount curve (e.g. surplus)", "", "head"),
    ("→", "P&L each year, for 10 years", m(ann, 1)),
    ("head", "B. Asset in the reference portfolio (top-down)", "", "head"),
    ("→", f"Day 1: discount rate rises, liability ({DUR_L}y) falls", m(pv, 1), "big"),
    ("→", "Later years: the higher curve unwinds through insurance finance expense", "≈ nil"),
    ("", "", "", "gap"),
    ("×", f"LICAT capital 0% → 3.9%: {m(cap_pp, 1)}", f"{licat_after(cap_pp) - LICAT:+.2f} pts"),
], "Calculator: one relative value switch", [("Illustrative", ILL)], h=H_BODY, row_h=27)
T(s, 772, 600, 452, 40, f"Day-1 value = present value of 10 years of net spread at {DISC}%.", 8.5, SUB)

# ================================================================= 9. 2c downgrades
FAC = {"A": (0.75, 2.00, 3.00), "BBB": (1.50, 4.00, 4.75), "BB": (3.75, 8.00, 8.00)}
BN, WID, SD = 1000.0, 150, 7.5
cdr_up = 85 - 25
cap_up = BN * (FAC["BB"][2] - FAC["BBB"][2]) / 100
mtm = -BN * WID / 1e4 * SD
offset = BN * (WID - cdr_up) / 1e4 * SD
net_l = mtm + offset
s = new_slide("Downgrades cost twice: required capital jumps at the investment-grade line, and the higher default reserve turns into a P&L loss",
              f"LICAT factors: OSFI LICAT guideline 2025, 3.1.2. RBC Life and peers: investment risk benchmark on the {SRC_ALM}, {FYE}. Spread move and duration are illustrative.", S2)
top = card(s, 44, TOP, 560, H_BODY, "LICAT credit factor by rating and term, %", [("OSFI guideline", PUB)])
bar_chart(s, 52, top, 544, 320, list(FAC), [("1 year", [v[0] for v in FAC.values()], "CCE3FD"), ("5 years", [v[1] for v in FAC.values()], "6AABF1"),
                                            ("10 years", [v[2] for v in FAC.values()], BLUE)],
          horizontal=False, fmt='0.00', mn=0, mx=9, unit=2, legend="t", gap=60, overlap=-5, cat_size=10)
y = facts(s, 56, top + 334, 536, [(f"{rbc.below_ig_bonds:.2f}%", f"of RBC Life bonds are below investment grade; peer median {st('below_ig_bonds')['median']:.2f}%"),
                                  (f"{rbc.credit_cap_ga:.2f}%", f"credit risk capital, % of own General Account; median {st('credit_cap_ga')['median']:.2f}%")])
tape(s, 620, TOP, 616, [
    ("", "Position: 10y BBB corporates downgraded to BB", f"${BN / 1000:.0f}BN"),
    ("head", "Capital", "", "head"),
    ("+", "Required capital: LICAT factor 4.75% → 8.00%", m(cap_up)),
    ("=", f"LICAT ratio, from {LICAT:.1f}%", f"{licat_after(cap_up):.1f}% ({licat_after(cap_up) - LICAT:+.1f} pts)", "res"),
    ("head", "P&L, if the bonds back liabilities (top-down curve)", "", "head"),
    ("−", f"Spread widens {WID} bp × {SD} duration (FVTPL)", m(mtm)),
    ("+", f"Discount rate rises by {WID} − {cdr_up} bp of extra reserve", m(offset)),
    ("=", f"Net: reserve increase × duration; after tax {m(net_l * (1 - TAX))}", m(net_l), "big"),
    ("head", "P&L, if the bonds sit in surplus", "", "head"),
    ("=", f"Full mark-to-market (FVTPL), or OCI + lifetime ECL (FVOCI); after tax {m(mtm * (1 - TAX))}", m(mtm), "res"),
], "Calculator: $1BN falls from BBB to BB", [("Illustrative", ILL)], h=H_BODY, row_h=28, val_w=0.3)
T(s, 632, 590, 592, 50, f"Compare: the earnings risk limit is ${EAR_LIMIT:.0f}MM after tax. LICAT effect on RBC Life's public resources and buffer, {FYE}. "
  "The loss is mostly permanent because the default reserve resets.", 8.5, SUB)

# ================================================================= 10. 3a CSM over-assets
over = CSM_ABL / NONPAR_ICL * 100
s = new_slide(f"The CSM is a liability with no cash flows, so {over:.1f}% of non-par assets sit above what the policies will pay: legacy front-loaded earnings now held back",
              f"Source: {SRC_ALM}; CSM split per the study's METHODOLOGY (est); non-par insurance contract liabilities {m(NONPAR_ICL, 0)} (OSFI LF3). "
              "CSM and surplus durations analysis (csm_runoff). Profit curves illustrative.", S3)
top = card(s, 44, TOP, 300, H_BODY, "Assets vs cash-flow liabilities", [("Public, Oct 31, 2025 (est)", PUB)])
ch = bar_chart(s, 52, top, 284, 300, ["Assets", "Liabilities"], [("Assets", [100, 0], "C9DBF2"), ("Best estimate + risk adj.", [0, 100 - over], "D5D9DF"),
                                                                 (f"CSM: {over:.1f}% of non-par liabilities", [0, over], BLUE)],
               horizontal=False, stacked=True, fmt='0.0;;;', legend="b", gap=40, val_axis=False, label_color=INK)
ch.plots[0].series[2].data_labels.show_value = False
facts(s, 56, top + 310, 276, [(m(CSM_ABL, 0), "General Account CSM (ABL), RBC Life"), (m(CSM_TOT, 0), "total CSM incl. seg fund and par")], vsize=15, vw=100)
t_ = list(range(0, 21))
calm = [60] + [60 + 40 * (1 - 0.85 ** t) / (1 - 0.85 ** 20) for t in t_[1:]]
ifrs = [100 * (1 - (1 - REL_RATE / 100) ** t) / (1 - (1 - REL_RATE / 100) ** 20) for t in t_]
top = card(s, 356, TOP, 520, H_BODY, "Share of a policy's lifetime profit recognised, by year", [("Illustrative cohort", ILL)])
xy_chart(s, 364, top, 504, 340, [("Legacy (CALM): gain at issue", t_, calm, C2, 2.5, False, 0), ("IFRS 17: CSM released", t_, ifrs, BLUE, 3, False, 0)],
         0, 20, 0, 100, xfmt="0", yfmt='0"%"', xunit=5, yunit=20)
T(s, 368, top + 350, 496, 80, "Under CALM, new business booked most of its profit at issue. At IFRS 17 transition, unearned profit on in-force business was "
  f"taken back out of equity into the CSM. It now comes back at about {REL_RATE:.0f}% a year (2025 release rate). The gap between the lines is the "
  "front-loading.", 9, SUB)
top = card(s, 888, TOP, 348, H_BODY, "CSM release schedule, $MM", [("Public, RBC insurance", PUB)])
bar_chart(s, 896, top, 332, 240, ["Within 1 year", "1 to 5 years", "5 to 10 years", "After 10 years"],
          [("CSM release", [RUN["Within 1 year"], RUN["1 to 5 year"], RUN["5 to 10 years"], RUN["Thereafter"]], MUTED)],
          horizontal=True, fmt='"$"#,##0', mn=0, mx=800, unit=200, gap=45)
T(s, 900, top + 250, 324, 80, f"RBC insurance segment CSM, net of reinsurance, {m(RUN_TOTAL, 0)} (RBC 2025 Annual Report, Note 15). "
  f"Weighted average life {DUR.csm_runoff_wal:.1f} years.", 9, SUB)

# ================================================================= 11. 3b average yield
Y_CSM, ACC = 4.25, 3.25
inc, accr = CSM_ABL * Y_CSM / 100, CSM_ABL * ACC / 100
rel = CSM_ABL * REL_RATE / 100
s = new_slide("The CSM portfolio earns its yield but pays locked-in accretion on the CSM: the spread between the two is the investment PnL",
              f"CSM: {SRC_ALM} (ABL CSM, est), {FYE}; release rate from the CSM and surplus durations analysis. Yield and accretion rate are illustrative.", S3)
top = card(s, 44, TOP, 640, H_BODY, "CSM portfolio, one year, pre-tax, $MM", [("Illustrative", ILL)])
bar_chart(s, 52, top, 624, 330, ["Income on the CSM portfolio", "Locked-in accretion on the CSM", "Investment spread"],
          [("$MM", [inc, -accr, inc - accr], BLUE)], horizontal=True, fmt='"$"0;"−$"0;0', label_fmt='"$"0.0"MM";"−$"0.0"MM"',
          mn=-50, mx=50, unit=10,
          gap=50, point_colors={0: {1: BAD, 2: GOOD}}, cat_size=10)
T(s, 56, top + 340, 616, 60, f"Separately, the CSM release itself ({REL_RATE:.0f}% a year ≈ {m(rel, 0)}) is insurance service result, not investment income. "
  "The portfolio's job is to out-earn the accretion and to match the run-off.", 9.5)
tape(s, 700, TOP, 536, [
    ("", "Assets backing the General Account CSM (public)", m(CSM_ABL, 0)),
    ("×", "Average portfolio yield", pct(Y_CSM)),
    ("=", "Investment income", m(inc), "res"),
    ("−", f"CSM accretion at locked-in rates, {pct(ACC)} (insurance finance expense)", m(accr)),
    ("=", "Investment spread on the CSM, pre-tax", m(inc - accr), "big"),
    ("", "", "", "gap"),
    ("→", "Each 10 bp of extra yield", m(CSM_ABL * 0.001, 2)),
    ("→", f"Released each year (about {REL_RATE:.0f}%): assets to reinvest or move to surplus", m(rel, 0)),
], "Calculator: CSM portfolio yield vs accretion", [("Yield and accretion illustrative", ILL)], h=H_BODY, row_h=28)
T(s, 712, 420, 512, 50, "Accretion uses each cohort's locked-in curve (transition or issue date), so it does not move with today's rates; the yield does.", 9, SUB)

# ================================================================= 12. 3c KRDs
KT = [1, 2, 3, 5, 7, 10, 15, 20]
flows = {1: RUN["Within 1 year"]}
for t in range(2, 6):
    flows[t] = RUN["1 to 5 year"] / 4
for t in range(6, 11):
    flows[t] = RUN["5 to 10 years"] / 5
for t in range(11, 21):
    flows[t] = RUN["Thereafter"] / 10
r0 = 0.035


def krd_profile(fl):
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
asset_fl = {t: 1.0 for t in range(1, 9)}
asset_k = krd_profile(asset_fl)
pv_a = sum(cf / (1 + r0) ** t for t, cf in asset_fl.items())
dur_a = sum(asset_k.values()) / pv_a * 1e4
s = new_slide("The CSM portfolio is about 4 years long while the CSM runs off over about 8: the KRDs show where the gap sits",
              "Durations: CSM and surplus durations analysis (v2, ALM-repo basis): portfolio from realised OCI sensitivity of the FVOCI book (est), run-off from RBC 2025 AR "
              f"Note 15. KRD shapes: release schedule with the after-10-year bucket spread over years 11-20, discounted at {r0 * 100:.1f}%; asset ladder illustrative.", S3)
top = card(s, 44, TOP, 790, H_BODY, "Key rate durations, years contributed at each tenor", [("Shapes illustrative, totals public est", ILL)])
bar_chart(s, 52, top, 774, 440, [f"{k}y" for k in KT],
          [(f"CSM portfolio: equal ladder 1-8y, duration {dur_a:.1f}y", [asset_k[k] / pv_a * 1e4 for k in KT], BLUE),
           (f"CSM run-off: release schedule, duration {dur_l:.1f}y (WAL {DUR.csm_runoff_wal:.1f}y)", [liab_k[k] / pv_l * 1e4 for k in KT], C2)],
          horizontal=False, fmt='0.0', mn=0, mx=2.0, unit=0.5, legend="t", gap=60, overlap=-5, labels=False, cat_size=10)
top = card(s, 850, TOP, 386, H_BODY, "Three durations for one CSM", [("Public est", PUB)])
items = [(f"{DUR.csm_portfolio_duration:.1f}y", BLUE, "CSM portfolio assets (est)", f"range {DUR.csm_portfolio_duration_low:.1f} to {DUR.csm_portfolio_duration_high:.1f}; FVOCI and amortized cost book"),
         (f"{DUR.csm_runoff_wal:.1f}y", C2, "CSM run-off, economic", "weighted average life of the release schedule (disclosed)"),
         ("0y", REF, "CSM under IFRS 17 accounting", "measured at locked-in rates: today's curve does not move it")]
y = top + 6
for v, col, a, sub in items:
    T(s, 862, y, 70, 30, f"**{v}**", 20, col, align="r")
    T(s, 942, y + 2, 282, 50, [f"**{a}**", sub], 9, SUB)
    y += 62
T(s, 862, y + 6, 362, 200, [f"**Economic gap: {DUR.duration_gap_csm:+.1f} years** (assets shorter than the run-off). If rates fall, the value of future CSM rises more than the assets.",
                            "**Accounting gap: the full asset duration.** At FVOCI, asset moves go to OCI, not P&L; at amortized cost, nowhere. "
                            "Lengthening the CSM portfolio is an accounting-class decision first (4c)."], 10, space=8)

# ================================================================= 13. 4a NII
Y_S = 4.0
nii = SURPLUS * Y_S / 100
oci50 = SURPLUS * DUR.surplus_portfolio_duration * 0.005
s = new_slide("Surplus has no liability against it, so its whole yield is NII; the accounting class decides where the price moves go",
              f"Surplus size and duration: CSM and surplus durations analysis (v2, ALM-repo basis, est), {FYE}. FVOCI {rbc.fvoci:.1f}% of invested assets vs peer median "
              f"{st('fvoci')['median']:.1f}% (investment risk benchmark). Yield illustrative.", S4)
top = card(s, 44, TOP, 660, H_BODY, "How surplus income is realised")
ox, oy = 60, top + 20
box(s, ox, oy + 150, 150, 96, "Surplus portfolio", f"{m(SURPLUS, 0)} (est)\nduration {DUR.surplus_portfolio_duration:.1f}y (est)", F_BLUE, S_BLUE)
for i, (t, sub) in enumerate([("FVTPL", "fair value through P&L"), ("FVOCI", "fair value through OCI"), ("Amortized cost", "hold to collect")]):
    box(s, ox + 220, oy + 20 + i * 140, 160, 84, t, sub)
path(s, [(ox + 150, oy + 180), (ox + 185, oy + 180), (ox + 185, oy + 62), (ox + 218, oy + 62)])
L(s, ox + 150, oy + 200, ox + 218, oy + 200, arrow=True)
path(s, [(ox + 150, oy + 220), (ox + 185, oy + 220), (ox + 185, oy + 342), (ox + 218, oy + 342)])
box(s, ox + 460, oy + 20, 150, 150, "P&L (NII)", "", F_GRN, S_GRN, size=13)
box(s, ox + 460, oy + 240, 150, 110, "OCI", "", F_GREY, S_GREY, size=13)
L(s, ox + 382, oy + 45, ox + 458, oy + 60, GOOD, arrow=True)
T(s, ox + 392, oy + 30, 70, 14, "interest", 8, GOOD)
L(s, ox + 382, oy + 80, ox + 458, oy + 120, BAD, arrow=True)
T(s, ox + 384, oy + 106, 80, 14, "price moves", 8, BAD)
L(s, ox + 382, oy + 180, ox + 458, oy + 140, GOOD, arrow=True)
T(s, ox + 392, oy + 146, 70, 14, "interest", 8, GOOD)
L(s, ox + 382, oy + 214, ox + 458, oy + 280, REF, arrow=True)
T(s, ox + 386, oy + 250, 80, 14, "price moves", 8, REF)
L(s, ox + 382, oy + 330, ox + 458, oy + 165, GOOD, arrow=True)
T(s, ox + 384, oy + 312, 80, 14, "interest, ECL", 8, GOOD)
L(s, ox + 560, oy + 238, ox + 560, oy + 172, C2, arrow=True, dash=True)
T(s, ox + 566, oy + 196, 80, 30, "recycled when sold", 8, C2)
T(s, ox, oy + 400, 620, 60, "Interest always reaches P&L. Where price moves go is the accounting choice: P&L (FVTPL), OCI until sold (FVOCI), "
  "or nowhere (amortized cost).", 9.5)
tape(s, 716, TOP, 520, [
    ("", "Surplus portfolio (ALM study Surplus, public est)", m(SURPLUS, 0)),
    ("×", "Book yield", pct(Y_S, 1)),
    ("=", "Net investment income, pre-tax", m(nii), "big"),
    ("→", "Each 10 bp of yield", m(SURPLUS * 0.001, 2)),
    ("head", "What else reaches P&L or OCI", "", "head"),
    ("→", f"50 bp rate move at {DUR.surplus_portfolio_duration:.1f}y duration: OCI if FVOCI, P&L if FVTPL", m(oci50)),
    ("→", "Selling an FVOCI bond", "OCI becomes a realised gain or loss"),
    ("→", "FX on non-CAD assets", "P&L, offset only in part (4b)"),
], "Calculator: surplus NII", [("Yield illustrative", ILL)], h=H_BODY, row_h=30)
T(s, 728, 420, 496, 50, "No liability sits against surplus, so there is no insurance finance expense: the whole yield is NII. Surplus still carries "
  "credit and market capital.", 9, SUB)

# ================================================================= 14. 4b FX hedge accounting
USD, FXR, SDUR = 500.0, 1.38, 6.0
cadv = USD * FXR
pv01 = cadv * SDUR * 1e-4
mv_rate, mv_basis = 25, 10
pnl_rate, pnl_basis = pv01 * mv_rate, pv01 * mv_basis
tot = pnl_rate + pnl_basis
s = new_slide("Without FX hedge accounting the swap is marked through P&L while the bond is not, so a fully hedged USD bond still moves earnings",
              "Position size, duration and market moves are illustrative. IFRS 9: FX on monetary FVOCI assets in P&L, fair value changes in OCI; "
              "derivatives at FVTPL unless designated in a hedge.", S4)
top = card(s, 44, TOP, 700, H_BODY, "What moves where", [("Mechanics: IFRS 9", PUB)])
ox, oy = 64, top + 10
box(s, ox, oy, 180, 76, "USD bond", "FVOCI, in surplus", F_GRN, S_GRN)
T(s, ox + 184, oy + 22, 40, 30, "**+**", 20, align="c")
box(s, ox + 228, oy, 200, 76, "Cross-currency swap", "pay USD, receive CAD\nalways FVTPL", F_ORNG, S_ORNG)
T(s, ox + 432, oy + 22, 40, 30, "**=**", 20, align="c")
box(s, ox + 476, oy, 180, 76, "Synthetic CAD bond", "economically hedged", F_BLUE, S_BLUE)
YES, NO, PRT = "{{c:00875A|✓}}", "{{c:C4524D|✗}}", "{{c:1F5FA8|partly}}"
fx_tbl = table(s, 56, oy + 100, 676, [1.5, 1.4, 1.2, 0.9, 1.1],
      [["Market move", "Bond (FVOCI)", "Swap (FVTPL)", "Offset today", "With hedge accounting"],
       ["**USD/CAD spot**", "P&L (on amortized cost)", "P&L", YES, YES],
       ["**USD rates and spreads**", "OCI", "P&L (USD leg)", NO, YES],
       ["**CAD rates**", "nothing", "P&L (CAD leg)", NO, YES],
       ["**Cross-currency basis**", "nothing", "P&L", NO, PRT]], size=10, row_h=40, aligns=["l", "c", "c", "c", "c"])
for row in fx_tbl.table.rows:
    for c_ in row.cells:
        for r_ in c_.text_frame.paragraphs[0].runs:
            if r_.text in ("✓", "✗"):
                r_.font.size = Pt(15)
T(s, 56, oy + 320, 676, 60, "FX on the bond's amortized cost goes to P&L and offsets the swap's FX. Everything else on the swap lands in P&L with "
  "nothing against it. Under cash-flow hedge accounting the effective part goes to OCI.", 9.5, SUB)
tape(s, 760, TOP, 476, [
    ("", "USD bond position", f"US${USD:,.0f}MM ≈ {m(cadv, 0)}"),
    ("×", f"Swap rate sensitivity, {SDUR:.0f}y duration, per bp", m(pv01, 2)),
    ("", "", "", "gap"),
    ("→", f"CAD rates move {mv_rate} bp: swap P&L, no offset", m(pnl_rate)),
    ("→", f"Basis moves {mv_basis} bp", m(pnl_basis)),
    ("=", "P&L swing, pre-tax", m(tot), "res"),
    ("=", f"After tax: {tot * (1 - TAX) / EAR_LIMIT * 100:.0f}% of the ${EAR_LIMIT:.0f}MM limit", m(tot * (1 - TAX)), "big"),
    ("", "", "", "gap"),
    ("→", "With cash-flow hedge accounting: effective part to OCI", "P&L: ineffective part only"),
], "Calculator: the noise without hedge accounting", [("Illustrative", ILL)], h=H_BODY, row_h=30)
T(s, 772, 480, 452, 50, "Economically the package is flat to USD; the volatility is accounting, but it uses the earnings limit all the same.", 9, SUB)

# ================================================================= 15. 4c HTC
D0, D1, TP, PP_SH, ILQ = DUR.surplus_portfolio_duration, 7.0, 0.35, 0.30, 0.45
lever1 = SURPLUS * TP / 100
lever2 = SURPLUS * PP_SH * ILQ / 100
fvtpl_hit = SURPLUS * D1 * 0.005
s = new_slide("A hold-to-collect book takes price moves out of P&L and OCI, which lets surplus run longer and more illiquid for more carry",
              "IFRS 9 classification and measurement (business model and SPPI tests). Surplus and duration: CSM and surplus durations analysis (est); "
              f"illiquidity premium: cdn-life-insurer-alm research. After tax at {TAX * 100:.1f}%.", S4)
top = card(s, 44, TOP, 640, H_BODY, "What each accounting class does")
table(s, 56, top + 4, 616, [1.4, 0.8, 1.1, 1.3],
      [["", "FVTPL", "FVOCI", "Amortized cost (HTC)"],
       ["**Interest and spread income**", "P&L", "P&L", "P&L"],
       ["**Rate and spread price moves**", "P&L", "OCI", "not recognised"],
       ["**Expected credit loss**", "in the price", "P&L (12-month or lifetime)", "P&L (12-month or lifetime)"],
       ["**Selling before maturity**", "free", "free; OCI recycled", "restricted: infrequent or insignificant"],
       ["**LICAT interest-rate and credit risk**", "charged", "charged", "charged (capital is economic)"]],
      size=10.5, row_h=56, aligns=["l", "l", "l", "l"], head_size=10)
T(s, 56, top + 350, 616, 60, "Hold to collect is an IFRS 9 business model chosen per portfolio at purchase; existing assets move only if the business "
  "model itself changes. Non-CAD assets in it still need FX hedge accounting (4b).", 9, SUB)
top = card(s, 700, TOP, 536, H_BODY, "Additional carry on surplus, pre-tax, $MM", [("Illustrative", ILL)])
bar_chart(s, 708, top, 520, 230, [f"Extend {D0:.1f}y → {D1:.0f}y: term premium", f"Move {PP_SH * 100:.0f}% into IG private placements", "Additional carry"],
          [("$MM", [lever1, lever2, lever1 + lever2], C1)], horizontal=True, fmt='"$"0.0"MM"', mn=0, mx=15, unit=5, gap=45,
          point_colors={0: {1: C3, 2: GOOD}}, cat_size=9.5)
T(s, 712, top + 240, 512, 80, f"{{{{c:C4524D|Why not today}}}}: at {D1:.0f}y, a 50 bp move is {m(fvtpl_hit, 0)} pre-tax ({m(fvtpl_hit * (1 - TAX), 0)} after tax) "
  f"through FVTPL, beyond the ${EAR_LIMIT:.0f}MM limit. Under hold to collect it never reaches P&L or OCI.", 10)
T(s, 712, top + 320, 512, 60, f"Surplus {m(SURPLUS, 0)} and today's {D0:.1f}y duration are public estimates. Term premium {TP * 100:.0f} bp is "
  f"illustrative; the {ILQ * 100:.0f} bp illiquidity premium is the ALM study's IG private placement figure.", 9, SUB)

# ================================================================= 16. Appendix divider
s = new_slide("Appendix", "", SA, big=True)
TOC = [("A1", "Market risk limit construct", "How the earnings and capital limits break down into factor limits"),
       ("A2", "Comparative analysis", "Where RBC Life sits on each risk measure against Canadian peers"),
       ("A3", "Key rate duration: how we measure it", "Bumping one point of the curve at a time"),
       ("A4", "Key rate duration: earnings risk", "Why a parallel hedge can still breach on a twist; the unhedged long end"),
       ("A5", "Competitor discount curves", "Actual curves against the risk-free reference, and the approach each insurer uses"),
       ("A6", "Relying on 12-13 bp of curve shift a year", "Where we are now and where that leads"),
       ("A7", "Inputs to replace", "Every illustrative number in this deck, slide by slide")]
for i, (n, t, sub) in enumerate(TOC):
    x = 44 + (i % 2) * 600
    y = 270 + (i // 2) * 84
    R(s, x, y, 48, 32, F_BLUE, None, round_=0.15, text=f"**{n}**", size=11, color=BLUE)
    T(s, x + 62, y, 520, 70, [f"**{t}**", sub], 12, INK, space=2)

# ================================================================= 17. A1 limit construct
s = new_slide(f"The market risk limit construct: two top-level limits, an after-tax earnings limit of ${EAR_LIMIT:.0f}MM and a capital limit, cascade into six factor limits",
              f"The ${EAR_LIMIT:.0f}MM after-tax limit is Abid's; the 1-in-40, LICAT-point and trigger levels are proposals from the Oct 2026 CIO risk appetite draft, "
              "to be replaced with the approved limit set. No peer publishes numeric market risk limits (CSM and surplus durations analysis).", SA)
top = card(s, 44, TOP, 1192, H_BODY, "Market risk limit construct", [("Structure and levels to confirm", ILL)])
ox, oy = 66, top + 4
box(s, ox + 420, oy, 310, 60, "Board risk appetite", "RBC Insurance, within the Bank's appetite", F_BLUE, S_BLUE, size=12)
box(s, ox + 110, oy + 100, 310, 76, "Earnings at risk", f"1-in-10 year: ${EAR_LIMIT:.0f}MM after tax\nsevere 1-in-40: $105MM (proposed)", F_GRN, S_GRN, size=12, sub_size=9.5)
box(s, ox + 730, oy + 100, 310, 76, "Capital at risk", "1-in-10: ≤ 3 LICAT points (proposed)\nsevere: LICAT ≥ internal target", F_GRN, S_GRN, size=12, sub_size=9.5)
path(s, [(ox + 575, oy + 60), (ox + 575, oy + 80), (ox + 265, oy + 80), (ox + 265, oy + 98)])
path(s, [(ox + 575, oy + 80), (ox + 885, oy + 80), (ox + 885, oy + 98)])
FCT = [("Interest rates", "KRD / PV01 by bucket\nparallel and twist tests"), ("Credit spread", "CS01, rating mix\nissuer and sector caps"),
       ("Equity and alternatives", "delta, % of surplus\nLICAT 30-40% factors"), ("FX", "net open position\nhedge ratio"),
       ("Liquidity and funding", "repo % of GA\nliquidity after collateral"), ("Accounting", "OCI on FVOCI\nHTC sales")]
fw = 176
L(s, ox + 265, oy + 178, ox + 265, oy + 220)
L(s, ox + 885, oy + 178, ox + 885, oy + 220)
L(s, ox + fw / 2, oy + 220, ox + 5 * (fw + 12) + fw / 2, oy + 220)
T(s, ox + 420, oy + 200, 310, 16, "allocated to factor sub-limits", 8.5, SUB, align="c")
for i, (t, sub) in enumerate(FCT):
    x = ox + i * (fw + 12)
    L(s, x + fw / 2, oy + 220, x + fw / 2, oy + 242, arrow=True)
    box(s, x, oy + 244, fw, 80, t, sub, size=10.5, sub_size=8.5)
R(s, ox, oy + 350, 1124, 96, "FFFFFF", S_GREY, 0.75, round_=0.05)
T(s, ox + 16, oy + 360, 1090, 80, ["**How it runs**",
                                   "• Each sub-limit is sized so that the 1-in-10 shocks, combined with a correlation matrix, fit inside the earnings and capital limits",
                                   "• Early-warning triggers at 75%; breaches escalate to the CIO and Market Risk; limit use is reported monthly with the KRD and CS01 profile"], 10, space=4)

# ================================================================= 18. A2 comparative (dot strip in shapes)
OSFI12 = ["RBC", "BMO", "MFC", "SLF", "CLF", "EMP", "IVA", "EQL", "COP", "IOF", "WAW", "BLU"]
ALLCAN9 = ["RBC", "BMO", "EMP", "IVA", "EQL", "COP", "IOF", "WAW", "BLU"]
WORD = {8: "eight", 9: "nine", 10: "ten", 11: "eleven"}
ORD = {1: "lowest", 2: "second-lowest", 3: "third-lowest"}
s = new_slide("Against Canadian peers, RBC Life takes little market and credit risk, runs a thinner capital cushion, and is alone in funding with repos",
              f"Source: investment risk benchmark (peer_stats.csv, landscape.csv) on the {SRC_ALM}. {FYE}; peers at their fiscal 2025 year-ends.", SA)
top = card(s, 44, TOP, 870, H_BODY, "Where RBC Life sits on each measure", [("Public, fiscal 2025", PUB)])
T(s, 56, top - 2, 846, 14, "Each row is one measure on its own scale, lowest to highest. Grey dots are the other peers, the tick is their median, the blue dot is RBC Life.", 8, SUB)
rows_ = ST[ST.strip == 1].sort_values("order")
y0, rh = top + 18, 39
x0, x1 = 520, 860
for k, (mm_, r) in enumerate(rows_.iterrows()):
    ids = ALLCAN9 if "all-Canada" in r.peer_set else OSFI12
    vals = [LS.loc[i, mm_] for i in ids if i != "RBC" and pd.notna(LS.loc[i, mm_])]
    d = int(r.decimals)
    f = lambda v: f"{v:.{d}f}%"
    kind = "all-Canada filers" if "all-Canada" in r.peer_set else "OSFI peers"
    hint = f"{r.group}; the {WORD.get(len(vals), len(vals))} other {kind}" + (f"; {r.hint}" if isinstance(r.hint, str) else "")
    y = y0 + k * rh
    T(s, 56, y, 330, 14, f"**{r.label}**", 8.5)
    T(s, 56, y + 14, 330, 14, hint, 7.5, SUB)
    T(s, 390, y, 82, 14, f"**{f(r.rbc)}**", 9, align="r")
    T(s, 390, y + 14, 82, 14, f"median {f(r['median'])}", 7.5, SUB, align="r")
    lo, hi = min(vals + [r.rbc]), max(vals + [r.rbc])
    hi = hi if hi > lo else lo + 1
    sx = lambda v: x0 + (v - lo) / (hi - lo) * (x1 - x0)
    cy = y + 13
    L(s, x0, cy, x1, cy, GRID, 2.0)
    T(s, x0 - 52, cy - 5, 42, 12, f(lo), 7, SUB, align="r")
    T(s, x1 + 10, cy - 5, 44, 12, f(hi), 7, SUB)
    for v in vals:
        circle(s, sx(v), cy, 4.5, MUTED, "FFFFFF", 1.0)
    L(s, sx(r["median"]), cy - 9, sx(r["median"]), cy + 9, REF, 2.0)
    circle(s, sx(r.rbc), cy, 6, BLUE, INK, 1.25)
T(s, 930, TOP + 4, 306, 540, [
    f"**Low on risk taken.** Market and credit risk capital are both {ORD[int(st('market_cap_ga')['rank_from_low'])]} of nine all-Canada filers.",
    f"**High on private credit for its size.** Private credit and mortgages are {rbc.private_credit:.1f}% of invested assets against {st('private_credit')['median']:.1f}%.",
    f"**Alone on repo funding.** Repos fund {rbc.repos_ga:.1f}% of the General Account; the median is nil. Liquid assets after collateral: {rbc.liquid_unenc:.1f}%.",
    f"**Thin on cushion.** LICAT {rbc.licat_pct:.1f}% and a {rbc.buffer_pct:.1f}% buffer are both below the medians.",
    "{{c:5D6470|Sensitivities are not combined across risks, and no peer publishes limit levels, so the comparison is on exposures and capital, not on limits.}}"],
  10, space=10)

# ================================================================= 19. A3 KRD measure
KB = ["1y", "2y", "5y", "10y", "20y", "30y", "40y+"]
KA = [300, 650, 1900, 3550, 4550, 4150, 0]
KL = [250, 550, 1700, 3300, 4600, 4400, 300]
KN = [a - l for a, l in zip(KA, KL)]
assert sum(KN) == 0
s = new_slide("Key rate duration: bump one point of the curve at a time and revalue both sides; the net by tenor is the exposure the hedge has to cover",
              "Illustrative profile, not RBCI's. Method is the standard key rate duration (Ho, 1992) as used in ALM; ultimate-rate treatment from the discount curves "
              "analysis (ultimates_and_basis.csv).", SA)
top = card(s, 44, TOP, 500, H_BODY, "How it is measured", [("Illustrative", ILL)])
tt = [0, 1, 2, 3, 5, 7, 10, 15, 20, 25, 30, 35, 40]
base = [2.5 + 1.6 * (1 - math.exp(-t / 9)) for t in tt]
bump = [v + 0.45 * max(0, 1 - abs(t - 10) / 5) for t, v in zip(tt, base)]
ch = xy_chart(s, 52, top, 484, 300, [("Curve today", tt, base, REF, 2.5, False, 0), ("10y key rate bumped", tt, bump, C2, 2.25, True, 0)],
              0, 40, 2, 5, xfmt='0"y"', yfmt='0.0"%"', xunit=10, yunit=1)
T(s, 56, top + 308, 476, 140, ["Revalue assets and liabilities after the bump; the change in value is the **10-year key rate PV01**. Repeat for each key "
                               "tenor; the bumps add up to a parallel move.",
                               "{{c:5D6470|Liabilities are revalued on the IFRS 17 curve, illiquidity premium included. RBC holds the ultimate risk-free rate constant in "
                               "its rate sensitivity (2025 AR, Note 15), so beyond the last liquid point the liability barely moves with market rates.}}"], 9.5, space=8)
top = card(s, 556, TOP, 680, H_BODY, "Key rate profile, assets vs liabilities, $ thousands per bp", [("Illustrative book", ILL)])
bar_chart(s, 564, top, 664, 330, KB, [("Assets", KA, BLUE), ("Liabilities", KL, C2)], horizontal=False, fmt='#,##0', mn=0, mx=5000, unit=1000,
          legend="t", gap=60, overlap=-5, labels=False, cat_size=10)
net_row = ["**Net**"] + [f"{{{{c:{GOOD if v > 0 else BAD if v < 0 else SUB}|{v:+,}}}}}" if v else "0" for v in KN]
table(s, 568, top + 340, 656, [1.1] + [1] * 7, [["", *KB], net_row], size=10, row_h=24, aligns=["l"] + ["c"] * 7)
T(s, 568, top + 400, 656, 40, f"Net = assets less liabilities (gain if that rate falls 1 bp). Total PV01 matches ({sum(KA) / 1000:.2f} vs "
  f"{sum(KL) / 1000:.2f} $MM per bp): flat to a parallel move, long the belly, short the long end.", 9, SUB)

# ================================================================= 20. A4 KRD earnings risk
def scen(shifts):
    return sum(n * s_ for n, s_ in zip(KN, shifts)) / 1000


SC = [("Parallel, rates −50 bp", [50] * 7), ("Parallel, rates +50 bp", [-50] * 7),
      ("Long end −50 bp (20y and beyond)", [0, 0, 0, 0, 50, 50, 50]), ("Flattener: ≤10y +50, ≥20y −50", [-50, -50, -50, -50, 50, 50, 50]),
      ("Steepener: ≤10y −50, ≥20y +50", [50, 50, 50, 50, -50, -50, -50]), ("Beyond 30y only −25 bp", [0, 0, 0, 0, 0, 0, 25])]
vals = [scen(sh) * (1 - TAX) for _, sh in SC]
s = new_slide("Earnings risk comes from the key rate gaps, not the total duration: a twist at the long end can breach a limit that a parallel move never touches",
              f"Illustrative profile and scenarios; after tax at {TAX * 100:.1f}%. The ${EAR_LIMIT:.0f}MM after-tax earnings risk limit is Abid's framing (Oct 2026).", SA)
top = card(s, 44, TOP, 800, H_BODY, "After-tax P&L by rate scenario, $MM, on the illustrative book of A3", [("Illustrative", ILL)])
cats = [n for n, _ in SC] + ["Earnings risk limit"]
allv = vals + [-EAR_LIMIT]
pc = {i: (BAD if v < -EAR_LIMIT else MUTED if v < 0 else "7FA8D6") for i, v in enumerate(allv)}
pc[len(allv) - 1] = F_RED
bar_chart(s, 52, top, 784, 420, cats, [("After-tax P&L", allv, MUTED)], horizontal=True, fmt='"+"0;"−"0;0',
          label_fmt='"+$"0.0"MM";"−$"0.0"MM";"$0.0MM"', mn=-70, mx=60, unit=10, gap=40, point_colors={0: pc}, cat_size=9.5)
T(s, 56, top + 430, 776, 30, f"Red = beyond the ${EAR_LIMIT:.0f}MM after-tax limit. Parallel moves show $0.0MM because the book is built flat to them.", 9, SUB)
T(s, 860, TOP + 4, 376, 540, [
    "**Earnings risk** = Σ (net PV01 at each tenor × that tenor's move). Assets at FVTPL and liabilities on the current curve both run through P&L, so the net is the P&L.",
    f"**A parallel hedge is not enough.** The book on A3 is flat to a parallel move, yet a flattener costs {m(abs(vals[3]))} after tax, beyond the ${EAR_LIMIT:.0f}MM limit.",
    "**The primary unhedged risk is the long end.** Liability cash flows run past 30 years, where bonds are scarce and the curve is extrapolated. "
    "Falling long rates, or a change to the ultimate rate, raise liabilities with nothing on the asset side to offset.",
    "**Hedges**: long provincials, receive-fixed swaps at 30y, and KRD limits by bucket rather than one duration limit."], 10, space=10)

# ================================================================= 21. A5 competitor curves
TEN = [1, 5, 10, 20, 30]
hr = lambda i: [HL.loc[i, f"dr_{t}y"] for t in TEN]
bmo_rf = [HL.loc["BMO", f"dr_{t}y"] - HL.loc["BMO", f"lp_{t}y"] for t in TEN]
s = new_slide("Competitor discount curves: RBC Life's 30-year premium over risk-free is the highest in the peer set, even on the least favourable reference curve",
              "Source: discount curve analysis on the ALM repo basis (headline_fy2025.csv, ultimates_and_basis.csv): OSFI LF2 most illiquid bucket; AMF filers and "
              "Assumption from annual reports. RBC and BMO Oct 31, 2025; others Dec 31, 2025.", SA)
top = card(s, 44, TOP, 560, H_BODY, "Actual curves vs the risk-free reference, Canadian non-par, %", [("Public, fiscal 2025", PUB)])
xy_chart(s, 52, top, 544, 370, [("RBC Life, spot (est)", TEN, hr("RBC"), BLUE, 3, False, 6), ("Peer median, 16", TEN, hr("MEDIAN"), REF, 2, False, 0),
                               ("MFC (highest premium)", TEN, hr("MFC"), "A3A9B3", 1.5, False, 0), ("Risk-free: BMO Life", TEN, bmo_rf, C3, 2, False, 0)],
         0, 30, 2, 7, xfmt='0"y"', yfmt='0.0"%"', xunit=5, yunit=1)
T(s, 56, top + 378, 536, 50, "RBC Life files 1-year forwards and no risk-free curve: spot is compounded from the forwards (est). Its ultimate rate is 4.10% "
  "against 5.15% at most peers.", 9, SUB)
top = card(s, 620, TOP, 616, H_BODY, "30-year illiquidity premium over risk-free, %", [("Public, fiscal 2025", PUB)])
short = {"top-down": "TD", "bottom-up": "BU", "hybrid": "hybrid", "top-down where asset-backed; bottom-up otherwise": "TD/BU",
         "bottom-up (Fiera IFRS 17 curve)": "BU"}
lp = sorted([(HL.loc[i, "insurer"], HL.loc[i, "lp_30y"], short.get(HL.loc[i, "approach"], "")) for i in HL.index if i != "MEDIAN"], key=lambda t: -t[1])
lp.insert([n for n, *_ in lp].index("Wawanesa Life"), ("Peer median", HL.loc["MEDIAN", "lp_30y"], ""))
cats = [f"{n} ({a})" if a else n for n, _, a in lp]
pcs = {i: (BLUE if n == "RBC Life" else REF if n == "Peer median" else MUTED) for i, (n, _, _) in enumerate(lp)}
bar_chart(s, 628, top, 600, 380, cats, [("30y premium", [v for _, v, _ in lp], MUTED)], horizontal=True, fmt='0.00"%"', mn=0, mx=3, unit=0.5,
          gap=35, point_colors={0: pcs}, size=8)
T(s, 632, top + 388, 592, 50, "RBC Life measured over BMO Life's risk-free curve at Oct 31, 2025; 2.00% to 2.49% across the TD Life, CIBC Life and BMO Life "
  "reference curves. TD = top-down, BU = bottom-up (own disclosures; blank = not stated).", 9, SUB)

# ================================================================= 22. A6 12-13 bp a year
t30 = TR[TR.tenor == 30].set_index("pair")
now = t30.loc["mid2026"]
hx = [2024.83, 2025.83, 2026.58]
hrbc = [t30.loc["fy2024", "rbc_premium"], t30.loc["fy2025", "rbc_premium"], now.rbc_premium]
px_ = [2026.58] + [2027.83 + k for k in range(9)]
proj = [now.rbc_premium + 0.125 * (x - 2026.58) for x in px_]
lo_ = [now.rbc_premium + 0.12 * (x - 2026.58) for x in px_]
hi_ = [now.rbc_premium + 0.13 * (x - 2026.58) for x in px_]
med_h = [t30.loc["fy2024", "peer_median"], t30.loc["fy2025", "peer_median"], now.peer_median]
max_h = [t30.loc["fy2024", "peer_max"], t30.loc["fy2025", "peer_max"], now.peer_max]
NETPP = 1.00
need = 0.125 / NETPP * 100
gov = [GOV_SHARE]
while gov[-1] > 0:
    gov.append(max(gov[-1] - need, 0))
yrs_out = len(gov) - 1
gain = 10_000 * 10 * 0.00125
s = new_slide(f"Relying on 12-13 bp of discount-curve lift a year takes RBC Life's 30-year premium from {now.rbc_premium:.2f}% to about {proj[-1]:.1f}% by 2035, above every peer today",
              "History: discount curve analysis (trend.csv), OSFI LF2, est. Government share: OSFI LF2 via the CSM and surplus durations analysis. "
              "Projection and switch arithmetic illustrative.", SA)
top = card(s, 44, TOP, 640, H_BODY, "RBC Life 30-year premium over risk-free, %", [("History public (est)", PUB), ("Projection", ILL)])
ch = xy_chart(s, 52, top, 624, 380, [("+12.5 bp a year", px_, proj, BLUE, 2.25, True, 0),
                                    ("12 bp a year", px_, lo_, "9DC8F7", 1, False, 0), ("13 bp a year", px_, hi_, "9DC8F7", 1, False, 0),
                                    ("Peer maximum", hx + [2035.83], max_h + [max_h[-1]], "A3A9B3", 1.75, False, 0),
                                    ("Peer median", hx + [2035.83], med_h + [med_h[-1]], REF, 1.75, False, 0),
                                    ("RBC Life, history (est)", hx, hrbc, BLUE, 3, False, 7)],
              2024, 2036, 1.0, 3.5, xfmt="0", yfmt='0.0"%"', xunit=2, yunit=0.5)
pl = ch.plots[0]
point_label(pl.series[5], 2, f"now {hrbc[2]:.2f}%", 8.5, BLUE, pos=XL_LABEL_POSITION.BELOW)
point_label(pl.series[5], 1, f"{hrbc[1]:.2f}%", 8.5, BLUE, pos=XL_LABEL_POSITION.ABOVE)
point_label(pl.series[0], len(px_) - 1, f"{proj[-1]:.2f}%", 9, BLUE, pos=XL_LABEL_POSITION.ABOVE)
point_label(pl.series[3], 3, f"peer max {max_h[-1]:.2f}%", 8.5, "7C838E", pos=XL_LABEL_POSITION.ABOVE)
point_label(pl.series[4], 3, f"median {med_h[-1]:.2f}%", 8.5, REF, pos=XL_LABEL_POSITION.ABOVE)
T(s, 56, top + 388, 616, 50, "History: Oct 31 of 2024 and 2025, then Jul 31, 2026 (latest filing), on BMO Life's risk-free curve; peers at Dec 31 and Jun 30, "
  f"held flat after. Each 12.5 bp is worth roughly in-scope liabilities × duration × 0.125%: $10BN × 10 years ≈ {m(gain, 0)} pre-tax (illustrative).", 8.5, SUB)
top = card(s, 700, TOP, 536, H_BODY, "What funds it: government bonds left, % of investments", [("Illustrative", ILL)])
bar_chart(s, 708, top, 520, 200, [f"Fiscal {2025 + i}" + (" (Oct 31)" if i == 0 else "") for i in range(len(gov))], [("Government bonds", gov, MUTED)],
          horizontal=True, fmt='0"%"', mn=0, mx=60, unit=10, gap=35, point_colors={0: {0: BLUE}})
gf, _ = tape(s, 700, top + 210, 536, [
    ("", "Curve lift needed each year", "12.5 bp"),
    ("÷", "Net spread of a government → IG private switch (after the default reserve)", pct(NETPP)),
    ("=", "Share of the portfolio to switch, every year", f"{need:.1f}%", "res"),
    ("→", f"Government bonds today {GOV_SHARE:.0f}% (public): years until they run out", f"about {yrs_out}", "big")],
    "The switch arithmetic", h=H_BODY - (top + 210 - TOP), row_h=30)
T(s, 712, top + 400, 512, 40, "After that, each further step needs riskier assets (mortgages, below-IG credit) or a change in method.", 9, SUB)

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
s = new_slide("Inputs to replace before January 6: every illustrative number, by slide, and the internal figure that should stand in its place",
              f"Public figures (tagged Public) come from the {SRC_ALM} and the project's analyses built on it, and need no replacement. "
              "Illustrative inputs are round numbers chosen to show the mechanics, not RBCI positions or limits.", SA)
top = card(s, 44, TOP, 1192, H_BODY, "Illustrative inputs", [("Illustrative", ILL)])
table(s, 56, top + 2, 1168, [0.5, 1.6, 4.2, 3.6], [["Slide", "Topic", "Illustrative input", "Replace with (internal source)"]] + [list(r_) for r_ in REP],
      size=9, row_h=28, aligns=["l"] * 4, head_size=8.5)

# ---------------------------------------------------------------- page numbers and save
for i, pg in enumerate(PAGES, start=1):
    r_ = pg.text_frame.paragraphs[0].add_run()
    r_.text = f"{i} / {len(PAGES)}"
    r_.font.size, r_.font.name = Pt(7.5), "Arial"
    r_.font.color.rgb = rgb(SUB)
prs.save(OUT)
print("wrote", OUT.name, "slides:", len(prs.slides))
