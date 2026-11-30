# How PnL is generated in RBC Insurance Investments (walkthrough deck)

Deck for Abid's meeting with Neil M, Maria and Yaniv on January 6, 2027, following the outline in his
email "Meeting with Neil" (Nov 30, 2026): 1 Credit leverage, 2 Relative value transactions, 3 CSM,
4 Surplus, and an appendix (market risk limit construct with a peer comparison, key rate duration,
competitor discount curves, and the 12-13 bp a year discount-curve lift). 23 slides, primarily visual.

Outputs: `rbci-pnl-walkthrough.pdf` and `rbci-pnl-walkthrough.pptx` (also in the project files folder
`pnl-walkthrough-deck/`).

## Two kinds of numbers
Every slide tags its numbers.
- **Public**: RBC Life and peer figures from the MooseDragon/cdn-life-insurer-alm study (OSFI LF1 / LF2 /
  LF3 / LCQ returns, 2025 annual reports) and the project's analyses built on it. Copied into `inputs/`:
  `licat_required_capital_2025q4.csv` (ALM repo research), investment risk benchmark (`peer_stats.csv`,
  `landscape.csv`), discount curves (`headline_fy2025.csv`, `trend.csv`, `ultimates_and_basis.csv`), CSM
  and surplus durations v2 (`results.csv`, `fvoci.csv`, `csm_runoff_rbc.csv`).
- **Illustrative**: round spreads, yields, durations, positions and limit levels chosen to show the
  mechanics. They are not RBCI positions, limits or results. Slide 23 lists each one with the internal
  figure that should replace it. The $35MM after-tax earnings risk limit is Abid's framing; the 1-in-40,
  LICAT-point and trigger levels on A1 are proposals from the Oct 2026 CIO risk appetite draft.

## Build
    uv run --with pandas --with python-pptx python build_deck.py

Charts and diagrams are inline SVG in HTML pages (1280 x 720), printed with the preinstalled Playwright
Chromium; the pptx carries native title and source text with each slide body as a 2x image (the
project's house style; see `charts.py`, copied from `analysis/summary_deck_alm`, and `diagrams.py`).
The build asserts that RBC Life's capital resources / buffer tie to the filed LICAT ratio and that the
CSM release schedule totals $1,802MM, and prints `OVERFLOW []` when every slide fits.

## Method notes
- LICAT effects use RBC Life's public resources ($5,505MM) and buffer ($4,171MM) at Oct 31, 2025 and the
  OSFI LICAT 2025 guideline factors.
- Relative value slide: the top-down day-1 value is the present value of 10 years of net spread at 4.5%;
  how much of a switch reaches the curve depends on RBC's reference-portfolio rules (not public).
- CSM KRDs: the disclosed release schedule with the after-10-year bucket spread over years 11-20,
  discounted at 3.5%; the asset ladder (1-8 years) is illustrative and sized near the public 4.1-year
  estimate.
- Key rate scenarios use an illustrative seven-bucket book that is flat to a parallel move.
