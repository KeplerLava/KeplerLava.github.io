"""Amcor (NYSE: AMCR) Berry Global merger look-back, accretion and deleveraging, with a DCF and trading comparables. v3.
Balance sheet date 30 Sep 2026 (the quarter ended 30 Sep 2026 is the first half of the six-month transition period).
Builds Amcor_Berry_Merger.xlsx with live formulas.
Run: python3 build_amc.py <out.xlsx> [json-overrides or -] [pasted.json]
"""
import sys, json, re, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, Reference

OV = json.loads(sys.argv[2]) if len(sys.argv) > 2 and sys.argv[2] not in ("", "-") else {}
PASTE = json.load(open(sys.argv[3])) if len(sys.argv) > 3 else None
NAVY = "173A5E"; GOLD = "9A6B1F"
H = Font(bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor=NAVY)
INP = Font(color="0000CC"); INF = PatternFill("solid", fgColor="FFF8E1")
PST = Font(color="5A4A2A"); PSF = PatternFill("solid", fgColor="E9ECEF")
B = Font(bold=True); T = Font(bold=True, size=14, color=NAVY); I = Font(italic=True, color="5A6773"); SEC = Font(bold=True, color=GOLD)
PCT = "0.00%"; PCT1 = "0.0%"; NUM = "#,##0;(#,##0);–"; DOL = '"US$"0.00'; X = '0.0"x"'; X2 = '0.00"x"'; DT = "dd-mmm-yyyy"

wb = Workbook()
def defname(n, ws, col, row): wb.defined_names[n] = DefinedName(n, attr_text=f"'{ws.title}'!${col}${row}")
def header(ws, row, vals, start=1):
    for i, v in enumerate(vals):
        c = ws.cell(row, start + i, v); c.font = H; c.fill = HF; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
def mark(c): c.font = INP; c.fill = INF
cv = wb.active; cv.title = "Cover"
ip = wb.create_sheet("Inputs")
for cc, w in zip("ABCD", (62, 14, 8, 130)): ip.column_dimensions[cc].width = w
header(ip, 1, ["Input", "Value", "Unit", "Source or rationale   (V = verified in the named document; [S] = read only in summary form; A = analyst assumption, with rationale; S = model switch; F = formula)"])
r = 2
def sec(t):
    global r
    r += 1; ip.cell(r, 1, t).font = SEC; r += 1
def inp(key, label, val, unit, src, fmt=None, formula=False):
    global r
    if key in OV: val = OV[key]
    ip.cell(r, 1, label); c = ip.cell(r, 2, val)
    if not formula: mark(c)
    if fmt: c.number_format = fmt
    ip.cell(r, 3, unit); ip.cell(r, 4, src).alignment = Alignment(wrap_text=True, vertical="top")
    defname(key, ip, "B", r); r += 1

FY = "FY26 results release (12 Aug 2026)"; Q3 = "Q3 FY26 release (Ex.99.1, 6 May 2026)"; Q2 = "Q2 FY26 release (Ex.99.1)"; DL = "Berry merger release (8-K, 19 Nov 2024)"
LS = "LSEG Workspace, 27 Nov 2026 close"; SQ = "Sep-26 quarter release (4 Nov 2026)"; CALL = "Sep-26 quarter call coverage (Nasdaq / MarketBeat, Zacks)"; FYC = "FY26 call coverage (Nasdaq / MarketBeat)"
sec("Dates and market (all per-share figures after the 1-for-5 reverse split of 14 Jan 2026)")
inp("BS_Date", "Balance sheet date (latest reported quarter)", dt.date(2026, 9, 30), "date", f"V: {SQ}.", DT)
inp("Val_Date", "Valuation date", dt.date(2026, 11, 27), "date", "S: Friday 27 Nov 2026, the date of the LSEG prices. Must fall after the balance sheet date and before the next ex-dividend date (checked).", DT)
inp("TP_End", "End of the six-month transition period", dt.date(2026, 12, 31), "date", f"V: {FY}: Amcor moves to a December year end; transition period 1 Jul - 31 Dec 2026.", DT)
inp("Horizon", "Years from the balance sheet date to the end of CY2031 (explicit forecast end)", "=ROUND((DATE(2031,12,31)-BS_Date)/365.25*4,0)/4", "years", "F: rounded to the quarter (5.25); every discount period is derived from it.", "0.00", formula=True)
inp("Price", "Share price", 45.56, "US$", f"V: {LS}, last trade.", DOL)
inp("Shares", "Diluted shares (Sep-26 quarter weighted average)", 464.6, "m", f"V: {SQ}: diluted 464.6m (basic 461.9m).", "0.0")
inp("Shares_Out", "Shares outstanding", 462.35, "m", f"V: {LS}. Used for dividends paid and the market capitalisation.", "0.00")
inp("AMCR_MktCap", "Market capitalisation: price x shares outstanding", "=Price*Shares_Out", "US$m", "F: ties to the price (LSEG shows 21,060; checked within 1%).", NUM, formula=True)
inp("LSEG_MktCap", "Market capitalisation (LSEG, reference)", 21060, "US$m", f"V: {LS}.", NUM)
inp("Consensus_TP", "Consensus 12-month target price", 49.74, "US$", f"V: {LS}.", DOL)
inp("Rating_Band", "Rating band: BUY above +band, SELL below -band (target vs price)", 0.15, "%", "S: the same +/-15% band as the other models on the site.", PCT1)
sec("The deal as announced")
inp("Syn_Target", "Synergy target by end of year 3 (all types)", 650, "US$m", f"V: {DL}: '$650 million benefit from identified cost, growth and financial synergies by end of third year'.", NUM)
inp("Syn_Fin", "Of which financial synergies (interest)", 60, "US$m", f"[S]: {DL} investor slides as summarised: cost 530 / growth 60 / financial 60. Financial synergies sit in the interest rate, so only cost and growth synergies are added to EBIT.", NUM)
inp("Syn_EBIT_Target", "EBIT synergy target (cost + growth)", "=Syn_Target-Syn_Fin", "US$m", "F: 590 of the 650.", NUM, formula=True)
inp("Syn_Y1", "Phasing: share delivered in year 1", 0.40, "%", f"[S]: {DL} investor slides as summarised (40% / 80% / 100% by years 1-3).", PCT1)
inp("Lev_Promise", "Promised leverage within the first full year", 3.0, "x", f"V: {DL}: 'net leverage of 3.3x at close with path to de-lever below 3.0x within first full year'.", "0.0")
inp("Acc_Promise", "Promised adjusted cash EPS accretion (by year 3)", 0.35, "%", f"V: {DL}: 'Over 35% Adjusted Cash EPS Accretion'.", PCT1)
inp("Close_Date", "Merger completion date", dt.date(2025, 4, 30), "date", "V: closed 30 Apr 2025 (SOURCES, deal section).", DT)
inp("FCF_Guide0", "FY26 free cash flow guidance at Q2 (midpoint)", 1850, "US$m", f"V: {Q2}: $1.8-1.9bn.", NUM)
inp("FCF_Guide1", "FY26 free cash flow guidance at Q3 (midpoint)", 1550, "US$m", f"V: {Q3}: 'Free Cash Flow of $1.5 billion to $1.6 billion', cut for 'higher inventory levels' given the Middle East conflict.", NUM)
inp("EPS_Guide0", "FY26 adjusted EPS guidance at Q2 (midpoint)", 4.075, "US$", f"V: {Q2}: '$4.00 to $4.15'.", DOL)
inp("TP_EPS0", "Transition-period adjusted EPS guidance at FY26 (midpoint, before the cut)", 1.85, "US$", f"V: {FY}: '$1.80 to $1.90'.", DOL)
sec("Actuals to 30 Jun 2026 (US$m)")
inp("EPS_9M25", "Adjusted EPS, 9M FY25 (Jul 2024 - Mar 2025, before Berry)", 2.51, "US$", f"V: {Q3}, comparative.", DOL)
inp("Q4_Share", "Legacy Amcor: Q4 share of annual adjusted EPS", 0.285, "%", "A: legacy Amcor's June quarter is its seasonally strongest, carrying roughly 28-29% of annual adjusted EPS; used only to annualise the pre-Berry nine months. The tornado tests 27% and 30%.", PCT1)
inp("G_Standalone", "Standalone Amcor EPS growth (counterfactual)", 0.04, "%", "A: legacy Amcor's medium-term EPS growth algorithm was mid single digit; 4% a year. LookBack shows 3% and 5%; the tornado also tests 0%.", PCT1)
inp("G_SA_Lo", "Standalone growth, low end of the LookBack range", 0.03, "%", "S: range shown on LookBack.", PCT1)
inp("G_SA_Hi", "Standalone growth, high end of the LookBack range", 0.05, "%", "S: as above.", PCT1)
inp("Yrs_Y3", "Years from FY25 (Jun 2025) to the end of CY2028", "=(DATE(2028,12,31)-DATE(2025,6,30))/365.25", "years", "F: 3.5 years.", "0.00", formula=True)
inp("Sales_FY26", "FY26 net sales", 23506, "US$m", f"V: {FY}.", NUM)
inp("Sales_9M26", "9M FY26 net sales", 17108, "US$m", f"V: {Q3}.", NUM)
inp("EBITDA_FY26", "FY26 adjusted EBITDA", 3673, "US$m", f"V: {FY}.", NUM)
inp("EBIT_FY26", "FY26 adjusted EBIT", 2813, "US$m", f"V: {FY}.", NUM)
inp("Int_FY26", "FY26 adjusted net interest", 581, "US$m", f"V: {FY}.", NUM)
inp("Tax_FY26", "FY26 adjusted effective tax rate", 0.165, "%", f"V: {FY}.", PCT1)
inp("EPS_FY26", "FY26 adjusted diluted EPS", 4.02, "US$", f"V: {FY}.", DOL)
inp("Shares_FY26", "FY26 weighted average diluted shares", 463.8, "m", f"V: {FY}.", "0.0")
inp("EPS_FY25", "FY25 adjusted diluted EPS (two months of Berry)", 3.56, "US$", f"V: {FY}.", DOL)
inp("FCF_FY26", "FY26 free cash flow (reported, after ~290 of integration costs)", 1303, "US$m", f"V: {FY}; [S] {FYC}: 'US$200 million below Amcor's outlook range', i.e. below the bottom of the revised US$1.5-1.6bn (a reported basis).", NUM)
inp("Capex_FY26", "FY26 capex", 922, "US$m", f"[S]: {FY}, cash flow statement read in summary form.", NUM)
inp("Syn_FY26", "FY26 synergies realised", 285, "US$m", f"V: {FY} coverage (PlasticsToday, Nasdaq): '$285 million'.", NUM)
inp("Syn_FY26_EBIT", "Of which in adjusted EBIT", 240, "US$m", "V: as above, about US$240m benefit to FY26 adjusted EBIT.", NUM)
inp("Syn_Q4", "Q4 FY26 synergies realised", 115, "US$m", "V: as above.", NUM)
inp("ND_FY26", "Net debt, 30 Jun 2026", 12897, "US$m", f"V: {FY}.", NUM)
inp("Lev_FY26", "Reported leverage, 30 Jun 2026", 3.5, "x", f"V: {FY}: net debt / (LTM adjusted EBITDA + share-based compensation).", "0.0")
inp("Q3_Sales", "Q3 FY26 net sales (Jan-Mar 2026)", 5914, "US$m", f"V: {Q3}.", NUM)
inp("Q3_EBITDA", "Q3 FY26 adjusted EBITDA", 892, "US$m", f"V: {Q3}.", NUM)
inp("Q3_EBIT", "Q3 FY26 adjusted EBIT", 687, "US$m", f"V: {Q3}.", NUM)
inp("Q3_EPS", "Q3 FY26 adjusted EPS", 0.96, "US$", f"V: {Q3}.", DOL)
inp("Q4_Sales", "Q4 FY26 net sales (Apr-Jun 2026)", 6398, "US$m", f"V: {FY}.", NUM)
inp("Q4_EBITDA", "Q4 FY26 adjusted EBITDA", 1045, "US$m", f"V: {FY}.", NUM)
inp("Q4_EBIT", "Q4 FY26 adjusted EBIT", 836, "US$m", f"V: {FY}.", NUM)
inp("Q4_EPS", "Q4 FY26 adjusted EPS", 1.23, "US$", f"V: {FY}.", DOL)
inp("H1_Sales", "H1 FY26 net sales (Jul-Dec 2025)", 11194, "US$m", f"V: {Q2}.", NUM)
inp("H1_EBITDA", "H1 FY26 adjusted EBITDA", 1736, "US$m", f"V: {Q2}.", NUM)
inp("DPS_Prev", "Quarterly dividend paid in the Sep-26 quarter (declared with FY26)", 0.65, "US$", f"V: {FY}: 65.0 cents.", DOL)
sec("Sep-26 quarter actuals (Jul-Sep 2026, the first half of the transition period)")
inp("SQ_Sales", "Net sales", 6129, "US$m", f"V: {SQ}: '$6,129m vs $5,745m'.", NUM)
inp("SQ_Sales_PY", "Net sales, Sep-25 quarter (comparative)", 5745, "US$m", f"V: {SQ}.", NUM)
inp("SQ_EBITDA", "Adjusted EBITDA", 883, "US$m", f"V: {SQ}.", NUM)
inp("SQ_EBITDA_PY", "Adjusted EBITDA, Sep-25 quarter (comparative)", 909, "US$m", f"V: {SQ}: '$883m vs $909m'.", NUM)
inp("SQ_EBIT", "Adjusted EBIT", 689, "US$m", f"V: {SQ}.", NUM)
inp("SQ_Int", "Net interest", 153, "US$m", f"V: {SQ}: net interest 153 (adjusted not separately stated).", NUM)
inp("SQ_Tax", "Adjusted income tax", 96, "US$m", f"V: {SQ}: 'effective tax rate of 18%'.", NUM)
inp("SQ_NI", "Adjusted net income", 440, "US$m", f"V: {SQ}.", NUM)
inp("SQ_EPS", "Adjusted diluted EPS", 0.95, "US$", f"V: {SQ}.", DOL)
inp("SQ_Capex", "Capex", 301, "US$m", f"V: {SQ}, cash flow statement.", NUM)
inp("SQ_FCF", "Free cash flow (reported)", -820, "US$m", f"V: {SQ}: 'Free cash outflow of $820 million'.", NUM)
inp("SQ_Integ", "Integration and restructuring cash costs", 31, "US$m", f"V: {SQ}: about US$31m.", NUM)
inp("SQ_Syn", "Synergy benefit in adjusted EBIT in the quarter", 50, "US$m", f"V: {SQ}: 'approximately $50 million' (a year-on-year increment).", NUM)
inp("ND_Sep", "Net debt, 30 Sep 2026", 14011, "US$m", f"V: {SQ}.", NUM)
inp("Lev_Sep", "Reported leverage, 30 Sep 2026", 3.76, "x", f"[S]: {CALL}: 3.76x.", "0.00")
inp("ND_Tol", "Tolerance for the Sep net-debt reconciliation (FX, leases, other)", 50, "US$m", "S: test tolerance.", NUM)
sec("Transition-period guidance (Jul-Dec 2026) and the Dec-26 quarter")
inp("TP_EPS", "Transition-period adjusted EPS guidance (midpoint, after the cut)", 1.75, "US$", f"V: {SQ}: 'lowering its outlook for Adjusted EPS to $1.70 to $1.80 from $1.80 to $1.90', on the timing of energy and distribution cost pass-through.", DOL)
inp("TP_Lev_Guide", "Guided leverage at 31 Dec 2026", 3.6, "x", f"V: {SQ}: 'approximately 3.6x'.", "0.00")
inp("Lev_Tol", "Tolerance for the Dec-26 leverage check", 0.1, "x", "S: 'approximately' read as +/-0.1x.", "0.00")
inp("FCF_Dec_Guide", "Dec-26 quarter free cash flow", 800, "US$m", f"[S]: {CALL}: about US$800m positive in the Dec quarter, 'roughly neutral' for the transition period. The model calibrates the Dec-quarter working-capital line to it.", NUM)
inp("Syn_TP", "Transition-period synergies (year on year)", 130, "US$m", f"[S]: {CALL}: US$130m reiterated; CEO 'on track' for the three-year US$650m.", NUM)
inp("TP_Tax", "Adjusted tax rate, Dec-26 quarter", 0.18, "%", f"V/A: {SQ}: 18% in the Sep quarter, 'in line with the same period last year'; held for the Dec quarter. Separate from the CY2027+ rate. Because Dec-quarter EBIT is backed out of the fixed EPS guide, a higher rate here means more pre-tax EBIT in the CY2027 base, so value rises with it (disclosed on the tornado).", PCT1)
inp("DQ_Int", "Net interest, Dec-26 quarter", "=SQ_Int", "US$m", "A: equal to the Sep quarter (average net debt is similar: 14,011 at Sep, falling with the Dec-quarter cash flow).", NUM, formula=True)
inp("G_DecQ", "Dec-26 quarter sales growth vs the Dec-25 quarter", "=SQ_Sales/SQ_Sales_PY-1", "%", "F: the Sep-quarter year-on-year growth (+7%, mostly raw-material pass-through), carried into the Dec quarter.", PCT1, formula=True)
inp("Sales_Dec25", "Dec-25 quarter net sales", "=H1_Sales-SQ_Sales_PY", "US$m", "F: H1 FY26 less the Sep-25 quarter.", NUM, formula=True)
inp("Integ_Dec", "Integration and restructuring cash, Dec-26 quarter", 60, "US$m", "A: Sep quarter 31 (V); FY26 ~290 (V); Dec quarter higher on year-end programme spend.", NUM)
inp("DPS_Q", "Quarterly dividend per share (current)", 0.66, "US$", f"V: {SQ}: 66.0 cents declared; record 25 Nov 2026, paid 16 Dec 2026.", DOL)
inp("Div_Ex", "Ex-dividend date of the 66c dividend", dt.date(2026, 11, 25), "date", f"V/A: {SQ}: record date 25 Nov 2026; under US T+1 settlement the ex-date is the record date.", DT)
inp("Next_Ex", "Next ex-dividend date (approximate)", dt.date(2027, 2, 24), "date", "A: Amcor's March-paid dividend usually goes ex in late February. Used only to bound the valuation-date window.", DT)
inp("Div_Paid", "Dividend with an ex-date between the balance sheet date and the valuation date", "=IF(AND(Div_Ex>BS_Date,Div_Ex<=Val_Date),DPS_Q,0)", "US$", "F: the buyer at the valuation date does not receive the 66c, but it is still inside 30 Sep equity (paid 16 Dec), so it is deducted.", DOL, formula=True)
sec("Forecast drivers from CY2027")
inp("G_Sales", "Sales growth a year from CY2027", 0.025, "%", f"A: volumes 'flat to modestly positive' ([S], {FYC}) to ~1% (Sep quarter, V), plus raw-material pass-through and price.", PCT1)
inp("G_EBIT", "Organic adjusted EBIT growth a year (before synergies)", 0.03, "%", "A: in line with sales plus modest mix and cost productivity.", PCT1)
inp("Energy_Recov", "Recovery of Dec-26 quarter energy and distribution cost inflation in CY2027", 50, "US$m", f"[S]/A: {CALL}: gross inflation above US$100m in the Dec quarter, about half offset; {SQ} (V): 'we do not expect these higher costs to impact 2027 results'. The ~50 net hit sits in the trailing base, so it is added back once.", NUM)
inp("EBIT_Share", "Share of synergies that reach adjusted EBIT (deal basis, used throughout)", "=Syn_EBIT_Target/Syn_Target", "%", "F: 590 / 650 = 90.8%, the basis of the target, used for the run-rate and the plan alike. FY26 realised 240 / 285 = 84% (V), a timing mix while financial synergies came first; the tornado on Syn_RR covers the difference.", PCT1, formula=True)
inp("Syn_RR", "EBIT synergies already in the trailing 12 months to Dec 2026 (level)", "=Syn_Q4*4*EBIT_Share", "US$m", "A: the FY26 exit run-rate (Q4 115 x 4 = 460) at the EBIT share. Quarterly synergy figures are year-on-year increments, so the cumulative level in the trailing base is not disclosed; the tornado tests +/-60.", NUM, formula=True)
inp("Syn_Plan27", "EBIT synergy level planned for CY2027", 500, "US$m", f"A: 80% of the 650 target by year 2 ([S], {DL}) is 520 in total, 472 at the EBIT share; delivery is running ahead of plan (FY26 285 vs 260) and management expects the 'majority of 3-year target by end-2027' ([S], {CALL}), so 500.", NUM)
inp("Syn_Plan28", "EBIT synergy level planned for CY2028", 575, "US$m", "A: year 3 ends Apr 2028; CY2028 averages the last ramp months and the full 590.", NUM)
inp("Syn_Delivery", "Share of the synergy increment (above the run-rate already earned) ultimately delivered", 1.0, "%", "S: 100% in the base case; scales only the synergies still to come (planned level less Syn_RR). The tornado tests 70% and 120%.", PCT1)
inp("DA_Pct", "D&A inside adjusted EBIT, % of sales", "=((Q3_EBITDA-Q3_EBIT)+(Q4_EBITDA-Q4_EBIT)+(SQ_EBITDA-SQ_EBIT))/(Q3_Sales+Q4_Sales+SQ_Sales)", "%", "F: the last three quarters (Q3 FY26 3.5%, Q4 FY26 3.3%, Sep-26 3.2%), after the H2 FY26 divestitures; FY26 as a whole was 3.7%. Used for the Dec quarter only: from CY2027 D&A starts from the trailing 12 months and grows with organic EBIT, so faster sales growth does not lift EBITDA (and the exit value) without extra profit.", PCT, formula=True)
inp("Capex_Pct", "Capex, % of sales", "=Capex_FY26/Sales_FY26", "%", "F: FY26.", PCT, formula=True)
inp("NWC_Pct", "Working capital, % of incremental sales", 0.10, "%", "A: packaging peers run trade working capital near 10% of sales.", PCT1)
inp("WC_Release_27", "Working-capital release in CY2027 (Middle East inventory and receivables)", 400, "US$m", f"[S]/A: {CALL}: about US$500m tied up, recovered 'primarily during 2027'; part comes back in the Dec-26 quarter's seasonal release, so 400 in CY2027.", NUM)
inp("Integ_27", "Integration cash costs, CY2027", 120, "US$m", "A: FY26 ~290 (V), Sep quarter 31 (V); tapering as synergies complete.", NUM)
inp("Integ_28", "Integration cash costs, CY2028", 50, "US$m", "A: as above.", NUM)
inp("Restr_Ongoing", "Ongoing restructuring and other cash costs outside adjusted EBIT, a year", 80, "US$m", "A: Amcor reports restructuring outside adjusted EBIT every year; 80 a year, deducted in every forecast period (a quarter's worth in each quarter) and in the terminal year so the DCF does not treat all adjusted earnings as cash. Not separately disclosed in the documents read; the tornado tests 0 and 160.", NUM)
inp("SBC", "Share-based compensation a year (for the leverage definition)", 75, "US$m", "A: Amcor's leverage adds share-based compensation to LTM EBITDA (V, definition); the amount is not in the documents read. The reported 3.76x at Sep implies about 79 (see the warnings block).", NUM)
inp("DPS_G", "Dividend growth a year (raised with the August results)", 0.015, "%", "A: 63.75c to 65.0c to 66.0c, about 1.5-2% a year.", PCT1)
inp("K_Sep", "Interest rate on average net debt, Sep-26 quarter (annualised)", "=SQ_Int*4/((ND_FY26+ND_Sep)/2)", "%", "F: 612 / 13,454.", PCT, formula=True)
inp("Refi_Drift", "Annual drift in the interest rate as debt refinances", 0.001, "%", f"A: {SQ} (V): interest higher 'primarily as a result of higher interest rates'; +10bp a year, capped at the promised yield (Rf + spread).", PCT)
inp("Tax_Fwd", "Adjusted tax rate from CY2027", 0.18, "%", f"A: FY26 16.5% (V); Sep quarter 18% (V); [S] {FYC}: 'Higher interest expense and taxes'.", PCT1)
inp("EPS_LoS", "Management's CY2027 EPS growth line of sight (lower end of 'double digit')", 0.10, "%", f"[S]: {CALL}; {FY}: 'double-digit' adjusted EPS growth in 2027.", PCT1)
inp("Lev_CY27_Guide", "Management's leverage aim for the end of CY2027", 3.0, "x", f"[S]: {CALL}: about 3.0x by end-2027.", "0.0")
sec("Valuation")
inp("Rf", "Risk-free rate (US 10-year Treasury)", 0.041, "%", "A: ~4.1% in late Nov 2026 (US Treasury par yield curve); not in the LSEG pull.", PCT)
inp("ERP", "Equity risk premium", 0.05, "%", "A: US practitioner range 4.5-5.5%.", PCT)
inp("Beta_D", "Debt beta", 0.10, "x", "A: BBB-rated packaging debt.", "0.00")
inp("Blume_W", "Weight on the raw beta (Blume adjustment)", 0.67, "x", "S: the standard Blume / Bloomberg weight; 1 uses raw betas.", "0.00")
for t, b, mc, ev in [("AMCR", 0.54, None, None), ("BALL", 0.92, 17450, 24347), ("CCK", 0.50, 13540, 19286)]:
    inp(f"BR_{t}", f"{t} 5-year raw beta", b, "x", f"V: {LS}.", "0.00")
    inp(f"B_{t}", f"{t} Blume-adjusted beta", f"=Blume_W*BR_{t}+(1-Blume_W)", "x", "F: Blume adjustment, applied to every company alike.", "0.000", formula=True)
    if t != "AMCR":
        inp(f"MC_{t}", f"{t} market cap", mc, "US$m", f"V: {LS}.", NUM); inp(f"EV_{t}", f"{t} EV", ev, "US$m", f"V: {LS}.", NUM)
        inp(f"BA_{t}", f"{t} asset beta", f"=(B_{t}*MC_{t}+Beta_D*(EV_{t}-MC_{t}))/EV_{t}", "x", "F: Harris-Pringle.", "0.000", formula=True)
    else:
        inp("BA_AMCR", "AMCR asset beta", "=(B_AMCR*AMCR_MktCap+Beta_D*ND_Sep)/(AMCR_MktCap+ND_Sep)", "x", "F: Harris-Pringle, on Sep-26 net debt.", "0.000", formula=True)
inp("BetaA", "Average asset beta (Amcor, Ball, Crown)", "=AVERAGE(BA_AMCR,BA_BALL,BA_CCK)", "x", "F.", "0.000", formula=True)
inp("Gearing", "Gearing: net debt / (net debt + market cap)", "=ND_Sep/(ND_Sep+AMCR_MktCap)", "%", "F: Sep-26 net debt.", PCT1, formula=True)
inp("Beta", "Equity beta (re-levered)", "=BetaA+(BetaA-Beta_D)*Gearing/(1-Gearing)", "x", "F.", "0.000", formula=True)
inp("Ke", "Cost of equity", "=Rf+Beta*ERP", "%", "F: CAPM.", PCT, formula=True)
inp("Kd_Spread", "Credit spread over the risk-free rate", 0.014, "%", "A: ~140bp for a BBB issuer.", PCT)
inp("Kd", "Pre-tax cost of debt (promised yield)", "=Rf+Kd_Spread", "%", "F. Harris-Pringle levering with a debt beta; tax shield in the WACC at the promised yield.", PCT, formula=True)
inp("WACC", "WACC", "=(1-Gearing)*Ke+Gearing*Kd*(1-Tax_Fwd)", "%", "F. Betas from Amcor, Ball and Crown only; the wider panel enters the multiples, not the discount rate.", PCT, formula=True)
inp("TV_g", "Perpetual growth after CY2031", 0.02, "%", "A: mature consumer and healthcare packaging, near inflation.", PCT1)
inp("TV_Method", "Terminal value (1 exit multiple at the Ball / Crown average, 2 Gordon growth)", 1, "#", "S: the base anchors the terminal value to how the sector trades (CY2032 EBITDA x peer NTM multiple, valued at 31 Dec 2031 with no mid-year uplift); Gordon growth is the cross-check and a tornado case.")
inp("DPS_12m", "Dividends per share with ex-dates in the next 12 months", "=2*DPS_Q+2*DPS_Q*(1+DPS_G)", "US$", "F: Feb and May at 66c; Aug and Nov after the August increase.", DOL, formula=True)
inp("M_BALL", "Ball NTM EV / EBITDA", 10.06, "x", f"V: {LS}.", "0.00")
inp("M_CCK", "Crown NTM EV / EBITDA", 8.57, "x", f"V: {LS}.", "0.00")
inp("Mult_Adj", "Adjustment to peer multiples (scenarios)", 0.0, "%", "S: 0 in the base; Bear -10%, Bull +10%. Applies to the comps and the exit multiple alike.", PCT1)
inp("PE_BALL", "Ball NTM P/E", 15.17, "x", f"V: {LS}.", "0.00")
inp("PE_CCK", "Crown NTM P/E", 13.81, "x", f"V: {LS}.", "0.00")
sec("Wider packaging peer panel (half of the published value)")
LW = "LSEG Workspace, company Valuation page (Relative Valuation, Next 12 Months EV/EBITDA), read 30 Nov 2026 at about 17:57 Adelaide time, on 27 Nov closes"
for t, nm, nv, tv_ in [("SLGN", "Silgan", 7.17, 8.66), ("ATR", "AptarGroup", 11.32, 12.67), ("SON", "Sonoco", 6.52, 7.27)]:
    inp(f"N_{t}", f"{nm}: NTM EV / EBITDA", nv, "x", f"V: {LW}. Trailing 12 months {tv_:.2f}x. US markets did not trade on Sat 28 or Sun 29 Nov; the 30 Nov US session had not opened, so the figures rest on the same 27 Nov closes as Ball and Crown.", "0.00")
NIN = r
ip.freeze_panes = "B2"

# ======================================================================= Forecast
PER = ["FY26A", "SepQ", "DecQ", "CY27", "CY28", "CY29", "CY30", "CY31"]; C0 = 3; NP = len(PER)
fc = wb.create_sheet("Forecast")
fc.column_dimensions["A"].width = 66; fc.column_dimensions["B"].width = 4
fc["A1"] = "Forecast, US$m. FY26A = year to Jun 2026; SepQ = Sep-26 quarter (actual); DecQ = Dec-26 quarter (guided); then calendar years"; fc["A1"].font = T
DPL = "Discount period from 30 Sep 2026 (mid-period, years)"
NS, SY, EBD, DA, EBT, MG = "Net sales", "EBIT synergies in the period (annual level)", "Adjusted EBITDA", "D&A", "Adjusted EBIT", "EBIT margin"
INT, KR, PBT, TXB, NI, EPS, EG = "Net interest", "Interest rate on average net debt (annualised)", "Pre-tax adjusted profit", "Adjusted tax (book)", "Adjusted net income", "Adjusted EPS", "EPS growth vs the prior 12 months"
CX, IG, RS, CT, WC, LF, DV, ND, LTM, LV = ("Capex", "Integration cash costs", "Restructuring and other cash costs outside adjusted EBIT", "Cash tax (book tax less the shield on integration and restructuring)",
                                           "Working capital: release less growth (SepQ and DecQ: implied by the reported / guided FCF)", "Levered free cash flow", "Dividends paid",
                                           "Net debt, closing", "LTM adjusted EBITDA + share-based compensation", "Leverage: net debt / (LTM EBITDA + SBC)")
UF, DFc, PVc = "Unlevered free cash flow (EBITDA - capex - tax on EBIT net of shields - integration and restructuring + working capital)", "Discount factor", "PV of unlevered free cash flow"
labels = ["Period", "Length (years)", DPL, "", NS, SY, EBD, DA, EBT, MG, "", INT, KR, PBT, TXB, NI, EPS, EG, "", CX, IG, RS, CT, WC, LF, DV, ND, LTM, LV, "", UF, DFc, PVc]
RW = {}
for i, t in enumerate(labels):
    rr = 2 + i; fc.cell(rr, 1, t)
    if t: RW[t] = rr
def R_(n): return RW[n]
for j, per in enumerate(PER):
    c = C0 + j; cl = L(c); pl = L(c - 1)
    fc.column_dimensions[cl].width = 11
    fc.cell(2, c, per).font = H; fc.cell(2, c).fill = HF
    fc.cell(3, c, 0.25 if j in (1, 2) else 1)
    if j == 2: fc.cell(4, c, "=Horizon-5-0.125")
    elif j >= 3: fc.cell(4, c, f"=Horizon-({7 - j})-0.5")
    A = {n: f"{cl}{R_(n)}" for n in RW}
    P = lambda n: f"{pl}{R_(n)}"
    if j == 0:
        fc[A[NS]] = "=Sales_FY26"; fc[A[SY]] = "=Syn_FY26_EBIT"; fc[A[EBD]] = "=EBITDA_FY26"; fc[A[EBT]] = "=EBIT_FY26"; fc[A[DA]] = f"={A[EBD]}-{A[EBT]}"
        fc[A[INT]] = "=Int_FY26"; fc[A[PBT]] = f"={A[EBT]}-{A[INT]}"; fc[A[TXB]] = f"=Tax_FY26*{A[PBT]}"; fc[A[NI]] = f"={A[PBT]}-{A[TXB]}"
        fc[A[EPS]] = f"={A[NI]}/Shares_FY26"; fc[A[EG]] = "=EPS_FY26/EPS_FY25-1"; fc[A[CX]] = "=Capex_FY26"; fc[A[LF]] = "=FCF_FY26"; fc[A[ND]] = "=ND_FY26"
        fc[A[LTM]] = "=EBITDA_FY26+SBC"; fc[A[LV]] = f"={A[ND]}/{A[LTM]}"
    elif j == 1:
        fc[A[NS]] = "=SQ_Sales"; fc[A[EBD]] = "=SQ_EBITDA"; fc[A[EBT]] = "=SQ_EBIT"; fc[A[DA]] = f"={A[EBD]}-{A[EBT]}"
        fc[A[INT]] = "=SQ_Int"; fc[A[KR]] = "=K_Sep"; fc[A[PBT]] = f"={A[EBT]}-{A[INT]}"; fc[A[TXB]] = "=SQ_Tax"; fc[A[NI]] = f"={A[PBT]}-{A[TXB]}"
        fc[A[EPS]] = f"={A[NI]}/Shares"; fc[A[CX]] = "=SQ_Capex"; fc[A[IG]] = "=SQ_Integ"; fc[A[RS]] = f"=Restr_Ongoing*{cl}3"
        fc[A[CT]] = f"={A[TXB]}-TP_Tax*({A[IG]}+{A[RS]})"; fc[A[LF]] = "=SQ_FCF"
        fc[A[WC]] = f"={A[LF]}-({A[EBD]}-{A[CX]}-{A[INT]}-{A[CT]}-{A[IG]}-{A[RS]})"
        fc[A[DV]] = "=DPS_Prev*Shares_Out"; fc[A[ND]] = "=ND_Sep"
        fc[A[LTM]] = f"=H1_EBITDA-SQ_EBITDA_PY+Q3_EBITDA+Q4_EBITDA+{A[EBD]}+SBC"; fc[A[LV]] = f"={A[ND]}/{A[LTM]}"
    elif j == 2:
        fc[A[NS]] = "=Sales_Dec25*(1+G_DecQ)"; fc[A[INT]] = "=DQ_Int"
        fc[A[EBT]] = f"=(TP_EPS-{P(EPS)})*Shares/(1-TP_Tax)+{A[INT]}"
        fc[A[DA]] = f"=DA_Pct*{A[NS]}"; fc[A[EBD]] = f"={A[EBT]}+{A[DA]}"
        fc[A[KR]] = f"={A[INT]}*4/(({P(ND)}+{A[ND]})/2)"; fc[A[PBT]] = f"={A[EBT]}-{A[INT]}"; fc[A[TXB]] = f"=TP_Tax*{A[PBT]}"; fc[A[NI]] = f"={A[PBT]}-{A[TXB]}"
        fc[A[EPS]] = f"={A[NI]}/Shares"
        fc[A[CX]] = f"=Capex_Pct*{A[NS]}"; fc[A[IG]] = "=Integ_Dec"; fc[A[RS]] = f"=Restr_Ongoing*{cl}3"
        fc[A[CT]] = f"=TP_Tax*({A[EBT]}-{A[INT]}-{A[IG]}-{A[RS]})"; fc[A[LF]] = "=FCF_Dec_Guide"
        fc[A[WC]] = f"={A[LF]}-({A[EBD]}-{A[CX]}-{A[INT]}-{A[CT]}-{A[IG]}-{A[RS]})"
        fc[A[DV]] = "=DPS_Q*Shares_Out"; fc[A[ND]] = f"={P(ND)}-{A[LF]}+{A[DV]}"
        fc[A[LTM]] = f"=Q3_EBITDA+Q4_EBITDA+{P(EBD)}+{A[EBD]}+SBC"; fc[A[LV]] = f"={A[ND]}/{A[LTM]}"
        fc[A[UF]] = f"={A[LF]}+{A[INT]}*(1-TP_Tax)"
        fc[A[DFc]] = f"=(1+WACC)^-{cl}4"; fc[A[PVc]] = f"={A[UF]}*{A[DFc]}"
    else:
        D_, S_ = L(C0 + 2), L(C0 + 1)
        if j == 3:
            bsales = f"(Q3_Sales+Q4_Sales+{S_}{R_(NS)}+{D_}{R_(NS)})"; bebit = f"(Q3_EBIT+Q4_EBIT+{S_}{R_(EBT)}+{D_}{R_(EBT)})"; bsy = "Syn_RR"
            beps = f"(Q3_EPS+Q4_EPS+{S_}{R_(EPS)}+{D_}{R_(EPS)})"; extra = "+Energy_Recov"
        else:
            bsales, bebit, bsy, beps, extra = P(NS), P(EBT), P(SY), P(EPS), ""
        plan = {3: "Syn_Plan27", 4: "Syn_Plan28"}.get(j, "Syn_EBIT_Target")
        fc[A[NS]] = f"={bsales}*(1+G_Sales)"
        fc[A[SY]] = f"=Syn_RR+({plan}-Syn_RR)*Syn_Delivery"
        fc[A[EBT]] = f"=({bebit}-{bsy})*(1+G_EBIT)+{A[SY]}{extra}"
        bda = f"(Q3_EBITDA-Q3_EBIT+Q4_EBITDA-Q4_EBIT+{S_}{R_(DA)}+{D_}{R_(DA)})" if j == 3 else P(DA)
        fc[A[DA]] = f"={bda}*(1+G_EBIT)"; fc[A[EBD]] = f"={A[EBT]}+{A[DA]}"
        fc[A[CX]] = f"=Capex_Pct*{A[NS]}"; fc[A[IG]] = {3: "=Integ_27", 4: "=Integ_28"}.get(j, 0); fc[A[RS]] = "=Restr_Ongoing"
        fc[A[WC]] = (f"=WC_Release_27-NWC_Pct*({A[NS]}-{bsales})" if j == 3 else f"=-NWC_Pct*({A[NS]}-{P(NS)})")
        fc[A[DV]] = f"=DPS_Q*(2+2*(1+DPS_G))*(1+DPS_G)^({j}-3)*Shares_Out"
        fc[A[UF]] = f"={A[EBD]}-{A[CX]}-Tax_Fwd*({A[EBT]}-{A[IG]}-{A[RS]})-{A[IG]}-{A[RS]}+{A[WC]}"
        fc[A[KR]] = f"=MIN(Kd,K_Sep+Refi_Drift*({j}-2))"
        fc[A[INT]] = f"={A[KR]}*({P(ND)}-0.5*({A[UF]}-{A[DV]}))/(1-0.5*{A[KR]}*(1-Tax_Fwd))"
        fc[A[PBT]] = f"={A[EBT]}-{A[INT]}"; fc[A[TXB]] = f"=Tax_Fwd*{A[PBT]}"; fc[A[NI]] = f"={A[PBT]}-{A[TXB]}"; fc[A[EPS]] = f"={A[NI]}/Shares"
        fc[A[EG]] = f"={A[EPS]}/{beps}-1"
        fc[A[CT]] = f"=Tax_Fwd*({A[EBT]}-{A[INT]}-{A[IG]}-{A[RS]})"
        fc[A[LF]] = f"={A[EBD]}-{A[CX]}-{A[INT]}-{A[CT]}-{A[IG]}-{A[RS]}+{A[WC]}"
        fc[A[ND]] = f"={P(ND)}-{A[LF]}+{A[DV]}"; fc[A[LTM]] = f"={A[EBD]}+SBC"; fc[A[LV]] = f"={A[ND]}/{A[LTM]}"
        fc[A[DFc]] = f"=(1+WACC)^-{cl}4"; fc[A[PVc]] = f"={A[UF]}*{A[DFc]}"
    fc[A[MG]] = f"={A[EBT]}/{A[NS]}"
    for n in labels[4:]:
        if not n: continue
        cc = fc.cell(R_(n), c)
        cc.number_format = (PCT1 if n in (MG, EG) else PCT if n == KR else DOL if n == EPS else X2 if n == LV else "0.0000" if n == DFc else NUM)
    fc.cell(4, c).number_format = "0.000"
NT = C0 + NP + 1
fc.cell(R_(EBT), NT, "DecQ EBIT is calibrated so SepQ + DecQ EPS equals the US$1.70-1.80 guidance midpoint. CY2027 builds from the trailing 12 months to Dec 2026 (Q3 FY26 + Q4 FY26 + SepQ + DecQ).").font = I
fc.cell(R_(SY), NT, "Organic growth applies to EBIT before synergies; the synergy level is added on top. Syn_Delivery scales only the increment above the run-rate already in the trailing base.").font = I
fc.cell(R_(INT), NT, "CY2027 on: interest on average net debt, solved in closed form (no circularity): I = k (ND open - 0.5 (UFCF - dividends)) / (1 - 0.5 k (1 - t)).").font = I
fc.cell(R_(WC), NT, "SepQ and DecQ: the plug that reconciles the reported (SepQ) and guided (DecQ) free cash flow; seasonal outflow then release.").font = I
fc.cell(R_(LV), NT, "SepQ: LTM EBITDA = H1 FY26 - Sep-25 quarter + Q3 + Q4 + Sep-26 quarter, plus SBC (reported 3.76x).").font = I
fc.freeze_panes = "C3"
RNG = lambda n, a=2: f"Forecast!${L(C0 + a)}${R_(n)}:${L(C0 + NP - 1)}${R_(n)}"
def cell(n, per): return f"Forecast!{L(C0 + PER.index(per))}{R_(n)}"

# ======================================================================= Look-back
lb = wb.create_sheet("LookBack")
for cc, w in zip("ABCDE", (70, 14, 14, 14, 90)): lb.column_dimensions[cc].width = w
lb["A1"] = "Berry merger: promise vs delivery, and EPS accretion"; lb["A1"].font = T
header(lb, 3, ["Measure", "Promised / plan", "Delivered / model", "Delivered vs plan", "Comment"])
TTM_EPS = f"(Q3_EPS+Q4_EPS+{cell(EPS, 'SepQ')}+{cell(EPS, 'DecQ')})"
lbr = [("y1syn", "Synergies in year 1 (FY26)", "=Syn_Target*Syn_Y1", "=Syn_FY26", "=C§r/B§r-1", "Ahead of the 40% year-1 phasing; about US$240m reached adjusted EBIT."),
       ("tpsyn", "Transition-period synergies (Jul-Dec 2026, year on year)", "=Syn_TP", "=SQ_Syn", "", "Sep quarter ~US$50m (V) of the US$130m transition-period aim ([S]); management says it is 'on track' for US$650m."),
       ("lev1", "Leverage after the first full year (30 Jun 2026), x", "=Lev_Promise", "=Lev_FY26", "=C§r-B§r", "Missed: promised below 3.0x; 3.5x at Jun 2026, 3.76x at Sep 2026 ([S]) after the seasonal cash outflow, guided ~3.6x at Dec 2026."),
       ("fcf0", "FY26 free cash flow vs the first (Q2) guide", "=FCF_Guide0", "=FCF_FY26", "=C§r/B§r-1", "Reported basis, after ~US$290m of integration costs."),
       ("fcf1", "FY26 free cash flow vs the revised (Q3) guide", "=FCF_Guide1", "=FCF_FY26", "=C§r/B§r-1", "Q3 cut for 'higher inventory levels' given the Middle East conflict; the outcome was about US$200m below the bottom of the revised range."),
       ("eps0", "FY26 adjusted EPS vs the Q2 guide", "=EPS_Guide0", "=EPS_FY26", "=C§r/B§r-1", "Just below the Q2 guidance midpoint."),
       ("tpeps", "Transition-period adjusted EPS: first guide vs the cut guide (midpoints)", "=TP_EPS0", "=TP_EPS", "=C§r/B§r-1", "Cut on 4 Nov 2026 to US$1.70-1.80 from US$1.80-1.90 (V)."),
       ("sa25", "Standalone Amcor FY25 EPS (9M FY25 pre-Berry, annualised)", "", "=EPS_9M25/(1-Q4_Share)", "", "Counterfactual base: the nine months before Berry, grossed up for Q4 seasonality."),
       ("sa26", "Standalone counterfactual FY26 EPS", "", "=C§sa25*(1+G_Standalone)", "", ""),
       ("acc1", "Year-1 EPS accretion: FY26 actual vs standalone", "", "=EPS_FY26/C§sa26-1", "", "After issuing ~37% of the combined company to Berry holders."),
       ("sa28", "Standalone counterfactual EPS, CY2028 (year 3)", "", "=C§sa25*(1+G_Standalone)^Yrs_Y3", "", "3.5 years after FY25 to calendar 2028."),
       ("m28", "Model CY2028 adjusted EPS", "", f"={cell(EPS, 'CY28')}", "", "Amcor's adjusted EPS excludes acquired-intangible amortization, so it is close to the deal's 'cash EPS'."),
       ("acc3", "Year-3 accretion vs the >35% promise", "=Acc_Promise", "=C§m28/C§sa28-1", "=C§r-B§r", ""),
       ("acc3lo", "... with standalone growth of 5% a year", "", "=C§m28/(C§sa25*(1+G_SA_Hi)^Yrs_Y3)-1", "", "Range for the counterfactual: 3% to 5%."),
       ("acc3hi", "... with standalone growth of 3% a year", "", "=C§m28/(C§sa25*(1+G_SA_Lo)^Yrs_Y3)-1", "", ""),
       ("los", "CY2027 adjusted EPS: management's double-digit line of sight vs model", f"={TTM_EPS}*(1+EPS_LoS)", f"={cell(EPS, 'CY27')}", "=C§r/B§r-1", "Trailing 12 months to Dec 2026 = Q3 FY26 + Q4 FY26 + Sep quarter + modelled Dec quarter (on the cut guide)."),
       ("gap", "Extra CY2027 adjusted EBIT needed to reach the line of sight", "", "=MAX(0,B§los-C§los)*Shares/(1-Tax_Fwd)", "", "The model is more cautious than management where this is positive."),
       ("lev27", "Leverage at Dec 2027: management's ~3.0x vs model", "=Lev_CY27_Guide", f"={cell(LV, 'CY27')}", "=C§r-B§r", "")]
LR = {k: 4 + i for i, (k, *_r) in enumerate(lbr)}
def subs(s, extra=None):
    d = dict(LR); d.update(extra or {})
    return re.sub(r"§(\w+)", lambda m: str(d[m.group(1)]), s)
for k, t, bb, cc_, dd, n in lbr:
    rr = LR[k]; lb.cell(rr, 1, t)
    if bb != "": lb.cell(rr, 2, subs(bb, {"r": rr}))
    lb.cell(rr, 3, subs(cc_, {"r": rr}))
    if dd: lb.cell(rr, 4, subs(dd, {"r": rr}))
    lb.cell(rr, 5, n).font = I
    f_ = X2 if k in ("lev1", "lev27") else NUM if k in ("y1syn", "tpsyn", "fcf0", "fcf1", "gap") else PCT1 if k.startswith("acc") else DOL
    for c_ in (2, 3): lb.cell(rr, c_).number_format = f_
    lb.cell(rr, 4).number_format = '+0.00"x";-0.00"x"' if k in ("lev1", "lev27") else PCT1
defname("Acc_Y1", lb, "C", LR["acc1"]); defname("Acc_Y3", lb, "C", LR["acc3"])
wb.defined_names["EPS_CY28"] = DefinedName("EPS_CY28", attr_text="'Forecast'!$" + L(C0 + PER.index("CY28")) + "$" + str(R_(EPS)))
wb.defined_names["Lev_CY27"] = DefinedName("Lev_CY27", attr_text="'Forecast'!$" + L(C0 + PER.index("CY27")) + "$" + str(R_(LV)))
ip["F1"] = "Input fingerprint (row-weighted, so a swap between inputs also changes it)"
ip["F2"] = f"=SUMPRODUCT(--ISNUMBER(B3:B{NIN}),B3:B{NIN},ROW(B3:B{NIN}))"; ip["F2"].number_format = "0.000000"; defname("Input_FP", ip, "F", 2)

# ======================================================================= Valuation
va = wb.create_sheet("Valuation")
va.column_dimensions["A"].width = 78; va.column_dimensions["B"].width = 16; va.column_dimensions["C"].width = 100
va["A1"] = "Valuation (US$m unless stated); balance sheet date 30 Sep 2026"; va["A1"].font = T
header(va, 2, ["Line", "Value", "Note"])
S31 = cell(NS, "CY31"); E31 = cell(EBD, "CY31"); EB31 = cell(EBT, "CY31"); CX31 = cell(CX, "CY31")
RT = "((Val_Date-BS_Date)/365)"
U = "(1+WACC)^0.5"
v = [("pv", "PV of unlevered free cash flow, DecQ to CY31", f"=SUMPRODUCT({RNG(UF)},{RNG(DFc)})", NUM, "Mid-period discounting from 30 Sep 2026 (DecQ at 0.125 years, CY2027 at 0.75, ...). The Sep quarter is history."),
     ("a", "Terminal cash flow before working capital: CY31 EBITDA - capex - tax on (EBIT - restructuring) - restructuring", f"={E31}-{CX31}-Tax_Fwd*({EB31}-Restr_Ongoing)-Restr_Ongoing", NUM, "Integration costs have ended by CY31."),
     ("fcft", "Terminal-year (CY2032) free cash flow, normalised: A (1 + g) - NWC% x g x CY31 sales", f"=§a*(1+TV_g)-NWC_Pct*TV_g*{S31}", NUM, "Working capital grows at g."),
     ("mpeer", "Peer average NTM EV / EBITDA (Ball, Crown), after any scenario adjustment", "=AVERAGE(M_BALL,M_CCK)*(1+Mult_Adj)", X2, "Two can makers; Amcor is mostly flexibles and rigid plastics. A wider panel (Silgan, AptarGroup, Sonoco, from LSEG) is shown below; it enters the published value at 50%."),
     ("e32", "CY2032 EBITDA: CY31 x (1 + g)", f"={E31}*(1+TV_g)", NUM, ""),
     ("tvm", "Terminal value, exit multiple: peer multiple x CY2032 EBITDA (at 31 Dec 2031)", "=§mpeer*§e32", NUM, "A point-in-time value at 31 Dec 2031: discounted 5.25 years with no mid-year uplift."),
     ("tvg", "Terminal value, Gordon growth at 31 Dec 2031: CY32 FCF / (WACC - g) x (1 + WACC)^0.5", f"=§fcft/(WACC-TV_g)*{U}", NUM, "Mid-year flows from CY2032, so the half-year uplift applies here only."),
     ("tv", "Terminal value used at 31 Dec 2031", "=IF(TV_Method=1,§tvm,§tvg)", NUM, ""),
     ("gexit", "Perpetual growth the exit multiple implies at this WACC", f"=(§tvm*WACC-{U}*§a)/(§tvm+{U}*(§a-NWC_Pct*{S31}))", PCT, "Closed form of TV = [A (1+g) - NWC g S] (1+WACC)^0.5 / (WACC - g)."),
     ("pvtv", "PV of terminal value", "=§tv*(1+WACC)^-Horizon", NUM, "End of CY31 is 5.25 years after 30 Sep 2026."),
     ("ev", "Enterprise value at 30 Sep 2026", "=§pv+§pvtv", NUM, ""),
     ("tvx", "Terminal value / CY2032 EBITDA", "=§tv/§e32", X, ""),
     ("tvsh", "Terminal value share of EV", "=§pvtv/§ev", PCT1, ""),
     ("eq", "Equity value: EV - net debt (30 Sep 2026)", "=§ev-ND_Sep", NUM, "Noncontrolling interests and pension deficits not deducted (not in the documents read; small for Amcor)."),
     ("v0", "Value per share at 30 Sep 2026", "=§eq/Shares", DOL, ""),
     ("vps", "DCF value per share at the valuation date", f"=§v0*(1+Ke)^{RT}-Div_Paid", DOL, "Rolled forward at Ke, less the 66c dividend that went ex on 25 Nov."),
     ("up", "DCF value vs price", "=§vps/Price-1", PCT1, ""),
     ("dg", "DCF value per share on Gordon growth (cross-check)", "", DOL, "Same cash flows; only the terminal value differs."),
     ("dx", "DCF value per share on the exit multiple (whatever the switch)", "", DOL, ""),
     ("dgx", "Gordon less exit-multiple DCF, US$ a share", "=§dg-§dx", DOL, "Reconciliation: the exit multiple implies the growth rate above; Gordon at the base growth sits above it, so the market multiple is the more conservative anchor."),
     ("ntmw", "NTM weighting: share of the next twelve months still in the Dec-26 quarter (for Amcor's NTM EBITDA and EPS)", "=MIN(1,MAX(0,(TP_End-Val_Date)/365))", PCT1, ""),
     ("ntme", "NTM EBITDA", f"=§ntmw*{cell(EBD, 'DecQ')}*4+(1-§ntmw)*{cell(EBD, 'CY27')}", NUM, "Dec-quarter EBITDA annualised for the weeks left in it."),
     ("ntmp", "NTM adjusted EPS", f"=§ntmw*{cell(EPS, 'DecQ')}*4+(1-§ntmw)*{cell(EPS, 'CY27')}", DOL, ""),
     ("cev", "Comps: peer average EV/EBITDA x NTM EBITDA, per share", "=(§mpeer*§ntme-ND_Sep)/Shares-Div_Paid", DOL, "Peer consensus NTM multiples (LSEG) applied to the model's own NTM EBITDA (LSEG shows no Amcor NTM multiple; trailing 9.55x). Capital-structure neutral, so used in the blend. Less the 66c already ex but still inside Sep equity."),
     ("cevl", "... at the lower peer multiple", "=(MIN(M_BALL,M_CCK)*(1+Mult_Adj)*§ntme-ND_Sep)/Shares-Div_Paid", DOL, ""),
     ("cevh", "... at the higher peer multiple", "=(MAX(M_BALL,M_CCK)*(1+Mult_Adj)*§ntme-ND_Sep)/Shares-Div_Paid", DOL, ""),
     ("cpe", "Comps: peer average P/E x NTM EPS (shown, not in the blend)", "=AVERAGE(PE_BALL,PE_CCK)*§ntmp", DOL, "Excluded: Amcor carries more debt than Ball and Crown (below), so its equity deserves a lower P/E."),
     ("lev_b", "Ball: (EV - market cap) / NTM EBITDA", "=(EV_BALL-MC_BALL)/(EV_BALL/M_BALL)", X2, "LSEG EV less market cap, a proxy for net debt and other claims."),
     ("lev_c", "Crown: (EV - market cap) / NTM EBITDA", "=(EV_CCK-MC_CCK)/(EV_CCK/M_CCK)", X2, ""),
     ("lev_a", "Amcor: net debt / NTM EBITDA", "=ND_Sep/§ntme", X2, ""),
     ("imx", "NTM EV/EBITDA the price implies", "=(Price*Shares+ND_Sep)/§ntme", X, ""),
     ("ipe", "NTM P/E at the price", "=Price/§ntmp", X, ""),
     ("yld", "Dividend yield at the price (next 12 months)", "=DPS_12m/Price", PCT1, ""),
     ("blend", "Blended value today: average of the DCF and EV/EBITDA comps", "=AVERAGE(§vps,§cev)", DOL, "Headline value."),
     ("conc", "Share of the enterprise value behind the blend that rests on the Ball / Crown multiple", "=(1+IF(TV_Method=1,§tvsh,0))/2", PCT1, "Average of the comps leg (100%) and the DCF leg (its terminal-value share of EV under the exit method): the two legs are not independent."),
     ("bup", "Ball / Crown blended value vs price", "=§blend/Price-1", PCT1, ""),
     ("pub", "Published value today: average of the Ball / Crown blend and the wider-panel blend", "=AVERAGE(§blend,§wideb)", DOL, "Weights the two beverage-can makers and a broader closures, dispensing and rigid / paper packaging panel equally, so the published call does not rest on two can makers alone."),
     ("pubup", "Published value vs price", "=§pub/Price-1", PCT1, ""),
     ("tp1", "12-month target on the Ball / Crown multiple alone", "=§blend*(1+Ke)-DPS_12m", DOL, ""),
     ("tp1up", "... vs price", "=§tp1/Price-1", PCT1, ""),
     ("tp", "Published 12-month target: published value x (1 + Ke) less dividends going ex in the year", "=§pub*(1+Ke)-DPS_12m", DOL, "Same convention as the other models on the site."),
     ("tpup", "Published target vs price", "=§tp/Price-1", PCT1, ""),
     ("ret", "Expected 12-month total return (published target plus dividends, vs price)", "=(§tp+DPS_12m)/Price-1", PCT1, ""),
     ("rating1", "Rating on the Ball / Crown target alone (for reference)", '=IF(§tp1up>Rating_Band,"BUY",IF(§tp1up<-Rating_Band,"SELL","HOLD"))', "@", ""),
     ("rating", "Published rating (published target vs price: BUY above +band, SELL below -band)", '=IF(§tpup>Rating_Band,"BUY",IF(§tpup<-Rating_Band,"SELL","HOLD"))', "@", ""),
     ("cgap", "Consensus target vs the model target", "=Consensus_TP/§tp-1", PCT1, ""),
     ("wide", "Wider panel: average NTM EV/EBITDA of Silgan, AptarGroup and Sonoco, after any scenario adjustment", "=AVERAGE(N_SLGN,N_ATR,N_SON)*(1+Mult_Adj)", X2, "LSEG NTM multiples (V). Closures, dispensing and rigid / paper packaging peers (Silgan also makes food cans; Sonoco, after Eviosys, is largely metal food cans and paper), broader than two beverage-can makers. No US-listed pure flexibles peer of Amcor's scale; European names (Huhtamaki, Mondi) were not pulled."),
     ("widec", "... comps per share at the wider panel's multiple", "=(§wide*§ntme-ND_Sep)/Shares-Div_Paid", DOL, ""),
     ("wided", "... DCF per share with the exit at the wider panel's multiple", "", DOL, ""),
     ("wideb", "... blended value at the wider panel's multiple (both legs)", "=AVERAGE(§widec,§wided)", DOL, ""),
     ("widetp", "... 12-month target at the wider panel's multiple", "=§wideb*(1+Ke)-DPS_12m", DOL, ""),
     ("wideup", "... that target vs price", "=§widetp/Price-1", PCT1, ""),
     ("wcl", "... wider-panel comps at the lowest of its three multiples (Sonoco)", "=(MIN(N_SLGN,N_ATR,N_SON)*(1+Mult_Adj)*§ntme-ND_Sep)/Shares-Div_Paid", DOL, "Football field range."),
     ("wch", "... wider-panel comps at the highest of its three multiples (AptarGroup)", "=(MAX(N_SLGN,N_ATR,N_SON)*(1+Mult_Adj)*§ntme-ND_Sep)/Shares-Div_Paid", DOL, "AptarGroup carries a dispensing and pharma premium; without it the panel averages about 6.8x."),
     ("pool", "Weighting cross-check: mean NTM EV/EBITDA of all five peers pooled", "=AVERAGE(M_BALL,M_CCK,N_SLGN,N_ATR,N_SON)*(1+Mult_Adj)", X2, "Equal panel weights give each can maker 25% and each wider-panel name 16.7%; pooling gives each 20%."),
     ("pooltp", "... 12-month target at the pooled mean (comps and DCF exit both at that multiple)", "", DOL, ""),
     ("med", "... median NTM EV/EBITDA of the five peers", "=MEDIAN(M_BALL,M_CCK,N_SLGN,N_ATR,N_SON)*(1+Mult_Adj)", X2, "Less sensitive to AptarGroup."),
     ("medtp", "... 12-month target at the five-peer median", "", DOL, ""),
     ("fcfy", "Cross-check: CY2028 levered free cash flow, deflated to today at the perpetual growth rate, / market capitalisation today", f"={cell(LF, 'CY28')}/(1+TV_g)^{cell(DPL, 'CY28')}/AMCR_MktCap", PCT1, "CY2028 is the first year mostly clear of integration costs and the working-capital release; deflating it by g over its 1.75-year discount period gives a current-run-rate yield, so adding g below does not double count growth."),
     ("fcfr", "... plus perpetual growth: a rough equity return at the price", "=§fcfy+TV_g", PCT1, "Compare with the CAPM cost of equity: the market is pricing a higher return than the model's Ke."),
     ("xreq", "Terminal value the price requires at 31 Dec 2031 (WACC held)", f"=(((Price+Div_Paid)/(1+Ke)^{RT})*Shares+ND_Sep-§pv)*(1+WACC)^Horizon", NUM, ""),
     ("ixm", "Exit multiple the price implies (CY2032 EBITDA)", "=§xreq/§e32", X2, "The lead read-across: compare with the peer multiple above."),
     ("igr", "Perpetual growth the price implies (Gordon, WACC held)", f"=(§xreq*WACC-{U}*§a)/(§xreq+{U}*(§a-NWC_Pct*{S31}))", PCT, ""),
     ("iw", "WACC the price implies (base terminal method; bisection below)", "", PCT, "")]
VV = {k: 3 + i for i, (k, *_r) in enumerate(v)}
def vs(s): return re.sub(r"§(\w+)", lambda m: f"B{VV[m.group(1)]}", s)
for k, t, f, fm, n in v:
    rr = VV[k]; va.cell(rr, 1, t); c = va.cell(rr, 2, vs(f) if f else None); c.number_format = fm; va.cell(rr, 3, n).font = I
for k in ("ev", "vps", "blend", "tp", "rating"): va.cell(VV[k], 1).font = B; va.cell(VV[k], 2).font = B
defname("DCF_PS", va, "B", VV["vps"]); defname("Blend_PS", va, "B", VV["blend"]); defname("Rating", va, "B", VV["rating"]); defname("Implied_g", va, "B", VV["igr"]); defname("TP_12m", va, "B", VV["tp"]); defname("Pub_PS", va, "B", VV["pub"])
def dval(w, tvend):
    return f"(((SUMPRODUCT({RNG(UF)},(1+{w})^(-{RNG(DPL)}))+({tvend})*(1+{w})^(-Horizon)-ND_Sep)/Shares)*(1+Ke)^{RT}-Div_Paid)"
def tvg_(w, g): return f"((Valuation!$B${VV['a']}*(1+{g})-NWC_Pct*({g})*{S31})/({w}-({g}))*(1+{w})^0.5)"
def tvm_(m): return f"(({m})*{E31}*(1+TV_g))"
MP = f"Valuation!$B${VV['mpeer']}"
def tvb_(w): return f"IF(TV_Method=1,{tvm_(MP)},{tvg_(w, 'TV_g')})"
va.cell(VV["dg"], 2, "=" + dval("WACC", tvg_("WACC", "TV_g")))
va.cell(VV["dx"], 2, "=" + dval("WACC", tvm_(MP)))
va.cell(VV["wided"], 2, "=" + dval("WACC", tvm_(f"Valuation!$B${VV['wide']}")))
for k_, m_ in (("pooltp", "pool"), ("medtp", "med")):
    va.cell(VV[k_], 2, f"=AVERAGE((Valuation!$B${VV[m_]}*Valuation!$B${VV['ntme']}-ND_Sep)/Shares-Div_Paid," + dval("WACC", tvm_(f"Valuation!$B${VV[m_]}")) + ")*(1+Ke)-DPS_12m")
rb = 3 + len(v) + 1
va.cell(rb, 1, "Bisection for the price-implied WACC (base terminal method, base growth): low = 0.1% on the exit method or g + 0.01% on Gordon, high = 50%").font = SEC
header(va, rb + 1, ["Step", "Low", "High", "Mid", "Value at mid less price"])
NB = 45
for s_ in range(NB):
    rr = rb + 2 + s_; va.cell(rr, 1, s_ + 1)
    if s_ == 0: va.cell(rr, 2, "=IF(TV_Method=1,0.001,TV_g+0.0001)"); va.cell(rr, 3, 0.5)
    else: va.cell(rr, 2, f"=IF(E{rr - 1}>0,D{rr - 1},B{rr - 1})"); va.cell(rr, 3, f"=IF(E{rr - 1}>0,C{rr - 1},D{rr - 1})")
    va.cell(rr, 4, f"=(B{rr}+C{rr})/2"); va.cell(rr, 5, "=" + dval(f"D{rr}", tvb_(f"D{rr}")) + "-Price")
    for cc_ in (2, 3, 4): va.cell(rr, cc_).number_format = "0.0000%"
va.cell(VV["iw"], 2, f"=D{rb + 1 + NB}"); defname("Implied_WACC", va, "B", VV["iw"])
RES_IW = rb + 2 + NB
va.cell(RES_IW, 1, "Residual at the result (US$)"); va.cell(RES_IW, 2, "=" + dval("Implied_WACC", tvb_("Implied_WACC")) + "-Price")
va.cell(RES_IW + 1, 1, "Bracket valid"); va.cell(RES_IW + 1, 2, "=AND(" + dval(f"B{rb + 2}", tvb_(f"B{rb + 2}")) + ">Price," + dval("0.5", tvb_("0.5")) + "<Price)")
VA_END = RES_IW + 1

# ======================================================================= Sensitivity
se = wb.create_sheet("Sensitivity")
se.column_dimensions["A"].width = 72
for cc in "BCDEFGHI": se.column_dimensions[cc].width = 12
se["A1"] = "Sensitivities (US$ per share, DCF at the valuation date)"; se["A1"].font = T
se.cell(3, 1, "DCF: WACC (rows) x terminal parameter (columns): exit multiple when TV_Method = 1 (steps of 1x), growth when 2 (steps of 0.5%)").font = SEC
for j in range(5): se.cell(4, 2 + j, f"=IF(TV_Method=1,Valuation!B{VV['mpeer']}+({j}-2),TV_g+({j}-2)*0.005)").number_format = "0.00"
for i in range(5):
    rr = 5 + i; se.cell(rr, 1, f"=WACC+({i}-2)*0.005").number_format = PCT
    for j in range(5):
        w = f"$A{rr}"; g = f"{L(2 + j)}$4"
        se.cell(rr, 2 + j, f'=IF(TV_Method=1,{dval(w, tvm_(g))},IF({w}<={g}+0.0001,"n/m",{dval(w, tvg_(w, g))}))').number_format = DOL
se.cell(10, 1, "Centre cell (row 7, column D) is the base case; WACC steps of 0.5%.").font = I
se.cell(12, 1, "Scenarios and tornado: pasted from full recalculations (run_amc.py), grey cells. Checks re-tests the Base row on all eight outputs.").font = SEC
PK = ["blend", "dcf", "eps28", "acc3", "lev27"]; PN = ["Blend_PS", "DCF_PS", "EPS_CY28", "Acc_Y3", "Lev_CY27"]
header(se, 13, ["Case", "Ball / Crown blended value", "DCF value", "CY2028 EPS", "Year-3 accretion", "Leverage Dec 2027", "Published target", "Published rating", "Published value (both panels)"])
SC = {}; R_PB = None
if PASTE:
    for i, row in enumerate(PASTE["rows"]):
        rr = 14 + i; se.cell(rr, 1, row["label"])
        for j, kk in enumerate(PK + ["tp", "rating"]):
            c = se.cell(rr, 2 + j, row[kk]); c.font = PST; c.fill = PSF; c.number_format = [DOL, DOL, DOL, PCT1, X2, DOL, "@"][j]
        c = se.cell(rr, 9, row["pub"]); c.font = PST; c.fill = PSF; c.number_format = DOL
        if row.get("scenario"): SC[row["scenario"]] = rr
    R_PB = 14 + len(PASTE["rows"]) + 1
    se.cell(R_PB, 1, "Price used for the pasted runs"); c = se.cell(R_PB, 2, PASTE["price"]); c.font = PST; c.fill = PSF; c.number_format = DOL
    se.cell(R_PB + 1, 1, "Input fingerprint of the base run"); c = se.cell(R_PB + 1, 2, PASTE["fp"]); c.font = PST; c.fill = PSF; c.number_format = "0.000000"

# ======================================================================= Cover
cv["A1"] = "Amcor (NYSE: AMCR) · Berry Global merger look-back, accretion, deleveraging and valuation"; cv["A1"].font = T
cv["A2"] = "Self-directed model by Kepler Lava. Built from Amcor's Sep-26 quarter release (4 Nov 2026), the FY26 results (12 Aug 2026), the Q2 and Q3 FY26 releases, the Nov 2024 merger announcement and LSEG data. Not investment advice."
cv["A4"] = "Thesis (live)"; cv["A4"].font = SEC
def TX(x, f): return f'TEXT({x},"{f}")'
LBc = lambda k, c_="C": f"LookBack!{c_}{LR[k]}"
VB = lambda k: f"Valuation!B{VV[k]}"
months = 'ROUND((Val_Date-Close_Date)/(365.25/12),0)'
bear = (f'&" The bear case gives a published target of US$"&{TX(f"Sensitivity!G{SC[1]}", "0.00")}&" ("&Sensitivity!H{SC[1]}&") and the bull case US$"&{TX(f"Sensitivity!G{SC[3]}", "0.00")}&" ("&Sensitivity!H{SC[3]}&")."') if SC else ""
RCNT = ""
if PASTE:
    HR = f"Sensitivity!H14:H{R_PB - 2}"; GR = f"Sensitivity!G14:G{R_PB - 2}"; GB = f"Sensitivity!G{SC[2]}"
    MV = f"(ABS({GR}-{GB})>0.000001)"
    RCNT = (f'&" Rating stability: of the "&SUMPRODUCT(--{MV})&" pasted cases that move the target, the published rating is BUY in "&SUMPRODUCT(({HR}="BUY")*{MV})&", HOLD in "&SUMPRODUCT(({HR}="HOLD")*{MV})&" and SELL in "&SUMPRODUCT(({HR}="SELL")*{MV})&", all on the published two-panel target (the other pasted cases change only accretion or leverage)."')
P1 = ('="1. Delivery. "&' + months + '&" months after closing Berry, synergies are on track but cash flow and the balance sheet are behind plan. FY26 synergies of US$"&' + TX("Syn_FY26", "0") + '&"m beat the year-1 plan of US$"&' + TX(LBc("y1syn", "B"), "0")
      + '&"m and adjusted EPS of US$"&' + TX("EPS_FY26", "0.00") + '&" is "&' + TX("Acc_Y1", "+0%;-0%") + '&" above a standalone counterfactual. Against that, leverage was "&' + TX("Lev_Sep", "0.00") + '&"x at Sep 2026 (guided ~"&' + TX("TP_Lev_Guide", "0.0") + '&"x at Dec) against a promised sub-"&' + TX("Lev_Promise", "0.0")
      + '&"x within the first full year, FY26 free cash flow missed even the cut guide ("&' + TX(LBc("fcf1", "D"), "+0%;-0%") + '&"), and the transition-period EPS guide was cut to US$"&' + TX("TP_EPS-0.05", "0.00") + '&"-"&' + TX("TP_EPS+0.05", "0.00") + '&"."')
P2 = ('="2. Forecast (conditional). If the remaining EBIT synergies arrive (US$"&' + TX("Syn_EBIT_Target", "0") + '&"m of the US$"&' + TX("Syn_Target", "0") + '&"m target; the rest is interest), CY2028 EPS reaches US$"&' + TX("EPS_CY28", "0.00")
      + '&", "&' + TX("Acc_Y3", "+0%;-0%") + '&" above standalone ("&' + TX(LBc("acc3lo"), "+0%;-0%") + '&" to "&' + TX(LBc("acc3hi"), "+0%;-0%") + '&" for standalone growth of 5% to 3%), "&IF(Acc_Y3>=Acc_Promise,"meeting","short of")&" the >"&' + TX("Acc_Promise", "0%") + '&" promise, and leverage falls to "&' + TX("Lev_CY27", "0.0")
      + '&"x by Dec 2027 (management ~"&' + TX("Lev_CY27_Guide", "0.0") + '&"x). The Dec-quarter calibration (free cash flow ~US$800m, Sep leverage 3.76x, US$130m transition-period synergies) comes from call coverage read in summary form, not from the release."')
P3 = ('="3. Valuation. Amcor already trades at "&' + TX(VB("imx"), "0.0") + '&"x NTM EV/EBITDA, against the Ball / Crown average of "&' + TX(VB("mpeer"), "0.0") + '&"x, so the comps leg (US$"&' + TX(VB("cev"), "0.00") + '&") "&IF(ABS(' + VB("cev") + '/Price-1)<0.05,"is close to the price. Almost all of the upside is the DCF","is "&' + TX(VB("cev") + "/Price-1", "+0%;-0%") + '&" from the price. The DCF")&" (US$"&' + TX("DCF_PS", "0.00")
      + '&"), and the gap there is the discount rate: a WACC of "&' + TX("WACC", "0.0%") + '&" in the model against "&' + TX("Implied_WACC", "0.0%") + '&" implied by the price (equivalently an exit multiple of "&' + TX(VB("ixm"), "0.0") + '&"x CY2032 EBITDA, or "&' + TX("Implied_g", "0.0%;-0.0%") + '&" perpetual growth). Cross-check: CY2028 levered free cash flow, deflated to today, yields "&' + TX(VB("fcfy"), "0.0%")
      + '&" on today\'s market cap; with "&' + TX("TV_g", "0%") + '&" growth that implies an equity return of roughly "&' + TX(VB("fcfr"), "0.0%") + '&" against a CAPM cost of equity of "&' + TX("Ke", "0.0%") + '&". The Ball / Crown blend of US$"&' + TX("Blend_PS", "0.00") + '&" would give a 12-month target of US$"&' + TX(VB("tp1"), "0.00") + '&" ("&' + TX(VB("tp1up"), "+0.0%;-0.0%") + '&", a "&' + VB("rating1") + '&"); the wider panel gives US$"&' + TX(VB("widetp"), "0.00") + '&" ("&' + TX(VB("wideup"), "+0.0%;-0.0%") + '&"). The published value averages the two: US$"&' + TX(VB("pub"), "0.00") + '&", a 12-month target of US$"&' + TX("TP_12m", "0.00") + '&" against US$"&' + TX("Price", "0.00") + '&" ("&' + TX(VB("tpup"), "+0.0%;-0.0%") + '&", plus a "&' + TX(VB("yld"), "0.0%") + '&" yield): "&Rating&IF(Rating<>' + VB("rating1") + ',". Triggers for a higher call: the wider panel\'s average multiple ("&' + TX(VB("wide"), "0.0") + '&"x) moving toward the can makers\' "&' + TX(VB("mpeer"), "0.0") + '&"x, and, specific to Amcor, CY2027 free cash flow delivering the guided deleveraging toward "&' + TX("Lev_CY27_Guide", "0.0") + '&"x","")&". Consensus is US$"&' + TX("Consensus_TP", "0.00") + '&", "&' + TX(VB("cgap"), "+0%;-0%") + '&" against the model target."' + bear + RCNT)
WU = VB("wideup")
WIDE_TXT = ('"Weighting: pooling all five peers instead ("&' + TX(VB("pool"), "0.0") + '&"x) gives a target of US$"&' + TX(VB("pooltp"), "0.00") + '&" and the five-peer median ("&' + TX(VB("med"), "0.0") + '&"x) US$"&' + TX(VB("medtp"), "0.00") + '&", both "&IF(AND(ABS(' + VB("pooltp") + '/Price-1)<=Rating_Band,ABS(' + VB("medtp") + '/Price-1)<=Rating_Band),"inside the HOLD band","not both inside the HOLD band")&"; AptarGroup ("&' + TX("N_ATR", "0.0") + '&"x) lifts the wider panel, which averages about "&' + TX("(N_SLGN+N_SON)/2", "0.0") + '&"x without it. "')
P4 = ('="4. Caveats. "&' + TX(VB("conc"), "0%") + '&" of the enterprise value behind the Ball / Crown blend rests on that multiple (both the comps and the DCF exit); the published value puts half its weight on each panel. "&' + WIDE_TXT + '&"The peer multiple itself implies "&' + TX(VB("gexit"), "0.0%;-0.0%") + '&" perpetual growth; Gordon at "&' + TX("TV_g", "0%") + '&" would give US$"&' + TX(VB("dg"), "0.00") + '&", which is why the market multiple, not Gordon, anchors the base. Noncontrolling interests and pension deficits are not deducted (not in the documents read)."')
for i, f in enumerate((P1, P2, P3, P4)):
    c = cv.cell(5 + i, 1, f); c.alignment = Alignment(wrap_text=True, vertical="top"); cv.row_dimensions[5 + i].height = 95
K0 = 11
cv.cell(K0 - 1, 1, "Key outputs").font = SEC
outs = [("Published value per share (today; average of the two peer panels)", f"={VB('pub')}", DOL), ("Published 12-month target price", "=TP_12m", DOL), ("Share price", "=Price", DOL), ("Published value today vs price", f"={VB('pubup')}", PCT1), ("Published target vs price", f"={VB('tpup')}", PCT1),
        ("Ball / Crown blended value and target", f'=TEXT(Blend_PS,"0.00")&" / "&TEXT({VB("tp1")},"0.00")&" ("&{VB("rating1")}&")"', "@"), ("Wider-panel blended value and target", f'=TEXT({VB("wideb")},"0.00")&" / "&TEXT({VB("widetp")},"0.00")', "@"),
        ("Expected 12-month total return", f"={VB('ret')}", PCT1), ("Rating", "=Rating", "@"),
        ("DCF value per share (exit multiple)", "=DCF_PS", DOL), ("EV/EBITDA comps per share", f"={VB('cev')}", DOL), ("Consensus target", "=Consensus_TP", DOL),
        ("NTM EV/EBITDA at the price vs the Ball / Crown average", f'=TEXT({VB("imx")},"0.00")&"x vs "&TEXT({VB("mpeer")},"0.00")&"x"', "@"),
        ("WACC (model) vs WACC the price implies", f'=TEXT(WACC,"0.00%")&" vs "&TEXT(Implied_WACC,"0.00%")', "@"),
        ("Exit multiple the price implies vs peer", f'=TEXT({VB("ixm")},"0.0")&"x vs "&TEXT({VB("mpeer")},"0.0")&"x"', "@"), ("Growth the price implies", "=Implied_g", PCT),
        ("CY2028 levered FCF yield on market cap (cross-check)", f"={VB('fcfy')}", PCT1),
        ("Share of the EV behind the Ball / Crown blend on that multiple", f"={VB('conc')}", PCT1), ("Year-1 EPS accretion vs standalone", "=Acc_Y1", PCT1), ("Year-3 (CY2028) EPS accretion vs standalone", "=Acc_Y3", PCT1),
        ("CY2027 EPS growth (management: double digit)", f"={cell(EG, 'CY27')}", PCT1), ("Leverage at Dec 2026 (guided ~3.6x)", f"={cell(LV, 'DecQ')}", X2),
        ("Leverage at Dec 2027 (management ~3.0x)", "=Lev_CY27", X2), ("All checks", "=All_Checks", "@")]
for i, (t, f, fm) in enumerate(outs):
    cv.cell(K0 + i, 1, t); c = cv.cell(K0 + i, 2, f); c.number_format = fm; c.font = B
R_ALL = K0 + len(outs) - 1
R_FF = K0 + len(outs) + 1
cv.cell(R_FF, 1, "Football field (US$ per share)").font = SEC
header(cv, R_FF + 1, ["Method", "Low", "High", "Bar length (chart)", "Date basis", "Chart low (floored at 0)"])
ff = [("DCF, WACC +/- 0.5%", "=MIN(Sensitivity!D6,Sensitivity!D8)", "=MAX(Sensitivity!D6,Sensitivity!D8)", "Valuation date"),
      ("DCF, terminal parameter -/+ 1 step", "=MIN(Sensitivity!C7,Sensitivity!E7)", "=MAX(Sensitivity!C7,Sensitivity!E7)", "Valuation date"),
      ("EV/EBITDA comps, Crown to Ball", f"={VB('cevl')}", f"={VB('cevh')}", "Valuation date, NTM"),
      ("EV/EBITDA comps, wider panel, Sonoco to AptarGroup", f"={VB('wcl')}", f"={VB('wch')}", "Valuation date, NTM"),
      ("P/E comps, Crown to Ball (not in the blend)", f"=MIN(PE_BALL,PE_CCK)*{VB('ntmp')}", f"=MAX(PE_BALL,PE_CCK)*{VB('ntmp')}", "Valuation date, NTM"),
      ("DCF, Gordon growth cross-check", f"={VB('dg')}", f"={VB('dg')}", "Valuation date"),
      ("Consensus target (LSEG)", "=Consensus_TP", "=Consensus_TP", "12 months forward"), ("Share price (thin reference bar)", "=Price", "=Price", "27 Nov 2026")]
ff.insert(5, ("Published value (average of both panels)", f"={VB('pub')}", f"={VB('pub')}", "Valuation date"))
if SC: ff.insert(5, ("Published value, Bear to Bull (pasted)", f"=MIN(Sensitivity!I{SC[1]},Sensitivity!I{SC[3]})", f"=MAX(Sensitivity!I{SC[1]},Sensitivity!I{SC[3]})", "Valuation date"))
FF1 = R_FF + 2
for i, (t, lo, hi, db) in enumerate(ff):
    rr = FF1 + i; cv.cell(rr, 1, t); cv.cell(rr, 2, lo).number_format = DOL; cv.cell(rr, 3, hi).number_format = DOL
    cv.cell(rr, 6, f"=MAX(0,B{rr})").number_format = "0.00"; cv.cell(rr, 4, f"=MAX(C{rr}-F{rr},0.2)").number_format = "0.00"; cv.cell(rr, 5, db)
FFN = FF1 + len(ff) - 1
cv.cell(FFN + 1, 1, "Chart: bars start at the low floored at zero, with a US$0.20 minimum length so single-point values show.").font = I
ch = BarChart(); ch.type = "bar"; ch.grouping = "stacked"; ch.overlap = 100; ch.title = "Football field, US$ per share (valuation date; consensus 12 months forward)"; ch.legend = None
ch.add_data(Reference(cv, min_col=6, min_row=FF1 - 1, max_row=FFN), titles_from_data=True)
ch.add_data(Reference(cv, min_col=4, min_row=FF1 - 1, max_row=FFN), titles_from_data=True)
ch.set_categories(Reference(cv, min_col=1, min_row=FF1, max_row=FFN))
ch.series[0].graphicalProperties.noFill = True; ch.series[0].graphicalProperties.line.noFill = True
ch.series[1].graphicalProperties.solidFill = NAVY
ch.y_axis.title = "US$ per share"; ch.x_axis.scaling.orientation = "maxMin"; ch.height = 8; ch.width = 22
cv.add_chart(ch, f"H{R_FF}")
R_HW = FFN + 3
cv.cell(R_HW, 1, "How the model works").font = SEC
how = ["Inputs: every number with its source. V = verified in a named document; [S] = read only in summary form; A = assumption with rationale; S = switch; F = formula. Blue on cream = input; grey = pasted output of a full model run.",
       "Look-back: the merger announcement's synergy phasing, leverage and accretion promises against delivery to Sep 2026. Accretion uses a standalone counterfactual from the nine months before Berry, annualised and grown at 4% (3% and 5% shown).",
       "Forecast: the Sep-26 quarter is actual; the Dec-26 quarter is calibrated to the cut US$1.70-1.80 EPS guide and the ~US$800m Dec-quarter free cash flow, and checked against the ~3.6x leverage guide. Calendar years grow organic EBIT and add the synergy level on top, reaching US$590m of EBIT synergies from CY2029. Interest is on average net debt in closed form.",
       "Valuation: an unlevered DCF from 30 Sep 2026 at a WACC from Amcor, Ball and Crown Blume-adjusted asset betas, with the terminal value at the peer NTM EV/EBITDA (Gordon growth as a cross-check), averaged with EV/EBITDA comps. This is done twice, on the Ball / Crown multiple (LSEG) and on a wider packaging panel (Silgan, AptarGroup, Sonoco, also LSEG); the published value is the average of the two. P/E is shown but left out of the blend because Amcor is more indebted. The rating uses the 12-month target vs price, as on the other models.",
       "Checks: reconciliations to the releases, guidance calibrations (labelled as true by construction), leverage against guidance, identities and an error sweep; every line must read OK. Plausibility bands sit in a separate warnings block that does not feed All checks."]
for i, t in enumerate(how):
    cv.cell(R_HW + 1 + i, 1, f"{i + 1}. {t}").alignment = Alignment(wrap_text=True, vertical="top")
for cc, w in zip("ABCDEF", (110, 14, 14, 12, 22, 14)): cv.column_dimensions[cc].width = w
CV_END = R_HW + 1 + len(how)

# ======================================================================= Checks
ck = wb.create_sheet("Checks")
ck.column_dimensions["A"].width = 120; ck.column_dimensions["B"].width = 16; ck.column_dimensions["C"].width = 10
ck["A1"] = "Model checks (every line must read OK)"; ck["A1"].font = T
header(ck, 2, ["Check", "Value", "Result"])
CAL = "Calibration (true by construction): "
CYR = lambda n: f"Forecast!${L(C0 + 3)}${R_(n)}:${L(C0 + NP - 1)}${R_(n)}"
PRV = lambda n: f"Forecast!${L(C0 + 2)}${R_(n)}:${L(C0 + NP - 2)}${R_(n)}"
DQ = lambda n: cell(n, "DecQ")
chk = [("FY26 adjusted net income rebuilt from EBIT, interest and tax matches reported EPS (US$4.02)", f"={cell(EPS, 'FY26A')}-EPS_FY26", "ABS(B{r})<0.005"),
       ("Quarters reconcile: 9M FY26 sales + Q4 = FY26 sales", "=Sales_9M26+Q4_Sales-Sales_FY26", "ABS(B{r})<0.5"),
       ("Quarters reconcile: H1 FY26 + Q3 + Q4 adjusted EBITDA = FY26", "=H1_EBITDA+Q3_EBITDA+Q4_EBITDA-EBITDA_FY26", "ABS(B{r})<1"),
       ("Sep quarter: EBIT - interest - tax rebuilds reported adjusted net income (440)", f"={cell(NI, 'SepQ')}-SQ_NI", "ABS(B{r})<0.5"),
       ("Sep quarter: net income / diluted shares rebuilds reported EPS (US$0.95)", f"={cell(EPS, 'SepQ')}-SQ_EPS", "ABS(B{r})<0.005"),
       ("Sep net debt reconciles: Jun net debt - Sep FCF + dividends paid = 30 Sep net debt (residual: FX, leases, other)", f"=ND_FY26-SQ_FCF+{cell(DV, 'SepQ')}-ND_Sep", "ABS(B{r})<ND_Tol"),
       (CAL + "Sep quarter + Dec quarter EPS equals the transition-period guidance midpoint", f"={cell(EPS, 'SepQ')}+{DQ(EPS)}-TP_EPS", "ABS(B{r})<1E-9"),
       (CAL + "Dec-quarter levered FCF equals the ~US$800m guide", f"={DQ(LF)}-FCF_Dec_Guide", "ABS(B{r})<1E-9"),
       ("Modelled leverage at Dec 2026 within the tolerance of the ~3.6x guide (not calibrated)", f"={DQ(LV)}-TP_Lev_Guide", "ABS(B{r})<=Lev_Tol"),
       ("EBIT synergies never exceed the EBIT target x delivery share", f"=MAX({CYR(SY)})-Syn_EBIT_Target*MAX(1,Syn_Delivery)", "B{r}<=1E-9"),
       ("Interest equals the rate x average net debt in every calendar year (closed form holds)", f"=SUMPRODUCT(ABS({CYR(INT)}-{CYR(KR)}*({PRV(ND)}+{CYR(ND)})/2))", "B{r}<1E-6"),
       ("Interest rate never above the promised yield", f"=MAX({CYR(KR)})-Kd", "B{r}<=1E-12"),
       ("Identity (true by construction): net debt rolls forward: CY31 = Sep-26 net debt - sum of levered FCF + sum of dividends (DecQ to CY31)", f"={cell(ND, 'CY31')}-(ND_Sep-SUM({RNG(LF)})+SUM({RNG(DV)}))", "ABS(B{r})<1E-6"),
       ("Identity (true by construction): levered FCF + after-tax interest = unlevered FCF (DecQ at the transition-period tax rate, then the forward rate)",
        f"=ABS({DQ(LF)}+{DQ(INT)}*(1-TP_Tax)-{DQ(UF)})+SUMPRODUCT(ABS({CYR(LF)}+{CYR(INT)}*(1-Tax_Fwd)-{CYR(UF)}))", "B{r}<1E-6"),
       ("Discount periods: DecQ at 0.125 years and CY31 ending at the horizon", f"=ABS({DQ(DPL)}-0.125)+ABS({cell(DPL, 'CY31')}+0.5-Horizon)", "B{r}<1E-9"),
       ("DCF sensitivity centre cell reproduces the DCF value", "=Sensitivity!D7-DCF_PS", "ABS(B{r})<1E-9"),
       ("Price-implied growth reproduces the price (Gordon)", "=" + dval("WACC", tvg_("WACC", "Implied_g")) + "-Price", "ABS(B{r})<1E-6"),
       ("Price-implied exit multiple reproduces the price", "=" + dval("WACC", f"Valuation!B{VV['ixm']}*Valuation!B{VV['e32']}") + "-Price", "ABS(B{r})<1E-6"),
       ("Price-implied WACC: bracket valid and residual below US$0.000001", f"=IF(Valuation!B{RES_IW + 1},Valuation!B{RES_IW},1)", "ABS(B{r})<1E-6"),
       ("Gordon growth at the exit-implied rate reproduces the exit terminal value", "=" + tvg_("WACC", f"Valuation!B{VV['gexit']}") + f"-Valuation!B{VV['tvm']}", "ABS(B{r})<1E-6"),
       ("Growth below WACC: base, price-implied and exit-implied (terminal growth cap under either method)", f"=MIN(WACC-TV_g,WACC-Implied_g,WACC-Valuation!B{VV['gexit']},IF(TV_Method=1,1,Implied_WACC-TV_g))", "B{r}>0"),
       ("Exit-method value equals the DCF when the switch is 1; Gordon value when 2", f"=IF(TV_Method=1,Valuation!B{VV['dx']},Valuation!B{VV['dg']})-DCF_PS", "ABS(B{r})<1E-9"),
       ("DCF sensitivity grid has no n/m cells in the base case", '=COUNTIF(Sensitivity!B5:F9,"n/m")', "B{r}=0"),
       ("Terminal growth ceiling: TV_g no higher than the risk-free rate (either terminal method)", "=Rf-TV_g", "B{r}>=0"),
       ("Switches hold valid values", "=(TV_Method=1)+(TV_Method=2)+AND(Blume_W>=0,Blume_W<=1)+AND(Syn_Delivery>=0,Syn_Delivery<=1.5)+AND(Mult_Adj>-1,Mult_Adj<1)", "B{r}=4"),
       ("Valuation date window: after the balance sheet date, before the next ex-dividend date and the transition-period end", "=AND(Val_Date>BS_Date,Val_Date<Next_Ex,Val_Date<=TP_End)*1", "B{r}=1"),
       ("Market capitalisation (price x shares outstanding) within 1% of LSEG", "=AMCR_MktCap/LSEG_MktCap-1", "ABS(B{r})<0.01"),
       (CAL + "Re-levered beta un-levers back to the average asset beta", "=Beta*(1-Gearing)+Beta_D*Gearing-BetaA", "ABS(B{r})<1E-12"),
       ("Identity (true by construction): blended value is the average of its two parts", f"=Blend_PS-(DCF_PS+Valuation!B{VV['cev']})/2", "ABS(B{r})<1E-9"),
       ("Identity (true by construction): published value is the average of the two panel blends", f"=Valuation!B{VV['pub']}-(Blend_PS+Valuation!B{VV['wideb']})/2", "ABS(B{r})<1E-9"),
       ("Football field: low never above high", f"=SUMPRODUCT(--(Cover!B{FF1}:B{FFN}>Cover!C{FF1}:C{FFN}+1E-9))", "B{r}=0")]
SWEEP_ROW = 3 + len(chk)
chk.append(("No error values on any sheet (Inputs, Forecast, LookBack, Valuation, Sensitivity, Cover, and the checks above)",
            f"=SUMPRODUCT(--ISERROR(Inputs!A1:F{NIN}))+SUMPRODUCT(--ISERROR(Forecast!A1:{L(NT)}{R_(PVc) + 1}))+SUMPRODUCT(--ISERROR(LookBack!A1:E{4 + len(lbr)}))+SUMPRODUCT(--ISERROR(Valuation!A1:E{VA_END}))+SUMPRODUCT(--ISERROR(Sensitivity!A1:I60))"
            f"+SUMPRODUCT(--ISERROR(Cover!A1:F{R_ALL - 1}))+SUMPRODUCT(--ISERROR(Cover!A{R_ALL + 1}:F{CV_END}))+SUMPRODUCT(--ISERROR(Checks!B3:B{SWEEP_ROW - 1}))", "B{r}=0"))
if SC:
    diffs = "+".join(f"ABS(Sensitivity!{L(2 + j)}{SC[2]}-{PN[j]})" for j in range(5))
    chk.append(("Pasted runs are current: base row matches the five live outputs, the published target, value and rating, and the price, and the input fingerprint matches. Re-run run_amc.py after changing inputs.",
                f"={diffs}+ABS(Sensitivity!G{SC[2]}-TP_12m)+ABS(Sensitivity!I{SC[2]}-Pub_PS)+IF(Sensitivity!H{SC[2]}=Rating,0,1)+ABS(Sensitivity!B{R_PB}-Price)+ABS(Sensitivity!B{R_PB + 1}-Input_FP)", "B{r}<0.0005"))
for i, (t, f, test) in enumerate(chk):
    rr = 3 + i; ck.cell(rr, 1, t); ck.cell(rr, 2, f).number_format = "0.000000"
    ck.cell(rr, 3, f'=IF(ISERROR(B{rr}),"CHECK",IF({test.format(r=rr)},"OK","CHECK"))')
nC = 3 + len(chk)
ck.cell(nC + 1, 1, "All checks").font = B
ck.cell(nC + 1, 3, f'=IF(COUNTIF(C3:C{nC - 1},"OK")={len(chk)},"OK","CHECK")').font = B
defname("All_Checks", ck, "C", nC + 1)
WR = nC + 3
ck.cell(WR, 1, "Plausibility warnings (outside All checks: a WARN flags a case worth a look, not an error)").font = SEC
warn = [("CY2027 EPS growth between -5% and +20%", f"={cell(EG, 'CY27')}", "AND(B{r}>=-0.05,B{r}<=0.2)"),
        ("EBIT margin between 5% and 20% in every period", f"=SUMPRODUCT(--(({RNG(MG, 0)}<0.05)+({RNG(MG, 0)}>0.2)>0))", "B{r}=0"),
        ("Exit multiple implies perpetual growth between -2% and +4%", f"=Valuation!B{VV['gexit']}", "AND(B{r}>-0.02,B{r}<0.04)"),
        ("Dec-quarter working-capital release (implied by the FCF guide) between 0 and 800", f"={DQ(WC)}", "AND(B{r}>=0,B{r}<=800)"),
        ("Leverage at Dec 2027 within 0.3x of management's ~3.0x", "=Lev_CY27-Lev_CY27_Guide", "ABS(B{r})<=0.3"),
        ("Modelled Sep leverage (LTM EBITDA + SBC input) within 0.05x of the reported 3.76x (tests the SBC input)", f"={cell(LV, 'SepQ')}-Lev_Sep", "ABS(B{r})<=0.05")]
for i, (t, f, test) in enumerate(warn):
    rr = WR + 1 + i; ck.cell(rr, 1, t); ck.cell(rr, 2, f).number_format = "0.000000"
    ck.cell(rr, 3, f'=IF(ISERROR(B{rr}),"WARN",IF({test.format(r=rr)},"OK","WARN"))')
ck.conditional_formatting.add(f"C3:C{WR + len(warn)}", CellIsRule(operator="equal", formula=['"OK"'], fill=PatternFill("solid", fgColor="E3F1E8")))
ck.conditional_formatting.add(f"C3:C{WR + len(warn)}", CellIsRule(operator="equal", formula=['"CHECK"'], fill=PatternFill("solid", fgColor="F7E3E1")))
ck.conditional_formatting.add(f"C3:C{WR + len(warn)}", CellIsRule(operator="equal", formula=['"WARN"'], fill=PatternFill("solid", fgColor="FCF1D8")))
for ws in wb.worksheets: ws.sheet_view.showGridLines = False
wb.calculation.fullCalcOnLoad = True
wb.save(sys.argv[1]); print("saved", sys.argv[1], "checks", len(chk))
