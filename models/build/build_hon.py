"""Honeywell Technologies (NASDAQ: HON) post-separation sum-of-the-parts, with a DCF cross-check and the Quantinuum stake.
Builds Honeywell_SOTP.xlsx with live formulas.  v2: run-rate base after the Q3 2026 portfolio changes, NTM-consistent
peers, reported-basis Q4 cash flow, Blume-adjusted betas throughout, normalised terminal year, bisection solver.
Run: python3 build_hon.py <out.xlsx> [json-overrides or -] [pasted.json]
"""
import sys, json, datetime as dt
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
PCT = "0.00%"; PCT1 = "0.0%"; NUM = "#,##0;(#,##0);–"; NUM1 = "#,##0.0;(#,##0.0);–"; DOL = '"US$"0.00'; X = '0.0"x"'; DT = "dd-mmm-yyyy"

wb = Workbook()
def defname(n, ws, col, row): wb.defined_names[n] = DefinedName(n, attr_text=f"'{ws.title}'!${col}${row}")
def header(ws, row, vals, start=1):
    for i, v in enumerate(vals):
        c = ws.cell(row, start + i, v); c.font = H; c.fill = HF; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
def mark(c): c.font = INP; c.fill = INF

cv = wb.active; cv.title = "Cover"
ip = wb.create_sheet("Inputs")
for cc, w in zip("ABCD", (60, 14, 8, 130)): ip.column_dimensions[cc].width = w
header(ip, 1, ["Input", "Value", "Unit", "Source or rationale   (V = verified in the named document; A = analyst assumption, with rationale; S = model switch; F = formula; [S] = read only in summary form)"])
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

RL = "Q3 2026 earnings release (22 Oct 2026, SEC Ex.99.1)"; TQ = "Q3 2026 Form 10-Q (filed 22 Oct 2026)"; LS = "LSEG Workspace, prices of 27 Nov 2026"
MS = "MarketScreener valuation page, 27 Nov 2026 [S: figures read from a page summary, not verbatim]"
SEGS = [("BA", "Building Automation"), ("PAT", "Process Automation and Technology"), ("IA", "Industrial Automation")]
sec("Dates and market")
inp("BS_Date", "Balance sheet date", dt.date(2026, 9, 30), "date", f"V: {RL}.", DT)
inp("Val_Date", "Valuation date", dt.date(2026, 11, 27), "date", "S: Friday 27 Nov 2026, the date of the LSEG prices and capital structure (US half-day session).", DT)
inp("FY0", "Current fiscal year (December year end)", 2026, "FY", "Structural: the forecast columns are fixed at FY2026-FY2031.")
inp("Price", "Share price", 228.48, "US$", f"V: {LS}, last trade. The website re-runs on the latest close.", DOL)
inp("Shares", "Diluted shares", 319.2, "m", f"V: {RL}: Q3 2026 weighted average assuming dilution (basic 317.5m; 10-Q cover 317.36m outstanding; FY26 EPS guidance on ~319.4m).", NUM1)
inp("Consensus_TP", "Consensus 12-month target price", 259.45, "US$", f"V: {LS}, mean broker target.", DOL)
inp("HON_MktCap", "Market capitalisation", 72510, "US$m", f"V: {LS}.", NUM)
inp("HON_EV", "Enterprise value (LSEG)", 83154, "US$m", f"V: {LS}.", NUM)
inp("HON_NTM_LSEG", "LSEG NTM EV / EBITDA", 16.14, "x", f"V: {LS} (FY1 18.68x).", "0.00")
sec("Reported totals used by the checks (US$m)")
inp("Rep_S9", "9M 2026 segment net sales", 14994, "US$m", f"V: {RL}, segment table.", NUM)
inp("Rep_S9tot", "9M 2026 total net sales (segments + Quantinuum)", 15004, "US$m", f"V: {RL}.", NUM)
inp("Rep_P9", "9M 2026 segment profit after Corporate", 2991, "US$m", f"V: {RL}.", NUM)
inp("Rep_S3", "Q3 2026 segment net sales", 4994, "US$m", f"V: {RL}.", NUM)
inp("Rep_P3", "Q3 2026 segment profit after Corporate", 1062, "US$m", f"V: {RL}.", NUM)
inp("Rep_Debt", "Total debt, 30 Sep 2026 (2,424 + 3,783 + 10,386)", 16593, "US$m", f"V: {RL}, balance sheet; LSEG total debt 16,593.", NUM)
inp("Rep_CashInv", "Cash and short-term investments (5,694 + 492)", 6186, "US$m", f"V: {RL}.", NUM)
sec("Segment results, 9 months to 30 Sep 2026 and Q3 2026 (US$m)")
DATA = {"BA": (5904, 1584, 2020, 546), "PAT": (5051, 1142, 1859, 412), "IA": (4039, 703, 1115, 205)}
for k, nm in SEGS:
    s9, p9, s3, p3 = DATA[k]
    inp(f"S9_{k}", f"{nm}: 9M net sales", s9, "US$m", f"V: {RL}, segment table.", NUM)
    inp(f"P9_{k}", f"{nm}: 9M segment profit", p9, "US$m", f"V: {RL}.", NUM)
    inp(f"S3_{k}", f"{nm}: Q3 net sales", s3, "US$m", f"V: {RL}.", NUM)
    inp(f"P3_{k}", f"{nm}: Q3 segment profit", p3, "US$m", f"V: {RL}.", NUM)
inp("P9_Corp", "Corporate and All Other: 9M segment profit", -438, "US$m", f"V: {RL}.", NUM)
inp("P3_Corp", "Corporate and All Other: Q3 segment profit", -101, "US$m", f"V: {RL}.", NUM)
inp("S9_QNT", "Quantinuum sales consolidated before the IPO (9M)", 10, "US$m", f"V: {RL}. Total 9M net sales 15,004 = segments 14,994 + Quantinuum 10.", NUM)
sec("Portfolio changes in Q3 2026 and the run-rate base")
inp("IA_Divest", "Industrial Automation: Q3 sales growth from divestitures", -0.27, "%", f"V: {RL}, growth reconciliation: IA reported (23)% = divestitures (27)% + organic 4%. The divested businesses are Warehouse and Workflow Solutions and Productivity Solutions and Services (named in the release); cash proceeds from business sales 1,448 in Q3.", PCT1)
inp("PAT_Acq", "Process Automation and Technology: Q3 sales growth from acquisitions", 0.08, "%", f"V: {RL}: PA&T reported 16% = acquisitions 8% + organic 8%; the release cites dilution from 'the acquisition of Johnson Matthey's Catalyst Technologies business' (cash paid for acquisitions 1,743 in Q3).", PCT1)
inp("Org_BA", "Q3 organic growth: Building Automation", 0.08, "%", f"V: {RL}.", PCT1)
inp("Org_PAT", "Q3 organic growth: Process Automation and Technology", 0.08, "%", f"V: {RL}.", PCT1)
inp("Org_IA", "Q3 organic growth: Industrial Automation", 0.04, "%", f"V: {RL}.", PCT1)
inp("FY25_Sales", "FY2025 sales, ex-spin basis", 19915, "US$m", "V: Honeywell 2025 ex-spin base (adjusted sales 19,915), per SOURCES.", NUM)
inp("FY25_Prof", "FY2025 segment profit, ex-spin basis", 3507, "US$m", "V: as above (adjusted segment profit 3,507, 17.6%).", NUM)
inp("S9_25", "9M 2025 total net sales", 14703, "US$m", f"V: {RL}, comparative.", NUM)
inp("S3_25", "Q3 2025 total net sales", 4929, "US$m", f"V: {RL}, comparative.", NUM)
inp("P9_25", "9M 2025 segment profit after Corporate", 2563, "US$m", f"V: {RL}, comparative.", NUM)
inp("P3_25", "Q3 2025 segment profit after Corporate", 866, "US$m", f"V: {RL}, comparative.", NUM)
inp("H2_Share", "Second-half share of a full year's sales (FY2025)", "=(S3_25+FY25_Sales-S9_25)/FY25_Sales", "%", "F: H2 FY25 (Q3 4,929 + Q4 5,212) / 19,915 = 50.9%. The 9M comparatives and the ex-spin full year may differ slightly in scope (disclosed); the tornado tests +/-1 point.", PCT1, formula=True)
inp("H2_MarginF", "Full-year margin / H2 margin (FY2025)", "=(FY25_Prof/FY25_Sales)/((P3_25+FY25_Prof-P9_25)/(S3_25+FY25_Sales-S9_25))", "x", "F: H2 margins run above the full year (Q4 is the peak); the run-rate margin is scaled by this factor. Basis: the FY25 ex-spin adjusted segment profit (3,507) and the release's FY25 comparatives (2,563 / 866) are both segment profit after Corporate as Honeywell defines it; small scope differences from the spin restatement are possible and are covered by the H2-share tornado.", "0.000", formula=True)
sec("FY2026 guidance and cash flow")
inp("Sales_Lo", "FY26 sales guidance, low", 20000, "US$m", f"V: {RL}, Table 3: $20.0B-$20.1B (previously $19.8B-$20.0B).", NUM)
inp("Sales_Hi", "FY26 sales guidance, high", 20100, "US$m", "V: as above.", NUM)
inp("Margin_FY26", "FY26 segment margin guidance (after Corporate)", 0.205, "%", f"V: {RL}: '~20.5%'. Defined 'on an overall Honeywell Technologies basis, as segment profit divided by net sales', so it includes Corporate and All Other.", PCT1)
inp("FCF_FY26", "FY26 free cash flow guidance (adjusted)", 2100, "US$m", f"V: {RL}: '~$2.1B' (previously ~$2.0B); adds back separation payments and Quantinuum cash flows.", NUM)
inp("OCF_FY26", "FY26 operating cash flow guidance", 2100, "US$m", f"V: {RL}: '~$2.1B', unchanged. Reported basis (after separation payments).", NUM)
inp("Capex_FY26", "FY26 capex guidance", 600, "US$m", f"V/[S]: {RL}, FCF outlook reconciliation: capex ~(0.6)bn, separation payments ~0.5bn, Quantinuum ~0.1bn.", NUM)
inp("Sep_FY26", "FY26 separation payments (guided)", 500, "US$m", "V/[S]: as above.", NUM)
inp("QNTcf_FY26", "FY26 Quantinuum cash flows (guided add-back)", 100, "US$m", "V/[S]: as above.", NUM)
inp("OCF_9M", "9M operating cash flow, continuing operations", 932, "US$m", f"V: {RL} and {TQ}, cash flow statement (Q3 607).", NUM)
inp("Capex_9M", "9M capex", 369, "US$m", f"V: {RL}, cash flow statement (Q3 77).", NUM)
inp("NetInt_9M", "9M net interest (interest and other financial charges 579 less interest income 207)", 372, "US$m", f"V: {RL}.", NUM)
inp("WC_9M", "9M FY26 working-capital and income-tax outflow", 438, "US$m", f"V: {TQ}, cash flow statement: receivables (546), inventories (50), other current assets (206), payables 44, accrued liabilities 567, income taxes (247): net (438).", NUM)
inp("EPS_Mid", "FY26 adjusted EPS guidance midpoint ($8.40-8.45)", 8.425, "US$", f"V: {RL}.", DOL)
inp("Shares_Guide", "Weighted shares behind the FY26 EPS guidance", 319.4, "m", f"V: {RL}.", NUM1)
inp("DCF_Band", "Band within which the Cover calls the DCF 'in line with' the price", 0.05, "%", "S: +/-5%.", PCT1)
inp("Pension_9M", "9M pension ongoing income (outside segment profit)", 263, "US$m", f"V: {RL}.", NUM)
inp("Corp_Q4", "Q4 Corporate and All Other cost", "=P3_Corp", "US$m", "A: held at the Q3 run-rate (9M averaged -146 a quarter including separation items).", NUM, formula=True)
sec("Forecast drivers, FY2027-FY2031")
G = {"BA": (0.060, 0.285, "A: Q3 organic growth 8%; peers JCI and TT guide mid to high single digit organic growth; 6% a year."),
     "PAT": (0.050, 0.235, "A: Q3 organic growth 8% (the further 8% was the Johnson Matthey Catalyst Technologies acquisition); project-heavy, so 5% a year. Margin recovers toward the 9M FY25 level of 23.4% as acquisition dilution fades."),
     "IA": (0.030, 0.200, "A: Q3 organic growth 4% for the businesses kept after the WWS and PSS sales; 3% a year. Margin rises from the H2 run-rate on mix after the lower-margin businesses left.")}
for k, nm in SEGS:
    g, m, note = G[k]
    inp(f"G_{k}", f"{nm}: sales growth a year", g, "%", note, PCT1)
    inp(f"M31_{k}", f"{nm}: FY2031 segment margin", m, "%", "A: reached in a straight line from the H2 FY26 run-rate margin (Segments, run-rate block).", PCT1)
inp("Corp_Pct", "Corporate and All Other cost, % of sales after FY26", 0.020, "%", "A: FY26 is about 2.7% including separation costs; a standalone run-rate of ~2% after stranded costs are removed.", PCT1)
inp("Restr_27", "Restructuring cash outside segment profit, FY27", 150, "US$m", "A: Honeywell reports repositioning outside segment profit every year; for the smaller post-separation company 150 in FY27 as stranded costs are removed.", NUM)
inp("Restr_28", "Restructuring cash, FY28", 100, "US$m", "A: tapering.", NUM)
inp("Restr_On", "Restructuring cash, FY29 onward and in the terminal year", 50, "US$m", "A: an ongoing level.", NUM)
inp("DA_Pct", "D&A inside segment profit, % of sales", "=(Dep_9M*4/3+AmortOther_Q3*4)/(Sales_Lo/2+Sales_Hi/2)", "%", "F: depreciation (9M 215, V) annualised plus amortization other than acquired intangibles (Q3 186 - 131 = 55, V) x4. Acquired-intangible amortization is excluded from segment profit, so it is not added back.", PCT, formula=True)
inp("Dep_9M", "Depreciation, 9M", 215, "US$m", f"V: {RL}.", NUM)
inp("AmortOther_Q3", "Amortization other than acquired intangibles, Q3", 55, "US$m", f"V: {RL}: amortization 186 less acquired-intangible amortization 131.", NUM)
inp("Capex_Pct", "Capex, % of sales", "=Capex_9M/(S9_BA+S9_PAT+S9_IA+S9_QNT)", "%", "F: 9M run-rate. The terminal year uses the higher of capex and D&A.", PCT, formula=True)
inp("NWC_Pct", "Working capital, % of incremental sales", 0.15, "%", "A: industrial automation peers run trade working capital near 15% of sales.", PCT1)
inp("Tax_Rate", "Cash tax rate on EBITA", 0.20, "%", "A: Honeywell's adjusted effective rate has run near 20%; not stated in the release.", PCT1)
sec("Trading multiples (NTM EV / EBITDA)")
PEERS = [("JCI", "Johnson Controls", 15.42, 1.30, 82320, 91017), ("TT", "Trane Technologies", 16.52, 1.17, 88900, 91913),
         ("EMR", "Emerson", 16.05, 1.19, 89030, 99417), ("ROK", "Rockwell Automation", 18.18, 1.52, 43270, 46121)]
for t, nm, m, b, mc, ev in PEERS:
    inp(f"M_{t}", f"{nm}: NTM EV / EBITDA", m, "x", f"V: {LS}.", "0.00")
inp("M_ABB_FY1", "ABB: FY1 (FY2026) EV / EBITDA", 17.06, "x", f"V: {LS}. FY1 is calendar 2026, so with one month left it is close to trailing, not NTM.", "0.00")
inp("ABB_26", "ABB: consensus FY2026 EV/EBITDA", 16.3, "x", f"A: {MS}.", "0.00")
inp("ABB_27", "ABB: consensus FY2027 EV/EBITDA", 14.2, "x", f"A: {MS}.", "0.00")
inp("ABB_Step", "ABB: FY2027 / FY2026 EV/EBITDA", "=ABB_27/ABB_26", "x", "F: used only as a ratio, to roll LSEG's FY1 onto an NTM basis.", "0.000", formula=True)
inp("M_ABB", "ABB: NTM EV / EBITDA (derived)", "=M_ABB_FY1*(NTM_W+(1-NTM_W)*ABB_Step)", "x", "F: LSEG FY1 weighted with FY2027 for the eleven months of the NTM window that fall in 2027.", "0.00", formula=True)
inp("IA_Mult", "Industrial Automation multiple (1 the lower of its peer low and the PAT multiple, 2 peer average)", 1, "#", "S: IA has the lowest growth (3%) and margin (~18%) of the three segments, so the base caps it at the lower of its peer low (Emerson 16.05x) and the Process Automation and Technology multiple; the peer average is a tornado case.")
inp("Mult_Adj", "Multiple premium / (discount) applied to every segment", 0.0, "%", "S: 0 in the base case; the sensitivity grid moves it.", PCT1)
inp("NTM_W", "NTM weighting: share of the next twelve months falling in FY2026", "=MIN(1,MAX(0,(DATE(FY0,12,31)-Val_Date)/365))", "%", "F.", PCT1, formula=True)
sec("Wider peer panel (cross-check of the blended multiple only; not used in the SOTP)")
for t, nm, a, b_ in [("SU", "Schneider Electric", 14.2, 12.2), ("CARR", "Carrier", 12.0, 11.2), ("AME", "AMETEK", 21.4, 17.8)]:
    inp(f"X26_{t}", f"{nm}: FY2026 EV / EBITDA", a, "x", f"A: {MS}.", "0.00")
    inp(f"X27_{t}", f"{nm}: FY2027 EV / EBITDA", b_, "x", f"A: {MS}.", "0.00")
sec("Quantinuum stake")
inp("QNT_Price", "Quantinuum share price", 34.02, "US$", "V: AAII, 1:00pm CST 27 Nov 2026 (the US half-day session closed at 12:00pm CST, so this is in effect the close; prior close $32.49). The website refreshes it daily.", DOL)
inp("QNT_Lo", "Quantinuum low case price (sensitivity)", 20.0, "US$", "A: about 40% below the market price.", DOL)
inp("QNT_IPO", "Quantinuum IPO price (4 Jun 2026)", 60.0, "US$", "V: Reuters via BusinessDay, 4 Jun 2026.", DOL)
inp("QNT_Shares", "Quantinuum shares outstanding", 265.82, "m", "V: stockanalysis.com (checked 14 Nov 2026).", NUM1)
inp("EqMeth_BV", "Equity-method investments, 30 Sep 2026", 7273, "US$m", f"V: {RL}, balance sheet (Dec 2025: 195).", NUM)
inp("QNT_BV", "Of which Quantinuum carrying value", 7113, "US$m", f"V: {TQ}, Note 2: 'the carrying amount of the Company's equity method investment in Quantinuum Inc. ... was $7,113 million'.", NUM)
inp("EqMeth_Other", "Other equity-method investments", "=EqMeth_BV-QNT_BV", "US$m", "F: 160 (Dec 2025 balance 195).", NUM, formula=True)
inp("QNT_EqLoss", "Equity-method loss from Quantinuum since the IPO (9M)", 412, "US$m", f"V: {RL}: 9M (412), Q3 (147). The June-only loss of 265 is large against Q3's 147, consistent with IPO-related charges in the first month; the 10-Q note was read only in summary form.", NUM)
inp("QNT_FV", "Fair value per share at deconsolidation", "=QNT_IPO", "US$", "A: the IPO price. If fair value had been 10% higher (a first-day pop), the derived stake would be 42.9%, more than 5 points below Reuters' 48.1% voting share; at the IPO price it is 47.2%, so the IPO price is the better-supported basis.", DOL, formula=True)
inp("QNT_Held", "Quantinuum shares held by Honeywell (derived)", "=(QNT_BV+QNT_EqLoss)/QNT_FV", "m", "F: fair value on deconsolidation, reduced by equity losses. Honeywell does not disclose the count in the release.", NUM1, formula=True)
inp("QNT_Pct", "Implied economic stake", "=QNT_Held/QNT_Shares", "%", "F.", PCT1, formula=True)
inp("QNT_Reuters", "Reuters: Honeywell's share of voting power after the IPO", 0.481, "%", "V: Reuters via BusinessDay, 4 Jun 2026. Voting power can differ from the economic stake (share classes), so the check allows 2 points.", PCT1)
inp("QNT_Gain", "Pre-tax gain on deconsolidation", 6629, "US$m", f"V: {RL}.", NUM)
inp("QNT_TaxOnGain", "Tax expense on that gain", 1572, "US$m", f"V/[S]: {RL}, footnote: gain of $5,057 million 'net of tax expense of $1,572 million'.", NUM)
inp("QNT_TaxRate", "Tax rate on a sale of the stake", "=QNT_TaxOnGain/QNT_Gain", "%", "F: rate implied by the deconsolidation gain.", PCT1, formula=True)
inp("QNT_Basis", "Tax basis proxy", "=QNT_Held*QNT_FV-QNT_Gain", "US$m", "A: fair value at deconsolidation less the gain, i.e. the book value before. The true tax basis is not disclosed; a lower basis raises the tax on a sale.", NUM, formula=True)
inp("QNT_Disc", "Holding discount on the stake", 0.0, "%", "A: a listed, liquid stake that Honeywell can monetise; the tornado tests 20%.", PCT1)
sec("Net debt and other claims at 30 Sep 2026 (US$m)")
inp("CP", "Commercial paper and other short-term borrowings", 2424, "US$m", f"V: {RL}.", NUM)
inp("LTD_Cur", "Current maturities of long-term debt", 3783, "US$m", f"V: {RL}.", NUM)
inp("LTD", "Long-term debt", 10386, "US$m", f"V: {RL}.", NUM)
inp("Cash", "Cash and cash equivalents", 5694, "US$m", f"V: {RL}.", NUM)
inp("STI", "Short-term investments", 492, "US$m", f"V: {RL}.", NUM)
inp("Net_Debt", "Net debt", "=CP+LTD_Cur+LTD-Cash-STI", "US$m", "F.", NUM, formula=True)
inp("NCI", "Noncontrolling interest", 237, "US$m", f"V: {TQ}, balance sheet (Dec 2025 1,126 before Quantinuum was deconsolidated). Deducted at book.", NUM)
inp("OPEB", "Postretirement obligations other than pensions", 80, "US$m", f"V: {TQ}, balance sheet. Deducted.", NUM)
inp("LTR", "Long-term receivables and other investments", 1114, "US$m", f"V: {TQ}, balance sheet (Dec 2025 1,113). Composition not disclosed in what was read; excluded in the base (switch below).", NUM)
inp("Incl_LTR", "Add long-term receivables and other investments (1 yes, 0 no)", 0, "#", "S: 0. Adding them would raise value by about US$3.5 a share.")
inp("Env_Res", "Environmental reserves", 800, "US$m", "V/A: Honeywell IR note 'Legacy liability simplification' (1 Oct 2025): 'total environmental reserves of $0.8 billion' at 30 Jun 2025; the Resideo indemnity was terminated in Jul 2025, so Honeywell keeps them. A: held at that level and assumed to stay with Honeywell Technologies after the spins. Deducted pre-tax (conservative); the tornado tests 400 and 1,200.", NUM)
inp("Asb_Res", "Asbestos liabilities", 0, "US$m", "V: FY2025 10-K: 'On September 29, 2025, we permanently divested our legacy Bendix asbestos liabilities and certain non-Bendix asbestos liabilities' (US$1.4bn cash contributed, US$1.5bn of liabilities derecognised). Any residual non-Bendix amount was not disclosed in what was read: 0.", NUM)
inp("Pension_Note", "Pension surplus (not added)", 0, "US$m", f"A: the funded status was not in the documents read. Pension ongoing income of 263 in 9M (V, {RL}) points to a surplus; it is excluded, which is conservative. As an indication, capitalising the annualised income (351) at Pension_Mult would add about US$9 a share after tax (the figure quoted on the Cover).", NUM)
inp("Pension_Mult", "Indicative multiple on annualised pension income (Cover indication only; not in the value)", 10, "x", "A: an indication only, used in a single Cover sentence; it does not enter any valuation.", "0.0")
sec("Discount rate (DCF cross-check). Framework: Harris-Pringle levering (constant leverage, debt beta, no tax in the beta), with the interest tax shield in the WACC")
inp("Rf", "Risk-free rate (US 10-year Treasury)", 0.041, "%", "A: ~4.1% in late Nov 2026 (US Treasury par yield curve); not in the LSEG pull.", PCT)
inp("ERP", "Equity risk premium", 0.050, "%", "A: US practitioner range 4.5-5.5%.", PCT)
inp("Beta_D", "Debt beta", 0.05, "x", "A: A-rated industrial debt (expected debt return Rf + 0.25%).", "0.00")
inp("Blume_W", "Weight on the raw beta (Blume adjustment)", 0.67, "x", "S: 0.67 is the standard Blume / Bloomberg adjusted-beta weight, applied to every company alike; 1 uses raw betas.", "0.00")
BPEERS = [("JCI", 1.30, 82320, 91017, LS), ("TT", 1.17, 88900, 91913, LS), ("EMR", 1.19, 89030, 99417, LS), ("ROK", 1.52, 43270, 46121, LS),
          ("SU", 1.20, 129490, 146050, "stockanalysis.com, 27 Nov 2026 (EUR; only the ratio matters)"), ("CARR", 1.29, 43880, 54400, "stockanalysis.com, prices of 30 Oct 2026"),
          ("AME", 0.96, 55610, 57430, "stockanalysis.com, prices of 26 Oct 2026")]
for t, b, mc, ev, src in BPEERS:
    inp(f"BR_{t}", f"{t}: 5-year raw beta", b, "x", f"V: {src}.", "0.00")
    inp(f"MC_{t}", f"{t}: market cap", mc, "m", f"V: {src}.", NUM)
    inp(f"EV_{t}", f"{t}: EV", ev, "m", f"V: {src}.", NUM)
    inp(f"BA_{t}", f"{t}: asset beta (Blume-adjusted, un-levered)", f"=((Blume_W*BR_{t}+1-Blume_W)*MC_{t}+Beta_D*(EV_{t}-MC_{t}))/EV_{t}", "x", "F: market-value weights.", "0.000", formula=True)
inp("Beta_HON_Raw", "Honeywell 5-year raw beta", 0.78, "x", f"V: {LS}. Spans the Solstice and Aerospace spin-offs and the Quantinuum IPO.", "0.00")
inp("Gearing", "Gearing: net debt / (net debt + market cap)", "=Net_Debt/(Net_Debt+HON_MktCap)", "%", "F: today's market gearing.", PCT1, formula=True)
inp("Beta_Method", "Beta (1 peer asset beta re-levered, 2 Honeywell raw, 3 Honeywell Blume-adjusted)", 1, "#", "S: Honeywell's own beta spans two spin-offs and the Quantinuum IPO, so the base uses seven listed automation and building peers, all Blume-adjusted; the tornado and football field show 2 and 3.")
inp("BetaA_Peer", "Average peer asset beta (7 peers)", "=AVERAGE(" + ",".join(f"BA_{t}" for t, *_ in BPEERS) + ")", "x", "F.", "0.000", formula=True)
inp("Beta", "Equity beta used", "=CHOOSE(Beta_Method,BetaA_Peer+(BetaA_Peer-Beta_D)*Gearing/(1-Gearing),Beta_HON_Raw,Blume_W*Beta_HON_Raw+1-Blume_W)", "x", "F.", "0.000", formula=True)
inp("Ke", "Cost of equity", "=Rf+Beta*ERP", "%", "F: CAPM.", PCT, formula=True)
inp("Kd_Spread", "Credit spread over the risk-free rate", 0.009, "%", "A: ~90bp for an A-rated issuer. The promised yield is used for the tax shield; the expected return (debt beta) for levering. The gap is the expected default loss.", PCT)
inp("Kd", "Pre-tax cost of debt (promised yield)", "=Rf+Kd_Spread", "%", "F.", PCT, formula=True)
inp("Tax_Shield", "Tax rate on interest", 0.21, "%", "A: US federal statutory rate (21%), ignoring state taxes and foreign rates.", PCT1)
inp("WACC", "WACC", "=(1-Gearing)*Ke+Gearing*Kd*(1-Tax_Shield)", "%", "F.", PCT, formula=True)
inp("TV_g", "Perpetual growth after FY2031", 0.030, "%", "A: nominal growth near US nominal GDP; automation demand supports the top of a 2.5-3.5% range.", PCT1)
inp("Div_Paid", "Dividend per share with an ex-date between 30 Sep and the valuation date", 0.70, "US$", f"V/A: {TQ}: cash dividends per share paid in Q3 2026 US$0.70 (post the 1-for-2 reverse split of 29 Jun 2026). A: the Q4 dividend at the same rate went ex in mid-November, as Honeywell's Q4 dividend usually does; the declaration was not in the documents read. Reconciliation (A, read in the 10-Q equity statement but not recorded in SOURCES.md): dividends charged to retained earnings in Q3 of about 226 are close to 0.70 x the 317m shares outstanding (222); cash paid of 240 also includes timing of the pre-split payment.", DOL)
inp("DPS_12m", "Dividends per share expected over the next 12 months", "=4*Div_Paid", "US$", "F: four quarters at the current rate.", DOL, formula=True)
ip.freeze_panes = "B2"

# ======================================================================= Segments (annual)
Y0, Y1 = 2026, 2031; C0 = 3
def col(y): return L(C0 + (y - Y0))
FC, LC = col(Y0), col(Y1)
sg = wb.create_sheet("Segments")
sg.column_dimensions["A"].width = 58; sg.column_dimensions["B"].width = 4
sg["A1"] = "Segment build, US$m (December year end; FY2026 = 9M actual + Q4 implied by guidance; FY2027 grows from the H2 FY26 run-rate)"; sg["A1"].font = T
labels = ["FY"]
for k, nm in SEGS: labels += [f"{nm}: sales", f"{nm}: segment margin", f"{nm}: segment profit", f"{nm}: EBITDA", ""]
labels += ["Corporate and All Other (profit)", "Total net sales", "Segment profit after Corporate", "Segment margin after Corporate", "D&A inside segment profit", "EBITDA", "",
           "Capex", "Increase in working capital", "Cash tax on EBITA less restructuring", "Restructuring cash outside segment profit", "Unlevered free cash flow", "Discount period (years from 30 Sep 2026, mid-period)", "Discount factor", "PV of free cash flow"]
RW = {}
for i, t in enumerate(labels):
    rr = 2 + i; sg.cell(rr, 1, t)
    if t: RW[t] = rr
# run-rate block below
RR0 = 2 + len(labels) + 2
sg.cell(RR0, 1, "Run-rate base: H2 FY26 (Q3 actual + Q4 implied), grossed up for seasonality, after the WWS / PSS sales and the Johnson Matthey Catalyst Technologies acquisition").font = SEC
header(sg, RR0 + 1, ["Segment", "", "H2 FY26 sales", "H2 FY26 profit", "Run-rate sales (H2 / H2 share)", "Run-rate margin (H2 x seasonality factor)", "Run-rate EBITDA", "9M sales annualised", "Run-rate vs 9M annualised"])
Q4S = "(Sales_Lo/2+Sales_Hi/2-S9_BA-S9_PAT-S9_IA-S9_QNT)"
Q4P = "(Margin_FY26*(Sales_Lo/2+Sales_Hi/2)-(P9_BA+P9_PAT+P9_IA+P9_Corp)-Corp_Q4)"
PF = {}
for i, (k, nm) in enumerate(SEGS):
    rr = RR0 + 2 + i; PF[k] = rr
    sg.cell(rr, 1, nm)
    sg.cell(rr, 3, f"=S3_{k}+{Q4S}*S3_{k}/(S3_BA+S3_PAT+S3_IA)")
    sg.cell(rr, 4, f"=P3_{k}+{Q4P}*P3_{k}/(P3_BA+P3_PAT+P3_IA)")
    sg.cell(rr, 5, f"=C{rr}/H2_Share"); sg.cell(rr, 6, f"=D{rr}/C{rr}*H2_MarginF"); sg.cell(rr, 7, f"=E{rr}*F{rr}+DA_Pct*E{rr}")
    sg.cell(rr, 8, f"=S9_{k}*4/3"); sg.cell(rr, 9, f"=E{rr}/H{rr}-1")
    for cc_, f in ((3, NUM), (4, NUM), (5, NUM), (6, PCT1), (7, NUM), (8, NUM), (9, PCT1)): sg.cell(rr, cc_).number_format = f
RPC = RR0 + 5
sg.cell(RPC, 1, "Corporate and All Other (H2 x 2; not seasonal)"); sg.cell(RPC, 4, "=P3_Corp+Corp_Q4"); sg.cell(RPC, 7, f"=D{RPC}*2"); sg.cell(RPC, 4).number_format = NUM; sg.cell(RPC, 7).number_format = NUM
RPT = RR0 + 6
sg.cell(RPT, 1, "Total run-rate").font = B
sg.cell(RPT, 5, f"=SUM(E{RR0 + 2}:E{RR0 + 4})").number_format = NUM; sg.cell(RPT, 7, f"=SUM(G{RR0 + 2}:G{RPC})").number_format = NUM
sg.cell(RPT + 1, 1, "IA falls against its 9M average because the divested businesses were in H1; PA&T rises because the acquisition was in Q3 only. FY2027 grows from these run-rates.").font = I
for j in range(Y1 - Y0 + 1):
    c = C0 + j; cl = L(c); pl = L(c - 1); y = Y0 + j
    sg.column_dimensions[cl].width = 11
    sg.cell(2, c, "=FY0" if j == 0 else f"={pl}2+1").font = H; sg.cell(2, c).fill = HF
    for k, nm in SEGS:
        rs, rm, rp, re = RW[f"{nm}: sales"], RW[f"{nm}: segment margin"], RW[f"{nm}: segment profit"], RW[f"{nm}: EBITDA"]
        if j == 0:
            sg.cell(rs, c, f"=S9_{k}+{Q4S}*S3_{k}/(S3_BA+S3_PAT+S3_IA)")
            sg.cell(rp, c, f"=P9_{k}+{Q4P}*P3_{k}/(P3_BA+P3_PAT+P3_IA)")
            sg.cell(rm, c, f"={cl}{rp}/{cl}{rs}")
        else:
            prev = f"$E${PF[k]}" if j == 1 else f"{pl}{rs}"
            sg.cell(rs, c, f"={prev}*(1+G_{k})")
            sg.cell(rm, c, f"=$F${PF[k]}+(M31_{k}-$F${PF[k]})*({cl}2-FY0)/5")
            sg.cell(rp, c, f"={cl}{rs}*{cl}{rm}")
        sg.cell(re, c, f"={cl}{rp}+DA_Pct*{cl}{rs}")
        for rr_, f in ((rs, NUM), (rm, PCT1), (rp, NUM), (re, NUM)): sg.cell(rr_, c).number_format = f
    sales = "+".join(f"{cl}{RW[nm + ': sales']}" for _, nm in SEGS)
    rc, rt = RW["Corporate and All Other (profit)"], RW["Total net sales"]
    sg.cell(rt, c, f"={sales}" + ("+S9_QNT" if j == 0 else ""))
    sg.cell(rc, c, "=P9_Corp+Corp_Q4" if j == 0 else f"=-Corp_Pct*{cl}{rt}")
    prof = "+".join(f"{cl}{RW[nm + ': segment profit']}" for _, nm in SEGS)
    rsp = RW["Segment profit after Corporate"]
    sg.cell(rsp, c, f"={prof}+{cl}{rc}")
    sg.cell(RW["Segment margin after Corporate"], c, f"={cl}{rsp}/{cl}{rt}")
    rda = RW["D&A inside segment profit"]; reb = RW["EBITDA"]
    sg.cell(rda, c, f"=DA_Pct*({cl}{rt}" + ("-S9_QNT)" if j == 0 else ")"))
    sg.cell(reb, c, f"={cl}{rsp}+{cl}{rda}")
    rcx, rnw, rtx, rrs, rfc = RW["Capex"], RW["Increase in working capital"], RW["Cash tax on EBITA less restructuring"], RW["Restructuring cash outside segment profit"], RW["Unlevered free cash flow"]
    rtp, rdf, rpv = RW["Discount period (years from 30 Sep 2026, mid-period)"], RW["Discount factor"], RW["PV of free cash flow"]
    if j == 0:  # Q4 FY26 only, reported basis, made unlevered
        sg.cell(rfc, c, "=(OCF_FY26-OCF_9M)-(Capex_FY26-Capex_9M)+NetInt_9M/3*(1-Tax_Shield)")
        sg.cell(rtp, c, "=(DATE(FY0,12,31)-BS_Date)/365/2")
    else:
        sg.cell(rcx, c, f"=Capex_Pct*{cl}{rt}")
        sg.cell(rnw, c, f"=NWC_Pct*({cl}{rt}-{'$E$' + str(RPT) if j == 1 else pl + str(rt)})")
        sg.cell(rtx, c, f"=Tax_Rate*({cl}{rsp}-{cl}{rrs})")
        sg.cell(rrs, c, {1: "=Restr_27", 2: "=Restr_28"}.get(j, "=Restr_On"))
        sg.cell(rfc, c, f"={cl}{reb}-{cl}{rcx}-{cl}{rnw}-{cl}{rtx}-{cl}{rrs}")
        sg.cell(rtp, c, f"=(DATE({cl}2,6,30)-BS_Date)/365")
    sg.cell(rdf, c, f"=(1+WACC)^-{cl}{rtp}"); sg.cell(rpv, c, f"={cl}{rfc}*{cl}{rdf}")
    for rr_ in (rc, rt, rsp, rda, reb, rcx, rnw, rtx, rrs, rfc, rpv): sg.cell(rr_, c).number_format = NUM
    sg.cell(RW["Segment margin after Corporate"], c).number_format = PCT1; sg.cell(rtp, c).number_format = "0.00"; sg.cell(rdf, c).number_format = "0.0000"
NOTE_C = C0 + Y1 - Y0 + 2
sg.cell(RW["Unlevered free cash flow"], NOTE_C, "FY2026 column = Q4 only, reported basis: (OCF guidance ~2.1bn - 9M OCF 932) - (capex ~0.6bn - 9M 369), plus after-tax Q4 net interest to make it unlevered. Q4 separation payments are a real cash cost and stay in.").font = I
sg.cell(RW["Increase in working capital"], NOTE_C, "FY2027 is measured against the run-rate sales, so the divested businesses and Quantinuum are not in the base.").font = I
sg.freeze_panes = "C3"
RNG = lambda rr: f"Segments!${FC}${rr}:${LC}${rr}"
def S(n, y): return f"Segments!${col(y)}${RW[n]}"
EBI = {nm: RW[f"{nm}: EBITDA"] for _, nm in SEGS}

# ======================================================================= SOTP
so = wb.create_sheet("SOTP")
for cc, w in zip("ABCDEFGH", (44, 14, 14, 14, 14, 14, 14, 64)): so.column_dimensions[cc].width = w
so["A1"] = "Sum of the parts at the valuation date (US$m)"; so["A1"].font = T
so["A3"] = "NTM weighting: share of the next twelve months falling in FY2026 (weighted on the run-rate)"; so["B3"] = "=NTM_W"; so["B3"].number_format = PCT1
header(so, 5, ["Segment", "NTM EBITDA", "Peer average (NTM EV/EBITDA)", "Peer low", "Peer high", "Multiple used", "EV", "Peer mapping"])
MAP = {"BA": (["JCI", "TT"], "Johnson Controls and Trane: building controls, HVAC and fire/security."),
       "PAT": (["EMR", "ABB"], "Emerson and ABB: process control, instrumentation and process technology (ABB rolled to NTM)."),
       "IA": (["ROK", "EMR"], "Rockwell and Emerson: sensing, safety and factory automation; base capped at the PAT multiple (switch IA_Mult).")}
SR = {}
for i, (k, nm) in enumerate(SEGS):
    rr = 6 + i; SR[k] = rr; ps, note = MAP[k]; ms = ",".join(f"M_{p}" for p in ps)
    so.cell(rr, 1, nm)
    so.cell(rr, 2, f"=$B$3*Segments!$G${PF[k]}+(1-$B$3)*{S(nm + ': EBITDA', 2027)}").number_format = NUM
    so.cell(rr, 3, f"=AVERAGE({ms})").number_format = X
    so.cell(rr, 4, f"=MIN({ms})").number_format = X; so.cell(rr, 5, f"=MAX({ms})").number_format = X
    so.cell(rr, 6, (f"=IF(IA_Mult=1,MIN(D{rr},C{SR['PAT']}),C{rr})*(1+Mult_Adj)" if k == "IA" else f"=C{rr}*(1+Mult_Adj)")).number_format = X
    so.cell(rr, 7, f"=B{rr}*F{rr}").number_format = NUM; so.cell(rr, 8, note).font = I
RCo = 9
so.cell(RCo, 1, "Corporate and All Other (capitalised at the blended multiple)")
so.cell(RCo, 2, f"=$B$3*Segments!$G${RPC}+(1-$B$3)*{S('Corporate and All Other (profit)', 2027)}").number_format = NUM
so.cell(RCo, 6, "=SUM(G6:G8)/SUM(B6:B8)").number_format = X; so.cell(RCo, 7, f"=B{RCo}*F{RCo}").number_format = NUM
so.cell(RCo, 4, "=SUMPRODUCT(B6:B8,D6:D8)/SUM(B6:B8)").number_format = X; so.cell(RCo, 5, "=SUMPRODUCT(B6:B8,E6:E8)/SUM(B6:B8)").number_format = X
so.cell(RCo, 8, "Run-rate Corporate includes Q3 separation costs; FY2027 uses the 2% standalone run-rate.").font = I
so.cell(10, 1, "Operating EV").font = B; so.cell(10, 2, "=SUM(B6:B9)").number_format = NUM; so.cell(10, 7, "=SUM(G6:G9)").number_format = NUM; so.cell(10, 7).font = B
so.cell(10, 6, "=G10/B10").number_format = X
x = [("qmv", "Quantinuum stake at market (shares held x price)", "=QNT_Held*QNT_Price", NUM, ""),
     ("qtx", "Less: tax on a sale above the tax basis proxy", "=-QNT_TaxRate*MAX(0,B{qmv}*(1-QNT_Disc)-QNT_Basis)", NUM, "Deferred tax was booked on the deconsolidation gain; a sale would crystallise it."),
     ("qds", "Less: holding discount", "=-B{qmv}*QNT_Disc", NUM, ""),
     ("qnet", "Quantinuum stake, net", "=B{qmv}+B{qtx}+B{qds}", NUM, ""),
     ("oth", "Other equity-method investments at book", "=EqMeth_Other", NUM, ""),
     ("ltr", "Long-term receivables and other investments (switch, 0 in the base)", "=Incl_LTR*LTR", NUM, "US$1,114m at book; composition not disclosed in what was read."),
     ("nd", "Less: net debt (30 Sep 2026)", "=-Net_Debt", NUM, ""),
     ("nci", "Less: noncontrolling interest, retiree medical and environmental reserves", "=-NCI-OPEB-Env_Res-Asb_Res", NUM, "Asbestos divested in Sep 2025; pension surplus not added (Inputs)."),
     ("cfq", "Add: free cash flow earned 30 Sep to the valuation date, less the dividend", "=Segments!C" + str(RW["Unlevered free cash flow"]) + "*(Val_Date-BS_Date)/(DATE(FY0,12,31)-BS_Date)-NetInt_9M/3*(1-Tax_Shield)*(Val_Date-BS_Date)/(DATE(FY0,12,31)-BS_Date)-Div_Paid*Shares", NUM, "Rolls the 30 Sep net debt to the valuation date on the Q4 run-rate, so the SOTP and DCF share a date."),
     ("eqv", "Equity value", "=G10+B{qnet}+B{oth}+B{ltr}+B{nd}+B{nci}+B{cfq}", NUM, ""),
     ("vps", "SOTP value per share", "=B{eqv}/Shares", DOL, "Headline value, at the valuation date."),
     ("up", "Value vs price", "=B{vps}/Price-1", PCT1, ""),
     ("tp", "12-month target price: value x (1 + Ke) less dividends paid in the year", "=B{vps}*(1+Ke)-DPS_12m", DOL, "Same convention as the other models on the site."),
     ("tpup", "Target vs price", "=B{tp}/Price-1", PCT1, ""),
     ("rating", "Rating (target vs price: BUY above +15%, SELL below -15%)", '=IF(B{tpup}>0.15,"BUY",IF(B{tpup}<-0.15,"SELL","HOLD"))', "@", "Site-wide convention. Rolling at the CAPM Ke builds in a ~10% expected return, so the bands are asymmetric on value today: BUY needs value ~5% above the price, SELL ~22% below."),
     ("tpm", "12-month target rolled at the price-implied WACC instead (alternative convention)", "=B{vps}*(1+Implied_WACC)-DPS_12m", DOL, "Shown for transparency; the rating does not use it."),
     ("qps", "Quantinuum per Honeywell share, net", "=B{qnet}/Shares", DOL, ""),
     ("exq", "Price less Quantinuum per share: what the market pays for the operations", "=Price-B{qps}", DOL, ""),
     ("imx", "Operating EV / NTM EBITDA implied by the price", "=(Price*Shares-B{qnet}-B{oth}-B{ltr}-B{nd}-B{nci}-B{cfq})/B10", X, "Compare with the blended peer multiple in F10 and its low-high range in D9:E9."),
     ("disc", "Discount of the implied multiple to the blended peer multiple", "=B{imx}/F10-1", PCT1, "Treated as a conglomerate discount only if the implied multiple is below the peer low."),
     ("lsg", "NTM EBITDA implied by LSEG's EV and multiple", "=HON_EV/HON_NTM_LSEG", NUM, "LSEG's EBITDA likely includes pension income and items Honeywell excludes from segment profit."),
     ("lsgd", "LSEG-implied vs model NTM EBITDA", "=B{lsg}/B10-1", PCT1, ""),
     ("wide", "Wider peer panel, unverified (summary-read MarketScreener): average NTM EV/EBITDA of Schneider, Carrier and AMETEK (cross-check only)", "=AVERAGE(NTM_W*X26_SU+(1-NTM_W)*X27_SU,NTM_W*X26_CARR+(1-NTM_W)*X27_CARR,NTM_W*X26_AME+(1-NTM_W)*X27_AME)", X, "MarketScreener, read in summary form; a different source from the LSEG multiples."),
     ("widev", "SOTP value per share at the wider panel's multiple (all segments)", "=(B10*B{wide}+B{qnet}+B{oth}+B{ltr}+B{nd}+B{nci}+B{cfq})/Shares", DOL, ""),
     ("widetp", "12-month target at the wider panel's multiple", "=B{widev}*(1+Ke)-DPS_12m", DOL, ""),
     ("wideup", "That target vs price", "=B{widetp}/Price-1", PCT1, "")]
XV = {k: 13 + i for i, (k, *_r) in enumerate(x)}
for i, (k, t, f, fm, n) in enumerate(x):
    rr = 13 + i; so.cell(rr, 1, t); c = so.cell(rr, 2, f.format(**XV)); c.number_format = fm; so.cell(rr, 3, n).font = I
for k in ("qnet", "eqv", "vps", "tp", "rating"): so.cell(XV[k], 1).font = B; so.cell(XV[k], 2).font = B
defname("SOTP_PS", so, "B", XV["vps"]); defname("Rating", so, "B", XV["rating"]); defname("OpEV", so, "G", 10); defname("QNT_Net", so, "B", XV["qnet"]); defname("TP_12m", so, "B", XV["tp"])
BRX = f"(SOTP!B{XV['oth']}+SOTP!B{XV['ltr']}+SOTP!B{XV['nd']}+SOTP!B{XV['nci']})"
SOTP_BR = f"({BRX}+SOTP!B{XV['cfq']})"   # bridge items rolled at Ke
BRIDGE = f"(SOTP!B{XV['qnet']}+{BRX})"

# ======================================================================= DCF
dc = wb.create_sheet("DCF")
dc.column_dimensions["A"].width = 72; dc.column_dimensions["B"].width = 16; dc.column_dimensions["C"].width = 16; dc.column_dimensions["D"].width = 16; dc.column_dimensions["E"].width = 16; dc.column_dimensions["F"].width = 70
dc["A1"] = "DCF cross-check (US$m)"; dc["A1"].font = T
header(dc, 2, ["Line", "Value", "Note"])
FCF, TPR = RNG(RW["Unlevered free cash flow"]), RNG(RW["Discount period (years from 30 Sep 2026, mid-period)"])
S31 = S("Total net sales", 2031)
TN = "((DATE(FY0+5,12,31)-BS_Date)/365)"
RT = "((Val_Date-BS_Date)/365)"
d = [("s31", "FY2031 sales", f"={S31}", NUM, ""),
     ("m31", "FY2031 EBITDA margin (after Corporate)", f"={S('EBITDA', 2031)}/{S31}", PCT, ""),
     ("cx", "Terminal capex, % of sales: the higher of capex and D&A", "=MAX(Capex_Pct,DA_Pct)", PCT, "A mature business must at least replace its asset base."),
     ("k", "Terminal cash margin before working capital: EBITDA - capex - tax on EBITA - restructuring after tax", f"=B{{m31}}-B{{cx}}-Tax_Rate*(B{{m31}}-DA_Pct)-Restr_On*(1-Tax_Rate)/B{{s31}}", PCT, "Per US$ of FY2031 sales; restructuring is tax-deductible."),
     ("fcft", "Terminal-year (FY2032) free cash flow, normalised: sales x [k (1 + g) - NWC% x g]", "=B{s31}*(B{k}*(1+TV_g)-NWC_Pct*TV_g)", NUM, "Working capital grows at g, not at the FY31 rate."),
     ("pv", "PV of free cash flow, Q4 FY26 to FY31", f"=SUMPRODUCT({FCF},(1+WACC)^(-{TPR}))", NUM, "Mid-period discounting from 30 Sep 2026."),
     ("tv", "Terminal value at 31 Dec 2031: FY32 FCF / (WACC - g)", "=B{fcft}/(WACC-TV_g)", NUM, "Mid-year convention applied below."),
     ("pvtv", "PV of terminal value", f"=B{{tv}}*(1+WACC)^(0.5-{TN})", NUM, "Discounted from the end of FY31, with a half-year uplift for mid-year flows."),
     ("ev", "Enterprise value at 30 Sep 2026", "=B{pv}+B{pvtv}", NUM, ""),
     ("tvx", "Terminal value / FY2032 EBITDA", "=B{tv}/(B{s31}*B{m31}*(1+TV_g))", X, "Against the blended peer multiple on SOTP!F10."),
     ("tvsh", "Terminal value share of EV", "=B{pvtv}/B{ev}", PCT1, ""),
     ("eq", "Equity value at 30 Sep 2026, excluding Quantinuum", f"=B{{ev}}+{BRX}", NUM, ""),
     ("v0", "Value per share at 30 Sep 2026, excluding Quantinuum", "=B{eq}/Shares", DOL, ""),
     ("vps", "DCF value per share at the valuation date", f"=B{{v0}}*(1+Ke)^{RT}-Div_Paid+QNT_Net/Shares", DOL, "Operations rolled forward at Ke, less the dividend; Quantinuum added at today's market price (not rolled)."),
     ("up", "Value vs price", "=B{vps}/Price-1", PCT1, ""),
     ("xreq", "Terminal value the price requires (undiscounted, at 31 Dec 2031)", f"=(((Price+Div_Paid-QNT_Net/Shares)/(1+Ke)^{RT})*Shares-{BRX}-B{{pv}})/(1+WACC)^(0.5-{TN})", NUM, ""),
     ("gimp", "Perpetual growth the price implies (WACC held)", "=(B{xreq}*WACC-B{s31}*B{k})/(B{xreq}+B{s31}*(B{k}-NWC_Pct))", PCT, "Closed form of TV = S31 [k (1+g) - NWC g] / (WACC - g)."),
     ("pwacc", "WACC at which the DCF equals the SOTP value (bisection below)", "", PCT, "The discount rate the peer multiples imply for these cash flows."),
     ("pdcf", "DCF value per share at that WACC (should equal the SOTP)", "", DOL, "")]
DV = {k: 3 + i for i, (k, *_r) in enumerate(d)}
def tvf(w, g): return f"Segments!{LC}{RW['Total net sales']}*(DCF!$B${DV['k']}*(1+{g})-NWC_Pct*({g}))/({w}-({g}))"
def dval(w, g="TV_g"): return f"(((SUMPRODUCT({FCF},(1+{w})^(-{TPR}))+{tvf(w, g)}*(1+{w})^(0.5-{TN})+{BRX})/Shares)*(1+Ke)^{RT}-Div_Paid+QNT_Net/Shares)"
for i, (k, t, f, fm, n) in enumerate(d):
    rr = 3 + i; dc.cell(rr, 1, t)
    c = dc.cell(rr, 2, f.format(**DV) if f else None); c.number_format = fm; dc.cell(rr, 3, n).font = I
for k in ("ev", "vps"): dc.cell(DV[k], 1).font = B; dc.cell(DV[k], 2).font = B
defname("DCF_PS", dc, "B", DV["vps"]); defname("Implied_g", dc, "B", DV["gimp"]); defname("Peer_WACC", dc, "B", DV["pwacc"])
r0 = 3 + len(d) + 2
dc.cell(r0, 1, "WACC the price implies at the base growth rate (bisection on growth + 0.01% to 50%; value falls as WACC rises)").font = SEC
header(dc, r0 + 1, ["Step", "Low", "High", "Mid", "Value at mid less price"])
NB = 45
for s_ in range(NB):
    rr = r0 + 2 + s_; dc.cell(rr, 1, s_ + 1)
    if s_ == 0: dc.cell(rr, 2, "=TV_g+0.0001"); dc.cell(rr, 3, 0.5)
    else:
        dc.cell(rr, 2, f"=IF(E{rr - 1}>0,D{rr - 1},B{rr - 1})"); dc.cell(rr, 3, f"=IF(E{rr - 1}>0,C{rr - 1},D{rr - 1})")
    dc.cell(rr, 4, f"=(B{rr}+C{rr})/2"); dc.cell(rr, 5, f"={dval(f'D{rr}')}-Price")
    for cc_ in (2, 3, 4): dc.cell(rr, cc_).number_format = "0.0000%"
    dc.cell(rr, 5).number_format = "0.000000"
RB = r0 + 2 + NB
dc.cell(RB, 1, "Result").font = B; dc.cell(RB, 2, f"=D{RB - 1}").number_format = PCT; defname("Implied_WACC", dc, "B", RB)
dc.cell(RB + 1, 1, "Residual: value at the result less the price (US$)"); dc.cell(RB + 1, 2, f"={dval('B' + str(RB))}-Price").number_format = "0.000000"
dc.cell(RB + 2, 1, "Bracket valid: value at the low end above the price and at 50% below it"); dc.cell(RB + 2, 2, f"=AND(E{r0 + 2}<>0,{dval('B' + str(r0 + 2))}>Price,{dval('0.5')}<Price)")
RES_IW = RB + 1; BRK = RB + 2
# second bisection: WACC at which DCF = SOTP
q0 = RB + 4
dc.cell(q0, 1, "WACC at which the DCF equals the SOTP value (bisection, same bracket)").font = SEC
header(dc, q0 + 1, ["Step", "Low", "High", "Mid", "Value at mid less SOTP"])
for s_ in range(NB):
    rr = q0 + 2 + s_; dc.cell(rr, 1, s_ + 1)
    if s_ == 0: dc.cell(rr, 2, "=TV_g+0.0001"); dc.cell(rr, 3, 0.5)
    else:
        dc.cell(rr, 2, f"=IF(E{rr - 1}>0,D{rr - 1},B{rr - 1})"); dc.cell(rr, 3, f"=IF(E{rr - 1}>0,C{rr - 1},D{rr - 1})")
    dc.cell(rr, 4, f"=(B{rr}+C{rr})/2"); dc.cell(rr, 5, f"={dval(f'D{rr}')}-SOTP_PS")
    for cc_ in (2, 3, 4): dc.cell(rr, cc_).number_format = "0.0000%"
QB = q0 + 2 + NB
dc.cell(DV["pwacc"], 2, f"=D{QB - 1}"); dc.cell(DV["pdcf"], 2, "=" + dval(f"B{DV['pwacc']}"))
dc.cell(QB, 1, "Bracket valid"); dc.cell(QB, 2, f"=AND({dval('B' + str(q0 + 2))}>SOTP_PS,{dval('0.5')}<SOTP_PS)")
# FCF bridge FY26 -> FY27
RBR = QB + 3
dc.cell(RBR, 1, "Bridge: FY2026 cash flow to the FY2027 forecast (US$m)").font = SEC
ebit26 = S("EBITDA", 2026); ebit27 = S("EBITDA", 2027)
br = [("b0", "FY26 free cash flow guidance (adjusted)", "=FCF_FY26"),
      ("b1", "Less: separation payments and Quantinuum cash flows added back in the adjusted figure", "=-(Sep_FY26+QNTcf_FY26)"),
      ("b2", "Equals: FY26 operating cash flow less capex, reported (guidance)", "=B{b0}+B{b1}"),
      ("b3", "Add: after-tax net interest (to unlevered)", "=NetInt_9M*4/3*(1-Tax_Shield)"),
      ("b4", "Equals: FY26 unlevered free cash flow, reported", "=B{b2}+B{b3}"),
      ("b5", "Add: separation payments and Quantinuum cash flows, which stop", "=Sep_FY26+QNTcf_FY26"),
      ("b6", "Add: EBITDA growth, FY26 to FY27 (after the portfolio changes and Corporate falling to 2%)", f"={ebit27}-{ebit26}"),
      ("b7", "Capex: FY26 guided less FY27 forecast", f"=-({S('Capex', 2027)}-Capex_FY26)"),
      ("b8", "Less: FY27 restructuring", f"=-{S('Restructuring cash outside segment profit', 2027)}"),
      ("b9", "Residual: FY26 items that do not recur (implied)", f"={S('Unlevered free cash flow', 2027)}-SUM(B{{b4}}:B{{b8}})"),
      ("b9a", "   of which: 9M FY26 working-capital and income-tax outflow that does not recur (cash flow statement)", "=WC_9M"),
      ("b9b", "   of which: not explained by the disclosures read", "=B{b9}-B{b9a}"),
      ("b10", "Equals: FY27 unlevered free cash flow (model)", "=SUM(B{b4}:B{b9})"),
      ("b11", "FY27 levered FCF / adjusted net income (cash conversion)", f"=({S('Unlevered free cash flow', 2027)}-NetInt_9M*4/3*(1-Tax_Shield))/(({S('Segment profit after Corporate', 2027)}-NetInt_9M*4/3+Pension_9M*4/3)*(1-Tax_Rate))"),
      ("b12", "FY26 adjusted FCF / adjusted net income (guidance: FCF ~2.1bn; EPS 8.425 x 319.4m)", "=FCF_FY26/(EPS_Mid*Shares_Guide)")]
BV = {k: RBR + 1 + i for i, (k, *_r) in enumerate(br)}
for i, (k, t, f) in enumerate(br):
    rr = RBR + 1 + i; dc.cell(rr, 1, t); dc.cell(rr, 2, f.format(**BV)).number_format = PCT1 if k in ("b11", "b12") else NUM
for k in ("b4", "b10"): dc.cell(BV[k], 1).font = B
dc.cell(BV["b9"], 3, "FY27 assumes working capital moves only with sales; the 9M FY26 outflow (receivables -546, inventories -50, other current assets -206, payables +44, accrued +567, income taxes -247) includes tax on the WWS / PSS gains.").font = I

# ======================================================================= Sensitivity
se = wb.create_sheet("Sensitivity")
se.column_dimensions["A"].width = 62
for cc in "BCDEFGHI": se.column_dimensions[cc].width = 13
se["A1"] = "Sensitivities (US$ per share)"; se["A1"].font = T
se.cell(3, 1, "SOTP: multiple premium/(discount) (rows) x Quantinuum price (columns)").font = SEC
QP = ["=QNT_Lo", "=(QNT_Lo+QNT_Price)/2", "=QNT_Price", "=(QNT_Price+QNT_IPO)/2", "=QNT_IPO"]
for j, q in enumerate(QP): c = se.cell(4, 2 + j, q); c.number_format = DOL
for i, a in enumerate([-0.2, -0.1, 0.0, 0.1, 0.2]):
    rr = 5 + i; se.cell(rr, 1, f"=Mult_Adj+{a}").number_format = PCT1
    for j in range(5):
        q = f"{L(2 + j)}$4"; adj = f"$A{rr}"
        se.cell(rr, 2 + j, f"=(OpEV/(1+Mult_Adj)*(1+{adj})+QNT_Held*{q}-QNT_TaxRate*MAX(0,QNT_Held*{q}*(1-QNT_Disc)-QNT_Basis)-QNT_Held*{q}*QNT_Disc+{SOTP_BR})/Shares").number_format = DOL
se.cell(10, 1, "Centre cell (row 7, column D) is the base case; column B is the low case, column F the IPO price.").font = I
se.cell(12, 1, "DCF: WACC (rows) x perpetual growth (columns); n/m where WACC is not above growth").font = SEC
for j in range(5): se.cell(13, 2 + j, f"=TV_g+({j}-2)*0.005").number_format = PCT1
for i in range(5):
    rr = 14 + i; se.cell(rr, 1, f"=WACC+({i}-2)*0.005").number_format = PCT
    for j in range(5):
        w = f"$A{rr}"; g = f"{L(2 + j)}$13"
        se.cell(rr, 2 + j, f'=IF({w}<={g}+0.0001,"n/m",{dval(w, g)})').number_format = DOL
se.cell(19, 1, "Centre cell (row 16, column D) is the base case; steps of 0.5%. Ke is held at the base for the roll-forward.").font = I
se.cell(21, 1, "Scenarios and tornado: pasted from full recalculations (run_hon.py), grey cells. Checks re-tests the Base row and an input fingerprint.").font = SEC
header(se, 22, ["Case", "SOTP value", "DCF value", "Implied growth", "SOTP change vs base", "DCF change vs base", "12-month target"])
SC = {}; R_PB = None; BETA_ROWS = []
if PASTE:
    for i, row in enumerate(PASTE["rows"]):
        rr = 23 + i; se.cell(rr, 1, row["label"])
        for j, kk in enumerate(["sotp", "dcf", "ig"]):
            c = se.cell(rr, 2 + j, row[kk]); c.font = PST; c.fill = PSF; c.number_format = [DOL, DOL, PCT][j]
        c = se.cell(rr, 7, row["tp"]); c.font = PST; c.fill = PSF; c.number_format = DOL
        if row.get("scenario"): SC[row["scenario"]] = rr
        if row.get("beta"): BETA_ROWS.append(rr)
    for i in range(len(PASTE["rows"])):
        se.cell(23 + i, 5, f"=B{23 + i}-$B${SC[2]}").number_format = '+"US$"0.00;-"US$"0.00;"US$"0.00'
        se.cell(23 + i, 6, f"=C{23 + i}-$C${SC[2]}").number_format = '+"US$"0.00;-"US$"0.00;"US$"0.00'
    R_PB = 23 + len(PASTE["rows"]) + 1
    se.cell(R_PB, 1, "Price used for the pasted runs"); c = se.cell(R_PB, 2, PASTE["price"]); c.font = PST; c.fill = PSF; c.number_format = DOL
    se.cell(R_PB + 1, 1, "Input fingerprint of the base run (sum of Inputs!B)"); c = se.cell(R_PB + 1, 2, PASTE["fp"]); c.font = PST; c.fill = PSF; c.number_format = "0.000000"
FPR = 3  # fingerprint cell lives on Checks
defname("Input_FP", ip, "F", 2)
ip["E2"] = "Input fingerprint"; ip["F2"] = "=SUMPRODUCT(--ISNUMBER(B3:B220),B3:B220)"; ip["F2"].number_format = "0.000000"

# ======================================================================= Cover
cv["A1"] = "Honeywell Technologies (NASDAQ: HON) · Post-separation sum of the parts, DCF cross-check and the Quantinuum stake"; cv["A1"].font = T
cv["A2"] = "Self-directed model by Kepler Lava. Built from Honeywell's Q3 2026 results and 10-Q (22 Oct 2026) and LSEG market data. Not investment advice."
cv["A4"] = "Thesis (live)"; cv["A4"].font = SEC
def TX(xx, f): return f'TEXT({xx},"{f}")'
imx = f"SOTP!B{XV['imx']}"
beta_lo = f"MIN(Sensitivity!C{BETA_ROWS[0]}:C{BETA_ROWS[-1]},DCF_PS)" if BETA_ROWS else "DCF_PS"
beta_hi = f"MAX(Sensitivity!C{BETA_ROWS[0]}:C{BETA_ROWS[-1]},DCF_PS)" if BETA_ROWS else "DCF_PS"
mult_sw = "(Sensitivity!D8-Sensitivity!D6)"; qnt_sw = "(Sensitivity!F7-Sensitivity!B7)"
cv["A5"] = ('="After the Aerospace and Solstice separations and the Q3 sale of WWS and PSS, Honeywell is three automation businesses plus a stake of about "&' + TX("QNT_Pct", "0%") + '&" in Quantinuum. On the H2 FY26 run-rate, valuing each segment at its closest LSEG peers gives an operating EV of US$"&' + TX("OpEV/1000", "0.0") + '&"bn ("&' + TX("SOTP!F10", "0.0") + '&"x NTM EBITDA); with Quantinuum at US$"&' + TX("QNT_Price", "0.00") + '&" (net of tax, US$"&' + TX(f"SOTP!B{XV['qps']}", "0") + '&" a share) and net debt of US$"&'
            + TX("Net_Debt/1000", "0.0") + '&"bn, the sum of the parts is US$"&' + TX("SOTP_PS", "0.00") + '&" today and US$"&' + TX("TP_12m", "0.00") + '&" in 12 months against US$"&' + TX("Price", "0.00") + '&" ("&' + TX(f"SOTP!B{XV['up']}", "+0%;-0%") + '&" today; "&' + TX(f"SOTP!B{XV['tpup']}", "+0%;-0%")
            + '&" to the 12-month target): "&Rating&". The price implies "&' + TX(imx, "0.0") + '&"x for the operations against "&' + TX("SOTP!F10", "0.0") + '&"x for the peers, "&IF(' + imx + '<SOTP!D9*(1+Mult_Adj),"below the whole peer range: a conglomerate discount remains",IF(' + imx + '>SOTP!E9*(1+Mult_Adj),"above the whole peer range","inside the peer range, so no clear conglomerate discount"))&". '
            + 'The bigger swing is "&IF(' + mult_sw + '>' + qnt_sw + ',"the multiple","Quantinuum")&": multiples -/+10% give a US$"&' + TX(mult_sw, "0") + '&" range, against US$"&' + TX(qnt_sw, "0") + '&" for Quantinuum between US$"&' + TX("QNT_Lo", "0") + '&" and its US$"&' + TX("QNT_IPO", "0") + '&" IPO price. An unverified wider peer panel (Schneider, Carrier, AMETEK, read in summary form) would give US$"&' + TX(f"SOTP!B{XV['widev']}", "0") + '&" today and a US$"&' + TX(f"SOTP!B{XV['widetp']}", "0") + '&" target ("&' + TX(f"SOTP!B{XV['wideup']}", "+0%;-0%") + '&"), "&IF(SOTP!B' + str(XV['wideup']) + '>0.15,"a BUY",IF(SOTP!B' + str(XV['wideup']) + '<-0.15,"a SELL","a HOLD"))&IF(Rating=IF(SOTP!B' + str(XV['wideup']) + '>0.15,"BUY",IF(SOTP!B' + str(XV['wideup']) + '<-0.15,"SELL","HOLD")),", the same rating as the base",", a different rating from the base")&". Excluded upside: the pension surplus, not quantified in the documents read (about US$"&' + TX("Pension_9M*4/3*Pension_Mult*(1-Tax_Rate)/Shares", "0") + '&" a share after tax if the annualised pension income were capitalised at "&' + TX("Pension_Mult", "0") + '&"x, an indication only). '
            + 'The DCF cross-check gives US$"&' + TX("DCF_PS", "0.00") + '&" at a WACC of "&' + TX("WACC", "0.0%") + '&", "&IF(DCF_PS<Price*(1-DCF_Band),"below",IF(DCF_PS>Price*(1+DCF_Band),"above","in line with"))&" the price; it depends heavily on the beta, ranging from US$"&' + TX(beta_lo, "0") + '&" to US$"&' + TX(beta_hi, "0")
            + '&" across peer and Honeywell betas. The price implies "&' + TX("Implied_g", "0.0%") + '&" perpetual growth, or a WACC of "&' + TX("Implied_WACC", "0.0%") + '&"; the DCF matches the SOTP at a WACC of "&' + TX("Peer_WACC", "0.0%") + '&". The rating rests on the peer-based SOTP"&IF(Implied_WACC<WACC,", with the DCF showing how much of the price depends on a lower discount rate than CAPM gives",", and the price needs a higher discount rate than CAPM gives to be fair on the DCF")&"."')
cv["A5"].alignment = Alignment(wrap_text=True, vertical="top"); cv.row_dimensions[5].height = 230
cv["A7"] = "Key outputs"; cv["A7"].font = SEC
outs = [("SOTP value per share (today)", "=SOTP_PS", DOL), ("12-month target price", "=TP_12m", DOL), ("Share price", "=Price", DOL), ("Value today vs price", f"=SOTP!B{XV['up']}", PCT1), ("Target vs price", f"=SOTP!B{XV['tpup']}", PCT1), ("Rating", "=Rating", "@"),
        ("DCF value per share (cross-check)", "=DCF_PS", DOL), ("Consensus target (12-month)", "=Consensus_TP", DOL),
        ("Operating EV (US$m)", "=OpEV", NUM), ("Blended peer multiple", "=SOTP!F10", X), ("Multiple the price implies for the operations", f"=SOTP!B{XV['imx']}", X),
        ("Quantinuum stake, net (US$m)", "=QNT_Net", NUM), ("Implied Quantinuum stake", "=QNT_Pct", PCT1), ("WACC", "=WACC", PCT), ("Growth the price implies", "=Implied_g", PCT), ("WACC the price implies (at base growth)", "=Implied_WACC", PCT),
        ("WACC at which the DCF equals the SOTP", "=Peer_WACC", PCT), ("All checks", "=All_Checks", "@")]
for i, (t, f, fm) in enumerate(outs):
    cv.cell(8 + i, 1, t); c = cv.cell(8 + i, 2, f); c.number_format = fm; c.font = B
R_ALL = 8 + len(outs) - 1
R_FF = 8 + len(outs) + 1
cv.cell(R_FF, 1, "Football field (US$ per share)").font = SEC
header(cv, R_FF + 1, ["Method", "Low", "High", "Bar length (chart)", "Date basis", "Chart low (floored at 0)"])
LOW = f"((SUMPRODUCT(SOTP!B6:B8,SOTP!D6:D8)+SOTP!B{RCo}*SOTP!D{RCo}+{BRIDGE}+SOTP!B{XV['cfq']})/Shares)"
HIGH = f"((SUMPRODUCT(SOTP!B6:B8,SOTP!E6:E8)+SOTP!B{RCo}*SOTP!E{RCo}+{BRIDGE}+SOTP!B{XV['cfq']})/Shares)"
ff = [("SOTP, peer low to high multiple per segment", "=" + LOW, "=" + HIGH, "Valuation date"),
      ("SOTP, Quantinuum low case to IPO price", "=Sensitivity!B7", "=Sensitivity!F7", "Valuation date"),
      ("SOTP, wider peer panel (unverified, summary-read) to the base", f"=MIN(SOTP!B{XV['widev']},SOTP_PS)", f"=MAX(SOTP!B{XV['widev']},SOTP_PS)", "Valuation date")]
if SC: ff.append(("SOTP, Bear to Bull (pasted)", f"=Sensitivity!B{SC[1]}", f"=Sensitivity!B{SC[3]}", "Valuation date"))
if BETA_ROWS: ff.append(("DCF, peer and Honeywell betas (pasted)", "=" + beta_lo, "=" + beta_hi, "Valuation date"))
ff += [("DCF, WACC +/- 0.5%", "=IF(ISNUMBER(Sensitivity!D17),Sensitivity!D17,DCF_PS)", "=IF(ISNUMBER(Sensitivity!D15),Sensitivity!D15,DCF_PS)", "Valuation date"),
       ("Consensus target (LSEG)", "=Consensus_TP", "=Consensus_TP", "12 months forward"), ("Share price (thin reference bar)", "=Price", "=Price", "27 Nov 2026")]
FF1 = R_FF + 2
for i, (t, lo, hi, db) in enumerate(ff):
    rr = FF1 + i; cv.cell(rr, 1, t); cv.cell(rr, 2, lo).number_format = DOL; cv.cell(rr, 3, hi).number_format = DOL
    cv.cell(rr, 6, f"=MAX(0,B{rr})").number_format = "0.00"; cv.cell(rr, 4, f"=MAX(C{rr}-F{rr},1)").number_format = "0.00"; cv.cell(rr, 5, db)
FFN = FF1 + len(ff) - 1
cv.cell(FFN + 1, 1, "Chart: bars start at the low floored at zero, with a US$1 minimum length so single-point values show." + ("" if SC else " Pasted rows appear after run_hon.py.")).font = I
ch = BarChart(); ch.type = "bar"; ch.grouping = "stacked"; ch.overlap = 100; ch.title = "Football field, US$ per share (valuation date; consensus 12 months forward)"; ch.legend = None
ch.add_data(Reference(cv, min_col=6, min_row=FF1 - 1, max_row=FFN), titles_from_data=True)
ch.add_data(Reference(cv, min_col=4, min_row=FF1 - 1, max_row=FFN), titles_from_data=True)
ch.set_categories(Reference(cv, min_col=1, min_row=FF1, max_row=FFN))
ch.series[0].graphicalProperties.noFill = True; ch.series[0].graphicalProperties.line.noFill = True
ch.series[1].graphicalProperties.solidFill = NAVY
ch.y_axis.title = "US$ per share"; ch.x_axis.scaling.orientation = "maxMin"; ch.height = 9; ch.width = 22
cv.add_chart(ch, f"H{R_FF}")
R_HW = FFN + 3
cv.cell(R_HW, 1, "How the model works").font = SEC
how = ["Inputs: every number with its source. V = verified in a named document; A = assumption with rationale; S = switch; F = formula; [S] = read in summary form. Blue on cream = input; grey = pasted output of a full model run.",
       "Segments: FY2026 is 9M actual plus a Q4 implied by guidance, split by Q3 mix. Because the WWS and PSS sales and the Johnson Matthey acquisition landed in Q3, FY2027 grows from the H2 FY26 run-rate (grossed up for seasonality), not from the full year. Margins move in a straight line to an FY2031 target.",
       "SOTP: each segment's NTM EBITDA at its LSEG peers' NTM multiple (ABB rolled from FY1 to NTM; Industrial Automation at the bottom of its range). Corporate costs capitalised at the blended multiple. Quantinuum at market, net of tax on a sale. Net debt, noncontrolling interest and retiree obligations deducted.",
       "DCF: Q4 FY26 free cash flow on the reported basis, then FY27-31 unlevered free cash flow after restructuring, and a normalised terminal year (capex at least D&A, working capital growing at g). WACC from seven peers' Blume-adjusted asset betas. Implied growth in closed form; implied WACC by bisection.",
       "Checks: reconciliations to the release, guidance calibrations (labelled), the run-rate against the portfolio changes, the FCF bridge, the Quantinuum stake against Reuters, solver and bracket, identities, an input fingerprint for the pasted runs and an error sweep. Every line must read OK."]
for i, t in enumerate(how):
    cv.cell(R_HW + 1 + i, 1, f"{i + 1}. {t}").alignment = Alignment(wrap_text=True, vertical="top")
for cc, w in zip("ABCDEF", (100, 14, 14, 12, 22, 14)): cv.column_dimensions[cc].width = w

# ======================================================================= Checks
ck = wb.create_sheet("Checks")
ck.column_dimensions["A"].width = 112; ck.column_dimensions["B"].width = 16; ck.column_dimensions["C"].width = 10
ck["A1"] = "Model checks (every line must read OK)"; ck["A1"].font = T
header(ck, 2, ["Check", "Value", "Result"])
CAL = "Calibration (true by construction): "
pfr = lambda k, c_: f"Segments!{c_}{PF[k]}"
chk = [("9M segment sales sum to the reported total", "=S9_BA+S9_PAT+S9_IA-Rep_S9", "ABS(B{r})<0.5"),
       ("9M total sales including Quantinuum reconcile", "=S9_BA+S9_PAT+S9_IA+S9_QNT-Rep_S9tot", "ABS(B{r})<0.5"),
       ("9M segment profit after Corporate sums to the reported total", "=P9_BA+P9_PAT+P9_IA+P9_Corp-Rep_P9", "ABS(B{r})<0.5"),
       ("Q3 segment sales sum to the reported total", "=S3_BA+S3_PAT+S3_IA-Rep_S3", "ABS(B{r})<0.5"),
       ("Q3 segment profit after Corporate sums to the reported total", "=P3_BA+P3_PAT+P3_IA+P3_Corp-Rep_P3", "ABS(B{r})<0.5"),
       (CAL + "FY26 total sales equal the guidance midpoint", f"={S('Total net sales', 2026)}-(Sales_Lo+Sales_Hi)/2", "ABS(B{r})<1E-6"),
       (CAL + "FY26 margin after Corporate equals guidance", f"={S('Segment margin after Corporate', 2026)}-Margin_FY26", "ABS(B{r})<1E-9"),
       ("Run-rate: Industrial Automation below its 9M average (divested businesses removed)", f"={pfr('IA', 'I')}", "B{r}<0"),
       ("Run-rate: Process Automation and Technology above its 9M average (acquisition included)", f"={pfr('PAT', 'I')}", "B{r}>0"),
       ("Run-rate: IA's shortfall against 9M is no larger than the divestiture effect", f"={pfr('IA', 'I')}-IA_Divest", "B{r}>=0"),
       ("Net debt reconciles to the balance sheet totals", "=Net_Debt-(Rep_Debt-Rep_CashInv)", "ABS(B{r})<0.5"),
       ("Derived Quantinuum stake within 2 points of Reuters' voting share", "=QNT_Pct-QNT_Reuters", "ABS(B{r})<0.02"),
       (CAL + "Quantinuum and other equity-method investments sum to the balance sheet", "=QNT_BV+EqMeth_Other-EqMeth_BV", "ABS(B{r})<1E-9"),
       ("NTM weight within [0, 1]", "=NTM_W", "AND(B{r}>=0,B{r}<=1)"),
       ("SOTP: operating EV = sum of segment and Corporate EVs", "=OpEV-(SOTP!G6+SOTP!G7+SOTP!G8+SOTP!G9)", "ABS(B{r})<1E-6"),
       ("SOTP: per-share value recomputed from components", f"=SOTP_PS-(OpEV+QNT_Net+EqMeth_Other+Incl_LTR*LTR-Net_Debt-NCI-OPEB-Env_Res-Asb_Res+SOTP!B{XV['cfq']})/Shares", "ABS(B{r})<1E-9"),
       ("SOTP sensitivity centre cell reproduces the SOTP value", "=Sensitivity!D7-SOTP_PS", "ABS(B{r})<1E-9"),
       ("DCF sensitivity centre cell reproduces the DCF value", "=Sensitivity!D16-DCF_PS", "ABS(B{r})<1E-9"),
       ("DCF sensitivity grid has no n/m cells in the base case", "=COUNTIF(Sensitivity!B14:F18,\"n/m\")", "B{r}=0"),
       ("DCF: Segments PV row sums to the DCF PV", f"=SUM({RNG(RW['PV of free cash flow'])})-DCF!B{DV['pv']}", "ABS(B{r})<1E-6"),
       ("DCF: terminal value formula on the DCF sheet equals the one used in the grid and solver", f"=DCF!B{DV['tv']}-{tvf('WACC', 'TV_g')}", "ABS(B{r})<1E-6"),
       ("DCF: price-implied growth reproduces the price", f"={dval('WACC', 'Implied_g')}-Price", "ABS(B{r})<1E-6"),
       ("Implied WACC: bracket valid and residual below US$0.000001", f"=IF(DCF!B{BRK},DCF!B{RES_IW},1)", "ABS(B{r})<1E-6"),
       ("Implied and peer-implied WACC both above growth", "=MIN(Implied_WACC,Peer_WACC)-TV_g", "B{r}>0"),
       ("DCF at the peer-implied WACC reproduces the SOTP (bracket valid)", f"=IF(DCF!B{QB},DCF!B{DV['pdcf']}-SOTP_PS,1)", "ABS(B{r})<1E-6"),
       ("Growth below WACC (base and implied)", "=MIN(WACC-TV_g,WACC-Implied_g)", "B{r}>0"),
       (CAL + "Re-levered beta un-levers back to the peer asset beta", "=IF(Beta_Method=1,Beta*(1-Gearing)+Beta_D*Gearing-BetaA_Peer,0)", "ABS(B{r})<1E-12"),
       ("Terminal capex at least D&A", f"=DCF!B{DV['cx']}-DA_Pct", "B{r}>=0"),
       (CAL + "FCF bridge adds up to the FY27 forecast", f"=DCF!B{BV['b10']}-{S('Unlevered free cash flow', 2027)}", "ABS(B{r})<1E-6"),
       ("Segment margins stay between 0% and 40% in every year", "=SUMPRODUCT(--(" + "+".join(f"({RNG(RW[nm + ': segment margin'])}<0)+({RNG(RW[nm + ': segment margin'])}>0.4)" for _, nm in SEGS) + ">0))", "B{r}=0"),
       ("Football field: low never above high", f"=SUMPRODUCT(--(Cover!B{FF1}:B{FFN}>Cover!C{FF1}:C{FFN}+1E-9))", "B{r}=0"),
       ("Switches hold valid values", "=(Beta_Method=1)+(Beta_Method=2)+(Beta_Method=3)+(IA_Mult=1)+(IA_Mult=2)+(Incl_LTR=0)+(Incl_LTR=1)+AND(Blume_W>=0,Blume_W<=1)", "B{r}=4")]
SWEEP_ROW = 3 + len(chk)
chk.append(("No error values on any sheet (Inputs, Segments, SOTP, DCF, Sensitivity, Cover, and the checks above)",
            f"=SUMPRODUCT(--ISERROR(Inputs!A1:F220))+SUMPRODUCT(--ISERROR(Segments!A1:{L(NOTE_C)}60))+SUMPRODUCT(--ISERROR(SOTP!A1:H45))+SUMPRODUCT(--ISERROR(DCF!A1:F{BV['b12'] + 2}))+SUMPRODUCT(--ISERROR(Sensitivity!A1:I70))"
            f"+SUMPRODUCT(--ISERROR(Cover!A1:F{R_ALL - 1}))+SUMPRODUCT(--ISERROR(Cover!A{R_ALL + 1}:F80))+SUMPRODUCT(--ISERROR(Checks!B3:B{SWEEP_ROW - 1}))", "B{r}=0"))
if SC:
    chk.append(("Pasted runs are current: base row matches the live SOTP, DCF and price, and the input fingerprint matches. Re-run run_hon.py after changing inputs.",
                f"=ABS(Sensitivity!B{SC[2]}-SOTP_PS)+ABS(Sensitivity!C{SC[2]}-DCF_PS)+ABS(Sensitivity!B{R_PB}-Price)+ABS(Sensitivity!B{R_PB + 1}-Input_FP)", "B{r}<0.0005"))
WARN = [("FCF bridge: the part not explained by the disclosures is below US$150m (base case; scenarios move FY27)", f"=DCF!B{BV['b9b']}", "ABS(B{r})<150"),
        ("Second-half share within 48-53% and margin factor within 0.95-1.05", "=H2_Share", "AND(B{r}>=0.48,B{r}<=0.53,H2_MarginF>=0.95,H2_MarginF<=1.05)"),
        ("FY27 cash conversion (levered FCF / adjusted net income) between 80% and 105%", f"=DCF!B{BV['b11']}", "AND(B{r}>=0.8,B{r}<=1.05)"),
        ("ABB NTM multiple sits between FY2027 and FY1 levels (true while the FY27 multiple is below FY1)", "=M_ABB", "AND(B{r}<=M_ABB_FY1,B{r}>=M_ABB_FY1*ABB_Step)"),
        ("Implied Q4 margin after Corporate within 1.5 points of Q3's", f"=({S('Segment profit after Corporate', 2026)}-Rep_P9)/({S('Total net sales', 2026)}-Rep_S9tot)-Rep_P3/Rep_S3", "ABS(B{r})<0.015")]
for i, (t, f, test) in enumerate(chk):
    rr = 3 + i; ck.cell(rr, 1, t); ck.cell(rr, 2, f).number_format = "0.000000"
    ck.cell(rr, 3, f'=IF(ISERROR(B{rr}),"CHECK",IF({test.format(r=rr)},"OK","CHECK"))')
nC = 3 + len(chk)
ck.cell(nC + 1, 1, "All checks").font = B
ck.cell(nC + 1, 3, f'=IF(COUNTIF(C3:C{nC - 1},"OK")={len(chk)},"OK","CHECK")').font = B
defname("All_Checks", ck, "C", nC + 1)
w0 = nC + 3
ck.cell(w0, 1, "Plausibility warnings (outside All checks: legitimate extreme cases may trip them; the base case must read OK)").font = SEC
for i, (t, f, test) in enumerate(WARN):
    rr = w0 + 1 + i; ck.cell(rr, 1, t); ck.cell(rr, 2, f).number_format = "0.000000"
    ck.cell(rr, 3, f'=IF(ISERROR(B{rr}),"WARN",IF({test.format(r=rr)},"OK","WARN"))')
ck.conditional_formatting.add(f"C3:C{nC + 1}", CellIsRule(operator="equal", formula=['"OK"'], fill=PatternFill("solid", fgColor="E3F1E8")))
ck.conditional_formatting.add(f"C3:C{nC + 1}", CellIsRule(operator="equal", formula=['"CHECK"'], fill=PatternFill("solid", fgColor="F7E3E1")))

for ws in wb.worksheets: ws.sheet_view.showGridLines = False
wb.calculation.fullCalcOnLoad = True
wb.save(sys.argv[1]); print("saved", sys.argv[1], "checks", len(chk))
