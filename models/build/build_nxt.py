"""NEXTDC (ASX: NXT) capacity build-out DCF, trading comparables and precedent transactions.
Builds NEXTDC_Buildout_Valuation.xlsx with live formulas.
Run: python3 build_nxt.py <out.xlsx> [json-overrides or -] [pasted.json]
"""
import sys, json, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import CellIsRule

OV = json.loads(sys.argv[2]) if len(sys.argv) > 2 and sys.argv[2] not in ("", "-") else {}
PASTE = json.load(open(sys.argv[3])) if len(sys.argv) > 3 else None

NAVY = "173A5E"; GOLD = "9A6B1F"
H = Font(bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor=NAVY)
INP = Font(color="0000CC"); INF = PatternFill("solid", fgColor="FFF8E1")
PST = Font(color="5A4A2A"); PSF = PatternFill("solid", fgColor="E9ECEF")
B = Font(bold=True); T = Font(bold=True, size=14, color=NAVY); I = Font(italic=True, color="5A6773"); SEC = Font(bold=True, color=GOLD)
PCT = "0.00%"; PCT1 = "0.0%"; NUM = "#,##0;(#,##0);–"; NUM1 = "#,##0.0;(#,##0.0);–"; DOL = '"A$"0.00'; X = '0.0"x"'; DT = "dd-mmm-yyyy"; MW = '#,##0.0" MW"'

wb = Workbook()
def defname(n, ws, col, row): wb.defined_names[n] = DefinedName(n, attr_text=f"'{ws.title}'!${col}${row}")
def header(ws, row, vals, start=1):
    for i, v in enumerate(vals):
        c = ws.cell(row, start + i, v); c.font = H; c.fill = HF; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
def mark(c): c.font = INP; c.fill = INF

cv = wb.active; cv.title = "Cover"
ip = wb.create_sheet("Inputs")
for cc, w in zip("ABCD", (56, 14, 8, 130)): ip.column_dimensions[cc].width = w
header(ip, 1, ["Input", "Value", "Unit", "Source or rationale   (V = verified in the named document; A = analyst assumption, with rationale; S = model switch; F = formula)"])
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

RL = "FY26 results release (27 Aug 2026)"; PR = "FY26 results presentation (27 Aug 2026)"; LS = "LSEG Workspace, 29 Nov 2026"
sec("Dates and market")
inp("Base_FY", "Base fiscal year (last reported)", 2026, "FY", f"V: {RL}. Fiscal years end 30 June. Structural: the Build columns are fixed at FY2026-FY2045 and the order-book years at FY27-FY30, so this input is not meant to move.")
inp("BS_Date", "Balance sheet date", dt.date(2026, 6, 30), "date", "V.", DT)
inp("Val_Date", "Valuation date", dt.date(2026, 11, 29), "date", "S: date of the LSEG price and consensus.", DT)
inp("Price", "Share price", 9.56, "A$", f"V: {LS}, last trade. The website re-runs the model on the latest close each trading day.", DOL)
inp("Shares", "Shares on issue", 759.75, "m", f"V: {LS}. Not stated in the FY26 documents read; includes the May 2026 A$1.5bn entitlement offer (V: {PR} slides 11-14).", NUM1)
inp("Consensus_TP", "Consensus 12-month target price", 12.86, "A$", f"V: {LS}, mean broker target.", DOL)
sec("Capacity (MW of IT load)")
inp("Bill_FY26", "Billing utilisation, 30 Jun 2026", 175.0, "MW", f"V: {RL} p.1; {PR} slide 16.", NUM1)
inp("Contracted", "Contracted utilisation (pro forma, 21 Jul 2026)", 740.1, "MW", f"V: {RL} p.1 (pro forma at 21 Jul 2026); {PR} slide 16.", NUM1)
inp("OB_FY27", "Forward order book converting to billing in FY27", 197, "MW", f"V: {RL} p.4; {PR} slide 23 (FY27 guidance: 197MW billing conversion).", NUM1)
inp("OB_FY28", "... in FY28", 221, "MW", f"V: {RL} p.4.", NUM1)
inp("OB_FY29", "... in FY29", 80, "MW", f"V/A: {RL} p.4 gives FY29-FY30 147MW combined; {PR} slide 5 chart reads 80 and 67.", NUM1)
inp("OB_FY30", "... in FY30", 67.1, "MW", f"V/A: as above; 67.1 so the order book sums to the disclosed 565.1MW (740.1 - 175.0).", NUM1)
inp("Book_FY", "Last year of the disclosed order-book conversion", "=Base_FY+4", "FY", "F: the release gives conversion for FY27 to FY30, so billing reaches 740.1MW in this year. Ramps of EBITDA per MW and margin run from Base_FY+1 to this year.", formula=True)
inp("FY27_Complete", "Share of the MW funded by FY27 capex completed within FY27", 0.60, "%", "A: 537MW was in progress at 30 Jun 2026 with staged handovers, so FY27's guided A$5.0bn also funds work completing in FY28; the rest completes in FY28. Cash capex is guided, so the split moves utilisation, not value (tornado: 100%). Floor: below about 21% ((372 - 287.9) / 398.5), FY27 billing would exceed built capacity and Checks flags it.", PCT1)
inp("Built_FY26", "Built capacity, 30 Jun 2026", 287.9, "MW", f"V: {RL} p.1.", NUM1)
inp("InProg_FY26", "Capacity in progress, 30 Jun 2026", 537, "MW", f"V: {PR} slide 18.", NUM1)
inp("Total_IT", "Total planned IT power across the portfolio", 3030, "MW", f"V: {PR} slide 18 ('3GW in plan'). Caps billing in every scenario.", NUM)
inp("New_MW", "New contracts converting to billing each year from FY31", 60, "MW/yr", "A: NEXTDC added ~495MW of contracts in FY26 (244.8 to 740.1, V), mostly hyperscale and lumpy. 60MW a year (~8% of 740MW) is a deliberately moderate run-rate for an Australian market adding ~300-500MW a year; Bear 30, Bull 100.", NUM1)
inp("New_MW_Last", "Last fiscal year new contracts are added", 2040, "FY", "A: after FY2040 the model assumes no new capacity, so terminal value is a mature book.")
inp("Build_Buffer", "Built capacity held ahead of next year's billing", 0.10, "%", "A: built capacity is kept ~10% above contracted billing a year out (ready-for-service inventory), and never below built plus in-progress capacity (825MW) by FY30, so the 537MW under way is always finished. At 30 Jun 2026 built was 288MW vs FY27 closing billing of 372MW: NEXTDC is short and building.", PCT1)
sec("Earnings")
inp("NetRev_FY26", "FY26 net revenue", 405.0, "A$m", f"V: {RL} p.1.", NUM1)
inp("EBITDA_FY26", "FY26 underlying EBITDA", 248.8, "A$m", f"V: {RL} p.1.", NUM1)
inp("EBITDA_FY27", "FY27 underlying EBITDA (guidance midpoint)", 397.5, "A$m", f"V: {RL} p.4: A$385-410m.", NUM1)
inp("NetRev_FY27", "FY27 net revenue (guidance midpoint)", 627.5, "A$m", f"V: {RL} p.4: A$615-640m.", NUM1)
inp("Contracted_EBITDA", "EBITDA from contracts at 740.1MW billing", 1000, "A$m", f"V: {RL} p.2 and fn 7: 'in excess of A$1.0 billion', management estimate on 740.1MW. Used at A$1.0bn (a floor).", NUM)
inp("EBITDA_Esc", "EBITDA per MW growth after FY30", 0.025, "%", "A: colocation contracts carry annual CPI-linked or fixed escalators; 2.5% = midpoint of the RBA target band.", PCT1)
inp("Margin_LT", "Long-run EBITDA / net revenue", 0.67, "%", "A: FY26 61.4% and FY27 guidance 63.3% (F) rising with hyperscale scale. Revenue is shown for context only; value runs off EBITDA.", PCT1)
sec("Capital expenditure")
inp("Capex_FY27_Gross", "FY27 capex guidance midpoint", 5500, "A$m", f"V: {RL} p.4: A$5,250-5,750m.", NUM)
inp("Capex_FY27_Reimb", "of which reimbursable customer fit-out", 500, "A$m", f"V: {RL} p.4: 'up to A$500 million'. Treated as recovered from customers.", NUM)
inp("Capex_FY27", "FY27 net capex used", "=Capex_FY27_Gross-Capex_FY27_Reimb", "A$m", "F.", NUM, formula=True)
inp("YoC", "Yield on cost (facility EBITDA / original cost)", 0.10, "%", f"V: {PR} slide 10: hyperscale developments 'now targeting over 10% Yield on Cost'.", PCT1)
inp("Cost_MW", "Build cost per MW (FY30 dollars)", "=Contracted_EBITDA/Contracted/YoC", "A$m/MW", "F: FY30 EBITDA per billing MW / management's yield-on-cost target. Basis caveat: the numerator is company EBITDA after corporate costs, while the 10% target is a facility-level yield ('over 10%'), so this probably understates the true cost per MW. Cross-check (Cost_MW_Hist) is higher because history includes land banked for the 3GW pipeline; the tornado applies that historical dollar figure as FY30 dollars.", "0.00", formula=True)
inp("Capex_LB_ToDate", "Cumulative capex to date: land and buildings", 4967, "A$m", f"V: {PR} slide 18. Includes land for the 3GW pipeline.", NUM)
inp("Capex_Fit_ToDate", "Cumulative capex to date: fit-out", 4211, "A$m", f"V: {PR} slide 18.", NUM)
inp("Cost_MW_Hist", "Cross-check: (capex to date + FY27 net capex) / (built + in progress)", "=(Capex_LB_ToDate+Capex_Fit_ToDate+Capex_FY27)/(Built_FY26+InProg_FY26)", "A$m/MW", "F: historical dollars, including land banked for future sites.", "0.00", formula=True)
inp("Cost_Esc", "Build cost growth per year", 0.025, "%", "A: construction cost inflation in line with CPI.", PCT1)
inp("Maint_Pct", "Maintenance capex, % of EBITDA", 0.04, "%", "A: lifecycle replacement of mechanical and electrical plant. 4% of EBITDA is 2.7% of net revenue at the 67% long-run margin, in line with Equinix's 2026 guidance of US$270-290m recurring capex on US$10.12-10.22bn revenue (about 2.75%; V: Equinix Q4 2025 results release, 11 Feb 2026). NEXTDC's fleet is younger; the tornado tests 6% of EBITDA (4.0% of revenue).", PCT1)
sec("Tax")
inp("Tax_Rate", "Corporate tax rate", 0.30, "%", "V: Australian statutory rate.", PCT1)
inp("PPE_FY26", "Property, plant and equipment, 30 Jun 2026", 5761, "A$m", f"V: {PR} slide 11.", NUM)
inp("InvProp_FY26", "Investment property, 30 Jun 2026", 3237, "A$m", f"V: {PR} slide 11.", NUM)
inp("Tax_Base_FY26", "Opening depreciable tax base", "=PPE_FY26+InvProp_FY26", "A$m", "A: book value as a proxy for tax cost (tax cost not disclosed). Investment property is at fair value, so this may overstate the base.", NUM, formula=True)
inp("Tax_Life", "Tax depreciation life (straight line)", 20, "yrs", "A: blend of buildings (40 years) and plant and fit-out (10-15 years).", "0")
inp("Gamma", "Value of imputation credits (gamma) for the tax-adjusted REIT multiple", 0.0, "x", "A: NEXTDC pays no dividends, so franking credits accrue undistributed and are worth little to holders today; the Comps sheet also shows gamma 0.5, the upper end of Australian regulatory practice.", "0.00")
inp("Gamma_Hi", "Upper gamma shown for comparison", 0.5, "x", "A: upper end of Australian regulatory practice.", "0.00")
inp("Raise_Disc", "Discount on new equity to today's price", 0.075, "%", "A: Australian raisings usually price at a 5-10% discount (NEXTDC's May 2026 entitlement offer was discounted). A discount moves value from existing holders to new ones; the dilution rows use it.", PCT1)
inp("Tax_Loss_FY26", "Opening tax losses", 0, "A$m", "A: not disclosed in the documents read. Zero is conservative; the tornado tests A$500m.", NUM)
sec("Discount rate")
inp("Rf", "Risk-free rate (10-year CGS)", 0.048, "%", "A: ~4.8% at 27 Nov 2026 (Trading Economics).", PCT)
inp("ERP", "Equity risk premium", 0.060, "%", "A: standard Australian practitioner premium.", PCT)
inp("Beta_D", "Debt beta", 0.10, "x", "A: sub-investment-grade-like infrastructure debt.", "0.00")
inp("Beta_NXT", "NEXTDC 5-year monthly beta", 1.43, "x", f"V: {LS}.", "0.00")
inp("NXT_MktCap", "NEXTDC market capitalisation", 7260, "A$m", f"V: {LS}.", NUM)
inp("NXT_EV", "NEXTDC enterprise value", 9746, "A$m", f"V: {LS}.", NUM)
inp("Beta_EQIX", "Equinix 5-year beta", 0.96, "x", f"V: {LS}.", "0.00")
inp("EQIX_MktCap", "Equinix market capitalisation", 97490, "US$m", f"V: {LS}.", NUM)
inp("EQIX_EV", "Equinix enterprise value", 118935, "US$m", f"V: {LS}.", NUM)
inp("Beta_DLR", "Digital Realty 5-year beta", 1.01, "x", f"V: {LS}.", "0.00")
inp("DLR_MktCap", "Digital Realty market capitalisation", 63240, "US$m", f"V: {LS}.", NUM)
inp("DLR_EV", "Digital Realty enterprise value", 84061, "US$m", f"V: {LS}.", NUM)
inp("BetaA_NXT", "NEXTDC asset beta", "=(Beta_NXT*NXT_MktCap+Beta_D*(NXT_EV-NXT_MktCap))/NXT_EV", "x", "F: equity and debt betas weighted by market value.", "0.000", formula=True)
inp("BetaA_EQIX", "Equinix asset beta", "=(Beta_EQIX*EQIX_MktCap+Beta_D*(EQIX_EV-EQIX_MktCap))/EQIX_EV", "x", "F.", "0.000", formula=True)
inp("BetaA_DLR", "Digital Realty asset beta", "=(Beta_DLR*DLR_MktCap+Beta_D*(DLR_EV-DLR_MktCap))/DLR_EV", "x", "F.", "0.000", formula=True)
inp("Beta_Method", "Beta (1 peer asset beta re-levered, 2 NEXTDC raw)", 1, "#", "S.")
inp("BetaA_Avg", "Average asset beta", "=AVERAGE(BetaA_NXT,BetaA_EQIX,BetaA_DLR)", "x", "F. Iron Mountain is excluded (records storage dominates its beta).", "0.000", formula=True)
inp("Gearing", "Target gearing: net debt / EV", "=(NXT_EV-NXT_MktCap-IF(Hyb_Treat=2,Debt_Hyb,0))/NXT_EV", "%", "F: NEXTDC's current market gearing (LSEG EV includes subordinated capital). When Hybrid A is treated as equity (Hyb_Treat 2) it leaves debt here and in the cost of debt. The tornado tests 35% and 40%.", PCT1, formula=True)
inp("Beta", "Equity beta used", "=IF(Beta_Method=1,BetaA_Avg+(BetaA_Avg-Beta_D)*Gearing/(1-Gearing),Beta_NXT)", "x", "F.", "0.000", formula=True)
inp("Ke", "Cost of equity", "=Rf+Beta*ERP", "%", "F: CAPM.", PCT, formula=True)
inp("Spread_Senior", "Senior debt margin over the risk-free rate", 0.018, "%", "A: bank and private placement debt for a growth data-centre borrower.", PCT)
inp("Kd_Sub", "Subordinated Notes effective fixed rate", 0.082, "%", f"V: {PR} slides 11-14: effective fixed rate 8.2%, matures Apr 2030.", PCT)
inp("Kd_Hyb", "Hybrid A expected cost", 0.095, "%", f"A: coupon not disclosed in the documents read. 100-year term, first call May 2031, coupon deferrable, step-ups (V: {PR} slides 11-14), so priced above the Sub Notes.", PCT)
inp("Kd", "Pre-tax cost of debt (weighted by drawn amounts)", "=((Rf+Spread_Senior)*Debt_Senior+Kd_Sub*Debt_Sub+Kd_Hyb*Debt_Hyb*IF(Hyb_Treat=1,1,0))/(Debt_Senior+Debt_Sub+Debt_Hyb*IF(Hyb_Treat=1,1,0))", "%", "F: Hybrid A included only when treated as debt.", PCT, formula=True)
inp("Tax_Shield", "Tax rate on the debt shield", 0.30, "%", "A: statutory rate. NEXTDC pays little tax until capex depreciation is absorbed, so the shield is worth less in early years; the tornado tests 0%.", PCT1)
inp("Kd_Fund", "Funding view: cost of all drawn debt including Hybrid A", "=((Rf+Spread_Senior)*Debt_Senior+Kd_Sub*Debt_Sub+Kd_Hyb*Debt_Hyb)/(Debt_Senior+Debt_Sub+Debt_Hyb)", "%", "F: Hybrid A pays its coupon whatever its valuation treatment, so the funding schedule always includes it (Kd above follows Hyb_Treat).", PCT, formula=True)
inp("WACC", "WACC (build-out stage, NEXTDC-inclusive peer beta)", "=(1-Gearing)*Ke+Gearing*Kd*(1-Tax_Shield)", "%", "F. Discounts the explicit cash flows and the exit value.", PCT, formula=True)
inp("BetaA_Mature", "Mature-stage asset beta (Equinix and Digital Realty only)", "=AVERAGE(BetaA_EQIX,BetaA_DLR)", "x", "F: a fully built book carries less development risk than NEXTDC today, so the mature cross-check drops NEXTDC's own beta.", "0.000", formula=True)
inp("WACC_Mature", "Mature-stage WACC (cross-check only)", "=(1-Gearing)*(Rf+(BetaA_Mature+(BetaA_Mature-Beta_D)*Gearing/(1-Gearing))*ERP)+Gearing*Kd*(1-Tax_Shield)", "%", "F: same gearing and cost of debt. Used only for the two-stage Gordon cross-check on the DCF sheet.", PCT, formula=True)
sec("Terminal value")
inp("TV_Year", "Exit year (cash flows to this FY, then terminal value)", 2035, "FY", "A: five years after the order book is fully billing, when growth has normalised. Must be between 2030 and 2044 (the exit needs next year's EBITDA inside the FY2045 horizon). Years after New_MW_Last carry maintenance but no replacement capex, so exits after FY2040 flatter the explicit period.")
inp("TV_Method", "Terminal value (1 exit EV/EBITDA, 2 steady-state Gordon)", 1, "#", "S: data-centre platforms trade and transact on EBITDA multiples, so the base case uses one; the steady-state Gordon value (no new capacity, capacity replaced at cost over its economic life) is the intrinsic cross-check.")
inp("TV_Mult", "Exit EV / next-year EBITDA", 18.0, "x", "A: Equinix (20.7x) and Digital Realty (19.8x NTM, V: LSEG) are REITs and pay no entity tax; scaled for NEXTDC's 30% tax on the same book they are worth about 14x (Comps sheet, live). Regional peers trade far lower (Macquarie Technology 11.8x FY1, GDS 10.8x). 18x sits between the tax-adjusted and the raw REIT multiples, a haircut for slower growth by FY2035 offset by scarce powered capacity. The rating rests on this input: the price implies about 19x (Cover).", "0.0")
inp("TV_g", "Perpetual growth (Gordon)", 0.025, "%", "A: CPI-linked escalators on a book with no new capacity; replacement cost grows at the same rate.", PCT1)
inp("Econ_Life", "Economic life of data-centre capacity", 30, "yrs", "A: shells and power infrastructure last 40+ years; 30 allows for technological obsolescence (power and cooling density for AI loads). Mechanical and electrical lifecycle replacement sits in Maint_Pct, not here, so it is not counted twice. Used only in the Gordon cross-check.", "0")
sec("Balance sheet at 30 Jun 2026")
inp("Debt_Senior", "Senior debt drawn", 1600, "A$m", f"V: {PR} slides 11-14 (carrying 1,561 net of costs).", NUM)
inp("Debt_Sub", "Subordinated Notes", 750, "A$m", f"V: {PR} slides 11-14.", NUM)
inp("Debt_Hyb", "Hybrid Securities A", 1000, "A$m", f"V: {PR} slides 11-14.", NUM)
inp("Senior_Limit", "Senior debt facility limit (pro forma)", 8700, "A$m", f"V: {PR} slides 11-14.", NUM)
inp("Hybrid_B", "Hybrid Securities B, undrawn", 700, "A$m", f"V: {PR} slides 11-14: drawable to May 2027.", NUM)
inp("ND_Cap", "Funding: net debt cap, x next-year EBITDA", 7.0, "x", "A: lenders size data-centre debt on contracted forward EBITDA; about 7x is a ceiling for a sub-investment-grade growth borrower. Above it, the schedule issues equity. Tornado 5.5x and 8.5x. Financing view only (the DCF is unlevered). Simplifications: Hybrid B is drawable only to May 2027, and the schedule needs it in FY27, so it is treated as drawn then; the Sub Notes (Apr 2030) are assumed refinanced; interest is not deducted for tax (conservative); gearing on the Build sheet is book net debt over market equity, not the 25.5% market-EV gearing used in the WACC.", "0.0")
inp("Hyb_Treat", "Hybrid A treated as (1 debt, deducted; 2 equity, not deducted)", 1, "#", f"S: presented within liabilities (V: {PR} slides 11-14) and ranks ahead of ordinary equity, so deducted in the base case. The switch also moves Hybrid A out of gearing and the cost of debt.")
inp("Cash", "Cash", 876, "A$m", f"V: {PR} slides 11-14.", NUM)
ip.freeze_panes = "B2"

# ======================================================================= Build (annual)
Y0, Y1 = 2026, 2045; NY = Y1 - Y0 + 1; C0 = 3
def col(y): return L(C0 + (y - Y0))
FC1, FCN = col(Y0 + 1), col(Y1)
bd = wb.create_sheet("Build")
bd.column_dimensions["A"].width = 46; bd.column_dimensions["B"].width = 4
bd["A1"] = "Capacity and cash flow build, A$m (fiscal years to 30 June)"; bd["A1"].font = T
rows = ["FY", "Years from base", "Discount period (mid-year)", "In explicit period (1/0)", "",
        "Order book converting", "New contracts converting", "Billing MW, closing", "Billing MW, average", "Built MW, closing", "Built MW added", "MW funded by FY27 guided capex", "Work in progress carried, MW (funded, not yet complete)", "Built MW added, cumulative from FY27", "Billing / built (closing)", "",
        "EBITDA per average billing MW", "Underlying EBITDA", "EBITDA margin on net revenue", "Net revenue", "",
        "Build cost per MW", "Development capex", "Maintenance capex", "Total capex", "",
        "Tax depreciation (opening base / life + capex / life)", "Tax base, closing", "Taxable income before losses", "Tax losses used", "Tax losses, closing", "Cash tax", "",
        "Unlevered free cash flow (EBITDA - capex - tax)", "Discount factor", "PV of free cash flow (explicit period)", "",
        "FUNDING (a financing view only: the DCF itself stays unlevered)", "Interest on opening net debt at the pre-tax cost of debt", "Cumulative free cash flow after interest, from FY27", "Liquidity at 30 Jun 2026: cash + undrawn senior limit + Hybrid B",
        "Net debt before new equity", "Net debt ceiling: lower of the cap x next-year EBITDA and full use of facilities", "New equity raised in the year", "Cumulative new equity raised", "New shares at today's price less the raise discount, cumulative (m)", "Dilution of shares on issue",
        "Net debt incl. Sub Notes and Hybrid A, closing", "Net debt / EBITDA", "Gearing: net debt / (net debt + equity at today's price)"]
R = {}
for i, t in enumerate(rows):
    rr = 2 + i; bd.cell(rr, 1, t)
    if t: R[t] = rr
def rr_(name): return R[name]
ER_ = R["Underlying EBITDA"]
for k in range(NY):
    c = C0 + k; cl = L(c); pl = L(c - 1); y = Y0 + k
    bd.column_dimensions[cl].width = 10
    bd.cell(2, c, "=Base_FY" if k == 0 else f"={pl}2+1").font = H; bd.cell(2, c).fill = HF
    bd.cell(3, c, f"={cl}2-Base_FY")
    if k == 0:
        bd.cell(R["Billing MW, closing"], c, "=Bill_FY26"); bd.cell(R["Built MW, closing"], c, "=Built_FY26")
        bd.cell(R["Underlying EBITDA"], c, "=EBITDA_FY26"); bd.cell(R["Net revenue"], c, "=NetRev_FY26")
        bd.cell(R["EBITDA margin on net revenue"], c, f"={cl}{R['Underlying EBITDA']}/{cl}{R['Net revenue']}")
        bd.cell(R["Tax base, closing"], c, "=Tax_Base_FY26"); bd.cell(R["Tax losses, closing"], c, "=Tax_Loss_FY26")
        bd.cell(R["Billing / built (closing)"], c, f"={cl}{R['Billing MW, closing']}/{cl}{R['Built MW, closing']}")
        bd.cell(R["Net debt incl. Sub Notes and Hybrid A, closing"], c, "=Debt_Senior+Debt_Sub+Debt_Hyb-Cash")
        bd.cell(R["Net debt / EBITDA"], c, f"={cl}{R['Net debt incl. Sub Notes and Hybrid A, closing']}/{cl}{R['Underlying EBITDA']}")
        bd.cell(R["Net debt incl. Sub Notes and Hybrid A, closing"], c).number_format = NUM1; bd.cell(R["Net debt / EBITDA"], c).number_format = '0.0"x"'
        for nm, f in [("Billing MW, closing", MW), ("Built MW, closing", MW), ("Underlying EBITDA", NUM1), ("Net revenue", NUM1), ("EBITDA margin on net revenue", PCT1), ("Tax base, closing", NUM), ("Tax losses, closing", NUM), ("Billing / built (closing)", PCT1)]:
            bd.cell(R[nm], c).number_format = f
        continue
    nl = L(c + 1)
    bd.cell(4, c, f"={cl}3-0.5").number_format = "0.0"
    bd.cell(5, c, f"=IF({cl}2<=TV_Year,1,0)")
    obf = {2027: "OB_FY27", 2028: "OB_FY28", 2029: "OB_FY29", 2030: "OB_FY30"}.get(y, "0")
    bd.cell(R["Order book converting"], c, f"={obf}")
    bd.cell(R["New contracts converting"], c, f"=IF(AND({cl}2>=Book_FY+1,{cl}2<=New_MW_Last),MIN(New_MW,MAX(0,Total_IT-{pl}{R['Billing MW, closing']}-{cl}{R['Order book converting']})),0)")
    bd.cell(R["Billing MW, closing"], c, f"={pl}{R['Billing MW, closing']}+{cl}{R['Order book converting']}+{cl}{R['New contracts converting']}")
    bd.cell(R["Billing MW, average"], c, f"=({pl}{R['Billing MW, closing']}+{cl}{R['Billing MW, closing']})/2")
    if y == 2027:
        bd.cell(R["MW funded by FY27 guided capex"], c, f"=Capex_FY27/{cl}{R['Build cost per MW']}")
        bd.cell(R["Built MW added"], c, f"={cl}{R['MW funded by FY27 guided capex']}*FY27_Complete")
    elif y < Y1:
        bd.cell(R["Built MW added"], c, f"=MAX(0,MAX({nl}{R['Billing MW, closing']}*(1+Build_Buffer),IF({cl}2=Book_FY,Built_FY26+InProg_FY26,0))-{pl}{R['Built MW, closing']})")
    else:
        bd.cell(R["Built MW added"], c, f"=MAX(0,{cl}{R['Billing MW, closing']}*(1+Build_Buffer)-{pl}{R['Built MW, closing']})")
    WIP = R["Work in progress carried, MW (funded, not yet complete)"]
    if y == 2027: bd.cell(WIP, c, f"={cl}{R['MW funded by FY27 guided capex']}-{cl}{R['Built MW added']}")
    else: bd.cell(WIP, c, 0)
    if y == 2028:  # FY27 work in progress completes in FY28; the buffer rule may require more
        bd.cell(R["Built MW added"], c, f"=MAX({pl}{WIP},MAX(0,MAX({nl}{R['Billing MW, closing']}*(1+Build_Buffer),IF({cl}2=Book_FY,Built_FY26+InProg_FY26,0))-{pl}{R['Built MW, closing']}))")
    bd.cell(R["Built MW, closing"], c, f"={pl}{R['Built MW, closing']}+{cl}{R['Built MW added']}")
    bd.cell(R["Built MW added, cumulative from FY27"], c, f"=SUM(${FC1}{R['Built MW added']}:{cl}{R['Built MW added']})")
    bd.cell(R["Billing / built (closing)"], c, f"={cl}{R['Billing MW, closing']}/{cl}{R['Built MW, closing']}")
    e27 = "EBITDA_FY27/" + f"{L(C0 + 1)}{R['Billing MW, average']}"
    e30 = "Contracted_EBITDA/Contracted"
    if y == 2027: f = f"={e27}"
    elif y <= 2030: f = f"=$D{R['EBITDA per average billing MW']}+({e30}-$D{R['EBITDA per average billing MW']})*({cl}2-(Base_FY+1))/(Book_FY-Base_FY-1)"
    else: f = f"={pl}{R['EBITDA per average billing MW']}*(1+EBITDA_Esc)"
    bd.cell(R["EBITDA per average billing MW"], c, f)
    bd.cell(R["Underlying EBITDA"], c, f"={cl}{R['EBITDA per average billing MW']}*{cl}{R['Billing MW, average']}")
    if y == 2027: f = "=EBITDA_FY27/NetRev_FY27"
    elif y <= 2030: f = f"=$D{R['EBITDA margin on net revenue']}+(Margin_LT-$D{R['EBITDA margin on net revenue']})*({cl}2-(Base_FY+1))/(Book_FY-Base_FY-1)"
    else: f = "=Margin_LT"
    bd.cell(R["EBITDA margin on net revenue"], c, f)
    bd.cell(R["Net revenue"], c, f"={cl}{R['Underlying EBITDA']}/{cl}{R['EBITDA margin on net revenue']}")
    bd.cell(R["Build cost per MW"], c, f"=Cost_MW*(1+Cost_Esc)^({cl}2-Book_FY)")
    bd.cell(R["Development capex"], c, "=Capex_FY27" if y == 2027 else f"=MAX(0,{cl}{R['Built MW added']}-N({pl}{R['Work in progress carried, MW (funded, not yet complete)']}))*{cl}{R['Build cost per MW']}")
    bd.cell(R["Maintenance capex"], c, f"=Maint_Pct*{cl}{R['Underlying EBITDA']}")
    bd.cell(R["Total capex"], c, f"={cl}{R['Development capex']}+{cl}{R['Maintenance capex']}")
    capr = R["Total capex"]
    bd.cell(R["Tax depreciation (opening base / life + capex / life)"], c,
            f"=Tax_Base_FY26/Tax_Life*IF({cl}3<=Tax_Life,1,0)+SUMPRODUCT(${FC1}{capr}:{cl}{capr},--(({cl}$3-${FC1}$3:{cl}$3)<Tax_Life))/Tax_Life")
    bd.cell(R["Tax base, closing"], c, f"={pl}{R['Tax base, closing']}+{cl}{capr}-{cl}{R['Tax depreciation (opening base / life + capex / life)']}")
    bd.cell(R["Taxable income before losses"], c, f"={cl}{R['Underlying EBITDA']}-{cl}{R['Tax depreciation (opening base / life + capex / life)']}")
    ti = f"{cl}{R['Taxable income before losses']}"
    bd.cell(R["Tax losses used"], c, f"=IF({ti}>0,MIN({ti},{pl}{R['Tax losses, closing']}),0)")
    bd.cell(R["Tax losses, closing"], c, f"={pl}{R['Tax losses, closing']}-{cl}{R['Tax losses used']}+IF({ti}<0,-{ti},0)")
    bd.cell(R["Cash tax"], c, f"=Tax_Rate*MAX(0,{ti}-{cl}{R['Tax losses used']})")
    fr = R["Unlevered free cash flow (EBITDA - capex - tax)"]
    bd.cell(fr, c, f"={cl}{R['Underlying EBITDA']}-{cl}{capr}-{cl}{R['Cash tax']}")
    bd.cell(fr + 1, c, f"=(1+WACC)^-{cl}4")
    bd.cell(fr + 2, c, f"={cl}{fr}*{cl}{fr + 1}*{cl}5")
    q = {k_: R[k_] for k_ in R}
    cum = q["Cumulative free cash flow after interest, from FY27"]; intr = q["Interest on opening net debt at the pre-tax cost of debt"]; liq = q["Liquidity at 30 Jun 2026: cash + undrawn senior limit + Hybrid B"]; eqn = q["Cumulative new equity raised"]
    nsh = q["New shares at today's price less the raise discount, cumulative (m)"]; ndr = q["Net debt incl. Sub Notes and Hybrid A, closing"]
    bd.cell(intr, c, f"=Kd_Fund*MAX(0,{pl}{ndr})")
    bd.cell(cum, c, f"=SUM(${FC1}{fr}:{cl}{fr})-SUM(${FC1}{intr}:{cl}{intr})")
    bd.cell(liq, c, "=Cash+Senior_Limit-Debt_Senior+Hybrid_B")
    ndp = q["Net debt before new equity"]; ceil_ = q["Net debt ceiling: lower of the cap x next-year EBITDA and full use of facilities"]; neq = q["New equity raised in the year"]
    bd.cell(ndp, c, f"={pl}{ndr}-{cl}{fr}+{cl}{intr}")
    bd.cell(ceil_, c, f"=MIN(ND_Cap*{(nl if y < Y1 else cl)}{ER_},Debt_Senior+Debt_Sub+Debt_Hyb-Cash+{cl}{liq})")
    bd.cell(neq, c, f"=MAX(0,{cl}{ndp}-{cl}{ceil_})")
    bd.cell(eqn, c, f"=N({pl}{eqn})+{cl}{neq}")
    bd.cell(nsh, c, f"={cl}{eqn}/(Price*(1-Raise_Disc))")
    bd.cell(q["Dilution of shares on issue"], c, f"={cl}{nsh}/Shares")
    bd.cell(ndr, c, f"={cl}{ndp}-{cl}{neq}")
    bd.cell(q["Net debt / EBITDA"], c, f"={cl}{ndr}/{cl}{ER_}")
    bd.cell(q["Gearing: net debt / (net debt + equity at today's price)"], c, f"={cl}{ndr}/({cl}{ndr}+Price*(Shares+{cl}{nsh}))")
    for nm in rows:
        if not nm: continue
        cc = bd.cell(R[nm], c)
        if nm.startswith("FUNDING"): continue
        if nm in ("Billing / built (closing)", "EBITDA margin on net revenue", "Dilution of shares on issue") or nm.startswith("Gearing"): cc.number_format = PCT1
        elif nm == "Net debt / EBITDA": cc.number_format = '0.0"x"'
        elif nm.startswith("New shares"): cc.number_format = NUM1
        elif "MW" in nm and "per" not in nm and "cost" not in nm: cc.number_format = MW
        elif nm in ("EBITDA per average billing MW", "Build cost per MW"): cc.number_format = "0.000"
        elif nm == "Discount factor": cc.number_format = "0.0000"
        elif nm in ("FY", "Years from base", "In explicit period (1/0)"): pass
        else: cc.number_format = NUM1
bd.freeze_panes = "C3"
FR = R["Unlevered free cash flow (EBITDA - capex - tax)"]; ER = R["Underlying EBITDA"]
RNG = lambda rr: f"Build!${FC1}${rr}:${FCN}${rr}"
FCF, EBI, TP, YR, INX = RNG(FR), RNG(ER), RNG(4), RNG(2), RNG(5)
TAXR, CAPR, DEPR = RNG(R["Cash tax"]), RNG(R["Total capex"]), RNG(R["Tax depreciation (opening base / life + capex / life)"])

# ======================================================================= DCF
dc = wb.create_sheet("DCF")
dc.column_dimensions["A"].width = 66; dc.column_dimensions["B"].width = 16; dc.column_dimensions["C"].width = 90
dc["A1"] = "DCF valuation (A$m unless stated)"; dc["A1"].font = T
header(dc, 2, ["Line", "Value", "Note"])
EBT = f"INDEX({EBI},TV_Year-Base_FY+1)"  # EBITDA of TV_Year+1
TT = "(TV_Year-Base_FY)"
DEVR = RNG(R["Development capex"]); BLTR = RNG(R["Built MW, closing"])
d = [
 ("pv", "PV of free cash flow to the exit year", f"=SUMPRODUCT({FCF},{INX},(1+WACC)^(-{TP}))", NUM, "Mid-year discounting from 30 Jun 2026."),
 ("ebn", "EBITDA in the year after exit", f"={EBT}", NUM1, "From the Build sheet (the horizon runs to FY2045 so the exit year can move)."),
 ("tvm", "Terminal value: exit multiple", "=TV_Mult*B{ebn}", NUM, "Exit EV / next-year EBITDA."),
 ("rep", "Steady state: replacement capex = built MW x build cost / economic life", f"=INDEX(Build!${FC1}${R['Built MW, closing']}:${FCN}${R['Built MW, closing']},TV_Year-Base_FY)*INDEX(Build!${FC1}${R['Build cost per MW']}:${FCN}${R['Build cost per MW']},TV_Year-Base_FY)*(1+Cost_Esc)/Econ_Life", NUM, "Capacity must be rebuilt as it wears out, so a no-growth book still reinvests."),
 ("ssf", "Steady-state free cash flow: EBITDA - maintenance - replacement - 30% x (EBITDA - maintenance - replacement)", "=B{ebn}*(1-Maint_Pct)-B{rep}-Tax_Rate*MAX(0,B{ebn}*(1-Maint_Pct)-B{rep})", NUM, "Both maintenance and replacement capex are capitalised and depreciated, so in steady state tax depreciation converges to their sum."),
 ("tvg", "Terminal value: steady-state Gordon, FCF x (1 + WACC)^0.5 / (WACC - g)", "=B{ssf}*(1+WACC)^0.5/(WACC-TV_g)", NUM, "Mid-year cash flows, consistent with the explicit period, valued at the end of the exit year."),
 ("tvgx", "Steady-state Gordon value as a multiple of EBITDA", "=B{tvg}/B{ebn}", X, "What a mature book is worth intrinsically at the build-out WACC."),
 ("tvgm", "Two-stage cross-check: Gordon value at the mature-stage WACC", "=B{ssf}*(1+WACC_Mature)^0.5/(WACC_Mature-TV_g)", NUM, "After the build-out the book carries the Equinix and Digital Realty asset beta only (Inputs)."),
 ("tvgmx", "... as a multiple of EBITDA", "=B{tvgm}/B{ebn}", X, "Still far below the exit multiple: the multiple prices in more than CAPM on listed betas supports."),
 ("tv", "Terminal value used", "=IF(TV_Method=1,B{tvm},B{tvg})", NUM, ""),
 ("tvx", "Implied exit multiple of the value used", "=B{tv}/B{ebn}", X, ""),
 ("gimp", "Discount rate at which the steady-state book is worth the exit multiple", "=((B{ssf}/B{tvm}+SQRT((B{ssf}/B{tvm})^2+4*(1+TV_g)))/2)^2-1", PCT, "Closed form of FCF x (1+r)^0.5 / (r - g) = exit value. The exit multiple is a market convention; this is the rate it embeds for mature cash flows."),
 ("pvtv", "PV of terminal value", f"=B{{tv}}*(1+WACC)^-{TT}", NUM, "Discounted from the end of the exit year."),
 ("ev", "Enterprise value at 30 Jun 2026", "=B{pv}+B{pvtv}", NUM, "A discounted exit-multiple valuation: the exit value is most of EV, so the answer is mainly a view on the FY2035 multiple."),
 ("tvsh", "Terminal value share of EV", "=B{pvtv}/B{ev}", PCT1, "Above 100% because FY27-FY35 free cash flow is negative in total: the order book is still being built."),
 ("debt", "Less: senior debt", "=-Debt_Senior", NUM, ""),
 ("sub", "Less: Subordinated Notes", "=-Debt_Sub", NUM, ""),
 ("hyb", "Less: Hybrid A (if treated as debt)", "=-IF(Hyb_Treat=1,Debt_Hyb,0)", NUM, ""),
 ("cash", "Add: cash", "=Cash", NUM, ""),
 ("eq", "Equity value at 30 Jun 2026", "=B{ev}+B{debt}+B{sub}+B{hyb}+B{cash}", NUM, "The funding gap (Build sheet) is already charged through negative free cash flow; new equity only moves value between holders if issued away from fair value."),
 ("v30", "Value per share at 30 Jun 2026", "=B{eq}/Shares", DOL, ""),
 ("days", "Days to the valuation date", "=Val_Date-BS_Date", "0", ""),
 ("roll", "Roll-forward at the cost of equity", "=(1+Ke)^(B{days}/365)", "0.0000", "NEXTDC pays no dividend, so value accrues at Ke."),
 ("vps", "DCF value per share at the valuation date", "=B{v30}*B{roll}", DOL, "Headline DCF value."),
 ("up", "Value vs price", "=B{vps}/Price-1", PCT1, ""),
 ("tp", "12-month target price = DCF value x (1 + Ke)", "=B{vps}*(1+Ke)", DOL, "No dividend, so the full cost of equity accrues in the price."),
 ("tpup", "Target price vs price", "=B{tp}/Price-1", PCT1, ""),
 ("rating", "Rating (12-month target vs price: BUY above +15%, SELL below -15%)", '=IF(B{tpup}>0.15,"BUY",IF(B{tpup}<-0.15,"SELL","HOLD"))', "@", "A total-return target carries a year of Ke, so the bands are asymmetric on value today: BUY needs value about 3% above the price, SELL about 24% below."),
 ("mimp", "Exit multiple the price implies (WACC held)", f"=((Price/B{{roll}}*Shares-(B{{debt}}+B{{sub}}+B{{hyb}}+B{{cash}}))-B{{pv}})/(B{{ebn}}*(1+WACC)^-{TT})", X, "Closed form: the terminal multiple that makes the DCF equal the price."),
 ("cinv", "Capital reconciliation: capex to date + FY27 to FY30 development capex", f"=Capex_LB_ToDate+Capex_Fit_ToDate+SUMPRODUCT({DEVR},--({YR}<=Book_FY))", NUM, "Everything invested to deliver the FY30 book. FY28+ capex covers only the modelled MW (the contracted book plus New_MW a year); spending on the rest of the 3GW pipeline would come with matching contracts and value, so it is left out on both sides."),
 ("cbuilt", "Built MW at the end of the order-book period", f"=INDEX({BLTR},Book_FY-Base_FY)", NUM1, ""),
 ("cpmw", "Cumulative cost per built MW (A$m)", "=B{cinv}/B{cbuilt}", "0.00", "Above Cost_MW (incremental): history carries land banked for the 3GW pipeline."),
 ("cpbill", "Cumulative cost per contracted billing MW (A$m)", "=B{cinv}/Contracted", "0.00", "Higher again, because built capacity runs 10% ahead of billing."),
 ("yocb", "Yield on all capital invested, on the FY30 contracted EBITDA", "=Contracted_EBITDA/B{cinv}", PCT1, "Below the 10% facility target because of land banks, the build buffer and corporate costs."),
]
DV = {k: 3 + i for i, (k, *_r) in enumerate(d)}
for i, (k, t, f, fm, n) in enumerate(d):
    rr = 3 + i; dc.cell(rr, 1, t); c = dc.cell(rr, 2, f.format(**DV)); c.number_format = fm; dc.cell(rr, 3, n).font = I
for k in ("ev", "eq", "vps", "tp", "rating"): dc.cell(DV[k], 1).font = B; dc.cell(DV[k], 2).font = B
defname("EV", dc, "B", DV["ev"]); defname("DCF_PS", dc, "B", DV["vps"]); defname("Roll", dc, "B", DV["roll"]); defname("Implied_Mult", dc, "B", DV["mimp"])
defname("TP_12m", dc, "B", DV["tp"]); defname("Rating", dc, "B", DV["rating"])
defname("EqBridge", dc, "B", DV["debt"])  # first bridge cell
BRIDGE = f"(DCF!B{DV['debt']}+DCF!B{DV['sub']}+DCF!B{DV['hyb']}+DCF!B{DV['cash']})"
# Implied WACC (Newton) at the base exit multiple
r0 = 3 + len(d) + 2
dc.cell(r0, 1, "Market-implied WACC at the model's exit multiple (Newton's method)").font = SEC
def gor(w): return f"(DCF!B{DV['ssf']}*(1+{w})^0.5/({w}-TV_g))"
def val_at(w): return f"((SUMPRODUCT({FCF},{INX},(1+{w})^(-{TP}))+IF(TV_Method=1,TV_Mult*DCF!B{DV['ebn']},{gor(w)})*(1+{w})^-{TT}+{BRIDGE})/Shares*Roll)"
def der_at(w): return (f"((SUMPRODUCT({FCF},{INX},-{TP}*(1+{w})^(-{TP}-1))+IF(TV_Method=1,TV_Mult*DCF!B{DV['ebn']}*-{TT}*(1+{w})^(-{TT}-1),"
                       f"DCF!B{DV['ssf']}*(0.5*(1+{w})^-0.5/({w}-TV_g)-(1+{w})^0.5/({w}-TV_g)^2)*(1+{w})^-{TT}-{TT}*{gor(w)}*(1+{w})^(-{TT}-1)))/Shares*Roll)")
GR = [0.05 + 0.01 * k for k in range(9)]
dc.cell(r0, 4, "Start grid: rate").font = B; dc.cell(r0, 5, "Value less price").font = B
for k, g in enumerate(GR):
    dc.cell(r0 + 1 + k, 4, g).number_format = PCT1
    dc.cell(r0 + 1 + k, 5, f"=ABS({val_at('D' + str(r0 + 1 + k))}-Price)").number_format = "0.00"
dc.cell(r0 + 1, 1, "Start (closest grid rate)"); dc.cell(r0 + 1, 2, f"=INDEX(D{r0 + 1}:D{r0 + len(GR)},MATCH(MIN(E{r0 + 1}:E{r0 + len(GR)}),E{r0 + 1}:E{r0 + len(GR)},0))")
for s in range(6):
    rr = r0 + 2 + s; p = f"B{rr - 1}"; dc.cell(rr, 1, f"Newton step {s + 1}")
    dc.cell(rr, 2, f"={p}-({val_at(p)}-Price)/{der_at(p)}")
for rr in range(r0 + 1, r0 + 8): dc.cell(rr, 2).number_format = "0.0000%"
dc.cell(r0 + 8, 1, "Result").font = B; dc.cell(r0 + 8, 2, f"=B{r0 + 7}").number_format = PCT; defname("Implied_WACC", dc, "B", r0 + 8)
dc.cell(r0 + 9, 1, "Residual: value at the result less the price (A$)"); dc.cell(r0 + 9, 2, f"={val_at('B' + str(r0 + 8))}-Price").number_format = "0.000000"
RES_IW = r0 + 9
dc.freeze_panes = "A3"

# ======================================================================= Comps
cp = wb.create_sheet("Comps")
for cc, w in zip("ABCDEFGHI", (34, 12, 10, 14, 14, 14, 11, 10, 90)): cp.column_dimensions[cc].width = w
cp["A1"] = "Trading comparables (LSEG Workspace, 27-29 Nov 2026)"; cp["A1"].font = T
header(cp, 3, ["Company", "Ticker", "5Y beta", "Market cap (m, local)", "EV (m, local)", "EV/EBITDA (basis in note)", "Include (1/0)", "REIT (1/0)", "Note"])
peers = [("Equinix", "EQIX.O", 0.96, 97490, 118935, 20.72, 1, 1, "Global interconnection and colocation leader. US REIT, no entity tax. NTM."),
         ("Digital Realty", "DLR.N", 1.01, 63240, 84061, 19.81, 1, 1, "Global wholesale and hyperscale. US REIT, no entity tax. NTM."),
         ("Macquarie Technology", "MAQ.AX", None, 1300, None, 11.84, 1, 0, "ASX. Data centres plus telecom and cloud services, so a blended multiple. LSEG FY1 (Jun-2027) basis, close to NTM."),
         ("GDS Holdings", "GDS.O", 0.64, 2840, None, 10.81, 0, 0, "Nasdaq. China data centres, carrying a China regulatory and funding discount. Shown for reference and excluded: LSEG gives it on a TTM basis (the NTM field was unclear), so it does not match NEXTDC's NTM EBITDA."),
         ("Iron Mountain", "IRM.N", 1.23, 31080, 49253, 16.17, 0, 1, "Records storage dominates; reference only, excluded."),
         ("NEXTDC", "NXT.AX", 1.43, 7260, 9746, 38.82, 0, 0, "Subject company. LSEG NTM (FY1 34.74x). Reconciled below.")]
for i, p in enumerate(peers):
    rr = 4 + i
    for j, v in enumerate(p):
        c = cp.cell(rr, 1 + j, v)
        if 1 < j < 8: mark(c)
    cp.cell(rr, 4).number_format = NUM; cp.cell(rr, 5).number_format = NUM; cp.cell(rr, 6).number_format = X
P1, PN = 4, 3 + len(peers); NXR = PN
cp.cell(PN + 1, 1, "Average of included peers").font = B
cp.cell(PN + 1, 6, f"=SUMPRODUCT(F{P1}:F{PN},G{P1}:G{PN})/SUM(G{P1}:G{PN})").number_format = X
cp.cell(PN + 2, 1, "Low of included peers"); cp.cell(PN + 2, 6, f"=_xlfn.MINIFS(F{P1}:F{PN},G{P1}:G{PN},1)").number_format = X
cp.cell(PN + 3, 1, "High of included peers"); cp.cell(PN + 3, 6, f"=_xlfn.MAXIFS(F{P1}:F{PN},G{P1}:G{PN},1)").number_format = X
cp.cell(PN + 4, 1, "Average of included REIT peers").font = B
cp.cell(PN + 4, 6, f"=SUMPRODUCT(F{P1}:F{PN},G{P1}:G{PN},H{P1}:H{PN})/SUMPRODUCT(G{P1}:G{PN},H{P1}:H{PN})").number_format = X
cp.cell(PN + 5, 1, "Tax factor: NEXTDC's after-tax / pre-tax steady-state free cash flow")
cp.cell(PN + 5, 6, f"=1-(1-DCF!B{DV['ssf']}/(DCF!B{DV['ebn']}*(1-Maint_Pct)-DCF!B{DV['rep']}))*(1-Gamma)").number_format = "0.000"
cp.cell(PN + 5, 9, "A REIT's EBITDA reaches holders untaxed at entity level; NEXTDC pays 30% on the same book, so a REIT multiple overstates what NEXTDC's EBITDA is worth by this factor. Before imputation it equals 1 - tax rate, because in steady state tax depreciation matches reinvestment; imputation credits (gamma, Inputs) offset part of the tax for domestic holders. Not modelled: US holders pay ordinary income tax on REIT distributions, which narrows the gap further, so 14x is a lower bound.").font = I
cp.cell(PN + 6, 1, "REIT average, tax-adjusted to a 30% taxpayer").font = B
cp.cell(PN + 6, 6, f"=F{PN + 4}*F{PN + 5}").number_format = X
cp.cell(PN + 6, 9, "The exit multiple (Inputs TV_Mult) sits between this and the raw REIT average.").font = I
cp.cell(PN + 7, 1, "REIT average, tax-adjusted at the upper gamma (Inputs Gamma_Hi)")
cp.cell(PN + 7, 6, f"=F{PN + 4}*(1-(1-DCF!B{DV['ssf']}/(DCF!B{DV['ebn']}*(1-Maint_Pct)-DCF!B{DV['rep']}))*(1-Gamma_Hi))").number_format = X
REITX, REITA, REITG = PN + 6, PN + 4, PN + 7
RA = PN + 9
cp.cell(RA, 1, "Application to NEXTDC").font = SEC
ntm_w = "MIN(1,MAX(0,(DATE(Base_FY+1,6,30)-Val_Date)/365))"
BOOKFCF = f"SUMPRODUCT({FCF},--({YR}<=Book_FY),(1+WACC)^(-{TP}))"
app = [
 ("ntm", "NTM EBITDA (FY27 and FY28 weighted by days from the valuation date)", f"={ntm_w}*INDEX({EBI},1)+(1-{ntm_w})*INDEX({EBI},2)", NUM1),
 ("lo", "Value per share at the peer low multiple (NTM)", f"=(F{PN + 2}*{{ntm}}+{BRIDGE})/Shares", DOL),
 ("mid", "Value per share at the peer average multiple (NTM)", f"=(F{PN + 1}*{{ntm}}+{BRIDGE})/Shares", DOL),
 ("hi", "Value per share at the peer high multiple (NTM)", f"=(F{PN + 3}*{{ntm}}+{BRIDGE})/Shares", DOL),
 ("fy30", "FY30 contracted book at the REIT average: end-FY30 EV = multiple x FY31 EBITDA, discounted at WACC, plus PV of FY27-FY30 free cash flow, rolled to the valuation date", f"=(F{REITA}*INDEX({EBI},Book_FY-Base_FY+1)*(1+WACC)^-(Book_FY-Base_FY)+{BOOKFCF}+{BRIDGE})/Shares*Roll", DOL),
 ("fy30t", "... at the tax-adjusted REIT average", f"=(F{REITX}*INDEX({EBI},Book_FY-Base_FY+1)*(1+WACC)^-(Book_FY-Base_FY)+{BOOKFCF}+{BRIDGE})/Shares*Roll", DOL),
 ("nxtm", "NEXTDC's own NTM EV / EBITDA on the model's NTM EBITDA", "=NXT_EV/{ntm}", X),
 ("lsege", "NTM EBITDA implied by LSEG's 38.8x (EV / multiple)", f"=NXT_EV/F{NXR}", NUM1),
 ("lsegg", "LSEG-implied NTM EBITDA vs the model's (guidance-based) NTM EBITDA", "={lsege}/{ntm}-1", PCT1),
]
AV = {k: RA + 1 + i for i, (k, *_r) in enumerate(app)}
for i, (k, t, f, fm) in enumerate(app):
    rr = RA + 1 + i; cp.cell(rr, 1, t).alignment = Alignment(wrap_text=True, vertical="top"); c = cp.cell(rr, 6, f.format(**{kk: f"F{v}" for kk, v in AV.items()})); c.number_format = fm
cp.cell(AV["ntm"], 9, "A current peer multiple applied to a company growing EBITDA about 2.5x by FY30 understates value; the FY30-book rows address that.").font = I
cp.cell(AV["fy30"], 9, "The market prices NEXTDC on its contracted book, not FY27 earnings. Same date basis as the DCF (valuation date).").font = I
cp.cell(AV["lsege"], 9, "Well below FY27 guidance (A$385-410m): LSEG's consensus is stale or on another EBITDA definition (its FY27 revenue of A$590.8m is also below the A$615-640m guidance). The model uses guidance.").font = I

# ======================================================================= Precedents (verified sources only; see the Source column)
pc = wb.create_sheet("Precedents")
for cc, w in zip("ABCDEFGHIJ", (24, 26, 11, 12, 11, 20, 12, 10, 10, 90)): pc.column_dimensions[cc].width = w
pc["A1"] = "Precedent transactions: data-centre platforms"; pc["A1"].font = T
header(pc, 3, ["Target", "Acquirer", "Announced", "EV (bn, local)", "EV / EBITDA", "EBITDA basis", "Capacity (MW)", "EV / MW (m)", "Include multiple (1/0)", "Source and basis"])
PREC = json.load(open(__file__.replace("build_nxt.py", "nxt_precedents.json")))
for i, p in enumerate(PREC):
    rr = 4 + i
    vals = [p["target"], p["acquirer"], p["date"], p["ev"], p.get("mult"), p.get("basis"), p.get("mw"), None, p.get("inc", 1), p["src"]]
    for j, v in enumerate(vals):
        c = pc.cell(rr, 1 + j, v)
        if j in (3, 4, 6, 8): mark(c)
    pc.cell(rr, 10).alignment = Alignment(wrap_text=True, vertical="top")
    pc.cell(rr, 8, f'=IF(ISNUMBER(G{rr}),D{rr}*1000/G{rr},"")').number_format = "0.0"
    pc.cell(rr, 4).number_format = "0.0"; pc.cell(rr, 5).number_format = X
Q1, QN = 4, 3 + len(PREC)
pc.cell(QN + 1, 1, "Average of included multiples").font = B
pc.cell(QN + 1, 5, f'=IFERROR(SUMPRODUCT(--ISNUMBER(E{Q1}:E{QN}),E{Q1}:E{QN},I{Q1}:I{QN})/SUMPRODUCT(--ISNUMBER(E{Q1}:E{QN}),I{Q1}:I{QN}),0)').number_format = X
pc.cell(QN + 1, 10, "Returns 0 if no multiple is included; Checks flags that case.").font = I
pc.cell(QN + 2, 1, "Low of included multiples"); pc.cell(QN + 2, 5, f'=_xlfn.MINIFS(E{Q1}:E{QN},I{Q1}:I{QN},1)').number_format = X
pc.cell(QN + 3, 1, "High of included multiples"); pc.cell(QN + 3, 5, f'=_xlfn.MAXIFS(E{Q1}:E{QN},I{Q1}:I{QN},1)').number_format = X
pc.cell(QN + 4, 1, "Average EV per MW (rows with capacity)"); pc.cell(QN + 4, 5, f"=AVERAGE(H{Q1}:H{QN})").number_format = "0.0"
QA = QN + 6
pc.cell(QA, 1, "Application (control values, so read as takeover values)").font = SEC
DEV_BOOK = f"SUMPRODUCT({DEVR},--({YR}<=Book_FY))"
qap = [
 ("Low: lowest included multiple on NEXTDC's FY26 (LTM) EBITDA", f"=(E{QN + 2}*EBITDA_FY26+{BRIDGE})/Shares", DOL, "CoreSite's multiple is on run-rate EBITDA; NEXTDC's nearest equivalents are LTM (low end, stale for a company doubling EBITDA) and NTM (high end)."),
 ("High: highest included multiple on NEXTDC's NTM EBITDA", f"=(E{QN + 3}*Comps!F{AV['ntm']}+{BRIDGE})/Shares", DOL, "Priced in 2021 at near-zero rates; treat as an upper bound."),
 ("EV per MW basis: AirTrunk EV per committed MW x NEXTDC contracted MW, less NEXTDC's FY27-FY30 development capex", f"=(E{QN + 4}*Contracted-{DEV_BOOK}+{BRIDGE})/Shares", DOL, "AirTrunk's EV includes capex for committed projects, so NEXTDC's capex still to spend on its contracted book is deducted (undiscounted) for a like-for-like value."),
 ("Market EV per contracted MW, NEXTDC (A$m)", "=NXT_EV/Contracted", "0.0", "Against about A$30m per MW paid for AirTrunk."),
 ("NEXTDC like-for-like: (market EV + FY27-FY30 development capex) / contracted MW (A$m)", f"=(NXT_EV+{DEV_BOOK})/Contracted", "0.0", "Comparable with AirTrunk's A$30m, whose EV includes capex for committed projects."),
 ("AirTrunk's price per MW on NEXTDC's contracted FY30 book (740.1MW), as a multiple of FY31 EBITDA", f"=E{QN + 4}*Contracted/INDEX({EBI},Book_FY-Base_FY+1)", X, "Quantifies the scarcity premium: what a control buyer paid per MW, expressed on NEXTDC's own run-rate EBITDA."),
]
PQ = {}
for i, (t, f, fm, n) in enumerate(qap):
    rr = QA + 1 + i; pc.cell(rr, 1, t).alignment = Alignment(wrap_text=True, vertical="top"); pc.cell(rr, 5, f).number_format = fm; pc.cell(rr, 10, n).font = I
    PQ[i] = rr

# ======================================================================= Sensitivity
se = wb.create_sheet("Sensitivity")
se.column_dimensions["A"].width = 58
for cc in "BCDEFGHI": se.column_dimensions[cc].width = 12
se["A1"] = "Sensitivity: DCF value per share at the valuation date"; se["A1"].font = T
c = se.cell(2, 1, "WACC step"); c = se.cell(2, 2, 0.005); mark(c); c.number_format = PCT
c = se.cell(2, 3, "Multiple step"); c = se.cell(2, 4, 2.0); mark(c); c.number_format = "0.0"
se.cell(4, 1, "WACC (rows) x exit EV/EBITDA (columns)").font = SEC
for j in range(7):
    se.cell(5, 2 + j, f"=TV_Mult+({j}-3)*$D$2").number_format = X
for i in range(7):
    rr = 6 + i; se.cell(rr, 1, f"=WACC+({i}-3)*$B$2").number_format = PCT
    for j in range(7):
        cl = L(2 + j); w = f"$A{rr}"; m = f"{cl}$5"
        se.cell(rr, 2 + j, f"=(SUMPRODUCT({FCF},{INX},(1+{w})^(-{TP}))+IF(TV_Method=1,{m}*DCF!$B${DV['ebn']},DCF!$B${DV['ssf']}*(1+{w})^0.5/({w}-TV_g))*(1+{w})^-{TT}+{BRIDGE})/Shares*Roll").number_format = DOL
se.cell(13, 1, "Centre cell (row 9, column E) is the base case. Rows move WACC in 0.5% steps (rows 7 and 11 are -/+1%). With TV_Method 2 (Gordon) the columns do not apply and each row repeats across.").font = I
se.cell(15, 1, "Scenarios and tornado: pasted from full recalculations (run_nxt.py), grey cells. Checks re-tests the Base row; re-run run_nxt.py after changing any input.").font = SEC
header(se, 16, ["Case", "DCF value", "Implied WACC", "Exit multiple implied by price", "Change vs base", "12-month target", "New equity to FY2045 (A$m)"])
SC = {}; R_PB = None
if PASTE:
    for i, row in enumerate(PASTE["rows"]):
        rr = 17 + i; se.cell(rr, 1, row["label"])
        for j, kk in enumerate(["vps", "iw", "mimp"]):
            c = se.cell(rr, 2 + j, row[kk]); c.font = PST; c.fill = PSF; c.number_format = [DOL, PCT, X][j]
        c = se.cell(rr, 6, row["tp"]); c.font = PST; c.fill = PSF; c.number_format = DOL
        c = se.cell(rr, 7, row["eqn"]); c.font = PST; c.fill = PSF; c.number_format = NUM
        if row.get("scenario"): SC[row["scenario"]] = rr
    for i in range(len(PASTE["rows"])): se.cell(17 + i, 5, f"=B{17 + i}-$B${SC[2]}").number_format = '+"A$"0.00;-"A$"0.00;"A$"0.00'
    R_PB = 17 + len(PASTE["rows"]) + 1
    se.cell(R_PB, 1, "Price used for the pasted runs"); c = se.cell(R_PB, 2, PASTE["price"]); c.font = PST; c.fill = PSF; c.number_format = DOL

# ======================================================================= Cover
cv["A1"] = "NEXTDC (ASX: NXT) · Capacity build-out DCF, trading comparables and precedents"; cv["A1"].font = T
cv["A2"] = "Self-directed model by Kepler Lava. Built from NEXTDC's FY26 results (27 Aug 2026) and LSEG market data. Not investment advice."
cv["A4"] = "Thesis (live)"; cv["A4"].font = SEC
EQN = R["Cumulative new equity raised"]; NDE = R["Net debt / EBITDA"]; DIL = R["Dilution of shares on issue"]
def TX(x, f): return f'TEXT({x},"{f}")'
cv["A5"] = ('="NEXTDC has contracted 740MW, four times what it bills today, and guides to billing all of it by FY30. Building that book takes about A$"&'
            + TX(f"SUMPRODUCT({DEVR},--({YR}<=Book_FY))/1000", "0.0") + '&"bn of development capex over FY27-FY30, so free cash flow is negative until the capacity bills. Holding net debt to "&' + TX("ND_Cap", "0.0")
            + '&"x next-year EBITDA, the schedule needs about A$"&' + TX(f"MAX(Build!{FC1}{EQN}:{FCN}{EQN})/1000", "0.0") + '&"bn of new equity to FY2045 ("&IF(' + f"INDEX(Build!{FC1}{EQN}:{FCN}{EQN},2)>=0.99*MAX(Build!{FC1}{EQN}:{FCN}{EQN})" + ',"all of it by FY28, as the A$5bn FY27 program lands","A$"&' + TX(f"INDEX(Build!{FC1}{EQN}:{FCN}{EQN},2)/1000", "0.0")
            + '&"bn of it by FY28")&"), about "&' + TX(f"MAX(Build!{FC1}{DIL}:{FCN}{DIL})", "0%") + '&" dilution with a "&' + TX("Raise_Disc", "0.0%") + '&" raise discount; the DCF already charges that capex, so equity raised near fair value moves little value. This is a discounted exit-multiple valuation: at a "&' + TX("WACC", "0.0%")
            + '&" CAPM WACC and a "&' + TX("TV_Mult", "0.0") + '&"x exit multiple in FY"&TV_Year&" the model gives A$"&' + TX("DCF_PS", "0.00") + '&" a share and a 12-month target of A$"&' + TX("TP_12m", "0.00") + '&" against A$"&' + TX("Price", "0.00")
            + '&" ("&' + TX(f"DCF!B{DV['tpup']}", "+0%;-0%") + '&"). The rating turns on the multiple: the price implies "&' + TX("Implied_Mult", "0.0") + '&"x (or a "&' + TX("Implied_WACC", "0.0%")
            + '&" WACC), so the "&Rating&" rests on "&' + TX("TV_Mult", "0.0") + '&"x against "&' + TX("Implied_Mult", "0.0") + '&"x. Bounds on that multiple: the REIT peers trade at "&' + TX(f"Comps!F{REITA}", "0.0")
            + '&"x but pay no entity tax; scaled for NEXTDC\'s 30% tax they are worth "&' + TX(f"Comps!F{REITX}", "0.0") + '&"x with no value on franking credits and "&' + TX(f"Comps!F{REITG}", "0.0")
            + '&"x at a gamma of "&' + TX("Gamma_Hi", "0.0") + '&". Against that, Blackstone paid about A$"&' + TX(f"Precedents!E{QN + 4}", "0") + '&"m per committed MW for AirTrunk, which on NEXTDC\'s contracted FY30 book is "&' + TX(f"Precedents!E{PQ[5]}", "0.0")
            + '&"x FY31 EBITDA; on the same basis (market EV plus capex still to spend on the book) NEXTDC trades at A$"&' + TX(f"Precedents!E{PQ[4]}", "0.0") + '&"m per contracted MW, and AirTrunk\'s price applied to NEXTDC is worth A$"&' + TX(f"Precedents!E{PQ[2]}", "0.00") + '&" a share: the scarcity premium for powered capacity. The intrinsic steady-state book is worth only "&'
            + TX(f"DCF!B{DV['tvgx']}", "0.0") + '&"x at the model WACC ("&' + TX(f"DCF!B{DV['tvgmx']}", "0.0") + '&"x at the mature-peer WACC), so any multiple near 20x prices in a lower rate than CAPM gives. Separately, the FY30 book at peer multiples is worth A$"&'
            + TX(f"Comps!F{AV['fy30t']}", "0.00") + '&"-"&' + TX(f"Comps!F{AV['fy30']}", "0.00") + '&", a range that straddles the price. Rating rule: 12-month target vs price, BUY above +15%, SELL below -15%."')
cv["A5"].alignment = Alignment(wrap_text=True, vertical="top"); cv.row_dimensions[5].height = 165
cv["A7"] = "Key outputs"; cv["A7"].font = SEC
outs = [("DCF value per share (valuation date)", "=DCF_PS", DOL), ("12-month target price", "=TP_12m", DOL), ("Share price", "=Price", DOL),
        ("Target vs price", f"=DCF!B{DV['tpup']}", PCT1), ("Rating", "=Rating", "@"), ("Consensus target", "=Consensus_TP", DOL),
        ("WACC (build-out stage)", "=WACC", PCT), ("Cost of equity", "=Ke", PCT), ("Equity beta", "=Beta", "0.00"),
        ("Enterprise value, 30 Jun 2026 (A$m)", "=EV", NUM), ("Terminal value share of EV", f"=DCF!B{DV['tvsh']}", PCT1),
        ("Exit multiple the price implies", "=Implied_Mult", X), ("WACC the price implies", "=Implied_WACC", PCT),
        ("REIT peer average, tax-adjusted", f"=Comps!F{REITX}", X),
        ("Steady-state Gordon value / EBITDA at the model WACC", f"=DCF!B{DV['tvgx']}", X), ("... at the mature-stage WACC", f"=DCF!B{DV['tvgmx']}", X),
        ("Discount rate the exit multiple embeds for mature cash flows", f"=DCF!B{DV['gimp']}", PCT),
        ("Cumulative new equity to FY2045 at the leverage cap (A$m)", f"=MAX(Build!{FC1}{EQN}:{FCN}{EQN})", NUM), ("... of which by FY2028 (A$m)", f"=INDEX(Build!{FC1}{EQN}:{FCN}{EQN},2)", NUM), ("Peak net debt / EBITDA", f"=MAX(Build!{FC1}{NDE}:{FCN}{NDE})", '0.0"x"'), ("All checks", "=All_Checks", "@")]
for i, (t, f, fm) in enumerate(outs):
    cv.cell(8 + i, 1, t); c = cv.cell(8 + i, 2, f); c.number_format = fm; c.font = B
R_ALL = 8 + len(outs) - 1
defname("Equity_Need", cv, "B", 8 + [t for t, *_ in outs].index("Cumulative new equity to FY2045 at the leverage cap (A$m)"))
R_FF = 8 + len(outs) + 1
cv.cell(R_FF, 1, "Football field (A$ per share)").font = SEC
header(cv, R_FF + 1, ["Method", "Low", "High", "Bar length (chart)", "Date basis", "Chart low (floored at 0)"])
ff = [("DCF, WACC -/+ 1%", "=Sensitivity!E11", "=Sensitivity!E7", "Valuation date"),
      ("DCF, exit multiple -/+ 4x", "=Sensitivity!C9", "=Sensitivity!G9", "Valuation date"),
      ("DCF, Bear to Bull (pasted)", f"=Sensitivity!B{SC[1]}" if SC else 0, f"=Sensitivity!B{SC[3]}" if SC else 0, "Valuation date"),
      ("12-month target price (DCF x (1 + Ke))", "=TP_12m", "=TP_12m", "12 months forward"),
      ("Trading comps on NTM EBITDA, peer low to high", f"=Comps!F{AV['lo']}", f"=Comps!F{AV['hi']}", "Valuation date, market multiples"),
      ("FY30 contracted book, REIT average tax-adjusted (gamma input) to raw", f"=Comps!F{AV['fy30t']}", f"=Comps!F{AV['fy30']}", "Valuation date"),
      ("Precedent EV/EBITDA (CoreSite 2021), LTM to NTM", f"=Precedents!E{PQ[0]}", f"=Precedents!E{PQ[1]}", "Control value, 2021 deal multiple"),
      ("Precedent EV per MW (AirTrunk 2024), less capex to spend", f"=Precedents!E{PQ[2]}", f"=Precedents!E{PQ[2]}", "Control value, 2024 deal"),
      ("Consensus target (LSEG)", "=Consensus_TP", "=Consensus_TP", "12 months forward"), ("Share price (thin reference bar)", "=Price", "=Price", "29 Nov 2026")]
FF1 = R_FF + 2
for i, (t, lo, hi, db) in enumerate(ff):
    rr = FF1 + i; cv.cell(rr, 1, t); cv.cell(rr, 2, lo).number_format = DOL; cv.cell(rr, 3, hi).number_format = DOL
    cv.cell(rr, 6, f"=MAX(0,B{rr})").number_format = "0.00"
    cv.cell(rr, 4, f"=MAX(C{rr}-F{rr},0.08)").number_format = "0.00"; cv.cell(rr, 5, db)
FFN = FF1 + len(ff) - 1
cv.cell(FFN + 1, 1, "Chart: bars start at the low floored at zero (a negative value, e.g. the Gordon case, draws from 0) and have a 0.08 minimum length so single-point values show.").font = I
from openpyxl.chart import BarChart, Reference
ch = BarChart(); ch.type = "bar"; ch.grouping = "stacked"; ch.overlap = 100; ch.title = "Football field, A$ per share (valuation date; targets 12 months forward)"; ch.legend = None
ch.add_data(Reference(cv, min_col=6, min_row=FF1 - 1, max_row=FFN), titles_from_data=True)
ch.add_data(Reference(cv, min_col=4, min_row=FF1 - 1, max_row=FFN), titles_from_data=True)
ch.set_categories(Reference(cv, min_col=1, min_row=FF1, max_row=FFN))
ch.series[0].graphicalProperties.noFill = True; ch.series[0].graphicalProperties.line.noFill = True
ch.series[1].graphicalProperties.solidFill = NAVY
ch.y_axis.title = "A$ per share"; ch.x_axis.scaling.orientation = "maxMin"; ch.height = 9; ch.width = 22
cv.add_chart(ch, f"G{R_FF}")
R_HW = FFN + 3
cv.cell(R_HW, 1, "How the model works").font = SEC
how = ["Inputs: every number with its source. V = verified in a named document; A = assumption with rationale; S = switch; F = formula. Blue on cream = input; grey = pasted output of a full model run.",
       "Build: billing MW follow the disclosed order-book conversion (197, 221, 80, 67MW) to 740MW in FY30, then new contracts. Built capacity stays 10% ahead of next year's billing, and the 537MW in progress is completed by FY30 in every case. EBITDA per MW moves from FY27 guidance to the A$1.0bn contracted run-rate by FY30, then escalates.",
       "Capex: FY27 at net guidance; after that, each MW built costs FY30 EBITDA per MW / 10% yield on cost, escalating (reconciled to cumulative cost per MW on the DCF sheet). Tax: 30% on EBITDA less straight-line tax depreciation, with losses carried forward. Funding: cumulative free cash flow against cash, the undrawn senior limit and Hybrid B, giving the equity need, dilution and gearing.",
       "DCF: a discounted exit-multiple valuation. Mid-year discounting of unlevered free cash flow to the exit year, then an exit EV/EBITDA multiple, less senior debt, Sub Notes and Hybrid A, plus cash, rolled forward at Ke; the 12-month target adds a year of Ke. Cross-checks: the steady-state Gordon value of the same book at the build-out and mature-stage WACCs, and the discount rate the exit multiple embeds.",
       "Comps and precedents: peer NTM multiples, the REIT average adjusted for NEXTDC's tax, the FY30 book at peer multiples, CoreSite's control multiple on LTM and NTM EBITDA, and AirTrunk's price per committed MW.",
       "Checks: data reconciliations, calibration lines (true by construction, labelled), capacity limits, tax base and PV roll-forwards, solver residuals and an error sweep. Every line must read OK."]
for i, t in enumerate(how):
    cv.cell(R_HW + 1 + i, 1, f"{i + 1}. {t}").alignment = Alignment(wrap_text=True, vertical="top")
cv.column_dimensions["A"].width = 100; cv.column_dimensions["B"].width = 14; cv.column_dimensions["C"].width = 14; cv.column_dimensions["D"].width = 12; cv.column_dimensions["E"].width = 30

# ======================================================================= Checks
ck = wb.create_sheet("Checks")
ck.column_dimensions["A"].width = 110; ck.column_dimensions["B"].width = 16; ck.column_dimensions["C"].width = 10
ck["A1"] = "Model checks (every line must read OK)"; ck["A1"].font = T
header(ck, 2, ["Check", "Value", "Result"])
D_ = L(C0 + 1); G_ = col(2030); CAL = "Calibration (true by construction): "
bill = R["Billing MW, closing"]; built = R["Built MW, closing"]; PVR = R["PV of free cash flow (explicit period)"]; TBR = R["Tax base, closing"]
ADDR = RNG(R["Built MW added"])
chk = [
 ("Order book sums to contracted less billing (565.1MW)", "=OB_FY27+OB_FY28+OB_FY29+OB_FY30-(Contracted-Bill_FY26)", "ABS(B{r})<0.05"),
 (CAL + "FY30 closing billing equals contracted utilisation", f"=INDEX(Build!{FC1}{bill}:{FCN}{bill},Book_FY-Base_FY)-Contracted", "ABS(B{r})<0.05"),
 (CAL + "FY27 EBITDA equals guidance midpoint", f"=Build!{D_}{ER}-EBITDA_FY27", "ABS(B{r})<1E-9"),
 (CAL + "FY27 net revenue equals guidance midpoint", f"=Build!{D_}{R['Net revenue']}-NetRev_FY27", "ABS(B{r})<1E-9"),
 (CAL + "FY30 exit-rate EBITDA on 740.1MW equals the contracted EBITDA statement", f"=INDEX(Build!{FC1}{R['EBITDA per average billing MW']}:{FCN}{R['EBITDA per average billing MW']},Book_FY-Base_FY)*Contracted-Contracted_EBITDA", "ABS(B{r})<1E-6"),
 (CAL + "FY27 development capex equals net capex guidance", f"=Build!{D_}{R['Development capex']}-(Capex_FY27_Gross-Capex_FY27_Reimb)", "ABS(B{r})<1E-9"),
 ("FY27 MW funded by guided capex fits within capacity already in progress (537MW)", f"=Build!{D_}{R['MW funded by FY27 guided capex']}-InProg_FY26", "B{r}<=0"),
 ("Capacity in progress is completed within the order-book period (MW added FY27 to FY30 less 537MW)", f"=SUMPRODUCT({ADDR},--({YR}<=Book_FY))-InProg_FY26", "B{r}>=0"),
 ("Billing never exceeds built capacity (closing, every year from FY27)", f"=SUMPRODUCT(--(Build!{FC1}{bill}:{FCN}{bill}>Build!{FC1}{built}:{FCN}{built}+1E-9))", "B{r}=0"),
 ("Built capacity never falls", f"=SUMPRODUCT(--(Build!{FC1}{built}:{FCN}{built}<Build!{L(C0)}{built}:{col(Y1 - 1)}{built}-1E-9))", "B{r}=0"),
 ("Billing never exceeds the portfolio's total planned IT power", f"=MAX(Build!{FC1}{bill}:{FCN}{bill})-Total_IT", "B{r}<=0"),
 ("Tax losses never negative", f"=COUNTIF(Build!{FC1}{R['Tax losses, closing']}:{FCN}{R['Tax losses, closing']},\"<0\")", "B{r}=0"),
 ("Tax recomputed independently for the exit year: 30% x max(0, EBITDA - depreciation - losses used)", f"=INDEX({TAXR},TV_Year-Base_FY)-Tax_Rate*MAX(0,INDEX({EBI},TV_Year-Base_FY)-INDEX({DEPR},TV_Year-Base_FY)-INDEX(Build!{FC1}{R['Tax losses used']}:{FCN}{R['Tax losses used']},TV_Year-Base_FY))", "ABS(B{r})<1E-9"),
 ("Tax base rolls forward: FY2045 closing = opening + all capex - all tax depreciation", f"=Build!{FCN}{TBR}-(Tax_Base_FY26+SUM({CAPR})-SUM({DEPR}))", "ABS(B{r})<1E-6"),
 ("Tax depreciation over the horizon never exceeds opening base plus capex", f"=SUM({DEPR})-(Tax_Base_FY26+SUM({CAPR}))", "B{r}<=0"),
 ("Build sheet PV row sums to the DCF PV of free cash flow", f"=SUM(Build!{FC1}{PVR}:{FCN}{PVR})-DCF!B{DV['pv']}", "ABS(B{r})<1E-6"),
 ("EV = Build PV row + terminal value / (1 + WACC)^(exit year - base year)", f"=EV-(SUM(Build!{FC1}{PVR}:{FCN}{PVR})+DCF!B{DV['tv']}/(1+WACC)^(TV_Year-Base_FY))", "ABS(B{r})<1E-6"),
 ("Sensitivity centre cell reproduces the DCF value (either terminal method)", "=Sensitivity!E9-DCF_PS", "ABS(B{r})<1E-9"),
 ("Price-implied exit multiple reproduces the price", f"=IF(TV_Method=1,(DCF!B{DV['pv']}+Implied_Mult*DCF!B{DV['ebn']}*(1+WACC)^-{TT}+{BRIDGE})/Shares*Roll-Price,0)", "ABS(B{r})<1E-9"),
 ("Implied WACC solves (residual)", f"=DCF!B{RES_IW}", "ABS(B{r})<1E-6"),
 ("Gordon value at the embedded discount rate equals the exit-multiple value", f"=DCF!B{DV['ssf']}*(1+DCF!B{DV['gimp']})^0.5/(DCF!B{DV['gimp']}-TV_g)-DCF!B{DV['tvm']}", "ABS(B{r})<1E-6"),
 ("12-month target = DCF value x (1 + Ke), recomputed from the 30 Jun value", f"=TP_12m-DCF!B{DV['v30']}*(1+Ke)^(1+(Val_Date-BS_Date)/365)", "ABS(B{r})<1E-9"),
 (CAL + "Re-levered beta un-levers back to the average asset beta", "=IF(Beta_Method=1,Beta*(1-Gearing)+Beta_D*Gearing-BetaA_Avg,0)", "ABS(B{r})<1E-12"),
 ("Gordon growth below both WACCs; steady-state FCF positive", f"=MIN(WACC-TV_g,WACC_Mature-TV_g,DCF!B{DV['ssf']})", "B{r}>0"),
 ("Exit year inside the horizon", "=TV_Year", "AND(B{r}>=2030,B{r}<=2044)"),
 ("Switches hold valid values", "=TV_Method*100+Beta_Method*10+Hyb_Treat", "AND(OR(TV_Method=1,TV_Method=2),OR(Beta_Method=1,Beta_Method=2),OR(Hyb_Treat=1,Hyb_Treat=2))"),
 ("Football field: low never above high", f"=SUMPRODUCT(--(Cover!B{FF1}:B{FFN}>Cover!C{FF1}:C{FFN}+1E-9))", "B{r}=0"),
 ("FY27-funded MW all complete by FY28 (FY27 + FY28 completions less MW funded)", f"=INDEX({ADDR},1)+INDEX({ADDR},2)-INDEX({RNG(R['MW funded by FY27 guided capex'])},1)", "B{r}>=-1E-9"),
 ("Funding: net debt never above its ceiling; new equity never negative", f"=SUMPRODUCT(--(Build!{FC1}{R['Net debt incl. Sub Notes and Hybrid A, closing']}:{FCN}{R['Net debt incl. Sub Notes and Hybrid A, closing']}>Build!{FC1}{R['Net debt ceiling: lower of the cap x next-year EBITDA and full use of facilities']}:{FCN}{R['Net debt ceiling: lower of the cap x next-year EBITDA and full use of facilities']}+1E-6))+COUNTIF(Build!{FC1}{R['New equity raised in the year']}:{FCN}{R['New equity raised in the year']},\"<0\")", "B{r}=0"),
 ("Funding identity: closing net debt = opening - cumulative FCF after interest - cumulative equity (FY2045)", f"=Build!{FCN}{R['Net debt incl. Sub Notes and Hybrid A, closing']}-(Build!{L(C0)}{R['Net debt incl. Sub Notes and Hybrid A, closing']}-Build!{FCN}{R['Cumulative free cash flow after interest, from FY27']}-Build!{FCN}{R['Cumulative new equity raised']})", "ABS(B{r})<1E-6"),
 ("At least one precedent multiple included", f"=SUMPRODUCT(--ISNUMBER(Precedents!E{Q1}:E{QN}),Precedents!I{Q1}:I{QN})", "B{r}>=1"),
]
SWEEP_ROW = 3 + len(chk)
chk.append(("No error values on any sheet (Inputs, Build, DCF, Comps, Precedents, Sensitivity, Cover, and the checks above)",
            f"=SUMPRODUCT(--ISERROR(Inputs!A1:D140))+SUMPRODUCT(--ISERROR(Build!A1:{FCN}60))+SUMPRODUCT(--ISERROR(DCF!A1:E90))+SUMPRODUCT(--ISERROR(Comps!A1:I40))+SUMPRODUCT(--ISERROR(Precedents!A1:J30))+SUMPRODUCT(--ISERROR(Sensitivity!A1:I50))"
            f"+SUMPRODUCT(--ISERROR(Cover!A1:E{R_ALL - 1}))+SUMPRODUCT(--ISERROR(Cover!A{R_ALL + 1}:E80))+SUMPRODUCT(--ISERROR(Checks!B3:B{SWEEP_ROW - 1}))", "B{r}=0"))
if SC:
    chk.append(("Pasted base row matches the live DCF value, implied WACC, 12-month target, new equity and price. Re-run run_nxt.py after changing inputs.",
                f"=ABS(Sensitivity!B{SC[2]}-DCF_PS)+ABS(Sensitivity!C{SC[2]}-Implied_WACC)+ABS(Sensitivity!B{R_PB}-Price)+ABS(Sensitivity!F{SC[2]}-TP_12m)+ABS(Sensitivity!G{SC[2]}-Equity_Need)/1000", "B{r}<0.0005"))
for i, (t, f, test) in enumerate(chk):
    rr = 3 + i; ck.cell(rr, 1, t); ck.cell(rr, 2, f).number_format = "0.000000"
    ck.cell(rr, 3, f'=IF(ISERROR(B{rr}),"CHECK",IF({test.format(r=rr)},"OK","CHECK"))')
nC = 3 + len(chk)
ck.cell(nC + 1, 1, "All checks").font = B
ck.cell(nC + 1, 3, f'=IF(COUNTIF(C3:C{nC - 1},"OK")={len(chk)},"OK","CHECK")').font = B
defname("All_Checks", ck, "C", nC + 1)
ck.conditional_formatting.add(f"C3:C{nC + 1}", CellIsRule(operator="equal", formula=['"OK"'], fill=PatternFill("solid", fgColor="E3F1E8")))
ck.conditional_formatting.add(f"C3:C{nC + 1}", CellIsRule(operator="equal", formula=['"CHECK"'], fill=PatternFill("solid", fgColor="F7E3E1")))

for ws in wb.worksheets: ws.sheet_view.showGridLines = False
wb.calculation.fullCalcOnLoad = True
wb.save(sys.argv[1]); print("saved", sys.argv[1], "checks", len(chk))
