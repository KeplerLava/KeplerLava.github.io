"""Transurban (ASX: TCL) concession-by-concession DCF, version 3.
Builds TCL_Concession_DCF.xlsx with live formulas.
Run: python3 build_tcl.py <out.xlsx> [json-overrides or -] [pasted-tables.json]
Overrides change Inputs values. run_tcl.py uses them to recalculate this same workbook in
LibreOffice for each scenario and tornado case, then pastes those results into the final file.
"""
import sys, json, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule

OV = json.loads(sys.argv[2]) if len(sys.argv) > 2 and sys.argv[2] not in ("", "-") else {}
PASTE = json.load(open(sys.argv[3])) if len(sys.argv) > 3 else None

NAVY = "173A5E"; GOLD = "9A6B1F"
H = Font(bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor=NAVY)
INP = Font(color="0000CC"); INF = PatternFill("solid", fgColor="FFF8E1")
PST = Font(color="5A4A2A"); PSF = PatternFill("solid", fgColor="E9ECEF")
B = Font(bold=True); T = Font(bold=True, size=14, color=NAVY); I = Font(italic=True, color="5A6773")
SEC = Font(bold=True, color=GOLD)
PCT = "0.00%"; PCT1 = "0.0%"; NUM = "#,##0;(#,##0);–"; NUM1 = "#,##0.0;(#,##0.0);–"; DOL = '"A$"0.00'; X = '0.0"x"'; DT = "dd-mmm-yyyy"

wb = Workbook()
def defname(n, ws, col, row):
    wb.defined_names[n] = DefinedName(n, attr_text=f"'{ws.title}'!${col}${row}")
def header(ws, row, vals, start=1):
    for i, v in enumerate(vals):
        c = ws.cell(row, start + i, v); c.font = H; c.fill = HF; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
def mark_input(c):
    c.font = INP; c.fill = INF

cv = wb.active; cv.title = "Cover"
# ======================================================================= Inputs
ip = wb.create_sheet("Inputs")
ip.column_dimensions["A"].width = 54; ip.column_dimensions["B"].width = 14; ip.column_dimensions["C"].width = 8; ip.column_dimensions["D"].width = 130
header(ip, 1, ["Input", "Value", "Unit", "Source or rationale   (V = verified in the named document; A = analyst assumption, with rationale; S = model switch; F = formula)"])
r = 2
def sec(t):
    global r
    r += 1; ip.cell(r, 1, t).font = SEC; r += 1
def inp(key, label, val, unit, src, fmt=None, formula=False):
    global r
    if key in OV: val = OV[key]
    ip.cell(r, 1, label); c = ip.cell(r, 2, val)
    if not formula: mark_input(c)
    if fmt: c.number_format = fmt
    ip.cell(r, 3, unit); ip.cell(r, 4, src).alignment = Alignment(wrap_text=True, vertical="top")
    defname(key, ip, "B", r); r += 1

PR = "FY26 Results Presentation (13 Aug 2026)"; CR = "FY26 Corporate Report"; Q22 = "Transurban Sep Qtr 2022 update (ASX, 20 Oct 2022)"
TR = "Transurban ASX release 'NSW Toll Reform Direct Deal finalised' (3 Aug 2026)"
sec("Dates and market")
inp("Base_FY", "Base fiscal year (last reported)", 2026, "FY", f"V: {PR}. Fiscal years end 30 June.")
inp("BS_Date", "Balance sheet date", dt.date(2026, 6, 30), "date", "V: FY26 balance date. Debt, securities and asset data are at this date.", DT)
inp("Val_Date", "Valuation date", dt.date(2026, 11, 29), "date", "S: the date of the LSEG price and consensus below.", DT)
inp("Price", "Market price per security", 15.18, "A$", "V: LSEG Workspace, last trade 27 Nov 2026 (pulled 29 Nov). The website re-runs the model on the latest close each trading day.", DOL)
inp("Consensus_TP", "Consensus 12-month target price", 13.70, "A$", "V: LSEG Workspace, mean broker target, pulled 29 Nov 2026. A 12-month-forward price.", DOL)
inp("TP_Spot", "Consensus target discounted to today at the cost of equity", "=(Consensus_TP+DPS_FY27)/(1+Ke)", "A$", "F: a 12-month target is an ex-distribution forward price, so today's equivalent adds the FY27 distributions received over the year and discounts one year at Ke.", DOL, formula=True)
inp("Securities", "Securities on issue", 3120, "m", f"V: {PR}, slide 15 fn 11: 3,120m at 30 Jun 2026.", NUM)
inp("Scenario", "Scenario (1 Bear, 2 Base, 3 Bull)", 2, "#", "S: each scenario moves long-run CPI, long-run traffic, the risk-free rate (through the Fisher link) and the extension probability together.")
sec("Inflation and toll escalation")
inp("CPI_FY27", "Australian CPI, FY27", 0.041, "%", "A: RBA Statement on Monetary Policy, Nov 2026: headline CPI 4.5% (Dec-26) and 3.7% (Jun-27); FY27 taken as the average.", PCT1)
inp("CPI_FY28", "Australian CPI, FY28", 0.026, "%", "A: RBA SMP Nov 2026: 2.7% (Dec-27) and 2.5% (Jun-28); average.", PCT1)
inp("CPI_Bear", "CPI from FY29, Bear", 0.020, "%", "A: bottom of the RBA 2–3% target band.", PCT1)
inp("CPI_Base", "CPI from FY29, Base", 0.025, "%", "A: midpoint of the RBA target band.", PCT1)
inp("CPI_Bull", "CPI from FY29, Bull", 0.030, "%", "A: top of the RBA target band.", PCT1)
inp("US_CPI", "US CPI (North American operating costs)", 0.025, "%", "A: long-run US inflation near the Federal Reserve's 2% PCE target (CPI runs ~0.3–0.5% above PCE).", PCT1)
inp("CL_Fixed", "CityLink fixed escalation", 0.0425, "%", f"V: {Q22} p.2 and fn 24: 1.04597% a quarter (= 1.0104597^4 - 1 = 4.25% a year) from 1 Jul 2019 to 30 Jun 2029, then quarterly CPI, never reduced for deflation. {PR} slide 24 confirms fixed 4.25% escalation.", PCT)
inp("CL_End", "CityLink fixed escalation, last FY", 2029, "FY", "V: as above, to 30 June 2029.")
inp("WCX_Floor", "WestConnex escalation floor", 0.04, "%", f"V: {Q22} p.4 fn 6 and fn 26: annually on 1 Jan by the greater of June CPI or 4% to December 2040, then the greater of CPI or 0%. {TR}: 'Toll escalation remain unchanged across private concessions'.", PCT1)
inp("WCX_End", "WestConnex 4% floor, last FY", 2040, "FY", "V: as above. The last floored step is 1 Jan 2040, inside FY2040.")
inp("CPI4_Floor", "Floor on 'greater of CPI or 4%' roads (Hills M2, Eastern Distributor)", 0.04, "%", f"V: {TR}, analyst notes: Hills M2 'Greater of CPI or 4% p.a (quarterly)'; Eastern Distributor 'Greater of CPI/AWE or 4% per annum (quarterly)'; both unchanged by the reform. AWE is not modelled separately (A).", PCT1)
inp("NA_Price", "North America toll price growth (US$)", 0.030, "%", "A: Express Lanes are dynamically priced, with no contractual escalator: US inflation ~2.5% plus a small real gain from congestion pricing. US$ cash flows stay at the FY26 A$ conversion embedded in Transurban's proportional figures.", PCT1)
sec("Traffic growth")
inp("TrNear_Yrs", "Years at near-term traffic growth", 5, "yrs", "A: FY27 to FY31 use the near-term rates below, then the long-run rate.")
inp("Tr_SYD", "Sydney, near term", 0.012, "%", f"V: {PR}: FY26 Sydney average daily traffic +1.2%.", PCT1)
inp("Tr_MEL", "Melbourne, near term (excluding West Gate Tunnel ramp-up)", 0.015, "%", f"A: {PR} reports Melbourne +3.1% including West Gate Tunnel (WGT) and +0.7% like-for-like; June 2026 +1.5% excluding WGT (V: {TR}). WGT's own ramp-up is separate below.", PCT1)
inp("Tr_BRI", "Brisbane, near term", 0.025, "%", f"V: {PR}: FY26 Brisbane +2.5%.", PCT1)
inp("Tr_NA", "North America, near term", 0.035, "%", f"V: {PR}: FY26 North America average daily traffic +3.5% excluding A25.", PCT1)
inp("TrLT_Bear", "Long-run traffic growth, Australia, Bear", 0.005, "%", "A: half of long-run population growth, with network saturation and remote work.", PCT1)
inp("TrLT_Base", "Long-run traffic growth, Australia, Base", 0.010, "%", "A: close to long-run population growth (ABS Population Projections, medium series, ~1.0–1.3% a year).", PCT1)
inp("TrLT_Bull", "Long-run traffic growth, Australia, Bull", 0.015, "%", "A: population growth plus freight growth (large vehicles +11.8% in June 2026, V: TR release).", PCT1)
inp("TrNA_Bear", "Long-run traffic growth, North America, Bear", 0.010, "%", "A: slower Northern Virginia corridor growth.", PCT1)
inp("TrNA_Base", "Long-run traffic growth, North America, Base", 0.015, "%", "A: Northern Virginia corridor growth.", PCT1)
inp("TrNA_Bull", "Long-run traffic growth, North America, Bull", 0.020, "%", "A: faster corridor growth.", PCT1)
inp("WGT_Ramp2", "West Gate Tunnel ramp-up: extra traffic in FY28", 0.08, "%", "A: new toll roads typically take two to three years to reach steady-state traffic. Applied on top of Melbourne growth.", PCT1)
inp("WGT_Ramp3", "West Gate Tunnel ramp-up: extra traffic in FY29", 0.04, "%", "A: final ramp-up year.", PCT1)
inp("WGT_Opex_Factor", "West Gate Tunnel FY27 opex vs annualised FY26 opex", 0.80, "x", "A: FY26 held ~6.5 months of operation including opening costs, so annualised FY26 opex overstates steady state. Linked into Assets column M.", "0.00")
sec("Operating costs, maintenance and tax")
inp("Opex_Real", "Asset operating cost growth above inflation", 0.005, "%", f"A: {PR} guides FY27 costs below inflation; the long run assumes wages slightly ahead of CPI.", PCT1)
inp("Opex_Var", "Share of operating costs that varies with traffic", 0.30, "%", "A: tolling, customer service and collection costs scale with transactions; operations, systems and overheads are largely fixed.", PCT1)
inp("TollRev_FY26", "FY26 proportional toll revenue", 3982, "A$m", f"V: {CR} p.17; {PR} slide 15.", NUM)
inp("OpEBITDA_FY26", "FY26 proportional operating EBITDA", 3063, "A$m", f"V: {CR} p.17; {PR} slide 15 (excludes A$47m of one-off commercial receipts).", NUM)
inp("Corp_FY26", "FY26 corporate and other costs", 112, "A$m", f"V: {PR}, proportional result by asset: Corporate and other EBITDA (A$112m).", NUM)
inp("Maint_FY26", "FY26 maintenance spend, proportional", 141, "A$m", f"A: proportional maintenance in {PR} free-cash reconciliation (A$141m). The verified controlled-entity figure is A$120m (slide 46); the higher figure is kept because it also covers the equity-accounted roads (tornado tests -20%).", NUM)
inp("Maint_Pct", "Maintenance, % of toll revenue", "=Maint_FY26/TollRev_FY26", "%", "F: held as a share of toll revenue for every asset and year.", PCT, formula=True)
inp("HB_Yrs", "Pre-handback lifecycle period (years before concession end)", 5, "yrs", "A: concession deeds require roads to be handed back in a specified condition, so lifecycle spend rises before expiry.", "0")
inp("HB_Uplift", "Maintenance uplift in the pre-handback period", 0.50, "%", "A: +50% on top of the run-rate maintenance share in the final years.", PCT1)
inp("Corp_Pct", "Corporate costs, % of asset EBITDA", "=Corp_FY26/EBITDA_All_FY26", "%", "F: FY26 corporate costs / FY26 operating EBITDA of all assets and unallocated regional items (Assets sheet). Scales down as concessions end. No tax shield is taken on corporate costs.", PCT, formula=True)
inp("TaxPaid_FY26", "FY26 proportional income tax paid", 60, "A$m", f"V: {PR}, proportional result by asset, fn 4: A$60m, of which Eastern Distributor A$24m, Westlink M7 A$32m, North America A$4m; nil for the tax-consolidated groups.", NUM)
inp("Group_Tax_FY", "FY the tax-shielded groups start paying tax", 2032, "FY", f"A: {PR} slide 55 'Transurban tax groups – estimated timing' shows tax groups moving into tax in the 'Early-2030s' (row mapping of the labels not verified). FY2032 assumed for every asset paying less than the rate below, including North America; the tornado tests FY2028 and FY2040.")
inp("Group_Tax_Phase", "Years to phase tax in after Group_Tax_FY", 3, "yrs", "A: losses and depreciation run out group by group, so the step-up is spread over three years rather than one.")
inp("Group_Tax_Rate", "Cash tax / EBITDA once those groups pay tax", "=INDEX(Assets!P:P,MATCH(\"Westlink M7\",Assets!A:A,0))", "%", "F: Westlink M7 (NorthWestern Roads Group), a mature taxpaying concession, FY26 cash tax / EBITDA. Cash tax is after interest, so the cash flows already carry the debt tax shield. Applied as a floor to every asset (North America pays ~1.8% today; US federal 21% plus state, after interest, assumed similar to M7).", PCT1, formula=True)
sec("Concession extensions")
inp("Ext_Yrs", "Extension applied to the contracted cash flows (years)", 0, "yrs", "S: base 0, contracted terms only. Applies to extension-eligible assets (Assets column R). Must be 0, 5, 10, 15, 20, 25 or 30.")
inp("ExtOpt_Yrs", "Extension option: years if granted", 10, "yrs", "A: Transurban has repeatedly won extensions in return for upgrades (CityLink to 2045 for the West Gate Tunnel; M2, M7, Lane Cove Tunnel and Eastern Distributor to 2048). Measured on top of Ext_Yrs; total capped at 30.")
inp("ExtOpt_Prob_Bear", "Extension option probability, Bear", 0.25, "%", "A: NSW toll reform (TR release) and government scrutiny make new extensions harder.", PCT1)
inp("ExtOpt_Prob_Base", "Extension option probability, Base", 0.50, "%", "A: roughly half of historical experience.", PCT1)
inp("ExtOpt_Prob_Bull", "Extension option probability, Bull", 0.75, "%", "A: close to historical experience; the NSW reform package already funds the M7-M2 widening (V: TR release).", PCT1)
inp("ExtOpt_Prob", "Extension option probability used", "=CHOOSE(Scenario,ExtOpt_Prob_Bear,ExtOpt_Prob_Base,ExtOpt_Prob_Bull)", "%", "F.", PCT1, formula=True)
inp("ExtOpt_Cost", "Extension option: share of value paid away in upgrade capex", 0.50, "%", "A: extensions are granted for funding upgrades, so part of the extra value is spent on construction.", PCT1)
sec("Discount rate")
inp("Rf", "Risk-free rate (10-year CGS), base scenario", 0.048, "%", "A: Australian 10-year government bond yield ~4.8% at 27 Nov 2026 (Trading Economics).", PCT)
inp("Fisher_Link", "Fisher link: change in Rf per 1% change in long-run CPI", 1.0, "x", "A: nominal rates move one-for-one with expected inflation, so Bear and Bull change CPI and the discount rate together.", "0.0")
inp("Rf_Used", "Risk-free rate used", "=Rf+Fisher_Link*(CHOOSE(Scenario,CPI_Bear,CPI_Base,CPI_Bull)-CPI_Base)", "%", "F.", PCT, formula=True)
inp("ERP", "Equity risk premium", 0.060, "%", "A: 6.0%, the standard Australian practitioner premium.", PCT)
inp("Beta_Method", "Asset beta (1 peer average, 2 TCL raw un-levered, 3 TCL Blume un-levered)", 1, "#", "S: method 1 averages the asset betas of three listed toll concessionaires (below).")
inp("Beta_D", "Debt beta", 0.10, "x", "A: BBB-rated infrastructure debt typically carries a beta of 0.05–0.15.", "0.00")
inp("Blume_W", "Blume weight on the raw beta", 0.67, "x", "A: Blume (1975) adjustment: 0.67 x raw + 0.33 x 1.", "0.00")
inp("Gearing", "Target gearing: debt / (debt + equity)", 0.374, "%", f"V: {PR} slide 15: 37.4% (proportional debt / market enterprise value). Under the capital cash flow method the discount rate is the asset return and does not depend on gearing; gearing only splits it into Ke (used for the roll-forward) and the expected debt return.", PCT1)
inp("Beta_TCL", "Transurban 5-year monthly beta", 0.71, "x", "V: LSEG Workspace, 29 Nov 2026.", "0.00")
inp("Beta_ALX", "Atlas Arteria 5-year monthly beta", 0.60, "x", "V: LSEG Workspace, 29 Nov 2026.", "0.00")
inp("ALX_MktCap", "Atlas Arteria market capitalisation", 5740, "A$m", "V: LSEG Workspace, 29 Nov 2026.", NUM)
inp("EURAUD", "EUR/AUD", 1.6445, "A$", "V: Yahoo Finance, 28 Nov 2026 close.", "0.0000")
inp("AUDUSD", "AUD/USD", 0.6651, "US$", "V: Yahoo Finance, 28 Nov 2026 close.", "0.0000")
ALXS = "V: Atlas Arteria H1 2026 results presentation (27 Aug 2026) slides 24 and 27: gross debt less cash at 30 Jun 2026, at ALX's ownership"
for _k, _l, _d, _c, _o, _u in [("APRR", "APRR", 8492.0, 1472.5, 0.308, "€m"), ("ADELAC", "ADELAC", 602.8, 15.7, 0.309, "€m"), ("Warnow", "Warnow Tunnel", 115.0, 8.4, 1.0, "€m"),
                               ("Skyway", "Chicago Skyway", 1575.7, 15.2, 0.667, "US$m"), ("Dulles", "Dulles Greenway", 1076.6, 165.5, 1.0, "US$m")]:
    inp(f"ALX_{_k}_Debt", f"Atlas Arteria: {_l} gross debt (100%)", _d, _u, ALXS + ".", NUM1)
    inp(f"ALX_{_k}_Cash", f"Atlas Arteria: {_l} cash (100%)", _c, _u, ALXS + ".", NUM1)
    inp(f"ALX_{_k}_Own", f"Atlas Arteria: {_l} ownership", _o, "%", ALXS + ".", PCT1)
inp("ALX_EUR_ND", "Atlas Arteria look-through net debt, EUR assets", "=(ALX_APRR_Debt-ALX_APRR_Cash)*ALX_APRR_Own+(ALX_ADELAC_Debt-ALX_ADELAC_Cash)*ALX_ADELAC_Own+(ALX_Warnow_Debt-ALX_Warnow_Cash)*ALX_Warnow_Own", "€m", "F.", NUM, formula=True)
inp("ALX_USD_ND", "Atlas Arteria look-through net debt, US$ assets", "=(ALX_Skyway_Debt-ALX_Skyway_Cash)*ALX_Skyway_Own+(ALX_Dulles_Debt-ALX_Dulles_Cash)*ALX_Dulles_Own", "US$m", "F.", NUM, formula=True)
inp("ALX_CorpCash", "Atlas Arteria corporate cash", 137.5, "A$m", "V: ALX H1 2026 slide 27.", NUM)
inp("ALX_ND", "Atlas Arteria look-through net debt", "=ALX_EUR_ND*EURAUD+ALX_USD_ND/AUDUSD-ALX_CorpCash", "A$m", "F: proportional basis, comparable with Transurban's proportional gearing.", NUM, formula=True)
inp("Beta_GET", "Getlink 5-year monthly beta", 0.59, "x", "V: LSEG Workspace, 29 Nov 2026. Channel Tunnel concessionaire (to 2086).", "0.00")
inp("GET_MktCap", "Getlink market capitalisation", 11176, "€m", "V: LSEG Workspace, 27 Nov 2026.", NUM)
inp("GET_Debt", "Getlink total debt", 5086, "€m", "V: LSEG Workspace capital structure, 27 Nov 2026.", NUM)
inp("GET_Cash", "Getlink cash and short-term investments", 1371, "€m", "V: LSEG: cash 1,194 plus short-term investments 177.", NUM)
inp("GET_ND", "Getlink net debt", "=GET_Debt-GET_Cash", "€m", "F.", NUM, formula=True)
inp("Gearing_Obs", "Transurban observed market gearing", "=Debt/(Debt+Price*Securities)", "%", "F: face-value debt at 30 Jun 2026 / (debt + today's market capitalisation), a proxy for gearing over the beta window (A). The asset beta, and so the value, therefore moves slightly with the share price (at A$10 the contracted value is about A$0.21 higher).", PCT1, formula=True)
inp("BetaA_TCL", "Transurban asset beta", "=Beta_TCL*(1-Gearing_Obs)+Beta_D*Gearing_Obs", "x", "F: un-levered at observed gearing.", "0.000", formula=True)
inp("BetaA_ALX", "Atlas Arteria asset beta", "=(Beta_ALX*ALX_MktCap+Beta_D*ALX_ND)/(ALX_MktCap+ALX_ND)", "x", "F.", "0.000", formula=True)
inp("BetaA_GET", "Getlink asset beta", "=(Beta_GET*GET_MktCap+Beta_D*GET_ND)/(GET_MktCap+GET_ND)", "x", "F.", "0.000", formula=True)
inp("BetaA_Avg", "Average peer asset beta", "=AVERAGE(BetaA_TCL,BetaA_ALX,BetaA_GET)", "x", "F. Vinci (0.98) and Ferrovial are excluded: construction businesses dominate their betas.", "0.000", formula=True)
inp("Beta_A", "Asset beta used", "=CHOOSE(Beta_Method,BetaA_Avg,BetaA_TCL,(Blume_W*Beta_TCL+(1-Blume_W))*(1-Gearing_Obs)+Beta_D*Gearing_Obs)", "x", "F.", "0.000", formula=True)
inp("Beta", "Equity beta at target gearing", "=Beta_A+(Beta_A-Beta_D)*Gearing/(1-Gearing)", "x", "F: re-levered with a debt beta (Conine).", "0.000", formula=True)
inp("Ke", "Cost of equity", "=Rf_Used+Beta*ERP", "%", "F: CAPM. Used for the roll-forward to the valuation date.", PCT, formula=True)
inp("Spread", "Credit spread for new debt", 0.014, "%", "A: about 140bp over CGS for a BBB+/Baa1 issuer at 7–10 years.", PCT)
inp("WACD", "Embedded cost of debt (AUD)", 0.048, "%", f"V: {PR} slide 15: AUD weighted average cost of debt 4.8%.", PCT)
inp("Kd", "Expected return on debt (CAPM with the debt beta)", "=Rf_Used+Beta_D*ERP", "%", "F: the expected return, not the promised yield. The promised yield (risk-free plus spread) includes expected default losses and is used only to price the debt at market value.", PCT, formula=True)
inp("Tax_Shield", "Tax rate on the debt shield in the WACC", 0, "%", "S: capital cash flow method (Ruback, 2002): the cash flows carry tax actually paid, after interest, so the debt shield is already in them and the discount rate is the pre-tax asset return. Adding a shield here would count it twice.", PCT)
inp("WACC", "Discount rate: pre-tax WACC = expected asset return", "=(1-Gearing)*Ke+Gearing*Kd*(1-Tax_Shield)", "%", "F: with Tax_Shield 0 this equals Rf + asset beta x ERP for any gearing (Checks).", PCT, formula=True)
sec("Balance sheet at 30 Jun 2026")
inp("Debt", "Proportional drawn debt (face value)", 27131, "A$m", f"V: {CR} p.17 and p.21; {PR} slide 15. The documents disagree on whether letters of credit are included (CR p.21 fn 2: excluded; CR p.17 fn 4 and PR fn 6: included). Used as reported.", NUM)
inp("WAM", "Weighted average debt maturity", 6.6, "yrs", f"V: {PR} slide 15.", "0.0")
inp("Hedged", "Share of debt fixed or hedged", 0.878, "%", f"V: {PR} slide 15: 87.8%. Floating debt reprices, so it is held at face value.", PCT1)
inp("Debt_Basis", "Debt deducted at (1 market value, 2 face value)", 1, "#", "S: 1 = market value. Transurban's fixed and hedged debt (87.8% hedged, V: slide 15) carries a 4.8% coupon, below today's marginal cost, which is worth something to securityholders.")
inp("Debt_MV", "Market value of debt", "=Debt*(1-Hedged)+Debt*Hedged*(WACD*(1-(1+Rf_Used+Spread)^-WAM)/(Rf_Used+Spread)+(1+Rf_Used+Spread)^-WAM)", "A$m", "F: hedged debt as a bullet bond paying the embedded coupon over the average maturity, priced at the marginal yield (risk-free plus spread); floating debt at face. US$ debt is swapped to A$ (V: slide 15) and priced at A$ rates (A).", NUM, formula=True)
inp("Debt_Used", "Debt deducted", "=IF(Debt_Basis=1,Debt_MV,Debt)", "A$m", "F.", NUM, formula=True)
inp("Cash", "Corporate cash", 400, "A$m", f"A: {PR} debt slide shows ~A$0.4bn of corporate cash; asset-level cash is not disclosed, so net debt may be slightly overstated.", NUM)
inp("DPS_Final", "Final FY26 distribution per security", 0.35, "A$", f"V: {CR} p.21: 35.0c, paid 18 Aug 2026 to holders at 30 Jun 2026, with the DRP suspended (V: {PR} slide 8), so it was paid from corporate liquidity.", DOL)
inp("Dist_Payable", "Final FY26 distribution payable", "=Securities*DPS_Final", "A$m", "F: owed at the balance date and paid before the valuation date, so deducted. The cash that funded it sits in the 30 Jun debt and cash figures, not added again.", NUM, formula=True)
inp("DPS_FY27", "FY27 distribution guidance", 0.72, "A$", f"V: {CR} p.5; {PR} slide 4: 72.0c (+4.3%).", DOL)
sec("Presentation")
inp("Grid_Start", "WACC grid: first WACC", 0.02, "%", "S.", PCT)
inp("Grid_Step", "WACC grid: step", 0.0025, "%", "S.", PCT)
inp("FF_Ext", "Football field: extension years for the high end", 20, "yrs", "S: one of 0, 5, ..., 30.")
inp("Net_Fin_FY26", "FY26 proportional net finance costs", 897, "A$m", f"V: {PR}: net finance costs A$897m. Used only for the FY27 reconciliation to distribution guidance.", NUM)
inp("FreeCash_FY26", "FY26 Free Cash (Transurban definition)", 2111, "A$m", f"V: {PR}: Free Cash A$2,111m (67.7c a security).", NUM)
inp("Rf_2021", "Australian 10-year CGS yield, Sep 2021", 0.013, "%", "A: ~1.2-1.3% at the WestConnex sale (RBA statistical table F2). Used only for the transaction cross-check.", PCT)
inp("WCX_Deal_Date", "WestConnex sale announced", dt.date(2021, 9, 21), "date", "V: Financier Worldwide (21 Sep 2021).", DT)
inp("TW_Start", "WACC x extension table: first WACC", 0.05, "%", "S.", PCT)
inp("TW_Step", "WACC x extension table: step", 0.005, "%", "S.", PCT)
inp("FF_Band", "Football field: WACC band either side", 0.01, "%", "S.", PCT)
inp("WCX_Deal_EV", "WestConnex 100% enterprise value in the 2021 sale", 33000, "A$m", "V: IPE Real Assets (Sep 2021), quoting Transurban's CEO: WestConnex 'had an enterprise value of A$33bn, based on the deal' (the A$11.1bn purchase of the remaining 49%). Basis not given.", NUM)
ip.freeze_panes = "B2"

# ======================================================================= Assets
asx = wb.create_sheet("Assets")
cols = ["Asset", "Market", "Ownership FY26", "FY26 prop. toll revenue", "FY26 prop. operating EBITDA", "FY26 prop. opex", "Concession end date", "Escalation type",
        "Ownership change date", "Ownership after change", "Include (1/0)", "FY27 annual-isation", "FY27 opex factor", "Ramp-up (1/0)", "FY26 tax paid", "Cash tax / EBITDA", "Source and notes", "Extension eligible (1/0)"]
header(asx, 1, cols)
for i, w in enumerate([22, 8, 10, 11, 11, 10, 13, 10, 13, 10, 8, 10, 9, 8, 9, 9, 120, 10]): asx.column_dimensions[L(i + 1)].width = w
asx.row_dimensions[1].height = 45
SRC = f"V: toll revenue and EBITDA {PR} slide 45 and proportional result by asset; expiry year {CR} p.18–20."
D = dt.date
NSWR = f" {TR}: price changes under NSW toll reform are offset by equalisation payments ('Concessionaires remain value neutral'), so status-quo tolls are modelled."
A = [
 ("Hills M2", "SYD", 1.0, 393, 320, D(2048, 6, 30), "CPI4", None, None, 1, 1, 1, 0, 0, SRC + " Expiry month not disclosed: 30 Jun assumed (A). Greater of CPI or 4% a year, quarterly (V: TR release)." + NSWR, 1),
 ("M5 West", "SYD", 1.0, 369, 305, D(2060, 12, 31), "CPI", D(2026, 12, 11), 0.5, 1, 1, 1, 0, 0, f"V: {PR} slides 24, 26 and 44 fn 3: converts to 50% from 11 Dec 2026 inside WestConnex, concession to December 2060. Quarterly Sydney CPI (V: Sep Qtr 2022 fn 23). A: keeps its own escalation and margin after the transfer.", 1),
 ("Lane Cove Tunnel", "SYD", 1.0, 101, 60, D(2048, 6, 30), "CPI", None, None, 1, 1, 1, 0, 0, SRC + " 30 Jun assumed (A). Cars CPI; trucks greater of CPI or 4% (V: TR release); modelled at CPI." + NSWR, 1),
 ("Cross City Tunnel", "SYD", 1.0, 82, 55, D(2035, 6, 30), "CPI", None, None, 1, 1, 1, 0, 0, SRC + " 30 Jun assumed (A). CPI, never reduced for deflation (V: TR release)." + NSWR, 1),
 ("Eastern Distributor", "SYD", 0.751, 119, 90, D(2048, 6, 30), "CPI4", None, None, 1, 1, 1, 0, 24, SRC + " 30 Jun assumed (A). Greater of CPI/AWE or 4% a year, quarterly (V: TR release). Pays tax (A$24m in FY26, V)." + NSWR, 1),
 ("Westlink M7", "SYD", 0.5, 246, 195, D(2048, 6, 30), "CPIN", None, None, 1, 1, 1, 0, 32, SRC + " Excludes the M7-M12 extension (CR p.18 fn 3). 30 Jun assumed (A). 'Tolls escalate or deescalate quarterly by CPI' (V: TR release). Pays tax (A$32m in FY26, V)." + NSWR, 1),
 ("NorthConnex", "SYD", 0.5, 97, 72, D(2048, 6, 30), "CPI", None, None, 1, 1, 1, 0, 0, SRC + " 30 Jun assumed (A). CPI (A: term not restated in the documents read).", 1),
 ("WestConnex", "SYD", 0.5, 508, 405, D(2060, 12, 31), "WCX", None, None, 1, 1, 1, 0, 0, SRC + " M4 253, M8 and M5 East 154, M4-M8 Link 101 (toll); EBITDA 218, 115, 72. December 2060 per PR slide 44 fn 3 for the M5; same month assumed for the other segments (A).", 1),
 ("CityLink", "MEL", 1.0, 1017, 868, D(2045, 1, 14), "CL", None, None, 1, 1, 1, 0, 0, SRC + " End date 14 Jan 2045 (A: concession deed as amended for the West Gate Tunnel; the Corporate Report gives 2045). Fixed 4.25% to Jun 2029, then CPI (V).", 1),
 ("West Gate Tunnel", "MEL", 1.0, 59, 33, D(2045, 1, 14), "CPI", None, None, 1, round(12 / 6.5, 6), "=WGT_Opex_Factor", 1, 0, SRC + " Opened 14 Dec 2025 (V: PR slide 26), so FY26 holds ~6.5 months: FY27 grossed up by 12/6.5. CPI escalation and expiry aligned with CityLink (A).", 1),
 ("Gateway Motorway", "BRI", 0.625, 209, 174, D(2051, 6, 30), "CPI", None, None, 1, 1, 1, 0, 0, SRC + " Operating EBITDA A$174m (reported A$182m includes non-operating items). Annual Brisbane CPI, never reduced for deflation (V: Sep Qtr 2022 fn 25).", 1),
 ("Logan Motorway", "BRI", 0.625, 209, 162, D(2051, 6, 30), "CPI", None, None, 1, 1, 1, 0, 0, SRC + " Annual Brisbane CPI.", 1),
 ("AirportlinkM7", "BRI", 0.625, 109, 82, D(2053, 6, 30), "CPI", None, None, 1, 1, 1, 0, 0, SRC + " Annual Brisbane CPI, applied 1 Jan.", 1),
 ("Clem7", "BRI", 0.625, 53, 35, D(2051, 6, 30), "CPI", None, None, 1, 1, 1, 0, 0, SRC + " Annual Brisbane CPI.", 1),
 ("Legacy Way", "BRI", 0.625, 44, 30, D(2065, 6, 30), "CPI", None, None, 1, 1, 1, 0, 0, SRC + " Annual Brisbane CPI.", 1),
 ("Go Between Bridge", "BRI", 0.625, 9, 7, D(2063, 6, 30), "CPI", None, None, 1, 1, 1, 0, 0, SRC + " Annual Brisbane CPI.", 1),
 ("95 Express Lanes", "NA", 0.5, 195, 141, D(2087, 6, 30), "NA", None, None, 1, 1, 1, 0, round(4 * 141 / 224, 6), SRC + " Includes the 395 Express Lanes. US$264m toll at 100%. Dynamic tolls; opex grows at US CPI. North America tax of A$4m split by EBITDA (A). Not extension-eligible: the concession already runs to 2087.", 0),
 ("495 Express Lanes", "NA", 0.5, 110, 83, D(2087, 6, 30), "NA", None, None, 1, 1, 1, 0, round(4 * 83 / 224, 6), SRC + " US$150m toll at 100%. Not extension-eligible (2087).", 0),
 ("A25 Montreal", "NA", 0.5, 39, 35, D(2042, 6, 30), "NA", None, None, 0, 1, 1, 0, 0, f"V: {PR} slide 6: remaining 50% sold 15 Jun 2026. FY26 figures run to the sale date; excluded from forward cash flows.", 0),
]
NA_ = len(A); F1 = 2; FN = F1 + NA_ - 1
for i, a in enumerate(A):
    rr = F1 + i
    vals = [a[0], a[1], a[2], a[3], a[4], None, a[5], a[6], a[7], a[8], a[9], a[10], a[11], a[12], a[13], None, a[14], a[15]]
    for j, v in enumerate(vals):
        c = asx.cell(rr, j + 1, v)
        if j not in (0, 5, 15, 16) and not (isinstance(v, str) and v.startswith("=")): mark_input(c)
    asx.cell(rr, 6, f"=D{rr}-E{rr}"); asx.cell(rr, 16, f"=IF(E{rr}=0,0,O{rr}/E{rr})")
    for j, f in [(3, PCT1), (4, NUM), (5, NUM), (6, NUM), (7, DT), (9, DT), (10, PCT1), (12, "0.0000"), (13, "0.00"), (15, "0.00"), (16, PCT1)]:
        asx.cell(rr, j).number_format = f
MK = [("SYD", 1928, 1517), ("MEL", 1076, 901), ("BRI", 633, 493), ("NA", 345, 264)]
R_UN = FN + 2; R_ALL = R_UN + 6; R_TOT = R_ALL + 1; R_MK = R_TOT + 2; R_MKF = R_MK + 2; R_MKL = R_MKF + 3
asx.cell(R_UN, 1, "Regional items not allocated to assets (reported region less the asset sum). Kept for reconciliation; excluded from forward cash flows.").font = SEC
for i, (m, tr, eb) in enumerate(MK):
    rr = R_UN + 1 + i; mr = R_MKF + i
    asx.cell(rr, 1, f"Unallocated: {m}"); asx.cell(rr, 2, m)
    asx.cell(rr, 4, f"=D{mr}-G{mr}").number_format = NUM; asx.cell(rr, 5, f"=E{mr}-H{mr}").number_format = NUM
asx.cell(R_ALL, 1, "Total FY26: assets plus unallocated regional items").font = B
asx.cell(R_ALL, 4, f"=SUM(D{F1}:D{FN})+SUM(D{R_UN + 1}:D{R_UN + 4})").number_format = NUM
asx.cell(R_ALL, 5, f"=SUM(E{F1}:E{FN})+SUM(E{R_UN + 1}:E{R_UN + 4})").number_format = NUM
defname("TollRev_All_FY26", asx, "D", R_ALL); defname("EBITDA_All_FY26", asx, "E", R_ALL)
asx.cell(R_TOT, 1, "Total FY26: included assets only").font = B
asx.cell(R_TOT, 4, f"=SUMPRODUCT(D{F1}:D{FN},K{F1}:K{FN})").number_format = NUM
asx.cell(R_TOT, 5, f"=SUMPRODUCT(E{F1}:E{FN},K{F1}:K{FN})").number_format = NUM
asx.cell(R_MK, 1, f"Reported by region (V: EBITDA {PR}, proportional result by asset; toll revenue {CR} p.18–20)").font = SEC
header(asx, R_MK + 1, ["Region", "", "", "Toll revenue", "Operating EBITDA", "Margin", "Asset sum, toll", "Asset sum, EBITDA"])
for i, (m, tr, eb) in enumerate(MK):
    rr = R_MKF + i
    asx.cell(rr, 1, m); c = asx.cell(rr, 4, tr); mark_input(c); c = asx.cell(rr, 5, eb); mark_input(c)
    asx.cell(rr, 6, f"=E{rr}/D{rr}").number_format = PCT1
    asx.cell(rr, 7, f"=SUMIF($B${F1}:$B${FN},A{rr},$D${F1}:$D${FN})").number_format = NUM
    asx.cell(rr, 8, f"=SUMIF($B${F1}:$B${FN},A{rr},$E${F1}:$E${FN})").number_format = NUM
    for cc in (4, 5): asx.cell(rr, cc).number_format = NUM
ESC = ["CPI", "CL", "WCX", "NA", "CPI4", "CPIN"]
dv = DataValidation(type="list", formula1='"' + ",".join(ESC) + '"'); asx.add_data_validation(dv); dv.add(f"H{F1}:H{FN}")
dv2 = DataValidation(type="list", formula1='"SYD,MEL,BRI,NA"'); asx.add_data_validation(dv2); dv2.add(f"B{F1}:B{FN}")
dv3 = DataValidation(type="list", formula1='"0,1"'); asx.add_data_validation(dv3); dv3.add(f"K{F1}:K{FN}"); dv3.add(f"N{F1}:N{FN}"); dv3.add(f"R{F1}:R{FN}")
asx.cell(R_MKL + 2, 1, "Escalation types: CPI = CPI, never reduced for deflation; CPIN = CPI, can fall with deflation (M7); CPI4 = greater of CPI or 4%; CL = CityLink fixed 4.25% to FY29 then CPI; WCX = greater of CPI or 4% to FY40 then CPI; NA = dynamic pricing growth.").font = I
asx.freeze_panes = "B2"

# ======================================================================= Drivers
Y0, Y1 = 2026, 2120; NY = Y1 - Y0 + 1; C0 = 3
def col(y): return L(C0 + (y - Y0))
FC1, FCN = col(Y0 + 1), col(Y1)
dr = wb.create_sheet("Drivers")
dr.column_dimensions["A"].width = 48; dr.column_dimensions["B"].width = 7
dr["A1"] = "Year-by-year drivers (fiscal years to 30 June)"; dr["A1"].font = T
R_E0 = 9; R_T0 = R_E0 + len(ESC) + 1; R_RAMP = R_T0 + 4; R_GT = R_RAMP + 1
DL = {2: "Fiscal year", 3: "FY start", 4: "FY end (exclusive)", 5: "Discount period (mid-year, years from the balance date)", 6: "Years since base FY", 8: "Australian CPI"}
ESC_L = {"CPI": "Escalation: CPI (no reduction for deflation)", "CL": "Escalation: CL (CityLink)", "WCX": "Escalation: WCX (WestConnex)", "NA": "Escalation: NA (dynamic pricing)",
         "CPI4": "Escalation: CPI4 (greater of CPI or 4%)", "CPIN": "Escalation: CPIN (CPI, can fall)"}
for j, e in enumerate(ESC): DL[R_E0 + j] = ESC_L[e]; dr.cell(R_E0 + j, 2, e)
for j, m in enumerate(["SYD", "MEL", "BRI", "NA"]): DL[R_T0 + j] = f"Traffic: {m}"; dr.cell(R_T0 + j, 2, m)
DL[R_RAMP] = "Ramp-up traffic uplift (ramp-up assets)"; DL[R_GT] = "Share of the tax floor applied (phased in from Group_Tax_FY)"
for rr, t in DL.items(): dr.cell(rr, 1, t)
for k in range(NY):
    c = C0 + k; cl = L(c)
    dr.column_dimensions[cl].width = 9
    dr.cell(2, c, "=Base_FY" if k == 0 else f"={L(c - 1)}2+1"); dr.cell(2, c).font = H; dr.cell(2, c).fill = HF
    dr.cell(3, c, f"=DATE({cl}2-1,7,1)").number_format = DT
    dr.cell(4, c, f"=DATE({cl}2,7,1)").number_format = DT
    dr.cell(6, c, f"={cl}2-Base_FY")
    if k == 0: continue
    dr.cell(5, c, f"={cl}6-0.5").number_format = "0.0"
    dr.cell(8, c, f"=IF({cl}6=1,CPI_FY27,IF({cl}6=2,CPI_FY28,CHOOSE(Scenario,CPI_Bear,CPI_Base,CPI_Bull)))")
    fx = {"CPI": f"=MAX({cl}8,0)", "CL": f"=IF({cl}2<=CL_End,CL_Fixed,MAX({cl}8,0))", "WCX": f"=IF({cl}2<=WCX_End,MAX({cl}8,WCX_Floor),MAX({cl}8,0))",
          "NA": "=NA_Price", "CPI4": f"=MAX({cl}8,CPI4_Floor)", "CPIN": f"={cl}8"}
    for j, e in enumerate(ESC): dr.cell(R_E0 + j, c, fx[e]).number_format = PCT1
    lt = "CHOOSE(Scenario,TrLT_Bear,TrLT_Base,TrLT_Bull)"
    for j, m in enumerate(["SYD", "MEL", "BRI"]):
        dr.cell(R_T0 + j, c, f"=IF({cl}6<=TrNear_Yrs,Tr_{m},{lt})").number_format = PCT1
    dr.cell(R_T0 + 3, c, f"=IF({cl}6<=TrNear_Yrs,Tr_NA,CHOOSE(Scenario,TrNA_Bear,TrNA_Base,TrNA_Bull))").number_format = PCT1
    dr.cell(R_RAMP, c, f"=IF({cl}6=2,WGT_Ramp2,IF({cl}6=3,WGT_Ramp3,0))").number_format = PCT1
    dr.cell(R_GT, c, f"=MIN(1,MAX(0,({cl}2-Group_Tax_FY+1)/Group_Tax_Phase))").number_format = "0.00"
    dr.cell(8, c).number_format = PCT1
dr.freeze_panes = "C3"
ESC_RNG = lambda cl: f"Drivers!{cl}${R_E0}:{cl}${R_E0 + len(ESC) - 1}"
ESC_KEY = f"Drivers!$B${R_E0}:$B${R_E0 + len(ESC) - 1}"
TRF_RNG = lambda cl: f"Drivers!{cl}${R_T0}:{cl}${R_T0 + 3}"
TRF_KEY = f"Drivers!$B${R_T0}:$B${R_T0 + 3}"

# ======================================================================= Build
bd = wb.create_sheet("Build")
bd.column_dimensions["A"].width = 30; bd.column_dimensions["B"].width = 7
bd["A1"] = "Concession build, A$m, Transurban's share. Rows run unconstrained, then the active fraction stops cash flow at each concession end."; bd["A1"].font = T
for k in range(NY):
    c = C0 + k; bd.cell(2, c, f"=Drivers!{L(c)}2").font = H; bd.cell(2, c).fill = HF; bd.column_dimensions[L(c)].width = 9
G = NA_ + 2
KEYS = ["REV", "OPEX", "OWN", "EBU", "FCU", "ACT", "HB", "FCF"]
BLK = {k: 4 + i * G for i, k in enumerate(KEYS)}
TITLES = {"REV": "Toll revenue at FY26 ownership (unconstrained)", "OPEX": "Operating costs at FY26 ownership (unconstrained)",
          "OWN": "Ownership factor vs FY26", "EBU": "EBITDA to Transurban (unconstrained)", "FCU": "Free cash flow to Transurban, unconstrained (EBITDA - run-rate maintenance - cash tax)",
          "ACT": "Active fraction of the fiscal year (concession end date, inclusive, + Ext_Yrs if eligible)", "HB": "Pre-handback maintenance uplift (live; the fiscal year in which the window starts is pro-rated)",
          "FCF": "Free cash flow to Transurban (live) = unconstrained FCF x active fraction - handback uplift"}
for kk, r0 in BLK.items(): bd.cell(r0 - 1, 1, TITLES[kk]).font = SEC
def endx(ar, ext):  # concession end with extension, as a date
    return f"EDATE(Assets!$G{ar},12*{ext}*Assets!$R{ar})"
def act_formula(ar, cl, ext):
    return f"=MAX(0,MIN(1,({endx(ar, ext)}+1-Drivers!{cl}$3)/(Drivers!{cl}$4-Drivers!{cl}$3)))"
def hb_flag(ar, cl, ext):
    return f"MAX(0,MIN(1,(Drivers!{cl}$4-EDATE({endx(ar, ext)}+1,-12*HB_Yrs))/(Drivers!{cl}$4-Drivers!{cl}$3)))"
for i in range(NA_):
    ar = F1 + i; R = {kk: r0 + i for kk, r0 in BLK.items()}
    for kk, r0 in BLK.items():
        bd.cell(r0 + i, 1, f"=Assets!A{ar}"); bd.cell(r0 + i, 2, f"=Assets!B{ar}")
    for k in range(NY):
        c = C0 + k; cl = L(c); pl = L(c - 1)
        if k == 0:
            bd.cell(R["REV"], c, f"=Assets!D{ar}").number_format = NUM1
            bd.cell(R["OPEX"], c, f"=Assets!F{ar}").number_format = NUM1
            bd.cell(R["OWN"], c, f"=Assets!C{ar}/Assets!C{ar}").number_format = "0.000"
            continue
        esc = f"INDEX({ESC_RNG(cl)},MATCH(Assets!$H{ar},{ESC_KEY},0))"
        trf = f"INDEX({TRF_RNG(cl)},MATCH(Assets!$B{ar},{TRF_KEY},0))"
        first = f"IF(Drivers!{cl}$6=1,Assets!$L{ar},1)"
        infl = f"IF(Assets!$B{ar}=\"NA\",US_CPI,MAX(Drivers!{cl}$8,0))"
        bd.cell(R["REV"], c, f"={pl}{R['REV']}*{first}*(1+{esc})*(1+{trf})*(1+Assets!$N{ar}*Drivers!{cl}${R_RAMP})*Assets!$K{ar}")
        bd.cell(R["OPEX"], c, f"={pl}{R['OPEX']}*{first}*IF(Drivers!{cl}$6=1,Assets!$M{ar},1)*(1+{infl})*(1+Opex_Real)*(1+Opex_Var*{trf})*Assets!$K{ar}")
        bd.cell(R["OWN"], c, (f"=IF(ISNUMBER(Assets!$I{ar}),IF(Assets!$I{ar}>=Drivers!{cl}$4,1,IF(Assets!$I{ar}<=Drivers!{cl}$3,Assets!$J{ar}/Assets!$C{ar},"
                              f"((Assets!$I{ar}-Drivers!{cl}$3)+(Drivers!{cl}$4-Assets!$I{ar})*Assets!$J{ar}/Assets!$C{ar})/(Drivers!{cl}$4-Drivers!{cl}$3))),1)"))
        bd.cell(R["EBU"], c, f"=({cl}{R['REV']}-{cl}{R['OPEX']})*{cl}{R['OWN']}")
        tax = f"(Assets!$P{ar}+Drivers!{cl}${R_GT}*MAX(0,Group_Tax_Rate-Assets!$P{ar}))"
        bd.cell(R["FCU"], c, f"={cl}{R['EBU']}-Maint_Pct*{cl}{R['REV']}*{cl}{R['OWN']}-{tax}*{cl}{R['EBU']}")
        bd.cell(R["ACT"], c, act_formula(ar, cl, "Ext_Yrs"))
        bd.cell(R["HB"], c, f"=HB_Uplift*Maint_Pct*{cl}{R['REV']}*{cl}{R['OWN']}*{cl}{R['ACT']}*{hb_flag(ar, cl, 'Ext_Yrs')}")
        bd.cell(R["FCF"], c, f"={cl}{R['FCU']}*{cl}{R['ACT']}-{cl}{R['HB']}")
        for kk in ("REV", "OPEX", "EBU", "FCU", "HB", "FCF"): bd.cell(R[kk], c).number_format = NUM1
        for kk in ("OWN", "ACT"): bd.cell(R[kk], c).number_format = "0.000"
RT = BLK["FCF"] + G
for rr, t in {RT: "Toll revenue, live", RT + 1: "Asset EBITDA, live", RT + 2: "Asset free cash flow, live", RT + 3: "Maintenance incl. handback, live", RT + 4: "Cash tax, live"}.items():
    bd.cell(rr, 1, t).font = B
def rng(kk, cl): return f"{cl}{BLK[kk]}:{cl}{BLK[kk] + NA_ - 1}"
for k in range(1, NY):
    c = C0 + k; cl = L(c)
    bd.cell(RT, c, f"=SUMPRODUCT({rng('REV', cl)},{rng('OWN', cl)},{rng('ACT', cl)})")
    bd.cell(RT + 1, c, f"=SUMPRODUCT({rng('EBU', cl)},{rng('ACT', cl)})")
    bd.cell(RT + 2, c, f"=SUM({rng('FCF', cl)})")
    bd.cell(RT + 3, c, f"=Maint_Pct*{cl}{RT}+SUM({rng('HB', cl)})")
    bd.cell(RT + 4, c, f"={cl}{RT + 1}-{cl}{RT + 3}-{cl}{RT + 2}")
    for rr in range(RT, RT + 5): bd.cell(rr, c).number_format = NUM
bd.freeze_panes = "C3"

# ======================================================================= ExtBuild
EXTS = [0, 5, 10, 15, 20, 25, 30]
eb = wb.create_sheet("ExtBuild")
eb.column_dimensions["A"].width = 30; eb.column_dimensions["B"].width = 7
eb["A1"] = "Cash flows with every eligible concession extended by E years (active fractions x the unconstrained rows on Build)"; eb["A1"].font = T
for k in range(NY):
    c = C0 + k; eb.cell(2, c, f"=Drivers!{L(c)}2").font = H; eb.cell(2, c).fill = HF; eb.column_dimensions[L(c)].width = 9
EXT_ROWS = {}; EXT_E = {}; base = 4
HC1 = C0 + NY + 1; HC2 = HC1 + 1
eb.cell(2, HC1, "End date incl. extension").font = B; eb.cell(2, HC2, "Pre-handback window starts").font = B
eb.column_dimensions[L(HC1)].width = 13; eb.column_dimensions[L(HC2)].width = 13
for e in EXTS:
    r0 = base; eb.cell(r0 - 1, 1, f"Active fraction, extension of {e} years (column B)").font = SEC
    for i in range(NA_):
        ar = F1 + i; eb.cell(r0 + i, 1, f"=Assets!A{ar}")
        ce = eb.cell(r0 + i, 2, e if i == 0 else f"=B{r0}")
        eb.cell(r0 + i, HC1, f"=EDATE(Assets!$G{ar},12*$B{r0 + i}*Assets!$R{ar})").number_format = DT
        eb.cell(r0 + i, HC2, f"=EDATE({L(HC1)}{r0 + i}+1,-12*HB_Yrs)").number_format = DT
        for k in range(1, NY):
            cl = L(C0 + k); eb.cell(r0 + i, C0 + k, f"=MAX(0,MIN(1,(${L(HC1)}{r0 + i}+1-Drivers!{cl}$3)/(Drivers!{cl}$4-Drivers!{cl}$3)))").number_format = "0.000"
    rE = r0 + NA_; rH = rE + 1; rF = rE + 2; rU = rE + 3
    for rr, t in [(rE, f"Asset EBITDA, E={e}"), (rH, f"Handback uplift, E={e}"), (rF, f"Asset FCF, E={e}"), (rU, f"Unlevered FCF, E={e}")]: eb.cell(rr, 1, t).font = B
    for k in range(1, NY):
        cl = L(C0 + k); act = f"{cl}{r0}:{cl}{r0 + NA_ - 1}"
        xx = f"((Drivers!{cl}$4-${L(HC2)}${r0}:${L(HC2)}${r0 + NA_ - 1})/(Drivers!{cl}$4-Drivers!{cl}$3))"
        flag = f"(({xx}>=1)+({xx}>0)*({xx}<1)*{xx})"
        eb.cell(rE, C0 + k, f"=SUMPRODUCT(Build!{rng('EBU', cl)},{act})").number_format = NUM
        eb.cell(rH, C0 + k, f"=HB_Uplift*Maint_Pct*SUMPRODUCT(Build!{rng('REV', cl)},Build!{rng('OWN', cl)},{act},{flag})").number_format = NUM
        eb.cell(rF, C0 + k, f"=SUMPRODUCT(Build!{rng('FCU', cl)},{act})-{cl}{rH}").number_format = NUM
        eb.cell(rU, C0 + k, f"={cl}{rF}-Corp_Pct*{cl}{rE}").number_format = NUM
    EXT_ROWS[e] = rU; EXT_E[e] = r0; base = rU + 3
WCX_I0 = [a[0] for a in A].index("WestConnex"); R_WX = base; base += 2
eb.cell(R_WX, 1, "WestConnex FCF with no extension (E = 0), for the transaction cross-check").font = B
for k in range(1, NY):
    cl = L(C0 + k); ar0 = EXT_E[0] + WCX_I0
    eb.cell(R_WX, C0 + k, f"=Build!{cl}{BLK['FCU'] + WCX_I0}*{cl}{ar0}-HB_Uplift*Maint_Pct*Build!{cl}{BLK['REV'] + WCX_I0}*Build!{cl}{BLK['OWN'] + WCX_I0}*{cl}{ar0}*MAX(0,MIN(1,(Drivers!{cl}$4-${L(HC2)}${ar0})/(Drivers!{cl}$4-Drivers!{cl}$3)))").number_format = NUM1
eb["A" + str(base)] = "The two date columns at the right hold each block's extended end date (EDATE) and the start of its pre-handback window, the same logic as the live Build sheet. Extension years in column B are structural (0 to 30 in steps of 5)."
eb["A" + str(base)].font = I
eb.freeze_panes = "C3"

# ======================================================================= DCF
dc = wb.create_sheet("DCF")
dc.column_dimensions["A"].width = 36; dc.column_dimensions["B"].width = 12
dc["A1"] = "Unlevered DCF, A$m. No terminal value: each concession hands back to government at its end date."; dc["A1"].font = T
for k in range(NY):
    c = C0 + k; dc.cell(2, c, f"=Drivers!{L(c)}2").font = H; dc.cell(2, c).fill = HF; dc.column_dimensions[L(c)].width = 9
for rr, t in {3: "Toll revenue", 4: "Asset EBITDA", 5: "EBITDA margin", 6: "Corporate costs", 7: "Maintenance incl. handback", 8: "Cash tax", 9: "Free cash flow (capital cash flow)",
              10: "Discount period", 11: "Discount factor", 12: "Present value", 13: "Cumulative PV"}.items():
    dc.cell(rr, 1, t)
dc.cell(9, 1).font = B; dc.cell(12, 1).font = B
dc.cell(13, C0, 0).number_format = NUM
for k in range(1, NY):
    c = C0 + k; cl = L(c); pl = L(c - 1)
    dc.cell(3, c, f"=Build!{cl}{RT}"); dc.cell(4, c, f"=Build!{cl}{RT + 1}")
    dc.cell(5, c, f"=IF({cl}3=0,0,{cl}4/{cl}3)").number_format = PCT1
    dc.cell(6, c, f"=-Corp_Pct*{cl}4"); dc.cell(7, c, f"=-Build!{cl}{RT + 3}"); dc.cell(8, c, f"=-Build!{cl}{RT + 4}")
    dc.cell(9, c, f"={cl}4+{cl}6+{cl}7+{cl}8")
    dc.cell(10, c, f"=Drivers!{cl}5"); dc.cell(11, c, f"=(1+WACC)^-{cl}10"); dc.cell(12, c, f"={cl}9*{cl}11")
    dc.cell(13, c, f"={pl}13+{cl}12")
    for rr in (3, 4, 6, 7, 8, 9, 12, 13): dc.cell(rr, c).number_format = NUM
    dc.cell(10, c).number_format = "0.0"; dc.cell(11, c).number_format = "0.0000"
dc["A15"] = "Enterprise value (sum of PV)"; dc["A15"].font = B
dc["B15"] = f"=SUM({FC1}12:{FCN}12)"; dc["B15"].number_format = NUM; defname("EV", dc, "B", 15)
dc.freeze_panes = "C3"
UF = f"DCF!${FC1}$9:${FCN}$9"; TP = f"DCF!${FC1}$10:${FCN}$10"

# ======================================================================= Valuation
va = wb.create_sheet("Valuation")
va.column_dimensions["A"].width = 66; va.column_dimensions["B"].width = 16; va.column_dimensions["C"].width = 100
va["A1"] = "Valuation summary"; va["A1"].font = T
header(va, 2, ["Line", "Value", "Note"])
vrows = [
 ("ev", "Enterprise value of contracted cash flows (PV of free cash flow)", "=EV", NUM, "DCF!B15"),
 ("debt", "Less: debt", "=-Debt_Used", NUM, "Market value of debt in the base case (Inputs, Debt_Basis)."),
 ("cash", "Add: corporate cash", "=Cash", NUM, ""),
 ("dist", "Less: final FY26 distribution payable", "=-Dist_Payable", NUM, "Owed to holders at 30 Jun 2026 and paid in August, before the valuation date."),
 ("eq", "Equity value at 30 Jun 2026", "=SUM(B{ev}:B{dist})", NUM, ""),
 ("sec", "Securities on issue (m)", "=Securities", NUM, ""),
 ("v30", "Value per security at 30 Jun 2026", "=B{eq}/B{sec}", DOL, ""),
 ("days", "Days from the balance date to the valuation date", "=Val_Date-BS_Date", "0", ""),
 ("roll", "Roll-forward factor at the cost of equity", "=(1+Ke)^(B{days}/365)", "0.0000", "Value accrues at the cost of equity until the next distribution (Feb 2027), which the market price also carries."),
 ("vc", "Contracted-concession value per security", "=B{v30}*B{roll}", DOL, "Contracted concession terms only (plus Ext_Yrs if set): no new extensions and no new projects. Not a floor: Bear and higher discount rates sit below it."),
 ("opt", "Add: extension option per security", "=ExtOpt_Prob*(1-ExtOpt_Cost)*MAX(0,INDEX(Sensitivity!$B$70:$H$70,MATCH(MIN(30,Ext_Yrs+ExtOpt_Yrs),Sensitivity!$B$60:$H$60,0))-B{vc})", DOL, "Probability x share kept x (value with ExtOpt_Yrs more on every eligible road, less the contracted value), at the model WACC."),
 ("vm", "Model value per security", "=B{vc}+B{opt}", DOL, "Headline value."),
 ("px", "Market price", "=Price", DOL, ""),
 ("up", "Upside / (downside) to market", "=B{vm}/B{px}-1", PCT1, ""),
 ("rate", "Rating rule: BUY above +15%, SELL below -15%", '=IF(B{up}>0.15,"BUY",IF(B{up}<-0.15,"SELL","HOLD"))', "@", "The same rule the website applies to every model."),
 ("tp", "Consensus target price (12-month forward)", "=Consensus_TP", DOL, "In today's money: Inputs TP_Spot."),
 ("b1", "", None, None, ""),
 ("evx", "Model EV / FY26 operating EBITDA", "=EV/OpEBITDA_FY26", X, ""),
 ("mevx", "Market EV / FY26 operating EBITDA", "=(Price*Securities/B{roll}+Debt-Cash+Dist_Payable)/OpEBITDA_FY26", X, "Market cap discounted to 30 Jun 2026 plus face-value debt, comparable with reported EBITDA."),
 ("yld", "FY27 distribution yield at the market price", "=DPS_FY27/Price", PCT, ""),
 ("gimp", "Perpetual distribution growth the price implies at the model's Ke (Gordon: Ke - yield)", "=Ke-B{yld}", PCT, "Reconciliation: FY27 guidance is +4.3% and contractual escalation supports similar growth for a decade, but the roads hand back from 2035 to 2087, so a perpetuity only holds if concessions keep being renewed."),
 ("fy27", "Share of EV from the FY27 cash flow", f"=DCF!{FC1}12/EV", PCT1, "Shows how long-dated the value is."),
 ("life", "Weighted average remaining concession life (years, by FY26 EBITDA)", f"=SUMPRODUCT((Assets!G{F1}:G{FN}-BS_Date)/365.25*Assets!E{F1}:E{FN}*Assets!K{F1}:K{FN})/Assets!E{R_TOT}", "0.0", "From the concession end dates on the Assets sheet."),
]
V = {k: 3 + i for i, (k, *_r) in enumerate(vrows)}
for i, (k, t, f, fm, n) in enumerate(vrows):
    rr = 3 + i; va.cell(rr, 1, t)
    if f is not None: c = va.cell(rr, 2, f.format(**V)); c.number_format = fm
    va.cell(rr, 3, n).font = I
for k in ("eq", "vc", "vm", "rate"): va.cell(V[k], 1).font = B; va.cell(V[k], 2).font = B
defname("Value_Contracted", va, "B", V["vc"]); defname("Value_PS", va, "B", V["vm"]); defname("Roll", va, "B", V["roll"]); defname("Rating", va, "B", V["rate"])
RB = V["life"] + 3
va.cell(RB, 1, "Bridge: model value to consensus and the market price (A$ per security)").font = SEC
header(va, RB + 1, ["Step", "A$ per security", "What it means"])
br = [
 ("Contracted-concession value at the model WACC", "=Value_Contracted", "Cash flows to each concession's end date.", DOL),
 ("Plus: extension option (probability-weighted, net of upgrade capex)", f"=B{V['opt']}", "Inputs: ExtOpt_Yrs, ExtOpt_Prob, ExtOpt_Cost.", DOL),
 ("Equals: model value", "=Value_PS", "", DOL),
 ("Plus: gap to the consensus target in today's money", "=TP_Spot-Value_PS", "Brokers value Transurban well above contracted cash flows: a lower discount rate, longer concessions or new projects.", DOL),
 ("Equals: consensus target plus FY27 distributions, discounted one year at Ke", "=TP_Spot", "The A$13.70 target is a 12-month-forward, ex-distribution price.", DOL),
 ("Plus: premium of the price over the discounted target", "=Price-TP_Spot", "", DOL),
 ("Equals: market price", "=Price", "", DOL),
 ("", None, "", None),
 ("WACC that equates contracted value to the market price", "=Implied_WACC", "Solved exactly on the Sensitivity sheet (Newton's method).", PCT),
 ("WACC that equates contracted value to the consensus target", "=Implied_WACC_TP", "", PCT),
 ("Extension of every eligible concession needed at the model WACC to reach the price (years)", "=Ext_Needed", "Interpolated across the extension table; '>30' if beyond.", "0.0"),
]
for i, (t, f, n, fm) in enumerate(br):
    rr = RB + 2 + i; va.cell(rr, 1, t)
    if f: c = va.cell(rr, 2, f); c.number_format = fm
    va.cell(rr, 3, n).font = I
for i in (2, 4, 6): va.cell(RB + 2 + i, 1).font = B; va.cell(RB + 2 + i, 2).font = B
RX = RB + 2 + len(br) + 1
va.cell(RX, 1, "Transaction cross-check: WestConnex, and FY27 reconciliation to distribution guidance").font = SEC
WCX_I = [a[0] for a in A].index("WestConnex"); WCXR = BLK["FCF"] + WCX_I
WCXF = f"ExtBuild!{FC1}{R_WX}:{FCN}{R_WX}"; WOWN = f"Assets!C{F1 + WCX_I}"
BACK = "((BS_Date-WCX_Deal_Date)/365)"
def wv(rate, back=BACK): return f"(SUMPRODUCT({WCXF},(1+{rate})^-(DCF!{FC1}10:{FCN}10+{back}))/{WOWN})"
def wd(rate, back=BACK): return f"(SUMPRODUCT({WCXF},-(DCF!{FC1}10:{FCN}10+{back})*(1+{rate})^-(DCF!{FC1}10:{FCN}10+{back}+1))/{WOWN})"
xr0 = RX + 1
xrows = [("2021 sale: WestConnex 100% enterprise value (A$m)", "=WCX_Deal_EV", NUM, "Private-market price for a long-dated Sydney concession with a 4% escalation floor."),
         ("Model: WestConnex 100% value at the model WACC, 30 Jun 2026 (A$m)", f"={wv('WACC', '0')}", NUM, "Transurban's 50% share grossed up. Excludes M5 West, which joins WestConnex in Dec 2026."),
         ("Solver start", "=0.03", "0.0000%", "")]
for k in range(6):
    pr = f"B{xr0 + 2 + k}"
    xrows.append((f"Newton step {k + 1}", f"={pr}-({wv(pr)}-WCX_Deal_EV)/{wd(pr)}", "0.0000%", ""))
xrows += [
 ("Rate at which the model's WestConnex cash flows (from FY27), discounted to Sep 2021, equal the deal price", f"=B{xr0 + 8}", PCT, "Uses contracted (E = 0) cash flows, as the 2021 buyers priced the 2060 term. FY22-FY26 cash flows are not in the model; including them would raise this rate."),
 ("Solver residual (A$m)", f"={wv('B' + str(xr0 + 9))}-WCX_Deal_EV", "0.000000", ""),
 ("Spread over the 2021 10-year bond yield", f"=B{xr0 + 9}-Rf_2021", PCT, ""),
 ("Deal-equivalent rate today: today's risk-free rate plus that spread", f"=Rf_Used+B{xr0 + 11}", PCT, ""),
 ("Headline: contracted value per security at the deal-equivalent rate (whole portfolio; equals the E = 0 row below)", f"=(SUMPRODUCT({UF},(1+B{xr0 + 12})^(-{TP}))-Debt_Used+Cash-Dist_Payable)/Securities*Roll", DOL, ""),
]
DR = f"B{xr0 + 12}"
XE0 = xr0 + len(xrows)
for e in EXTS:
    xrows.append((f"Value per security at the deal-equivalent rate with {e} years of extension", f"=(SUMPRODUCT(ExtBuild!${FC1}${EXT_ROWS[e]}:${FCN}${EXT_ROWS[e]},(1+{DR})^(-{TP}))-Debt_Used+Cash-Dist_Payable)/Securities*Roll", DOL, ""))
XE1 = xr0 + len(xrows) - 1
xrows.append(("Model value at the deal-equivalent rate (contracted + extension option)", f"=B{xr0 + 13}+ExtOpt_Prob*(1-ExtOpt_Cost)*MAX(0,INDEX(B{XE0}:B{XE1},MIN(30,Ext_Yrs+ExtOpt_Yrs)/5+1)-B{xr0 + 13})", DOL, "Same option formula as the headline, at the private-market rate."))
XMV = xr0 + len(xrows) - 1
xrows.append(("Extension of every eligible road needed at the deal-equivalent rate to reach the price (years)", f'=IF(Price<=B{XE0},0,IF(Price>B{XE1},">30",(MATCH(Price,B{XE0}:B{XE1},1)-1)*5+(Price-INDEX(B{XE0}:B{XE1},MATCH(Price,B{XE0}:B{XE1},1)))/(INDEX(B{XE0 + 1}:B{XE1 + 1},MATCH(Price,B{XE0}:B{XE1},1))-INDEX(B{XE0}:B{XE1},MATCH(Price,B{XE0}:B{XE1},1)))*5))', "0.0", "Linear interpolation between the 5-year steps."))
XEN = xr0 + len(xrows) - 1
XN = len(xrows)
xrows.append(("Read-across", f'="The A$"&TEXT(WCX_Deal_EV/1000,"0")&"bn price implies "&TEXT(B{xr0 + 9},"0.0%")&" on the model\'s WestConnex cash flows, "&TEXT(B{xr0 + 11},"0.0%")&" over the 2021 bond yield. At today\'s yield plus that spread ("&TEXT(B{xr0 + 12},"0.0%")&") the whole contracted portfolio is worth A$"&TEXT(B{xr0 + 13},"0.00")&" a security, against A$"&TEXT(Price,"0.00")&". "&IF(B{xr0 + 13}<Price,"Private buyers accepted a thin spread for the best Sydney asset, but even that rate applied to the whole portfolio does not reach today\'s price without renewals or new projects.","At that rate the contracted portfolio supports today\'s price.")', "@", "Live text. The 2021 buyers used their own traffic and construction assumptions, so this is a cross-check, not a valuation."))
XR0 = xr0
xrows += [
 ("FY26 test of the model's cash definition: operating EBITDA - maintenance - tax - net finance costs (A$m)", "=OpEBITDA_FY26-Maint_FY26-TaxPaid_FY26-Net_Fin_FY26", NUM, "Reported FY26 figures through the model's definition."),
 ("FY26 Free Cash as reported (A$m)", "=FreeCash_FY26", NUM, "Transurban counts cash distributions received from part-owned assets, which exceed their proportional free cash flow (they distribute reserves and are geared at asset level)."),
 ("Ratio: reported Free Cash / model definition", f"=B{xr0 + XN + 2}/B{xr0 + XN + 1}", "0.000", ""),
 ("FY27 model free cash flow less FY26 net finance costs (A$m)", f"=DCF!{FC1}9-Net_Fin_FY26", NUM, "Finance costs held at FY26; the FY27 cost is not guided."),
 ("FY27 equivalent per security on Transurban's definition (A$)", f"=B{xr0 + XN + 4}*B{xr0 + XN + 3}/Securities", DOL, ""),
 ("FY27 distribution guidance (A$)", "=DPS_FY27", DOL, "Transurban distributes about 100% of Free Cash, so the two should be close."),
 ("Model FY27 vs guidance", f"=B{xr0 + XN + 5}/B{xr0 + XN + 6}-1", PCT1, "The model's first year is within a few per cent of guidance, so the gap to the price is not a near-term earnings gap. FY27 toll revenue is proportional; LSEG consensus revenue (A$3.84bn) is on a statutory basis."),
]
DEAL_ROWS = (XE0, XE1, XMV, XEN); WCX_IMPLIED = xr0 + 9; FY27_GAP = xr0 + XN + 7; WCX_RESID = xr0 + 10
for i, (t, f, fm, n) in enumerate(xrows):
    rr = RX + 1 + i; va.cell(rr, 1, t); c = va.cell(rr, 2, f); c.number_format = fm; va.cell(rr, 3, n).font = I
va.cell(xr0 + XN, 2).alignment = Alignment(wrap_text=True, vertical="top"); va.row_dimensions[xr0 + XN].height = 75
for k in (xr0 + 9, xr0 + 13, xr0 + XN + 5, xr0 + XN + 7): va.cell(k, 1).font = B; va.cell(k, 2).font = B
RA = RX + 1 + len(xrows) + 2
va.cell(RA, 1, "Value by concession (live case)").font = SEC
header(va, RA + 1, ["Asset", "PV of FCF (A$m)", "% of asset PV", "Market", "PV per security (A$)", "PV / FY26 EBITDA"])
for i in range(NA_):
    rr = RA + 2 + i; brow = BLK["FCF"] + i
    va.cell(rr, 1, f"=Assets!A{F1 + i}")
    va.cell(rr, 2, f"=SUMPRODUCT(Build!{FC1}{brow}:{FCN}{brow},DCF!{FC1}11:{FCN}11)").number_format = NUM
    va.cell(rr, 3, f"=IF(SUM($B${RA + 2}:$B${RA + 1 + NA_})=0,0,B{rr}/SUM($B${RA + 2}:$B${RA + 1 + NA_}))").number_format = PCT1
    va.cell(rr, 4, f"=Assets!B{F1 + i}")
    va.cell(rr, 5, f"=B{rr}/Securities").number_format = DOL
    va.cell(rr, 6, f"=IF(Assets!E{F1 + i}*Assets!K{F1 + i}=0,0,B{rr}/Assets!E{F1 + i})").number_format = X
for cc, w in zip("DEF", (10, 16, 14)): va.column_dimensions[cc].width = w
rT = RA + 2 + NA_
va.cell(rT, 1, "Total assets").font = B; va.cell(rT, 2, f"=SUM(B{RA + 2}:B{rT - 1})").number_format = NUM
va.cell(rT + 1, 1, "Corporate costs (PV)"); va.cell(rT + 1, 2, f"=SUMPRODUCT(DCF!{FC1}6:{FCN}6,DCF!{FC1}11:{FCN}11)").number_format = NUM
va.cell(rT + 2, 1, "Enterprise value").font = B; va.cell(rT + 2, 2, f"=B{rT}+B{rT + 1}").number_format = NUM
va.freeze_panes = "A3"
VA_EV_ROW = rT + 2

# ======================================================================= Sensitivity
se = wb.create_sheet("Sensitivity")
se.column_dimensions["A"].width = 48
for cc in "BCDEFGH": se.column_dimensions[cc].width = 15
se["A1"] = "Sensitivity (live cash flows unless stated)"; se["A1"].font = T
se["A2"] = "Grid step"; c = se.cell(2, 2, "=Grid_Step"); c.number_format = PCT
header(se, 3, ["WACC", "EV (A$m)", "Value / security, 30 Jun 2026", "Contracted value at the valuation date", "vs market"])
EQ = "(-Debt_Used+Cash-Dist_Payable)"
NW = 33; g0 = 4; gN = g0 + NW - 1
for j in range(NW):
    rr = g0 + j
    c = se.cell(rr, 1, "=Grid_Start" if j == 0 else f"=A{rr - 1}+$B$2"); c.number_format = PCT
    se.cell(rr, 2, f"=SUMPRODUCT({UF},(1+A{rr})^(-{TP}))").number_format = NUM
    se.cell(rr, 3, f"=(B{rr}+{EQ})/Securities").number_format = DOL
    se.cell(rr, 4, f"=C{rr}*Roll").number_format = DOL
    se.cell(rr, 5, f"=D{rr}/Price-1").number_format = PCT1
rw = gN + 1
se.cell(rw, 1, "=WACC").number_format = PCT; se.cell(rw, 1).font = B
for cc, (f, fm) in enumerate([(f"=SUMPRODUCT({UF},(1+A{rw})^(-{TP}))", NUM), (f"=(B{rw}+{EQ})/Securities", DOL), (f"=C{rw}*Roll", DOL), (f"=D{rw}/Price-1", PCT1)], start=2):
    se.cell(rw, cc, f).number_format = fm
se.cell(rw, 6, "Row at the model WACC (checked against the DCF).").font = I
def implied_block(r0, target, label, nm):
    se.cell(r0, 1, label).font = SEC
    se.cell(r0 + 1, 1, "Start: linear interpolation on the grid")
    m = f"MATCH({target},D{g0}:D{gN},-1)"
    se.cell(r0 + 1, 2, (f"=IF(OR({target}>D{g0},{target}<D{gN}),NA(),INDEX(A{g0}:A{gN},{m})+(INDEX(D{g0}:D{gN},{m})-{target})/"
                        f"(INDEX(D{g0}:D{gN},{m})-INDEX(D{g0 + 1}:D{gN + 1},{m}))*$B$2)"))
    for s in range(3):
        rr = r0 + 2 + s; p = f"B{rr - 1}"
        se.cell(rr, 1, f"Newton step {s + 1}")
        val = f"((SUMPRODUCT({UF},(1+{p})^(-{TP}))+{EQ})/Securities*Roll)"
        der = f"(SUMPRODUCT({UF},-{TP}*(1+{p})^(-{TP}-1))/Securities*Roll)"
        se.cell(rr, 2, f"={p}-({val}-{target})/{der}")
    for rr in range(r0 + 1, r0 + 5): se.cell(rr, 2).number_format = "0.0000%"
    se.cell(r0 + 5, 1, "Result").font = B
    se.cell(r0 + 5, 2, f"=B{r0 + 4}").number_format = PCT; se.cell(r0 + 5, 2).font = B
    se.cell(r0 + 6, 1, "Residual: value at the result less the target (A$)")
    se.cell(r0 + 6, 2, f"=(SUMPRODUCT({UF},(1+B{r0 + 5})^(-{TP}))+{EQ})/Securities*Roll-{target}").number_format = "0.000000"
    defname(nm, se, "B", r0 + 5)
    return r0 + 6
res1 = implied_block(rw + 2, "Price", "Market-implied WACC on contracted cash flows (Newton's method)", "Implied_WACC")
res2 = implied_block(res1 + 2, "TP_Spot", "Consensus-implied WACC on contracted cash flows (target plus FY27 distributions, discounted one year at Ke)", "Implied_WACC_TP")
assert res2 < 58, res2
se.cell(58, 1, "Value per security at the valuation date: WACC (rows) x extension of every eligible concession, years (columns)").font = SEC
se.cell(60, 1, "WACC \\ extension (years)").font = B
for j, e in enumerate(EXTS): se.cell(60, 2 + j, f"=ExtBuild!B{EXT_E[e]}").font = B
for i in range(9):
    rr = 61 + i; se.cell(rr, 1, "=TW_Start" if i == 0 else f"=A{rr - 1}+TW_Step").number_format = PCT
for rr in list(range(61, 70)) + [70]:
    for j, e in enumerate(EXTS):
        uf = f"ExtBuild!${FC1}${EXT_ROWS[e]}:${FCN}${EXT_ROWS[e]}"
        se.cell(rr, 2 + j, f"=(SUMPRODUCT({uf},(1+$A{rr})^(-{TP}))+{EQ})/Securities*Roll").number_format = DOL
se.cell(70, 1, "=WACC").number_format = PCT; se.cell(70, 1).font = B
for j in range(len(EXTS)): se.cell(70, 2 + j).font = B
se.cell(71, 1, "Row 70 is at the model WACC.").font = I
se.cell(72, 1, "Extension needed at the model WACC to reach the price (years)").font = B
mm = "MATCH(Price,B70:H70,1)"
se.cell(72, 2, f'=IF(Price<=B70,0,IF(Price>H70,">30",INDEX(B60:H60,{mm})+(Price-INDEX(B70:H70,{mm}))/(INDEX(C70:I70,{mm})-INDEX(B70:H70,{mm}))*(C60-B60)))')
se.cell(72, 2).number_format = "0.0"; defname("Ext_Needed", se, "B", 72)
se.cell(72, 3, "Linear interpolation between the extension columns.").font = I
se.cell(75, 1, "Scenarios and tornado: values pasted from full recalculations of this workbook (run_tcl.py), grey cells. A check fails if the live inputs no longer match.").font = SEC
header(se, 76, ["Case", "Contracted value", "Model value", "WACC", "Market-implied WACC", "Change in model value vs base"])
SC = {}; R_PB = None
if PASTE:
    rows = PASTE["rows"]
    for i, row in enumerate(rows):
        rr = 77 + i; se.cell(rr, 1, row["label"])
        for j, kk in enumerate(["vc", "vm", "wacc", "iw"]):
            c = se.cell(rr, 2 + j, row[kk]); c.font = PST; c.fill = PSF; c.number_format = DOL if j < 2 else PCT
        if row.get("scenario"): SC[row["scenario"]] = rr
    for i in range(len(rows)):
        se.cell(77 + i, 6, f"=C{77 + i}-$C${SC[2]}").number_format = '+"A$"0.00;-"A$"0.00;"A$"0.00'
    R_PB = 77 + len(rows) + 1
    se.cell(R_PB, 1, "Price and consensus used for the pasted runs")
    for j, kk in enumerate(["price", "tp"]):
        c = se.cell(R_PB, 2 + j, PASTE[kk]); c.font = PST; c.fill = PSF; c.number_format = DOL
se.freeze_panes = "B4"

# ======================================================================= Checks
ck = wb.create_sheet("Checks")
ck.column_dimensions["A"].width = 104; ck.column_dimensions["B"].width = 16; ck.column_dimensions["C"].width = 10
ck["A1"] = "Model checks (every line must read OK)"; ck["A1"].font = T
header(ck, 2, ["Check", "Value", "Result"])
ACTB = f"Build!{FC1}{BLK['ACT']}:{FCN}{BLK['ACT'] + NA_ - 1}"
OWNB = f"Build!{FC1}{BLK['OWN']}:{FCN}{BLK['OWN'] + NA_ - 1}"
REVB = f"Build!{FC1}{BLK['REV']}:{FCN}{BLK['REV'] + NA_ - 1}"
FCFB = f"Build!{FC1}{BLK['FCF']}:{FCN}{BLK['FCF'] + NA_ - 1}"
CLI = 8; CLR = F1 + CLI; M5R = F1 + 1; M7I = 5; EDI = 4
idx = lambda y: f"{y}-Base_FY"
c45, c44 = col(2045), col(2044)
OUTS_PRE = list(range(16))  # Cover outputs listed before the All checks line
chk = [
 ("Reported regional toll revenue sums to the group total", f"=SUM(Assets!D{R_MKF}:D{R_MKL})-TollRev_FY26", "ABS(B{r})<0.5"),
 ("Reported regional EBITDA less corporate costs sums to the group total", f"=SUM(Assets!E{R_MKF}:E{R_MKL})-Corp_FY26-OpEBITDA_FY26", "ABS(B{r})<0.5"),
 ("Largest unallocated regional item as a share of its region (toll and EBITDA); tolerance 2% (North America EBITDA +A$5m)", f"=MAX(SUMPRODUCT(MAX(ABS(Assets!D{R_UN + 1}:D{R_UN + 4}/Assets!D{R_MKF}:D{R_MKL}))),SUMPRODUCT(MAX(ABS(Assets!E{R_UN + 1}:E{R_UN + 4}/Assets!E{R_MKF}:E{R_MKL}))))", "B{r}<=0.02"),
 ("Asset-level tax paid sums to reported FY26 tax paid", f"=SUM(Assets!O{F1}:O{FN})-TaxPaid_FY26", "ABS(B{r})<0.001"),
 ("First forecast year has a 0.5-year discount period", f"=Drivers!{FC1}5", "B{r}=0.5"),
 ("Active fractions lie between 0 and 1", f"=COUNTIF({ACTB},\">1\")+COUNTIF({ACTB},\"<0\")", "B{r}=0"),
 ("CityLink FY2045 live revenue recomputed independently: FY2044 revenue x (1+CPI) x (1+traffic) x days to the end date (inclusive) / days in FY2045", f"=INDEX(Build!{FC1}{BLK['REV'] + CLI}:{FCN}{BLK['REV'] + CLI},{idx(2045)})*INDEX(Build!{FC1}{BLK['ACT'] + CLI}:{FCN}{BLK['ACT'] + CLI},{idx(2045)})-INDEX(Build!{FC1}{BLK['REV'] + CLI}:{FCN}{BLK['REV'] + CLI},{idx(2044)})*(1+MAX(INDEX(Drivers!{FC1}8:{FCN}8,{idx(2045)}),0))*(1+INDEX(Drivers!{FC1}{R_T0 + 1}:{FCN}{R_T0 + 1},{idx(2045)}))*(Assets!G{CLR}+1-DATE(2044,7,1))/(DATE(2045,7,1)-DATE(2044,7,1))", "OR(Ext_Yrs>0,ABS(B{r})<1E-9)"),
 ("CityLink revenue is zero in FY2046 when Ext_Yrs = 0", f"=INDEX(Build!{FC1}{BLK['ACT'] + CLI}:{FCN}{BLK['ACT'] + CLI},{idx(2046)})", "OR(Ext_Yrs>0,B{r}=0)"),
 ("M5 West FY27 ownership factor recomputed from its change date and post-change share", f"=Build!{FC1}{BLK['OWN'] + 1}-((Assets!I{M5R}-DATE(2026,7,1))+(DATE(2027,7,1)-Assets!I{M5R})*Assets!J{M5R}/Assets!C{M5R})/(DATE(2027,7,1)-DATE(2026,7,1))", "ABS(B{r})<1E-9"),
 ("Ownership factors lie between 0 and 1", f"=COUNTIF({OWNB},\">1\")+COUNTIF({OWNB},\"<0\")", "B{r}=0"),
 ("Excluded assets carry no cash flow", f"=SUMPRODUCT((Assets!K{F1}:K{FN}=0)*ABS({FCFB}))", "B{r}=0"),
 ("No negative revenue in any year", f"=COUNTIF({REVB},\"<0\")", "B{r}=0"),
 ("Every asset has a valid escalation type", f"=SUMPRODUCT(--ISNA(MATCH(Assets!H{F1}:H{FN},{ESC_KEY},0)))", "B{r}=0"),
 ("CityLink escalates at the fixed rate in FY2029 and at CPI in FY2030", f"=ABS(INDEX(Drivers!{FC1}{R_E0 + 1}:{FCN}{R_E0 + 1},{idx(2029)})-CL_Fixed)+ABS(INDEX(Drivers!{FC1}{R_E0 + 1}:{FCN}{R_E0 + 1},{idx(2030)})-MAX(INDEX(Drivers!{FC1}8:{FCN}8,{idx(2030)}),0))", "B{r}<1E-12"),
 ("WestConnex escalation never below its floor to FY2040; CPI4 roads never below 4%", f"=COUNTIF(Drivers!{FC1}{R_E0 + 2}:{col(2040)}{R_E0 + 2},\"<\"&WCX_Floor)+COUNTIF(Drivers!{FC1}{R_E0 + 4}:{FCN}{R_E0 + 4},\"<\"&CPI4_Floor)", "B{r}=0"),
 ("Cash tax recomputed independently for FY2027: each asset's FY26 rate, lifted towards the floor by the phase-in share", f"=Build!{FC1}{RT + 4}-SUMPRODUCT(Assets!P{F1}:P{FN}+MIN(1,MAX(0,(Base_FY+1-Group_Tax_FY+1)/Group_Tax_Phase))*(Group_Tax_Rate>Assets!P{F1}:P{FN})*(Group_Tax_Rate-Assets!P{F1}:P{FN}),Build!{FC1}{BLK['EBU']}:{FC1}{BLK['EBU'] + NA_ - 1},Build!{FC1}{BLK['ACT']}:{FC1}{BLK['ACT'] + NA_ - 1})", "ABS(B{r})<1E-6"),
 ("Cash tax recomputed independently for FY2034 (inside the phase-in under the base inputs)", f"=INDEX(Build!{FC1}{RT + 4}:{FCN}{RT + 4},{idx(2034)})-SUMPRODUCT(Assets!P{F1}:P{FN}+MIN(1,MAX(0,(2034-Group_Tax_FY+1)/Group_Tax_Phase))*(Group_Tax_Rate>Assets!P{F1}:P{FN})*(Group_Tax_Rate-Assets!P{F1}:P{FN}),INDEX(Build!{FC1}{BLK['EBU']}:{FCN}{BLK['EBU'] + NA_ - 1},0,{idx(2034)}),INDEX(Build!{FC1}{BLK['ACT']}:{FCN}{BLK['ACT'] + NA_ - 1},0,{idx(2034)}))", "ABS(B{r})<1E-6"),
 ("Per-asset PV plus corporate PV equals EV", f"=Valuation!B{VA_EV_ROW}-EV", "ABS(B{r})<0.001"),
 ("Sensitivity row at the model WACC reproduces EV", f"=Sensitivity!B{rw}-EV", "ABS(B{r})<0.001"),
 ("Extension table at the model WACC and E = Ext_Yrs reproduces the live contracted value", "=INDEX(Sensitivity!B70:H70,MATCH(Ext_Yrs,Sensitivity!B60:H60,0))-Value_Contracted", "ABS(B{r})<1E-6"),
 ("Value per security falls as WACC rises across the grid", f"=SUMPRODUCT(--(Sensitivity!D{g0 + 1}:D{gN}>=Sensitivity!D{g0}:D{gN - 1}))", "B{r}=0"),
 ("Value rises with extension years at every WACC in the table", "=SUMPRODUCT(--(Sensitivity!C61:H70<Sensitivity!B61:G70))", "B{r}=0"),
 ("Market-implied WACC solves exactly (value at the result less price)", f"=Sensitivity!B{res1}", "ABS(B{r})<0.0001"),
 ("Consensus-implied WACC solves exactly", f"=Sensitivity!B{res2}", "ABS(B{r})<0.0001"),
 ("Hills M2 has exactly HB_Yrs years of pre-handback uplift (end 30 Jun 2048)", f"=COUNTIF(Build!{FC1}{BLK['HB']}:{FCN}{BLK['HB']},\">0\")-HB_Yrs", "OR(HB_Uplift=0,Ext_Yrs>0,B{r}=0)"),
 ("WestConnex FY2041 revenue recomputed: FY2040 x (1 + max(CPI, 0)) x (1 + Sydney traffic), the first year after the 4% floor ends", f"=INDEX(Build!{FC1}{BLK['REV'] + 7}:{FCN}{BLK['REV'] + 7},{idx(2041)})-INDEX(Build!{FC1}{BLK['REV'] + 7}:{FCN}{BLK['REV'] + 7},{idx(2040)})*(1+MAX(INDEX(Drivers!{FC1}8:{FCN}8,{idx(2041)}),0))*(1+INDEX(Drivers!{FC1}{R_T0}:{FCN}{R_T0},{idx(2041)}))", "ABS(B{r})<1E-9"),
 ("Hills M2 FY2030 revenue growth equals max(CPI, 4%) with Sydney traffic", f"=INDEX(Build!{FC1}{BLK['REV']}:{FCN}{BLK['REV']},{idx(2030)})/INDEX(Build!{FC1}{BLK['REV']}:{FCN}{BLK['REV']},{idx(2029)})-(1+MAX(INDEX(Drivers!{FC1}8:{FCN}8,{idx(2030)}),CPI4_Floor))*(1+INDEX(Drivers!{FC1}{R_T0}:{FCN}{R_T0},{idx(2030)}))", "ABS(B{r})<1E-12"),
 ("ExtBuild: CityLink FY2050 active fraction with a 5-year extension, from the end date recomputed by DATE()", f"=INDEX(ExtBuild!{FC1}{EXT_E[5] + CLI}:{FCN}{EXT_E[5] + CLI},{idx(2050)})-(DATE(YEAR(Assets!G{CLR})+5,MONTH(Assets!G{CLR}),DAY(Assets!G{CLR}))+1-DATE(2049,7,1))/(DATE(2050,7,1)-DATE(2049,7,1))", "ABS(B{r})<1E-12"),
 ("Identity (sanity line): discount rate equals Rf + asset beta x ERP under the capital cash flow method (Tax_Shield 0)", "=WACC-(Rf_Used+Beta_A*ERP)", "OR(Tax_Shield>0,ABS(B{r})<1E-12)"),
 ("WestConnex deal-implied rate solves (residual, A$m)", f"=Valuation!B{WCX_RESID}", "ABS(B{r})<0.001"),
 ("Switch inputs hold valid choices (scenario, beta method, debt basis, football-field extension)", "=Scenario*100+Beta_Method*10+Debt_Basis", "AND(OR(Scenario=1,Scenario=2,Scenario=3),OR(Beta_Method=1,Beta_Method=2,Beta_Method=3),OR(Debt_Basis=1,Debt_Basis=2),MOD(FF_Ext,5)=0,FF_Ext<=30)"),
 ("Extension inputs are multiples of 5 and the table covers Ext_Yrs + ExtOpt_Yrs", "=Ext_Yrs+ExtOpt_Yrs/100", "AND(MOD(Ext_Yrs,5)=0,Ext_Yrs>=0,Ext_Yrs<=30,MOD(ExtOpt_Yrs,5)=0,ExtOpt_Yrs>=0)"),
 ("Horizon covers every concession plus a 30-year extension", f"=YEAR(MAX(Assets!G{F1}:G{FN}))+31-Drivers!{FCN}2", "B{r}<=0"),
 ("No error values on the Cover (except the All checks cell, to avoid a circular reference), Inputs, Assets, Valuation, Sensitivity or DCF sheets", f"=SUMPRODUCT(--ISERROR(Cover!A1:D{7 + len(OUTS_PRE)}))+SUMPRODUCT(--ISERROR(Cover!A{9 + len(OUTS_PRE)}:D60))+SUMPRODUCT(--ISERROR(Inputs!A1:D200))+SUMPRODUCT(--ISERROR(Assets!A1:R60))+SUMPRODUCT(--ISERROR(Valuation!A1:F150))+SUMPRODUCT(--ISERROR(Sensitivity!A1:H100))+SUMPRODUCT(--ISERROR(DCF!A1:{FCN}16))", "B{r}=0"),
]
if SC:
    chk.append(("Pasted tables match the live model: live-scenario row (contracted value, model value, implied WACC) and the price and consensus used. Re-run run_tcl.py after changing inputs.",
                f"=ABS(INDEX(Sensitivity!B{SC[1]}:B{SC[3]},Scenario)-Value_Contracted)+ABS(INDEX(Sensitivity!C{SC[1]}:C{SC[3]},Scenario)-Value_PS)+ABS(INDEX(Sensitivity!E{SC[1]}:E{SC[3]},Scenario)-Implied_WACC)+ABS(Sensitivity!B{R_PB}-Price)+ABS(Sensitivity!C{R_PB}-Consensus_TP)",
                "B{r}<0.0005"))
for i, (t, f, test) in enumerate(chk):
    rr = 3 + i
    ck.cell(rr, 1, t); ck.cell(rr, 2, f).number_format = "0.000000"
    ck.cell(rr, 3, f'=IF(ISERROR(B{rr}),"CHECK",IF({test.format(r=rr)},"OK","CHECK"))')
nC = 3 + len(chk)
ck.cell(nC + 1, 1, "All checks").font = B
ck.cell(nC + 1, 3, f'=IF(COUNTIF(C3:C{nC - 1},"OK")={len(chk)},"OK","CHECK")').font = B
defname("All_Checks", ck, "C", nC + 1)
green = PatternFill("solid", fgColor="E3F1E8"); red = PatternFill("solid", fgColor="F7E3E1")
ck.conditional_formatting.add(f"C3:C{nC + 1}", CellIsRule(operator="equal", formula=['"OK"'], fill=green))
ck.conditional_formatting.add(f"C3:C{nC + 1}", CellIsRule(operator="equal", formula=['"CHECK"'], fill=red))
ck.freeze_panes = "A3"

# ======================================================================= Cover
cv["A1"] = "Transurban Group (ASX: TCL) · Concession-by-concession DCF"; cv["A1"].font = T
cv["A2"] = "Self-directed model by Kepler Lava. Built from Transurban's FY26 results (13 Aug 2026), concession terms in Transurban's filings, and LSEG market data. Not investment advice."
cv["A4"] = "Thesis (live: recalculates with the inputs)"; cv["A4"].font = SEC
EXTV = "INDEX(Sensitivity!B70:H70,MATCH(MIN(30,Ext_Yrs+ExtOpt_Yrs),Sensitivity!B60:H60,0))"
cv["A5"] = ('="At A$"&TEXT(Price,"0.00")&", Transurban is priced as if its contracted cash flows were discounted at "&TEXT(Implied_WACC,"0.0%")&'
            '", "&IF(Implied_WACC<Rf_Used,"below the "&TEXT(Rf_Used,"0.0%")&" risk-free rate","against a "&TEXT(Rf_Used,"0.0%")&" risk-free rate")&". At the model\'s "&TEXT(WACC,"0.0%")&" asset return the contracted concessions are worth A$"&TEXT(Value_Contracted,"0.00")&'
            '" a security, so about A$"&TEXT(Price-Value_Contracted,"0.00")&" ("&TEXT(1-Value_Contracted/Price,"0%")&" of the price) is value the contracts do not yet provide: renewals, extensions and new projects. A probability-weighted extension option adds A$"&TEXT(Value_PS-Value_Contracted,"0.00")&"; "'
            '&IF(' + EXTV + '>=Price,"a "&TEXT(MIN(30,Ext_Yrs+ExtOpt_Yrs),"0")&"-year extension of every eligible road would justify the price.","even a "&TEXT(MIN(30,Ext_Yrs+ExtOpt_Yrs),"0")&"-year extension of every eligible road falls short of the price.")&'
            '" The best counter-argument is the discount rate: private buyers paid about "&TEXT(Valuation!B' + str(XR0 + 12) + ',"0.0%")&" in today\'s terms for WestConnex. At that rate the model is worth A$"&TEXT(Valuation!B' + str(XMV) + ',"0.00")&" ("&TEXT(Valuation!B' + str(XMV) + '/Price-1,"+0%;-0%")&")"&IF(ISNUMBER(Valuation!B' + str(XEN) + '),IF(Valuation!B' + str(XEN) + '<=Ext_Yrs,", which covers the price with the extension already assumed, so the call turns on which discount rate you accept.",", and the price still needs about "&TEXT(Valuation!B' + str(XEN) + ',"0")&" years of extension in total on every eligible road. So owning the stock means believing in a private-market discount rate and renewals on top."),", and even 30 years of extension on every eligible road falls short of the price.")&IF(ABS(Valuation!B' + str(FY27_GAP) + ')<0.05," The model\'s first year ties to distribution guidance within "&TEXT(ABS(Valuation!B' + str(FY27_GAP) + '),"0%")&", so the gap is about the long run, not FY27."," Note: the model\'s first year differs from distribution guidance by "&TEXT(Valuation!B' + str(FY27_GAP) + ',"+0%;-0%")&".")&" Rating on the model rule: "&Rating&"."')
cv["A5"].alignment = Alignment(wrap_text=True, vertical="top"); cv.row_dimensions[5].height = 110
cv["A7"] = "Key outputs"; cv["A7"].font = SEC
outs = [("Contracted-concession value per security", "=Value_Contracted", DOL), ("Extension option per security", f"=Valuation!B{V['opt']}", DOL),
        ("Model value per security", "=Value_PS", DOL), ("Market price", "=Price", DOL), ("Upside / (downside)", f"=Valuation!B{V['up']}", PCT1),
        ("Rating (BUY > +15%, SELL < -15%)", "=Rating", "@"), ("Consensus target", "=Consensus_TP", DOL), ("Discount rate (expected asset return, capital cash flow method)", "=WACC", PCT), ("Cost of equity", "=Ke", PCT), ("Equity beta", "=Beta", "0.00"),
        ("Market-implied WACC on contracted cash flows", "=Implied_WACC", PCT), ("Extension needed at the model WACC to reach the price (years)", "=Ext_Needed", "0.0"),
        ("Enterprise value, contracted (A$m)", "=EV", NUM), ("Model EV / FY26 operating EBITDA", f"=Valuation!B{V['evx']}", X), ("Market EV / FY26 operating EBITDA", f"=Valuation!B{V['mevx']}", X),
        ("Scenario", '=CHOOSE(Scenario,"Bear","Base","Bull")', "@"), ("All checks", "=All_Checks", "@")]
assert outs[len(OUTS_PRE)][0] == "All checks"
for i, (t, f, fm) in enumerate(outs):
    cv.cell(8 + i, 1, t); c = cv.cell(8 + i, 2, f); c.number_format = fm; c.font = B
R_FF = 8 + len(outs) + 1
cv.cell(R_FF, 1, "Football field (A$ per security at the valuation date)").font = SEC
header(cv, R_FF + 1, ["Method", "Low", "High"])
GT = "Valuation!B" + str(RX + 3)
ff = [("Contracted DCF, Bear to Bull scenario (pasted; CPI, traffic, rates and extension probability move together)", f"=Sensitivity!B{SC[1]}" if SC else 0, f"=Sensitivity!B{SC[3]}" if SC else 0),
      ("Contracted DCF, WACC + to - FF_Band", f"=(SUMPRODUCT({UF},(1+WACC+FF_Band)^(-{TP}))+{EQ})/Securities*Roll", f"=(SUMPRODUCT({UF},(1+WACC-FF_Band)^(-{TP}))+{EQ})/Securities*Roll"),
      ("Contracted DCF with 0 years to FF_Ext years of extensions", "=Sensitivity!B70", "=INDEX(Sensitivity!B70:H70,MATCH(FF_Ext,Sensitivity!B60:H60,0))"),
      ("Contracted DCF at the WestConnex deal-equivalent rate, 0 to FF_Ext years of extensions", f"=Valuation!B{XE0}", f"=INDEX(Valuation!B{XE0}:B{XE1},FF_Ext/5+1)"),
      ("Model value (contracted + extension option), Bear to Bull (pasted)", f"=Sensitivity!C{SC[1]}" if SC else 0, f"=Sensitivity!C{SC[3]}" if SC else 0),
      ("Consensus target", "=Consensus_TP", "=Consensus_TP"), ("Market price", "=Price", "=Price")]
for i, (t, lo, hi) in enumerate(ff):
    rr = R_FF + 2 + i; cv.cell(rr, 1, t); cv.cell(rr, 2, lo).number_format = DOL; cv.cell(rr, 3, hi).number_format = DOL
R_HW = R_FF + 2 + len(ff) + 1
cv.cell(R_HW, 1, "How the model works").font = SEC
how = [
 "Inputs: every number with its source. V = verified in a named document; A = analyst assumption with rationale; S = switch; F = formula. Blue on cream = input; black = formula; grey = pasted output of a full model run.",
 "Assets: 19 roads with Transurban's proportional FY26 toll revenue, operating EBITDA and opex, ownership, concession end date, escalation type, FY26 tax paid and extension eligibility. Reconciles exactly to reported regional and group totals.",
 "Drivers: CPI, contractual escalation (CityLink fixed 4.25% to FY29; WestConnex greater of CPI or 4% to FY40; Hills M2 and Eastern Distributor greater of CPI or 4%; M7 CPI up or down; others CPI with no deflation cut; US dynamic pricing), traffic and ramp-up, FY2027 to FY2120.",
 "Build: per asset and year, revenue and opex grow separately (opex has a traffic-linked share; North America at US CPI), ownership changes by date (M5 West), an active fraction stops cash flow at each concession's end date (part years included), and lifecycle maintenance rises before handback.",
 "ExtBuild: the same cash flows with every eligible concession extended by 0 to 30 years, for the extension option and the WACC x extension table.",
 "DCF: corporate costs, maintenance and cash tax actually payable (capital cash flow method, so the discount rate is the expected asset return, Rf + asset beta x ERP), mid-year discounting, no terminal value.",
 "Valuation: EV to value per security (debt at market value), roll-forward to the valuation date, extension option, rating, bridge to consensus and price, a WestConnex transaction cross-check, and value by concession.",
 "Sensitivity: WACC grid, exact market-implied WACC (Newton's method), WACC x extension table, and pasted scenario and tornado results.",
 "Checks: reconciliations, independent recomputations and integrity tests. Every line must read OK.",
 "Simplifications: tolls escalate in the fiscal year the CPI applies (no quarterly lag); a part year is discounted at the full year's mid-point; maintenance is a share of toll revenue; FX is held at the FY26 rate; NSW toll-reform price changes are value-neutral (equalisation) and not modelled; M5 West keeps its own terms inside WestConnex; corporate costs get no tax deduction.",
]
for i, t in enumerate(how):
    c = cv.cell(R_HW + 1 + i, 1, f"{i + 1}. {t}"); c.alignment = Alignment(wrap_text=True, vertical="top")
cv.cell(R_HW + 2 + len(how), 1, "Units: A$ million unless stated. Fiscal years end 30 June. Proportional basis = Transurban's share of each asset.").font = I
cv.column_dimensions["A"].width = 100; cv.column_dimensions["B"].width = 14; cv.column_dimensions["C"].width = 14
cv.freeze_panes = "A4"

for ws in wb.worksheets: ws.sheet_view.showGridLines = False
wb.calculation.fullCalcOnLoad = True
wb.save(sys.argv[1])
print("saved", sys.argv[1], "checks", len(chk))
