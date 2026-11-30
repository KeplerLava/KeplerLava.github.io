"""Builds the final Honeywell workbook: recalculates every scenario and tornado case in LibreOffice and pastes the
results (grey cells) into the Sensitivity sheet. Run: python3 run_hon.py <final.xlsx>"""
import sys, os, json, subprocess, tempfile, shutil
from openpyxl import load_workbook
HERE = os.path.dirname(os.path.abspath(__file__)); BUILD = os.path.join(HERE, "build_hon.py")
tmp = tempfile.mkdtemp()
def run(ov, paste=None, out=None):
    out = out or os.path.join(tmp, "case.xlsx")
    subprocess.run(["python3", BUILD, out, json.dumps(ov) if ov else "-"] + ([paste] if paste else []), check=True, capture_output=True)
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", os.path.join(tmp, "o"), out], check=True, capture_output=True)
    wb = load_workbook(os.path.join(tmp, "o", os.path.basename(out)), data_only=True)
    def nm(n):
        s, c = list(wb.defined_names[n].destinations)[0]; return wb[s][c.replace("$", "")].value
    return {k: nm(n) for k, n in [("sotp", "SOTP_PS"), ("dcf", "DCF_PS"), ("ig", "Implied_g"), ("iw", "Implied_WACC"), ("tp", "TP_12m"), ("chk", "All_Checks"), ("price", "Price"), ("fp", "Input_FP"), ("rating", "Rating")]}
BEAR = {"G_BA": 0.04, "G_PAT": 0.03, "G_IA": 0.01, "M31_BA": 0.27, "M31_PAT": 0.22, "M31_IA": 0.185, "Mult_Adj": -0.10, "QNT_Price": 20}
BULL = {"G_BA": 0.08, "G_PAT": 0.07, "G_IA": 0.05, "M31_BA": 0.30, "M31_PAT": 0.25, "M31_IA": 0.215, "Mult_Adj": 0.10, "QNT_Price": 60}
CASES = [
 ("Scenario: Bear (growth -2 points, FY31 margins -1.5 points, multiples -10%, Quantinuum US$20)", BEAR, 1, False),
 ("Scenario: Base", {}, 2, False),
 ("Scenario: Bull (growth +2 points, FY31 margins +1.5 points, multiples +10%, Quantinuum US$60)", BULL, 3, False),
 ("Beta: Honeywell raw 0.78", {"Beta_Method": 2}, None, True),
 ("Beta: Honeywell Blume-adjusted", {"Beta_Method": 3}, None, True),
 ("Beta: peers on raw (unadjusted) betas", {"Blume_W": 1.0}, None, True),
 ("Equity risk premium 4.5%", {"ERP": 0.045}, None, False),
 ("Equity risk premium 5.5%", {"ERP": 0.055}, None, False),
 ("Perpetual growth 2.5%", {"TV_g": 0.025}, None, False),
 ("Perpetual growth 3.5%", {"TV_g": 0.035}, None, False),
 ("Corporate cost 1.5% of sales", {"Corp_Pct": 0.015}, None, False),
 ("Corporate cost 2.5% of sales", {"Corp_Pct": 0.025}, None, False),
 ("Building Automation growth 4%", {"G_BA": 0.04}, None, False),
 ("Building Automation growth 8%", {"G_BA": 0.08}, None, False),
 ("Process Automation and Technology FY31 margin 22%", {"M31_PAT": 0.22}, None, False),
 ("Process Automation and Technology FY31 margin 25%", {"M31_PAT": 0.25}, None, False),
 ("Industrial Automation at its peer average (17.1x)", {"IA_Mult": 2}, None, False),
 ("Second-half share 1 point below the FY25-derived base (higher run-rate)", {"H2_Share": "=(S3_25+FY25_Sales-S9_25)/FY25_Sales-0.01"}, None, False),
 ("Second-half share 1 point above the FY25-derived base (lower run-rate)", {"H2_Share": "=(S3_25+FY25_Sales-S9_25)/FY25_Sales+0.01"}, None, False),
 ("Quantinuum: 20% holding discount", {"QNT_Disc": 0.20}, None, False),
 ("Quantinuum at the IPO price (US$60)", {"QNT_Price": 60}, None, False),
 ("Cash tax rate 18%", {"Tax_Rate": 0.18}, None, False),
 ("Cash tax rate 23%", {"Tax_Rate": 0.23}, None, False),
 ("Working capital 10% of incremental sales", {"NWC_Pct": 0.10}, None, False),
 ("Working capital 20% of incremental sales", {"NWC_Pct": 0.20}, None, False),
 ("Restructuring cash doubled", {"Restr_27": 300, "Restr_28": 200, "Restr_On": 100}, None, False),
 ("Long-term receivables and other investments added", {"Incl_LTR": 1}, None, False),
 ("Environmental reserves 400", {"Env_Res": 400}, None, False),
 ("Environmental reserves 1,200 (or a residual non-Bendix asbestos amount of 400)", {"Env_Res": 1200}, None, False),
]
rows = []
for label, ov, scn, beta in CASES:
    res = run(ov); assert res["chk"] == "OK", (label, res)
    if scn == 2: base = res
    rows.append({"label": label, "sotp": res["sotp"], "dcf": res["dcf"], "ig": res["ig"], "tp": res["tp"], "scenario": scn, "beta": beta})
    print(f"{label:90s} sotp {res['sotp']:.2f} tp {res['tp']:.2f} {res['rating']} dcf {res['dcf']:.2f} ig {res['ig']:.2%} iw {res['iw']:.2%}")
p = os.path.join(tmp, "paste.json"); json.dump({"rows": rows, "price": base["price"], "fp": base["fp"]}, open(p, "w"))
final = run({}, paste=p, out=os.path.join(tmp, "final.xlsx"))
assert final["chk"] == "OK", final
shutil.copy(os.path.join(tmp, "o", "final.xlsx"), sys.argv[1]); print("FINAL", final)
