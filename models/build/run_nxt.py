"""Builds the final NEXTDC workbook: recalculates every scenario and tornado case in LibreOffice and pastes the
results (grey cells) into the Sensitivity sheet. Run: python3 run_nxt.py <final.xlsx>"""
import sys, os, json, subprocess, tempfile, shutil
from openpyxl import load_workbook
HERE = os.path.dirname(os.path.abspath(__file__)); BUILD = os.path.join(HERE, "build_nxt.py")
tmp = tempfile.mkdtemp()
def run(ov, paste=None, out=None):
    out = out or os.path.join(tmp, "case.xlsx")
    subprocess.run(["python3", BUILD, out, json.dumps(ov) if ov else "-"] + ([paste] if paste else []), check=True, capture_output=True)
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", os.path.join(tmp, "o"), out], check=True, capture_output=True)
    wb = load_workbook(os.path.join(tmp, "o", os.path.basename(out)), data_only=True)
    def nm(n):
        s, c = list(wb.defined_names[n].destinations)[0]; return wb[s][c.replace("$", "")].value
    return {k: nm(n) for k, n in [("vps", "DCF_PS"), ("iw", "Implied_WACC"), ("mimp", "Implied_Mult"), ("wacc", "WACC"), ("chk", "All_Checks"), ("price", "Price"), ("tp", "TP_12m"), ("eqn", "Equity_Need")]}
CASES = [
 ("Scenario: Bear (30MW a year of new contracts, 16x exit, 2.0% escalation)", {"New_MW": 30, "TV_Mult": 16, "EBITDA_Esc": 0.02}, 1),
 ("Scenario: Base", {}, 2),
 ("Scenario: Bull (100MW a year of new contracts, 20x exit, 3.0% escalation)", {"New_MW": 100, "TV_Mult": 20, "EBITDA_Esc": 0.03}, 3),
 ("Beta: NEXTDC raw 1.43", {"Beta_Method": 2}, None),
 ("Equity risk premium 5.0%", {"ERP": 0.05}, None),
 ("Equity risk premium 7.0%", {"ERP": 0.07}, None),
 ("Risk-free rate 4.3%", {"Rf": 0.043}, None),
 ("Risk-free rate 5.3%", {"Rf": 0.053}, None),
 ("No debt tax shield in the WACC", {"Tax_Shield": 0}, None),
 ("Exit multiple 14x", {"TV_Mult": 14}, None),
 ("Exit multiple 22x", {"TV_Mult": 22}, None),
 ("Terminal value: steady-state Gordon", {"TV_Method": 2}, None),
 ("Exit year FY2030", {"TV_Year": 2030}, None),
 ("Exit year FY2040", {"TV_Year": 2040}, None),
 ("No new contracts after the order book", {"New_MW": 0}, None),
 ("Build cost at the historical A$17.2m/MW (applied as FY30 dollars)", {"Cost_MW": 17.2}, None),
 ("Yield on cost 12%", {"YoC": 0.12}, None),
 ("Contracted EBITDA A$1.1bn (10% above the floor)", {"Contracted_EBITDA": 1100}, None),
 ("Maintenance capex 6% of EBITDA", {"Maint_Pct": 0.06}, None),
 ("Opening tax losses A$500m", {"Tax_Loss_FY26": 500}, None),
 ("Hybrid A treated as equity (bridge, gearing and cost of debt)", {"Hyb_Treat": 2}, None),
 ("Target gearing 55% (the funding schedule's book gearing)", {"Gearing": 0.55}, None),
 ("Funding: net debt cap 5.5x next-year EBITDA", {"ND_Cap": 5.5}, None),
 ("Funding: net debt cap 8.5x next-year EBITDA", {"ND_Cap": 8.5}, None),
 ("All MW funded by FY27 capex complete in FY27", {"FY27_Complete": 1.0}, None),
 ("Imputation: gamma 0.5 (affects the comps row only)", {"Gamma": 0.5}, None),
 ("Target gearing 35%", {"Gearing": 0.35}, None),
 ("Target gearing 40%", {"Gearing": 0.40}, None),
 ("No built-capacity buffer", {"Build_Buffer": 0}, None),
]
rows = []
for label, ov, scn in CASES:
    res = run(ov); assert res["chk"] == "OK", (label, res)
    if scn == 2: base = res
    rows.append({"label": label, "vps": res["vps"], "iw": res["iw"], "mimp": res["mimp"], "tp": res["tp"], "eqn": res["eqn"], "scenario": scn})
    print(f"{label:70s} eq {res['eqn']:.0f} vps {res['vps']:.4f} iw {res['iw']:.4%} mimp {res['mimp']:.2f} wacc {res['wacc']:.4%}")
p = os.path.join(tmp, "paste.json"); json.dump({"rows": rows, "price": base["price"]}, open(p, "w"))
final = run({}, paste=p, out=os.path.join(tmp, "final.xlsx"))
assert final["chk"] == "OK", final
shutil.copy(os.path.join(tmp, "o", "final.xlsx"), sys.argv[1]); print("FINAL", final)
