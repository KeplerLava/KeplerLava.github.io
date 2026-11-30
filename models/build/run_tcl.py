"""Builds the final Transurban workbook: recalculates every scenario and tornado case in LibreOffice,
pastes the results into the Sensitivity sheet. The thesis on the Cover is a live formula.
Run: python3 run_tcl.py <final.xlsx>"""
import sys, os, json, subprocess, tempfile
from openpyxl import load_workbook
HERE = os.path.dirname(os.path.abspath(__file__)); BUILD = os.path.join(HERE, "build_tcl.py")
tmp = tempfile.mkdtemp()
def run(ov, paste=None, out=None):
    out = out or os.path.join(tmp, "case.xlsx")
    args = ["python3", BUILD, out, json.dumps(ov) if ov else "-"] + ([paste] if paste else [])
    subprocess.run(args, check=True, capture_output=True)
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", os.path.join(tmp, "o"), out], check=True, capture_output=True)
    wb = load_workbook(os.path.join(tmp, "o", os.path.basename(out)), data_only=True)
    def nm(n):
        s, c = list(wb.defined_names[n].destinations)[0]; return wb[s][c.replace("$", "")].value
    return {k: nm(n) for k, n in [("vc", "Value_Contracted"), ("vm", "Value_PS"), ("wacc", "WACC"), ("iw", "Implied_WACC"), ("ext", "Ext_Needed"), ("price", "Price"), ("tp", "Consensus_TP"), ("chk", "All_Checks"), ("ke", "Ke"), ("beta", "Beta"), ("iwtp", "Implied_WACC_TP")]}
CASES = [
 ("Scenario: Bear (CPI 2.0%, traffic 0.5%, Rf -0.5%, extension 25%)", {"Scenario": 1}, 1),
 ("Scenario: Base", {}, 2),
 ("Scenario: Bull (CPI 3.0%, traffic 1.5%, Rf +0.5%, extension 75%)", {"Scenario": 3}, 3),
 ("Beta: Transurban 0.71, un-levered at observed gearing", {"Beta_Method": 2}, None),
 ("Beta: Transurban Blume-adjusted, un-levered at observed gearing", {"Beta_Method": 3}, None),
 ("Debt deducted at face value", {"Debt_Basis": 2}, None),
 ("Debt beta 0.20 (expected debt return higher)", {"Beta_D": 0.2}, None),
 ("Equity risk premium 5.0%", {"ERP": 0.05}, None),
 ("Equity risk premium 7.0%", {"ERP": 0.07}, None),
 ("Risk-free rate 4.3%", {"Rf": 0.043}, None),
 ("Risk-free rate 5.3%", {"Rf": 0.053}, None),
 ("Opex growth at CPI (0% real)", {"Opex_Real": 0.0}, None),
 ("Opex growth CPI + 1.0%", {"Opex_Real": 0.01}, None),
 ("Maintenance -20%", {"Maint_FY26": 112.8}, None),
 ("Maintenance +20%", {"Maint_FY26": 169.2}, None),
 ("Tax-shielded groups pay tax from FY2028", {"Group_Tax_FY": 2028}, None),
 ("Tax-shielded groups pay tax from FY2040", {"Group_Tax_FY": 2040}, None),
 ("Tax floor applied in one step (no phase-in)", {"Group_Tax_Phase": 1}, None),
 ("No pre-handback maintenance uplift", {"HB_Uplift": 0}, None),
 ("Escalation on CPI4 roads at CPI only (no 4% floor)", {"CPI4_Floor": -1}, None),
 ("Extension option probability 25% (Base)", {"ExtOpt_Prob": 0.25}, None),
 ("Extension option probability 75% (Base)", {"ExtOpt_Prob": 0.75}, None),
 ("No West Gate Tunnel ramp-up", {"WGT_Ramp2": 0, "WGT_Ramp3": 0}, None),
]
rows = []
for label, ov, scn in CASES:
    res = run(ov); assert res["chk"] == "OK", (label, res)
    if scn == 2: base_res = res
    rows.append({"label": label, "vc": res["vc"], "vm": res["vm"], "wacc": res["wacc"], "iw": res["iw"], "scenario": scn})
    print(f"{label:55s} vc {res['vc']:.4f} vm {res['vm']:.4f} wacc {res['wacc']:.4%} iw {res['iw']:.4%}")
base = rows[1]
p = os.path.join(tmp, "paste.json"); json.dump({"rows": rows, "base_vm": base["vm"], "price": base_res["price"], "tp": base_res["tp"]}, open(p, "w"))
final = run({}, paste=p, out=os.path.join(tmp, "final.xlsx"))
assert final["chk"] == "OK", final
import shutil; shutil.copy(os.path.join(tmp, "o", "final.xlsx"), sys.argv[1])  # recalculated copy, so cached values show in any viewer
print("FINAL", final)
