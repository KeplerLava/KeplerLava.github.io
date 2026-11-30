"""Builds the final Amcor workbook: recalculates every scenario and tornado case in LibreOffice and pastes the
results (grey cells) into the Sensitivity sheet. Run: python3 run_amc.py <final.xlsx>"""
import sys, os, json, subprocess, tempfile, shutil
from openpyxl import load_workbook
HERE = os.path.dirname(os.path.abspath(__file__)); BUILD = os.path.join(HERE, "build_amc.py")
tmp = tempfile.mkdtemp()
def run(ov, paste=None, out=None):
    out = out or os.path.join(tmp, "case.xlsx")
    subprocess.run(["python3", BUILD, out, json.dumps(ov) if ov else "-"] + ([paste] if paste else []), check=True, capture_output=True)
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", os.path.join(tmp, "o"), out], check=True, capture_output=True)
    wb = load_workbook(os.path.join(tmp, "o", os.path.basename(out)), data_only=True)
    def nm(n):
        s, c = list(wb.defined_names[n].destinations)[0]; return wb[s][c.replace("$", "")].value
    return {k: nm(n) for k, n in [("blend", "Blend_PS"), ("dcf", "DCF_PS"), ("eps28", "EPS_CY28"), ("acc3", "Acc_Y3"), ("lev27", "Lev_CY27"), ("tp", "TP_12m"),
                                  ("rating", "Rating"), ("pub", "Pub_PS"), ("iw", "Implied_WACC"), ("chk", "All_Checks"), ("price", "Price"), ("fp", "Input_FP")]}
CASES = [
 ("Scenario: Bear (80% of the synergy increment, organic EBIT +1.5%, sales +1.5%, peer multiples -10%)", {"Syn_Delivery": 0.8, "G_EBIT": 0.015, "G_Sales": 0.015, "Mult_Adj": -0.10}, 1),
 ("Scenario: Base", {}, 2),
 ("Scenario: Bull (115% of the synergy increment, organic EBIT +4.5%, sales +3.5%, peer multiples +10%)", {"Syn_Delivery": 1.15, "G_EBIT": 0.045, "G_Sales": 0.035, "Mult_Adj": 0.10}, 3),
 ("Synergy increment: 70% delivered", {"Syn_Delivery": 0.7}, None),
 ("Synergy increment: 120% delivered", {"Syn_Delivery": 1.2}, None),
 ("Synergies already in the trailing base: 60 lower", {"Syn_RR": "=Syn_Q4*4*EBIT_Share-60"}, None),
 ("Synergies already in the trailing base: 60 higher", {"Syn_RR": "=Syn_Q4*4*EBIT_Share+60"}, None),
 ("Terminal value on Gordon growth (2%) (Ball / Crown DCF leg only; the wider-panel leg stays on its exit multiple)", {"TV_Method": 2}, None),
 ("Peer multiples -10%", {"Mult_Adj": -0.10}, None),
 ("Peer multiples +10%", {"Mult_Adj": 0.10}, None),
 ("Equity risk premium 4.5%", {"ERP": 0.045}, None),
 ("Equity risk premium 5.5%", {"ERP": 0.055}, None),
 ("Raw (unadjusted) betas", {"Blume_W": 1.0}, None),
 ("Credit spread 1.8%", {"Kd_Spread": 0.018}, None),
 ("Organic EBIT growth 2%", {"G_EBIT": 0.02}, None),
 ("Organic EBIT growth 4%", {"G_EBIT": 0.04}, None),
 ("Sales growth 1.5% (value up: from CY2027 sales drive only capex and working capital; EBIT has its own growth input)", {"G_Sales": 0.015}, None),
 ("Sales growth 3.5% (value down, for the same reason)", {"G_Sales": 0.035}, None),
 ("No energy-cost recovery in CY2027", {"Energy_Recov": 0}, None),
 ("Ongoing restructuring 0", {"Restr_Ongoing": 0}, None),
 ("Ongoing restructuring 160", {"Restr_Ongoing": 160}, None),
 ("Tax rate from CY2027 16.5%", {"Tax_Fwd": 0.165}, None),
 ("Tax rate from CY2027 20%", {"Tax_Fwd": 0.20}, None),
 ("Dec-quarter tax rate 16.5% (moves value down: Dec EBIT is backed out of fixed EPS, so a lower rate lowers pre-tax EBIT in the CY2027 base)", {"TP_Tax": 0.165}, None),
 ("Dec-quarter tax rate 20% (moves value up, for the same reason)", {"TP_Tax": 0.20}, None),
 ("No CY2027 working-capital release", {"WC_Release_27": 0}, None),
 ("Interest rate drift 0", {"Refi_Drift": 0}, None),
 ("Interest rate drift +20bp a year", {"Refi_Drift": 0.002}, None),
 ("Standalone counterfactual: Q4 share 27%", {"Q4_Share": 0.27}, None),
 ("Standalone counterfactual: Q4 share 30%", {"Q4_Share": 0.30}, None),
 ("Standalone counterfactual growth 0%", {"G_Standalone": 0.0}, None),
 ("Standalone counterfactual growth 3%", {"G_Standalone": 0.03}, None),
 ("Standalone counterfactual growth 5%", {"G_Standalone": 0.05}, None),
]
rows = []
for label, ov, scn in CASES:
    res = run(ov); assert res["chk"] == "OK", (label, res)
    if scn == 2: base = res
    rows.append({"label": label, **{k: res[k] for k in ("blend", "dcf", "eps28", "acc3", "lev27", "tp", "rating", "pub")}, "scenario": scn})
    print(f"{label:92s} blend {res['blend']:.2f} tp {res['tp']:.2f} {res['rating']} dcf {res['dcf']:.2f} eps28 {res['eps28']:.2f} acc3 {res['acc3']:.1%} lev27 {res['lev27']:.2f} iw {res['iw']:.2%}")
p = os.path.join(tmp, "paste.json"); json.dump({"rows": rows, "price": base["price"], "fp": base["fp"]}, open(p, "w"))
final = run({}, paste=p, out=os.path.join(tmp, "final.xlsx"))
assert final["chk"] == "OK", final
shutil.copy(os.path.join(tmp, "o", "final.xlsx"), sys.argv[1]); print("FINAL", final)
