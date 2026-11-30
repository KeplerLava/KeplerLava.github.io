// Amcor (NYSE: AMCR) Berry merger look-back, accretion, deleveraging and valuation, version 8. A line-by-line port of models/Amcor_Berry_Merger.xlsx.
// Inputs use the workbook's own names; any formula input (WACC, Beta, DA_Pct, Syn_RR, ...) can be overridden by passing it. Checked against the workbook with node.
(function (root, factory) { if (typeof module === 'object' && module.exports) module.exports = factory(); else root.AMCModel = factory(); })(this, function () {
  const AMC_INPUTS = {"BS_Date": "2026-09-30", "Val_Date": "2026-11-27", "TP_End": "2026-12-31", "Price": 45.56, "Shares": 464.6, "Shares_Out": 462.35, "LSEG_MktCap": 21060, "Consensus_TP": 49.74, "Rating_Band": 0.15, "Syn_Target": 650, "Syn_Fin": 60, "Syn_Y1": 0.4, "Lev_Promise": 3, "Acc_Promise": 0.35, "Close_Date": "2025-04-30", "FCF_Guide0": 1850, "FCF_Guide1": 1550, "EPS_Guide0": 4.075, "TP_EPS0": 1.85, "EPS_9M25": 2.51, "Q4_Share": 0.285, "G_Standalone": 0.04, "G_SA_Lo": 0.03, "G_SA_Hi": 0.05, "Sales_FY26": 23506, "Sales_9M26": 17108, "EBITDA_FY26": 3673, "EBIT_FY26": 2813, "Int_FY26": 581, "Tax_FY26": 0.165, "EPS_FY26": 4.02, "Shares_FY26": 463.8, "EPS_FY25": 3.56, "FCF_FY26": 1303, "Capex_FY26": 922, "Syn_FY26": 285, "Syn_FY26_EBIT": 240, "Syn_Q4": 115, "ND_FY26": 12897, "Lev_FY26": 3.5, "Q3_Sales": 5914, "Q3_EBITDA": 892, "Q3_EBIT": 687, "Q3_EPS": 0.96, "Q4_Sales": 6398, "Q4_EBITDA": 1045, "Q4_EBIT": 836, "Q4_EPS": 1.23, "H1_Sales": 11194, "H1_EBITDA": 1736, "DPS_Prev": 0.65, "SQ_Sales": 6129, "SQ_Sales_PY": 5745, "SQ_EBITDA": 883, "SQ_EBITDA_PY": 909, "SQ_EBIT": 689, "SQ_Int": 153, "SQ_Tax": 96, "SQ_NI": 440, "SQ_EPS": 0.95, "SQ_Capex": 301, "SQ_FCF": -820, "SQ_Integ": 31, "SQ_Syn": 50, "ND_Sep": 14011, "Lev_Sep": 3.76, "ND_Tol": 50, "TP_EPS": 1.75, "TP_Lev_Guide": 3.6, "Lev_Tol": 0.1, "FCF_Dec_Guide": 800, "Syn_TP": 130, "TP_Tax": 0.18, "Integ_Dec": 60, "DPS_Q": 0.66, "Div_Ex": "2026-11-25", "Next_Ex": "2027-02-24", "G_Sales": 0.025, "G_EBIT": 0.03, "Energy_Recov": 50, "Syn_Plan27": 500, "Syn_Plan28": 575, "Syn_Delivery": 1, "NWC_Pct": 0.1, "WC_Release_27": 400, "Integ_27": 120, "Integ_28": 50, "Restr_Ongoing": 80, "SBC": 75, "DPS_G": 0.015, "Refi_Drift": 0.001, "Tax_Fwd": 0.18, "EPS_LoS": 0.1, "Lev_CY27_Guide": 3, "Rf": 0.041, "ERP": 0.05, "Beta_D": 0.1, "Blume_W": 0.67, "BR_AMCR": 0.54, "BR_BALL": 0.92, "MC_BALL": 17450, "EV_BALL": 24347, "BR_CCK": 0.5, "MC_CCK": 13540, "EV_CCK": 19286, "Kd_Spread": 0.014, "TV_g": 0.02, "TV_Method": 1, "M_BALL": 10.06, "M_CCK": 8.57, "Mult_Adj": 0, "PE_BALL": 15.17, "PE_CCK": 13.81, "N_SLGN": 7.17, "N_ATR": 11.32, "N_SON": 6.52};
  const PER = ["FY26A", "SepQ", "DecQ", "CY27", "CY28", "CY29", "CY30", "CY31"];
  const pd = s => { const [y, m, d] = s.split("-").map(Number); return Date.UTC(y, m - 1, d); };
  const DAY = 86400000;
  function run(over) {
    const o = over || {}, p = Object.assign({}, AMC_INPUTS, o);
    const F = (k, f) => (k in o ? o[k] : f());
    const bs = pd(p.BS_Date), val = pd(p.Val_Date);
    const avg = a => a.reduce((x, y) => x + y, 0) / a.length;
    // ---- Inputs block formulas
    const hor = F("Horizon", () => Math.round((Date.UTC(2031, 11, 31) - bs) / DAY / 365.25 * 4) / 4);
    const mcap = F("AMCR_MktCap", () => p.Price * p.Shares_Out);
    const synE = F("Syn_EBIT_Target", () => p.Syn_Target - p.Syn_Fin);
    const yrs3 = F("Yrs_Y3", () => (Date.UTC(2028, 11, 31) - Date.UTC(2025, 5, 30)) / DAY / 365.25);
    const dqInt = F("DQ_Int", () => p.SQ_Int), gDec = F("G_DecQ", () => p.SQ_Sales / p.SQ_Sales_PY - 1), sDec25 = F("Sales_Dec25", () => p.H1_Sales - p.SQ_Sales_PY);
    const ex = pd(p.Div_Ex), divPaid = F("Div_Paid", () => (ex > bs && ex <= val ? p.DPS_Q : 0));
    const ebShare = F("EBIT_Share", () => synE / p.Syn_Target), synRR = F("Syn_RR", () => p.Syn_Q4 * 4 * ebShare);
    const daPct = F("DA_Pct", () => ((p.Q3_EBITDA - p.Q3_EBIT) + (p.Q4_EBITDA - p.Q4_EBIT) + (p.SQ_EBITDA - p.SQ_EBIT)) / (p.Q3_Sales + p.Q4_Sales + p.SQ_Sales));
    const cxPct = F("Capex_Pct", () => p.Capex_FY26 / p.Sales_FY26);
    const kSep = F("K_Sep", () => p.SQ_Int * 4 / ((p.ND_FY26 + p.ND_Sep) / 2));
    const bl = t => F("B_" + t, () => p.Blume_W * p["BR_" + t] + (1 - p.Blume_W));
    const baA = F("BA_AMCR", () => (bl("AMCR") * mcap + p.Beta_D * p.ND_Sep) / (mcap + p.ND_Sep));
    const baP = t => F("BA_" + t, () => (bl(t) * p["MC_" + t] + p.Beta_D * (p["EV_" + t] - p["MC_" + t])) / p["EV_" + t]);
    const betaA = F("BetaA", () => avg([baA, baP("BALL"), baP("CCK")]));
    const gear = F("Gearing", () => p.ND_Sep / (p.ND_Sep + mcap));
    const beta = F("Beta", () => betaA + (betaA - p.Beta_D) * gear / (1 - gear));
    const ke = F("Ke", () => p.Rf + beta * p.ERP), kd = F("Kd", () => p.Rf + p.Kd_Spread);
    const W = F("WACC", () => (1 - gear) * ke + gear * kd * (1 - p.Tax_Fwd));
    const dps12 = F("DPS_12m", () => 2 * p.DPS_Q + 2 * p.DPS_Q * (1 + p.DPS_G));
    // ---- Forecast: FY26A, SepQ, DecQ, CY27-CY31
    const n = PER.length, Z = () => new Array(n).fill(null);
    const f = { len: Z(), dp: Z(), ns: Z(), sy: Z(), ebd: Z(), da: Z(), ebt: Z(), mg: Z(), int: Z(), kr: Z(), pbt: Z(), txb: Z(), ni: Z(), eps: Z(), eg: Z(),
      cx: Z(), ig: Z(), rs: Z(), ct: Z(), wc: Z(), lf: Z(), dv: Z(), nd: Z(), ltm: Z(), lv: Z(), uf: Z(), df: Z(), pv: Z() };
    for (let j = 0; j < n; j++) {
      f.len[j] = (j === 1 || j === 2) ? 0.25 : 1;
      if (j === 2) f.dp[j] = hor - 5 - 0.125; else if (j >= 3) f.dp[j] = hor - (7 - j) - 0.5;
      if (j === 0) {
        f.ns[0] = p.Sales_FY26; f.sy[0] = p.Syn_FY26_EBIT; f.ebd[0] = p.EBITDA_FY26; f.ebt[0] = p.EBIT_FY26; f.da[0] = f.ebd[0] - f.ebt[0];
        f.int[0] = p.Int_FY26; f.pbt[0] = f.ebt[0] - f.int[0]; f.txb[0] = p.Tax_FY26 * f.pbt[0]; f.ni[0] = f.pbt[0] - f.txb[0];
        f.eps[0] = f.ni[0] / p.Shares_FY26; f.eg[0] = p.EPS_FY26 / p.EPS_FY25 - 1; f.cx[0] = p.Capex_FY26; f.lf[0] = p.FCF_FY26; f.nd[0] = p.ND_FY26;
        f.ltm[0] = p.EBITDA_FY26 + p.SBC; f.lv[0] = f.nd[0] / f.ltm[0];
      } else if (j === 1) {
        f.ns[1] = p.SQ_Sales; f.ebd[1] = p.SQ_EBITDA; f.ebt[1] = p.SQ_EBIT; f.da[1] = f.ebd[1] - f.ebt[1];
        f.int[1] = p.SQ_Int; f.kr[1] = kSep; f.pbt[1] = f.ebt[1] - f.int[1]; f.txb[1] = p.SQ_Tax; f.ni[1] = f.pbt[1] - f.txb[1];
        f.eps[1] = f.ni[1] / p.Shares; f.cx[1] = p.SQ_Capex; f.ig[1] = p.SQ_Integ; f.rs[1] = p.Restr_Ongoing * f.len[1];
        f.ct[1] = f.txb[1] - p.TP_Tax * (f.ig[1] + f.rs[1]); f.lf[1] = p.SQ_FCF;
        f.wc[1] = f.lf[1] - (f.ebd[1] - f.cx[1] - f.int[1] - f.ct[1] - f.ig[1] - f.rs[1]);
        f.dv[1] = p.DPS_Prev * p.Shares_Out; f.nd[1] = p.ND_Sep;
        f.ltm[1] = p.H1_EBITDA - p.SQ_EBITDA_PY + p.Q3_EBITDA + p.Q4_EBITDA + f.ebd[1] + p.SBC; f.lv[1] = f.nd[1] / f.ltm[1];
      } else if (j === 2) {
        f.ns[2] = sDec25 * (1 + gDec); f.int[2] = dqInt;
        f.ebt[2] = (p.TP_EPS - f.eps[1]) * p.Shares / (1 - p.TP_Tax) + f.int[2];
        f.da[2] = daPct * f.ns[2]; f.ebd[2] = f.ebt[2] + f.da[2];
        f.pbt[2] = f.ebt[2] - f.int[2]; f.txb[2] = p.TP_Tax * f.pbt[2]; f.ni[2] = f.pbt[2] - f.txb[2]; f.eps[2] = f.ni[2] / p.Shares;
        f.cx[2] = cxPct * f.ns[2]; f.ig[2] = p.Integ_Dec; f.rs[2] = p.Restr_Ongoing * f.len[2];
        f.ct[2] = p.TP_Tax * (f.ebt[2] - f.int[2] - f.ig[2] - f.rs[2]); f.lf[2] = p.FCF_Dec_Guide;
        f.wc[2] = f.lf[2] - (f.ebd[2] - f.cx[2] - f.int[2] - f.ct[2] - f.ig[2] - f.rs[2]);
        f.dv[2] = p.DPS_Q * p.Shares_Out; f.nd[2] = f.nd[1] - f.lf[2] + f.dv[2];
        f.kr[2] = f.int[2] * 4 / ((f.nd[1] + f.nd[2]) / 2);
        f.ltm[2] = p.Q3_EBITDA + p.Q4_EBITDA + f.ebd[1] + f.ebd[2] + p.SBC; f.lv[2] = f.nd[2] / f.ltm[2];
        f.uf[2] = f.lf[2] + f.int[2] * (1 - p.TP_Tax);
      } else {
        let bsales, bebit, bsy, beps, extra;
        if (j === 3) {
          bsales = p.Q3_Sales + p.Q4_Sales + f.ns[1] + f.ns[2]; bebit = p.Q3_EBIT + p.Q4_EBIT + f.ebt[1] + f.ebt[2]; bsy = synRR;
          beps = p.Q3_EPS + p.Q4_EPS + f.eps[1] + f.eps[2]; extra = p.Energy_Recov;
        } else { bsales = f.ns[j - 1]; bebit = f.ebt[j - 1]; bsy = f.sy[j - 1]; beps = f.eps[j - 1]; extra = 0; }
        const plan = j === 3 ? p.Syn_Plan27 : j === 4 ? p.Syn_Plan28 : synE;
        f.ns[j] = bsales * (1 + p.G_Sales);
        f.sy[j] = synRR + (plan - synRR) * p.Syn_Delivery;
        f.ebt[j] = (bebit - bsy) * (1 + p.G_EBIT) + f.sy[j] + extra;
        const bda = j === 3 ? (p.Q3_EBITDA - p.Q3_EBIT + p.Q4_EBITDA - p.Q4_EBIT + f.da[1] + f.da[2]) : f.da[j - 1];
        f.da[j] = bda * (1 + p.G_EBIT); f.ebd[j] = f.ebt[j] + f.da[j];
        f.cx[j] = cxPct * f.ns[j]; f.ig[j] = j === 3 ? p.Integ_27 : j === 4 ? p.Integ_28 : 0; f.rs[j] = p.Restr_Ongoing;
        f.wc[j] = j === 3 ? p.WC_Release_27 - p.NWC_Pct * (f.ns[j] - bsales) : -p.NWC_Pct * (f.ns[j] - f.ns[j - 1]);
        f.dv[j] = p.DPS_Q * (2 + 2 * (1 + p.DPS_G)) * Math.pow(1 + p.DPS_G, j - 3) * p.Shares_Out;
        f.uf[j] = f.ebd[j] - f.cx[j] - p.Tax_Fwd * (f.ebt[j] - f.ig[j] - f.rs[j]) - f.ig[j] - f.rs[j] + f.wc[j];
        f.kr[j] = Math.min(kd, kSep + p.Refi_Drift * (j - 2));
        f.int[j] = f.kr[j] * (f.nd[j - 1] - 0.5 * (f.uf[j] - f.dv[j])) / (1 - 0.5 * f.kr[j] * (1 - p.Tax_Fwd));
        f.pbt[j] = f.ebt[j] - f.int[j]; f.txb[j] = p.Tax_Fwd * f.pbt[j]; f.ni[j] = f.pbt[j] - f.txb[j]; f.eps[j] = f.ni[j] / p.Shares;
        f.eg[j] = f.eps[j] / beps - 1;
        f.ct[j] = p.Tax_Fwd * (f.ebt[j] - f.int[j] - f.ig[j] - f.rs[j]);
        f.lf[j] = f.ebd[j] - f.cx[j] - f.int[j] - f.ct[j] - f.ig[j] - f.rs[j] + f.wc[j];
        f.nd[j] = f.nd[j - 1] - f.lf[j] + f.dv[j]; f.ltm[j] = f.ebd[j] + p.SBC; f.lv[j] = f.nd[j] / f.ltm[j];
      }
      if (j >= 2) { f.df[j] = Math.pow(1 + W, -f.dp[j]); f.pv[j] = f.uf[j] * f.df[j]; }
      f.mg[j] = f.ebt[j] / f.ns[j];
    }
    // ---- LookBack
    const ttmEPS = p.Q3_EPS + p.Q4_EPS + f.eps[1] + f.eps[2];
    const sa25 = p.EPS_9M25 / (1 - p.Q4_Share), sa26 = sa25 * (1 + p.G_Standalone), sa28 = sa25 * Math.pow(1 + p.G_Standalone, yrs3), m28 = f.eps[4];
    const lb = { y1syn: [p.Syn_Target * p.Syn_Y1, p.Syn_FY26], tpsyn: [p.Syn_TP, p.SQ_Syn], lev1: [p.Lev_Promise, p.Lev_FY26], fcf0: [p.FCF_Guide0, p.FCF_FY26], fcf1: [p.FCF_Guide1, p.FCF_FY26],
      eps0: [p.EPS_Guide0, p.EPS_FY26], tpeps: [p.TP_EPS0, p.TP_EPS], sa25, sa26, acc1: p.EPS_FY26 / sa26 - 1, sa28, m28, acc3: m28 / sa28 - 1,
      acc3lo: m28 / (sa25 * Math.pow(1 + p.G_SA_Hi, yrs3)) - 1, acc3hi: m28 / (sa25 * Math.pow(1 + p.G_SA_Lo, yrs3)) - 1,
      los: [ttmEPS * (1 + p.EPS_LoS), f.eps[3]], lev27: [p.Lev_CY27_Guide, f.lv[3]] };
    lb.gap = Math.max(0, lb.los[0] - lb.los[1]) * p.Shares / (1 - p.Tax_Fwd);
    // ---- Valuation
    const RT = (val - bs) / DAY / 365, U = w => Math.pow(1 + w, 0.5);
    const S31 = f.ns[7], E31 = f.ebd[7], EB31 = f.ebt[7], CX31 = f.cx[7];
    const pvF = w => { let s = 0; for (let j = 2; j < n; j++) s += f.uf[j] * Math.pow(1 + w, -f.dp[j]); return s; };
    const a = E31 - CX31 - p.Tax_Fwd * (EB31 - p.Restr_Ongoing) - p.Restr_Ongoing;
    const fcft = a * (1 + p.TV_g) - p.NWC_Pct * p.TV_g * S31;
    const mpeer = avg([p.M_BALL, p.M_CCK]) * (1 + p.Mult_Adj), e32 = E31 * (1 + p.TV_g);
    const tvmF = m => m * E31 * (1 + p.TV_g), tvgF = (w, g) => (a * (1 + g) - p.NWC_Pct * g * S31) / (w - g) * U(w);
    const tvb = w => (p.TV_Method === 1 ? tvmF(mpeer) : tvgF(w, p.TV_g));
    const dval = (w, tvend) => ((pvF(w) + tvend * Math.pow(1 + w, -hor) - p.ND_Sep) / p.Shares) * Math.pow(1 + ke, RT) - divPaid;
    const pv = pvF(W), tvm = mpeer * e32, tvg = fcft / (W - p.TV_g) * U(W), tv = p.TV_Method === 1 ? tvm : tvg;
    const gexit = (tvm * W - U(W) * a) / (tvm + U(W) * (a - p.NWC_Pct * S31));
    const pvtv = tv * Math.pow(1 + W, -hor), ev = pv + pvtv, tvx = tv / e32, tvsh = pvtv / ev, eq = ev - p.ND_Sep, v0 = eq / p.Shares;
    const vps = v0 * Math.pow(1 + ke, RT) - divPaid, up = vps / p.Price - 1;
    const dg = dval(W, tvgF(W, p.TV_g)), dx = dval(W, tvmF(mpeer)), dgx = dg - dx;
    const ntmw = F("NTM_W", () => Math.min(1, Math.max(0, (pd(p.TP_End) - val) / DAY / 365)));
    const ntme = ntmw * f.ebd[2] * 4 + (1 - ntmw) * f.ebd[3], ntmp = ntmw * f.eps[2] * 4 + (1 - ntmw) * f.eps[3];
    const cevAt = m => (m * ntme - p.ND_Sep) / p.Shares - divPaid;
    const cev = cevAt(mpeer), cevl = cevAt(Math.min(p.M_BALL, p.M_CCK) * (1 + p.Mult_Adj)), cevh = cevAt(Math.max(p.M_BALL, p.M_CCK) * (1 + p.Mult_Adj));
    const cpe = avg([p.PE_BALL, p.PE_CCK]) * ntmp;
    const lev_b = (p.EV_BALL - p.MC_BALL) / (p.EV_BALL / p.M_BALL), lev_c = (p.EV_CCK - p.MC_CCK) / (p.EV_CCK / p.M_CCK), lev_a = p.ND_Sep / ntme;
    const imx = (p.Price * p.Shares + p.ND_Sep) / ntme, ipe = p.Price / ntmp, yld = dps12 / p.Price;
    const blend = avg([vps, cev]), conc = (1 + (p.TV_Method === 1 ? tvsh : 0)) / 2, bup = blend / p.Price - 1;
    const wide = avg(["SLGN", "ATR", "SON"].map(t => p["N_" + t])) * (1 + p.Mult_Adj);
    const widec = cevAt(wide), wided = dval(W, tvmF(wide)), wideb = avg([widec, wided]), widetp = wideb * (1 + ke) - dps12, wideup = widetp / p.Price - 1;
    const pub = avg([blend, wideb]), pubup = pub / p.Price - 1;
    const NW = ["SLGN", "ATR", "SON"].map(t => p["N_" + t]), five = [p.M_BALL, p.M_CCK].concat(NW).sort((x, y) => x - y);
    const wcl = cevAt(Math.min(...NW) * (1 + p.Mult_Adj)), wch = cevAt(Math.max(...NW) * (1 + p.Mult_Adj));
    const atM = m => avg([cevAt(m), dval(W, tvmF(m))]) * (1 + ke) - dps12;
    const pool = avg(five) * (1 + p.Mult_Adj), med = five[2] * (1 + p.Mult_Adj), pooltp = atM(pool), medtp = atM(med);
    const tp1 = blend * (1 + ke) - dps12, tp1up = tp1 / p.Price - 1, tp = pub * (1 + ke) - dps12, tpup = tp / p.Price - 1, ret = (tp + dps12) / p.Price - 1;
    const rate = x => (x > p.Rating_Band ? "BUY" : x < -p.Rating_Band ? "SELL" : "HOLD");
    const rating1 = rate(tp1up), rating = rate(tpup), cgap = p.Consensus_TP / tp - 1;
    const fcfy = f.lf[4] / Math.pow(1 + p.TV_g, f.dp[4]) / mcap, fcfr = fcfy + p.TV_g;
    const xreq = (((p.Price + divPaid) / Math.pow(1 + ke, RT)) * p.Shares + p.ND_Sep - pv) * Math.pow(1 + W, hor);
    const ixm = xreq / e32, igr = (xreq * W - U(W) * a) / (xreq + U(W) * (a - p.NWC_Pct * S31));
    let lo = p.TV_Method === 1 ? 0.001 : p.TV_g + 0.0001, hi = 0.5, iw = 0;
    for (let s = 0; s < 45; s++) { iw = (lo + hi) / 2; if (s < 44) { if (dval(iw, tvb(iw)) - p.Price > 0) lo = iw; else hi = iw; } }
    // DCF grid: WACC (rows) x exit multiple or growth (columns), the workbook's Sensitivity block
    const grid = (dw, dm) => {
      dw = dw === undefined ? 0.005 : dw; const cols = [], rows = [], cells = [];
      for (let k = 0; k < 5; k++) cols.push(p.TV_Method === 1 ? mpeer + (k - 2) * (dm === undefined ? 1 : dm) : p.TV_g + (k - 2) * (dm === undefined ? 0.005 : dm));
      for (let i = 0; i < 5; i++) { const w = W + (i - 2) * dw; rows.push(w); cells.push(cols.map(c => (p.TV_Method === 1 ? dval(w, tvmF(c)) : (w <= c + 0.0001 ? null : dval(w, tvgF(w, c)))))); }
      return { rows, cols, cells };
    };
    return { f, PER, lb, hor, mcap, divPaid, daPct, cxPct, kSep, synRR, ebShare, betaA, gear, beta, ke, kd, wacc: W, dps12,
      pv, a, fcft, mpeer, e32, tvm, tvg, tv, gexit, pvtv, ev, tvx, tvsh, eq, v0, dcf: vps, up, dg, dx, dgx, ntmw, ntme, ntmp, cev, cevl, cevh, cpe,
      lev_b, lev_c, lev_a, imx, ipe, yld, blend, conc, bup, pub, pubup, tp1, tp1up, tp, tpup, ret, rating1, rating, cgap,
      wide, widec, wided, wideb, widetp, wideup, wcl, wch, pool, pooltp, med, medtp, fcfy, fcfr, xreq, ixm, igr, iw, grid, price: p.Price };
  }
  return { AMC_INPUTS, run };
});
