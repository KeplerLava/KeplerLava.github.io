// Honeywell (post-breakup) segment SOTP with a DCF cross-check, version 4. A line-by-line port of models/Honeywell_SOTP.xlsx.
// Inputs use the workbook's own names; any formula input (H2_Share, DA_Pct, WACC, Beta, ...) can be overridden by passing it. Checked against the workbook with node.
(function (root, factory) { if (typeof module === 'object' && module.exports) module.exports = factory(); else root.HONModel = factory(); })(this, function () {
  const HON_INPUTS = {"BS_Date": "2026-09-30", "Val_Date": "2026-11-27", "FY0": 2026, "Price": 228.48, "Shares": 319.2, "Consensus_TP": 259.45, "HON_MktCap": 72510, "HON_EV": 83154, "HON_NTM_LSEG": 16.14, "Rep_S9": 14994, "Rep_S9tot": 15004, "Rep_P9": 2991, "Rep_S3": 4994, "Rep_P3": 1062, "Rep_Debt": 16593, "Rep_CashInv": 6186, "S9_BA": 5904, "P9_BA": 1584, "S3_BA": 2020, "P3_BA": 546, "S9_PAT": 5051, "P9_PAT": 1142, "S3_PAT": 1859, "P3_PAT": 412, "S9_IA": 4039, "P9_IA": 703, "S3_IA": 1115, "P3_IA": 205, "P9_Corp": -438, "P3_Corp": -101, "S9_QNT": 10, "IA_Divest": -0.27, "PAT_Acq": 0.08, "Org_BA": 0.08, "Org_PAT": 0.08, "Org_IA": 0.04, "FY25_Sales": 19915, "FY25_Prof": 3507, "S9_25": 14703, "S3_25": 4929, "P9_25": 2563, "P3_25": 866, "Sales_Lo": 20000, "Sales_Hi": 20100, "Margin_FY26": 0.205, "FCF_FY26": 2100, "OCF_FY26": 2100, "Capex_FY26": 600, "Sep_FY26": 500, "QNTcf_FY26": 100, "OCF_9M": 932, "Capex_9M": 369, "NetInt_9M": 372, "WC_9M": 438, "EPS_Mid": 8.425, "Shares_Guide": 319.4, "DCF_Band": 0.05, "Pension_9M": 263, "G_BA": 0.06, "M31_BA": 0.285, "G_PAT": 0.05, "M31_PAT": 0.235, "G_IA": 0.03, "M31_IA": 0.2, "Corp_Pct": 0.02, "Restr_27": 150, "Restr_28": 100, "Restr_On": 50, "Dep_9M": 215, "AmortOther_Q3": 55, "NWC_Pct": 0.15, "Tax_Rate": 0.2, "M_JCI": 15.42, "M_TT": 16.52, "M_EMR": 16.05, "M_ROK": 18.18, "M_ABB_FY1": 17.06, "ABB_26": 16.3, "ABB_27": 14.2, "IA_Mult": 1, "Mult_Adj": 0, "X26_SU": 14.2, "X27_SU": 12.2, "X26_CARR": 12, "X27_CARR": 11.2, "X26_AME": 21.4, "X27_AME": 17.8, "QNT_Price": 34.02, "QNT_Lo": 20, "QNT_IPO": 60, "QNT_Shares": 265.82, "EqMeth_BV": 7273, "QNT_BV": 7113, "QNT_EqLoss": 412, "QNT_Reuters": 0.481, "QNT_Gain": 6629, "QNT_TaxOnGain": 1572, "QNT_Disc": 0, "CP": 2424, "LTD_Cur": 3783, "LTD": 10386, "Cash": 5694, "STI": 492, "NCI": 237, "OPEB": 80, "LTR": 1114, "Incl_LTR": 0, "Env_Res": 800, "Asb_Res": 0, "Pension_Note": 0, "Pension_Mult": 10, "Rf": 0.041, "ERP": 0.05, "Beta_D": 0.05, "Blume_W": 0.67, "BR_JCI": 1.3, "MC_JCI": 82320, "EV_JCI": 91017, "BR_TT": 1.17, "MC_TT": 88900, "EV_TT": 91913, "BR_EMR": 1.19, "MC_EMR": 89030, "EV_EMR": 99417, "BR_ROK": 1.52, "MC_ROK": 43270, "EV_ROK": 46121, "BR_SU": 1.2, "MC_SU": 129490, "EV_SU": 146050, "BR_CARR": 1.29, "MC_CARR": 43880, "EV_CARR": 54400, "BR_AME": 0.96, "MC_AME": 55610, "EV_AME": 57430, "Beta_HON_Raw": 0.78, "Beta_Method": 1, "Kd_Spread": 0.009, "Tax_Shield": 0.21, "TV_g": 0.03, "Div_Paid": 0.7};
  const SEGS = ["BA", "PAT", "IA"], MAP = { BA: ["JCI", "TT"], PAT: ["EMR", "ABB"], IA: ["ROK", "EMR"] };
  const BPEERS = ["JCI", "TT", "EMR", "ROK", "SU", "CARR", "AME"];
  const pd = s => { const [y, m, d] = s.split("-").map(Number); return Date.UTC(y, m - 1, d); };
  const DAY = 86400000;
  function run(over) {
    const o = over || {}, p = Object.assign({}, HON_INPUTS, o);
    const F = (k, f) => (k in o ? o[k] : f());
    const bs = pd(p.BS_Date), val = pd(p.Val_Date), dec0 = Date.UTC(p.FY0, 11, 31);
    const days = (a, b) => (a - b) / DAY;
    const sum = a => a.reduce((x, y) => x + y, 0), avg = a => sum(a) / a.length;
    // ---- Inputs block formulas
    const H2 = F("H2_Share", () => (p.S3_25 + p.FY25_Sales - p.S9_25) / p.FY25_Sales);
    const H2M = F("H2_MarginF", () => (p.FY25_Prof / p.FY25_Sales) / ((p.P3_25 + p.FY25_Prof - p.P9_25) / (p.S3_25 + p.FY25_Sales - p.S9_25)));
    const corpQ4 = F("Corp_Q4", () => p.P3_Corp);
    const mid = p.Sales_Lo / 2 + p.Sales_Hi / 2;
    const daPct = F("DA_Pct", () => (p.Dep_9M * 4 / 3 + p.AmortOther_Q3 * 4) / mid);
    const capexPct = F("Capex_Pct", () => p.Capex_9M / (p.S9_BA + p.S9_PAT + p.S9_IA + p.S9_QNT));
    const W = F("NTM_W", () => Math.min(1, Math.max(0, days(dec0, val) / 365)));
    const M = { JCI: p.M_JCI, TT: p.M_TT, EMR: p.M_EMR, ROK: p.M_ROK };
    M.ABB = F("M_ABB", () => p.M_ABB_FY1 * (W + (1 - W) * F("ABB_Step", () => p.ABB_27 / p.ABB_26)));
    const qFV = F("QNT_FV", () => p.QNT_IPO), qHeld = F("QNT_Held", () => (p.QNT_BV + p.QNT_EqLoss) / qFV);
    const qRate = F("QNT_TaxRate", () => p.QNT_TaxOnGain / p.QNT_Gain), qBasis = F("QNT_Basis", () => qHeld * qFV - p.QNT_Gain);
    const nd = F("Net_Debt", () => p.CP + p.LTD_Cur + p.LTD - p.Cash - p.STI);
    const BA = {}; BPEERS.forEach(t => { BA[t] = F("BA_" + t, () => ((p.Blume_W * p["BR_" + t] + 1 - p.Blume_W) * p["MC_" + t] + p.Beta_D * (p["EV_" + t] - p["MC_" + t])) / p["EV_" + t]); });
    const gear = F("Gearing", () => nd / (nd + p.HON_MktCap));
    const bPeer = F("BetaA_Peer", () => avg(BPEERS.map(t => BA[t])));
    const beta = F("Beta", () => [bPeer + (bPeer - p.Beta_D) * gear / (1 - gear), p.Beta_HON_Raw, p.Blume_W * p.Beta_HON_Raw + 1 - p.Blume_W][p.Beta_Method - 1]);
    const ke = F("Ke", () => p.Rf + beta * p.ERP), kd = F("Kd", () => p.Rf + p.Kd_Spread);
    const wacc = F("WACC", () => (1 - gear) * ke + gear * kd * (1 - p.Tax_Shield));
    const dps12 = F("DPS_12m", () => 4 * p.Div_Paid);
    // ---- Segments: run-rate block and FY2026-FY2031
    const Q4S = mid - p.S9_BA - p.S9_PAT - p.S9_IA - p.S9_QNT;
    const Q4P = p.Margin_FY26 * mid - (p.P9_BA + p.P9_PAT + p.P9_IA + p.P9_Corp) - corpQ4;
    const sS3 = p.S3_BA + p.S3_PAT + p.S3_IA, sP3 = p.P3_BA + p.P3_PAT + p.P3_IA;
    const RR = {};
    SEGS.forEach(k => {
      const h2s = p["S3_" + k] + Q4S * p["S3_" + k] / sS3, h2p = p["P3_" + k] + Q4P * p["P3_" + k] / sP3;
      const s = h2s / H2, m = h2p / h2s * H2M; RR[k] = { s, m, e: s * m + daPct * s };
    });
    const rrCorp = (p.P3_Corp + corpQ4) * 2, rrTot = sum(SEGS.map(k => RR[k].s));
    const Y = [2026, 2027, 2028, 2029, 2030, 2031], seg = {};
    SEGS.forEach(k => { seg[k] = { s: [], m: [], p: [], e: [] }; });
    const tot = [], corp = [], sp = [], ebitda = [], capex = [], nwc = [], tax = [], restr = [], fcf = [], tp = [];
    Y.forEach((y, j) => {
      SEGS.forEach(k => {
        const g = seg[k];
        if (j === 0) { g.s[0] = p["S9_" + k] + Q4S * p["S3_" + k] / sS3; g.p[0] = p["P9_" + k] + Q4P * p["P3_" + k] / sP3; g.m[0] = g.p[0] / g.s[0]; }
        else { g.s[j] = (j === 1 ? RR[k].s : g.s[j - 1]) * (1 + p["G_" + k]); g.m[j] = RR[k].m + (p["M31_" + k] - RR[k].m) * (y - p.FY0) / 5; g.p[j] = g.s[j] * g.m[j]; }
        g.e[j] = g.p[j] + daPct * g.s[j];
      });
      tot[j] = sum(SEGS.map(k => seg[k].s[j])) + (j === 0 ? p.S9_QNT : 0);
      corp[j] = j === 0 ? p.P9_Corp + corpQ4 : -p.Corp_Pct * tot[j];
      sp[j] = sum(SEGS.map(k => seg[k].p[j])) + corp[j];
      ebitda[j] = sp[j] + daPct * (tot[j] - (j === 0 ? p.S9_QNT : 0));
      if (j === 0) { fcf[0] = (p.OCF_FY26 - p.OCF_9M) - (p.Capex_FY26 - p.Capex_9M) + p.NetInt_9M / 3 * (1 - p.Tax_Shield); tp[0] = days(dec0, bs) / 365 / 2; }
      else {
        capex[j] = capexPct * tot[j]; nwc[j] = p.NWC_Pct * (tot[j] - (j === 1 ? rrTot : tot[j - 1]));
        restr[j] = j === 1 ? p.Restr_27 : j === 2 ? p.Restr_28 : p.Restr_On; tax[j] = p.Tax_Rate * (sp[j] - restr[j]);
        fcf[j] = ebitda[j] - capex[j] - nwc[j] - tax[j] - restr[j]; tp[j] = days(Date.UTC(y, 5, 30), bs) / 365;
      }
    });
    // ---- SOTP
    const rows = {};
    SEGS.forEach(k => {
      const ms = MAP[k].map(t => M[t]);
      rows[k] = { ntm: W * RR[k].e + (1 - W) * seg[k].e[1], avg: avg(ms), lo: Math.min(...ms), hi: Math.max(...ms) };
    });
    SEGS.forEach(k => { const r = rows[k]; r.mult = (k === "IA" ? (p.IA_Mult === 1 ? Math.min(r.lo, rows.PAT.avg) : r.avg) : r.avg) * (1 + p.Mult_Adj); r.ev = r.ntm * r.mult; });
    const segE = sum(SEGS.map(k => rows[k].ntm)), segEV = sum(SEGS.map(k => rows[k].ev));
    const corpNTM = W * rrCorp + (1 - W) * corp[1], corpMult = segEV / segE;
    const ntm = segE + corpNTM, opEV = segEV + corpNTM * corpMult;
    const blendLo = sum(SEGS.map(k => rows[k].ntm * rows[k].lo)) / segE, blendHi = sum(SEGS.map(k => rows[k].ntm * rows[k].hi)) / segE;
    const qmv = qHeld * p.QNT_Price, qtx = -qRate * Math.max(0, qmv * (1 - p.QNT_Disc) - qBasis), qds = -qmv * p.QNT_Disc, qnet = qmv + qtx + qds;
    const oth = F("EqMeth_Other", () => p.EqMeth_BV - p.QNT_BV), ltr = p.Incl_LTR * p.LTR, ndl = -nd, nci = -p.NCI - p.OPEB - p.Env_Res - p.Asb_Res;
    const fq = days(val, bs) / days(dec0, bs);
    const cfq = fcf[0] * fq - p.NetInt_9M / 3 * (1 - p.Tax_Shield) * fq - p.Div_Paid * p.Shares;
    const eqv = opEV + qnet + oth + ltr + ndl + nci + cfq, vps = eqv / p.Shares, up = vps / p.Price - 1;
    const tpx = vps * (1 + ke) - dps12, tpup = tpx / p.Price - 1, rating = tpup > 0.15 ? "BUY" : tpup < -0.15 ? "SELL" : "HOLD";
    const imx = (p.Price * p.Shares - qnet - oth - ltr - ndl - nci - cfq) / ntm;
    const wide = avg(["SU", "CARR", "AME"].map(t => W * p["X26_" + t] + (1 - W) * p["X27_" + t]));
    const widev = (ntm * wide + qnet + oth + ltr + ndl + nci + cfq) / p.Shares, widetp = widev * (1 + ke) - dps12;
    // ---- DCF
    const BRX = oth + ltr + ndl + nci, s31 = tot[5], m31 = ebitda[5] / s31, cx = Math.max(capexPct, daPct);
    const k_ = m31 - cx - p.Tax_Rate * (m31 - daPct) - p.Restr_On * (1 - p.Tax_Rate) / s31;
    const TN = days(Date.UTC(p.FY0 + 5, 11, 31), bs) / 365, RT = days(val, bs) / 365;
    const pvF = w => sum(fcf.map((f, j) => f * Math.pow(1 + w, -tp[j])));
    const tvf = (w, g) => s31 * (k_ * (1 + g) - p.NWC_Pct * g) / (w - g);
    const dval = (w, g) => ((pvF(w) + tvf(w, g === undefined ? p.TV_g : g) * Math.pow(1 + w, 0.5 - TN) + BRX) / p.Shares) * Math.pow(1 + ke, RT) - p.Div_Paid + qnet / p.Shares;
    const pv = pvF(wacc), tv = tvf(wacc, p.TV_g), pvtv = tv * Math.pow(1 + wacc, 0.5 - TN), ev = pv + pvtv;
    const dcf = ((ev + BRX) / p.Shares) * Math.pow(1 + ke, RT) - p.Div_Paid + qnet / p.Shares;
    const xreq = (((p.Price + p.Div_Paid - qnet / p.Shares) / Math.pow(1 + ke, RT)) * p.Shares - BRX - pv) / Math.pow(1 + wacc, 0.5 - TN);
    const gimp = (xreq * wacc - s31 * k_) / (xreq + s31 * (k_ - p.NWC_Pct));
    const bisect = target => { let lo = p.TV_g + 0.0001, hi = 0.5, m = 0; for (let s = 0; s < 45; s++) { m = (lo + hi) / 2; const e = dval(m) - target; if (s < 44) { if (e > 0) lo = m; else hi = m; } } return m; };
    const iw = bisect(p.Price), pw = bisect(vps);
    return { sotp: vps, up, tp: tpx, tpup, rating, dcf, dcfUp: dcf / p.Price - 1, wacc, ke, beta, iw, pwacc: pw, ig: gimp, opEV, ntm, mult: opEV / ntm, imx, blendLo, blendHi,
      qnet, qps: qnet / p.Shares, ndl, nci, cfq, oth, ltr, wide, widev, widetp, tvsh: pvtv / ev, rows, corpNTM, corpMult, price: p.Price, fcf, ebitda, tot };
  }
  return { HON_INPUTS, run };
});
