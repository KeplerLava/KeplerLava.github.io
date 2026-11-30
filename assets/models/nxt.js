// NEXTDC capacity build-out valuation, version 1. A line-by-line port of models/NEXTDC_Buildout_Valuation.xlsx.
// Inputs use the workbook's own names; any formula input (Cost_MW, Gearing, ...) can be overridden by passing it. Checked against the workbook with node.
(function (root, factory) { if (typeof module === 'object' && module.exports) module.exports = factory(); else root.NXTModel = factory(); })(this, function () {
  const NXT_INPUTS = {"Base_FY": 2026, "BS_Date": "2026-06-30", "Val_Date": "2026-11-29", "Price": 9.56, "Shares": 759.75, "Consensus_TP": 12.86, "Bill_FY26": 175, "Contracted": 740.1, "OB_FY27": 197, "OB_FY28": 221, "OB_FY29": 80, "OB_FY30": 67.1, "FY27_Complete": 0.6, "Built_FY26": 287.9, "InProg_FY26": 537, "Total_IT": 3030, "New_MW": 60, "New_MW_Last": 2040, "Build_Buffer": 0.1, "NetRev_FY26": 405, "EBITDA_FY26": 248.8, "EBITDA_FY27": 397.5, "NetRev_FY27": 627.5, "Contracted_EBITDA": 1000, "EBITDA_Esc": 0.025, "Margin_LT": 0.67, "Capex_FY27_Gross": 5500, "Capex_FY27_Reimb": 500, "YoC": 0.1, "Capex_LB_ToDate": 4967, "Capex_Fit_ToDate": 4211, "Cost_Esc": 0.025, "Maint_Pct": 0.04, "Tax_Rate": 0.3, "PPE_FY26": 5761, "InvProp_FY26": 3237, "Tax_Life": 20, "Gamma": 0, "Gamma_Hi": 0.5, "Raise_Disc": 0.075, "Tax_Loss_FY26": 0, "Rf": 0.048, "ERP": 0.06, "Beta_D": 0.1, "Beta_NXT": 1.43, "NXT_MktCap": 7260, "NXT_EV": 9746, "Beta_EQIX": 0.96, "EQIX_MktCap": 97490, "EQIX_EV": 118935, "Beta_DLR": 1.01, "DLR_MktCap": 63240, "DLR_EV": 84061, "Beta_Method": 1, "Spread_Senior": 0.018, "Kd_Sub": 0.082, "Kd_Hyb": 0.095, "Tax_Shield": 0.3, "TV_Year": 2035, "TV_Method": 1, "TV_Mult": 18, "TV_g": 0.025, "Econ_Life": 30, "Debt_Senior": 1600, "Debt_Sub": 750, "Debt_Hyb": 1000, "Senior_Limit": 8700, "Hybrid_B": 700, "ND_Cap": 7, "Hyb_Treat": 1, "Cash": 876};
  // Comps (LSEG 27-29 Nov 2026): multiple, include, REIT
  const NXT_PEERS = [["Equinix", 20.72, 1, 1], ["Digital Realty", 19.81, 1, 1], ["Macquarie Technology", 11.84, 1, 0], ["GDS Holdings", 10.81, 0, 0], ["Iron Mountain", 16.17, 0, 1], ["NEXTDC", 38.82, 0, 0]];
  const PREC = { coresite: 29.4, airtrunkEVperMW: 24.0 * 1000 / 800 };
  const pd = s => { const [y, m, d] = s.split("-").map(Number); return Date.UTC(y, m - 1, d); };
  const DAY = 86400000, Y0 = 2026, Y1 = 2045, NY = Y1 - Y0 + 1;
  function run(over) {
    const o = over || {}, p = Object.assign({}, NXT_INPUTS, o);
    const F = (k, f) => (k in o ? o[k] : f());
    const Book = F("Book_FY", () => p.Base_FY + 4);
    const capex27 = F("Capex_FY27", () => p.Capex_FY27_Gross - p.Capex_FY27_Reimb);
    const costMW = F("Cost_MW", () => p.Contracted_EBITDA / p.Contracted / p.YoC);
    const taxBase0 = F("Tax_Base_FY26", () => p.PPE_FY26 + p.InvProp_FY26);
    const bA = (b, mc, ev) => (b * mc + p.Beta_D * (ev - mc)) / ev;
    const bNXT = bA(p.Beta_NXT, p.NXT_MktCap, p.NXT_EV), bEQ = bA(p.Beta_EQIX, p.EQIX_MktCap, p.EQIX_EV), bDLR = bA(p.Beta_DLR, p.DLR_MktCap, p.DLR_EV);
    const bAvg = F("BetaA_Avg", () => (bNXT + bEQ + bDLR) / 3);
    const hybDebt = p.Hyb_Treat === 1 ? 1 : 0;
    const gear = F("Gearing", () => (p.NXT_EV - p.NXT_MktCap - (p.Hyb_Treat === 2 ? p.Debt_Hyb : 0)) / p.NXT_EV);
    const beta = F("Beta", () => p.Beta_Method === 1 ? bAvg + (bAvg - p.Beta_D) * gear / (1 - gear) : p.Beta_NXT);
    const ke = F("Ke", () => p.Rf + beta * p.ERP);
    const kd = F("Kd", () => ((p.Rf + p.Spread_Senior) * p.Debt_Senior + p.Kd_Sub * p.Debt_Sub + p.Kd_Hyb * p.Debt_Hyb * hybDebt) / (p.Debt_Senior + p.Debt_Sub + p.Debt_Hyb * hybDebt));
    const kdF = F("Kd_Fund", () => ((p.Rf + p.Spread_Senior) * p.Debt_Senior + p.Kd_Sub * p.Debt_Sub + p.Kd_Hyb * p.Debt_Hyb) / (p.Debt_Senior + p.Debt_Sub + p.Debt_Hyb));
    const wacc = F("WACC", () => (1 - gear) * ke + gear * kd * (1 - p.Tax_Shield));
    const bMat = (bEQ + bDLR) / 2;
    const waccM = (1 - gear) * (p.Rf + (bMat + (bMat - p.Beta_D) * gear / (1 - gear)) * p.ERP) + gear * kd * (1 - p.Tax_Shield);
    // ---- Build
    const Z = () => new Array(NY).fill(0);
    const yr = Z().map((_, k) => Y0 + k), bill = Z(), avg = Z(), built = Z(), add = Z(), wip = Z(), funded = Z(), cost = Z(), epm = Z(), ebitda = Z(), dev = Z(), maint = Z(), capex = Z(), dep = Z(), tax = Z(), fcf = Z(), tp = Z(), inx = Z();
    const ob = { 2027: p.OB_FY27, 2028: p.OB_FY28, 2029: p.OB_FY29, 2030: p.OB_FY30 };
    bill[0] = p.Bill_FY26; built[0] = p.Built_FY26; ebitda[0] = p.EBITDA_FY26;
    for (let k = 1; k < NY; k++) {
      const y = yr[k], obk = ob[y] || 0;
      const nc = (y >= Book + 1 && y <= p.New_MW_Last) ? Math.min(p.New_MW, Math.max(0, p.Total_IT - bill[k - 1] - obk)) : 0;
      bill[k] = bill[k - 1] + obk + nc; avg[k] = (bill[k - 1] + bill[k]) / 2;
      cost[k] = costMW * Math.pow(1 + p.Cost_Esc, y - Book);
    }
    const e30 = p.Contracted_EBITDA / p.Contracted; let losses = p.Tax_Loss_FY26;
    for (let k = 1; k < NY; k++) {
      const y = yr[k];
      if (y === 2027) epm[k] = p.EBITDA_FY27 / avg[1];
      else if (y <= 2030) epm[k] = epm[1] + (e30 - epm[1]) * (y - (p.Base_FY + 1)) / (Book - p.Base_FY - 1);
      else epm[k] = epm[k - 1] * (1 + p.EBITDA_Esc);
      ebitda[k] = epm[k] * avg[k];
      if (y === 2027) { funded[k] = capex27 / cost[k]; add[k] = funded[k] * p.FY27_Complete; wip[k] = funded[k] - add[k]; }
      else if (y < Y1) {
        const req = Math.max(0, Math.max(bill[k + 1] * (1 + p.Build_Buffer), y === Book ? p.Built_FY26 + p.InProg_FY26 : 0) - built[k - 1]);
        add[k] = y === 2028 ? Math.max(wip[k - 1], req) : req;
      } else add[k] = Math.max(0, bill[k] * (1 + p.Build_Buffer) - built[k - 1]);
      built[k] = built[k - 1] + add[k];
      dev[k] = y === 2027 ? capex27 : Math.max(0, add[k] - wip[k - 1]) * cost[k];
      maint[k] = p.Maint_Pct * ebitda[k]; capex[k] = dev[k] + maint[k];
      let s = 0; for (let j = 1; j <= k; j++) if ((k - j) < p.Tax_Life) s += capex[j];
      dep[k] = taxBase0 / p.Tax_Life * (k <= p.Tax_Life ? 1 : 0) + s / p.Tax_Life;
      const ti = ebitda[k] - dep[k], used = ti > 0 ? Math.min(ti, losses) : 0;
      losses = losses - used + (ti < 0 ? -ti : 0);
      tax[k] = p.Tax_Rate * Math.max(0, ti - used);
      fcf[k] = ebitda[k] - capex[k] - tax[k]; tp[k] = k - 0.5; inx[k] = y <= p.TV_Year ? 1 : 0;
    }
    // ---- DCF
    const TT = p.TV_Year - p.Base_FY;
    const pvAt = w => { let s = 0; for (let k = 1; k < NY; k++) s += fcf[k] * inx[k] * Math.pow(1 + w, -tp[k]); return s; };
    const ebn = ebitda[TT + 1];
    const rep = built[TT] * cost[TT] * (1 + p.Cost_Esc) / p.Econ_Life;
    const pre = ebn * (1 - p.Maint_Pct) - rep, ssf = pre - p.Tax_Rate * Math.max(0, pre);
    const gord = w => ssf * Math.pow(1 + w, 0.5) / (w - p.TV_g);
    const tvm = p.TV_Mult * ebn, tvg = gord(wacc), tv = p.TV_Method === 1 ? tvm : tvg;
    const bridge = -p.Debt_Senior - p.Debt_Sub - (p.Hyb_Treat === 1 ? p.Debt_Hyb : 0) + p.Cash;
    const days = (pd(p.Val_Date) - pd(p.BS_Date)) / DAY, roll = Math.pow(1 + ke, days / 365);
    const pv = pvAt(wacc), ev = pv + tv * Math.pow(1 + wacc, -TT), v30 = (ev + bridge) / p.Shares, vps = v30 * roll;
    const tp12 = vps * (1 + ke), tpup = tp12 / p.Price - 1;
    const rating = tpup > 0.15 ? "BUY" : tpup < -0.15 ? "SELL" : "HOLD";
    const mimp = ((p.Price / roll * p.Shares - bridge) - pv) / (ebn * Math.pow(1 + wacc, -TT));
    const k_ = ssf / tvm, gimp = Math.pow((k_ + Math.sqrt(k_ * k_ + 4 * (1 + p.TV_g))) / 2, 2) - 1;
    const valueAt = (w, mult) => (pvAt(w) + (p.TV_Method === 1 ? (mult == null ? p.TV_Mult : mult) * ebn : gord(w)) * Math.pow(1 + w, -TT) + bridge) / p.Shares * roll;
    const dval = w => { let s = 0; for (let k = 1; k < NY; k++) s += fcf[k] * inx[k] * -tp[k] * Math.pow(1 + w, -tp[k] - 1);
      const g = p.TV_Method === 1 ? p.TV_Mult * ebn * -TT * Math.pow(1 + w, -TT - 1)
        : ssf * (0.5 * Math.pow(1 + w, -0.5) / (w - p.TV_g) - Math.pow(1 + w, 0.5) / Math.pow(w - p.TV_g, 2)) * Math.pow(1 + w, -TT) - TT * gord(w) * Math.pow(1 + w, -TT - 1);
      return (s + g) / p.Shares * roll; };
    const impliedWacc = price => { let best = 0.05, bd = Infinity; for (let i = 0; i < 9; i++) { const g = 0.05 + 0.01 * i, d = Math.abs(valueAt(g) - price); if (d < bd) { bd = d; best = g; } }
      let w = best; for (let i = 0; i < 6; i++) w = w - (valueAt(w) - price) / dval(w); return w; };
    // ---- Comps and precedents
    const ntmW = Math.min(1, Math.max(0, (Date.UTC(p.Base_FY + 1, 5, 30) - pd(p.Val_Date)) / DAY / 365));
    const ntm = ntmW * ebitda[1] + (1 - ntmW) * ebitda[2];
    const inc = NXT_PEERS.filter(x => x[2] === 1), reit = NXT_PEERS.filter(x => x[2] === 1 && x[3] === 1);
    const pAvg = inc.reduce((a, x) => a + x[1], 0) / inc.length, pLo = Math.min(...inc.map(x => x[1])), pHi = Math.max(...inc.map(x => x[1]));
    const rAvg = reit.reduce((a, x) => a + x[1], 0) / reit.length;
    const tf = g => 1 - (1 - ssf / pre) * (1 - g), rAdj = rAvg * tf(p.Gamma), rAdjHi = rAvg * tf(p.Gamma_Hi);
    const at = m => (m * ntm + bridge) / p.Shares;
    let bookFCF = 0, devBook = 0; for (let k = 1; k < NY; k++) if (yr[k] <= Book) { bookFCF += fcf[k] * Math.pow(1 + wacc, -tp[k]); devBook += dev[k]; }
    const fy30 = m => (m * ebitda[Book - p.Base_FY + 1] * Math.pow(1 + wacc, -(Book - p.Base_FY)) + bookFCF + bridge) / p.Shares * roll;
    const comps = { ntm, lo: at(pLo), mid: at(pAvg), hi: at(pHi), fy30: fy30(rAvg), fy30t: fy30(rAdj), reitAvg: rAvg, reitAdj: rAdj, reitAdjHi: rAdjHi };
    const prec = { lo: (PREC.coresite * p.EBITDA_FY26 + bridge) / p.Shares, hi: (PREC.coresite * ntm + bridge) / p.Shares,
      airtrunk: (PREC.airtrunkEVperMW * p.Contracted - devBook + bridge) / p.Shares, nxtLfl: (p.NXT_EV + devBook) / p.Contracted };
    // ---- Funding (financing view only)
    let nd = p.Debt_Senior + p.Debt_Sub + p.Debt_Hyb - p.Cash, eq = 0, peakNDx = nd / ebitda[0];
    const liq = p.Cash + p.Senior_Limit - p.Debt_Senior + p.Hybrid_B, eqByFY28 = [];
    for (let k = 1; k < NY; k++) {
      const ndp = nd - fcf[k] + kdF * Math.max(0, nd);
      const ceil = Math.min(p.ND_Cap * (k < NY - 1 ? ebitda[k + 1] : ebitda[k]), p.Debt_Senior + p.Debt_Sub + p.Debt_Hyb - p.Cash + liq);
      const ne = Math.max(0, ndp - ceil); eq += ne; nd = ndp - ne; peakNDx = Math.max(peakNDx, nd / ebitda[k]);
      if (yr[k] === 2028) eqByFY28.push(eq);
    }
    const dilution = eq / (p.Price * (1 - p.Raise_Disc)) / p.Shares;
    return { p, yr, bill, built, ebitda, dev, capex, tax, fcf, wacc, waccM, ke, kd, beta, gear, ev, pv, tv, ebn, ssf, rep, vps, tp12, tpup, rating, mimp, gimp,
      tvgx: tvg / ebn, tvgmx: gord(waccM) / ebn, iw: impliedWacc(p.Price), impliedWacc, valueAt, comps, prec, eqNeed: eq, eqByFY28: eqByFY28[0], dilution, peakNDx };
  }
  return { NXT_INPUTS, NXT_PEERS, run };
});
