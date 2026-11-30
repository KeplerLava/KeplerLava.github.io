// Transurban concession-by-concession DCF, version 6. A line-by-line port of models/TCL_Concession_DCF.xlsx.
// Inputs use the workbook's own names. Checked against the workbook with node (scripts in models/build).
(function (root, factory) { if (typeof module === 'object' && module.exports) module.exports = factory(); else root.TCLModel = factory(); })(this, function () {
  const TCL_INPUTS = {"Base_FY": 2026, "BS_Date": "2026-06-30", "Val_Date": "2026-11-29", "Price": 15.18, "Consensus_TP": 13.7, "Securities": 3120, "Scenario": 2, "CPI_FY27": 0.041, "CPI_FY28": 0.026, "CPI_Bear": 0.02, "CPI_Base": 0.025, "CPI_Bull": 0.03, "US_CPI": 0.025, "CL_Fixed": 0.0425, "CL_End": 2029, "WCX_Floor": 0.04, "WCX_End": 2040, "CPI4_Floor": 0.04, "NA_Price": 0.03, "TrNear_Yrs": 5, "Tr_SYD": 0.012, "Tr_MEL": 0.015, "Tr_BRI": 0.025, "Tr_NA": 0.035, "TrLT_Bear": 0.005, "TrLT_Base": 0.01, "TrLT_Bull": 0.015, "TrNA_Bear": 0.01, "TrNA_Base": 0.015, "TrNA_Bull": 0.02, "WGT_Ramp2": 0.08, "WGT_Ramp3": 0.04, "WGT_Opex_Factor": 0.8, "Opex_Real": 0.005, "Opex_Var": 0.3, "TollRev_FY26": 3982, "OpEBITDA_FY26": 3063, "Corp_FY26": 112, "Maint_FY26": 141, "HB_Yrs": 5, "HB_Uplift": 0.5, "TaxPaid_FY26": 60, "Group_Tax_FY": 2032, "Group_Tax_Phase": 3, "Ext_Yrs": 0, "ExtOpt_Yrs": 10, "ExtOpt_Prob_Bear": 0.25, "ExtOpt_Prob_Base": 0.5, "ExtOpt_Prob_Bull": 0.75, "ExtOpt_Cost": 0.5, "Rf": 0.048, "Fisher_Link": 1, "ERP": 0.06, "Beta_Method": 1, "Beta_D": 0.1, "Blume_W": 0.67, "Gearing": 0.374, "Beta_TCL": 0.71, "Beta_ALX": 0.6, "ALX_MktCap": 5740, "EURAUD": 1.6445, "AUDUSD": 0.6651, "ALX_APRR_Debt": 8492, "ALX_APRR_Cash": 1472.5, "ALX_APRR_Own": 0.308, "ALX_ADELAC_Debt": 602.8, "ALX_ADELAC_Cash": 15.7, "ALX_ADELAC_Own": 0.309, "ALX_Warnow_Debt": 115, "ALX_Warnow_Cash": 8.4, "ALX_Warnow_Own": 1, "ALX_Skyway_Debt": 1575.7, "ALX_Skyway_Cash": 15.2, "ALX_Skyway_Own": 0.667, "ALX_Dulles_Debt": 1076.6, "ALX_Dulles_Cash": 165.5, "ALX_Dulles_Own": 1, "ALX_CorpCash": 137.5, "Beta_GET": 0.59, "GET_MktCap": 11176, "GET_Debt": 5086, "GET_Cash": 1371, "Spread": 0.014, "WACD": 0.048, "Tax_Shield": 0, "Debt": 27131, "WAM": 6.6, "Hedged": 0.878, "Debt_Basis": 1, "Cash": 400, "DPS_Final": 0.35, "DPS_FY27": 0.72, "Grid_Start": 0.02, "Grid_Step": 0.0025, "FF_Ext": 20, "Net_Fin_FY26": 897, "FreeCash_FY26": 2111, "Rf_2021": 0.013, "WCX_Deal_Date": "2021-09-21", "TW_Start": 0.05, "TW_Step": 0.005, "FF_Band": 0.01, "WCX_Deal_EV": 33000};
  // name, market, ownership, FY26 toll, FY26 EBITDA, end date, escalation, ownership change date, ownership after, include, FY27 annualisation, FY27 opex factor, ramp, FY26 tax, extension-eligible
  const TCL_ASSETS = [["Hills M2", "SYD", 1, 393, 320, "2048-06-30", "CPI4", null, null, 1, 1, 1, 0, 0, 1], ["M5 West", "SYD", 1, 369, 305, "2060-12-31", "CPI", "2026-12-11", 0.5, 1, 1, 1, 0, 0, 1], ["Lane Cove Tunnel", "SYD", 1, 101, 60, "2048-06-30", "CPI", null, null, 1, 1, 1, 0, 0, 1], ["Cross City Tunnel", "SYD", 1, 82, 55, "2035-06-30", "CPI", null, null, 1, 1, 1, 0, 0, 1], ["Eastern Distributor", "SYD", 0.751, 119, 90, "2048-06-30", "CPI4", null, null, 1, 1, 1, 0, 24, 1], ["Westlink M7", "SYD", 0.5, 246, 195, "2048-06-30", "CPIN", null, null, 1, 1, 1, 0, 32, 1], ["NorthConnex", "SYD", 0.5, 97, 72, "2048-06-30", "CPI", null, null, 1, 1, 1, 0, 0, 1], ["WestConnex", "SYD", 0.5, 508, 405, "2060-12-31", "WCX", null, null, 1, 1, 1, 0, 0, 1], ["CityLink", "MEL", 1, 1017, 868, "2045-01-14", "CL", null, null, 1, 1, 1, 0, 0, 1], ["West Gate Tunnel", "MEL", 1, 59, 33, "2045-01-14", "CPI", null, null, 1, 1.846154, 0.8, 1, 0, 1], ["Gateway Motorway", "BRI", 0.625, 209, 174, "2051-06-30", "CPI", null, null, 1, 1, 1, 0, 0, 1], ["Logan Motorway", "BRI", 0.625, 209, 162, "2051-06-30", "CPI", null, null, 1, 1, 1, 0, 0, 1], ["AirportlinkM7", "BRI", 0.625, 109, 82, "2053-06-30", "CPI", null, null, 1, 1, 1, 0, 0, 1], ["Clem7", "BRI", 0.625, 53, 35, "2051-06-30", "CPI", null, null, 1, 1, 1, 0, 0, 1], ["Legacy Way", "BRI", 0.625, 44, 30, "2065-06-30", "CPI", null, null, 1, 1, 1, 0, 0, 1], ["Go Between Bridge", "BRI", 0.625, 9, 7, "2063-06-30", "CPI", null, null, 1, 1, 1, 0, 0, 1], ["95 Express Lanes", "NA", 0.5, 195, 141, "2087-06-30", "NA", null, null, 1, 1, 1, 0, 2.517857, 0], ["495 Express Lanes", "NA", 0.5, 110, 83, "2087-06-30", "NA", null, null, 1, 1, 1, 0, 1.482143, 0], ["A25 Montreal", "NA", 0.5, 39, 35, "2042-06-30", "NA", null, null, 0, 1, 1, 0, 0, 0]];
  const DAY = 86400000;
  const pd = s => { const [y, m, d] = s.split("-").map(Number); return Date.UTC(y, m - 1, d); };
  // Excel EDATE: same day n months later, clipped to the month end
  const edate = (t, n) => { const x = new Date(t); const y = x.getUTCFullYear(), m = x.getUTCMonth() + n, d = x.getUTCDate();
    const last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate(); return Date.UTC(y, m, Math.min(d, last)); };
  const clip = x => Math.max(0, Math.min(1, x));
  const Y1 = 2120, EXTS = [0, 5, 10, 15, 20, 25, 30];
  const REGIONS_EBITDA = 1517 + 901 + 493 + 264; // Assets sheet: reported regional EBITDA = assets + unallocated items

  function run(over) {
    const p = Object.assign({}, TCL_INPUTS, over || {});
    const s = p.Scenario - 1, A = TCL_ASSETS, n = A.length;
    const cpiLT = [p.CPI_Bear, p.CPI_Base, p.CPI_Bull][s], trLT = [p.TrLT_Bear, p.TrLT_Base, p.TrLT_Bull][s], trNA = [p.TrNA_Bear, p.TrNA_Base, p.TrNA_Bull][s];
    const extProb = p.ExtOpt_Prob != null ? p.ExtOpt_Prob : [p.ExtOpt_Prob_Bear, p.ExtOpt_Prob_Base, p.ExtOpt_Prob_Bull][s];
    const rfU = p.Rf + p.Fisher_Link * (cpiLT - p.CPI_Base);
    const maintPct = p.Maint_FY26 / p.TollRev_FY26, corpPct = p.Corp_FY26 / REGIONS_EBITDA;
    const m7 = A.find(a => a[0] === "Westlink M7"), taxRate = m7[13] / m7[4];
    // Discount rate (capital cash flow method)
    const gObs = p.Debt / (p.Debt + p.Price * p.Securities);
    const eurND = (p.ALX_APRR_Debt - p.ALX_APRR_Cash) * p.ALX_APRR_Own + (p.ALX_ADELAC_Debt - p.ALX_ADELAC_Cash) * p.ALX_ADELAC_Own + (p.ALX_Warnow_Debt - p.ALX_Warnow_Cash) * p.ALX_Warnow_Own;
    const usdND = (p.ALX_Skyway_Debt - p.ALX_Skyway_Cash) * p.ALX_Skyway_Own + (p.ALX_Dulles_Debt - p.ALX_Dulles_Cash) * p.ALX_Dulles_Own;
    const alxND = eurND * p.EURAUD + usdND / p.AUDUSD - p.ALX_CorpCash, getND = p.GET_Debt - p.GET_Cash;
    const bTCL = p.Beta_TCL * (1 - gObs) + p.Beta_D * gObs;
    const bALX = (p.Beta_ALX * p.ALX_MktCap + p.Beta_D * alxND) / (p.ALX_MktCap + alxND);
    const bGET = (p.Beta_GET * p.GET_MktCap + p.Beta_D * getND) / (p.GET_MktCap + getND);
    const bAvg = (bTCL + bALX + bGET) / 3;
    const betaA = [bAvg, bTCL, (p.Blume_W * p.Beta_TCL + 1 - p.Blume_W) * (1 - gObs) + p.Beta_D * gObs][p.Beta_Method - 1];
    const beta = betaA + (betaA - p.Beta_D) * p.Gearing / (1 - p.Gearing);
    const ke = rfU + beta * p.ERP, kd = rfU + p.Beta_D * p.ERP;
    const wacc = p.waccOverride != null ? p.waccOverride : (1 - p.Gearing) * ke + p.Gearing * kd * (1 - p.Tax_Shield);
    const km = rfU + p.Spread;
    const debtMV = p.Debt * (1 - p.Hedged) + p.Debt * p.Hedged * (p.WACD * (1 - Math.pow(1 + km, -p.WAM)) / km + Math.pow(1 + km, -p.WAM));
    const debtUsed = p.Debt_Basis === 1 ? debtMV : p.Debt;
    const eqAdj = -debtUsed + p.Cash - p.Securities * p.DPS_Final;
    const bs = pd(p.BS_Date), vd = pd(p.Val_Date), days = Math.round((vd - bs) / DAY), roll = Math.pow(1 + ke, days / 365);
    // Build: unconstrained rows
    const years = [], tper = [], fyS = [], fyE = [];
    const REV = A.map(() => []), OWN = A.map(() => []), EBU = A.map(() => []), FCU = A.map(() => []);
    const rev = A.map(a => a[3]), opx = A.map(a => a[3] - a[4]);
    for (let y = p.Base_FY + 1; y <= Y1; y++) {
      const k = y - p.Base_FY, S = Date.UTC(y - 1, 6, 1), E = Date.UTC(y, 6, 1);
      years.push(y); tper.push(k - 0.5); fyS.push(S); fyE.push(E);
      const cpi = k === 1 ? p.CPI_FY27 : k === 2 ? p.CPI_FY28 : cpiLT;
      const esc = { CPI: Math.max(cpi, 0), CL: y <= p.CL_End ? p.CL_Fixed : Math.max(cpi, 0), WCX: y <= p.WCX_End ? Math.max(cpi, p.WCX_Floor) : Math.max(cpi, 0),
                    NA: p.NA_Price, CPI4: Math.max(cpi, p.CPI4_Floor), CPIN: cpi };
      const near = k <= p.TrNear_Yrs;
      const trf = { SYD: near ? p.Tr_SYD : trLT, MEL: near ? p.Tr_MEL : trLT, BRI: near ? p.Tr_BRI : trLT, NA: near ? p.Tr_NA : trNA };
      const ramp = k === 2 ? p.WGT_Ramp2 : k === 3 ? p.WGT_Ramp3 : 0;
      const gt = clip((y - p.Group_Tax_FY + 1) / p.Group_Tax_Phase);
      A.forEach((a, i) => {
        const first = k === 1 ? a[10] : 1, opf = k === 1 ? (a[0] === "West Gate Tunnel" ? p.WGT_Opex_Factor : a[11]) : 1;
        const t = trf[a[1]], infl = a[1] === "NA" ? p.US_CPI : Math.max(cpi, 0);
        rev[i] = rev[i] * first * (1 + esc[a[6]]) * (1 + t) * (1 + a[12] * ramp) * a[9];
        opx[i] = opx[i] * first * opf * (1 + infl) * (1 + p.Opex_Real) * (1 + p.Opex_Var * t) * a[9];
        let own = 1;
        if (a[7]) { const I = pd(a[7]);
          own = I >= E ? 1 : I <= S ? a[8] / a[2] : ((I - S) + (E - I) * a[8] / a[2]) / (E - S); }
        const P = a[4] === 0 ? 0 : a[13] / a[4], tax = P + gt * Math.max(0, taxRate - P);
        const ebu = (rev[i] - opx[i]) * own;
        REV[i].push(rev[i]); OWN[i].push(own); EBU[i].push(ebu); FCU[i].push(ebu - maintPct * rev[i] * own - tax * ebu);
      });
    }
    const NY = years.length;
    // Cash flows with every eligible concession extended by e years
    function flows(e) {
      const uf = new Array(NY).fill(0), perAsset = A.map(() => new Array(NY).fill(0));
      A.forEach((a, i) => {
        const end = edate(pd(a[5]), 12 * e * a[14]), hb0 = edate(end + DAY, -12 * p.HB_Yrs);
        for (let j = 0; j < NY; j++) {
          const S = fyS[j], E = fyE[j], act = clip((end + DAY - S) / (E - S));
          if (act === 0) continue;
          const hb = p.HB_Uplift * maintPct * REV[i][j] * OWN[i][j] * act * clip((E - hb0) / (E - S));
          const f = FCU[i][j] * act - hb;
          perAsset[i][j] = f; uf[j] += f - corpPct * EBU[i][j] * act;
        }
      });
      return { uf, perAsset };
    }
    const cache = {};
    const fl = e => cache[e] || (cache[e] = flows(e));
    const live = fl(p.Ext_Yrs);
    const pv = (cf, w) => cf.reduce((acc, c, j) => acc + c * Math.pow(1 + w, -tper[j]), 0);
    const valueAtExt = (w, e) => (pv(fl(e).uf, w) + eqAdj) / p.Securities * roll;
    const valueAt = w => valueAtExt(w, p.Ext_Yrs);
    const dval = w => live.uf.reduce((acc, c, j) => acc - tper[j] * c * Math.pow(1 + w, -tper[j] - 1), 0) / p.Securities * roll;
    const ev = pv(live.uf, wacc), vc = (ev + eqAdj) / p.Securities * roll;
    const eOpt = Math.min(30, p.Ext_Yrs + p.ExtOpt_Yrs);
    const optAt = (w, base) => extProb * (1 - p.ExtOpt_Cost) * Math.max(0, valueAtExt(w, eOpt) - base);
    const opt = optAt(wacc, vc), vm = vc + opt;
    function solve(target, start) { let w = start; for (let it = 0; it < 60; it++) { const dw = (valueAt(w) - target) / dval(w); w -= dw; if (Math.abs(dw) < 1e-14) break; } return w; }
    const impliedWacc = price => solve(price, 0.05);
    const tpSpot = (p.Consensus_TP + p.DPS_FY27) / (1 + ke);
    function extNeeded(price, w) {
      const v = EXTS.map(e => valueAtExt(w, e));
      if (price <= v[0]) return 0; if (price > v[6]) return null;
      let m = 0; while (m < 6 && v[m + 1] <= price) m++;
      return EXTS[m] + (price - v[m]) / (v[m + 1] - v[m]) * 5;
    }
    // WestConnex cross-check
    const wi = A.findIndex(a => a[0] === "WestConnex"), wOwn = A[wi][2], back = (bs - pd(p.WCX_Deal_Date)) / DAY / 365;
    const wcxCF = fl(0).perAsset[wi]; // contracted (E = 0) cash flows, as the 2021 buyers priced the 2060 term
    const wv = (r, b) => wcxCF.reduce((acc, c, j) => acc + c * Math.pow(1 + r, -(tper[j] + b)), 0) / wOwn;
    const wd = r => wcxCF.reduce((acc, c, j) => acc - (tper[j] + back) * c * Math.pow(1 + r, -(tper[j] + back) - 1), 0) / wOwn;
    let dealRate = 0.03; for (let it = 0; it < 60; it++) { const dr = (wv(dealRate, back) - p.WCX_Deal_EV) / wd(dealRate); dealRate -= dr; if (Math.abs(dr) < 1e-15) break; }
    const dealEquiv = rfU + dealRate - p.Rf_2021;
    const vcDeal = valueAt(dealEquiv), vmDeal = vcDeal + optAt(dealEquiv, vcDeal);
    const perAssetPV = A.map((a, i) => ({ name: a[0], market: a[1], pv: pv(live.perAsset[i], wacc) }));
    const up = vm / p.Price - 1;
    return { p, years, tper, ev, vc, opt, vm, up, rating: up > 0.15 ? "BUY" : up < -0.15 ? "SELL" : "HOLD",
      wacc, ke, kd, beta, betaA, rfU, debtMV, debtUsed, roll, eqAdj, tpSpot, uf: live.uf, perAssetPV,
      iw: impliedWacc(p.Price), iwTP: impliedWacc(tpSpot), impliedWacc, valueAt, valueAtExt, extNeeded: price => extNeeded(price, wacc),
      wcxModel: wv(wacc, 0), dealRate, dealEquiv, vcDeal, vmDeal, extNeededDeal: price => extNeeded(price, dealEquiv) };
  }
  return { TCL_INPUTS, TCL_ASSETS, run };
});
