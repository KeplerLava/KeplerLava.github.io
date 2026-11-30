// Shared data and helpers for every page.
// Original calls are fixed at their valuation date. Live signals re-apply the
// same rating rule to the latest close from data/prices.json.

const RULE = { buy: 0.15, sell: -0.15 }; // CHC model's rule: BUY > +15%, SELL < -15% expected total return

const COVERAGE = [
  { key: "CHC", name: "Charter Hall Group", ticker: "ASX: CHC", page: "charter-hall.html", kind: "Group",
    original: { call: "SELL", value: 14.75, price: 18.36, date: "13 Oct 2026", label: "12-month target" },
    live: { value: 13.95, dps: 0.5261, label: "Target after crisis update (10 Nov 2026)" }, cur: "A$" },
  { key: "SHL", name: "Sonic Healthcare", ticker: "ASX: SHL", page: "sonic.html", kind: "Group",
    original: { call: "HOLD", value: 25.92, price: 20.98, date: "1 Jul 2026", label: "DCF average (FCFE A$24.63, FCFF A$27.21)" },
    live: { value: 25.92, dps: 0, label: "DCF average; HOLD was a judgment call over the DCF" }, cur: "A$" },
  { key: "MTS", name: "Metcash", ticker: "ASX: MTS", page: "metcash.html", kind: "Group",
    original: { call: "APPROVE", value: null, price: null, date: "Oct 2026", label: "A$500m facility, with conditions" }, cur: "A$" },
  { key: "NXT", name: "NEXTDC", ticker: "ASX: NXT", page: "independent.html#nextdc", kind: "Self-directed",
    original: { call: "HOLD", value: 9.45, price: 9.56, date: "29 Nov 2026", label: "12-month target (build-out DCF)" },
    live: { value: 9.45, dps: 0, label: "12-month target; rating on target vs price" }, cur: "A$" },
  { key: "TCL", name: "Transurban", ticker: "ASX: TCL", page: "independent.html#transurban", kind: "Self-directed",
    original: { call: "SELL", value: 7.44, price: 15.18, date: "29 Nov 2026", label: "Concession DCF plus extension option" },
    live: { value: 7.44, dps: 0, label: "Model value; rating on value vs price" }, cur: "A$" },
  { key: "HON", name: "Honeywell", ticker: "NASDAQ: HON", page: "independent.html#honeywell", kind: "Self-directed",
    original: { call: "HOLD", value: 242.26, price: 228.48, date: "27 Nov 2026", label: "12-month target (segment SOTP)" },
    live: { value: 242.26, dps: 0, label: "12-month target; rating on target vs price" }, cur: "US$" },
  { key: "AMCR", name: "Amcor", ticker: "NYSE: AMCR", page: "independent.html#amcor", kind: "Self-directed",
    original: { call: "HOLD", value: 48.61, price: 45.56, date: "27 Nov 2026", label: "12-month target (DCF and comps)" },
    live: { value: 48.61, dps: 0, label: "12-month target; rating on target vs price" }, cur: "US$" },
];

const money = (v, cur = "A$", d = 2) => v == null || isNaN(v) ? "–" : cur + Number(v).toFixed(d);
const pct = (v, d = 1) => v == null || isNaN(v) ? "–" : (v > 0 ? "+" : "") + (v * 100).toFixed(d) + "%";

function signal(totalReturn) {
  if (totalReturn == null) return null;
  return totalReturn > RULE.buy ? "BUY" : totalReturn < RULE.sell ? "SELL" : "HOLD";
}

function liveView(c, q) {
  if (!q || !c.live) return { price: q ? q.price : null, date: q ? q.date : null, stale: q ? q.stale : true, tr: null, sig: null };
  const tr = (c.live.value + (c.live.dps || 0)) / q.price - 1;
  return { price: q.price, date: q.date, stale: q.stale, tr, sig: signal(tr) };
}

async function loadPrices() {
  try {
    const r = await fetch("data/prices.json", { cache: "no-store" });
    return await r.json();
  } catch (e) { return { updated: null, quotes: {} }; }
}

function pill(call) { return call ? `<span class="pill ${call.replace(/\s+/g, "-")}">${call}</span>` : "–"; }

function stamp(prices) {
  if (!prices || !prices.updated || prices.updated === "seed") return `<span class="live-dot stale"></span>Waiting for the first daily price update`;
  return `<span class="live-dot"></span>Prices updated ${prices.updated.replace("T", " ")} UTC, after the market close`;
}

// Small SVG helpers
function svgLine(points, opt) {
  const { W = 520, H = 250, pad = 40, xLabel = "", yFmt = v => v, mark } = opt;
  const xs = points.map(p => p[0]), ys = points.map(p => p[1]);
  const x0 = Math.min(...xs), x1 = Math.max(...xs), y0 = opt.yMin ?? Math.min(...ys), y1 = opt.yMax ?? Math.max(...ys);
  const X = v => pad + (v - x0) / (x1 - x0) * (W - pad - 14), Y = v => H - 36 - (v - y0) / (y1 - y0) * (H - 56);
  let s = `<svg viewBox="0 0 ${W} ${H}" role="img">`;
  for (let i = 0; i <= 4; i++) { const v = y0 + (y1 - y0) * i / 4; s += `<line x1="${pad}" x2="${W - 14}" y1="${Y(v)}" y2="${Y(v)}" stroke="var(--rule)"/><text x="${pad - 6}" y="${Y(v) + 4}" text-anchor="end">${yFmt(v)}</text>`; }
  (opt.xTicks || []).forEach(t => { s += `<text x="${X(t)}" y="${H - 15}" text-anchor="middle">${opt.xFmt ? opt.xFmt(t) : t}</text>`; });
  s += `<polyline fill="none" stroke="var(--navy)" stroke-width="2.5" points="${points.map(p => X(p[0]) + "," + Y(p[1])).join(" ")}"/>`;
  (opt.hlines || []).forEach(h => { s += `<line x1="${pad}" x2="${W - 14}" y1="${Y(h.v)}" y2="${Y(h.v)}" stroke="var(--${h.c || "gold"})" stroke-dasharray="5 4" stroke-width="1.5"/><text x="${W - 16}" y="${Y(h.v) - 5}" text-anchor="end" style="fill:var(--${h.c || "gold"})">${h.l}</text>`; });
  (opt.dots || []).forEach(d => { s += `<circle cx="${X(d.x)}" cy="${Y(d.y)}" r="6" fill="var(--${d.c || "gold"})" stroke="var(--sheet)" stroke-width="2"/><text x="${X(d.x) + 9}" y="${Y(d.y) - 8}" class="ink">${d.l}</text>`; });
  if (xLabel) s += `<text x="${(W + pad) / 2}" y="${H - 1}" text-anchor="middle">${xLabel}</text>`;
  return s + "</svg>";
}

function svgBars(rows, opt) {
  const { W = 520, L = 170, max, fmt = v => v, gate } = opt, rowH = 36, H = rows.length * rowH + (gate ? 26 : 8);
  const X = v => L + Math.max(0, v) / max * (W - L - 70);
  let s = `<svg viewBox="0 0 ${W} ${H}" role="img"><line x1="${L}" x2="${L}" y1="0" y2="${rows.length * rowH}" stroke="var(--rule)"/>`;
  rows.forEach((r, i) => { const y = i * rowH; s += `<text class="ink" x="${L - 10}" y="${y + rowH / 2 + 4}" text-anchor="end">${r.l}</text><rect x="${L}" y="${y + 8}" width="${Math.max(2, X(r.v) - L)}" height="${rowH - 16}" rx="2" fill="var(--${r.c || "bar"})"/><text x="${X(r.v) + 6}" y="${y + rowH / 2 + 4}" class="ink">${fmt(r.v)}</text>`; });
  if (gate) { const g = X(gate.v); s += `<line x1="${g}" x2="${g}" y1="0" y2="${rows.length * rowH}" stroke="var(--gold)" stroke-width="2" stroke-dasharray="4 3"/><text x="${g}" y="${H - 6}" text-anchor="middle" style="fill:var(--gold)">${gate.l}</text>`; }
  return s + "</svg>";
}

function nav() {
  return `<nav class="top wrap"><a class="home" href="index.html">KEPLER LAVA</a><span class="links">
  <a href="charter-hall.html">Charter Hall</a><a href="metcash.html">Metcash</a><a href="sonic.html">Sonic</a>
  <a href="fund.html">Fund mandate</a><a href="independent.html">Independent models</a></span></nav>`;
}
function foot() {
  return `<footer class="wrap">Academic and self-directed work, not investment advice. Original calls are shown as at their valuation dates. Live signals re-apply each model's rating rule to the latest close and are generated automatically each trading day. Prices: Yahoo Finance, delayed end-of-day.</footer>`;
}
document.addEventListener("DOMContentLoaded", () => {
  const n = document.getElementById("nav"); if (n) n.outerHTML = nav();
  const f = document.getElementById("foot"); if (f) f.outerHTML = foot();
});
