// 台股評分與回測引擎：純計算，網頁與測試（scripts/test_tw_engine.js）共用。
// h = {eps, roe, div, peA, peD, amt, px}：eps[i]、roe[i]、peA[i]、amt[i] 是 2013+i 年 4 月中看到的上一年度數字；
// div[j]、peD[j] 是 2012+j 年底看到的；px 是 2016/4 起的月底含息指數。
(function (root) {
const lin = (x, zero, full) => Math.max(0, Math.min(1, (x - zero) / (full - zero)));
const mean = a => a.reduce((s, x) => s + x, 0) / a.length;
const quant = (a, q) => { const s = [...a].sort((x, y) => x - y), p = (s.length - 1) * q, i = Math.floor(p); return s[i] + ((s[i + 1] ?? s[i]) - s[i]) * (p - i) };
// 從最新一年往回數，連續成長幾年；股利由殖利率推算會有進位誤差，要多 0.5% 以上才算增加
function streak(a, tol = 1) { let n = 0; for (let k = a.length - 1; k > 0 && a[k - 1] > 0 && a[k] > a[k - 1] * tol; k--) n++; return n }
const upShare = (a, tol = 1) => { let n = 0; for (let k = 1; k < a.length; k++) if (a[k] > a[k - 1] * tol) n++; return n / (a.length - 1) };
const cagr = a => a[0] > 0 && a.at(-1) > 0 ? ((a.at(-1) / a[0]) ** (1 / (a.length - 1)) - 1) * 100 : null;

// 只用第 i 次 4 月快照與第 j 次年底快照以前的資料。now 是目前的 {pe, yield, close}；回測時不給，就用 4 月當時的
function rate(h, i, j, now) {
  const eps = h.eps.slice(0, i + 1), roe = h.roe.slice(0, i + 1), div = h.div.slice(0, j + 1);
  const e = eps.slice(-6), d = div.slice(-6), out = { co: null, pr: null, total: null };
  const full = a => a.length >= 4 && a.every(x => x != null);
  let pe, yld;
  if (now) ({ pe, yield: yld } = now); else { pe = h.peA[i]; yld = pe && eps[i] && div[j] != null ? div[j] / (eps[i] * pe) * 100 : null }
  const from = e.findLastIndex(x => x == null) + 1, df = d.findLastIndex(x => x == null) + 1;   // 新上市公司只看有資料的年度
  const E = e.slice(from), Dv = d.slice(df), R = eps.map((x, k) => x === 0 ? 0 : roe[k]).slice(-5).filter(x => x != null);
  out.epsUp = streak(eps); out.divUp = streak(div, 1.005);
  out.epsG = E.length > 1 ? cagr(E) : null; out.divG = Dv.length > 1 ? cagr(Dv) : null;
  out.roeAvg = R.length >= 4 ? mean(R) : null; out.roeMin = R.length >= 4 ? Math.min(...R.slice(-4)) : null;
  if (full(E) && full(Dv) && R.length >= 4)
    out.co = 25 * lin(out.roeAvg, 5, 20) + 15 * lin(out.roeMin, 0, 15) + 20 * upShare(E) + 15 * lin(out.epsG ?? 0, 0, 15) + 15 * upShare(Dv, 1.005) + 10 * lin(out.divG ?? 0, 0, 10);
  const pes = [...h.peA.slice(0, i + 1).slice(-10), ...h.peD.slice(0, j + 1).slice(-10)].filter(x => x > 0);
  if (pes.length >= 6) {
    const [lo, mid, hi] = [.25, .5, .75].map(q => quant(pes, q));
    out.peMid = mid;
    out.pr = pe ? 35 * lin(pe, 30, 10) + 35 * lin(pe / mid, 1.4, .7) + 30 * lin(yld ?? 0, 0, 6) : 0;
    if (pe && now?.close) { const t = now.close / pe; out.cheap = lo * t; out.fair = mid * t; out.dear = hi * t; out.gap = (mid / pe - 1) * 100 }
  }
  if (out.co != null && out.pr != null) out.total = .6 * out.co + .4 * out.pr;
  out.peUsed = pe;
  return out;
}

const DEF = { years: 3, roe: 12, pe: 20, top: 20, amt: .1, start: 2016 };
const BUY = .001425, SELL = .004425;    // 手續費 0.1425%，賣出加證交稅 0.3%
const lastPx = (px, a, b) => { for (let k = b; k > a; k--) if (px[k] != null) return px[k]; return px[a] };   // 停牌或下市：用最後成交價

function pass(h, i, p) {
  const r = rate(h, i, i);
  return r.total != null && r.epsUp >= p.years && r.divUp >= p.years && r.roeMin >= p.roe && r.peUsed > 0 && r.peUsed <= p.pe && h.amt[i] >= p.amt ? r.total : null;
}

// 每年 4 月中依已公布的年報選股，4 月底收盤買進、等權重，持有到隔年 4 月底再換股
function backtest(H, meta, opt) {
  const p = { ...DEF, ...opt }, end = meta.months.length - 1, years = [], curve = [1];
  let v = 1, held = new Map();
  for (let y = p.start, m = (y - 2016) * 12; m < end; y++, m += 12) {
    const i = y - 2013; if (i >= meta.aprs.length) break;
    const pick = H.filter(h => h.px[m] != null).map(h => [h, pass(h, i, p)]).filter(x => x[1] != null).sort((a, b) => b[1] - a[1]).slice(0, p.top).map(x => x[0]);
    const w = pick.length ? 1 / Math.max(pick.length, 5) : 0, to = Math.min(m + 12, end), now = new Map(pick.map(h => [h, w]));   // 少於 5 檔時，其餘放現金
    let buy = 0, sell = 0;
    for (const h of new Set([...held.keys(), ...now.keys()])) { const c = (now.get(h) || 0) - (held.get(h) || 0); c > 0 ? buy += c : sell -= c }
    const cost = buy * BUY + sell * SELL, base = v * (1 - cost), cash = 1 - w * pick.length;
    for (let k = m + 1; k <= to; k++) curve.push(base * (cash + w * pick.reduce((s, h) => s + lastPx(h.px, m, k) / h.px[m], 0)));
    const g = curve.at(-1) / base;
    held = new Map(pick.map(h => [h, w * lastPx(h.px, m, to) / h.px[m] / g]));
    years.push({ from: meta.months[m], to: meta.months[to], ret: (curve.at(-1) / v - 1) * 100, bench: (meta.bench[to] / meta.bench[m] - 1) * 100,
      picks: pick.map(h => ({ code: h.code, name: h.name, ret: (lastPx(h.px, m, to) / h.px[m] - 1) * 100 })) });
    v = curve.at(-1);
  }
  const m0 = (p.start - 2016) * 12, bench = meta.bench.slice(m0).map(x => x / meta.bench[m0]);
  return { curve, bench, months: meta.months.slice(m0), years, stat: stat(curve), bstat: stat(bench), win: years.filter(x => x.ret > x.bench).length };
}
function stat(c) { let peak = 0, dd = 0; for (const x of c) { peak = Math.max(peak, x); dd = Math.min(dd, x / peak - 1) } return { total: (c.at(-1) - 1) * 100, cagr: (c.at(-1) ** (12 / (c.length - 1)) - 1) * 100, mdd: dd * 100 } }

// 單檔：單筆投入或每月定期定額，股利再投入。px 可傳個股或大盤的月底含息指數
function invest(px, m0, amount, monthly) {
  const end = px.length - 1, first = px.findIndex((x, k) => k >= m0 && x != null); if (first < 0 || first >= end) return null;
  let units = 0, paid = 0, last = null; const value = [], cost = [];
  for (let k = first; k <= end; k++) {
    if (px[k] != null) last = px[k];
    if (k < end && (monthly || k === first) && px[k] != null) { units += amount * (1 - BUY) / last; paid += amount }
    value.push(units * last); cost.push(paid);
  }
  value[value.length - 1] *= 1 - SELL;
  const fin = value.at(-1), n = end - first;
  let lo = -.5, hi = .5;                // 月報酬率（內部報酬率），二分法
  for (let t = 0; t < 60; t++) { const r = (lo + hi) / 2; let s = 0; for (let k = 0; k < n; k++) s += (cost[k] - (cost[k - 1] ?? 0)) * (1 + r) ** (n - k); s < fin ? lo = r : hi = r }
  return { first, value, cost, paid, fin, ret: (fin / paid - 1) * 100, irr: ((1 + lo) ** 12 - 1) * 100 };
}
root.TW = { rate, backtest, invest, stat, streak, DEF };
})(typeof module === 'object' ? module.exports : self);
