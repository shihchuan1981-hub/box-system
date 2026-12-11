// 訂紙計算：接單頁(order-scanner.html)和該訂紙頁(paper-order.html)共用，規則只改這裡
// ═══ 訂紙計算：依紙廠規則＋紙價表，算出每張訂單該訂的紙寬、米數、預估紙價，並提醒未達最低量／加價／多訂更划算 ═══
// 單位：紙寬、紙長都是台分；米數是公尺。1 台分 = 10/3.3 mm ≈ 3.0303 mm
const TAIFEN_M = 10 / 3.3 / 1000;   // 1 台分 = 幾公尺

// 各紙廠規則（資料表）。新增廠商就照樣加一份。單價不寫在這裡，放在試算表「紙價表」分頁。
const PAPER_VENDORS = {
  huafeng: {
    name: '華豐',
    // [紙寬台分, 最少米數, 備註]
    widths: [
      [264,90],[281,60],[297,60],[313,60],[330,60],[347,60],[363,60],[379,60],[396,60],[412,60],
      [429,45],[446,45],[462,45],[479,45],[495,45],[512,45],[528,45],
      [545,30],[561,30],[578,30],[594,30],[611,30,'special'],[627,30],[644,30,'special'],[660,30],
      [677,30,'special'],[693,30],[710,30,'special'],[726,30],[759,30],[792,30],[825,30]
    ],
    specialMinArea: 1000,   // 611、644、677、710：累計 1000㎡ 以上才開放
    mustSplitFrom: 429,     // 運輸關係：紙寬 429 以上要剖開（至少 2 條）
    minSlit: 89,            // 最小可剖紙寬
    minCut: 190, maxCut: 1254,   // 紙長（裁切長度）範圍
    smallArea: 100, smallM: 100, smallFee: 1, // 華豐：訂紙未滿 100 米，每㎡加 1 元（價格含稅）
    trim: 6,                // 修邊：整條紙寬要留 6 台分
    maxLanes: 2,            // 華豐最多剖 2 條；其他廠商不設限就不要寫
    creaseFromQty: 100,     // 紙箱數量 100 個（含）以上，請紙廠直接壓線（我們少一道工序）；訂紙面積滿 100㎡ 時，幾十個也壓
    creaseMin: {}           // 壓線的最少米數：{紙寬台分: 米數}；沒寫的紙寬＝和一般最少米數一樣（華豐目前每個寬度都一樣）
  }
};

// 紙價表（來自試算表「紙價表」分頁：廠商｜材質｜起算米數｜單價(元/㎡)）
let paperPrice = [], paperMap = [];   // paperMap：試算表「材質對照」，產品材質（永發庫存紙編號）→ 紙廠的材質
async function loadPaperPrice() {
  try { const r = await fetch(`${GAS_URL}?action=getPaperPrice`); const d = await r.json(); if (d.success && Array.isArray(d.data)) paperPrice = d.data; } catch (e) {}
  try { const r = await fetch(`${GAS_URL}?action=getPaperMap`); const d = await r.json(); if (d.success && Array.isArray(d.data)) paperMap = d.data; } catch (e) {}
  if (typeof renderStock === 'function') renderStock();
}
// 找這個廠商＋材質的單價級距：[{m:起算米數, p:元/㎡}]，沒填就是空的
function paperTiers(vendorName, mat) {
  const nm = s => String(s || '').trim().toLowerCase().replace(/\s+/g, '');
  const rows = paperPrice.filter(r => nm(r.廠商) === nm(vendorName) && +r.單價 > 0);
  const mp = mat && paperMap.find(r => nm(r.廠商) === nm(vendorName) && nm(r.產品材質) === nm(mat));
  if (mp) mat = mp.紙廠材質;   // 先把永發的材質換成這家紙廠的材質
  let pick = rows.filter(r => mat && nm(r.材質) === nm(mat));
  if (!pick.length) pick = rows.filter(r => ['*', '全部', '通用', ''].includes(nm(r.材質)));
  return pick.map(r => ({m: +r.起算米數 || 0, p: +r.單價})).sort((a, b) => a.m - b.m);
}

// A＝我們要的紙寬（台分），B＝紙長（台分），qty＝箱數，per＝一個箱要幾張（二片接＝2），tiers＝單價級距
function calcPaperOrder({A, B, qty, per = 1, vendor = 'huafeng', tiers = [], crease = false}) {
  const V = PAPER_VENDORS[vendor], tips = [], warn = [];
  const pieces = Math.ceil(qty * per);
  if (!(A > 0 && B > 0 && pieces > 0)) return {ok:false, warn:['尺寸或數量不完整，無法算訂紙']};
  if (B > V.maxCut) return {ok:false, warn:[`紙長 ${B} 超過${V.name}最長 ${V.maxCut} 台分，切不了`]};
  let mult = 1;   // 紙長太短：訂 2 倍（或更多倍）長，收到後自己裁
  if (B < V.minCut) { mult = Math.ceil(V.minCut / B); warn.push(`紙長 ${B} 比${V.name}最短 ${V.minCut} 台分還短，要訂 ${B*mult} 長，收到後一張裁 ${mult} 片`); }
  const cut = B * mult;
  if (cut > V.maxCut) return {ok:false, warn:[`紙長 ${cut} 超過${V.name}最長 ${V.maxCut} 台分`]};
  const lane = Math.max(A, V.minSlit);
  if (A < V.minSlit) warn.push(`紙寬 ${A} 比最小可剖寬度 ${V.minSlit} 還窄，照 ${V.minSlit} 算，收到後自己再裁`);
  const rowM = cut * TAIFEN_M;                      // 一排（一個紙長）占幾公尺
  const priced = tiers.length > 0;
  const priceAt = m => { let p = tiers[0] && tiers[0].p; tiers.forEach(t => { if (m >= t.m - 1e-9) p = t.p; }); return p; };

  // 某個紙寬、某個米數的完整算法
  const make = (W, k, minM, tag, needM, orderM, bump) => {
    const Wm = W * TAIFEN_M, area = Wm * orderM;
    const fee = orderM < V.smallM ? area * V.smallFee : 0;
    const unit = priced ? priceAt(orderM) : null;
    return {W, mm: Math.round(W*10/3.3), k, lane, trim: W - k*lane, minM, needM, orderM, area, fee: Math.round(fee),
      got: Math.floor(orderM / rowM + 1e-9) * k * mult, extra: Math.floor(orderM / rowM + 1e-9) * k * mult - pieces,
      unit, cost: priced ? Math.round(area * unit + fee) : null,
      waste: 1 - pieces * A * B / (W * orderM / TAIFEN_M),
      special: tag === 'special', split: W >= V.mustSplitFrom, bump: !!bump};
  };
  const cands = [], baseOf = {};
  V.widths.forEach(([W, minM0, tag]) => {
    const minM = crease && V.creaseMin && V.creaseMin[W] != null ? V.creaseMin[W] : minM0;   // 壓線有自己的最少米數
    let k = Math.floor((W - V.trim) / lane);        // 能剖幾條
    if (V.maxLanes) k = Math.min(k, V.maxLanes);
    if (k < 1) return;
    if (W >= V.mustSplitFrom && k < 2) return;      // 429 以上一定要剖開
    const needM = Math.ceil(pieces / (k * mult)) * rowM;
    let orderM = Math.max(Math.ceil(needM - 1e-9), minM);
    const Wm = W * TAIFEN_M;
    if (tag === 'special' && Wm * orderM < V.specialMinArea) orderM = Math.ceil(V.specialMinArea / Wm);
    const base = make(W, k, minM, tag, needM, orderM, false);
    baseOf[W] = base; cands.push(base);
    const jumps = tiers.map(t => t.m); if (V.smallM) jumps.push(V.smallM);   // 單價級距、免加價的 100 米
    jumps.forEach(m => { if (m > orderM) cands.push(make(W, k, minM, tag, needM, Math.ceil(m), true)); });   // 多訂到更便宜的級距
  });
  if (!cands.length) return {ok:false, warn:[`${V.name}沒有能裁出紙寬 ${A} 的寬度（429 以上要剖開，最寬 825）。要換廠，或把紙轉向`]};
  // 選法：有單價 → 總價最低；沒單價 → 訂的總面積最小。再比多出片數少 → 寬度小
  cands.sort((a,b) => (priced ? a.cost - b.cost : a.area - b.area) || (a.extra - b.extra) || (a.W - b.W));
  const c = cands[0], base = baseOf[c.W];
  if (c.needM < c.minM - 1e-9)
    tips.push(`未達最低量：這張單只要約 ${c.needM.toFixed(1)} 米，${V.name}${c.W}台分最少 ${c.minM} 米 → 要訂 ${Math.max(c.minM, Math.ceil(c.needM))} 米，多出 ${base.extra} 片`);
  if (c.special) tips.push(`${c.W} 台分要累計 ${V.specialMinArea}㎡ 以上才開放受訂，已拉高到 ${c.orderM} 米，建議改選別的寬度`);
  if (c.bump)
    tips.push(`多訂到 ${c.orderM} 米更划算：只訂 ${base.orderM} 米要 NT$${base.cost}（${base.unit} 元/㎡），訂 ${c.orderM} 米只要 NT$${c.cost}（${c.unit} 元/㎡）。多出的 ${c.extra} 片可留給下次同規格`);
  else if (priced) {   // 沒選多訂：告訴他再多訂一點的價差
    const nx = cands.filter(x => x.W === c.W && x.bump).sort((a, b) => a.orderM - b.orderM)[0];
    if (nx) { const d = nx.cost - c.cost;
      tips.push(`再多訂 ${nx.orderM - c.orderM} 米到 ${nx.orderM} 米，單價 ${nx.unit} 元/㎡，總價 NT$${nx.cost}（比現在${d >= 0 ? '多' : '少'} NT$${Math.abs(d)}），多出 ${nx.extra} 片`); }
  }
  if (c.orderM < V.smallM) {
    const needMore = V.smallM - c.orderM;
    tips.push(`未滿 ${V.smallM} 米（訂 ${c.orderM} 米），每㎡加 ${V.smallFee} 元，約加價 NT$${c.fee}；再多訂 ${needMore} 米就滿 ${V.smallM} 米免加價，或和同寬度的單合併成一筆訂（可以合併）`);
  }
  if (c.split) tips.push(`${c.W} 台分${V.name}要剖開：剖 ${c.k} 條，每條 ${c.lane}，剩 ${c.trim} 台分（含修邊 ${V.trim}）`);
  else if (c.k > 1) tips.push(`剖 ${c.k} 條，每條 ${c.lane}，剩 ${c.trim} 台分（含修邊 ${V.trim}）`);
  const seen = new Set([c.W + '|' + c.orderM]), others = [];
  cands.slice(1).forEach(x => { const key = x.W + '|' + x.orderM; if (!seen.has(key) && others.length < 2) { seen.add(key); others.push(x); } });
  return {ok:true, vendor:V.name, pieces, cut, mult, priced, crease, best:c, others, tips, warn};
}

// 壓線位置：摺邊｜箱高｜摺邊，摺邊＝(用紙寬－箱高)÷2，三段加起來一定等於用紙寬
// （例：用紙 118、箱高 40 → 39｜40｜39。用紙比箱寬＋箱高多出來的部分，平分到兩邊摺邊）
function creaseLine(nd) {
  if (!nd.h || !nd.A || !['外箱', '內箱', '斬式'].includes(nd.kind)) return '<div class="alt">這個箱型的壓線位置請自己確認</div>';
  const f = (nd.A - nd.h) / 2;
  const n = x => String(Math.round(x * 10) / 10);
  if (f <= 0) return `<div class="tip">⚠ 箱高 ${nd.h} 比用紙寬 ${nd.A} 還大，壓線位置請自己確認</div>`;
  const odd = nd.w && Math.abs(f - nd.w / 2) > 3;   // 摺邊和箱寬一半差太多，可能尺寸或用紙填錯
  return `<div>壓線位置（每條紙寬 ${nd.A}）：<b>${n(f)} ｜ ${nd.h} ｜ ${n(f)}</b>（摺邊 ｜ 箱高 ｜ 摺邊）</div>` +
    (odd ? `<div class="tip">⚠ 摺邊 ${n(f)} 和箱寬一半（${n(nd.w / 2)}）差很多，請確認尺寸和用紙再報給紙廠</div>` : '');
}

// 這些客戶的紙一律向紙廠訂，不拿庫存紙配（老闆 2026-12-11：昆鑫的彩盒用紙都用訂紙）
const noStockCust = c => /昆鑫/.test(c || '');

// 庫存比對：同層數、白紙要對白紙、沒被保留、浪費在 waste 以內；最多回 limit 筆
function stockMatchList(nd, stock, waste0, limit) {
  const out = [];
  stock.forEach(s => {
    const W = +s.寬, L = +s.長, cnt = +s.張數 || 0;
    if (!W || !L || !cnt || +s.層數 !== nd.layer || String(s.保留給 || '').trim()) return;
    if (/白/.test(s.備註 || '') !== nd.white) return;
    [[W, L, false], [L, W, true]].forEach(([w, l, rot]) => {
      const pcs = Math.floor(w / nd.A) * Math.floor(l / nd.B); if (!pcs) return;
      const waste = 1 - pcs * nd.A * nd.B / (W * L);
      if (waste <= waste0) out.push({s, pcs, waste, rot, make: pcs * cnt});
    });
  });
  // 波浪方向對的優先，再來浪費少的，再來舊的
  return out.sort((a, b) => (a.rot - b.rot) || (a.waste - b.waste) || String(a.s.入庫日).localeCompare(String(b.s.入庫日)))
    .filter((x, i, arr) => arr.findIndex(y => y.s.庫存ID === x.s.庫存ID) === i).slice(0, limit);
}
