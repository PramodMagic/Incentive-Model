/* WH Incentive Calculator – plain JS, no libraries. Excel model ka same logic. */
const LS = 'wh-incentive-v1';

const defaults = () => ({
  month: 'Oct 2026',
  // Inputs (Excel: WH Payout sheet)
  salary: '457458.9',          // Total WH Salary
  orders: '74669',             // Actual outward orders processed
  orderRate: '0.25',           // Re. per order
  procDays: '2.5',             // Actual proc time (days)
  slabMode: '8',               // 'auto' ya manual % (Excel me 8 tha)
  df: '11096',                 // DF (Pramod ko extra)
  mgrName: 'Pramod',
  mgrPct: '40',                // Pramod ka share % (Total incentive me se)
  // Slab model (Excel: Model sheet)
  slabs: [
    { level: 80, pct: 8, target: 3 },
    { level: 90, pct: 9, target: 2.85 },
    { level: 100, pct: 10, target: 2.5 },
    { level: 110, pct: 11, target: 2.4 },
    { level: 120, pct: 12, target: 1.9 },
  ],
  simOrders: '56000',
  // Month Performance
  cats: [
    { name: 'Pick', w: 22.5 }, { name: 'Pack', w: 30 }, { name: 'Bulk', w: 12.5 },
    { name: 'Handover', w: 10 }, { name: 'Tracker', w: 5 }, { name: 'India Pack', w: 20 },
  ],
  people: ['Suresh Barui', 'Sandeep Singh', 'Israil', 'Ankit', 'Pankaj', 'Tajmul', 'Aashis', 'Alam',
    'Chandan', 'Vidyut', 'Shivam', 'Deep Sarkar', 'Charanjeet', 'Akash', 'Jagveer']
    .map(n => ({ name: n, c: ['', '', '', '', '', ''] })),
  // Safe-T
  st: {
    types: [{ name: 'Customer Return', rate: '0.4' }, { name: 'RTO', rate: '0.4' }, { name: 'DF Return', rate: '0.4' }],
    claim: '483594', claimPct: '1.75',
    members: [
      { name: 'Ranjan', n: ['6033', '1786', ''], c: 0, remark: 'Excel ka 6033+1786 yahan daala hai, type sahi kar lein' },
      { name: 'Raghav', n: ['', '', ''], c: 25, remark: '' },
      { name: 'Ravinder', n: ['', '', ''], c: 75, remark: '' },
    ],
  },
});

let S = load();
function load() {
  try { const j = JSON.parse(localStorage.getItem(LS)); if (j && j.cats) { if (!j.st || !j.st.types) j.st = defaults().st; return j; } } catch (e) {}
  return defaults();
}
function save() { try { localStorage.setItem(LS, JSON.stringify(S)); } catch (e) {} }

/* ---------- helpers ---------- */
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
// "6033+1786" jaisa likhne par bhi chalega
function num(v) {
  if (typeof v === 'number') return v;
  const s = String(v ?? '').replace(/[,\s₹]/g, '');
  if (!s) return 0;
  let t = 0;
  for (const p of s.split('+')) { const x = parseFloat(p); if (Number.isFinite(x)) t += x; }
  return t;
}
const money = n => '₹ ' + (Number.isFinite(n) ? n : 0).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const intf = n => (Number.isFinite(n) ? n : 0).toLocaleString('en-IN', { maximumFractionDigits: 2 });
const r2 = n => Math.round((n + Number.EPSILON) * 100) / 100;

/* ---------- calculation ---------- */
function calc() {
  const salary = num(S.salary), orders = num(S.orders), days = num(S.procDays);
  const orderInc = orders * num(S.orderRate);
  let pct;
  if (S.slabMode === 'auto') {
    const ok = S.slabs.filter(s => s.target >= days);
    pct = ok.length ? Math.max(...ok.map(s => s.pct)) : 0;
  } else pct = num(S.slabMode);
  const procInc = salary * pct / 100;
  const base = orderInc + procInc;                 // Excel D8
  const mgr = base * num(S.mgrPct) / 100;          // Pramod 40%
  const team = base - mgr;                         // Team Amount
  const df = num(S.df);

  // Month performance
  const catTotals = S.cats.map((_, j) => S.people.reduce((a, p) => a + num(p.c[j]), 0));
  const catPools = S.cats.map(c => team * num(c.w) / 100);
  const wSum = S.cats.reduce((a, c) => a + num(c.w), 0);
  const pay = S.people.map(p => S.cats.reduce((a, _, j) => a + (catTotals[j] > 0 ? num(p.c[j]) / catTotals[j] * catPools[j] : 0), 0));
  const unalloc = catPools.reduce((a, v, j) => a + (catTotals[j] > 0 ? 0 : v), 0);

  // Safe-T
  const types = S.st.types, ms = S.st.members;
  const typeTotals = types.map((_, k) => ms.reduce((a, m) => a + num(m.n[k]), 0));
  const mRet = ms.map(m => types.reduce((a, t, k) => a + num(m.n[k]) * num(t.rate), 0));
  const returns = typeTotals.reduce((a, b) => a + b, 0);
  const retInc = mRet.reduce((a, b) => a + b, 0);
  const mCnt = ms.map(m => types.reduce((a, _, k) => a + num(m.n[k]), 0));
  const claim = num(S.st.claim);
  const claimInc = claim * num(S.st.claimPct) / 100;
  const stTotal = retInc + claimInc;
  const stPay = ms.map((m, i) => mRet[i] + claimInc * num(m.c) / 100);
  const cSum = ms.reduce((a, m) => a + num(m.c), 0);

  const total = base + df + stTotal;               // Excel "Total WH Incentive"
  const final = [{ name: S.mgrName || 'Manager', amt: mgr + df, note: 'DF included' }];
  S.people.forEach((p, i) => final.push({ name: p.name, amt: pay[i] }));
  S.st.members.forEach((m, i) => final.push({ name: m.name + ' (Safe-T)', amt: stPay[i] }));
  const finalTotal = final.reduce((a, x) => a + x.amt, 0);
  const diff = r2(total - finalTotal);

  return { salary, orders, days, orderInc, pct, procInc, base, mgr, team, df, catTotals, catPools, wSum, pay, unalloc,
    returns, claim, retInc, claimInc, stTotal, stPay, typeTotals, mRet, mCnt, cSum, total, final, finalTotal, diff };
}

/* ---------- render (structure) ---------- */
function fld(label, key, extra = '') {
  return `<label class="f">${label}<input data-k="${key}" inputmode="decimal" value="${esc(S[key])}" ${extra}></label>`;
}
function renderInputs() {
  const slabOpts = S.slabs.map(s => `<option value="${s.pct}" ${S.slabMode == String(s.pct) ? 'selected' : ''}>${s.pct}% (level ${s.level}%, target ${s.target} din)</option>`).join('');
  $('#tab-inputs').innerHTML = `
  <div class="panel"><h2>Warehouse ka basic data</h2>
    <p class="hint">Jo bhi badalna ho yahan badlein, baaki sab apne aap calculate hoga.</p>
    <div class="grid">
      ${fld('Total WH Salary (₹)', 'salary')}
      ${fld('Outward orders processed', 'orders')}
      ${fld('Rate per order (₹)', 'orderRate')}
      ${fld('Actual Proc Time - India (din)', 'procDays')}
      <label class="f">Proc Time Slab
        <select data-k="slabMode"><option value="auto" ${S.slabMode === 'auto' ? 'selected' : ''}>Auto (din ke hisaab se)</option>${slabOpts}</select>
      </label>
      ${fld('DF (manager ko extra, ₹)', 'df')}
      ${fld('Manager ka naam', 'mgrName')}
      ${fld('Manager ka share % (total incentive me se)', 'mgrPct')}
    </div>
    <div class="w warn" data-o="slabHint"></div>
  </div>
  <div class="panel"><h2>Calculation</h2>
    <div class="row"><span>Order incentive (orders × rate)</span><b data-o="orderInc"></b></div>
    <div class="row"><span>Proc Time slab %</span><b data-o="pct"></b></div>
    <div class="row"><span>Proc Time incentive (salary × slab %)</span><b data-o="procInc"></b></div>
    <div class="row"><span>Total Incentive (order + proc time)</span><b data-o="base"></b></div>
    <div class="row"><span><span data-o="mgrLabel"></span> ka share</span><b data-o="mgr"></b></div>
    <div class="row"><span>Team Amount (jo Month Performance se baantna hai)</span><b data-o="team"></b></div>
    <div class="row"><span>DF</span><b data-o="df"></b></div>
    <div class="row"><span>Safe-T incentive (tab 3 se)</span><b data-o="stTotal"></b></div>
    <div class="row"><span><b>Total WH Incentive</b></span><b data-o="total"></b></div>
  </div>`;
}

function renderPerf() {
  const head = S.cats.map((c, j) => `<th class="n"><input data-cat="${j}" data-f="name" value="${esc(c.name)}" style="width:96px"> <button class="ghost small danger noprint" data-delcat="${j}" title="Column hatao">×</button></th>`).join('');
  const wrow = S.cats.map((c, j) => `<td><input class="num" data-cat="${j}" data-f="w" inputmode="decimal" value="${c.w}"></td>`).join('');
  const rows = S.people.map((p, i) => `<tr>
      <td><input data-p="${i}" data-f="name" value="${esc(p.name)}" style="min-width:130px"></td>
      ${S.cats.map((_, j) => `<td><input class="num" data-p="${i}" data-j="${j}" inputmode="decimal" value="${esc(p.c[j] ?? '')}"></td>`).join('')}
      <td class="n"><b data-o="pay:${i}"></b></td>
      <td><button class="ghost small danger noprint" data-delp="${i}">Hatao</button></td></tr>`).join('');
  $('#tab-perf').innerHTML = `
  <div class="panel"><h2>Month Performance</h2>
    <p class="hint">Har banda ka count (pick, pack, etc.) daalein. Team Amount ko weightage ke hisaab se categories me baanta jaata hai, phir har banda ka hissa uske count / total count se nikalta hai.
    Team Amount abhi: <b data-o="team"></b></p>
    <div class="toolbar"><button id="addPerson">+ Banda jodo</button><button id="addCat" class="ghost">+ Category jodo</button><button id="demoFill" class="ghost">Demo counts bharo</button></div>
    <div class="toolbar upl"><label class="btn">⬆ Excel / CSV upload<input type="file" id="upPerf" accept=".xlsx,.csv,.txt" hidden></label><button id="tplPerf" class="ghost">Template download</button>
      <label class="chk"><input type="checkbox" id="repPerf" checked> Purani list hata kar sirf file wali rakho</label></div>
    <p class="hint">Excel ki pehli line me titles likho: <b>Name</b>, phir <b>${S.cats.map(c => esc(c.name)).join(', ')}</b>. Neeche har banda ki ek line.</p>
    <div class="tw"><table>
      <thead><tr><th>Name</th>${head}<th class="n">Payout</th><th></th></tr>
      <tr><th>Weightage %</th>${wrow}<th class="n"><span data-o="wSum"></span></th><th></th></tr></thead>
      <tbody>${rows}</tbody>
      <tfoot><tr><td>Total count</td>${S.cats.map((_, j) => `<td class="n" data-o="ct:${j}"></td>`).join('')}<td class="n" data-o="payTot"></td><td></td></tr>
      <tr><td>Category pool (₹)</td>${S.cats.map((_, j) => `<td class="n" data-o="cp:${j}"></td>`).join('')}<td></td><td></td></tr></tfoot>
    </table></div>
    <div data-o="perfWarn"></div>
  </div>`;
}

function renderSafeT() {
  const T = S.st.types;
  const thT = T.map((t, k) => `<th class="n"><input data-t="${k}" data-f="name" value="${esc(t.name)}" style="width:120px"> <button class="ghost small danger noprint" data-delt="${k}" title="Type hatao">×</button><br><small>Rate ₹</small> <input class="num" data-t="${k}" data-f="rate" inputmode="decimal" value="${esc(t.rate)}" style="width:60px"></th>`).join('');
  const rows = S.st.members.map((m, i) => `<tr>
    <td><input data-m="${i}" data-f="name" value="${esc(m.name)}" style="min-width:120px"></td>
    ${T.map((_, k) => `<td><input class="num" data-m="${i}" data-k2="${k}" inputmode="decimal" value="${esc(m.n[k] ?? '')}"></td>`).join('')}
    <td class="n" data-o="mcnt:${i}"></td><td class="n" data-o="mpct:${i}"></td><td class="n"><b data-o="mr:${i}"></b></td>
    <td><input class="num" data-m="${i}" data-f="c" inputmode="decimal" value="${m.c}" style="width:70px"></td>
    <td class="n"><b data-o="mc:${i}"></b></td>
    <td class="n"><b data-o="mt:${i}"></b></td>
    <td><input data-m="${i}" data-f="remark" value="${esc(m.remark || '')}" placeholder="Remark" style="min-width:170px"></td>
    <td><button class="ghost small danger noprint" data-delm="${i}">Hatao</button></td></tr>`).join('');
  $('#tab-safet').innerHTML = `
  <div class="panel"><h2>Safe-T Team – Entry</h2>
    <p class="hint">Har banda ke saamne, return ke type ke hisaab se uski count daalo (6033+1786 jaisa likhna bhi chalega) aur remark likho. Total returns apne aap jud jaayenge aur har banda ka % total se app nikaal dega. Rate har type ka alag badal sakte ho.</p>
    <div class="toolbar"><button id="addMember">+ Banda jodo</button><button id="addType" class="ghost">+ Return type jodo</button></div>
    <div class="toolbar upl"><label class="btn">⬆ Excel / CSV upload<input type="file" id="upSt" accept=".xlsx,.csv,.txt" hidden></label><button id="tplSt" class="ghost">Template download</button>
      <label class="chk"><input type="checkbox" id="repSt" checked> Purani list hata kar sirf file wali rakho</label></div>
    <p class="hint">Excel ki pehli line me titles likho: <b>Name, ${T.map(t => esc(t.name)).join(', ')}, Claim %, Remark</b>. Neeche har banda ki ek line.</p>
    <div class="tw"><table>
      <thead><tr><th>Name</th>${thT}<th class="n">Total returns</th><th class="n">Returns %</th><th class="n">Returns ₹</th><th class="n">Claim %</th><th class="n">Claim ₹</th><th class="n">Total ₹</th><th>Remark</th><th></th></tr></thead>
      <tbody>${rows}</tbody>
      <tfoot><tr><td>Total</td>${T.map((_, k) => `<td class="n" data-o="tt:${k}"></td>`).join('')}<td class="n" data-o="retCnt"></td><td class="n" data-o="rPctSum"></td><td class="n" data-o="retInc"></td><td class="n" data-o="cSum"></td><td class="n" data-o="cAmt"></td><td class="n" data-o="mtTot"></td><td></td><td></td></tr></tfoot>
    </table></div>
    <div data-o="stWarn"></div>
  </div>
  <div class="panel"><h2>Claim</h2>
    <p class="hint">Claim ka incentive upar "Claim %" column ke hisaab se baantta hai (total 100% hona chahiye).
      <button id="eqSplit" class="ghost small">Claim % barabar baant do</button></p>
    <div class="grid">
      <label class="f">Claim received (₹)<input data-st="claim" inputmode="decimal" value="${esc(S.st.claim)}"></label>
      <label class="f">Claim incentive %<input data-st="claimPct" inputmode="decimal" value="${esc(S.st.claimPct)}"></label>
    </div>
    <div class="row"><span>Returns incentive</span><b data-o="retInc"></b></div>
    <div class="row"><span>Claim incentive</span><b data-o="claimInc"></b></div>
    <div class="row"><span><b>Safe-T total pool</b></span><b data-o="stTotal"></b></div>
  </div>`;
}

function renderFinal() {
  $('#tab-final').innerHTML = `
  <div class="panel"><h2>Final Incentive – <span data-o="monthLabel"></span></h2>
    <div class="toolbar"><button id="xlsx">Excel download (.xlsx)</button><button id="csv" class="ghost">CSV download</button><button id="print" class="ghost">Print / PDF</button></div>
    <div class="tw"><table><thead><tr><th>#</th><th>Name</th><th class="n">Incentive</th></tr></thead>
    <tbody data-o="finalRows"></tbody>
    <tfoot><tr><td></td><td>Total</td><td class="n" data-o="finalTotal"></td></tr></tfoot></table></div>
    <div data-o="finalWarn"></div>
  </div>`;
}

function renderSlab() {
  const rows = S.slabs.map((s, i) => `<tr>
    <td><input class="num" data-s="${i}" data-f="level" value="${s.level}"></td>
    <td><input class="num" data-s="${i}" data-f="pct" value="${s.pct}"></td>
    <td><input class="num" data-s="${i}" data-f="target" value="${s.target}"></td>
    <td class="n" data-o="sl:${i}:o"></td><td class="n" data-o="sl:${i}:p"></td>
    <td class="n"><b data-o="sl:${i}:t"></b></td><td class="n" data-o="sl:${i}:x"></td>
    <td><button class="ghost small danger noprint" data-dels="${i}">×</button></td></tr>`).join('');
  $('#tab-slab').innerHTML = `
  <div class="panel"><h2>Slab Model (Excel ki "Model" sheet)</h2>
    <p class="hint">Yahan dekh sakte hain ki alag-alag achievement level par warehouse ka total pool kitna banega. Yahan ke slab "Inputs" tab ke dropdown me bhi aate hain.</p>
    <label class="f" style="max-width:260px">Example total orders (fwd + return)<input data-k="simOrders" inputmode="decimal" value="${esc(S.simOrders)}"></label>
    <div class="toolbar"><button id="addSlab" class="ghost">+ Slab jodo</button></div>
    <div class="tw"><table>
      <thead><tr><th>Level %</th><th>Proc Time %</th><th>Target (din)</th><th class="n">Order incentive</th><th class="n">Proc incentive</th><th class="n">Total pool</th><th class="n">% of salary</th><th></th></tr></thead>
      <tbody>${rows}</tbody></table></div>
  </div>`;
}

function renderAll() { renderInputs(); renderPerf(); renderSafeT(); renderFinal(); renderSlab(); paint(); }

/* ---------- paint (sirf numbers update, inputs ko haath nahi lagate) ---------- */
function paint() {
  const R = calc(), o = {};
  Object.assign(o, {
    total: money(R.total), finalTotal: money(R.finalTotal), orderInc: money(R.orderInc), pct: R.pct + '%',
    procInc: money(R.procInc), base: money(R.base), mgr: money(R.mgr), team: money(R.team), df: money(R.df),
    stTotal: money(R.stTotal), retInc: money(R.retInc), claimInc: money(R.claimInc), mgrLabel: S.mgrName || 'Manager',
    monthLabel: S.month || '', wSum: R.wSum + '%',
    payTot: money(R.pay.reduce((a, b) => a + b, 0)),
  });
  R.catTotals.forEach((v, j) => { o['ct:' + j] = intf(v); o['cp:' + j] = money(R.catPools[j]); });
  R.pay.forEach((v, i) => o['pay:' + i] = money(v));
  const cAmt = R.claimInc * R.cSum / 100;
  S.st.members.forEach((m, i) => {
    o['mcnt:' + i] = intf(R.mCnt[i]);
    o['mpct:' + i] = (R.retInc > 0 ? R.mRet[i] / R.retInc * 100 : 0).toFixed(2) + '%';
    o['mr:' + i] = money(R.mRet[i]); o['mc:' + i] = money(R.claimInc * num(m.c) / 100); o['mt:' + i] = money(R.stPay[i]);
  });
  R.typeTotals.forEach((v, k) => o['tt:' + k] = intf(v));
  Object.assign(o, { retCnt: intf(R.returns), rPctSum: (R.retInc > 0 ? 100 : 0) + '%', cSum: R.cSum + '%', cAmt: money(cAmt), mtTot: money(R.stPay.reduce((a, b) => a + b, 0)) });
  S.slabs.forEach((s, i) => {
    const oi = num(S.simOrders) * num(S.orderRate), pi = R.salary * s.pct / 100;
    o[`sl:${i}:o`] = money(oi); o[`sl:${i}:p`] = money(pi); o[`sl:${i}:t`] = money(oi + pi);
    o[`sl:${i}:x`] = R.salary ? ((oi + pi) / R.salary * 100).toFixed(2) + '%' : '-';
  });
  // Set text
  $$('[data-o]').forEach(el => {
    const k = el.dataset.o;
    if (k in o) el.textContent = o[k];
  });
  // Check badge
  const okTot = Math.abs(R.diff) < 0.01;
  const badge = $('[data-o="checkBadge"]');
  badge.innerHTML = okTot ? '<span class="badge ok">✓ Match</span>' : `<span class="badge bad">Farak ${money(R.diff)}</span>`;
  // slab hint
  const auto = (() => { const ok = S.slabs.filter(s => s.target >= R.days); return ok.length ? Math.max(...ok.map(s => s.pct)) : 0; })();
  const h = $('[data-o="slabHint"]');
  if (h) h.textContent = `Actual ${R.days} din ke hisaab se slab ${auto}% banta hai. Aapne abhi ${S.slabMode === 'auto' ? 'Auto' : S.slabMode + '%'} chuna hai.`;
  // Perf warnings
  const pw = $('[data-o="perfWarn"]');
  if (pw) {
    const w = [];
    if (Math.abs(R.wSum - 100) > 0.001) w.push(`<div class="w bad">Weightage ka total ${R.wSum}% hai, 100% hona chahiye.</div>`);
    if (R.unalloc > 0.005) w.push(`<div class="w warn">Kuch categories me kisi ka count nahi hai, isliye ${money(R.unalloc)} baant nahi paaya.</div>`);
    pw.innerHTML = w.join('');
  }
  const sw = $('[data-o="stWarn"]');
  if (sw) {
    const w = [];
    if (R.returns === 0) w.push(`<div class="w warn">Abhi koi return entry nahi hai.</div>`);
    if (Math.abs(R.cSum - 100) > 0.001) w.push(`<div class="w bad">Claim % ka total ${R.cSum}% hai, 100% hona chahiye.</div>`);
    sw.innerHTML = w.join('');
  }
  // Final table
  const fr = $('[data-o="finalRows"]');
  if (fr) fr.innerHTML = R.final.map((x, i) => `<tr><td>${i + 1}</td><td>${esc(x.name)}${x.note ? ` <small class="hint">(${x.note})</small>` : ''}</td><td class="n">${money(x.amt)}</td></tr>`).join('');
  const fw = $('[data-o="finalWarn"]');
  if (fw) fw.innerHTML = okTot ? `<div class="w ok">Total WH Incentive aur final list ka total match ho raha hai.</div>`
    : `<div class="w bad">Total WH Incentive ${money(R.total)} hai, par final list ka total ${money(R.finalTotal)} hai. Month Performance counts ya % split check karein.</div>`;
  window.__R = R;
}

/* ---------- events ---------- */
document.addEventListener('input', e => {
  const t = e.target, d = t.dataset;
  if (d.k !== undefined) S[d.k] = t.value;
  else if (d.st !== undefined) S.st[d.st] = t.value;
  else if (d.p !== undefined) { const p = S.people[+d.p]; if (d.j !== undefined) p.c[+d.j] = t.value; else p.name = t.value; }
  else if (d.cat !== undefined) S.cats[+d.cat][d.f] = d.f === 'w' ? t.value : t.value;
  else if (d.m !== undefined) { const m = S.st.members[+d.m]; if (d.k2 !== undefined) m.n[+d.k2] = t.value; else m[d.f] = t.value; }
  else if (d.t !== undefined) S.st.types[+d.t][d.f] = t.value;
  else if (d.s !== undefined) S.slabs[+d.s][d.f] = num(t.value);
  else if (t.id === 'month') S.month = t.value;
  else return;
  save(); paint();
});
document.addEventListener('change', e => { if (e.target.dataset.k === 'slabMode') { S.slabMode = e.target.value; save(); paint(); } });

document.addEventListener('click', e => {
  const t = e.target, d = t.dataset, id = t.id;
  const redo = () => { save(); renderAll(); };
  if (d.tab) { $$('#tabs button').forEach(b => b.classList.toggle('on', b === t)); $$('main section').forEach(s => s.hidden = s.id !== 'tab-' + d.tab); return; }
  if (id === 'addPerson') { S.people.push({ name: 'Naya banda', c: S.cats.map(() => '') }); redo(); }
  else if (d.delp !== undefined) { if (confirm(S.people[+d.delp].name + ' ko hatana hai?')) { S.people.splice(+d.delp, 1); redo(); } }
  else if (id === 'addCat') { S.cats.push({ name: 'Nayi category', w: 0 }); S.people.forEach(p => p.c.push('')); redo(); }
  else if (d.delcat !== undefined) { if (S.cats.length > 1 && confirm(S.cats[+d.delcat].name + ' column hatana hai?')) { S.cats.splice(+d.delcat, 1); S.people.forEach(p => p.c.splice(+d.delcat, 1)); redo(); } }
  else if (id === 'demoFill') {
    const tot = [19879, 40505, 12221, 48475, 928, 15403];
    S.cats.forEach((_, j) => {
      const base = tot[j % tot.length], n = S.people.length;
      const wts = S.people.map(() => 0.5 + Math.random());
      const ws = wts.reduce((a, b) => a + b, 0);
      S.people.forEach((p, i) => p.c[j] = String(Math.round(base * wts[i] / ws)));
    });
    redo();
  }
  else if (id === 'addMember') { S.st.members.push({ name: 'Naya banda', n: S.st.types.map(() => ''), c: 0, remark: '' }); redo(); }
  else if (d.delm !== undefined) { if (confirm(S.st.members[+d.delm].name + ' ko hatana hai?')) { S.st.members.splice(+d.delm, 1); redo(); } }
  else if (id === 'eqSplit') { const n = S.st.members.length; S.st.members.forEach(m => { m.c = r2(100 / n); }); redo(); }
  else if (id === 'addType') { S.st.types.push({ name: 'Naya type', rate: '0.4' }); S.st.members.forEach(m => m.n.push('')); redo(); }
  else if (d.delt !== undefined) { if (S.st.types.length > 1 && confirm(S.st.types[+d.delt].name + ' type hatana hai?')) { S.st.types.splice(+d.delt, 1); S.st.members.forEach(m => m.n.splice(+d.delt, 1)); redo(); } }
  else if (id === 'tplPerf') window.makeTemplate(['Name', ...S.cats.map(c => c.name)], S.people.map(p => [p.name]), 'Month-Performance-template.xlsx');
  else if (id === 'tplSt') window.makeTemplate(['Name', ...S.st.types.map(t => t.name), 'Claim %', 'Remark'], S.st.members.map(m => [m.name]), 'Safe-T-template.xlsx');
  else if (id === 'addSlab') { S.slabs.push({ level: 130, pct: 13, target: 1.5 }); redo(); }
  else if (d.dels !== undefined) { if (S.slabs.length > 1) { S.slabs.splice(+d.dels, 1); redo(); } }
  else if (id === 'xlsx') window.exportXlsx(S, calc(), num, `WH-Incentive-${(S.month || 'data').replace(/\W+/g, '-')}.xlsx`);
  else if (id === 'csv') downloadCSV();
  else if (id === 'print') window.print();
  else if (id === 'btnBackup') download(`incentive-backup-${(S.month || 'data').replace(/\W+/g, '-')}.json`, JSON.stringify(S, null, 2), 'application/json');
  else if (id === 'btnReset') { if (confirm('Sab kuch default par wapas ho jayega. Pakka?')) { S = defaults(); save(); init(); } }
});
$('#fileRestore').addEventListener('change', e => {
  const f = e.target.files[0]; if (!f) return;
  const rd = new FileReader();
  rd.onload = () => { try { const j = JSON.parse(rd.result); if (!j.cats || !j.people) throw 0; S = j; save(); init(); } catch (err) { alert('Ye sahi backup file nahi lagti.'); } };
  rd.readAsText(f); e.target.value = '';
});

function download(name, text, type) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([text], { type }));
  a.download = name; document.body.appendChild(a); a.click(); a.remove();
}
function downloadCSV() {
  const R = calc();
  const lines = [['Name', 'Incentive'], ...R.final.map(x => [x.name, r2(x.amt)]), ['Total', r2(R.finalTotal)]];
  download(`final-incentive-${(S.month || 'data').replace(/\W+/g, '-')}.csv`, lines.map(r => r.map(c => `"${String(c).replace(/"/g, '""')}"`).join(',')).join('\n'), 'text/csv');
}

/* ---------- Excel upload ---------- */
const norm = x => String(x ?? '').trim().toLowerCase().replace(/\s+/g, ' ');
const isTotal = x => /^(total|grand total)/.test(norm(x));
const cell = v => (v === null || v === undefined) ? '' : (typeof v === 'number' ? String(v) : String(v).trim());
function nameCol(h) { const i = h.findIndex(x => /^(name|naam|banda|employee)/.test(norm(x))); return i < 0 ? 0 : i; }

function importPerf(rows, replace) {
  const h = rows[0].map(norm), nc = nameCol(rows[0]); const added = [], used = [];
  rows[0].forEach((hd, c) => {
    const n = norm(hd);
    if (c === nc || !n || /^(total|payout|weightage|sr|s\.no|#)/.test(n)) return;
    let j = S.cats.findIndex(x => norm(x.name) === n);
    if (j < 0) { S.cats.push({ name: String(hd).trim(), w: 0 }); S.people.forEach(p => p.c.push('')); j = S.cats.length - 1; added.push(String(hd).trim()); }
    used.push([c, j]);
  });
  const list = replace ? [] : S.people; let upd = 0, neu = 0;
  rows.slice(1).forEach(r => {
    const nm = cell(r[nc]); if (!nm || isTotal(nm)) return;
    let p = list.find(x => norm(x.name) === norm(nm));
    if (!p) { p = S.people.find(x => norm(x.name) === norm(nm)); p = p ? { name: p.name, c: S.cats.map(() => '') } : { name: nm, c: S.cats.map(() => '') }; list.push(p); neu++; } else upd++;
    while (p.c.length < S.cats.length) p.c.push('');
    used.forEach(([c, j]) => { p.c[j] = cell(r[c]); });
  });
  S.people = list;
  return `${list.length} bande ki entry ho gayi.` + (added.length ? ` Nayi category judi (weightage 0, check karo): ${added.join(', ')}.` : '') + (S.cats.some(c => 0) ? '' : '');
}

function importSafeT(rows, replace) {
  const nc = nameCol(rows[0]), T = S.st.types; const added = [], tcols = []; let claimC = -1, remC = -1;
  rows[0].forEach((hd, c) => {
    const n = norm(hd);
    if (c === nc || !n) return;
    if (/^claim/.test(n)) { claimC = c; return; }
    if (/^(remark|note|comment)/.test(n)) { remC = c; return; }
    if (/^(total|returns %|returns ₹|returns amount|%|sr|#)/.test(n) || /₹|amount/.test(n)) return;
    let k = T.findIndex(x => norm(x.name) === n);
    if (k < 0) { T.push({ name: String(hd).trim(), rate: '0.4' }); S.st.members.forEach(m => m.n.push('')); k = T.length - 1; added.push(String(hd).trim()); }
    tcols.push([c, k]);
  });
  const old = S.st.members, list = replace ? [] : old;
  rows.slice(1).forEach(r => {
    const nm = cell(r[nc]); if (!nm || isTotal(nm)) return;
    let m = list.find(x => norm(x.name) === norm(nm));
    if (!m) { m = { name: nm, n: T.map(() => ''), c: 0, remark: '' }; if (replace) { const o = old.find(x => norm(x.name) === norm(nm)); if (o) { m.name = o.name; m.c = o.c; m.remark = o.remark; } } list.push(m); }
    while (m.n.length < T.length) m.n.push('');
    tcols.forEach(([c, k]) => { m.n[k] = cell(r[c]); });
    if (claimC >= 0) m.c = cell(r[claimC]).replace('%', '') || 0;
    if (remC >= 0) m.remark = cell(r[remC]);
  });
  S.st.members = list;
  return `${list.length} bande ki entry ho gayi.` + (added.length ? ` Naya return type judaa (rate ₹0.4, check karo): ${added.join(', ')}.` : '') + (claimC < 0 ? ' (Claim % ka title file me nahi tha, isliye claim % waisa hi raha.)' : '');
}

async function doUpload(file, fn, replace) {
  try {
    const rows = await window.readTable(file);
    const msg = fn(rows, replace);
    save(); renderAll(); alert('Ho gaya! ' + msg);
  } catch (err) { alert('Upload nahi ho paya: ' + (err.message || err)); }
}
document.addEventListener('change', e => {
  const id = e.target.id, f = e.target.files && e.target.files[0];
  if (id === 'upPerf' && f) { doUpload(f, importPerf, $('#repPerf').checked); e.target.value = ''; }
  if (id === 'upSt' && f) { doUpload(f, importSafeT, $('#repSt').checked); e.target.value = ''; }
});

function init() { $('#month').value = S.month || ''; renderAll(); }
init();
