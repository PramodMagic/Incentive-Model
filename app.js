/* WH Incentive Calculator – plain JS, no libraries. Same logic as the Excel model. */
const LS = 'wh-incentive-v1';

const defaults = () => ({
  month: '',
  // Inputs (Excel: WH Payout sheet)
  salary: '',                  // Total WH Salary
  orders: '',                  // Actual outward orders processed
  orderRate: '0.25',           // Re. per order
  procDays: '',                // Actual proc time (days)
  slabMode: 'auto',            // 'auto' or manual %
  df: '',                      // DF (manager ko extra)
  mgrName: 'Pramod',
  mgrPct: '40',                // Manager share % (of total incentive)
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
    { name: 'Pick', w: 22.5, subs: ['India pick', 'DF Out', 'DF PO'] },
    { name: 'Pack', w: 30, subs: ['China Pack', 'DF Pack'] },
    { name: 'Bulk', w: 12.5, subs: ['RTV', 'DF Onshelf'] },
    { name: 'Handover', w: 10, subs: ['India China', 'DF', 'Flipkart'] },
    { name: 'Tracker', w: 5, subs: [] },
    { name: 'India Pack', w: 20, subs: ['India & Bulk', 'DF'] },
  ],
  people: [],
  // Safe-T
  st: {
    types: [{ name: 'Customer Return', rate: '0.4' }, { name: 'RTO', rate: '0.4' }, { name: 'DF Return', rate: '0.4' }],
    claim: '', claimPct: '1.75',
    photoPct: '27', fillPct: '73', override: '',   // Photo Click % aur Safe-T Fill & Reports % (manual)
    members: [],
  },
});

// Old saved data ko naye format me badalta hai (sub-categories ke liye)
function migrate(j) {
  if (!j.st || !j.st.types) j.st = defaults().st;
  if (j.st.photoPct === undefined) { j.st.photoPct = '27'; j.st.fillPct = '73'; j.st.override = ''; }
  j.cats.forEach(c => { if (!Array.isArray(c.subs)) c.subs = []; });
  (j.people || []).forEach(p => {
    p.c = j.cats.map((c, k) => {
      let v = Array.isArray(p.c[k]) ? p.c[k] : [p.c[k] ?? ''];
      const n = Math.max(1, c.subs.length); v = v.slice(0, n); while (v.length < n) v.push('');
      return v;
    });
  });
  return j;
}
const nsub = c => Math.max(1, (c.subs || []).length);
const pcount = (p, j) => (p.c[j] || []).reduce((a, v) => a + num(v), 0);
const newCounts = () => S.cats.map(c => Array(nsub(c)).fill(''));
let S = load();
function load() {
  try { const j = JSON.parse(localStorage.getItem(LS)); if (j && j.cats) return migrate(j); } catch (e) {}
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
  if (S.slabMode === 'auto' && days <= 0) pct = 0;
  else if (S.slabMode === 'auto') {
    const ok = S.slabs.filter(s => s.target >= days);
    pct = ok.length ? Math.max(...ok.map(s => s.pct)) : 0;
  } else pct = num(S.slabMode);
  const procInc = salary * pct / 100;
  const base = orderInc + procInc;                 // Excel D8
  const mgr = base * num(S.mgrPct) / 100;          // Pramod 40%
  const team = base - mgr;                         // Team Amount
  const df = num(S.df);

  // Month performance
  const catTotals = S.cats.map((_, j) => S.people.reduce((a, p) => a + pcount(p, j), 0));
  const catPools = S.cats.map(c => team * num(c.w) / 100);
  const wSum = S.cats.reduce((a, c) => a + num(c.w), 0);
  const pay = S.people.map(p => S.cats.reduce((a, _, j) => a + (catTotals[j] > 0 ? pcount(p, j) / catTotals[j] * catPools[j] : 0), 0));
  const unalloc = catPools.reduce((a, v, j) => a + (catTotals[j] > 0 ? 0 : v), 0);
  // Category total (manual) vs bando ki entries ka total
  const catSet = S.cats.map(c => String(c.total ?? '').trim() !== '');
  const catEnt = S.cats.map(c => num(c.total));
  const catStat = S.cats.map((c, j) => !catSet[j] ? 'unset' : Math.abs(catTotals[j] - catEnt[j]) < 0.001 ? 'ok' : 'bad');
  const mismatches = S.cats.map((c, j) => ({ j, name: c.name, total: catEnt[j], entered: catTotals[j], diff: r2(catTotals[j] - catEnt[j]), stat: catStat[j] })).filter(x => x.stat === 'bad');

  // Safe-T
  const types = S.st.types, ms = S.st.members;
  const typeTotals = types.map((_, k) => ms.reduce((a, m) => a + num(m.n[k]), 0));
  const mRet = ms.map(m => types.reduce((a, t, k) => a + num(m.n[k]) * num(t.rate), 0));
  const returns = typeTotals.reduce((a, b) => a + b, 0);
  const retInc = mRet.reduce((a, b) => a + b, 0);
  const mCnt = ms.map(m => types.reduce((a, _, k) => a + num(m.n[k]), 0));
  const claim = num(S.st.claim);
  const claimInc = claim * num(S.st.claimPct) / 100;
  const poolAuto = retInc + claimInc;
  const stTotal = String(S.st.override ?? '').trim() !== '' ? num(S.st.override) : poolAuto;   // total Safe-T pool
  const photoPct = num(S.st.photoPct), fillPct = num(S.st.fillPct), pSum = photoPct + fillPct;
  const photoPool = stTotal * photoPct / 100, fillPool = stTotal * fillPct / 100;
  const photoShare = ms.map((m, i) => retInc > 0 ? mRet[i] / retInc : 0);            // return counts se auto %
  const mPhoto = photoShare.map(sh => sh * photoPool);
  const mFill = ms.map(m => num(m.c) / 100 * fillPool);                                // manual %
  const stPay = ms.map((m, i) => mPhoto[i] + mFill[i]);
  const cSum = ms.reduce((a, m) => a + num(m.c), 0);

  const total = base + df + stTotal;               // Excel "Total WH Incentive"
  const final = [{ name: S.mgrName || 'Manager', amt: mgr + df, note: 'DF included' }];
  S.people.forEach((p, i) => final.push({ name: p.name, amt: pay[i] }));
  S.st.members.forEach((m, i) => final.push({ name: m.name + ' (Safe-T)', amt: stPay[i] }));
  const finalTotal = final.reduce((a, x) => a + x.amt, 0);
  const diff = r2(total - finalTotal);

  return { poolAuto, photoPct, fillPct, pSum, photoPool, fillPool, photoShare, mPhoto, mFill, catSet, catEnt, catStat, mismatches, salary, orders, days, orderInc, pct, procInc, base, mgr, team, df, catTotals, catPools, wSum, pay, unalloc,
    returns, claim, retInc, claimInc, stTotal, stPay, typeTotals, mRet, mCnt, cSum, total, final, finalTotal, diff };
}

/* ---------- render (structure) ---------- */
function fld(label, key, extra = '') {
  return `<label class="f">${label}<input data-k="${key}" inputmode="decimal" value="${esc(S[key])}" ${extra}></label>`;
}
function renderInputs() {
  const slabOpts = S.slabs.map(s => `<option value="${s.pct}" ${S.slabMode == String(s.pct) ? 'selected' : ''}>${s.pct}% (level ${s.level}%, target ${s.target} days)</option>`).join('');
  $('#tab-inputs').innerHTML = `
  <div class="panel"><h2>Warehouse basic data</h2>
    <p class="hint">Change anything here and everything else is recalculated automatically.</p>
    <div class="grid">
      ${fld('Total WH Salary (₹)', 'salary')}
      ${fld('Outward orders processed', 'orders')}
      ${fld('Rate per order (₹)', 'orderRate')}
      ${fld('Actual Proc Time - India (days)', 'procDays')}
      <label class="f">Proc Time Slab
        <select data-k="slabMode"><option value="auto" ${S.slabMode === 'auto' ? 'selected' : ''}>Auto (based on days)</option>${slabOpts}</select>
      </label>
      ${fld('DF (extra for manager, ₹)', 'df')}
      ${fld('Manager name', 'mgrName')}
      ${fld('Manager share % (of total incentive)', 'mgrPct')}
    </div>
    <div class="w warn" data-o="slabHint"></div>
  </div>
  <div class="panel"><h2>Calculation</h2>
    <div class="row"><span>Order incentive (orders × rate)</span><b data-o="orderInc"></b></div>
    <div class="row"><span>Proc Time slab %</span><b data-o="pct"></b></div>
    <div class="row"><span>Proc Time incentive (salary × slab %)</span><b data-o="procInc"></b></div>
    <div class="row"><span>Total Incentive (order + proc time)</span><b data-o="base"></b></div>
    <div class="row"><span><span data-o="mgrLabel"></span> share</span><b data-o="mgr"></b></div>
    <div class="row"><span>Team Amount (to be distributed via Month Performance)</span><b data-o="team"></b></div>
    <div class="row"><span>DF</span><b data-o="df"></b></div>
    <div class="row"><span>Safe-T incentive (from tab 3)</span><b data-o="stTotal"></b></div>
    <div class="row"><span><b>Total WH Incentive</b></span><b data-o="total"></b></div>
  </div>`;
}

function renderPerf() {
  const hd1 = S.cats.map((c, j) => `<th colspan="${nsub(c)}" class="cat"><input data-cat="${j}" data-f="name" value="${esc(c.name)}" style="width:110px">
      <button class="ghost small noprint" data-addsub="${j}" title="Add sub-category">+ sub</button>
      <button class="ghost small danger noprint" data-delcat="${j}" title="Remove category">×</button><br>
      <small>Weightage %</small> <input class="num" data-cat="${j}" data-f="w" inputmode="decimal" value="${c.w}" style="width:64px"><br>
      <small>Category total</small> <input class="num" data-cat="${j}" data-f="total" inputmode="decimal" value="${esc(c.total ?? '')}" placeholder="e.g. 5000" style="width:92px">
      <div class="catstat" data-o="cm:${j}"></div></th>`).join('');
  const hd2 = S.cats.map((c, j) => c.subs.length
    ? c.subs.map((sb, k) => `<th class="n sub"><input data-sub="${j}:${k}" value="${esc(sb)}" style="width:104px"> <button class="ghost small danger noprint" data-delsub="${j}:${k}" title="Remove sub-category">×</button></th>`).join('')
    : `<th class="n sub"><small>(no sub-categories)</small></th>`).join('');
  const rows = S.people.map((p, i) => `<tr>
      <td><input data-p="${i}" data-f="name" value="${esc(p.name)}" style="min-width:130px"></td>
      ${S.cats.map((c, j) => Array.from({ length: nsub(c) }, (_, k) => `<td><input class="num" data-p="${i}" data-j="${j}" data-sk="${k}" inputmode="decimal" value="${esc(p.c[j][k] ?? '')}"></td>`).join('')).join('')}
      <td><button class="ghost small danger noprint" data-delp="${i}">Remove</button></td></tr>`).join('');
  const sum = S.people.map((p, i) => `<tr><td>${esc(p.name)}</td>${S.cats.map((_, j) => `<td class="n" data-o="pc:${i}:${j}"></td>`).join('')}<td class="n"><b data-o="pay:${i}"></b></td></tr>`).join('');
  const titles = S.cats.map(c => c.subs.length ? c.subs.map(sb => esc(c.name + ': ' + sb)).join(', ') : esc(c.name)).join(', ');
  $('#tab-perf').innerHTML = `
  <div class="panel"><h2>Month Performance – Entry</h2>
    <p class="hint">Enter each person's count against every sub-category (e.g. Bulk → RTV, DF Onshelf). The sub-categories are added up into a category total below, the Team Amount is split across categories by weightage, and each person's share = their category total / everyone's category total.
    Current Team Amount: <b data-o="team"></b></p>
    <div class="toolbar"><button id="addPerson">+ Add person</button><button id="addCat" class="ghost">+ Add category</button></div>
    <div class="toolbar upl"><label class="btn">⬆ Excel / CSV upload<input type="file" id="upPerf" accept=".xlsx,.csv,.txt" hidden></label><button id="tplPerf" class="ghost">Template download</button>
      <label class="chk"><input type="checkbox" id="repPerf" checked> Replace the existing list with the file's list</label></div>
    <div class="toolbar upl"><b>Category totals:</b><label class="btn">⬆ Upload totals (Excel / CSV)<input type="file" id="upCT" accept=".xlsx,.csv,.txt" hidden></label><button id="tplCT" class="ghost">Template download</button><button id="verify" class="ghost">Verify totals</button></div>
    <p class="hint">Type the total of each category in the box above its name (e.g. Pick = 5000), or upload them (Excel titles: <b>Category, Total</b>). Then divide it among the people below. The people's entries must add up to the category total, otherwise you get an error popup.</p>
    <p class="hint">Excel first-row titles for the people entries: <b>Name</b>, ${'<b>' + titles + '</b>'}. Write each title as <b>Category: Sub-category</b>. One row per person below.</p>
    <div class="tw"><table>
      <thead><tr><th rowspan="2">Name</th>${hd1}<th rowspan="2"></th></tr><tr>${hd2}</tr></thead>
      <tbody>${rows}</tbody>
      <tfoot><tr><td>Total count</td>${S.cats.map((c, j) => Array.from({ length: nsub(c) }, (_, k) => `<td class="n" data-o="sc:${j}:${k}"></td>`).join('')).join('')}<td></td></tr></tfoot>
    </table></div>
    <div data-o="perfWarn"></div>
  </div>
  <div class="panel"><h2>Month Performance – Totals &amp; Payout</h2>
    <p class="hint">Category totals per person (all sub-categories added up) and the resulting payout. Weightage total: <b data-o="wSum"></b></p>
    <div class="tw"><table>
      <thead><tr><th>Name</th>${S.cats.map(c => `<th class="n">${esc(c.name)}</th>`).join('')}<th class="n">Payout</th></tr></thead>
      <tbody>${sum}</tbody>
      <tfoot><tr><td>Total count</td>${S.cats.map((_, j) => `<td class="n" data-o="ct:${j}"></td>`).join('')}<td class="n" data-o="payTot"></td></tr>
      <tr><td>Category pool (₹)</td>${S.cats.map((_, j) => `<td class="n" data-o="cp:${j}"></td>`).join('')}<td></td></tr></tfoot>
    </table></div>
  </div>`;
}

function renderSafeT() {
  const T = S.st.types;
  const thT = T.map((t, k) => `<th class="n"><input data-t="${k}" data-f="name" value="${esc(t.name)}" style="width:120px"> <button class="ghost small danger noprint" data-delt="${k}" title="Remove type">×</button><br><small>Rate ₹</small> <input class="num" data-t="${k}" data-f="rate" inputmode="decimal" value="${esc(t.rate)}" style="width:60px"></th>`).join('');
  const rows = S.st.members.map((m, i) => `<tr>
    <td><input data-m="${i}" data-f="name" value="${esc(m.name)}" style="min-width:120px"></td>
    ${T.map((_, k) => `<td><input class="num" data-m="${i}" data-k2="${k}" inputmode="decimal" value="${esc(m.n[k] ?? '')}"></td>`).join('')}
    <td class="n" data-o="mcnt:${i}"></td><td class="n" data-o="mpct:${i}"></td><td class="n"><b data-o="mr:${i}"></b></td>
    <td><input class="num" data-m="${i}" data-f="c" inputmode="decimal" value="${m.c}" style="width:70px"></td>
    <td class="n"><b data-o="mc:${i}"></b></td>
    <td class="n"><b data-o="mt:${i}"></b></td>
    <td><input data-m="${i}" data-f="remark" value="${esc(m.remark || '')}" placeholder="Remark" style="min-width:170px"></td>
    <td><button class="ghost small danger noprint" data-delm="${i}">Remove</button></td></tr>`).join('');
  $('#tab-safet').innerHTML = `
  <div class="panel"><h2>Safe-T Work Split</h2>
    <p class="hint">The whole Safe-T amount is made of two jobs: <b>Photo Click</b> and <b>Safe-T Fill &amp; Reports</b>. Set the percentage of each yourself (together they must be 100%).</p>
    <div class="grid">
      <label class="f">Photo Click %<input data-st="photoPct" inputmode="decimal" value="${esc(S.st.photoPct)}"></label>
      <label class="f">Safe-T Fill &amp; Reports %<input data-st="fillPct" inputmode="decimal" value="${esc(S.st.fillPct)}"></label>
      <label class="f">Total Safe-T amount override (₹, optional)<input data-st="override" inputmode="decimal" value="${esc(S.st.override)}" placeholder="leave empty = returns + claim incentive"></label>
    </div>
    <div class="toolbar"><button id="natSplit" class="ghost small">Set % from returns / claim amounts</button></div>
    <div class="row"><span>Total Safe-T amount</span><b data-o="stTotal"></b></div>
    <div class="row"><span>Photo Click (<span data-o="photoPctTxt"></span>)</span><b data-o="photoPool"></b></div>
    <div class="row"><span>Safe-T Fill &amp; Reports (<span data-o="fillPctTxt"></span>)</span><b data-o="fillPool"></b></div>
    <div data-o="splitWarn"></div>
  </div>
  <div class="panel"><h2>Safe-T Team – Entry</h2>
    <p class="hint">For each person, enter the count for each return type (you can type 6033+1786) and a remark. Photo Click share % is worked out automatically from these counts. Fill &amp; Reports share % you type yourself (must total 100%). The Safe-T total is split between Photo Click and Fill &amp; Reports using the percentages set above.</p>
    <div class="toolbar"><button id="addMember">+ Add person</button><button id="addType" class="ghost">+ Add return type</button></div>
    <div class="toolbar upl"><label class="btn">⬆ Excel / CSV upload<input type="file" id="upSt" accept=".xlsx,.csv,.txt" hidden></label><button id="tplSt" class="ghost">Template download</button>
      <label class="chk"><input type="checkbox" id="repSt" checked> Replace the existing list with the file's list</label></div>
    <p class="hint">In the first row of your Excel write the titles: <b>Name, ${T.map(t => esc(t.name)).join(', ')}, Fill &amp; Reports %, Remark</b>. Then one row per person below.</p>
    <div class="tw"><table>
      <thead><tr><th>Name</th>${thT}<th class="n">Total returns</th><th class="n">Photo Click share % (auto)</th><th class="n">Photo Click ₹</th><th class="n">Fill &amp; Reports share %</th><th class="n">Fill &amp; Reports ₹</th><th class="n">Total ₹</th><th>Remark</th><th></th></tr></thead>
      <tbody>${rows}</tbody>
      <tfoot><tr><td>Total</td>${T.map((_, k) => `<td class="n" data-o="tt:${k}"></td>`).join('')}<td class="n" data-o="retCnt"></td><td class="n" data-o="rPctSum"></td><td class="n" data-o="phSum"></td><td class="n" data-o="cSum"></td><td class="n" data-o="fiSum"></td><td class="n" data-o="mtTot"></td><td></td><td></td></tr></tfoot>
    </table></div>
    <div data-o="stWarn"></div>
  </div>
  <div class="panel"><h2>Claim</h2>
    <p class="hint">These two numbers are used to work out the Safe-T total (claim incentive = claim received × %, plus returns × rate). Fill &amp; Reports share % per person is in the table above (must total 100%).
      <button id="eqSplit" class="ghost small">Split Fill &amp; Reports % equally</button></p>
    <div class="grid">
      <label class="f">Claim received (₹)<input data-st="claim" inputmode="decimal" value="${esc(S.st.claim)}"></label>
      <label class="f">Claim incentive %<input data-st="claimPct" inputmode="decimal" value="${esc(S.st.claimPct)}"></label>
    </div>
    <div class="row"><span>Returns incentive</span><b data-o="retInc"></b></div>
    <div class="row"><span>Claim incentive</span><b data-o="claimInc"></b></div>
    <div class="row"><span><b>Safe-T total (returns + claim incentive)</b></span><b data-o="poolAutoTxt"></b></div>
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
  <div class="panel"><h2>Slab Model (the "Model" sheet of the Excel)</h2>
    <p class="hint">See how big the total warehouse pool is at each achievement level. These slabs also appear in the dropdown on the "Inputs" tab.</p>
    <label class="f" style="max-width:260px">Example total orders (fwd + return)<input data-k="simOrders" inputmode="decimal" value="${esc(S.simOrders)}"></label>
    <div class="toolbar"><button id="addSlab" class="ghost">+ Add slab</button></div>
    <div class="tw"><table>
      <thead><tr><th>Level %</th><th>Proc Time %</th><th>Target (days)</th><th class="n">Order incentive</th><th class="n">Proc incentive</th><th class="n">Total pool</th><th class="n">% of salary</th><th></th></tr></thead>
      <tbody>${rows}</tbody></table></div>
  </div>`;
}

function renderAll() { renderInputs(); renderPerf(); renderSafeT(); renderFinal(); renderSlab(); paint(); }

/* ---------- paint (updates numbers only, never touches inputs) ---------- */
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
  S.people.forEach((p, i) => S.cats.forEach((_, j) => o[`pc:${i}:${j}`] = intf(pcount(p, j))));
  S.cats.forEach((c, j) => { for (let k = 0; k < nsub(c); k++) o[`sc:${j}:${k}`] = intf(S.people.reduce((a, p) => a + num(p.c[j][k]), 0)); });
  const cAmt = R.claimInc * R.cSum / 100;
  S.st.members.forEach((m, i) => {
    o['mcnt:' + i] = intf(R.mCnt[i]);
    o['mpct:' + i] = (R.photoShare[i] * 100).toFixed(2) + '%';
    o['mr:' + i] = money(R.mPhoto[i]); o['mc:' + i] = money(R.mFill[i]); o['mt:' + i] = money(R.stPay[i]);
  });
  R.typeTotals.forEach((v, k) => o['tt:' + k] = intf(v));
  Object.assign(o, { retCnt: intf(R.returns), rPctSum: (R.retInc > 0 ? 100 : 0) + '%', cSum: R.cSum + '%', phSum: money(R.mPhoto.reduce((a, b) => a + b, 0)), fiSum: money(R.mFill.reduce((a, b) => a + b, 0)),
    photoPool: money(R.photoPool), fillPool: money(R.fillPool), photoPctTxt: R.photoPct + '%', fillPctTxt: R.fillPct + '%', poolAutoTxt: money(R.poolAuto), mtTot: money(R.stPay.reduce((a, b) => a + b, 0)) });
  S.slabs.forEach((s, i) => {
    const oi = num(S.simOrders) * num(S.orderRate), pi = R.salary * s.pct / 100;
    o[`sl:${i}:o`] = money(oi); o[`sl:${i}:p`] = money(pi); o[`sl:${i}:t`] = money(oi + pi);
    o[`sl:${i}:x`] = R.salary ? ((oi + pi) / R.salary * 100).toFixed(2) + '%' : '-';
  });
  S.cats.forEach((c, j) => {
    o['cm:' + j] = R.catStat[j] === 'unset' ? 'Total not set'
      : R.catStat[j] === 'ok' ? `✓ Matches (${intf(R.catEnt[j])})`
      : (R.catTotals[j] > R.catEnt[j] ? `⚠ ${intf(R.catTotals[j] - R.catEnt[j])} too much` : `⚠ ${intf(R.catEnt[j] - R.catTotals[j])} left to divide`);
  });
  // Set text
  $$('[data-o]').forEach(el => {
    const k = el.dataset.o;
    if (k in o) el.textContent = o[k];
  });
  $$('[data-o^="cm:"]').forEach(el => { el.className = 'catstat ' + R.catStat[+el.dataset.o.slice(3)]; });
  // Check badge
  const okTot = Math.abs(R.diff) < 0.01;
  const badge = $('[data-o="checkBadge"]');
  const noData = !S.people.length && !S.st.members.length;
  badge.innerHTML = noData ? '<span class="badge warn">No data yet</span>' : okTot ? '<span class="badge ok">✓ Match</span>' : `<span class="badge bad">Difference ${money(R.diff)}</span>`;
  // slab hint
  const auto = (() => { const ok = S.slabs.filter(s => s.target >= R.days); return ok.length ? Math.max(...ok.map(s => s.pct)) : 0; })();
  const h = $('[data-o="slabHint"]');
  if (h) h.textContent = `Based on the actual ${R.days} days, the slab works out to ${auto}%. Currently selected: ${S.slabMode === 'auto' ? 'Auto' : S.slabMode + '%'}.`;
  // Perf warnings
  const pw = $('[data-o="perfWarn"]');
  if (pw) {
    const w = [];
    if (Math.abs(R.wSum - 100) > 0.001) w.push(`<div class="w bad">Weightage totals ${R.wSum}%, it must be 100%.</div>`);
    R.mismatches.forEach(x => w.push(`<div class="w bad">${esc(x.name)}: the people's entries add up to ${intf(x.entered)} but the category total is ${intf(x.total)} (${x.diff > 0 ? 'over by ' + intf(x.diff) : 'short by ' + intf(-x.diff)}).</div>`));
    if (R.unalloc > 0.005) w.push(`<div class="w warn">Some categories have no counts at all, so ${money(R.unalloc)} could not be distributed.</div>`);
    pw.innerHTML = w.join('');
  }
  const sw = $('[data-o="stWarn"]');
  if (sw) {
    const w = [];
    if (R.returns === 0) w.push(`<div class="w warn">There are no return entries yet.</div>`);
    if (Math.abs(R.cSum - 100) > 0.001) w.push(`<div class="w bad">Fill &amp; Reports % totals ${R.cSum}%, it must be 100%.</div>`);
    if (R.photoPct > 0 && R.retInc <= 0) w.push(`<div class="w warn">Photo Click has ${R.photoPct}% (${money(R.photoPool)}) but nobody has return entries, so it cannot be divided.</div>`);
    sw.innerHTML = w.join('');
  }
  const spw = $('[data-o="splitWarn"]');
  if (spw) spw.innerHTML = Math.abs(R.pSum - 100) > 0.001 ? `<div class="w bad">Photo Click % + Fill &amp; Reports % = ${R.pSum}%, it must be 100%.</div>` : '';
  // Final table
  const fr = $('[data-o="finalRows"]');
  if (fr) fr.innerHTML = R.final.map((x, i) => `<tr><td>${i + 1}</td><td>${esc(x.name)}${x.note ? ` <small class="hint">(${x.note})</small>` : ''}</td><td class="n">${money(x.amt)}</td></tr>`).join('');
  const fw = $('[data-o="finalWarn"]');
  if (fw) fw.innerHTML = okTot ? `<div class="w ok">Total WH Incentive matches the final list total.</div>`
    : `<div class="w bad">Total WH Incentive is ${money(R.total)} but the final list totals ${money(R.finalTotal)}. Please check the Month Performance counts or the % splits.</div>`;
  window.__R = R;
}

/* ---------- events ---------- */
document.addEventListener('input', e => {
  const t = e.target, d = t.dataset;
  if (d.k !== undefined) S[d.k] = t.value;
  else if (d.st !== undefined) S.st[d.st] = t.value;
  else if (d.p !== undefined) { const p = S.people[+d.p]; if (d.j !== undefined) p.c[+d.j][+d.sk] = t.value; else p.name = t.value; }
  else if (d.sub !== undefined) { const [j, k] = d.sub.split(':').map(Number); S.cats[j].subs[k] = t.value; }
  else if (d.cat !== undefined) S.cats[+d.cat][d.f] = d.f === 'w' ? t.value : t.value;
  else if (d.m !== undefined) { const m = S.st.members[+d.m]; if (d.k2 !== undefined) m.n[+d.k2] = t.value; else m[d.f] = t.value; }
  else if (d.t !== undefined) S.st.types[+d.t][d.f] = t.value;
  else if (d.s !== undefined) S.slabs[+d.s][d.f] = num(t.value);
  else if (t.id === 'month') S.month = t.value;
  else return;
  save(); paint();
});
document.addEventListener('change', e => { if (e.target.dataset.k === 'slabMode') { S.slabMode = e.target.value; save(); paint(); } });

/* ---------- category total vs people entries: error popup ---------- */
function mismatchText(R) {
  return R.mismatches.map(x => `• ${x.name}: people's entries = ${intf(x.entered)}, category total = ${intf(x.total)} (${x.diff > 0 ? 'over by ' + intf(x.diff) : 'short by ' + intf(-x.diff)})`).join('\n');
}
function guard() { // false = mismatch hai, popup dikha diya
  const R = calc();
  if (Math.abs(R.pSum - 100) > 0.001) { alert(`ERROR: Safe-T Photo Click % + Fill & Reports % = ${R.pSum}%, it must be 100%.`); return false; }
  if (!R.mismatches.length) return true;
  alert('ERROR: Category totals do not match the people entries.\n\n' + mismatchText(R) + '\n\nPlease correct the people entries or the category total.');
  return false;
}
function verifyTotals() {
  const R = calc();
  if (R.mismatches.length) { guard(); return; }
  alert(R.catSet.some(Boolean) ? '✓ All category totals match the people entries.' : 'No category totals have been entered yet.');
}
// Bande ki entry se category total se zyada ho jaye to turant popup
document.addEventListener('change', e => {
  const d = e.target.dataset;
  if (d.p === undefined || d.j === undefined) return;
  const x = calc().mismatches.find(m => m.j === +d.j && m.diff > 0);
  if (x) alert(`ERROR: ${x.name}: the people's entries add up to ${intf(x.entered)}, which is ${intf(x.diff)} more than the category total ${intf(x.total)}.`);
});

document.addEventListener('click', e => {
  const t = e.target, d = t.dataset, id = t.id;
  const redo = () => { save(); renderAll(); };
  if ((id === 'xlsx' || id === 'csv' || id === 'print') && !guard()) return;
  if (d.tab) { $$('#tabs button').forEach(b => b.classList.toggle('on', b === t)); $$('main section').forEach(s => s.hidden = s.id !== 'tab-' + d.tab); if (d.tab === 'final') guard(); return; }
  if (id === 'addPerson') { S.people.push({ name: 'New person', c: newCounts() }); redo(); }
  else if (d.delp !== undefined) { if (confirm(S.people[+d.delp].name + ' - remove this person?')) { S.people.splice(+d.delp, 1); redo(); } }
  else if (id === 'addCat') { S.cats.push({ name: 'New category', w: 0, subs: [] }); S.people.forEach(p => p.c.push([''])); redo(); }
  else if (d.delcat !== undefined) { if (S.cats.length > 1 && confirm(S.cats[+d.delcat].name + ' - remove this column?')) { S.cats.splice(+d.delcat, 1); S.people.forEach(p => p.c.splice(+d.delcat, 1)); redo(); } }
  else if (d.addsub !== undefined) { const j = +d.addsub, c = S.cats[j]; if (c.subs.length) S.people.forEach(p => p.c[j].push('')); c.subs.push('New sub-category'); redo(); }
  else if (d.delsub !== undefined) {
    const [j, k] = d.delsub.split(':').map(Number), c = S.cats[j];
    if (confirm(c.subs[k] + ' - remove this sub-category?')) { c.subs.splice(k, 1); S.people.forEach(p => { if (c.subs.length) p.c[j].splice(k, 1); else p.c[j] = ['']; }); redo(); }
  }
  else if (id === 'demoFill') {
    const tot = [19879, 40505, 12221, 48475, 928, 15403];
    S.cats.forEach((c, j) => {
      const n = nsub(c), wts = S.people.map(() => 0.5 + Math.random()), ws = wts.reduce((a, b) => a + b, 0);
      S.people.forEach((p, i) => { for (let k = 0; k < n; k++) p.c[j][k] = String(Math.round(tot[j % tot.length] / n * wts[i] / ws)); });
    });
    redo();
  }
  else if (id === 'addMember') { S.st.members.push({ name: 'New person', n: S.st.types.map(() => ''), c: 0, remark: '' }); redo(); }
  else if (d.delm !== undefined) { if (confirm(S.st.members[+d.delm].name + ' - remove this person?')) { S.st.members.splice(+d.delm, 1); redo(); } }
  else if (id === 'eqSplit') { const n = S.st.members.length; S.st.members.forEach(m => { m.c = r2(100 / n); }); redo(); }
  else if (id === 'addType') { S.st.types.push({ name: 'New type', rate: '0.4' }); S.st.members.forEach(m => m.n.push('')); redo(); }
  else if (d.delt !== undefined) { if (S.st.types.length > 1 && confirm(S.st.types[+d.delt].name + ' - remove this type?')) { S.st.types.splice(+d.delt, 1); S.st.members.forEach(m => m.n.splice(+d.delt, 1)); redo(); } }
  else if (id === 'natSplit') { const R = calc(); const t = R.retInc + R.claimInc; if (t > 0) { const pp = Math.round(R.retInc / t * 1e6) / 1e4; S.st.photoPct = String(pp); S.st.fillPct = String(Math.round((100 - pp) * 1e4) / 1e4); redo(); } }
  else if (id === 'verify') verifyTotals();
  else if (id === 'tplCT') window.makeTemplate(['Category', 'Total'], S.cats.map(c => [c.name, c.total ?? '']), 'Category-totals-template.xlsx');
  else if (id === 'tplPerf') window.makeTemplate(['Name', ...S.cats.flatMap(c => c.subs.length ? c.subs.map(sb => c.name + ': ' + sb) : [c.name])], S.people.map(p => [p.name]), 'Month-Performance-template.xlsx');
  else if (id === 'tplSt') window.makeTemplate(['Name', ...S.st.types.map(t => t.name), 'Fill & Reports %', 'Remark'], S.st.members.map(m => [m.name]), 'Safe-T-template.xlsx');
  else if (id === 'addSlab') { S.slabs.push({ level: 130, pct: 13, target: 1.5 }); redo(); }
  else if (d.dels !== undefined) { if (S.slabs.length > 1) { S.slabs.splice(+d.dels, 1); redo(); } }
  else if (id === 'xlsx') window.exportXlsx(S, calc(), num, `WH-Incentive-${(S.month || 'data').replace(/\W+/g, '-')}.xlsx`);
  else if (id === 'csv') downloadCSV();
  else if (id === 'print') window.print();
  else if (id === 'btnBackup') download(`incentive-backup-${(S.month || 'data').replace(/\W+/g, '-')}.json`, JSON.stringify(S, null, 2), 'application/json');
  else if (id === 'btnReset') { if (confirm('Everything will go back to defaults. Are you sure?')) { S = defaults(); save(); init(); } }
});
$('#fileRestore').addEventListener('change', e => {
  const f = e.target.files[0]; if (!f) return;
  const rd = new FileReader();
  rd.onload = () => { try { const j = JSON.parse(rd.result); if (!j.cats || !j.people) throw 0; S = migrate(j); save(); init(); } catch (err) { alert('This does not look like a valid backup file.'); } };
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
function nameCol(h) { const i = h.findIndex(x => /^(name|employee)/.test(norm(x))); return i < 0 ? 0 : i; }

function importPerf(rows, replace) {
  const nc = nameCol(rows[0]); const added = [], ignored = [], used = [];
  const addCat = (name, subs) => { S.cats.push({ name, w: 0, subs }); S.people.forEach(p => p.c.push(Array(nsub({ subs })).fill(''))); return S.cats.length - 1; };
  rows[0].forEach((hd, c) => {
    const raw = String(hd ?? '').trim(), n = norm(raw);
    if (c === nc || !n || /^(total|payout|weightage|sr|s\.no|#)/.test(n)) return;
    const parts = raw.split(/\s*[:>\/]\s*|\s+-\s+/), hasSub = parts.length >= 2;
    const catN = norm(hasSub ? parts[0] : raw), subRaw = hasSub ? parts.slice(1).join(' ').trim() : null;
    let j = S.cats.findIndex(x => norm(x.name) === catN);
    if (j < 0) { j = addCat(hasSub ? parts[0].trim() : raw, hasSub ? [subRaw] : []); added.push(raw); used.push([c, j, 0]); return; }
    const cat = S.cats[j];
    if (subRaw === null) { if (cat.subs.length === 0) used.push([c, j, 0]); else ignored.push(raw); return; }
    let k = cat.subs.findIndex(x => norm(x) === norm(subRaw));
    if (k < 0) { if (cat.subs.length) S.people.forEach(p => p.c[j].push('')); cat.subs.push(subRaw); k = cat.subs.length - 1; added.push(raw); }
    used.push([c, j, k]);
  });
  const list = replace ? [] : S.people;
  rows.slice(1).forEach(r => {
    const nm = cell(r[nc]); if (!nm || isTotal(nm)) return;
    let p = list.find(x => norm(x.name) === norm(nm));
    if (!p) { p = { name: nm, c: newCounts() }; list.push(p); }
    used.forEach(([c, j, k]) => { p.c[j][k] = cell(r[c]); });
  });
  S.people = list;
  return `${list.length} people loaded.` + (added.length ? ` New column(s) added (weightage 0 if a new category, please check): ${added.join(', ')}.` : '') + (ignored.length ? ` Ignored (category has sub-categories, use "Category: Sub-category"): ${ignored.join(', ')}.` : '');
}

function importSafeT(rows, replace) {
  const nc = nameCol(rows[0]), T = S.st.types; const added = [], tcols = []; let claimC = -1, remC = -1;
  rows[0].forEach((hd, c) => {
    const n = norm(hd);
    if (c === nc || !n) return;
    if (/^(claim|fill)/.test(n)) { claimC = c; return; }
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
  return `${list.length} people loaded.` + (added.length ? ` New return type added (rate ₹0.4, please check): ${added.join(', ')}.` : '') + (claimC < 0 ? ' (No "Fill & Reports %" title in the file, so that % was left unchanged.)' : '');
}

function importCatTotals(rows) {
  const h = rows[0].map(norm);
  const ci = h.findIndex(x => /^cat/.test(x)), ti = h.findIndex(x => /^(total|count|qty|quantity)/.test(x));
  if (ci < 0 || ti < 0) throw new Error('Titles must be: Category, Total');
  let n = 0; const unknown = [];
  rows.slice(1).forEach(r => {
    const cn = cell(r[ci]); if (!cn || isTotal(cn)) return;
    const c = S.cats.find(x => norm(x.name) === norm(cn));
    if (!c) { unknown.push(cn); return; }
    c.total = cell(r[ti]); n++;
  });
  return `${n} category totals loaded.` + (unknown.length ? ` Not found (ignored): ${unknown.join(', ')}.` : '');
}

async function doUpload(file, fn, replace, check) {
  try {
    const rows = await window.readTable(file);
    const msg = fn(rows, replace);
    save(); renderAll();
    const R = check ? calc() : null;
    alert('Done! ' + msg + (R && R.mismatches.length ? '\n\nERROR: these category totals do not match the people entries:\n' + mismatchText(R) : ''));
  } catch (err) { alert('Upload failed: ' + (err.message || err)); }
}
document.addEventListener('change', e => {
  const id = e.target.id, f = e.target.files && e.target.files[0];
  if (id === 'upPerf' && f) { doUpload(f, importPerf, $('#repPerf').checked, true); e.target.value = ''; }
  if (id === 'upModel' && f) {
    e.target.value = '';
    if ((S.people.length || S.st.members.length) && !confirm('This will replace everything currently in the app with the data from your Excel. Continue?\n\n(Tip: use "Backup (JSON)" first if you want to keep the current data.)')) return;
    importModelFile(f).catch(err => alert('Import failed: ' + (err.message || err)));
  }
  if (id === 'upCT' && f) { doUpload(f, importCatTotals, false, false); e.target.value = ''; }
  if (id === 'upSt' && f) { doUpload(f, importSafeT, $('#repSt').checked); e.target.value = ''; }
});

/* ---------- Poori Excel (Model / WH Payout / Month Performance format) ek saath import ---------- */
const colName = n => String.fromCharCode(65 + n);   // 0 -> A
async function importModelFile(file) {
  const sheets = await window.readWorkbook(file);
  const find = key => sheets.find(x => norm(x.name).includes(key));
  const WH = find('wh payout'), MP = find('month performance'), MD = find('model');
  if (!WH && !MP && !MD) throw new Error('No Model / WH Payout / Month Performance sheet found in this file');
  const g = (sh, a) => sh ? sh.cells[a] : undefined;
  const nv = v => { if (typeof v === 'number') return v; if (v === undefined || v === null) return null; const x = parseFloat(String(v).replace(/,/g, '')); return Number.isFinite(x) ? x : null; };
  const str = v => (typeof v === 'string' ? v.trim() : '');
  const say = [], warn = [];

  const old = S;
  const fresh = defaults();
  S = { ...fresh, slabs: old.slabs.map(x => ({ ...x })), cats: old.cats.map(c => ({ ...c, subs: [...(c.subs || [])], total: '' })), mgrName: old.mgrName, mgrPct: old.mgrPct };
  S.st = { ...fresh.st, types: fresh.st.types.map(t => ({ ...t })) };

  // ----- Month label from file name -----
  const mm = /(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\W_]+(?:[a-z]+[\W_]+)?(20\d\d)/i.exec(file.name);
  if (mm) S.month = mm[1][0].toUpperCase() + mm[1].slice(1, 3).toLowerCase() + ' ' + mm[2];

  // ----- Inputs (WH Payout) -----
  if (WH) {
    const sal = nv(g(WH, 'C1')) ?? nv(g(MD, 'C2')); if (sal !== null) S.salary = String(sal);
    const ord = nv(g(WH, 'C4')); if (ord !== null) S.orders = String(ord);
    const d = nv(g(WH, 'C5')); if (d !== null) S.procDays = String(d);
    const sl = nv(g(WH, 'C6'));
    if (sl !== null) { const pct = Math.round(sl * 1e6) / 1e4; if (S.slabs.some(x => Math.abs(x.pct - pct) < 1e-6)) S.slabMode = String(pct); else { S.slabMode = 'auto'; warn.push(`Proc Time slab ${pct}% is not in the slab list, so "Auto" was selected.`); } }
    const df = nv(g(WH, 'E15')) ?? nv(g(WH, 'E8')); if (df !== null) S.df = String(df);
    const rate = nv(g(WH, 'D4')) !== null && ord ? nv(g(WH, 'D4')) / ord : nv(g(MD, 'D8')); if (rate) S.orderRate = String(Math.round(rate * 1e6) / 1e6);
    const mn = str(g(WH, 'B11')) || str(g(WH, 'B15')); if (mn) S.mgrName = mn;
    const t8 = nv(g(WH, 'D8')), m11 = nv(g(WH, 'D11')); if (t8 && m11 !== null) S.mgrPct = String(Math.round(m11 / t8 * 1e6) / 1e4);
    say.push('Inputs (salary, orders, proc time, slab, DF, manager share)');
  } else warn.push('"WH Payout" sheet not found, so Inputs were not filled.');

  // ----- Slab model (Model sheet) -----
  if (MD) {
    const sl = [];
    for (let c = 3; c <= 9; c++) { const L = colName(c), lv = nv(g(MD, L + '7')), p = nv(g(MD, L + '9')), t = nv(g(MD, L + '10')); if (lv !== null && p !== null && t !== null) sl.push({ level: Math.round(lv * 100 * 1e4) / 1e4, pct: Math.round(p * 100 * 1e4) / 1e4, target: t }); }
    if (sl.length) { S.slabs = sl; say.push('Slab table'); }
    const d12 = nv(g(MD, 'D12')); if (d12 && nv(S.orderRate)) S.simOrders = String(Math.round(d12 / num(S.orderRate)));
  }

  // ----- Month Performance -----
  if (MP) {
    const A = r => g(MP, 'A' + r);
    let hdr = 0; for (let r = 1; r <= 15; r++) if (norm(A(r)) === 'name') { hdr = r; break; }
    if (!hdr) warn.push('Month Performance: could not find the "Name" header row.');
    else {
      const cols = [];
      for (let c = 1; c < 20; c++) { const h = g(MP, colName(c) + hdr); if (h === undefined || String(h).trim() === '') break; cols.push({ L: colName(c), name: String(h).trim() }); }
      // weightage
      let wr = 0; for (let r = hdr + 1; r < hdr + 60; r++) if (norm(A(r)).startsWith('weightage')) { wr = r; break; }
      const wv = wr ? cols.map(cl => nv(g(MP, cl.L + wr))) : [];
      const wsum = wv.reduce((a, b) => a + (b || 0), 0), asFraction = wr && wsum > 0 && wsum <= 1.0001;
      // category totals row = row above the "Total" row (above the header)
      let totRow = 0; for (let r = Math.max(1, hdr - 4); r < hdr; r++) if (norm(A(r)) === 'total') totRow = r;
      cols.forEach((cl, idx) => {
        let j = S.cats.findIndex(c => norm(c.name) === norm(cl.name));
        if (j < 0) { S.cats.push({ name: cl.name, w: 0, subs: [], total: '' }); j = S.cats.length - 1; }
        const cat = S.cats[j]; cl.j = j;
        if (wv[idx] !== null && wv[idx] !== undefined) cat.w = asFraction ? Math.round(wv[idx] * 100 * 1e4) / 1e4 : wv[idx];
        if (cat.subs.length) { let k = cat.subs.findIndex(x => norm(x) === 'not split'); if (k < 0) { cat.subs.push('Not split'); k = cat.subs.length - 1; } cl.k = k; } else cl.k = 0;
        if (totRow > 1) { const tv = nv(g(MP, cl.L + (totRow - 1))); if (tv !== null) cat.total = String(tv); }
      });
      S.people = [];
      for (let r = hdr + 1; r < hdr + 300; r++) {
        const nm = A(r); if (nm === undefined || String(nm).trim() === '' || norm(nm).startsWith('weightage') || isTotal(nm)) break;
        const disp = str(g(MP, 'I' + r)); const name = disp && norm(disp) === norm(nm) ? disp : String(nm).trim();
        S.people.push({ name, c: newCounts() });
      }
      S.people.forEach((p, i) => cols.forEach(cl => { const v = nv(g(MP, cl.L + (hdr + 1 + i))); if (v !== null) p.c[cl.j][cl.k] = String(v); }));
      say.push(`Month Performance (${S.people.length} people, ${cols.length} categories` + (wr ? ', weightage' : '') + (totRow > 1 ? ', category totals' : '') + ')');
      if (S.cats.some(c => c.subs.includes('Not split'))) warn.push('Your Excel has category-level counts (no sub-categories), so they were put in a "Not split" column. Move them into sub-categories if you want.');
    }
  } else warn.push('"Month Performance" sheet not found.');

  // ----- Safe-T (Model sheet) -----
  if (MD) {
    const ret = nv(g(MD, 'E21')), claim = nv(g(MD, 'E22'));
    const rateM = /([0-9]*\.?[0-9]+)/.exec(String(g(MD, 'C21') ?? '')), rate = rateM ? rateM[1] : (ret ? String(nv(g(MD, 'F21')) / ret) : '0.4');
    const cpM = /([0-9]*\.?[0-9]+)\s*%/.exec(String(g(MD, 'C22') ?? '')), cp = cpM ? cpM[1] : (claim ? String(nv(g(MD, 'F22')) / claim * 100) : '1.75');
    S.st.types = [...fresh.st.types.map(t => ({ ...t, rate })), { name: 'Not split', rate }];
    S.st.claim = claim !== null ? String(claim) : ''; S.st.claimPct = cp;
    // final list names (to name the "Returns & Claim" row)
    const finalNames = []; for (let r = 34; r < 80; r++) { const b = str(g(MD, 'B' + r)); if (!b) continue; if (norm(b).startsWith('total')) break; finalNames.push(b); }
    const used = new Set([norm(S.mgrName), ...S.people.map(p => norm(p.name))]);
    const rows = [];
    for (let r = 25; r <= 28; r++) { const lab = str(g(MD, 'C' + r)); if (!lab || norm(lab) === 'total') continue; rows.push({ lab, pct: nv(g(MD, 'D' + r)) }); rows.forEach(x => used.add(norm(x.lab))); }
    rows.forEach(x => {
      let name = x.lab;
      if (/return|claim/i.test(name)) { const left = finalNames.find(n => !used.has(norm(n))); if (left) { name = left; used.add(norm(left)); } }
      const m = { name, n: S.st.types.map(() => ''), c: 0, remark: '' };
      if (x.pct === null) m.n[S.st.types.length - 1] = ret !== null ? String(ret) : '';   // returns wala banda
      else m.c = Math.round(x.pct * 100 * 1e4) / 1e4;
      S.st.members.push(m);
    });
    const retInc = (ret || 0) * num(rate), claimInc = (claim || 0) * num(cp) / 100;
    if (retInc + claimInc > 0) { const pp = Math.round(retInc / (retInc + claimInc) * 1e6) / 1e4; S.st.photoPct = String(pp); S.st.fillPct = String(Math.round((100 - pp) * 1e4) / 1e4); }
    say.push(`Safe-T (returns ${ret ?? 0}, claim ${claim ?? 0}, ${S.st.members.length} people)`);
    if (ret) warn.push('Safe-T returns were put in a "Not split" return type. Split them into Customer Return / RTO / DF Return if you want. Photo Click % / Fill & Reports % were set from the returns / claim amounts (change them manually if needed).');
  } else warn.push('"Model" sheet not found, so Safe-T was not filled.');

  save(); init();
  const R = calc();
  let msg = 'Loaded from your Excel:\n• ' + say.join('\n• ');
  const exTotal = nv(g(MD, 'E29'));
  msg += `\n\nTotal WH Incentive in app: ${money(R.total)}` + (exTotal !== null ? ` (Excel Model sheet: ${money(exTotal)})` : '');
  if (warn.length) msg += '\n\nNotes:\n• ' + warn.join('\n• ');
  if (R.mismatches.length) msg += '\n\nERROR: these category totals do not match the people entries:\n' + mismatchText(R);
  alert(msg);
}

function init() { $('#month').value = S.month || ''; renderAll(); }
init();
