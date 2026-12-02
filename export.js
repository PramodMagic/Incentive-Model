/* Small .xlsx writer (no library). 3 sheets like the original file: Model, WH Payout, Month Performance */
(function () {
  const colL = n => { let s = ''; n++; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const X = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');
  // style ids: 0 normal, 1 bold, 2 money, 3 bold money, 4 percent-number (plain), 5 header fill
  class Sheet {
    constructor(name) { this.name = name; this.cells = {}; this.widths = {}; }
    put(r, c, v, st = 0) { if (v === undefined || v === null || v === '') return; this.cells[r + ',' + c] = { v, st }; }
    xml() {
      const rows = {};
      Object.entries(this.cells).forEach(([k, cell]) => { const [r, c] = k.split(',').map(Number); (rows[r] ||= []).push([c, cell]); });
      const cols = Object.entries(this.widths).map(([c, w]) => `<col min="${+c + 1}" max="${+c + 1}" width="${w}" customWidth="1"/>`).join('');
      const body = Object.keys(rows).map(Number).sort((a, b) => a - b).map(r => {
        const cs = rows[r].sort((a, b) => a[0] - b[0]).map(([c, { v, st }]) => {
          const ref = colL(c) + (r + 1);
          return typeof v === 'number' && Number.isFinite(v)
            ? `<c r="${ref}" s="${st}"><v>${v}</v></c>`
            : `<c r="${ref}" s="${st}" t="inlineStr"><is><t xml:space="preserve">${X(v)}</t></is></c>`;
        }).join('');
        return `<row r="${r + 1}">${cs}</row>`;
      }).join('');
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols>${cols}</cols><sheetData>${body}</sheetData></worksheet>`;
    }
  }
  // ---- zip (store, no compression) ----
  const crcT = (() => { const t = []; for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  const crc = b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = crcT[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  function zip(files) {
    const enc = new TextEncoder(), parts = [], cen = []; let off = 0;
    for (const [name, text] of files) {
      const nb = enc.encode(name), d = enc.encode(text), c = crc(d);
      const h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint32(14, c, true); h.setUint32(18, d.length, true); h.setUint32(22, d.length, true); h.setUint16(26, nb.length, true);
      parts.push(new Uint8Array(h.buffer), nb, d);
      const e = new DataView(new ArrayBuffer(46));
      e.setUint32(0, 0x02014b50, true); e.setUint16(4, 20, true); e.setUint16(6, 20, true); e.setUint32(16, c, true); e.setUint32(20, d.length, true); e.setUint32(24, d.length, true); e.setUint16(28, nb.length, true); e.setUint32(42, off, true);
      cen.push(new Uint8Array(e.buffer), nb);
      off += 30 + nb.length + d.length;
    }
    const cl = cen.reduce((a, b) => a + b.length, 0), end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true); end.setUint32(12, cl, true); end.setUint32(16, off, true);
    return new Blob([...parts, ...cen, new Uint8Array(end.buffer)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE6F3F0"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs></styleSheet>`;

  function build(sheets, fname) {
    const files = [
      ['[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`],
      ['_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
      ['xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheets.map((s, i) => `<sheet name="${X(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`],
      ['xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`],
      ['xl/styles.xml', styles],
      ...sheets.map((s, i) => [`xl/worksheets/sheet${i + 1}.xml`, s.xml()]),
    ];
    const blob = zip(files), a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = fname; document.body.appendChild(a); a.click(); a.remove();
  }
  window.makeTemplate = function (headers, rows, fname) {
    const sh = new Sheet('Data'); sh.widths = { 0: 22 };
    headers.forEach((h, c) => sh.put(0, c, h, 5));
    rows.forEach((r, i) => r.forEach((v, c) => sh.put(1 + i, c, v)));
    build([sh], fname);
  };
  window.exportXlsx = function (S, R, num, fname) {
    const H = 5, B = 1, M = 2, BM = 3;
    // ---------- Model ----------
    const m = new Sheet('Model'); m.widths = { 1: 42, 2: 22, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16 };
    m.put(1, 1, 'Total WH Salary', B); m.put(1, 2, R.salary, M);
    m.put(4, 1, 'Incentive Model - ' + (S.month || ''), B);
    ['Level %', 'Proc Time %', 'Target (days)', 'Order incentive', 'Proc Time incentive', 'Total pool', '% of salary'].forEach((t, i) => m.put(5, i + 0, t, H));
    S.slabs.forEach((s, i) => {
      const oi = num(S.simOrders) * num(S.orderRate), pi = R.salary * s.pct / 100, r = 6 + i;
      m.put(r, 0, s.level, 0); m.put(r, 1, s.pct, 0); m.put(r, 2, s.target, 0); m.put(r, 3, oi, M); m.put(r, 4, pi, M); m.put(r, 5, oi + pi, M); m.put(r, 6, R.salary ? (oi + pi) / R.salary : 0, 0);
    });
    let r = 6 + S.slabs.length + 2;
    m.put(r, 0, 'Safe-T Team', B); r++;
    const T = S.st.types, nT = T.length;
    m.put(r, 0, 'Name', H); T.forEach((t, k) => m.put(r, 1 + k, t.name + ' (Rs ' + num(t.rate) + ')', H));
    ['Total returns', 'Photo Click share %', 'Photo Click amount', 'Fill & Reports share %', 'Fill & Reports amount', 'Total', 'Remark'].forEach((t, i) => m.put(r, 1 + nT + i, t, H)); r++;
    S.st.members.forEach((x, i) => {
      m.put(r, 0, x.name); T.forEach((t, k) => m.put(r, 1 + k, num(x.n[k])));
      m.put(r, 1 + nT, R.mCnt[i]); m.put(r, 2 + nT, R.photoShare[i] * 100, M); m.put(r, 3 + nT, R.mPhoto[i], M);
      m.put(r, 4 + nT, num(x.c)); m.put(r, 5 + nT, R.mFill[i], M); m.put(r, 6 + nT, R.stPay[i], M); m.put(r, 7 + nT, x.remark || ''); r++;
    });
    m.put(r, 0, 'Total', B); T.forEach((t, k) => m.put(r, 1 + k, R.typeTotals[k], B)); m.put(r, 1 + nT, R.returns, B); m.put(r, 3 + nT, R.mPhoto.reduce((a, b) => a + b, 0), BM); m.put(r, 5 + nT, R.mFill.reduce((a, b) => a + b, 0), BM); m.put(r, 6 + nT, R.stTotal, BM); r++;
    m.put(r, 0, 'Claim received'); m.put(r, 1, R.claim, M); m.put(r, 2, 'Claim %'); m.put(r, 3, num(S.st.claimPct)); r++;
    m.put(r, 0, 'Safe-T total amount', B); m.put(r, 1, R.stTotal, BM); r++;
    m.put(r, 0, 'Photo Click'); m.put(r, 1, R.photoPool, M); m.put(r, 2, R.photoPct + '%'); r++;
    m.put(r, 0, 'Safe-T Fill & Reports'); m.put(r, 1, R.fillPool, M); m.put(r, 2, R.fillPct + '%'); r++;
    r++; m.put(r, 0, 'Total WH Incentive', B); m.put(r, 1, R.total, BM); r += 2;
    m.put(r, 0, 'Final Incentive', B); r++;
    R.final.forEach(x => { m.put(r, 0, x.name); m.put(r, 1, x.amt, M); r++; });
    m.put(r, 0, 'Total', B); m.put(r, 1, R.finalTotal, BM); r++;
    m.put(r, 0, 'Check (Total = Final list)'); m.put(r, 1, Math.abs(R.diff) < 0.01 ? 'TRUE' : 'FALSE', B);

    // ---------- WH Payout ----------
    const w = new Sheet('WH Payout'); w.widths = { 0: 38, 1: 16, 2: 16, 3: 16 };
    w.put(0, 0, 'Total WH Salary', B); w.put(0, 1, R.salary, M);
    w.put(2, 1, 'Value', H); w.put(2, 2, 'Incentive', H);
    w.put(3, 0, 'Actual outward Orders processed'); w.put(3, 1, R.orders); w.put(3, 2, R.orderInc, M);
    w.put(4, 0, 'Actual Proc Time (India orders)'); w.put(4, 1, R.days);
    w.put(5, 0, 'Proc Time Ach Slab %'); w.put(5, 1, R.pct);
    w.put(6, 0, 'Proc Time Incentive'); w.put(6, 2, R.procInc, M);
    w.put(7, 0, 'Total Incentive', B); w.put(7, 2, R.base, BM); w.put(7, 3, R.df, M); w.put(6, 3, 'DF', B);
    w.put(10, 0, S.mgrName || 'Manager'); w.put(10, 1, num(S.mgrPct) + '%'); w.put(10, 2, R.mgr, M);
    w.put(11, 0, 'Team Amount'); w.put(11, 2, R.team, M);
    w.put(13, 2, 'Incentive', H); w.put(13, 3, 'DF', H);
    let q = 14;
    w.put(q, 0, S.mgrName || 'Manager'); w.put(q, 2, R.mgr + R.df, M); w.put(q, 3, R.df, M); q++;
    S.people.forEach((p, i) => { w.put(q, 0, p.name); w.put(q, 2, R.pay[i], M); q++; });
    S.st.members.forEach((x, i) => { w.put(q, 0, x.name + ' (Safe-T)'); w.put(q, 2, R.stPay[i], M); q++; });
    w.put(q, 0, 'Total WH Incentive', B); w.put(q, 2, R.finalTotal, BM);

    // ---------- Month Performance ----------
    const p = new Sheet('Month Performance'); p.widths = { 0: 20 };
    const cols = []; S.cats.forEach((c, j) => { if (c.subs.length) c.subs.forEach((sb, k) => cols.push({ j, k, h: c.name + ': ' + sb })); else cols.push({ j, k: 0, h: c.name }); });
    const nf = cols.length, nc = S.cats.length, off = nf + 2;
    p.put(3, 0, 'Total', B); cols.forEach((cl, ci) => p.put(3, 1 + ci, S.people.reduce((a, x) => a + num(x.c[cl.j][cl.k]), 0), B));
    p.put(4, 0, 'Name', H); cols.forEach((cl, ci) => p.put(4, 1 + ci, cl.h, H));
    p.put(1, off, 'Distribution Value', B); p.put(1, off + 1, R.team, M);
    p.put(3, off, 'Total', B); S.cats.forEach((c, j) => p.put(3, off + 1 + j, R.catPools[j], BM)); p.put(3, off + 1 + nc, R.pay.reduce((a, b) => a + b, 0), BM);
    p.put(4, off, 'Name', H); S.cats.forEach((c, j) => p.put(4, off + 1 + j, c.name, H)); p.put(4, off + 1 + nc, 'Total', H);
    S.people.forEach((x, i) => {
      const rr = 5 + i; p.put(rr, 0, x.name); p.put(rr, off, x.name);
      cols.forEach((cl, ci) => p.put(rr, 1 + ci, num(x.c[cl.j][cl.k])));
      let tot = 0;
      S.cats.forEach((c, j) => { const cnt = x.c[j].reduce((a, v) => a + num(v), 0); const v = R.catTotals[j] > 0 ? cnt / R.catTotals[j] * R.catPools[j] : 0; tot += v; p.put(rr, off + 1 + j, v, M); });
      p.put(rr, off + 1 + nc, tot, BM);
    });
    const wr = 5 + S.people.length + 1; p.put(wr, off, 'Weightage %', B); S.cats.forEach((c, j) => p.put(wr, off + 1 + j, num(c.w)));
    p.put(wr + 1, off, 'Category total (entered)', B); S.cats.forEach((c, j) => p.put(wr + 1, off + 1 + j, R.catSet[j] ? R.catEnt[j] : ''));
    p.put(wr + 2, off, 'People total', B); S.cats.forEach((c, j) => p.put(wr + 2, off + 1 + j, R.catTotals[j]));
    p.put(wr + 3, off, 'Status', B); S.cats.forEach((c, j) => p.put(wr + 3, off + 1 + j, R.catStat[j] === 'ok' ? 'Match' : R.catStat[j] === 'bad' ? 'MISMATCH' : 'Not set'));
    build([m, w, p], fname);
  };
})();
