/* Small Excel (.xlsx) / CSV reader + import into Month Performance and Safe-T. No libraries. */
(function () {
  // ---------- xlsx reader ----------
  async function inflate(bytes) {
    const ds = new DecompressionStream('deflate-raw');
    const buf = await new Response(new Blob([bytes]).stream().pipeThrough(ds)).arrayBuffer();
    return new Uint8Array(buf);
  }
  async function unzip(buf) {
    const u = new Uint8Array(buf), dv = new DataView(buf), dec = new TextDecoder();
    let e = u.length - 22; while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
    if (e < 0) throw new Error('not a zip file');
    const n = dv.getUint16(e + 10, true); let p = dv.getUint32(e + 16, true); const files = {};
    for (let i = 0; i < n; i++) {
      const method = dv.getUint16(p + 10, true), cs = dv.getUint32(p + 20, true), nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), lo = dv.getUint32(p + 42, true);
      const name = dec.decode(u.subarray(p + 46, p + 46 + nl));
      const ls = lo + 30 + dv.getUint16(lo + 26, true) + dv.getUint16(lo + 28, true);
      files[name] = { method, data: u.subarray(ls, ls + cs) };
      p += 46 + nl + xl + cl;
    }
    const get = async nm => { const f = files[nm]; if (!f) return null; const d = f.method === 0 ? f.data : await inflate(f.data); return dec.decode(d); };
    return { get, files };
  }
  const colIdx = ref => { const m = /^[A-Z]+/.exec(ref)[0]; let n = 0; for (const ch of m) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
  async function readXlsx(buf) {
    const z = await unzip(buf), dp = new DOMParser();
    const doc = t => dp.parseFromString(t, 'application/xml');
    const ss = [];
    const sst = await z.get('xl/sharedStrings.xml');
    if (sst) doc(sst).querySelectorAll('si').forEach(si => ss.push([...si.querySelectorAll('t')].map(t => t.textContent).join('')));
    // pehli sheet dhundo
    let path = 'xl/worksheets/sheet1.xml';
    const wb = await z.get('xl/workbook.xml'), rels = await z.get('xl/_rels/workbook.xml.rels');
    if (wb && rels) {
      const sh = doc(wb).querySelector('sheet'); const rid = sh && (sh.getAttribute('r:id') || sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id'));
      const rel = [...doc(rels).querySelectorAll('Relationship')].find(r => r.getAttribute('Id') === rid);
      if (rel) { let t = rel.getAttribute('Target'); path = t.startsWith('/') ? t.slice(1) : 'xl/' + t; }
    }
    const sx = await z.get(path); if (!sx) throw new Error('sheet not found');
    const rows = [];
    doc(sx).querySelectorAll('sheetData > row').forEach(row => {
      const r = [];
      row.querySelectorAll('c').forEach(c => {
        const t = c.getAttribute('t'), v = c.querySelector('v');
        let val = null;
        if (t === 's' && v) val = ss[+v.textContent];
        else if (t === 'inlineStr') val = [...c.querySelectorAll('t')].map(x => x.textContent).join('');
        else if (v) val = t === 'str' || t === 'b' || t === 'e' ? v.textContent : Number(v.textContent);
        r[colIdx(c.getAttribute('r'))] = val;
      });
      rows.push(r);
    });
    return rows;
  }
  function readCsv(text) {
    const rows = []; let r = [], cur = '', q = false;
    const sep = text.split('\n')[0].includes('\t') ? '\t' : ',';
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) { if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; }
      else if (ch === '"') q = true;
      else if (ch === sep) { r.push(cur); cur = ''; }
      else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; r.push(cur); rows.push(r); r = []; cur = ''; }
      else cur += ch;
    }
    if (cur || r.length) { r.push(cur); rows.push(r); }
    return rows;
  }
  async function readFile(file) {
    const buf = await file.arrayBuffer();
    if (/\.xlsx$/i.test(file.name)) return readXlsx(buf);
    if (/\.csv$|\.txt$/i.test(file.name)) return readCsv(new TextDecoder().decode(buf));
    throw new Error('Only .xlsx or .csv files are supported');
  }

  // ---------- poori workbook (saari sheets) cell-by-cell ----------
  const cellValue = (c, ss) => {
    const t = c.getAttribute('t'), v = c.querySelector('v');
    if (t === 's' && v) return ss[+v.textContent];
    if (t === 'inlineStr') return [...c.querySelectorAll('t')].map(x => x.textContent).join('');
    if (v) return t === 'str' || t === 'b' || t === 'e' ? v.textContent : Number(v.textContent);
    return null;
  };
  window.readWorkbook = async function (file) {
    if (!/\.xlsx$/i.test(file.name)) throw new Error('Please choose the .xlsx Excel file (your Model format file)');
    const z = await unzip(await file.arrayBuffer()), dp = new DOMParser();
    const doc = t => dp.parseFromString(t, 'application/xml');
    const ss = [];
    const sst = await z.get('xl/sharedStrings.xml');
    if (sst) doc(sst).querySelectorAll('si').forEach(si => ss.push([...si.querySelectorAll('t')].map(t => t.textContent).join('')));
    const wb = await z.get('xl/workbook.xml'), rels = await z.get('xl/_rels/workbook.xml.rels');
    if (!wb || !rels) throw new Error('Not a valid Excel file');
    const relMap = {}; doc(rels).querySelectorAll('Relationship').forEach(r => { relMap[r.getAttribute('Id')] = r.getAttribute('Target'); });
    const out = [];
    for (const sh of doc(wb).querySelectorAll('sheet')) {
      const rid = sh.getAttribute('r:id') || sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      let t = relMap[rid]; if (!t) continue;
      const path = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
      const xml = await z.get(path); if (!xml) continue;
      const cells = {};
      doc(xml).querySelectorAll('sheetData c').forEach(c => { const v = cellValue(c, ss); if (v !== null && v !== undefined && v !== '') cells[c.getAttribute('r')] = v; });
      out.push({ name: sh.getAttribute('name'), cells });
    }
    return out;
  };
  window.readTable = async function (file) {
    const rows = (await readFile(file)).filter(r => r && r.some(v => v !== null && v !== undefined && String(v).trim() !== ''));
    if (rows.length < 2) throw new Error('No data found below the header row');
    return rows;
  };
})();
