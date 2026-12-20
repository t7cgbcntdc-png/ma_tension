/* Petit générateur de fichiers Excel (.xlsx) sans dépendance externe.
   Un .xlsx est une archive ZIP de fichiers XML : on la construit ici sans compression. */
(function (global) {
  const enc = new TextEncoder();

  const CRC_TABLE = (() => {
    const t = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(u) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < u.length; i++) c = CRC_TABLE[(c ^ u[i]) & 255] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  // Archive ZIP « stockée » (sans compression) : files = [{name, text}]
  function zipStore(files) {
    const local = [], central = [];
    let offset = 0, centralSize = 0;
    const DOS_DATE = (0 << 9) | (1 << 5) | 1; // 1er janvier 1980
    for (const f of files) {
      const name = enc.encode(f.name), data = enc.encode(f.text), crc = crc32(data);
      const h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0, true);
      h.setUint16(8, 0, true); h.setUint16(10, 0, true); h.setUint16(12, DOS_DATE, true);
      h.setUint32(14, crc, true); h.setUint32(18, data.length, true); h.setUint32(22, data.length, true);
      h.setUint16(26, name.length, true); h.setUint16(28, 0, true);
      local.push(new Uint8Array(h.buffer), name, data);

      const c = new DataView(new ArrayBuffer(46));
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true);
      c.setUint16(8, 0, true); c.setUint16(10, 0, true); c.setUint16(12, 0, true); c.setUint16(14, DOS_DATE, true);
      c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, data.length, true);
      c.setUint16(28, name.length, true); c.setUint16(30, 0, true); c.setUint16(32, 0, true);
      c.setUint16(34, 0, true); c.setUint16(36, 0, true); c.setUint32(38, 0, true); c.setUint32(42, offset, true);
      central.push(new Uint8Array(c.buffer), name);

      offset += 30 + name.length + data.length;
      centralSize += 46 + name.length;
    }
    const e = new DataView(new ArrayBuffer(22));
    e.setUint32(0, 0x06054b50, true); e.setUint16(4, 0, true); e.setUint16(6, 0, true);
    e.setUint16(8, files.length, true); e.setUint16(10, files.length, true);
    e.setUint32(12, centralSize, true); e.setUint32(16, offset, true); e.setUint16(20, 0, true);
    return [...local, ...central, new Uint8Array(e.buffer)];
  }

  const xmlEsc = s => String(s ?? '')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  const colName = i => String.fromCharCode(65 + i);

  // Date JavaScript (ms) -> numéro de série Excel, à l'heure locale
  function excelSerial(t) {
    const d = new Date(t);
    return (t - d.getTimezoneOffset() * 60000) / 864e5 + 25569;
  }

  /* columns = [{title, width}] ; rows = tableau de tableaux.
     Une cellule peut être : nombre, texte, null, ou {date: ms} / {time: ms}. */
  function buildXlsx(sheetName, columns, rows) {
    const cell = (v, r, c) => {
      const ref = colName(c) + r;
      if (v === null || v === undefined || v === '') return '';
      if (typeof v === 'number' && isFinite(v)) return `<c r="${ref}"><v>${v}</v></c>`;
      if (v && typeof v === 'object' && 'date' in v) return `<c r="${ref}" s="2"><v>${Math.floor(excelSerial(v.date))}</v></c>`;
      if (v && typeof v === 'object' && 'time' in v) { const s = excelSerial(v.time); return `<c r="${ref}" s="3"><v>${(s - Math.floor(s)).toFixed(8)}</v></c>`; }
      return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
    };
    const head = `<row r="1">${columns.map((c, i) => `<c r="${colName(i)}1" t="inlineStr" s="1"><is><t>${xmlEsc(c.title)}</t></is></c>`).join('')}</row>`;
    const body = rows.map((row, ri) => `<row r="${ri + 2}">${row.map((v, ci) => cell(v, ri + 2, ci)).join('')}</row>`).join('');
    const cols = `<cols>${columns.map((c, i) => `<col min="${i + 1}" max="${i + 1}" width="${c.width || 12}" customWidth="1"/>`).join('')}</cols>`;
    const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';

    const files = [
      { name: '[Content_Types].xml', text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>` },
      { name: '_rels/.rels', text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PR}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
      { name: 'xl/workbook.xml', text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="${NS}" xmlns:r="${RNS}"><sheets><sheet name="${xmlEsc(sheetName)}" sheetId="1" r:id="rId1"/></sheets></workbook>` },
      { name: 'xl/_rels/workbook.xml.rels', text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PR}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` },
      { name: 'xl/styles.xml', text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="${NS}"><numFmts count="2"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="hh:mm"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>` },
      { name: 'xl/worksheets/sheet1.xml', text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="${NS}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>${cols}<sheetData>${head}${body}</sheetData></worksheet>` }
    ];
    return zipStore(files);
  }

  /* ---------- Lecture d'un fichier Excel (.xlsx) ---------- */

  async function inflateRaw(bytes) {
    if (typeof DecompressionStream === 'undefined') throw new Error('decompress');
    const ds = new DecompressionStream('deflate-raw');
    const out = new Response(new Blob([bytes]).stream().pipeThrough(ds));
    return new Uint8Array(await out.arrayBuffer());
  }

  // Renvoie {nom: Uint8Array} pour les fichiers d'une archive ZIP
  async function unzip(buf, wanted) {
    const u = new Uint8Array(buf), v = new DataView(buf);
    let eocd = -1;
    for (let i = u.length - 22; i >= Math.max(0, u.length - 66000); i--) if (v.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    if (eocd < 0) throw new Error('zip');
    const n = v.getUint16(eocd + 10, true);
    let p = v.getUint32(eocd + 16, true);
    const dec = new TextDecoder(), files = {};
    for (let k = 0; k < n; k++) {
      if (v.getUint32(p, true) !== 0x02014b50) throw new Error('zip');
      const method = v.getUint16(p + 10, true), csize = v.getUint32(p + 20, true);
      const nl = v.getUint16(p + 28, true), el = v.getUint16(p + 30, true), cl = v.getUint16(p + 32, true);
      const off = v.getUint32(p + 42, true);
      const name = dec.decode(u.subarray(p + 46, p + 46 + nl));
      p += 46 + nl + el + cl;
      if (wanted && !wanted(name)) continue;
      const start = off + 30 + v.getUint16(off + 26, true) + v.getUint16(off + 28, true);
      const raw = u.subarray(start, start + csize);
      files[name] = method === 0 ? raw : method === 8 ? await inflateRaw(raw) : null;
    }
    return files;
  }

  const colIndex = ref => { const m = /^([A-Z]+)/.exec(ref || ''); let n = 0; if (!m) return -1; for (const ch of m[1]) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };

  // Renvoie toutes les feuilles : [{name, rows}] ; rows = tableau de tableaux (nombres ou textes)
  async function readXlsxSheets(buf) {
    const files = await unzip(buf, n => /^xl\/(workbook\.xml|_rels\/workbook\.xml\.rels|sharedStrings\.xml|worksheets\/[^/]+\.xml)$/.test(n));
    const dec = new TextDecoder(), parse = s => new DOMParser().parseFromString(s, 'application/xml');
    const txt = n => files[n] ? dec.decode(files[n]) : null;
    const byTag = (node, tag) => Array.from(node.getElementsByTagNameNS('*', tag));

    const sheets = [];
    const wb = txt('xl/workbook.xml'), rels = txt('xl/_rels/workbook.xml.rels');
    if (wb && rels) {
      const relList = byTag(parse(rels), 'Relationship');
      for (const sh of byTag(parse(wb), 'sheet')) {
        const rid = sh.getAttribute('r:id') || sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
        const rel = relList.find(r => r.getAttribute('Id') === rid);
        if (!rel) continue;
        const t = rel.getAttribute('Target');
        const path = t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
        if (files[path]) sheets.push({ name: sh.getAttribute('name') || '', path });
      }
    }
    if (!sheets.length) for (const n of Object.keys(files).filter(n => n.startsWith('xl/worksheets/')).sort()) sheets.push({ name: n.split('/').pop().replace('.xml', ''), path: n });
    if (!sheets.length) throw new Error('sheet');

    const shared = [];
    const sst = txt('xl/sharedStrings.xml');
    if (sst) for (const si of byTag(parse(sst), 'si')) shared.push(byTag(si, 't').map(t => t.textContent).join(''));

    const readRows = sheetPath => {
    const rows = [];
    for (const row of byTag(parse(txt(sheetPath)), 'row')) {
      const r = [];
      let auto = 0;
      for (const c of byTag(row, 'c')) {
        const ref = c.getAttribute('r'), ci = ref ? colIndex(ref) : auto;
        auto = ci + 1;
        const t = c.getAttribute('t'), vEl = byTag(c, 'v')[0];
        let val = null;
        if (t === 's') val = vEl ? shared[+vEl.textContent] ?? '' : '';
        else if (t === 'inlineStr') val = byTag(c, 't').map(x => x.textContent).join('');
        else if (t === 'str' || t === 'e') val = vEl ? vEl.textContent : '';
        else if (t === 'b') val = vEl ? vEl.textContent : '';
        else if (vEl) val = Number(vEl.textContent);
        r[ci] = val;
      }
      rows.push(r);
    }
    return rows;
    };
    return sheets.map(sh => ({ name: sh.name, rows: readRows(sh.path) }));
  }

  // Lecture d'un CSV (séparateur ; , ou tabulation)
  function readCsv(text) {
    text = text.replace(/^\uFEFF/, '');
    const firstLine = text.split(/\r?\n/)[0] || '';
    const sep = [';', '\t', ','].map(s => [s, firstLine.split(s).length]).sort((a, b) => b[1] - a[1])[0][0];
    const rows = []; let row = [], cur = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) { if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; }
      else if (ch === '"') q = true;
      else if (ch === sep) { row.push(cur); cur = ''; }
      else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(cur); rows.push(row); row = []; cur = ''; }
      else cur += ch;
    }
    if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
    return rows;
  }

  global.buildXlsx = buildXlsx;
  global.readXlsxSheets = readXlsxSheets;
  global.readCsv = readCsv;
})(typeof window !== 'undefined' ? window : globalThis);
