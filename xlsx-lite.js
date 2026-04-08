/**
 * xlsx-lite.js — zero-dependency XLSX reader/writer for browsers
 *
 * SheetJS-compatible API subset:
 *   await XLSX.read(arrayBuffer)              → workbook
 *   XLSX.write(workbook, {type:'array'})      → Uint8Array
 *   XLSX.utils.sheet_to_json(ws, opts)        → array of objects (or aoa if header:1)
 *   XLSX.utils.sheet_to_aoa(ws)               → array of arrays
 *   XLSX.utils.json_to_sheet(rows, opts)      → worksheet
 *   XLSX.utils.aoa_to_sheet(aoa, opts)        → worksheet
 *   XLSX.utils.book_new()                     → workbook
 *   XLSX.utils.book_append_sheet(wb, ws, name)
 *   XLSX.utils.encode_cell({r, c})            → 'A1'
 *   XLSX.utils.decode_cell('A1')              → {r, c}
 *   XLSX.utils.encode_range({s, e})           → 'A1:D10'
 *   XLSX.utils.decode_range('A1:D10')         → {s, e}
 *
 * Notes:
 *   - read() is async (uses DecompressionStream for deflate)
 *   - write() is sync and produces uncompressed ZIP (valid XLSX, larger files)
 *   - Merged cells: read into ws['!merges'], written back on output
 *   - No styling, formulas, charts, or named ranges
 *   - Requires modern browser (DecompressionStream, DOMParser, TextEncoder)
 */
const XLSX = (() => {
  'use strict';

  const _enc = new TextEncoder();
  const _dec = new TextDecoder();

  // ── ZIP reading ──────────────────────────────────────────────────────────

  function u16(b, o) { return b[o] | b[o + 1] << 8; }
  function u32(b, o) { return (b[o] | b[o+1]<<8 | b[o+2]<<16 | b[o+3]<<24) >>> 0; }

  async function zipRead(ab) {
    const buf = new Uint8Array(ab);
    // Find End of Central Directory record (search from end)
    let eocd = -1;
    for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65558); i--) {
      if (buf[i] === 0x50 && buf[i+1] === 0x4B && buf[i+2] === 0x05 && buf[i+3] === 0x06) {
        eocd = i; break;
      }
    }
    if (eocd === -1) throw new Error('Not a ZIP file');

    const cdCount  = u16(buf, eocd + 8);
    const cdOffset = u32(buf, eocd + 16);

    const files = {};
    let pos = cdOffset;
    for (let i = 0; i < cdCount; i++) {
      if (u32(buf, pos) !== 0x02014B50) throw new Error('Bad central directory');
      const method     = u16(buf, pos + 10);
      const compSize   = u32(buf, pos + 20);
      const fnLen      = u16(buf, pos + 28);
      const extraLen   = u16(buf, pos + 30);
      const commentLen = u16(buf, pos + 32);
      const localOff   = u32(buf, pos + 42);
      const name       = _dec.decode(buf.subarray(pos + 46, pos + 46 + fnLen));
      pos += 46 + fnLen + extraLen + commentLen;

      const lh      = localOff;
      const lfnLen  = u16(buf, lh + 26);
      const lextLen = u16(buf, lh + 28);
      const dataStart = lh + 30 + lfnLen + lextLen;
      const compData  = buf.subarray(dataStart, dataStart + compSize);

      if (method === 0) {
        files[name] = compData.slice();
      } else if (method === 8) {
        files[name] = await _inflate(compData);
      } else {
        throw new Error(`Unsupported ZIP compression method ${method} in "${name}"`);
      }
    }
    return files;
  }

  async function _inflate(data) {
    const ds = new DecompressionStream('deflate-raw');
    const writer = ds.writable.getWriter();
    const reader = ds.readable.getReader();
    writer.write(data);
    writer.close();
    const chunks = [];
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      chunks.push(value);
    }
    const total = chunks.reduce((n, c) => n + c.length, 0);
    const out = new Uint8Array(total);
    let off = 0;
    for (const c of chunks) { out.set(c, off); off += c.length; }
    return out;
  }

  // ── ZIP writing (stored / no compression) ───────────────────────────────

  // CRC-32 table
  const _CRC = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ c >>> 1 : c >>> 1;
    _CRC[n] = c;
  }
  function crc32(data) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < data.length; i++) c = _CRC[(c ^ data[i]) & 0xFF] ^ c >>> 8;
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  function zipWrite(files) {
    // files: plain object { 'path': Uint8Array }
    const entries = [];
    let localBytes = 0;

    for (const [name, raw] of Object.entries(files)) {
      const nameB = _enc.encode(name);
      const crc   = crc32(raw);
      const lh    = new Uint8Array(30 + nameB.length);
      const dv    = new DataView(lh.buffer);
      dv.setUint32(0,  0x04034B50, true);
      dv.setUint16(4,  20,         true); // version needed
      dv.setUint16(6,  0,          true); // flags
      dv.setUint16(8,  0,          true); // method: stored
      dv.setUint16(10, 0,          true); // mod time
      dv.setUint16(12, 0,          true); // mod date
      dv.setUint32(14, crc,        true);
      dv.setUint32(18, raw.length, true); // comp size
      dv.setUint32(22, raw.length, true); // uncomp size
      dv.setUint16(26, nameB.length, true);
      dv.setUint16(28, 0,          true); // extra len
      lh.set(nameB, 30);
      entries.push({ name, nameB, raw, crc, lhOff: localBytes, lh });
      localBytes += lh.length + raw.length;
    }

    // Central directory
    const cdParts = [];
    for (const e of entries) {
      const cd = new Uint8Array(46 + e.nameB.length);
      const dv = new DataView(cd.buffer);
      dv.setUint32(0,  0x02014B50,   true);
      dv.setUint16(4,  20,           true);
      dv.setUint16(6,  20,           true);
      dv.setUint16(8,  0,            true);
      dv.setUint16(10, 0,            true); // stored
      dv.setUint16(12, 0,            true);
      dv.setUint16(14, 0,            true);
      dv.setUint32(16, e.crc,        true);
      dv.setUint32(20, e.raw.length, true);
      dv.setUint32(24, e.raw.length, true);
      dv.setUint16(28, e.nameB.length, true);
      dv.setUint16(30, 0,            true); // extra
      dv.setUint16(32, 0,            true); // comment
      dv.setUint16(34, 0,            true); // disk
      dv.setUint16(36, 0,            true);
      dv.setUint32(38, 0,            true);
      dv.setUint32(42, e.lhOff,      true);
      cd.set(e.nameB, 46);
      cdParts.push(cd);
    }

    const cdSize   = cdParts.reduce((n, c) => n + c.length, 0);
    const cdOffset = localBytes;
    const eocd     = new Uint8Array(22);
    const ev       = new DataView(eocd.buffer);
    ev.setUint32(0,  0x06054B50,     true);
    ev.setUint16(4,  0,              true);
    ev.setUint16(6,  0,              true);
    ev.setUint16(8,  entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, cdSize,         true);
    ev.setUint32(16, cdOffset,       true);
    ev.setUint16(20, 0,              true);

    const out = new Uint8Array(localBytes + cdSize + 22);
    let p = 0;
    for (const e of entries) { out.set(e.lh, p); p += e.lh.length; out.set(e.raw, p); p += e.raw.length; }
    for (const cd of cdParts) { out.set(cd, p); p += cd.length; }
    out.set(eocd, p);
    return out;
  }

  // ── Cell address utilities ───────────────────────────────────────────────

  function encodeCol(c) {
    let s = ''; c++;
    while (c > 0) { s = String.fromCharCode(64 + (c % 26 || 26)) + s; c = Math.floor((c - 1) / 26); }
    return s;
  }
  function decodeCol(s) {
    let c = 0;
    for (let i = 0; i < s.length; i++) c = c * 26 + s.charCodeAt(i) - 64;
    return c - 1;
  }
  function encodeCell({ r, c }) { return encodeCol(c) + (r + 1); }
  function decodeCell(addr) {
    const m = addr.match(/^([A-Z]+)(\d+)$/);
    if (!m) throw new Error(`Invalid cell address: ${addr}`);
    return { r: +m[2] - 1, c: decodeCol(m[1]) };
  }
  function encodeRange({ s, e }) { return encodeCell(s) + ':' + encodeCell(e); }
  function decodeRange(range) {
    const [a, b] = range.split(':');
    return { s: decodeCell(a), e: decodeCell(b || a) };
  }

  // ── XML helpers ──────────────────────────────────────────────────────────

  function parseXML(bytes) {
    return new DOMParser().parseFromString(_dec.decode(bytes), 'application/xml');
  }
  function escXML(s) {
    return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
  }

  // ── XLSX reading ─────────────────────────────────────────────────────────

  async function read(buffer) {
    const ab = buffer instanceof ArrayBuffer ? buffer
      : buffer.buffer ? buffer.buffer
      : buffer;
    const files = await zipRead(ab);

    // Shared strings
    const ss = [];
    if (files['xl/sharedStrings.xml']) {
      const doc = parseXML(files['xl/sharedStrings.xml']);
      for (const si of doc.getElementsByTagName('si')) {
        let text = '';
        for (const t of si.getElementsByTagName('t')) text += t.textContent;
        ss.push(text);
      }
    }

    // Workbook: sheet names + relationship IDs
    const wbDoc   = parseXML(files['xl/workbook.xml']);
    const sheetEls = wbDoc.getElementsByTagName('sheet');
    const sheets   = [];
    for (const el of sheetEls) {
      sheets.push({
        name: el.getAttribute('name'),
        rId:  el.getAttribute('r:id') || el.getAttribute('id'),
      });
    }

    // Relationships: rId → target path
    const relMap = {};
    if (files['xl/_rels/workbook.xml.rels']) {
      const doc = parseXML(files['xl/_rels/workbook.xml.rels']);
      for (const r of doc.getElementsByTagName('Relationship')) {
        relMap[r.getAttribute('Id')] = r.getAttribute('Target');
      }
    }

    const wb = { SheetNames: [], Sheets: {} };
    for (const { name, rId } of sheets) {
      let target = relMap[rId] || '';
      // Normalize to zip-root-relative path
      if (target.startsWith('/')) target = target.slice(1);
      else if (!target.startsWith('xl/')) target = 'xl/' + target;
      const bytes = files[target];
      if (!bytes) continue;
      wb.SheetNames.push(name);
      wb.Sheets[name] = _parseWorksheet(bytes, ss);
    }
    return wb;
  }

  function _parseWorksheet(bytes, sharedStrings) {
    const doc = parseXML(bytes);
    const ws  = {};

    const dimEl = doc.getElementsByTagName('dimension')[0];
    if (dimEl) ws['!ref'] = dimEl.getAttribute('ref');

    // Merged cells
    const merges = [];
    for (const mc of doc.getElementsByTagName('mergeCell')) {
      merges.push(decodeRange(mc.getAttribute('ref')));
    }
    if (merges.length) ws['!merges'] = merges;

    // Cell data
    let minR = Infinity, maxR = -Infinity, minC = Infinity, maxC = -Infinity;
    for (const rowEl of doc.getElementsByTagName('row')) {
      for (const cEl of rowEl.getElementsByTagName('c')) {
        const addr = cEl.getAttribute('r');
        if (!addr) continue;
        const { r, c } = decodeCell(addr);
        const t   = cEl.getAttribute('t') || 'n';
        const vEl = cEl.getElementsByTagName('v')[0];
        const raw = vEl ? vEl.textContent : null;

        let v, ct;
        if (t === 's') {
          v = sharedStrings[parseInt(raw, 10)] ?? ''; ct = 's';
        } else if (t === 'str') {
          v = raw ?? ''; ct = 's';
        } else if (t === 'inlineStr') {
          const isEl = cEl.getElementsByTagName('is')[0];
          v = isEl ? isEl.textContent : ''; ct = 's';
        } else if (t === 'b') {
          v = raw === '1'; ct = 'b';
        } else if (t === 'e') {
          v = raw; ct = 'e';
        } else {
          if (raw === null) continue;
          v = parseFloat(raw); ct = 'n';
        }

        ws[addr] = { v, t: ct };
        if (r < minR) minR = r; if (r > maxR) maxR = r;
        if (c < minC) minC = c; if (c > maxC) maxC = c;
      }
    }

    if (!ws['!ref'] && maxR >= 0) {
      ws['!ref'] = encodeRange({ s: { r: minR, c: minC }, e: { r: maxR, c: maxC } });
    }
    return ws;
  }

  // ── XLSX writing ─────────────────────────────────────────────────────────

  function write(wb, opts = {}) {
    const type = opts.type || 'array';
    const zip  = zipWrite(_buildXLSX(wb));
    if (type === 'array')  return zip;
    if (type === 'buffer') return zip.buffer;
    if (type === 'base64') {
      let s = '';
      for (let i = 0; i < zip.length; i++) s += String.fromCharCode(zip[i]);
      return btoa(s);
    }
    return zip;
  }

  function _buildXLSX(wb) {
    const files = {};
    const ssArr = [];
    const ssMap = new Map();

    function strIdx(s) {
      const key = String(s);
      if (!ssMap.has(key)) { ssMap.set(key, ssArr.length); ssArr.push(key); }
      return ssMap.get(key);
    }

    // Build worksheet XMLs (populates ssArr via strIdx)
    const wsXMLs = wb.SheetNames.map(n => _buildWorksheet(wb.Sheets[n], strIdx));
    const hasSST = ssArr.length > 0;
    const n      = wb.SheetNames.length;

    // [Content_Types].xml
    files['[Content_Types].xml'] = _enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
      (hasSST ? `<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>` : '') +
      wb.SheetNames.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') +
      `</Types>`
    );

    // _rels/.rels
    files['_rels/.rels'] = _enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
      `</Relationships>`
    );

    // xl/workbook.xml
    files['xl/workbook.xml'] = _enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
      `<sheets>` +
      wb.SheetNames.map((nm, i) => `<sheet name="${escXML(nm)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('') +
      `</sheets></workbook>`
    );

    // xl/_rels/workbook.xml.rels
    files['xl/_rels/workbook.xml.rels'] = _enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      wb.SheetNames.map((_, i) => `<Relationship Id="rId${i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('') +
      `<Relationship Id="rId${n+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
      (hasSST ? `<Relationship Id="rId${n+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>` : '') +
      `</Relationships>`
    );

    // xl/styles.xml (minimal valid stylesheet)
    files['xl/styles.xml'] = _enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      `<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
      `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
      `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
      `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
      `<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>` +
      `</styleSheet>`
    );

    // xl/sharedStrings.xml
    if (hasSST) {
      files['xl/sharedStrings.xml'] = _enc.encode(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${ssArr.length}" uniqueCount="${ssArr.length}">` +
        ssArr.map(s => `<si><t xml:space="preserve">${escXML(s)}</t></si>`).join('') +
        `</sst>`
      );
    }

    // xl/worksheets/sheetN.xml
    wb.SheetNames.forEach((_, i) => { files[`xl/worksheets/sheet${i+1}.xml`] = wsXMLs[i]; });

    return files;
  }

  function _buildWorksheet(ws, strIdx) {
    if (!ws) {
      return _enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>`);
    }
    const ref    = ws['!ref'] || '';
    const merges = ws['!merges'] || [];
    let rowsXML  = '';

    if (ref) {
      const { s, e } = decodeRange(ref);
      for (let r = s.r; r <= e.r; r++) {
        let rowCells = '';
        for (let c = s.c; c <= e.c; c++) {
          const addr = encodeCell({ r, c });
          const cell = ws[addr];
          if (!cell || cell.v == null) continue;
          rowCells += _buildCell(addr, cell, strIdx);
        }
        if (rowCells) rowsXML += `<row r="${r + 1}">${rowCells}</row>`;
      }
    }

    const mergesXML = merges.length
      ? `<mergeCells count="${merges.length}">${merges.map(m => `<mergeCell ref="${encodeRange(m)}"/>`).join('')}</mergeCells>`
      : '';

    return _enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      (ref ? `<dimension ref="${ref}"/>` : '') +
      `<sheetData>${rowsXML}</sheetData>` +
      mergesXML +
      `</worksheet>`
    );
  }

  function _buildCell(addr, { v, t }, strIdx) {
    const typ = t || (typeof v === 'string' ? 's' : typeof v === 'boolean' ? 'b' : 'n');
    if (typ === 's' || typeof v === 'string') {
      return `<c r="${addr}" t="s"><v>${strIdx(v)}</v></c>`;
    }
    if (typ === 'b' || typeof v === 'boolean') {
      return `<c r="${addr}" t="b"><v>${v ? 1 : 0}</v></c>`;
    }
    if (v instanceof Date) {
      const serial = (v - new Date(Date.UTC(1899, 11, 30))) / 86400000;
      return `<c r="${addr}"><v>${serial}</v></c>`;
    }
    // number / fallback
    return `<c r="${addr}"><v>${escXML(String(v))}</v></c>`;
  }

  // ── utils ─────────────────────────────────────────────────────────────────

  function sheet_to_aoa(ws) {
    if (!ws || !ws['!ref']) return [];
    const { s, e } = decodeRange(ws['!ref']);
    const rows = [];
    for (let r = s.r; r <= e.r; r++) {
      const row = [];
      for (let c = s.c; c <= e.c; c++) {
        const cell = ws[encodeCell({ r, c })];
        row.push(cell ? cell.v : undefined);
      }
      rows.push(row);
    }
    return rows;
  }

  function sheet_to_json(ws, opts = {}) {
    const aoa = sheet_to_aoa(ws);
    if (!aoa.length) return [];
    if (opts.header === 1) return aoa;
    const headers = aoa[0].map((h, i) => h != null ? String(h) : `__EMPTY_${i}`);
    return aoa.slice(1).map(row => {
      const obj = {};
      headers.forEach((h, i) => { if (row[i] !== undefined) obj[h] = row[i]; });
      return obj;
    });
  }

  function aoa_to_sheet(aoa, opts = {}) {
    const ws = {};
    const rOff = (opts.origin && typeof opts.origin === 'string')
      ? decodeCell(opts.origin).r
      : (opts.origin || 0);
    let maxR = rOff, maxC = 0;
    for (let r = 0; r < aoa.length; r++) {
      const row = aoa[r];
      if (!Array.isArray(row)) continue;
      for (let c = 0; c < row.length; c++) {
        const v = row[c];
        if (v == null) continue;
        const addr = encodeCell({ r: r + rOff, c });
        let t = typeof v === 'string' ? 's' : typeof v === 'boolean' ? 'b' : v instanceof Date ? 'd' : 'n';
        ws[addr] = { v, t };
        if (r + rOff > maxR) maxR = r + rOff;
        if (c > maxC) maxC = c;
      }
    }
    if (aoa.length) ws['!ref'] = encodeRange({ s: { r: rOff, c: 0 }, e: { r: maxR, c: maxC } });
    return ws;
  }

  function json_to_sheet(rows, opts = {}) {
    if (!rows.length) return {};
    const header = opts.header || Object.keys(rows[0]);
    return aoa_to_sheet([header, ...rows.map(row => header.map(h => row[h]))], opts);
  }

  function book_new() { return { SheetNames: [], Sheets: {} }; }

  function book_append_sheet(wb, ws, name) {
    name = name || `Sheet${wb.SheetNames.length + 1}`;
    if (wb.SheetNames.includes(name)) throw new Error(`Sheet "${name}" already exists`);
    wb.SheetNames.push(name);
    wb.Sheets[name] = ws;
  }

  return {
    read,
    write,
    utils: {
      sheet_to_aoa,
      sheet_to_json,
      aoa_to_sheet,
      json_to_sheet,
      book_new,
      book_append_sheet,
      encode_cell:  encodeCell,
      decode_cell:  decodeCell,
      encode_range: encodeRange,
      decode_range: decodeRange,
    },
  };
})();

if (typeof module !== 'undefined') module.exports = XLSX;
