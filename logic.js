// Rules for entries, and the Excel file maker. No screen or storage code here.
(function (root) {
  'use strict';

  // The starting drop-down list. It can also be changed inside the app (Settings).
  const DEFAULT_TYPES = ['Left focal', 'Tonic', 'Tonic-clonic', 'Myoclonic'];

  const COLUMNS = ['Date', 'Time', 'Event type', 'Intensity', 'Duration', 'Duration unit', 'Comments'];
  const MAX_COMMENT = 5000;

  function validDate(s) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || '');
    if (!m || +m[1] < 1901) return false;
    const d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
    return d.getUTCMonth() === +m[2] - 1 && d.getUTCDate() === +m[3];
  }
  function validTime(s) { return /^([01]\d|2[0-3]):[0-5]\d$/.test(s || ''); }

  function parseDuration(s) {
    const t = String(s == null ? '' : s).trim().replace(',', '.');
    if (!/^(\d+(\.\d*)?|\.\d+)$/.test(t)) return NaN;
    return Number(t);
  }

  // Returns { field: message } for each problem; empty when the entry is fine.
  function problems(e) {
    const p = {};
    if (!validDate(e.date)) p.date = 'Enter the date.';
    if (!validTime(e.time)) p.time = 'Enter the time.';
    if (typeof e.type !== 'string' || !e.type.trim()) p.type = 'Choose the type of event.';
    if (![1, 2, 3].includes(e.intensity)) p.intensity = 'Choose 1, 2 or 3.';
    if (!(typeof e.duration === 'number' && e.duration > 0 && e.duration < 1e6)) p.duration = 'Enter how long it lasted, as a number above 0.';
    if (e.unit !== 'minutes' && e.unit !== 'seconds') p.unit = 'Choose minutes or seconds.';
    if (typeof e.comments !== 'string' || e.comments.length > MAX_COMMENT) p.comments = 'Comments are too long.';
    return p;
  }

  function byTime(a, b) {
    const x = a.date + a.time, y = b.date + b.time;
    return x < y ? -1 : x > y ? 1 : a.createdAt - b.createdAt;
  }

  // ---- Excel file ----
  const enc = new TextEncoder();
  function esc(s) {
    return String(s)
      .replace(/\r\n?/g, '\n')
      // eslint-disable-next-line no-control-regex
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
      // Excel reads _x0041_ as a code for a letter; protect text that looks like that.
      .replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function dateSerial(s) {
    const [y, m, d] = s.split('-').map(Number);
    return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  }
  function timeFraction(s) {
    const [h, m] = s.split(':').map(Number);
    return (h * 60 + m) / 1440;
  }

  const crcTable = (() => {
    const t = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(b) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < b.length; i++) c = crcTable[(c ^ b[i]) & 255] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  // An .xlsx is a zip of small text files. This makes a plain, uncompressed zip.
  function zip(files) {
    const parts = [], central = [];
    let offset = 0, centralSize = 0;
    for (const [name, text] of files) {
      const n = enc.encode(name), data = enc.encode(text), crc = crc32(data);
      const common = [[20, 2], [0x0800, 2], [0, 2], [0, 2], [0x21, 2], [crc, 4], [data.length, 4], [data.length, 4], [n.length, 2], [0, 2]];
      const local = bytes([[0x04034b50, 4], ...common]);
      parts.push(local, n, data);
      const c = bytes([[0x02014b50, 4], [20, 2], ...common, [0, 2], [0, 2], [0, 2], [0, 4], [offset, 4]]);
      central.push(c, n);
      centralSize += c.length + n.length;
      offset += local.length + n.length + data.length;
    }
    const end = bytes([[0x06054b50, 4], [0, 2], [0, 2], [files.length, 2], [files.length, 2], [centralSize, 4], [offset, 4], [0, 2]]);
    const all = [...parts, ...central, end];
    const out = new Uint8Array(all.reduce((s, a) => s + a.length, 0));
    let at = 0;
    for (const a of all) { out.set(a, at); at += a.length; }
    return out;
  }
  function bytes(fields) {
    const out = [];
    for (const [v, size] of fields) for (let i = 0; i < size; i++) out.push(Math.floor(v / 2 ** (8 * i)) & 255);
    return Uint8Array.from(out);
  }

  function makeXlsx(entries) {
    const text = (ref, v, s) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
    const num = (ref, v, s) => `<c r="${ref}" s="${s}"><v>${v}</v></c>`;
    const rows = ['<row r="1">' + COLUMNS.map((c, i) => text('ABCDEFG'[i] + 1, c, 1)).join('') + '</row>'];
    [...entries].sort(byTime).forEach((e, i) => {
      const r = i + 2;
      rows.push(`<row r="${r}">` + num('A' + r, dateSerial(e.date), 2) + num('B' + r, timeFraction(e.time), 3) +
        text('C' + r, e.type, 0) + num('D' + r, e.intensity, 0) + num('E' + r, e.duration, 0) + text('F' + r, e.unit, 0) +
        (e.comments ? text('G' + r, e.comments, 4) : '') + '</row>');
    });
    const last = entries.length + 1;
    const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
    const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const pkg = 'http://schemas.openxmlformats.org/package/2006';
    const ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
    const widths = [12, 11, 28, 10, 10, 14, 60];
    return zip([
      ['[Content_Types].xml', `${head}<Types xmlns="${pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${ct}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${ct}.styles+xml"/></Types>`],
      ['_rels/.rels', `${head}<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
      ['xl/workbook.xml', `${head}<workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="Seizure Log" sheetId="1" r:id="rId1"/></sheets></workbook>`],
      ['xl/_rels/workbook.xml.rels', `${head}<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`],
      ['xl/styles.xml', `${head}<styleSheet xmlns="${main}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="18" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf></cellXfs></styleSheet>`],
      ['xl/worksheets/sheet1.xml', `${head}<worksheet xmlns="${main}"><dimension ref="A1:G${last}"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${rows.join('')}</sheetData><autoFilter ref="A1:G${last}"/></worksheet>`]
    ]);
  }

  root.SeizureLogic = { DEFAULT_TYPES, COLUMNS, MAX_COMMENT, parseDuration, problems, byTime, makeXlsx };
})(typeof window === 'undefined' ? globalThis : window);
