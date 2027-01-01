// Rules for entries, and the Excel file maker. No screen or storage code here.
(function (root) {
  'use strict';

  // The event types, and the column each one has in the log. Headings match the original log exactly.
  const TYPES = [
    { name: 'Tonic Clonic', col: 'E' },
    { name: 'Focal Right', col: 'F' },
    { name: 'Focal Left', col: 'G' },
    { name: 'Tonic', col: 'H' },
    { name: 'Epileptic Spasm (Startle)', col: 'I' },
    { name: 'Spasm Clusters', col: 'K' }
  ];
  const TYPE_NAMES = TYPES.map((t) => t.name);
  // Wording used by the first version of the app.
  const OLD_NAMES = { 'Left focal': 'Focal Left', 'Tonic-clonic': 'Tonic Clonic' };

  const HEADINGS = ['Date', 'Time', 'Duration', 'Intensity (1-3)        (Lo - Hi)', 'Tonic Clonic', 'Focal Right', 'Focal Left', 'Tonic',
    'Epileptic Spasm (Startle)', 'Observed Cause (if any)', 'Spasm Clusters', 'VNS used (Y/N)', 'VNS effective (Y/N)', 'Min Until VNS',
    'Minutes after VNS started until stopped', 'Absence', 'Aura/Blinking Clusters', 'Comments'];
  const WIDTHS = [12.8, 10.4, 9.5, 22.8, 12.5, 11.3, 10.3, 7.3, 22.5, 21.8, 15.4, 8.3, 8.3, 8.3, 8.3, 8.6, 11.4, 25.2];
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
  // anyType: accept a type with no column (an old event, which the user is asked to correct before sending).
  function problems(e, anyType) {
    const p = {};
    if (!validDate(e.date)) p.date = 'Enter the date.';
    if (!validTime(e.time)) p.time = 'Enter the time.';
    if (anyType ? typeof e.type !== 'string' || !e.type.trim() : !TYPE_NAMES.includes(e.type)) p.type = 'Choose the type of event.';
    if (![1, 2, 3].includes(e.intensity)) p.intensity = 'Choose 1, 2 or 3.';
    if (!(typeof e.duration === 'number' && e.duration > 0 && e.duration < 1e6)) p.duration = 'Enter how long it lasted, as a number above 0.';
    if (e.unit !== 'minutes' && e.unit !== 'seconds') p.unit = 'Choose minutes or seconds.';
    if (typeof e.cause !== 'string' || e.cause.length > MAX_COMMENT) p.cause = 'This is too long.';
    if (!['', 'Y', 'N'].includes(e.vnsUsed)) p.vnsUsed = 'Choose Blank, Yes or No.';
    if (!['', 'Y', 'N'].includes(e.vnsEffective)) p.vnsEffective = 'Choose Blank, Yes or No.';
    const minutes = (v) => v === null || (typeof v === 'number' && v >= 0 && v < 1e6);
    if (!minutes(e.vnsBefore)) p.vnsBefore = 'Enter a number of minutes, or leave it blank.';
    if (!minutes(e.vnsAfter)) p.vnsAfter = 'Enter a number of minutes, or leave it blank.';
    if (typeof e.comments !== 'string' || e.comments.length > MAX_COMMENT) p.comments = 'Comments are too long.';
    return p;
  }

  // Fills in anything an event saved by an older version doesn't have.
  function upgrade(e) {
    return { cause: '', vnsUsed: '', vnsEffective: '', vnsBefore: null, vnsAfter: null, sentAs: null, ...e, type: OLD_NAMES[e.type] || e.type };
  }

  function byTime(a, b) {
    const x = a.date + a.time, y = b.date + b.time;
    return x < y ? -1 : x > y ? 1 : a.createdAt - b.createdAt;
  }

  function addDays(s, n) {
    const [y, m, d] = s.split('-').map(Number);
    return new Date(Date.UTC(y, m - 1, d + n)).toISOString().slice(0, 10);
  }

  // Works out what the next "new events" file holds.
  // state.logStart: first day that may get a "None" row (null until the user says how far the log is filled in)
  // state.noneSent: days already sent as "None"; state.removals: sent rows whose event was deleted since
  function plan(entries, state, today) {
    const sorted = [...entries].sort(byTime);
    // First of a type on a day is 1, the second is 2, and so on. Counted over every event, sent or not.
    const counts = {}, numbers = new Map();
    for (const e of sorted) {
      const k = e.date + '|' + e.type;
      counts[k] = (counts[k] || 0) + 1;
      numbers.set(e.id, counts[k]);
    }
    const busy = new Set(entries.map((e) => e.date));
    // Only days that are completely over, so "None" can't turn out wrong later the same day.
    const none = [];
    if (state.logStart) for (let d = state.logStart; d < today; d = addDays(d, 1)) if (!busy.has(d)) none.push(d);
    const already = new Set(state.noneSent);
    const newNone = none.filter((d) => !already.has(d));
    const fresh = sorted.filter((e) => !e.sentAs || e.sentAs.version !== e.version);

    const fixes = [];
    const fix = (r, what) => fixes.push({ date: r.date, time: r.time, type: r.type, what });
    for (const r of state.removals) fix(r, 'Delete this row. The event was deleted in the app.');
    for (const d of state.noneSent) if (busy.has(d)) fix({ date: d, time: 'None', type: '' }, 'Delete this "None" row. An event was added for this day.');
    for (const e of sorted) {
      if (!e.sentAs) continue;
      if (e.sentAs.version !== e.version) fix(e.sentAs, 'Delete this row. The corrected version is on the Log tab.');
      else if (e.sentAs.number !== numbers.get(e.id)) fix(e.sentAs, 'Change the number from ' + e.sentAs.number + ' to ' + numbers.get(e.id) + '.');
    }
    fixes.sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0));
    return { numbers, none, newNone, fresh, fixes, noColumn: entries.filter((e) => !TYPE_NAMES.includes(e.type)) };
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

  // entries and noneDates become rows on the Log tab; fixes, if any, go on a second tab.
  function makeXlsx(entries, numbers, noneDates, fixes) {
    const all = [...entries.map((e) => ({ date: e.date, time: e.time, createdAt: e.createdAt, e })), ...noneDates.map((d) => ({ date: d, time: '', createdAt: 0 }))].sort(byTime);
    const text = (ref, v, s) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
    const num = (ref, v, s) => `<c r="${ref}" s="${s}"><v>${v}</v></c>`;
    const letters = 'ABCDEFGHIJKLMNOPQR';
    const row = (r, cells) => `<row r="${r}">${cells.join('')}</row>`;
    const rows = [row(1, HEADINGS.map((h, i) => text(letters[i] + 1, h, 1)))];
    all.forEach(({ date, e }, i) => {
      const r = i + 2, cells = { A: num('A' + r, dateSerial(date), 2) };
      const put = (c, v) => { if (v !== '' && v !== null) cells[c] = typeof v === 'number' ? num(c + r, v, 0) : text(c + r, v, 0); };
      if (!e) put('B', 'None');
      else {
        cells.B = num('B' + r, timeFraction(e.time), 3);
        put('C', e.duration + (e.unit === 'minutes' ? ' min' : ' sec'));
        put('D', e.intensity);
        put((TYPES.find((t) => t.name === e.type) || {}).col, numbers.get(e.id));
        put('J', e.cause);
        put('L', e.vnsUsed); put('M', e.vnsEffective); put('N', e.vnsBefore); put('O', e.vnsAfter);
        put('R', e.comments);
      }
      rows.push(row(r, [...letters].filter((c) => cells[c]).map((c) => cells[c])));
    });
    const fixRows = [row(1, ['Date', 'Time', 'Event type', 'What to do in your log'].map((h, i) => text(letters[i] + 1, h, 1)))];
    fixes.forEach((f, i) => {
      const r = i + 2;
      fixRows.push(row(r, [num('A' + r, dateSerial(f.date), 2), /^\d/.test(f.time) ? num('B' + r, timeFraction(f.time), 3) : text('B' + r, f.time, 0), text('C' + r, f.type, 0), text('D' + r, f.what, 4)]));
    });
    const tabs = [{ name: 'Log', rows, widths: WIDTHS }];
    if (fixes.length) tabs.push({ name: 'Fix old rows', rows: fixRows, widths: [12, 11, 28, 60] });
    const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
    const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const pkg = 'http://schemas.openxmlformats.org/package/2006';
    const ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
    return zip([
      ['[Content_Types].xml', `${head}<Types xmlns="${pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}.sheet.main+xml"/>${tabs.map((x, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${ct}.worksheet+xml"/>`).join('')}<Override PartName="/xl/styles.xml" ContentType="${ct}.styles+xml"/></Types>`],
      ['_rels/.rels', `${head}<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
      ['xl/workbook.xml', `${head}<workbook xmlns="${main}" xmlns:r="${rel}"><sheets>${tabs.map((x, i) => `<sheet name="${x.name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`],
      ['xl/_rels/workbook.xml.rels', `${head}<Relationships xmlns="${pkg}/relationships">${tabs.map((x, i) => `<Relationship Id="rId${i + 1}" Type="${rel}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId9" Type="${rel}/styles" Target="styles.xml"/></Relationships>`],
      ['xl/styles.xml', `${head}<styleSheet xmlns="${main}"><fonts count="2"><font><sz val="11"/><name val="Aptos Narrow"/></font><font><b/><sz val="11"/><name val="Aptos Narrow"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center"/></xf><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="center"/></xf><xf numFmtId="18" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="center"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`],
      ...tabs.map((x, i) => [`xl/worksheets/sheet${i + 1}.xml`, `${head}<worksheet xmlns="${main}"><sheetViews><sheetView ${i ? '' : 'tabSelected="1" '}workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${x.widths.map((w, k) => `<col min="${k + 1}" max="${k + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${x.rows.join('')}</sheetData></worksheet>`])
    ]);
  }

  root.SeizureLogic = { TYPE_NAMES, HEADINGS, MAX_COMMENT, parseDuration, validDate, problems, upgrade, addDays, plan, byTime, makeXlsx };
})(typeof window === 'undefined' ? globalThis : window);
