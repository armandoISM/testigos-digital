// Lector y escritor mínimos de archivos .xlsx (sin dependencias aparte de JSZip).
/* global JSZip */

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function parseXml(text) {
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('El archivo de Excel parece dañado.');
  return doc;
}

function els(node, name) { return Array.from(node.getElementsByTagNameNS(NS_MAIN, name)); }

function colIndex(ref) {
  const m = /^([A-Z]+)/.exec(ref || '');
  if (!m) return -1;
  let n = 0;
  for (const ch of m[1]) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

const DATE_IDS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 30, 36, 45, 46, 47, 50, 57]);

function serialToISO(serial) {
  const ms = Math.round((Number(serial) - 25569) * 86400 * 1000);
  const d = new Date(ms);
  return d.toISOString().slice(0, 10);
}

/** Devuelve [{ name, rows: [[valor, ...], ...] }]. Las fechas salen como 'AAAA-MM-DD'. */
export async function readXlsx(arrayBuffer) {
  let zip;
  try { zip = await JSZip.loadAsync(arrayBuffer); } catch { throw new Error('No es un archivo de Excel (.xlsx) válido.'); }
  const wbFile = zip.file('xl/workbook.xml');
  if (!wbFile) throw new Error('No es un archivo de Excel (.xlsx) válido.');
  const wb = parseXml(await wbFile.async('text'));
  const rels = parseXml(await zip.file('xl/_rels/workbook.xml.rels').async('text'));
  const relMap = {};
  Array.from(rels.getElementsByTagName('Relationship')).forEach((r) => { relMap[r.getAttribute('Id')] = r.getAttribute('Target'); });

  const shared = [];
  const ssFile = zip.file('xl/sharedStrings.xml');
  if (ssFile) {
    const ss = parseXml(await ssFile.async('text'));
    els(ss, 'si').forEach((si) => { shared.push(els(si, 't').map((t) => t.textContent).join('')); });
  }

  const dateStyles = new Set();
  const stFile = zip.file('xl/styles.xml');
  if (stFile) {
    const st = parseXml(await stFile.async('text'));
    const custom = {};
    els(st, 'numFmt').forEach((f) => { custom[f.getAttribute('numFmtId')] = f.getAttribute('formatCode') || ''; });
    const cellXfs = els(st, 'cellXfs')[0];
    if (cellXfs) {
      els(cellXfs, 'xf').forEach((xf, i) => {
        const id = Number(xf.getAttribute('numFmtId'));
        const code = custom[id];
        const isDate = DATE_IDS.has(id) || (code && /[dmy]/i.test(code.replace(/\[[^\]]*\]|"[^"]*"/g, '')) && !/^[#0.,%\s]*$/.test(code));
        if (isDate) dateStyles.add(i);
      });
    }
  }

  const sheets = [];
  for (const s of els(wb, 'sheet')) {
    const rid = s.getAttributeNS(NS_REL, 'id');
    let target = relMap[rid] || '';
    target = target.replace(/^\/?xl\//, '');
    const f = zip.file('xl/' + target);
    if (!f) continue;
    const doc = parseXml(await f.async('text'));
    const rows = [];
    els(doc, 'row').forEach((row) => {
      const r = Number(row.getAttribute('r')) - 1;
      const arr = [];
      els(row, 'c').forEach((c, j) => {
        const ci = c.getAttribute('r') ? colIndex(c.getAttribute('r')) : j;
        const t = c.getAttribute('t');
        const sIdx = Number(c.getAttribute('s') || 0);
        const vEl = els(c, 'v')[0];
        let val = null;
        if (t === 's') val = vEl ? shared[Number(vEl.textContent)] : null;
        else if (t === 'inlineStr') val = els(c, 't').map((x) => x.textContent).join('');
        else if (t === 'str') val = vEl ? vEl.textContent : null;
        else if (t === 'b') val = vEl ? vEl.textContent === '1' : null;
        else if (vEl) {
          const num = Number(vEl.textContent);
          val = dateStyles.has(sIdx) ? serialToISO(num) : num;
        }
        arr[ci] = val;
      });
      rows[r >= 0 ? r : rows.length] = arr;
    });
    sheets.push({ name: s.getAttribute('name'), rows: rows.map((x) => x || []) });
  }
  return sheets;
}

function esc(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
}

function colName(i) {
  let s = '';
  i += 1;
  while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
  return s;
}

function safeSheetName(name, used) {
  let n = String(name || 'Hoja').replace(/[\[\]:*?/\\]/g, ' ').trim().slice(0, 31) || 'Hoja';
  let base = n, k = 2;
  while (used.has(n.toLowerCase())) { const suf = ' (' + k++ + ')'; n = base.slice(0, 31 - suf.length) + suf; }
  used.add(n.toLowerCase());
  return n;
}

/** sheets: [{ name, rows: [[...]], widths?: [n...], boldRows?: [índices] }] → Blob .xlsx */
export async function writeXlsx(sheets) {
  const zip = new JSZip();
  const used = new Set();
  const names = sheets.map((s) => safeSheetName(s.name, used));
  zip.file('[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    sheets.map((_, i) => '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('') +
    '</Types>');
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="' + NS_MAIN + '" xmlns:r="' + NS_REL + '"><sheets>' +
    names.map((n, i) => '<sheet name="' + esc(n) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join('') + '</sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    sheets.map((_, i) => '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join('') +
    '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  zip.file('xl/styles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="' + NS_MAIN + '">' +
    '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>' +
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE6007E"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
  sheets.forEach((s, i) => {
    const bold = new Set(s.boldRows || [0]);
    const cols = s.widths ? '<cols>' + s.widths.map((w, j) => '<col min="' + (j + 1) + '" max="' + (j + 1) + '" width="' + w + '" customWidth="1"/>').join('') + '</cols>' : '';
    const rowsXml = s.rows.map((row, r) => '<row r="' + (r + 1) + '">' + row.map((v, c) => {
      if (v === null || v === undefined || v === '') return '';
      const ref = colName(c) + (r + 1);
      const st = bold.has(r) ? ' s="1"' : '';
      if (typeof v === 'number' && isFinite(v)) return '<c r="' + ref + '"' + st + '><v>' + v + '</v></c>';
      return '<c r="' + ref + '"' + st + ' t="inlineStr"><is><t xml:space="preserve">' + esc(v) + '</t></is></c>';
    }).join('') + '</row>').join('');
    zip.file('xl/worksheets/sheet' + (i + 1) + '.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="' + NS_MAIN + '">' +
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
      cols + '<sheetData>' + rowsXml + '</sheetData></worksheet>');
  });
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}
