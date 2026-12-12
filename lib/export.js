import { zip } from './zip.js';
import { tr } from './i18n.js';
import { formatDate, excelSerial, excelIsPercent } from './format.js';

// Uma "tabela" aqui é { title, columns, rows }.
//   columns: string[] ou [{ name, numFmt }] (numFmt = código de formato do Excel)
//   células: number | string | boolean | Date | null

const isNum = (v) => typeof v === 'number' && Number.isFinite(v);
const colName = (c) => (typeof c === 'string' ? c : c.name);
const BAD_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g;
const xmlEsc = (s) => String(s).replace(BAD_XML, '')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const htmlEsc = xmlEsc;

/** Número com vírgula decimal, sem separador de milhar e sem notação científica. */
function numText(v, decimalComma) {
  let s = Math.abs(v) < 1e21 ? String(v) : v.toLocaleString('en-US', { useGrouping: false });
  if (/e/i.test(s)) s = v.toLocaleString('en-US', { useGrouping: false, maximumFractionDigits: 20 });
  return decimalComma ? s.replace('.', ',') : s;
}

function plainText(v, decimalComma) {
  if (v == null) return '';
  if (v instanceof Date) return formatDate(v);
  if (isNum(v)) return numText(v, decimalComma);
  return String(v);
}

// ---------- CSV / TSV ----------
export function toCSV(table, { sep = ';', decimalComma = sep !== ',', bom = true } = {}) {
  const cell = (v) => {
    let s = plainText(v, decimalComma);
    if (s.includes(sep) || /["\r\n]/.test(s)) s = `"${s.replace(/"/g, '""')}"`;
    return s;
  };
  const lines = [table.columns.map((c) => cell(colName(c))).join(sep), ...table.rows.map((r) => r.map(cell).join(sep))];
  return (bom ? '﻿' : '') + lines.join('\r\n');
}

/**
 * TSV para colar direto no Excel/Sheets (vírgula decimal por padrão, para Excel em português).
 * Colunas de porcentagem saem como "90,2834%": o Excel reconhece como número em %.
 */
export function toTSV(table, { decimalComma = true } = {}) {
  const pct = table.columns.map((c) => typeof c !== 'string' && excelIsPercent(c.numFmt));
  const cell = (v, i) => {
    const s = pct[i] && isNum(v) ? numText(Math.round(v * 1e10) / 1e8, decimalComma) + '%' : plainText(v, decimalComma);
    return s.replace(/[\t\r\n]+/g, ' ');
  };
  return [table.columns.map((c) => colName(c).replace(/[\t\r\n]+/g, ' ')).join('\t'), ...table.rows.map((r) => r.map(cell).join('\t'))].join('\n');
}

// ---------- JSON ----------
const jsonValue = (v) => {
  if (v instanceof Date) {
    const iso = v.toISOString();
    return iso.endsWith('T00:00:00.000Z') ? iso.slice(0, 10) : iso;
  }
  return v ?? null;
};

export function toJSON(tables) {
  const list = Array.isArray(tables) ? tables : [tables];
  const out = list.map((t) => {
    const names = t.columns.map(colName);
    return {
      title: t.title,
      columns: names,
      rows: t.rows.map((r) => Object.fromEntries(names.map((c, i) => [c, jsonValue(r[i])]))),
    };
  });
  return JSON.stringify(Array.isArray(tables) ? out : out[0], null, 2);
}

// ---------- HTML ----------
export function toHTML(tables) {
  const list = Array.isArray(tables) ? tables : [tables];
  const body = list.map((t) => `
<h2>${htmlEsc(t.title || 'Tabela')}</h2>
<p class="meta">${t.rows.length} linhas × ${t.columns.length} colunas</p>
<table><thead><tr>${t.columns.map((c) => `<th>${htmlEsc(colName(c))}</th>`).join('')}</tr></thead>
<tbody>${t.rows.map((r) => `<tr>${t.columns.map((_, i) => {
    const v = r[i];
    return `<td${isNum(v) ? ' class="n"' : ''}>${htmlEsc(plainText(v, true))}</td>`;
  }).join('')}</tr>`).join('\n')}</tbody></table>`).join('\n');
  return `<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><title>Dados exportados</title>
<style>body{font:14px system-ui,sans-serif;margin:24px;color:#1b1b1b}table{border-collapse:collapse;margin-bottom:32px}
th,td{border:1px solid #ccc;padding:4px 8px;text-align:left}th{background:#f2f2f2;position:sticky;top:0}
td.n{text-align:right;font-variant-numeric:tabular-nums}.meta{color:#666}
@media print{th{position:static}}</style></head><body>${body}</body></html>`;
}

// ---------- XLSX ----------
const colLetter = (i) => {
  let s = '';
  for (i += 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + ((i - 1) % 26)) + s;
  return s;
};

export function sheetNames(titles) {
  const used = new Set();
  return titles.map((t, i) => {
    let base = String(t || tr('tableN', 'Tabela {1}', i + 1)).replace(/[\[\]:*?/\\]/g, ' ').replace(/^'+|'+$/g, '').trim().slice(0, 31) || tr('tableN', 'Tabela {1}', i + 1);
    let name = base;
    for (let n = 2; used.has(name.toLowerCase()); n++) {
      const suf = ` (${n})`;
      name = base.slice(0, 31 - suf.length) + suf;
    }
    used.add(name.toLowerCase());
    return name;
  });
}

const DEFAULT_DATE_FMT = 'dd/mm/yyyy';

/** Registro de estilos: 0 = normal, 1 = cabeçalho, 2+ = um por código de formato. */
function makeStyles(tables) {
  const codes = [];
  const index = new Map();
  const styleFor = (code) => {
    if (!code) return 0;
    if (!index.has(code)) { index.set(code, 2 + codes.length); codes.push(code); }
    return index.get(code);
  };
  for (const t of tables) {
    t._styles = t.columns.map((c) => {
      const code = typeof c === 'string' ? null : c.numFmt;
      return { num: styleFor(code), date: styleFor(code || DEFAULT_DATE_FMT) };
    });
  }
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    + (codes.length ? `<numFmts count="${codes.length}">${codes.map((c, i) => `<numFmt numFmtId="${164 + i}" formatCode="${xmlEsc(c)}"/>`).join('')}</numFmts>` : '')
    + '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
    + '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
    + '<fill><patternFill patternType="solid"><fgColor rgb="FFE8EEF7"/><bgColor indexed="64"/></patternFill></fill></fills>'
    + '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    + `<cellXfs count="${2 + codes.length}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`
    + '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
    + codes.map((_, i) => `<xf numFmtId="${164 + i}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join('')
    + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  return xml;
}

function sheetXml(table) {
  const names = table.columns.map(colName);
  const nCols = Math.max(names.length, 1);
  const lastCol = colLetter(nCols - 1);
  const lastRow = table.rows.length + 1;
  const widths = names.map((c, i) => {
    let w = String(c).length;
    for (let r = 0; r < Math.min(table.rows.length, 200); r++) {
      const v = table.rows[r][i];
      if (v != null) w = Math.max(w, v instanceof Date ? 10 : String(v).length);
    }
    return Math.min(Math.max(w + 2, 8), 60);
  });
  const st = table._styles || [];
  const out = [];
  out.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">');
  out.push(`<dimension ref="A1:${lastCol}${lastRow}"/>`);
  out.push('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>');
  if (widths.length) out.push(`<cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols>`);
  out.push('<sheetData>');
  out.push(`<row r="1">${names.map((c, i) => `<c r="${colLetter(i)}1" t="inlineStr" s="1"><is><t>${xmlEsc(c)}</t></is></c>`).join('')}</row>`);
  for (let r = 0; r < table.rows.length; r++) {
    const row = table.rows[r];
    const rn = r + 2;
    let cells = '';
    for (let i = 0; i < names.length; i++) {
      const v = row[i];
      if (v == null || v === '') continue;
      const ref = colLetter(i) + rn;
      if (v instanceof Date) {
        const s = st[i] ? st[i].date : 0;
        cells += `<c r="${ref}"${s ? ` s="${s}"` : ''}><v>${excelSerial(v)}</v></c>`;
      } else if (isNum(v)) {
        const s = st[i] ? st[i].num : 0;
        cells += `<c r="${ref}"${s ? ` s="${s}"` : ''}><v>${v}</v></c>`;
      } else if (typeof v === 'boolean') cells += `<c r="${ref}" t="b"><v>${v ? 1 : 0}</v></c>`;
      else cells += `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
    }
    out.push(`<row r="${rn}">${cells}</row>`);
  }
  out.push('</sheetData>');
  if (names.length) out.push(`<autoFilter ref="A1:${lastCol}${lastRow}"/>`);
  out.push('</worksheet>');
  return out.join('');
}

export const XLSX_MAX_ROWS = 1048575;

/** tables: [{ title, columns, rows }] -> Uint8Array (.xlsx). Uma aba por tabela. */
export function toXLSX(tables) {
  const list = (Array.isArray(tables) ? tables : [tables]).map((t) => ({ ...t, rows: t.rows.slice(0, XLSX_MAX_ROWS) }));
  const names = sheetNames(list.map((t) => t.title));
  const styles = makeStyles(list);
  const files = [
    {
      name: '[Content_Types].xml',
      data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        + '<Default Extension="xml" ContentType="application/xml"/>'
        + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        + list.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')
        + '</Types>',
    },
    {
      name: '_rels/.rels',
      data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        + '</Relationships>',
    },
    {
      name: 'xl/workbook.xml',
      data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
        + names.map((n, i) => `<sheet name="${xmlEsc(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')
        + '</sheets>'
        + `<definedNames>${list.map((t, i) => t.columns.length ? `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">'${xmlEsc(names[i].replace(/'/g, "''"))}'!$A$1:$${colLetter(t.columns.length - 1)}$${t.rows.length + 1}</definedName>` : '').join('')}</definedNames>`
        + '</workbook>',
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + list.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')
        + `<Relationship Id="rId${list.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`
        + '</Relationships>',
    },
    { name: 'xl/styles.xml', data: styles },
    ...list.map((t, i) => ({ name: `xl/worksheets/sheet${i + 1}.xml`, data: sheetXml(t) })),
  ];
  return zip(files);
}

// ---------- CSV parser (para o resultado do exportData do SDK) ----------
export function parseCSV(text) {
  const rows = [];
  let row = [];
  let field = '';
  let q = false;
  const s = text.replace(/^﻿/, '');
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (q) {
      if (ch === '"') {
        if (s[i + 1] === '"') { field += '"'; i++; } else q = false;
      } else field += ch;
    } else if (ch === '"') q = true;
    else if (ch === ',') { row.push(field); field = ''; }
    else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && s[i + 1] === '\n') i++;
      row.push(field); rows.push(row); row = []; field = '';
    } else field += ch;
  }
  if (field !== '' || row.length) { row.push(field); rows.push(row); }
  return rows;
}

/** Converte texto numérico simples ("1234.5") em número; mantém o resto. */
export function coerce(v) {
  if (typeof v !== 'string') return v;
  const t = v.trim();
  // Sem zeros à esquerda (preserva códigos como "007") e sem perder precisão.
  if (/^-?(0|[1-9]\d*)(\.\d+)?$/.test(t) && t.length < 16) return Number(t);
  return v;
}
