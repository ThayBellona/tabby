// Formatação de valores no padrão brasileiro e conversão dos formatos do Power BI
// (strings de formato estilo .NET, ex.: "0.00%", "#,0", "dd/MM/yyyy") para:
//   - texto igual ao relatório ("90,28%", "1.481", "28/11/2026")
//   - código de formato do Excel ("0.00%", "#,##0", "dd/mm/yyyy"), para o Excel
//     mostrar igual ao relatório mantendo o número de verdade por baixo.

const ISO_DATE_RX = /^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}(:\d{2}(\.\d+)?)?Z?)?$/;
let MONTHS = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
let WEEKDAYS = ['domingo', 'segunda-feira', 'terça-feira', 'quarta-feira', 'quinta-feira', 'sexta-feira', 'sábado'];

// ---------- idioma (padrão: português do Brasil) ----------
let LOCALE = 'pt-BR';
let DATE_PATTERN = 'dd/MM/yyyy';   // texto
let DATE_XL = 'dd/mm/yyyy';        // Excel
/** Idioma dos textos gerados (vírgula/ponto decimal, nome dos meses, ordem da data). */
export function setLocale(locale) {
  try { new Intl.NumberFormat(locale); } catch { return; }
  LOCALE = locale;
  const lang = locale.toLowerCase();
  if (lang === 'en-us' || lang === 'en') { DATE_PATTERN = 'MM/dd/yyyy'; DATE_XL = 'mm/dd/yyyy'; }
  else if (lang.startsWith('de')) { DATE_PATTERN = 'dd.MM.yyyy'; DATE_XL = 'dd.mm.yyyy'; }
  else { DATE_PATTERN = 'dd/MM/yyyy'; DATE_XL = 'dd/mm/yyyy'; }
  const m = new Intl.DateTimeFormat(locale, { month: 'long', timeZone: 'UTC' });
  const w = new Intl.DateTimeFormat(locale, { weekday: 'long', timeZone: 'UTC' });
  MONTHS = Array.from({ length: 12 }, (_, i) => m.format(Date.UTC(2024, i, 1)));
  WEEKDAYS = Array.from({ length: 7 }, (_, i) => w.format(Date.UTC(2024, 0, 7 + i)));
}
export const getLocale = () => LOCALE;
/** O idioma usa vírgula como separador decimal? */
export const decimalCommaLocale = () => new Intl.NumberFormat(LOCALE).format(1.5).includes(',');

// ---------- leitura do formato ----------

function tokenize(section) {
  const toks = [];
  for (let i = 0; i < section.length; i++) {
    const ch = section[i];
    if (ch === '"' || ch === "'") {
      const end = section.indexOf(ch, i + 1);
      const lit = end === -1 ? section.slice(i + 1) : section.slice(i + 1, end);
      toks.push({ t: 'lit', v: lit });
      i = end === -1 ? section.length : end;
    } else if (ch === '\\') {
      toks.push({ t: 'lit', v: section[i + 1] || '' });
      i++;
    } else if ('0#.,'.includes(ch)) toks.push({ t: 'ph', v: ch });
    else if (ch === '%') toks.push({ t: 'pct', v: '%' });
    else toks.push({ t: 'lit', v: ch });
  }
  return toks;
}

function firstSection(fs) {
  let q = null;
  for (let i = 0; i < fs.length; i++) {
    const ch = fs[i];
    if (q) { if (ch === q) q = null; } else if (ch === '"' || ch === "'") q = ch;
    else if (ch === '\\') i++;
    else if (ch === ';') return fs.slice(0, i);
  }
  return fs;
}

const num = (o) => ({ kind: 'number', min: 0, max: 0, thousands: false, percent: false, prefix: '', suffix: '', scale: 1, ...o });

/** Interpreta uma string de formato do Power BI. Retorna null para "geral". */
export function parseFormat(fs) {
  if (typeof fs !== 'string' || !fs.trim()) return null;
  const f = fs.trim();
  const named = {
    'general number': null, g: null, general: null,
    percent: num({ min: 2, max: 2, percent: true, suffix: '%' }),
    fixed: num({ min: 2, max: 2 }),
    standard: num({ min: 2, max: 2, thousands: true }),
    currency: num({ min: 2, max: 2, thousands: true, prefix: 'R$ ' }),
    'short date': { kind: 'date', pattern: DATE_PATTERN },
    'general date': { kind: 'date', pattern: null },
    'long date': { kind: 'date', pattern: "dddd, d 'de' MMMM 'de' yyyy" },
    'short time': { kind: 'date', pattern: 'HH:mm' },
    'long time': { kind: 'date', pattern: 'HH:mm:ss' },
    d: { kind: 'date', pattern: DATE_PATTERN },
  };
  const low = f.toLowerCase();
  if (low in named) return named[low];
  const std = /^([PNFC])(\d{1,2})?$/i.exec(f);
  if (std) {
    const d = std[2] != null ? Number(std[2]) : 2;
    const L = std[1].toUpperCase();
    if (L === 'P') return num({ min: d, max: d, percent: true, thousands: true, suffix: '%' });
    if (L === 'N') return num({ min: d, max: d, thousands: true });
    if (L === 'F') return num({ min: d, max: d });
    return num({ min: d, max: d, thousands: true, prefix: 'R$ ' });
  }

  const sec = firstSection(f);
  const toks = tokenize(sec);
  const hasDigits = toks.some((t) => t.t === 'ph' && (t.v === '0' || t.v === '#'));
  const dateLetters = toks.some((t) => t.t === 'lit' && /[dMyHhms]/.test(t.v) && t.v.length === 1);
  if (!hasDigits && dateLetters) return { kind: 'date', pattern: sec };
  if (!hasDigits) return null;

  const firstPh = toks.findIndex((t) => t.t === 'ph' && (t.v === '0' || t.v === '#'));
  let lastPh = -1;
  toks.forEach((t, i) => { if (t.t === 'ph') lastPh = i; });
  const text = (arr) => arr.map((t) => t.v).join('');
  // Para o Excel: texto literal vai entre aspas; só o % "de verdade" (não citado) multiplica por 100.
  // Literais seguidos viram UM trecho entre aspas ("R$ "), senão o Excel leria "" como aspa escapada.
  const excelText = (arr) => {
    let out = '';
    let lit = '';
    const flush = () => { if (lit) out += `"${lit.replace(/"/g, '')}"`; lit = ''; };
    for (const t of arr) {
      if (t.t === 'pct') { flush(); out += '%'; } else lit += t.v;
    }
    flush();
    return out;
  };
  let body = toks.slice(firstPh, lastPh + 1).filter((t) => t.t === 'ph').map((t) => t.v).join('');
  // Vírgulas no fim do número dividem por mil cada ("#,0,," = milhões).
  let scale = 1;
  while (body.endsWith(',')) { scale *= 1000; body = body.slice(0, -1); }
  const dot = body.indexOf('.');
  let intPart = dot === -1 ? body : body.slice(0, dot);
  const decPart = dot === -1 ? '' : body.slice(dot + 1).replace(/,/g, '');
  while (intPart.endsWith(',')) { scale *= 1000; intPart = intPart.slice(0, -1); }
  return num({
    min: (decPart.match(/0/g) || []).length,
    max: (decPart.match(/[0#]/g) || []).length,
    thousands: intPart.includes(','),
    percent: toks.some((t) => t.t === 'pct'),
    prefix: text(toks.slice(0, firstPh)),
    suffix: text(toks.slice(lastPh + 1)),
    xPrefix: excelText(toks.slice(0, firstPh)),
    xSuffix: excelText(toks.slice(lastPh + 1)),
    scale,
  });
}

// ---------- valores ----------

export const isIsoDate = (v) => typeof v === 'string' && ISO_DATE_RX.test(v);

export function toDate(v) {
  if (v instanceof Date) return v;
  if (isIsoDate(v)) {
    const d = new Date(v.length === 10 ? `${v}T00:00:00Z` : v);
    return Number.isNaN(d.getTime()) ? null : d;
  }
  return null;
}

const hasTime = (d) => d.getUTCHours() || d.getUTCMinutes() || d.getUTCSeconds();
const pad = (n, w = 2) => String(n).padStart(w, '0');

export function formatNumber(v, spec) {
  if (typeof v !== 'number' || !Number.isFinite(v)) return v == null ? '' : String(v);
  if (!spec) {
    // Sem formato conhecido: não arredonda (até 6 casas), só usa vírgula decimal.
    return new Intl.NumberFormat(LOCALE, { maximumFractionDigits: 6 }).format(v);
  }
  const x = (v * (spec.percent ? 100 : 1)) / (spec.scale || 1);
  const s = new Intl.NumberFormat(LOCALE, {
    minimumFractionDigits: spec.min,
    maximumFractionDigits: Math.max(spec.min, spec.max),
    useGrouping: spec.thousands,
  }).format(Math.abs(x));
  const isZero = /^[0,.]*$/.test(s.replace(/\./g, ''));
  return (x < 0 && !isZero ? '-' : '') + spec.prefix + s + spec.suffix;
}

export function formatDate(v, spec) {
  const d = toDate(v);
  if (!d) return v == null ? '' : String(v);
  const pattern = spec && spec.pattern ? spec.pattern : (hasTime(d) ? DATE_PATTERN + ' HH:mm' : DATE_PATTERN);
  const Y = d.getUTCFullYear(); const M = d.getUTCMonth(); const D = d.getUTCDate();
  const h = d.getUTCHours(); const m = d.getUTCMinutes(); const s = d.getUTCSeconds();
  const map = {
    yyyy: String(Y), yy: pad(Y % 100), MMMM: MONTHS[M], MMM: MONTHS[M].slice(0, 3), MM: pad(M + 1), M: String(M + 1),
    dddd: WEEKDAYS[d.getUTCDay()], ddd: WEEKDAYS[d.getUTCDay()].slice(0, 3), dd: pad(D), d: String(D),
    HH: pad(h), H: String(h), hh: pad(h % 12 || 12), h: String(h % 12 || 12), mm: pad(m), m: String(m), ss: pad(s), s: String(s),
    tt: h < 12 ? 'AM' : 'PM',
  };
  return pattern.replace(/'([^']*)'|"([^"]*)"|\\(.)|yyyy|yy|MMMM|MMM|MM|M|dddd|ddd|dd|d|HH|H|hh|h|mm|m|ss|s|tt/g,
    (tok, q1, q2, esc) => (q1 != null ? q1 : q2 != null ? q2 : esc != null ? esc : map[tok]));
}

/** Data -> número serial do Excel. */
export const excelSerial = (d) => d.getTime() / 86400000 + 25569;

// ---------- formato do Excel ----------

const quote = (s) => (s ? s.split('%').map((p) => (p ? `"${p.replace(/"/g, '')}"` : '')).join('%') : '');

export function excelNumFmt(spec) {
  if (!spec) return null;
  if (spec.kind === 'date') {
    const p = spec.pattern || '';
    if (/^[My\s/.\-']+$/.test(p) && /M/.test(p) && /y/.test(p)) {
      return p.replace(/'/g, '').replace(/MMMM/g, 'mmmm').replace(/MMM/g, 'mmm').replace(/MM/g, 'mm').replace(/M/g, 'm');
    }
    return /[Hhms]/.test(p) && /[dy]/.test(p) ? DATE_XL + ' hh:mm' : (/^[Hhms:\s]+$/.test(p) && p ? 'hh:mm' : DATE_XL);
  }
  let core = spec.thousands ? '#,##0' : '0';
  if (spec.max > 0) core += '.' + '0'.repeat(spec.min) + '#'.repeat(Math.max(0, spec.max - spec.min));
  if (spec.scale > 1) core += ','.repeat(Math.round(Math.log10(spec.scale) / 3));
  const pre = spec.xPrefix != null ? spec.xPrefix : quote(spec.prefix);
  const suf = spec.xSuffix != null ? spec.xSuffix : quote(spec.suffix);
  return pre + core + suf;
}

/** true se o código de formato do Excel tem um % que multiplica por 100 (fora de aspas). */
export function excelIsPercent(code) {
  return typeof code === 'string' && code.replace(/"[^"]*"/g, '').replace(/\\./g, '').includes('%');
}

// ---------- texto da tela (pt-BR) -> valores ----------

const BR_NUM_RX = /^(-)?\s*(R\$\s?)?(\d{1,3}(?:\.\d{3})+|\d+)(?:,(\d+))?\s?(%)?$/;
const BR_DATE_RX = /^(\d{2})\/(\d{2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/;

/**
 * Tenta converter uma coluna de textos ("1.481", "90,28%", "28/11/2026") em números/datas.
 * Só converte se TODOS os valores não vazios couberem no mesmo padrão. Retorna null se não der.
 */
export function parseDisplayColumn(values) {
  const vals = values.filter((v) => v != null && v !== '');
  if (!vals.length || vals.some((v) => typeof v !== 'string')) return null;
  if (vals.every((v) => BR_DATE_RX.test(v.trim()))) {
    let time = false;
    const out = values.map((v) => {
      if (v == null || v === '') return null;
      const m = BR_DATE_RX.exec(v.trim());
      if (m[4] != null) time = true;
      return new Date(Date.UTC(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)));
    });
    return { values: out, spec: { kind: 'date', pattern: time ? 'dd/MM/yyyy HH:mm' : 'dd/MM/yyyy' } };
  }
  const parsed = vals.map((v) => BR_NUM_RX.exec(v.trim()));
  if (parsed.some((m) => !m)) return null;
  // Códigos com zero à esquerda ("007") continuam texto.
  if (parsed.some((m) => m[3].length > 1 && m[3][0] === '0' && !m[3].includes('.'))) return null;
  // Números muito longos (ex.: nº de processo só com dígitos) perderiam dígitos no Excel.
  if (parsed.some((m) => m[3].replace(/\./g, '').length > 15)) return null;
  const pct = parsed.every((m) => m[5]);
  if (!pct && parsed.some((m) => m[5])) return null;
  const cur = parsed.some((m) => m[2]);
  const decs = Math.max(0, ...parsed.map((m) => (m[4] || '').length));
  const thousands = parsed.some((m) => m[3].includes('.'));
  const out = values.map((v) => {
    if (v == null || v === '') return null;
    const m = BR_NUM_RX.exec(v.trim());
    let n = Number(m[3].replace(/\./g, '') + (m[4] ? '.' + m[4] : ''));
    if (m[1]) n = -n;
    return pct ? Number((n / 100).toPrecision(15)) : n; // evita 2,8408999999 em vez de 2,8409
  });
  return {
    values: out,
    spec: num({ min: decs, max: decs, thousands: thousands || cur, percent: pct, prefix: cur ? 'R$ ' : '', suffix: pct ? '%' : '' }),
  };
}

// ---------- preparar tabela para exportar ----------

/** Tipos que o usuário pode escolher para uma coluna (ficam salvos por nome de campo). */
export const COLUMN_TYPES = [
  ['auto', 'Automático'],
  ['number', 'Número'],
  ['integer', 'Número inteiro'],
  ['percent', 'Porcentagem (1,02 = 102%)'],
  ['percent100', 'Porcentagem (102 = 102%)'],
  ['currency', 'Dinheiro (R$)'],
  ['date', 'Data'],
  ['text', 'Texto (sem mexer)'],
];

const DOT_NUM_RX = /^-?(0|[1-9]\d*)(\.\d+)?$/;      // "1.02", "102", "0.5" (padrão do Power BI)
const DOT_NUM_ANY_RX = /^-?\d+(\.\d+)?([eE][+-]?\d+)?$/;

/** Chave usada para lembrar o tipo escolhido de uma coluna. */
export const columnKey = (c) => (typeof c === 'string' ? c : (c.field || c.name));

/**
 * Converte um valor em número. Texto do Power BI usa ponto decimal ("1.02");
 * texto lido da tela usa o padrão brasileiro ("1.234,56", "102%").
 * keepPct: "102%" vira 102 (em vez de 1,02).
 */
function toNumber(v, source, keepPct = false) {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (typeof v !== 'string') return null;
  const t = v.trim();
  if (!t) return null;
  if (source !== 'tela' && DOT_NUM_ANY_RX.test(t)) return Number(t);
  const m = BR_NUM_RX.exec(t);
  if (m) {
    let n = Number(m[3].replace(/\./g, '') + (m[4] ? '.' + m[4] : ''));
    if (m[1]) n = -n;
    return m[5] && !keepPct ? Number((n / 100).toPrecision(15)) : n;
  }
  if (DOT_NUM_ANY_RX.test(t)) return Number(t);
  return null;
}

function toDateLoose(v) {
  const d = toDate(v);
  if (d) return d;
  if (typeof v === 'string') {
    const m = BR_DATE_RX.exec(v.trim());
    if (m) return new Date(Date.UTC(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)));
  }
  return null;
}

const isPctName = (name) => /%|percent|porcent/i.test(name || '');

/**
 * Resolve o formato de cada coluna e converte as células conforme o modo:
 *   'numbers' -> números e datas de verdade (Date), com código de formato do Excel por coluna
 *   'text'    -> tudo vira texto igual ao relatório (com vírgula decimal)
 * entry: { title, source, columns: [{ name, kind, type, field, aggregation, format }], rows }
 * formats:   { "Entidade.Campo": "0.00%" } vindos do conceptualschema
 * overrides: { chaveDaColuna: 'percent' | 'number' | ... } escolhidos pelo usuário
 */
export function prepareTable(entry, { mode = 'numbers', formats = {}, overrides = {}, excel = false } = {}) {
  const source = entry.source || 'rede';
  const cols = entry.columns.map((c) => (typeof c === 'string' ? { name: c } : c));
  const rows = entry.rows.map((r) => r.slice());

  const outCols = cols.map((c, ci) => {
    const key = columnKey(c);
    const chosen = overrides[key] && overrides[key] !== 'auto' ? overrides[key] : null;
    let spec = null;
    let isDate = false;
    let forceText = false;
    let detected = 'text';

    if (chosen) {
      // ----- tipo escolhido pelo usuário -----
      if (chosen === 'text') {
        forceText = true;
      } else if (chosen === 'date') {
        isDate = true;
        for (const r of rows) { const d = toDateLoose(r[ci]); if (d) r[ci] = d; }
        spec = { kind: 'date', pattern: null };
      } else {
        for (const r of rows) {
          let n = toNumber(r[ci], source, chosen === 'percent100');
          // "102 = 102%": guarda 1,02 para o Excel tratar como porcentagem de verdade (dá para calcular).
          if (n != null && chosen === 'percent100') n = Number((n / 100).toPrecision(15));
          if (n != null) r[ci] = n;
        }
        const nums = rows.map((r) => r[ci]).filter((v) => typeof v === 'number');
        const decs = Math.min(6, Math.max(0, ...nums.map((v) => ((String(v).split('.')[1] || '').length))));
        // 'number' fica no formato Geral do Excel: casas exatas, sem vírgula sobrando em inteiros.
        if (chosen === 'number') spec = num({ min: 0, max: Math.max(decs, 0), thousands: true, general: true });
        if (chosen === 'integer') spec = num({ thousands: true });
        if (chosen === 'percent') spec = num({ min: 2, max: 2, percent: true, suffix: '%', xSuffix: '%' });
        if (chosen === 'percent100') spec = num({ min: 2, max: 2, percent: true, suffix: '%', xSuffix: '%' });
        if (chosen === 'currency') spec = num({ min: 2, max: 2, thousands: true, ...(LOCALE.startsWith('pt') ? { prefix: 'R$ ', xPrefix: '"R$ "' } : {}) });
      }
      detected = chosen;
    } else {
      // ----- automático -----
      if (c.format) spec = parseFormat(c.format);
      else if (c.aggregation && /^count/i.test(c.aggregation)) spec = num({ thousands: true });
      else if (c.field && formats[c.field]) spec = parseFormat(formats[c.field]);

      const nonNull = rows.map((r) => r[ci]).filter((v) => v != null && v !== '');
      isDate = c.type === 'date' || (spec && spec.kind === 'date') || (nonNull.length > 0 && nonNull.every(isIsoDate));

      if (!isDate) {
        if (source === 'tela') {
          // Texto lido da tela ("1.481", "90,28%", "28/11/2026"): no modo números vira valor de verdade;
          // no modo texto fica exatamente como estava na tela.
          if (mode === 'numbers') {
            const p = parseDisplayColumn(rows.map((r) => r[ci]));
            if (p) {
              rows.forEach((r, i) => { r[ci] = p.values[i]; });
              spec = p.spec;
              isDate = spec.kind === 'date';
            }
          }
        } else {
          // Power BI / API mandam decimais como texto com ponto ("1.02"). Converte a coluna inteira
          // se TODOS os valores forem números (assim códigos como "007" e nº de processo continuam texto).
          const strs = nonNull.filter((v) => typeof v === 'string');
          const allNum = strs.length > 0 && strs.every((v) => (c.kind === 'measure' ? DOT_NUM_ANY_RX : DOT_NUM_RX).test(v) && v.length < 16);
          if (allNum) for (const r of rows) if (typeof r[ci] === 'string' && r[ci] !== '') r[ci] = Number(r[ci]);
        }
      }
      // Sem formato conhecido: coluna com "%" no nome e valores pequenos -> porcentagem (fração).
      if (!spec && !isDate && isPctName(c.name)) {
        const nums = rows.map((r) => r[ci]).filter((v) => typeof v === 'number');
        if (nums.length && nums.every((v) => Math.abs(v) <= 10)) spec = num({ min: 2, max: 2, percent: true, suffix: '%' });
      }
      if (isDate && (!spec || spec.kind !== 'date')) spec = { kind: 'date', pattern: null };

      const vals = rows.map((r) => r[ci]).filter((v) => v != null && v !== '');
      if (isDate) detected = 'date';
      else if (vals.length && vals.every((v) => typeof v === 'number')) {
        if (spec && spec.kind === 'number' && spec.percent) detected = 'percent';
        else if (spec && spec.kind === 'number' && /%/.test(spec.suffix)) detected = 'percent100';
        else if (spec && spec.kind === 'number' && /R\$/.test(spec.prefix)) detected = 'currency';
        else detected = vals.every(Number.isInteger) ? 'integer' : 'number';
      }
    }

    const numSpec = spec && spec.kind === 'number' ? spec : null;
    for (const r of rows) {
      const v = r[ci];
      if (v == null || v === '') { r[ci] = null; continue; }
      if (mode === 'text' || forceText) {
        if (isDate) r[ci] = formatDate(v, spec);
        else if (typeof v === 'number') r[ci] = forceText ? String(v).replace('.', ',') : formatNumber(v, numSpec);
        else r[ci] = String(v);
      } else if (isDate) {
        r[ci] = toDate(v) || v;
      }
    }
    let numFmt = null;
    if (mode === 'numbers' && !forceText) {
      if (isDate) {
        const anyTime = rows.some((r) => r[ci] instanceof Date && hasTime(r[ci]));
        numFmt = spec && spec.pattern ? excelNumFmt(spec) : (anyTime ? DATE_XL + ' hh:mm' : DATE_XL);
      } else if (numSpec && !numSpec.general) numFmt = excelNumFmt(numSpec);
    } else if (mode === 'text' && excel && !forceText) {
      // "Texto idêntico" no Excel: aparece igual ao relatório ("284,09%"), mas guarda o número
      // de verdade para dar para calcular. Só converte se a coluna inteira for número/data.
      const p = parseDisplayColumn(rows.map((r) => r[ci]));
      if (p) {
        rows.forEach((r, i) => { r[ci] = p.values[i]; });
        isDate = p.spec.kind === 'date';
        numFmt = excelNumFmt(p.spec);
      }
    }
    return { name: c.name, key, numFmt, isDate, type: detected, chosen: !!chosen };
  });
  return { title: entry.title, columns: outCols, rows };
}
