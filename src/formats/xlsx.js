// Planilha do Excel (.xlsx): abre convertida, só para ver. Cada aba visível
// vira uma tabela com as letras das colunas e os números das linhas, os valores
// já calculados pelo Excel e o formato de número, a cor, o negrito, o
// alinhamento e as bordas de cada célula. Abas, linhas e colunas ocultas ficam
// de fora, como no Excel, e a aba que estava aberta vem primeiro.
import JSZip from 'jszip';
import { schema } from '../editor/schema.js';
import { R, fontStack } from '../editor/render.js';
import { parseXml } from '../util/xml.js';
import { blankModel } from './common.js';

const nodes = schema.nodes;
const M = schema.marks;
// acima disso a tabela pesa demais: mostra o começo e avisa
const MAX_ROWS = 2000;
const MAX_COLS = 60;
const GRID = 'D9D9D9';
const HEAD_FILL = 'F2F2F2';
const HEAD_TEXT = '666666';
// Word não aceita página mais larga que 22 polegadas
const MAX_PAGE_W = 31680;

// ---------------------------------------------------------------- XML e pacote

const kids = (el, name) => (el ? Array.from(el.children).filter((n) => n.localName === name) : []);
const kid = (el, name) => kids(el, name)[0] || null;
const byTag = (node, name) => (node ? Array.from(node.getElementsByTagNameNS('*', name)) : []);
const flag = (el, name) => !!el && (el.getAttribute(name) === '1' || el.getAttribute(name) === 'true');

function relId(el) {
  for (const a of Array.from(el.attributes)) if (a.localName === 'id' && /relationships$/.test(a.namespaceURI || '')) return a.value;
  return null;
}

// _x000D_ e parecidos guardam caracteres de controle dentro do texto
const unescapeX = (s) => s.replace(/_x([0-9A-Fa-f]{4})_/g, (m, h) => String.fromCharCode(parseInt(h, 16)));

// texto de uma string compartilhada ou em linha, sem a leitura fonética
function richText(el) {
  if (!el) return '';
  const t = kid(el, 't');
  const text = t ? t.textContent : kids(el, 'r').map((r) => (kid(r, 't') || { textContent: '' }).textContent).join('');
  return unescapeX(text);
}

function joinPath(base, target) {
  if (!target) return null;
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/');
  parts.pop();
  for (const p of target.split('/')) {
    if (p === '..') parts.pop();
    else if (p !== '.' && p !== '') parts.push(p);
  }
  return parts.join('/');
}

async function readPart(zip, path) {
  const f = path && zip.file(path);
  return f ? parseXml(await f.async('string')) : null;
}

// relações de uma parte do pacote: Id → tipo e caminho
async function readRels(zip, partPath) {
  const dir = partPath.includes('/') ? partPath.slice(0, partPath.lastIndexOf('/') + 1) : '';
  const name = partPath.slice(dir.length);
  const doc = await readPart(zip, dir + '_rels/' + name + '.rels');
  const map = new Map();
  for (const r of byTag(doc, 'Relationship')) {
    if (r.getAttribute('TargetMode') === 'External') continue;
    map.set(r.getAttribute('Id'), { type: r.getAttribute('Type') || '', path: joinPath(partPath, r.getAttribute('Target')) });
  }
  return map;
}

// ---------------------------------------------------------------- cores

// paleta antiga do Excel, usada pelas cores "indexed"
const INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];

function readTheme(doc) {
  const scheme = byTag(doc, 'clrScheme')[0];
  if (!scheme) return null;
  const hex = (name) => {
    const c = kid(scheme, name);
    const v = c && c.firstElementChild;
    if (!v) return null;
    return (v.localName === 'srgbClr' ? v.getAttribute('val') : v.getAttribute('lastClr')) || null;
  };
  // no Excel a ordem começa pelo fundo: 0 é lt1 e 1 é dk1
  return ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map(hex);
}

// clareia ou escurece pela luminosidade, como o Excel faz com o tint
export function applyTint(hex, tint) {
  if (!tint) return hex;
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.substr(i, 2), 16) / 255);
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  let l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    h /= 6;
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const ch = (t) => {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  const out = s === 0 ? [l, l, l] : [ch(h + 1 / 3), ch(h), ch(h - 1 / 3)];
  return out.map((v) => Math.round(Math.max(0, Math.min(1, v)) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}

function colorOf(el, theme, palette) {
  if (!el || flag(el, 'auto')) return null;
  let hex = null;
  const rgb = el.getAttribute('rgb');
  if (rgb) hex = rgb.slice(-6);
  else if (el.hasAttribute('theme')) hex = theme ? theme[Number(el.getAttribute('theme'))] : null;
  else if (el.hasAttribute('indexed')) hex = palette[Number(el.getAttribute('indexed'))] || null;
  if (!hex || !/^[0-9a-f]{6}$/i.test(hex)) return null;
  return applyTint(hex.toUpperCase(), Number(el.getAttribute('tint')) || 0);
}

// ---------------------------------------------------------------- estilos

const BORDER = {
  thin: ['single', 4], hair: ['dotted', 2], dotted: ['dotted', 4], dashed: ['dashed', 4], medium: ['single', 12], mediumDashed: ['dashed', 12],
  dashDot: ['dotDash', 4], mediumDashDot: ['dotDash', 12], dashDotDot: ['dotDotDash', 4], mediumDashDotDot: ['dotDotDash', 12],
  slantDashDot: ['dotDash', 12], thick: ['single', 18], double: ['double', 4],
};

function readStyles(doc, theme) {
  const numFmts = new Map();
  for (const n of byTag(doc, 'numFmt')) numFmts.set(Number(n.getAttribute('numFmtId')), n.getAttribute('formatCode') || '');
  const custom = byTag(doc, 'rgbColor').map((c) => (c.getAttribute('rgb') || '').slice(-6));
  const palette = custom.length ? custom : INDEXED;
  const color = (el) => colorOf(el, theme, palette);
  const fonts = kids(byTag(doc, 'fonts')[0], 'font').map((f) => {
    const on = (name) => { const e = kid(f, name); return !!e && e.getAttribute('val') !== '0' && e.getAttribute('val') !== 'false'; };
    const u = kid(f, 'u');
    const sz = kid(f, 'sz');
    const name = kid(f, 'name');
    return { name: name ? name.getAttribute('val') : null, b: on('b'), i: on('i'), strike: on('strike'), u: u ? (u.getAttribute('val') === 'none' ? null : 'single') : null, sz: sz ? Number(sz.getAttribute('val')) || null : null, color: color(kid(f, 'color')) };
  });
  const fills = kids(byTag(doc, 'fills')[0], 'fill').map((f) => {
    const p = kid(f, 'patternFill');
    if (!p) {
      // degradê: fica a primeira cor
      const stop = byTag(f, 'stop')[0];
      return stop ? color(kid(stop, 'color')) : null;
    }
    const type = p.getAttribute('patternType');
    if (!type || type === 'none') return null;
    return color(kid(p, 'fgColor')) || (type === 'solid' ? null : color(kid(p, 'bgColor')));
  });
  const borders = kids(byTag(doc, 'borders')[0], 'border').map((b) => {
    const out = {};
    for (const [side, alt] of [['left', 'start'], ['right', 'end'], ['top', null], ['bottom', null]]) {
      const e = kid(b, side) || (alt && kid(b, alt));
      const st = e && BORDER[e.getAttribute('style')];
      if (st) out[side] = { val: st[0], sz: String(st[1]), space: '0', color: color(kid(e, 'color')) || '000000' };
    }
    return Object.keys(out).length ? out : null;
  });
  const xfs = kids(byTag(doc, 'cellXfs')[0], 'xf').map((x) => {
    const al = kid(x, 'alignment');
    return {
      numFmt: Number(x.getAttribute('numFmtId')) || 0,
      font: fonts[Number(x.getAttribute('fontId')) || 0] || null,
      fill: fills[Number(x.getAttribute('fillId')) || 0] || null,
      border: borders[Number(x.getAttribute('borderId')) || 0] || null,
      h: al ? al.getAttribute('horizontal') : null,
      v: al ? al.getAttribute('vertical') : null,
      wrap: flag(al, 'wrapText'),
      shrink: flag(al, 'shrinkToFit'),
      indent: al ? Number(al.getAttribute('indent')) || 0 : 0,
    };
  });
  return { numFmts, xfs, font: fonts[0] || null };
}

// ---------------------------------------------------------------- formatos de número

const BUILTIN = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 5: '"R$" #,##0;-"R$" #,##0', 6: '"R$" #,##0;[Red]-"R$" #,##0',
  7: '"R$" #,##0.00;-"R$" #,##0.00', 8: '"R$" #,##0.00;[Red]-"R$" #,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'dd/mm/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'hh:mm', 21: 'hh:mm:ss', 22: 'dd/mm/yyyy hh:mm',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
  41: '_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@_-', 42: '_-"R$" * #,##0_-;-"R$" * #,##0_-;_-"R$" * "-"_-;_-@_-',
  43: '_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-', 44: '_-"R$" * #,##0.00_-;-"R$" * #,##0.00_-;_-"R$" * "-"??_-;_-@_-',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0', 49: '@',
};
const COLORS = { black: '000000', blue: '0000FF', cyan: '00FFFF', green: '00FF00', magenta: 'FF00FF', red: 'FF0000', white: 'FFFFFF', yellow: 'FFFF00' };
const MONTHS = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
const DAYS = ['domingo', 'segunda-feira', 'terça-feira', 'quarta-feira', 'quinta-feira', 'sexta-feira', 'sábado'];
const pad = (n) => String(n).padStart(2, '0');

// seções separadas por ponto e vírgula fora de aspas e colchetes
function sections(code) {
  const out = [];
  let cur = '';
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '"') { const j = code.indexOf('"', i + 1); const end = j < 0 ? code.length - 1 : j; cur += code.slice(i, end + 1); i = end; continue; }
    if (ch === '\\') { cur += code.slice(i, i + 2); i++; continue; }
    if (ch === '[') { const j = code.indexOf(']', i); if (j > i) { cur += code.slice(i, j + 1); i = j; continue; } }
    if (ch === ';') { out.push(cur); cur = ''; continue; }
    cur += ch;
  }
  out.push(cur);
  return out;
}

// partes de uma seção: texto fixo, marcadores de número, de data e de texto
function tokens(sec) {
  const out = [];
  let color = null;
  const lit = (s) => { const last = out[out.length - 1]; if (last && last.t === 'lit') last.v += s; else out.push({ t: 'lit', v: s }); };
  for (let i = 0; i < sec.length; i++) {
    const ch = sec[i];
    const rest = sec.slice(i);
    if (ch === '"') { const j = sec.indexOf('"', i + 1); const end = j < 0 ? sec.length : j; lit(sec.slice(i + 1, end)); i = end; continue; }
    if (ch === '\\') { if (i + 1 < sec.length) lit(sec[++i]); continue; }
    // _x reserva o espaço de um caractere; *x repete o caractere até encher a célula
    if (ch === '_') { i++; lit(' '); continue; }
    if (ch === '*') { i++; continue; }
    if (ch === '[') {
      const j = sec.indexOf(']', i);
      const inner = j > i ? sec.slice(i + 1, j) : '';
      i = j > i ? j : sec.length;
      if (inner.startsWith('$')) { const sym = inner.slice(1).split('-')[0]; if (sym) lit(sym); }
      else if (/^(h+|m+|s+)$/i.test(inner)) out.push({ t: 'elapsed', v: inner.toLowerCase() });
      else if (COLORS[inner.toLowerCase()]) color = COLORS[inner.toLowerCase()];
      continue;
    }
    const ampm = /^(AM\/PM|A\/P)/i.exec(rest);
    if (ampm) { out.push({ t: 'ampm', v: ampm[0] }); i += ampm[0].length - 1; continue; }
    if ('0#?.,%'.includes(ch)) { out.push({ t: 'num', v: ch }); continue; }
    if ((ch === 'E' || ch === 'e') && /^[eE][+-][0#]/.test(rest)) { out.push({ t: 'exp' }); i++; continue; }
    if (ch === '@') { out.push({ t: 'text' }); continue; }
    if (/[ymdhs]/i.test(ch)) {
      let j = i;
      while (j < sec.length && sec[j].toLowerCase() === ch.toLowerCase()) j++;
      out.push({ t: 'date', v: sec.slice(i, j).toLowerCase() });
      i = j - 1;
      continue;
    }
    lit(ch);
  }
  return { toks: out, color };
}

// número no formato Geral: até dez algarismos significativos
function general(v) {
  if (!Number.isFinite(v)) return String(v);
  const abs = Math.abs(v);
  if (abs !== 0 && (abs >= 1e11 || abs < 1e-6)) {
    const [m, e] = v.toExponential(5).split('e');
    return String(Number(m)).replace('.', ',') + 'E' + (e[0] === '-' ? '-' : '+') + e.replace(/^[+-]/, '').padStart(2, '0');
  }
  return String(Number(v.toPrecision(10))).replace('.', ',');
}

function excelDate(serial, date1904) {
  // o Excel conta o 29/02/1900, que não existiu
  let days = serial + (date1904 ? 1462 : 0);
  if (!date1904 && days < 60) days += 1;
  return new Date(Math.round((days - 25569) * 86400) * 1000);
}

function formatDate(v, toks, date1904) {
  const d = excelDate(v, date1904);
  const ampm = toks.some((t) => t.t === 'ampm');
  const near = (i, dir) => {
    for (let k = i + dir; k >= 0 && k < toks.length; k += dir) if (toks[k].t === 'date') return toks[k].v[0];
    return null;
  };
  let out = '';
  toks.forEach((t, i) => {
    if (t.t === 'lit') out += t.v;
    else if (t.t === 'num' && t.v === '.') {
      // décimos e centésimos de segundo, em ss.0 e ss.00
      let n = 0;
      while (toks[i + 1 + n] && toks[i + 1 + n].t === 'num' && toks[i + 1 + n].v === '0') n++;
      if (n) out += ',' + ((v * 86400) % 1).toFixed(n).slice(2);
    }
    else if (t.t === 'ampm') out += d.getUTCHours() < 12 ? t.v.split('/')[0] : t.v.split('/')[1];
    else if (t.t === 'elapsed') out += String(Math.floor(v * (t.v[0] === 'h' ? 24 : t.v[0] === 'm' ? 1440 : 86400)));
    else if (t.t === 'date') {
      const k = t.v[0];
      const n = t.v.length;
      if (k === 'y') out += n <= 2 ? String(d.getUTCFullYear()).slice(-2) : String(d.getUTCFullYear());
      else if (k === 'd') out += n === 1 ? d.getUTCDate() : n === 2 ? pad(d.getUTCDate()) : n === 3 ? DAYS[d.getUTCDay()].slice(0, 3) : DAYS[d.getUTCDay()];
      else if (k === 'h') { const h = ampm ? d.getUTCHours() % 12 || 12 : d.getUTCHours(); out += n >= 2 ? pad(h) : h; }
      else if (k === 's') out += n >= 2 ? pad(d.getUTCSeconds()) : d.getUTCSeconds();
      else if (near(i, -1) === 'h' || near(i, 1) === 's') out += n >= 2 ? pad(d.getUTCMinutes()) : d.getUTCMinutes();
      else {
        const m = d.getUTCMonth();
        out += n === 1 ? m + 1 : n === 2 ? pad(m + 1) : n === 3 ? MONTHS[m].slice(0, 3) : n === 5 ? MONTHS[m][0] : MONTHS[m];
      }
    }
  });
  return out;
}

function formatPlain(x, toks) {
  const e = toks.findIndex((t) => t.t === 'exp');
  const exp = e >= 0;
  // os zeros depois do E+ são do expoente, não da mantissa
  const marks = (exp ? toks.slice(0, e) : toks).filter((t) => t.t === 'num' && t.v !== '%').map((t) => t.v).join('');
  let pat = marks;
  let scale = 0;
  while (pat.endsWith(',')) { scale++; pat = pat.slice(0, -1); }
  const dot = pat.indexOf('.');
  const int = dot < 0 ? pat : pat.slice(0, dot);
  const frac = dot < 0 ? '' : pat.slice(dot + 1).replace(/,/g, '');
  const minInt = (int.match(/0/g) || []).length;
  const minFrac = (frac.match(/0/g) || []).length;
  const maxFrac = Math.min(20, (frac.match(/[0#?]/g) || []).length);
  let n = x / Math.pow(1000, scale);
  for (const t of toks) if (t.t === 'num' && t.v === '%') n *= 100;
  if (exp) {
    const [m, ex] = n.toExponential(maxFrac).split('e');
    return m.replace('.', ',') + 'E' + (ex[0] === '-' ? '-' : '+') + ex.replace(/^[+-]/, '').padStart(2, '0');
  }
  // o Excel arredonda o decimal de 15 algarismos, não o binário: 1,005 vira 1,01.
  // O texto passado ao Intl é lido como decimal exato.
  let s = new Intl.NumberFormat('pt-BR', { minimumFractionDigits: minFrac, maximumFractionDigits: maxFrac, minimumIntegerDigits: Math.max(1, minInt), useGrouping: int.includes(',') }).format(n.toPrecision(15));
  if (!minInt && /^0(,|$)/.test(s)) s = s.slice(1);
  return s;
}

// texto que o Excel mostra para um número com o código de formato dado
export function formatNumber(v, code, date1904 = false) {
  if (!code || /^general$/i.test(code.trim())) return { text: general(v), color: null };
  const secs = sections(code);
  let idx = 0;
  if (v < 0 && secs.length > 1) idx = 1;
  else if (v === 0 && secs.length > 2) idx = 2;
  const { toks, color } = tokens(secs[idx]);
  const signed = v < 0 && idx === 0;
  const x = idx === 0 ? v : Math.abs(v);
  if (toks.some((t) => t.t === 'date' || t.t === 'elapsed')) return { text: formatDate(x, toks, date1904), color };
  if (/^general$/i.test(secs[idx].replace(/\[[^\]]*\]/g, '').trim())) return { text: (signed ? '-' : '') + general(Math.abs(x)), color };
  if (!toks.some((t) => t.t === 'num' && '0#?'.includes(t.v))) {
    // seção só com texto fixo, como o "-" do zero no formato contábil
    return { text: toks.filter((t) => t.t === 'lit').map((t) => t.v).join('').trim(), color };
  }
  if (toks.some((t) => t.t === 'num' && t.v === '?') && toks.some((t) => t.t === 'lit' && t.v.includes('/'))) return { text: general(x), color };
  const body = formatPlain(Math.abs(x), toks);
  let out = '';
  let placed = false;
  for (const t of toks) {
    if (t.t === 'lit') out += t.v;
    else if (t.t === 'num' && t.v === '%') out += '%';
    else if ((t.t === 'num' || t.t === 'exp') && !placed) { out += body; placed = true; }
  }
  return { text: (signed && /[1-9]/.test(body) ? '-' : '') + out.trim(), color };
}

// texto de uma célula de texto quando o formato tem a seção @
function formatText(s, code) {
  if (!code) return s;
  const sec = sections(code).find((x) => tokens(x).toks.some((t) => t.t === 'text'));
  if (!sec) return s;
  return tokens(sec).toks.map((t) => (t.t === 'lit' ? t.v : t.t === 'text' ? s : '')).join('').trim() || s;
}

// ---------------------------------------------------------------- abas

export function colName(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function parseRef(ref) {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(ref || '');
  return m ? { r: Number(m[2]), c: colIndex(m[1]) } : null;
}

function colIndex(letters) {
  let c = 0;
  for (const ch of letters.toUpperCase()) c = c * 26 + ch.charCodeAt(0) - 64;
  return c;
}

// referências relativas andam com a célula; as com $ ficam paradas
export function shiftFormula(f, dr, dc) {
  return f.split(/("[^"]*")/).map((part, i) => (i % 2 ? part : part.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (m, ca, col, ra, row, off, s) => {
    if (off > 0 && /[A-Za-z_\d.]/.test(s[off - 1])) return m;
    const c = ca ? colIndex(col) : colIndex(col) + dc;
    const r = ra ? Number(row) : Number(row) + dr;
    return c < 1 || r < 1 ? '#REF!' : ca + colName(c) + ra + r;
  }))).join('');
}

function isDateCode(code) {
  return !!code && tokens(sections(code)[0]).toks.some((t) => t.t === 'date' || t.t === 'elapsed');
}

// o que a barra de fórmula mostra: a fórmula, ou o valor sem o formato da célula
function rawText(cell, xf, ctx) {
  if (cell.f) return '=' + cell.f;
  const t = cell.t;
  if (t === 's') return ctx.strings[Number(cell.v)] ?? '';
  if (t === 'inlineStr') return cell.is ?? (cell.v || '');
  if (t === 'str') return unescapeX(cell.v || '');
  if (t === 'b') return cell.v === '1' || cell.v === 'true' ? 'VERDADEIRO' : 'FALSO';
  if (cell.v == null || cell.v === '') return '';
  const n = Number(cell.v);
  if (t === 'e' || t === 'd' || !Number.isFinite(n)) return cell.v;
  const code = xf ? ctx.styles.numFmts.get(xf.numFmt) ?? BUILTIN[xf.numFmt] : null;
  if (code && /%/.test(code.replace(/"[^"]*"/g, ''))) return general(n * 100) + '%';
  if (isDateCode(code)) return formatNumber(n, Number.isInteger(n) ? 'dd/mm/yyyy' : 'dd/mm/yyyy hh:mm:ss', ctx.date1904).text;
  return general(n);
}

// dados que a grade do modo planilha desenha: texto pronto e estilo de cada célula
function gridOf(sheet, name, ctx) {
  const cells = new Map();
  for (const [key, cell] of sheet.cells) {
    const xf = ctx.styles.xfs[cell.s] || null;
    const value = cellValue(cell, xf, ctx);
    if (!value && !(xf && (xf.fill || xf.border))) continue;
    const n = value && value.kind === 'num' && cell.t !== 'd' ? Number(cell.v) : null;
    cells.set(key, { text: value ? String(value.text) : '', kind: value ? value.kind : null, color: value ? value.color || null : null, n, raw: rawText(cell, xf, ctx), xf, general: !xf || (ctx.styles.numFmts.get(xf.numFmt) ?? BUILTIN[xf.numFmt] ?? 'General') === 'General' });
  }
  return {
    name, cells, cols: sheet.cols, rows: sheet.rows, merges: sheet.merges, maxR: sheet.maxR, maxC: sheet.maxC,
    defW: sheet.defW, defH: sheet.defH, gridLines: sheet.gridLines, frozen: sheet.frozen, activeCell: sheet.activeCell,
    topLeft: sheet.topLeft, zoom: sheet.zoom, digit: ctx.digit, font: ctx.styles.font,
  };
}

async function readSheet(zip, path) {
  const doc = await readPart(zip, path);
  if (!doc) return null;
  const view = byTag(doc, 'sheetView')[0];
  const fmt = byTag(doc, 'sheetFormatPr')[0];
  const pane = view && kid(view, 'pane');
  const frozen = pane && /^frozen/.test(pane.getAttribute('state') || '');
  const sel = view && kids(view, 'selection').find((s) => !pane || !s.getAttribute('pane') || s.getAttribute('pane') === pane.getAttribute('activePane')) || (view && kid(view, 'selection'));
  const sheet = {
    frozen: { rows: frozen ? Number(pane.getAttribute('ySplit')) || 0 : 0, cols: frozen ? Number(pane.getAttribute('xSplit')) || 0 : 0 },
    activeCell: parseRef(sel && sel.getAttribute('activeCell')) || { r: 1, c: 1 },
    topLeft: parseRef(frozen ? pane.getAttribute('topLeftCell') : view && view.getAttribute('topLeftCell')),
    zoom: (view && Number(view.getAttribute('zoomScale'))) || 100,
    cells: new Map(), cols: new Map(), rows: new Map(), merges: [], maxR: 0, maxC: 0,
    defW: (fmt && Number(fmt.getAttribute('defaultColWidth'))) || null,
    defH: (fmt && Number(fmt.getAttribute('defaultRowHeight'))) || 15,
    gridLines: !view || !(view.getAttribute('showGridLines') === '0' || view.getAttribute('showGridLines') === 'false'),
  };
  for (const c of byTag(doc, 'col')) {
    const min = Number(c.getAttribute('min')) || 1;
    const max = Math.min(Number(c.getAttribute('max')) || min, 16384);
    const w = c.getAttribute('width');
    for (let k = min; k <= max; k++) sheet.cols.set(k, { w: w != null ? Number(w) : null, hidden: flag(c, 'hidden') });
  }
  let r = 0;
  const shared = new Map();
  for (const row of byTag(doc, 'row')) {
    r = Number(row.getAttribute('r')) || r + 1;
    sheet.rows.set(r, { ht: Number(row.getAttribute('ht')) || null, hidden: flag(row, 'hidden') });
    let c = 0;
    for (const cell of kids(row, 'c')) {
      const pos = parseRef(cell.getAttribute('r'));
      c = pos ? pos.c : c + 1;
      const v = kid(cell, 'v');
      const f = kid(cell, 'f');
      const is = kid(cell, 'is');
      let formula = f ? f.textContent : null;
      // fórmula compartilhada: só a primeira célula guarda o texto, as outras andam junto
      if (f && f.getAttribute('t') === 'shared') {
        const si = f.getAttribute('si');
        if (formula) shared.set(si, { r, c, f: formula });
        else if (shared.has(si)) { const m = shared.get(si); formula = shiftFormula(m.f, r - m.r, c - m.c); }
      }
      const data = { t: cell.getAttribute('t'), s: Number(cell.getAttribute('s')) || 0, v: v ? v.textContent : null, f: formula, is: is ? richText(is) : null };
      sheet.cells.set(r + ':' + c, data);
      if ((data.v != null && data.v !== '') || data.is || data.f) { sheet.maxR = Math.max(sheet.maxR, r); sheet.maxC = Math.max(sheet.maxC, c); }
    }
  }
  for (const m of byTag(doc, 'mergeCell')) {
    const [a, b] = (m.getAttribute('ref') || '').split(':').map(parseRef);
    if (!a || !b) continue;
    sheet.merges.push({ r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) });
  }
  // a área mesclada de uma célula preenchida aparece inteira
  for (const m of sheet.merges) {
    const anchor = sheet.cells.get(m.r1 + ':' + m.c1);
    if (anchor && m.r1 <= sheet.maxR && m.c1 <= sheet.maxC && ((anchor.v != null && anchor.v !== '') || anchor.is)) {
      sheet.maxR = Math.max(sheet.maxR, m.r2);
      sheet.maxC = Math.max(sheet.maxC, m.c2);
    }
  }
  return sheet;
}

// valor da célula como o Excel mostra, e o tipo, que decide o alinhamento
function cellValue(cell, xf, ctx) {
  const code = xf ? ctx.styles.numFmts.get(xf.numFmt) ?? BUILTIN[xf.numFmt] : null;
  const t = cell.t;
  if (t === 's') return { text: formatText(ctx.strings[Number(cell.v)] ?? '', code), kind: 'text' };
  if (t === 'inlineStr') return { text: formatText(cell.is ?? (cell.v || ''), code), kind: 'text' };
  if (t === 'str') return { text: formatText(unescapeX(cell.v || ''), code), kind: 'text' };
  if (t === 'b') return { text: cell.v === '1' || cell.v === 'true' ? 'VERDADEIRO' : 'FALSO', kind: 'bool' };
  if (t === 'e') return { text: cell.v || '', kind: 'err' };
  if (cell.v == null || cell.v === '') return cell.f ? { text: '=' + cell.f, kind: 'formula' } : null;
  if (t === 'd') {
    const ms = Date.parse(cell.v);
    if (Number.isNaN(ms)) return { text: cell.v, kind: 'text' };
    const serial = ms / 86400000 + 25569;
    return { ...formatNumber(serial, code || 'dd/mm/yyyy hh:mm', ctx.date1904), kind: 'num' };
  }
  const n = Number(cell.v);
  if (!Number.isFinite(n)) return { text: cell.v, kind: 'text' };
  return { ...formatNumber(n, code || 'General', ctx.date1904), kind: 'num' };
}

const twips = (px) => ({ w: String(Math.round(px * 15)), type: 'dxa' });
const shd = (fill) => ({ val: 'clear', color: 'auto', fill });
const JC = { left: 'left', center: 'center', centerContinuous: 'center', right: 'right', justify: 'both', distributed: 'both', fill: 'left' };
const VALIGN = { top: 'top', center: 'center', justify: 'center', distributed: 'center' };

// O texto sempre quebra dentro da célula e a linha cresce até mostrar tudo, em
// vez de cortar na borda ou encolher a letra como o Excel faz: aqui é para ler.
function cellParagraph(val, xf, ctx) {
  const font = (xf && xf.font) || ctx.styles.font || {};
  const jc = (xf && JC[xf.h]) || (!val ? null : val.kind === 'num' ? 'right' : val.kind === 'bool' || val.kind === 'err' ? 'center' : null);
  if (!val || val.text === '') return nodes.paragraph.create(jc ? { jc } : null);
  const marks = [];
  if (font.b) marks.push(M.b.create());
  if (font.i || val.kind === 'formula') marks.push(M.i.create());
  if (font.u) marks.push(M.u.create({ a: { val: font.u } }));
  if (font.strike) marks.push(M.strike.create());
  const color = val.kind === 'formula' ? '808080' : val.color || font.color;
  if (color && color !== '000000') marks.push(M.color.create({ a: { val: color } }));
  if (font.sz) marks.push(M.sz.create({ val: Math.round(font.sz * 2) }));
  if (font.name) marks.push(M.rFonts.create({ a: { ascii: font.name, hAnsi: font.name, cs: font.name } }));
  const content = [];
  String(val.text).split(/\r\n|\r|\n/).forEach((part, k) => {
    if (k) content.push(nodes.hard_break.create());
    if (part) content.push(schema.text(part, marks));
  });
  return nodes.paragraph.create(jc ? { jc } : null, content);
}

function headCell(text, px) {
  const marks = [M.color.create({ a: { val: HEAD_TEXT } }), M.sz.create({ val: 18 })];
  return nodes.table_cell.create({ colwidth: [px], tcW: twips(px), shd: shd(HEAD_FILL), vAlign: 'center' },
    [nodes.paragraph.create({ jc: 'center' }, text ? [schema.text(text, marks)] : [])]);
}

function buildTable(sheet, ctx) {
  const rows = [];
  for (let r = 1; r <= sheet.maxR; r++) if (!(sheet.rows.get(r) || {}).hidden) rows.push(r);
  const cols = [];
  for (let c = 1; c <= sheet.maxC; c++) {
    const col = sheet.cols.get(c);
    if (!(col && (col.hidden || col.w === 0))) cols.push(c);
  }
  const cut = [];
  if (rows.length > MAX_ROWS) cut.push(MAX_ROWS.toLocaleString('pt-BR') + ' de ' + rows.length.toLocaleString('pt-BR') + ' linhas');
  if (cols.length > MAX_COLS) cut.push(MAX_COLS + ' de ' + cols.length + ' colunas');
  rows.length = Math.min(rows.length, MAX_ROWS);
  cols.length = Math.min(cols.length, MAX_COLS);
  // largura em algarismos da fonte padrão; o Excel usa 64 px quando a aba não diz
  const colPx = cols.map((c) => { const col = sheet.cols.get(c); const w = col && col.w != null ? col.w : sheet.defW || 64 / 7; return Math.max(16, Math.round(w * ctx.digit)); });
  const numPx = 18 + 7 * Math.max(2, String(rows[rows.length - 1] || 1).length);
  const rowAt = new Map(rows.map((r, k) => [r, k]));
  const colAt = new Map(cols.map((c, k) => [c, k]));
  // células mescladas: a do canto ocupa as visíveis do intervalo, as outras somem
  const spans = new Map();
  const covered = new Set();
  for (const m of sheet.merges) {
    if (!rowAt.has(m.r1) || !colAt.has(m.c1)) continue;
    const rs = rows.filter((r) => r >= m.r1 && r <= m.r2);
    const cs = cols.filter((c) => c >= m.c1 && c <= m.c2);
    if (rs.length * cs.length < 2) continue;
    spans.set(m.r1 + ':' + m.c1, { rowspan: rs.length, colspan: cs.length });
    for (const r of rs) for (const c of cs) if (r !== m.r1 || c !== m.c1) covered.add(r + ':' + c);
  }
  const pmRows = [nodes.table_row.create({ header: true }, [headCell('', numPx), ...cols.map((c, k) => headCell(colName(c), colPx[k]))])];
  for (const r of rows) {
    const cells = [headCell(String(r), numPx)];
    cols.forEach((c, k) => {
      const key = r + ':' + c;
      if (covered.has(key)) return;
      const span = spans.get(key) || { rowspan: 1, colspan: 1 };
      const cell = sheet.cells.get(key);
      const xf = cell ? ctx.styles.xfs[cell.s] || null : null;
      const widths = colPx.slice(k, k + span.colspan);
      const width = widths.reduce((a, b) => a + b, 0);
      const value = cell ? cellValue(cell, xf, ctx) : null;
      cells.push(nodes.table_cell.create({
        colspan: span.colspan, rowspan: span.rowspan, colwidth: widths, tcW: twips(width),
        // bloco mesclado de várias linhas sem alinhamento próprio fica no meio, não no pé
        shd: xf && xf.fill ? shd(xf.fill) : null, vAlign: (xf && VALIGN[xf.v]) || (span.rowspan > 1 ? 'center' : 'bottom'), tcBorders: (xf && xf.border) || null,
      }, [cellParagraph(value, xf, ctx)]));
    });
    const info = sheet.rows.get(r) || {};
    pmRows.push(nodes.table_row.create({ height: Math.round((info.ht || sheet.defH) * 20), hRule: 'atLeast' }, cells));
  }
  const line = { val: 'single', sz: '4', space: '0', color: GRID };
  const none = { val: 'nil' };
  const inside = sheet.gridLines ? line : none;
  const grid = [numPx, ...colPx].map((px) => Math.round(px * 15));
  const table = nodes.table.create({
    grid, tblW: { w: '0', type: 'auto' },
    tblBorders: { top: line, left: line, bottom: line, right: line, insideH: inside, insideV: inside },
    tblCellMar: { top: { w: '0', type: 'dxa' }, left: { w: '45', type: 'dxa' }, bottom: { w: '0', type: 'dxa' }, right: { w: '45', type: 'dxa' } },
    tblLayout: 'fixed',
  }, pmRows);
  return { table, width: grid.reduce((a, b) => a + b, 0), cut: cut.length ? 'Mostrando ' + cut.join(' e ') + ' desta aba.' : null };
}

// Largura do algarismo 0 na fonte em que a planilha vai aparecer. O Excel mede
// as colunas em algarismos da Calibri, com 7 px; sem ela, a fonte que entra no
// lugar costuma ser mais larga e cortaria o texto, então as colunas crescem junto.
function digitPx(font) {
  try {
    const g = document.createElement('canvas').getContext('2d');
    g.font = ((font && font.sz) || 11) * (96 / 72) + 'px ' + fontStack((font && font.name) || 'Calibri');
    const w = g.measureText('0').width;
    return w > 3 && w < 30 ? Math.max(7, w) : 7;
  } catch {
    return 7;
  }
}

function note(text) {
  return nodes.paragraph.create({ spacing: { before: '120' } }, [schema.text(text, [M.i.create(), M.color.create({ a: { val: '808080' } })])]);
}

export async function readXlsx(bytes) {
  let zip;
  try { zip = await JSZip.loadAsync(bytes); } catch { throw new Error('O arquivo não parece ser uma planilha do Excel válida.'); }
  const rootRels = await readRels(zip, '');
  const main = [...rootRels.values()].find((r) => /\/officeDocument$/.test(r.type));
  const wbPath = main ? main.path : 'xl/workbook.xml';
  const wb = await readPart(zip, wbPath);
  if (!wb || !byTag(wb, 'sheets').length) throw new Error('O arquivo não parece ser uma planilha do Excel válida.');
  const rels = await readRels(zip, wbPath);
  const part = (kind) => { const r = [...rels.values()].find((x) => x.type.endsWith('/' + kind)); return r ? r.path : null; };
  const theme = readTheme(await readPart(zip, part('theme')));
  const styles = readStyles(await readPart(zip, part('styles')), theme);
  const sst = await readPart(zip, part('sharedStrings'));
  const pr = byTag(wb, 'workbookPr')[0];
  const ctx = { styles, strings: sst ? kids(sst.documentElement, 'si').map(richText) : [], date1904: flag(pr, 'date1904'), digit: digitPx(styles.font) };
  const bookView = byTag(wb, 'workbookView')[0];
  const active = bookView ? Number(bookView.getAttribute('activeTab')) || 0 : 0;
  const sheets = byTag(wb, 'sheet').map((s, i) => {
    const rel = rels.get(relId(s));
    return { i, name: s.getAttribute('name') || 'Planilha' + (i + 1), state: s.getAttribute('state') || 'visible', path: rel && /\/worksheet$/.test(rel.type) ? rel.path : null };
  });
  // a aba que estava aberta no Excel vem primeiro, as outras na ordem das abas
  const visible = sheets.filter((s) => s.state === 'visible' && s.path).sort((a, b) => (b.i === active) - (a.i === active) || a.i - b.i);
  const { model } = await blankModel();
  model.styles.setDefaultParagraphSpacing(0, 0, 240);
  const prev = R.model;
  R.model = model;
  try {
    const blocks = [];
    let widest = 0;
    const grids = new Map();
    for (const [k, info] of visible.entries()) {
      blocks.push(nodes.paragraph.create({ styleId: R.headingStyleId(2), pageBreakBefore: k > 0 ? true : null }, [schema.text(info.name)]));
      const sheet = await readSheet(zip, info.path);
      if (sheet) grids.set(info.i, gridOf(sheet, info.name, ctx));
      if (!sheet || !sheet.maxR) { blocks.push(note('Aba vazia.')); continue; }
      const { table, width, cut } = buildTable(sheet, ctx);
      widest = Math.max(widest, width);
      blocks.push(table);
      if (cut) blocks.push(note(cut));
    }
    if (!visible.length) blocks.push(note('A planilha não tem abas visíveis.'));
    blocks.push(nodes.paragraph.create());
    // página deitada e larga o bastante para a tabela, até o limite do Word
    const s = model.section;
    s.setMargins({ top: 720, bottom: 720, left: 720, right: 720 });
    const portrait = Math.min(s.pgSz.w, s.pgSz.h);
    const landscape = Math.max(s.pgSz.w, s.pgSz.h);
    if (widest + 1440 > portrait) s.setPageSize(Math.min(MAX_PAGE_W, Math.max(landscape, widest + 1440)), portrait, 'landscape');
    // a grade mostra as abas na ordem do Excel, com a que estava aberta selecionada
    const tabs = sheets.filter((x) => grids.has(x.i));
    const workbook = { sheets: tabs.map((x) => grids.get(x.i)), active: Math.max(0, tabs.findIndex((x) => x.i === active)) };
    return { model, doc: schema.node('doc', null, blocks), workbook };
  } finally {
    R.model = prev;
  }
}
