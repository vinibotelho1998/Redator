// Modo planilha: o .xlsx aparece numa grade como a do Excel, só para ver.
// Barra de fórmula com a caixa de nome, cabeçalhos de letras e de números presos,
// seleção de célula, abas embaixo e zoom na barra de status. O texto segue as
// regras do Excel: sem quebra fica numa linha e invade as vizinhas vazias, com
// quebra fica dentro da célula, "reduzir para caber" diminui a letra e número
// que não cabe vira ###.
import { h, clear } from './dom.js';
import { fontStack } from '../editor/render.js';
import { colName } from '../formats/xlsx.js';

const GREEN = '#107c41';
const GRID = '#d4d4d4';
const HEAD_BG = '#f3f3f3';
const HEAD_LINE = '#c6c6c6';
const HEAD_SEL = '#dcdcdc';
const HEAD_TEXT = '#444444';
const MAX_COLS = 16384;
const MAX_ROWS = 1048576;
const fmtStat = new Intl.NumberFormat('pt-BR', { maximumFractionDigits: 10 });
const DASH = { dotted: [1, 1], dashed: [3, 2], dotDash: [3, 1, 1, 1], dotDotDash: [3, 1, 1, 1, 1, 1] };

// quebra o texto em linhas que cabem na largura, palavra por palavra
function wrapLines(g, text, width) {
  const out = [];
  for (const para of String(text).split(/\r\n|\r|\n/)) {
    let line = '';
    for (const word of para.split(/(\s+)/)) {
      if (!word) continue;
      const next = line + word;
      if (!line || g.measureText(next).width <= width) { line = next; continue; }
      out.push(line.trimEnd());
      line = word.trimStart();
      // palavra maior que a célula quebra no meio
      while (line && g.measureText(line).width > width && line.length > 1) {
        let k = line.length - 1;
        while (k > 1 && g.measureText(line.slice(0, k)).width > width) k--;
        out.push(line.slice(0, k));
        line = line.slice(k);
      }
    }
    out.push(line.trimEnd());
  }
  return out;
}

// número no formato Geral com menos casas, como o Excel faz quando não cabe
function shorterGeneral(g, n, width) {
  for (let p = 10; p >= 1; p--) {
    const s = String(Number(n.toPrecision(p))).replace('.', ',');
    if (!/e/i.test(s) && g.measureText(s).width <= width) return s;
  }
  for (let d = 4; d >= 0; d--) {
    const [m, e] = n.toExponential(d).split('e');
    const s = m.replace('.', ',') + 'E' + (e[0] === '-' ? '-' : '+') + e.replace(/^[+-]/, '').padStart(2, '0');
    if (g.measureText(s).width <= width) return s;
  }
  return null;
}

export class SheetView {
  constructor(app) {
    this.app = app;
    this.active = false;
    this.book = null;
    this.sheet = null;
    this.index = 0;
    this.zoom = 1;
    this.saved = new Map();
    this.sel = { r1: 1, c1: 1, r2: 1, c2: 1, ar: 1, ac: 1 };
    this.frame = 0;
    this.nameBox = h('input', { class: 'sv-name', readonly: true, 'aria-label': 'Caixa de Nome', spellcheck: 'false' });
    this.formula = h('div', { class: 'sv-content', 'aria-label': 'Barra de Fórmulas' });
    this.formulaBar = h('div', { class: 'sv-formula' }, this.nameBox,
      h('div', { class: 'sv-fx', 'aria-hidden': 'true' }, h('span', { text: '✕' }), h('span', { text: '✓' }), h('i', { text: 'fx' })), this.formula);
    this.spacer = h('div', { class: 'sv-spacer' });
    this.scroller = h('div', { class: 'sv-scroll', tabindex: '0', role: 'grid', 'aria-label': 'Planilha' }, this.spacer);
    this.canvas = h('canvas', { class: 'sv-canvas', 'aria-hidden': 'true' });
    this.body = h('div', { class: 'sv-body' }, this.scroller, this.canvas);
    this.tabsEl = h('div', { class: 'sv-tabs', role: 'tablist' });
    this.bottom = h('div', { class: 'sv-bottom' },
      h('button', { class: 'sv-nav', type: 'button', title: 'Aba anterior', text: '◀', onclick: () => this.setSheet(this.index - 1) }),
      h('button', { class: 'sv-nav', type: 'button', title: 'Próxima aba', text: '▶', onclick: () => this.setSheet(this.index + 1) }),
      this.tabsEl,
      h('button', { class: 'sv-add', type: 'button', title: 'Planilha aberta só para ver', disabled: true, text: '+' }));
    this.statsEl = h('div', { class: 'sv-stats' });
    this.zoomRange = h('input', { class: 'sv-zoom-range', type: 'range', min: '10', max: '400', step: '5', value: '100', 'aria-label': 'Zoom' });
    this.zoomText = h('button', { class: 'sv-zoom-text', type: 'button', text: '100%', title: 'Voltar para 100%', onclick: () => this.setZoom(1) });
    this.statusEl = h('div', { class: 'sv-status' }, h('span', { class: 'sv-ready', text: 'Pronto' }), this.statsEl,
      h('div', { class: 'sv-zoom' },
        h('button', { class: 'sv-zoom-step', type: 'button', text: '−', title: 'Reduzir', onclick: () => this.setZoom(this.zoom - 0.1) }),
        this.zoomRange,
        h('button', { class: 'sv-zoom-step', type: 'button', text: '+', title: 'Ampliar', onclick: () => this.setZoom(this.zoom + 0.1) }),
        this.zoomText));
    this.el = h('div', { class: 'sv' }, this.formulaBar, this.body, this.bottom, this.statusEl);
    this.ctx = this.canvas.getContext('2d');
    this.mctx = document.createElement('canvas').getContext('2d');
    this.zoomRange.addEventListener('input', () => this.setZoom(Number(this.zoomRange.value) / 100));
    this.scroller.addEventListener('scroll', () => { this.grow(); this.schedule(); });
    this.scroller.addEventListener('mousedown', (e) => this.onDown(e));
    this.scroller.addEventListener('keydown', (e) => this.onKey(e));
    this.scroller.addEventListener('wheel', (e) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      e.preventDefault();
      this.setZoom(this.zoom * (e.deltaY < 0 ? 1.1 : 1 / 1.1));
    }, { passive: false });
    this.onMove = (e) => this.dragTo(e);
    this.onUp = () => { this.drag = null; window.removeEventListener('mousemove', this.onMove); window.removeEventListener('mouseup', this.onUp); };
    new ResizeObserver(() => { if (this.active) { this.layoutAxes(); this.schedule(); } }).observe(this.body);
  }

  // ------------------------------------------------------------ abrir e fechar

  show(book) {
    this.book = book;
    this.saved.clear();
    this.active = true;
    this.app.root.classList.add('sheet-mode');
    this.renderTabs();
    this.setSheet(book.active || 0, true);
    this.focus();
  }

  hide() {
    this.active = false;
    this.book = null;
    this.sheet = null;
    this.app.root.classList.remove('sheet-mode');
    clear(this.tabsEl);
  }

  focus() {
    if (this.active) this.scroller.focus({ preventScroll: true });
  }

  renderTabs() {
    clear(this.tabsEl);
    this.tabBtns = this.book.sheets.map((s, i) => {
      const b = h('button', { class: 'sv-tab', type: 'button', role: 'tab', text: s.name, onclick: () => { this.setSheet(i); this.focus(); } });
      this.tabsEl.append(b);
      return b;
    });
  }

  setSheet(i, first) {
    if (!this.book || i < 0 || i >= this.book.sheets.length || (i === this.index && !first)) return;
    if (this.sheet && !first) this.saved.set(this.index, { sel: { ...this.sel }, left: this.scroller.scrollLeft, top: this.scroller.scrollTop, zoom: this.zoom });
    this.index = i;
    const s = this.sheet = this.book.sheets[i];
    this.mergeOf = new Map();
    for (const m of s.merges) for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) this.mergeOf.set(r + ':' + c, m);
    const keep = this.saved.get(i);
    this.zoom = keep ? keep.zoom : Math.max(0.1, Math.min(4, (s.zoom || 100) / 100));
    this.N = 0;
    this.M = 0;
    this.layoutAxes();
    if (keep) this.sel = keep.sel;
    else { const a = s.activeCell || { r: 1, c: 1 }; this.select(a.r, a.c, a.r, a.c, true); }
    this.scroller.scrollLeft = keep ? keep.left : s.topLeft && s.topLeft.c > this.fc + 1 ? this.colX[s.topLeft.c - 1] - this.FX : 0;
    this.scroller.scrollTop = keep ? keep.top : s.topLeft && s.topLeft.r > this.fr + 1 ? this.rowY[s.topLeft.r - 1] - this.FY : 0;
    this.tabBtns.forEach((b, k) => { b.classList.toggle('active', k === i); b.setAttribute('aria-selected', String(k === i)); });
    const tab = this.tabBtns[i];
    const strip = this.tabsEl;
    if (tab.offsetLeft < strip.scrollLeft) strip.scrollLeft = tab.offsetLeft;
    else if (tab.offsetLeft + tab.offsetWidth > strip.scrollLeft + strip.clientWidth) strip.scrollLeft = tab.offsetLeft + tab.offsetWidth - strip.clientWidth;
    this.syncZoom();
    this.updateBars();
    this.schedule();
  }

  // ------------------------------------------------------------ medidas

  colW(c) {
    const col = this.sheet.cols.get(c);
    if (col && (col.hidden || col.w === 0)) return 0;
    const w = col && col.w != null ? col.w : this.sheet.defW || 64 / 7;
    return Math.max(2, Math.round(w * this.sheet.digit)) * this.zoom;
  }

  rowH(r) {
    const row = this.sheet.rows.get(r);
    if (row && row.hidden) return 0;
    return ((row && row.ht) || this.sheet.defH) * (96 / 72) * this.zoom;
  }

  // posição de cada coluna e linha, e tamanho da área rolável; cresce quando chega perto do fim
  layoutAxes() {
    const s = this.sheet;
    if (!s) return;
    const vw = Math.max(200, this.scroller.clientWidth);
    const vh = Math.max(200, this.scroller.clientHeight);
    let N = Math.max(this.N || 0, s.maxC + 4, 26);
    let M = Math.max(this.M || 0, s.maxR + 20, 60);
    const fill = (n, size, need, max) => {
      const a = [0];
      for (let k = 1; k <= n; k++) a.push(a[k - 1] + size(k));
      while (a[a.length - 1] < need && a.length - 1 < max) { const k = a.length; a.push(a[k - 1] + size(k)); }
      return a;
    };
    this.colX = fill(N, (c) => this.colW(c), vw * 1.5, MAX_COLS);
    this.rowY = fill(M, (r) => this.rowH(r), vh * 1.5, MAX_ROWS);
    this.N = this.colX.length - 1;
    this.M = this.rowY.length - 1;
    this.headH = Math.round(20 * this.zoom);
    this.headW = Math.round(Math.max(26, 10 + 8 * String(this.M).length) * this.zoom);
    this.fr = Math.min(s.frozen ? s.frozen.rows : 0, this.M);
    this.fc = Math.min(s.frozen ? s.frozen.cols : 0, this.N);
    this.FX = this.colX[this.fc];
    this.FY = this.rowY[this.fr];
    this.spacer.style.width = this.headW + this.colX[this.N] + 'px';
    this.spacer.style.height = this.headH + this.rowY[this.M] + 'px';
    const dpr = window.devicePixelRatio || 1;
    const cw = this.scroller.clientWidth;
    const ch = this.scroller.clientHeight;
    if (this.canvas.width !== Math.round(cw * dpr) || this.canvas.height !== Math.round(ch * dpr)) {
      this.canvas.width = Math.round(cw * dpr);
      this.canvas.height = Math.round(ch * dpr);
      this.canvas.style.width = cw + 'px';
      this.canvas.style.height = ch + 'px';
    }
  }

  grow() {
    const se = this.scroller;
    if (!this.sheet) return;
    let more = false;
    if (se.scrollLeft + se.clientWidth * 2 > se.scrollWidth && this.N < MAX_COLS) { this.N = Math.min(MAX_COLS, this.N + 20); more = true; }
    if (se.scrollTop + se.clientHeight * 2 > se.scrollHeight && this.M < MAX_ROWS) { this.M = Math.min(MAX_ROWS, this.M + 100); more = true; }
    if (more) this.layoutAxes();
  }

  xOf(c) { return this.headW + this.colX[c - 1] - (c > this.fc ? this.scroller.scrollLeft : 0); }
  yOf(r) { return this.headH + this.rowY[r - 1] - (r > this.fr ? this.scroller.scrollTop : 0); }

  // índice da primeira posição maior que v, pulando as de tamanho zero
  static find(a, v) {
    let lo = 1;
    let hi = a.length - 1;
    while (lo < hi) { const mid = (lo + hi) >> 1; if (a[mid] > v) hi = mid; else lo = mid + 1; }
    return lo;
  }

  colAt(x) {
    const v = x - this.headW < this.FX ? x - this.headW : x - this.headW + this.scroller.scrollLeft;
    return SheetView.find(this.colX, Math.max(0, v));
  }

  rowAt(y) {
    const v = y - this.headH < this.FY ? y - this.headH : y - this.headH + this.scroller.scrollTop;
    return SheetView.find(this.rowY, Math.max(0, v));
  }

  visible(frozen, axis) {
    const out = [];
    if (axis === 'c') {
      if (frozen) { for (let c = 1; c <= this.fc; c++) if (this.colX[c] > this.colX[c - 1]) out.push(c); return out; }
      const end = this.scroller.clientWidth;
      for (let c = Math.max(this.fc + 1, this.colAt(this.headW + this.FX)); c <= this.N && this.xOf(c) < end; c++) if (this.colX[c] > this.colX[c - 1]) out.push(c);
      return out;
    }
    if (frozen) { for (let r = 1; r <= this.fr; r++) if (this.rowY[r] > this.rowY[r - 1]) out.push(r); return out; }
    const end = this.scroller.clientHeight;
    for (let r = Math.max(this.fr + 1, this.rowAt(this.headH + this.FY)); r <= this.M && this.yOf(r) < end; r++) if (this.rowY[r] > this.rowY[r - 1]) out.push(r);
    return out;
  }

  cell(r, c) { return this.sheet.cells.get(r + ':' + c) || null; }

  isEmpty(r, c) {
    const info = this.cell(r, c);
    return !(info && info.text) && !this.mergeOf.has(r + ':' + c);
  }

  // ------------------------------------------------------------ texto da célula

  // onde e como o texto de uma célula aparece: linhas, letra, cor e as colunas que ele ocupa
  textBox(r, c) {
    const s = this.sheet;
    const info = this.cell(r, c);
    if (!info || !info.text) return null;
    const m = this.mergeOf.get(r + ':' + c);
    if (m && (m.r1 !== r || m.c1 !== c)) return null;
    const xf = info.xf || {};
    const font = xf.font || s.font || {};
    const z = this.zoom;
    let size = (font.sz || 11) * (96 / 72) * z;
    const face = (font.i ? 'italic ' : '') + (font.b ? 'bold ' : '');
    const family = fontStack(font.name || (s.font && s.font.name) || 'Calibri');
    const cs = m ? m.c1 : c;
    const ce = m ? m.c2 : c;
    const rs = m ? m.r1 : r;
    const re = m ? m.r2 : r;
    const cellW = this.colX[ce] - this.colX[cs - 1];
    const pad = 3 * z + (xf.indent ? xf.indent * 9 * z : 0);
    let align = xf.h;
    if (!align || align === 'general') align = info.kind === 'num' ? 'right' : info.kind === 'bool' || info.kind === 'err' ? 'center' : 'left';
    if (align === 'centerContinuous') align = 'center';
    if (!['left', 'right', 'center'].includes(align)) align = 'left';
    const wrap = xf.wrap || xf.h === 'justify' || xf.h === 'distributed';
    const g = this.mctx;
    g.font = face + size + 'px ' + family;
    const avail = Math.max(1, cellW - 2 * pad);
    let c0 = cs;
    let c1 = ce;
    let lines;
    if (wrap) lines = wrapLines(g, info.text, avail);
    else {
      let text = info.text.replace(/\r\n|\r|\n/g, ' ');
      const width = g.measureText(text).width;
      if (width > avail) {
        if (xf.shrink) {
          size = Math.max(1, size * (avail / width));
          g.font = face + size + 'px ' + family;
        } else if (info.kind === 'num') {
          // número não invade a vizinha: no Geral perde casas, nos outros formatos vira ###
          const fit = info.general && Number.isFinite(info.n) ? shorterGeneral(g, info.n, avail) : null;
          text = fit || '#'.repeat(Math.max(1, Math.floor(avail / g.measureText('#').width)));
        } else if (!m) {
          // texto invade as vizinhas vazias, para o lado do alinhamento
          const need = width + 2 * pad;
          let w = cellW;
          const wOf = (k) => this.colX[k] - this.colX[k - 1];
          if (align === 'left') { while (w < need && c1 < this.N && this.isEmpty(r, c1 + 1)) { c1++; w += wOf(c1); } }
          else if (align === 'right') { while (w < need && c0 > 1 && this.isEmpty(r, c0 - 1)) { c0--; w += wOf(c0); } }
          else {
            while (w < need) {
              let grew = false;
              if (c1 < this.N && this.isEmpty(r, c1 + 1)) { c1++; w += wOf(c1); grew = true; }
              if (w < need && c0 > 1 && this.isEmpty(r, c0 - 1)) { c0--; w += wOf(c0); grew = true; }
              if (!grew) break;
            }
          }
        }
      }
      lines = [text];
    }
    const color = info.kind === 'formula' ? '808080' : info.color || font.color || '000000';
    return { r: rs, c: cs, r2: re, c2: ce, c0, c1, lines, text: lines.join('\n'), align, valign: xf.v || 'bottom', size, font: face + size + 'px ' + family, color: '#' + color, u: !!font.u, strike: !!font.strike, pad };
  }

  // ------------------------------------------------------------ desenho

  schedule() {
    if (!this.frame) this.frame = requestAnimationFrame(() => this.draw());
  }

  draw() {
    this.frame = 0;
    if (!this.active || !this.sheet) return;
    const dpr = window.devicePixelRatio || 1;
    if (this.canvas.width !== Math.round(this.scroller.clientWidth * dpr)) this.layoutAxes();
    const g = this.ctx;
    const W = this.scroller.clientWidth;
    const H = this.scroller.clientHeight;
    g.setTransform(dpr, 0, 0, dpr, 0, 0);
    g.fillStyle = '#ffffff';
    g.fillRect(0, 0, W, H);
    const colsF = this.visible(true, 'c');
    const colsS = this.visible(false, 'c');
    const rowsF = this.visible(true, 'r');
    const rowsS = this.visible(false, 'r');
    const x0 = this.headW;
    const xf = this.headW + this.FX;
    const y0 = this.headH;
    const yf = this.headH + this.FY;
    this.drawCells(rowsS, colsS, [xf, yf, W, H]);
    if (colsF.length) this.drawCells(rowsS, colsF, [x0, yf, xf, H]);
    if (rowsF.length) this.drawCells(rowsF, colsS, [xf, y0, W, yf]);
    if (rowsF.length && colsF.length) this.drawCells(rowsF, colsF, [x0, y0, xf, yf]);
    this.drawSelection(W, H);
    this.drawHeaders(colsF, colsS, rowsF, rowsS, W, H);
    // linha da divisão congelada
    g.fillStyle = '#9c9c9c';
    if (this.fc) g.fillRect(Math.round(xf) - 1, 0, 1, H);
    if (this.fr) g.fillRect(0, Math.round(yf) - 1, W, 1);
  }

  line(x1, y1, x2, y2) {
    const g = this.ctx;
    const dpr = window.devicePixelRatio || 1;
    const snap = (v) => (Math.round(v * dpr) + 0.5) / dpr;
    g.beginPath();
    if (x1 === x2) { g.moveTo(snap(x1), y1); g.lineTo(snap(x2), y2); } else { g.moveTo(x1, snap(y1)); g.lineTo(x2, snap(y2)); }
    g.stroke();
  }

  drawCells(rows, cols, clip) {
    if (!rows.length || !cols.length) return;
    const g = this.ctx;
    const s = this.sheet;
    const dpr = window.devicePixelRatio || 1;
    g.save();
    g.beginPath();
    g.rect(clip[0], clip[1], clip[2] - clip[0], clip[3] - clip[1]);
    g.clip();
    const cMin = cols[0];
    const cMax = cols[cols.length - 1];
    const rMin = rows[0];
    const rMax = rows[rows.length - 1];
    const rect = (r1, c1, r2, c2) => { const x = this.xOf(c1); const y = this.yOf(r1); return [x, y, this.xOf(c2) + this.colW(c2) - x, this.yOf(r2) + this.rowH(r2) - y]; };
    // 1. linhas de grade
    if (s.gridLines) {
      g.strokeStyle = GRID;
      g.lineWidth = 1 / dpr;
      const top = this.yOf(rMin);
      const bottom = this.yOf(rMax) + this.rowH(rMax);
      const left = this.xOf(cMin);
      const right = this.xOf(cMax) + this.colW(cMax);
      for (const c of cols) this.line(this.xOf(c) + this.colW(c) - 1 / dpr, top, this.xOf(c) + this.colW(c) - 1 / dpr, bottom);
      for (const r of rows) this.line(left, this.yOf(r) + this.rowH(r) - 1 / dpr, right, this.yOf(r) + this.rowH(r) - 1 / dpr);
    }
    // 2. preenchimentos; a área mesclada cobre as linhas de dentro
    for (const r of rows) {
      for (const c of cols) {
        const info = this.cell(r, c);
        if (!info || !info.xf || !info.xf.fill || this.mergeOf.has(r + ':' + c)) continue;
        g.fillStyle = '#' + info.xf.fill;
        g.fillRect(this.xOf(c), this.yOf(r), this.colW(c), this.rowH(r));
      }
    }
    const merges = s.merges.filter((m) => m.r2 >= rMin && m.r1 <= rMax && m.c2 >= cMin && m.c1 <= cMax);
    for (const m of merges) {
      const info = this.cell(m.r1, m.c1);
      const [x, y, w, hh] = rect(m.r1, m.c1, m.r2, m.c2);
      g.fillStyle = info && info.xf && info.xf.fill ? '#' + info.xf.fill : '#ffffff';
      g.fillRect(x, y, w - 1 / dpr, hh - 1 / dpr);
    }
    // 3. textos: os de fora da tela também, porque podem invadir a área visível
    const boxes = [];
    for (const r of rows) {
      for (let c = Math.max(1, cMin - 30); c <= Math.min(this.N, cMax + 30); c++) {
        const key = r + ':' + c;
        if (this.mergeOf.has(key)) continue;
        const b = this.textBox(r, c);
        if (b && b.c1 >= cMin && b.c0 <= cMax) boxes.push(b);
      }
    }
    for (const m of merges) { const b = this.textBox(m.r1, m.c1); if (b) boxes.push(b); }
    // o texto que invade a vizinha apaga a linha de grade por baixo dele
    for (const b of boxes) {
      if (b.c0 === b.c && b.c1 === b.c2) continue;
      for (let c = b.c0; c <= b.c1; c++) {
        const info = this.cell(b.r, c);
        g.fillStyle = info && info.xf && info.xf.fill ? '#' + info.xf.fill : '#ffffff';
        g.fillRect(this.xOf(c) - (c > b.c0 ? 1 / dpr : 0), this.yOf(b.r), this.colW(c), this.rowH(b.r) - 1 / dpr);
      }
    }
    // 4. bordas
    for (const r of rows) {
      for (const c of cols) {
        const info = this.cell(r, c);
        const border = info && info.xf && info.xf.border;
        if (border) this.drawBorder(border, this.xOf(c), this.yOf(r), this.colW(c), this.rowH(r));
      }
    }
    // 5. texto por cima de tudo, cortado no espaço que ele pode ocupar
    for (const b of boxes) this.drawText(b);
    g.restore();
  }

  drawBorder(border, x, y, w, hh) {
    const g = this.ctx;
    // as bordas caem sobre as linhas de grade da célula
    const L = Math.round(x) - 1;
    const R = Math.round(x + w) - 1;
    const T = Math.round(y) - 1;
    const B = Math.round(y + hh) - 1;
    for (const side of ['top', 'bottom', 'left', 'right']) {
      const b = border[side];
      if (!b) continue;
      const width = Number(b.sz) >= 18 ? 3 : Number(b.sz) >= 12 ? 2 : 1;
      g.strokeStyle = b.color && b.color !== 'auto' ? '#' + b.color : '#000000';
      g.lineWidth = width;
      g.setLineDash(DASH[b.val] || []);
      const off = width % 2 ? 0.5 : 0;
      for (const d of b.val === 'double' ? [-1, 1] : [0]) {
        g.beginPath();
        if (side === 'top') { g.moveTo(L, T + off + d); g.lineTo(R + 1, T + off + d); }
        else if (side === 'bottom') { g.moveTo(L, B + off + d); g.lineTo(R + 1, B + off + d); }
        else if (side === 'left') { g.moveTo(L + off + d, T); g.lineTo(L + off + d, B + 1); }
        else { g.moveTo(R + off + d, T); g.lineTo(R + off + d, B + 1); }
        g.stroke();
      }
    }
    g.setLineDash([]);
  }

  drawText(b) {
    const g = this.ctx;
    const x = this.xOf(b.c);
    const w = this.xOf(b.c2) + this.colW(b.c2) - x;
    const y = this.yOf(b.r);
    const hh = this.yOf(b.r2) + this.rowH(b.r2) - y;
    const cx0 = this.xOf(b.c0);
    const cx1 = this.xOf(b.c1) + this.colW(b.c1);
    g.save();
    g.beginPath();
    g.rect(cx0, y, cx1 - cx0 - 1, hh - 1);
    g.clip();
    g.font = b.font;
    g.fillStyle = b.color;
    g.strokeStyle = b.color;
    g.textBaseline = 'middle';
    g.textAlign = b.align;
    const lh = b.size * 1.22;
    const total = lh * b.lines.length;
    const z = this.zoom;
    let top = b.valign === 'top' ? y + z : b.valign === 'center' || b.valign === 'justify' || b.valign === 'distributed' ? y + (hh - total) / 2 : y + hh - total - z;
    const tx = b.align === 'left' ? x + b.pad : b.align === 'right' ? x + w - b.pad : x + w / 2;
    for (const text of b.lines) {
      const ty = top + lh / 2;
      g.fillText(text, tx, ty);
      if (b.u || b.strike) {
        const tw = g.measureText(text).width;
        const lx = b.align === 'left' ? tx : b.align === 'right' ? tx - tw : tx - tw / 2;
        g.lineWidth = Math.max(1, b.size / 14);
        if (b.u) { g.beginPath(); g.moveTo(lx, ty + b.size * 0.42); g.lineTo(lx + tw, ty + b.size * 0.42); g.stroke(); }
        if (b.strike) { g.beginPath(); g.moveTo(lx, ty); g.lineTo(lx + tw, ty); g.stroke(); }
      }
      top += lh;
    }
    g.restore();
  }

  drawSelection(W, H) {
    const g = this.ctx;
    const s = this.sel;
    const x1 = this.xOf(s.c1);
    const y1 = this.yOf(s.r1);
    const x2 = this.xOf(s.c2) + this.colW(s.c2);
    const y2 = this.yOf(s.r2) + this.rowH(s.r2);
    const am = this.mergeOf.get(s.ar + ':' + s.ac);
    const ax1 = this.xOf(am ? am.c1 : s.ac);
    const ay1 = this.yOf(am ? am.r1 : s.ar);
    const ax2 = this.xOf(am ? am.c2 : s.ac) + this.colW(am ? am.c2 : s.ac);
    const ay2 = this.yOf(am ? am.r2 : s.ar) + this.rowH(am ? am.r2 : s.ar);
    g.save();
    g.beginPath();
    g.rect(this.headW, this.headH, W - this.headW, H - this.headH);
    g.clip();
    if (x2 - x1 > ax2 - ax1 + 1 || y2 - y1 > ay2 - ay1 + 1) {
      g.beginPath();
      g.rect(x1, y1, x2 - x1, y2 - y1);
      g.rect(ax1, ay1, ax2 - ax1, ay2 - ay1);
      g.fillStyle = 'rgba(0, 0, 0, 0.08)';
      g.fill('evenodd');
    }
    g.strokeStyle = GREEN;
    g.lineWidth = 2;
    g.strokeRect(Math.round(x1) - 0.5, Math.round(y1) - 0.5, Math.round(x2 - x1), Math.round(y2 - y1));
    // alça de preencher no canto
    g.fillStyle = '#ffffff';
    g.fillRect(Math.round(x2) - 4, Math.round(y2) - 4, 7, 7);
    g.fillStyle = GREEN;
    g.fillRect(Math.round(x2) - 3, Math.round(y2) - 3, 5, 5);
    g.restore();
  }

  drawHeaders(colsF, colsS, rowsF, rowsS, W, H) {
    const g = this.ctx;
    const s = this.sel;
    const z = this.zoom;
    const dpr = window.devicePixelRatio || 1;
    const font = (s && this.sheet.font) || {};
    g.fillStyle = HEAD_BG;
    g.fillRect(0, 0, W, this.headH);
    g.fillRect(0, 0, this.headW, H);
    g.textBaseline = 'middle';
    g.textAlign = 'center';
    const face = 11 * (96 / 72) * z * 0.95 + 'px ' + fontStack(font.name || 'Calibri');
    const fullRows = s.r1 === 1 && s.r2 >= this.M;
    const fullCols = s.c1 === 1 && s.c2 >= this.N;
    const band = (list, frozen, isCol) => {
      g.save();
      g.beginPath();
      if (isCol) g.rect(frozen ? this.headW : this.headW + this.FX, 0, frozen ? this.FX : W, this.headH);
      else g.rect(0, frozen ? this.headH : this.headH + this.FY, this.headW, frozen ? this.FY : H);
      g.clip();
      for (const k of list) {
        const a = isCol ? this.xOf(k) : this.yOf(k);
        const size = isCol ? this.colW(k) : this.rowH(k);
        const on = isCol ? k >= s.c1 && k <= s.c2 : k >= s.r1 && k <= s.r2;
        const whole = isCol ? fullRows : fullCols;
        if (on) {
          g.fillStyle = whole ? '#c9c9c9' : HEAD_SEL;
          if (isCol) g.fillRect(a, 0, size, this.headH); else g.fillRect(0, a, this.headW, size);
          g.fillStyle = GREEN;
          if (isCol) g.fillRect(a, this.headH - 2, size, 2); else g.fillRect(this.headW - 2, a, 2, size);
        }
        g.strokeStyle = HEAD_LINE;
        g.lineWidth = 1 / dpr;
        if (isCol) this.line(a + size - 1 / dpr, 0, a + size - 1 / dpr, this.headH); else this.line(0, a + size - 1 / dpr, this.headW, a + size - 1 / dpr);
        g.font = (on ? 'bold ' : '') + face;
        g.fillStyle = on ? GREEN : HEAD_TEXT;
        if (isCol) g.fillText(colName(k), a + size / 2, this.headH / 2 + 0.5); else g.fillText(String(k), this.headW / 2, a + size / 2 + 0.5);
      }
      g.restore();
    };
    band(colsF, true, true);
    band(colsS, false, true);
    band(rowsF, true, false);
    band(rowsS, false, false);
    g.fillStyle = HEAD_LINE;
    g.fillRect(0, this.headH - 1, W, 1);
    g.fillRect(this.headW - 1, 0, 1, H);
    // canto com o triângulo de selecionar tudo
    g.fillStyle = HEAD_BG;
    g.fillRect(0, 0, this.headW - 1, this.headH - 1);
    g.fillStyle = '#b4b4b4';
    g.beginPath();
    g.moveTo(this.headW - 4, this.headH - 4 - 10 * z);
    g.lineTo(this.headW - 4, this.headH - 4);
    g.lineTo(this.headW - 4 - 10 * z, this.headH - 4);
    g.closePath();
    g.fill();
  }

  // ------------------------------------------------------------ seleção

  // amplia o intervalo até cobrir inteiras as áreas mescladas que ele toca
  expand(r1, c1, r2, c2) {
    let grew = true;
    while (grew) {
      grew = false;
      for (const m of this.sheet.merges) {
        if (m.r2 < r1 || m.r1 > r2 || m.c2 < c1 || m.c1 > c2) continue;
        if (m.r1 < r1) { r1 = m.r1; grew = true; }
        if (m.c1 < c1) { c1 = m.c1; grew = true; }
        if (m.r2 > r2) { r2 = m.r2; grew = true; }
        if (m.c2 > c2) { c2 = m.c2; grew = true; }
      }
    }
    return [r1, c1, r2, c2];
  }

  select(ar, ac, r2 = ar, c2 = ac, quiet) {
    const m = this.mergeOf.get(ar + ':' + ac);
    if (m) { ar = m.r1; ac = m.c1; }
    const [a, b, c, d] = this.expand(Math.min(ar, r2), Math.min(ac, c2), Math.max(ar, r2), Math.max(ac, c2));
    this.sel = { r1: a, c1: b, r2: c, c2: d, ar, ac };
    if (!quiet) { this.updateBars(); this.schedule(); }
  }

  updateBars() {
    const s = this.sel;
    this.nameBox.value = colName(s.ac) + s.ar;
    const info = this.cell(s.ar, s.ac);
    this.formula.textContent = info ? info.raw : '';
    this.formula.title = info ? info.raw : '';
    // Média, Contagem e Soma da seleção, como na barra de status do Excel
    let count = 0;
    let nums = 0;
    let sum = 0;
    const size = (s.r2 - s.r1 + 1) * (s.c2 - s.c1 + 1);
    if (size > 1) {
      const take = (info2) => { if (!info2 || !info2.text) return; count++; if (info2.kind === 'num' && Number.isFinite(info2.n)) { nums++; sum += info2.n; } };
      if (size > 200000) {
        for (const [key, info2] of this.sheet.cells) { const [r, c] = key.split(':').map(Number); if (r >= s.r1 && r <= s.r2 && c >= s.c1 && c <= s.c2) take(info2); }
      } else for (let r = s.r1; r <= s.r2; r++) for (let c = s.c1; c <= s.c2; c++) take(this.cell(r, c));
    }
    const parts = [];
    if (nums) parts.push('Média: ' + fmtStat.format(Number((sum / nums).toPrecision(15))));
    if (count > 1 || (count && size > 1)) parts.push('Contagem: ' + count);
    if (nums) parts.push('Soma: ' + fmtStat.format(Number(sum.toPrecision(15))));
    this.statsEl.textContent = size > 1 ? parts.join('    ') : '';
  }

  // rola só o necessário para a célula ativa aparecer inteira
  reveal(r, c) {
    const se = this.scroller;
    if (c > this.fc) {
      const left = this.colX[c - 1] - this.FX;
      const right = this.colX[c] - this.FX;
      const room = se.clientWidth - this.headW - this.FX;
      if (left < se.scrollLeft) se.scrollLeft = left;
      else if (right > se.scrollLeft + room) se.scrollLeft = right - room;
    }
    if (r > this.fr) {
      const top = this.rowY[r - 1] - this.FY;
      const bottom = this.rowY[r] - this.FY;
      const room = se.clientHeight - this.headH - this.FY;
      if (top < se.scrollTop) se.scrollTop = top;
      else if (bottom > se.scrollTop + room) se.scrollTop = bottom - room;
    }
  }

  step(r, c, dr, dc) {
    const m = this.mergeOf.get(r + ':' + c);
    if (m) { if (dr > 0) r = m.r2; if (dr < 0) r = m.r1; if (dc > 0) c = m.c2; if (dc < 0) c = m.c1; }
    do { r += dr; c += dc; } while (r >= 1 && c >= 1 && r <= this.M && c <= this.N && ((dr && !this.rowH(r)) || (dc && !this.colW(c))));
    return [Math.max(1, Math.min(this.M, r)), Math.max(1, Math.min(this.N, c))];
  }

  // Ctrl+seta: vai até a borda do bloco de dados, como no Excel
  edge(r, c, dr, dc) {
    const filled = (rr, cc) => !!(this.cell(rr, cc) && this.cell(rr, cc).text);
    let [nr, nc] = this.step(r, c, dr, dc);
    if (filled(r, c) && filled(nr, nc)) {
      for (;;) { const [a, b] = this.step(nr, nc, dr, dc); if ((a === nr && b === nc) || !filled(a, b)) break; nr = a; nc = b; }
      return [nr, nc];
    }
    for (;;) { if (filled(nr, nc)) return [nr, nc]; const [a, b] = this.step(nr, nc, dr, dc); if (a === nr && b === nc) return [nr, nc]; nr = a; nc = b; if (nr > this.sheet.maxR + 1 && dr > 0) return [this.M, nc]; if (nc > this.sheet.maxC + 1 && dc > 0) return [nr, this.N]; }
  }

  move(dr, dc, extend, jump) {
    const s = this.sel;
    // estendendo, anda a ponta oposta à célula ativa
    const fromR = extend ? (s.ar === s.r1 ? s.r2 : s.r1) : s.ar;
    const fromC = extend ? (s.ac === s.c1 ? s.c2 : s.c1) : s.ac;
    const [r, c] = jump ? this.edge(fromR, fromC, dr, dc) : this.step(fromR, fromC, dr, dc);
    if (extend) this.select(s.ar, s.ac, r, c); else this.select(r, c);
    this.reveal(r, c);
  }

  onKey(e) {
    const mod = e.ctrlKey || e.metaKey;
    const key = e.key;
    const done = () => { e.preventDefault(); e.stopPropagation(); };
    if (mod && (key === 'c' || key === 'C')) { done(); this.copy(); return; }
    if (mod && (key === 'a' || key === 'A')) { done(); this.select(1, 1, this.M, this.N); return; }
    if (mod && key === 'PageDown') { done(); this.setSheet(this.index + 1); return; }
    if (mod && key === 'PageUp') { done(); this.setSheet(this.index - 1); return; }
    if (mod && key === 'Home') { done(); this.select(this.fr + 1, this.fc + 1); this.scroller.scrollLeft = 0; this.scroller.scrollTop = 0; return; }
    if (mod && key === 'End') { done(); this.select(this.sheet.maxR || 1, this.sheet.maxC || 1); this.reveal(this.sheet.maxR || 1, this.sheet.maxC || 1); return; }
    const dirs = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (dirs[key]) { done(); this.move(dirs[key][0], dirs[key][1], e.shiftKey, mod); return; }
    if (key === 'Tab') { done(); this.move(0, e.shiftKey ? -1 : 1, false, false); return; }
    if (key === 'Enter') { done(); this.move(e.shiftKey ? -1 : 1, 0, false, false); return; }
    if (key === 'Home' && !mod) { done(); this.select(this.sel.ar, 1); this.reveal(this.sel.ar, 1); return; }
    if (key === 'PageDown' || key === 'PageUp') {
      done();
      const rows = Math.max(1, this.visible(false, 'r').length - 1);
      this.move((key === 'PageDown' ? 1 : -1) * rows, 0, e.shiftKey, false);
    }
  }

  // ------------------------------------------------------------ mouse

  onDown(e) {
    if (e.button !== 0 || !this.sheet) return;
    const box = this.scroller.getBoundingClientRect();
    const x = e.clientX - box.left;
    const y = e.clientY - box.top;
    // clique na barra de rolagem fica com ela
    if (x >= this.scroller.clientWidth || y >= this.scroller.clientHeight) return;
    e.preventDefault();
    this.focus();
    const r = this.rowAt(y);
    const c = this.colAt(x);
    if (y < this.headH && x < this.headW) { this.select(1, 1, this.M, this.N); return; }
    if (y < this.headH) { this.drag = { mode: 'col', from: e.shiftKey ? this.sel.ac : c }; this.select(1, this.drag.from, this.M, c); this.sel.ar = 1; this.sel.ac = this.drag.from; this.updateBars(); }
    else if (x < this.headW) { this.drag = { mode: 'row', from: e.shiftKey ? this.sel.ar : r }; this.select(this.drag.from, 1, r, this.N); this.sel.ar = this.drag.from; this.sel.ac = 1; this.updateBars(); }
    else if (e.shiftKey) { this.drag = { mode: 'cell' }; this.select(this.sel.ar, this.sel.ac, r, c); }
    else { this.drag = { mode: 'cell' }; this.select(r, c); }
    window.addEventListener('mousemove', this.onMove);
    window.addEventListener('mouseup', this.onUp);
  }

  dragTo(e) {
    if (!this.drag) return;
    const box = this.scroller.getBoundingClientRect();
    const x = e.clientX - box.left;
    const y = e.clientY - box.top;
    // arrastando para fora, a grade rola junto
    if (x > this.scroller.clientWidth - 8) this.scroller.scrollLeft += 24;
    else if (x < this.headW + this.FX && this.scroller.scrollLeft > 0 && this.drag.mode !== 'row') this.scroller.scrollLeft -= 24;
    if (y > this.scroller.clientHeight - 8) this.scroller.scrollTop += 24;
    else if (y < this.headH + this.FY && this.scroller.scrollTop > 0 && this.drag.mode !== 'col') this.scroller.scrollTop -= 24;
    const r = this.rowAt(Math.max(this.headH, Math.min(this.scroller.clientHeight - 1, y)));
    const c = this.colAt(Math.max(this.headW, Math.min(this.scroller.clientWidth - 1, x)));
    const s = this.sel;
    if (this.drag.mode === 'col') { this.select(1, this.drag.from, this.M, c); this.sel.ar = 1; this.sel.ac = this.drag.from; this.updateBars(); }
    else if (this.drag.mode === 'row') { this.select(this.drag.from, 1, r, this.N); this.sel.ar = this.drag.from; this.sel.ac = 1; this.updateBars(); }
    else this.select(s.ar, s.ac, r, c);
  }

  // ------------------------------------------------------------ copiar e zoom

  copyText() {
    const s = this.sel;
    const r2 = Math.min(s.r2, Math.max(this.sheet.maxR, s.r1));
    const c2 = Math.min(s.c2, Math.max(this.sheet.maxC, s.c1));
    const lines = [];
    for (let r = s.r1; r <= r2; r++) {
      if (!this.rowH(r)) continue;
      const row = [];
      for (let c = s.c1; c <= c2; c++) {
        if (!this.colW(c)) continue;
        const info = this.cell(r, c);
        const m = this.mergeOf.get(r + ':' + c);
        row.push(info && (!m || (m.r1 === r && m.c1 === c)) ? info.text : '');
      }
      lines.push(row.join('\t'));
    }
    return lines.join('\n');
  }

  copy() {
    const text = this.copyText();
    try { navigator.clipboard.writeText(text).catch(() => {}); } catch { /* sem área de transferência */ }
  }

  setZoom(z) {
    if (!this.sheet) return;
    z = Math.max(0.1, Math.min(4, Math.round(z * 100) / 100));
    if (Math.abs(z - this.zoom) < 0.001) { this.syncZoom(); return; }
    // a célula do canto continua no canto
    const c = this.colAt(this.headW + this.FX);
    const r = this.rowAt(this.headH + this.FY);
    this.zoom = z;
    this.layoutAxes();
    this.scroller.scrollLeft = c > this.fc + 1 ? this.colX[c - 1] - this.FX : 0;
    this.scroller.scrollTop = r > this.fr + 1 ? this.rowY[r - 1] - this.FY : 0;
    this.syncZoom();
    this.schedule();
  }

  syncZoom() {
    const pct = Math.round(this.zoom * 100);
    this.zoomRange.value = String(pct);
    this.zoomText.textContent = pct + '%';
  }
}
