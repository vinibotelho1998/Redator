// Bateria de testes que roda dentro do Redator. Quem sobe o programa e lê o
// resultado é o tests/rodar.mjs; este arquivo só usa o que a janela oferece.
(async () => {
  const FIX = window.__fixtures;
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const out = (...a) => console.log('LOG ' + a.map((x) => (typeof x === 'string' ? x : JSON.stringify(x))).join(' '));
  let ok = 0;
  let fail = 0;
  const pass = (name) => { ok++; out('OK', name); };
  const bad = (name, detail) => { fail++; out('FALHA', name + ':', typeof detail === 'string' ? detail : JSON.stringify(detail)); };
  const expect = (name, cond, detail) => (cond ? pass(name) : bad(name, detail || ''));
  const errs = [];
  window.addEventListener('error', (e) => errs.push('error: ' + (e.message || e)));
  window.addEventListener('unhandledrejection', (e) => errs.push('rejection: ' + ((e.reason && (e.reason.stack || e.reason.message)) || e.reason)));
  const origErr = console.error;
  console.error = (...a) => { errs.push('console.error: ' + a.map((x) => (x && x.stack) || String(x)).join(' ').slice(0, 400)); origErr.apply(console, a); };
  const sameBytes = (a, b) => {
    if (a.length !== b.length) return false;
    for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
    return true;
  };
  const diffLines = (a, b) => {
    const A = a.split('\n'), B = b.split('\n');
    const cnt = new Map();
    for (const l of A) cnt.set(l, (cnt.get(l) || 0) + 1);
    const added = [];
    for (const l of B) { const c = cnt.get(l) || 0; if (c > 0) cnt.set(l, c - 1); else added.push(l); }
    const removed = [];
    for (const [l, c] of cnt) for (let k = 0; k < c; k++) removed.push(l);
    return { removed, added };
  };
  const sig = (doc) => {
    const list = [];
    doc.forEach((n) => {
      if (n.type.name === 'paragraph' && !n.content.size && !n.attrs.pBdr) return;
      const md = n.attrs.md || {};
      list.push([n.type.name, n.attrs.styleId || '', n.attrs.numId ? 'L' + (n.attrs.ilvl || 0) : '', md.quote ? 'Q' : '', md.callout || '', n.textContent.replace(/\s+/g, ' ').trim()].join('|'));
    });
    return list;
  };

  try {
    const app = window.redator;
    for (let i = 0; i < 100 && !(app && app.view); i++) await sleep(100);
    const rt = window.__rt;
    const open = async (name) => {
      const p = FIX + name;
      const f = await host.readFile(p);
      app.pristine = true; app.dirty = false; app.filePath = null;
      await app.loadBytes(f.data, p, false);
      app.layout.runNow(8);
      return { p, bytes: f.data };
    };
    const insertAtStart = (view, match, text) => {
      let at = null;
      view.state.doc.descendants((n, pos) => {
        if (at != null) return false;
        if (n.isTextblock && n.textContent.includes(match)) {
          n.forEach((c, off) => { if (at == null && c.isText) at = pos + 1 + off; });
          return false;
        }
        return true;
      });
      if (at == null) throw new Error('trecho não encontrado: ' + match);
      const marks = view.state.doc.resolve(at).marks().filter((m) => m.type.name !== 'hyperlink');
      view.dispatch(view.state.tr.insert(at, view.state.schema.text(text, marks)));
    };
    const insertAtEnd = (view, match, text) => {
      let at = null;
      view.state.doc.descendants((n, pos) => {
        if (at != null) return false;
        if (n.isTextblock && n.textContent.includes(match)) { at = pos + 1 + n.content.size; return false; }
        return true;
      });
      if (at == null) throw new Error('trecho não encontrado: ' + match);
      view.dispatch(view.state.tr.insertText(text, at));
    };
    const chooseDialog = async (label) => {
      for (let i = 0; i < 120; i++) {
        const button = [...document.querySelectorAll('.dlg-overlay button')].find((b) => b.textContent.trim() === label);
        if (button) { button.click(); return true; }
        await sleep(25);
      }
      throw new Error('Botão de diálogo não encontrado: ' + label);
    };

    // 1. Markdown salvo sem mexer volta byte a byte igual
    for (const name of ['nota-obsidian.md', 'readme-simples.md', 'readme-crlf.md']) {
      const { p, bytes } = await open(name);
      const { data } = await app.serialize('md', p);
      expect('md sem edição igual ao original: ' + name, sameBytes(data, bytes), { tamanhoOriginal: bytes.length, tamanhoGravado: data.length, inicio: new TextDecoder().decode(data).slice(0, 200) });
    }

    // 2. Markdown editado troca só as linhas editadas
    {
      const { p, bytes } = await open('nota-obsidian.md');
      const orig = new TextDecoder().decode(bytes);
      const v = app.view;
      insertAtStart(v, 'Parágrafo com', 'EDITADO ');
      insertAtStart(v, 'Corpo do callout', 'X ');
      insertAtEnd(v, 'outro subitem', ' Z');
      insertAtEnd(v, 'return a + b', ' // fim');
      let cellPos = null;
      v.state.doc.descendants((n, pos) => { if (cellPos == null && n.type.name === 'table_cell' && n.textContent === 'a') cellPos = pos; return cellPos == null; });
      v.dispatch(v.state.tr.insertText('2', cellPos + 2 + 1));
      const text = new TextDecoder().decode((await app.serialize('md', p)).data);
      const d = diffLines(orig, text);
      const want = {
        removed: ['Parágrafo com **negrito**, *itálico*, __negrito com sublinhado__, _itálico com sublinhado_,', '~~tachado~~ e `código em linha`. A linha foi quebrada no meio de propósito,', 'como muita gente faz em arquivos de documentação.',
          '> Corpo do callout com `código` e [[link]].', '  * outro subitem', '\treturn a + b; // tabulação no começo', '| a      |    b     |         c |'],
        added: ['EDITADO Parágrafo com **negrito**, *itálico*, **negrito com sublinhado**, *itálico com sublinhado*, ~~tachado~~ e `código em linha`. A linha foi quebrada no meio de propósito, como muita gente faz em arquivos de documentação.',
          '> X Corpo do callout com `código` e [[link]].', '  * outro subitem Z', '\treturn a + b; // tabulação no começo // fim', '| a2 | b | c |'],
      };
      const sameSet = (x, y) => x.length === y.length && [...x].sort().join('\n') === [...y].sort().join('\n');
      expect('md editado muda só as linhas editadas', sameSet(d.removed, want.removed) && sameSet(d.added, want.added), d);
      const back = await rt.readMarkdown(new TextEncoder().encode(text), p);
      const s1 = sig(v.state.doc), s2 = sig(back.doc);
      const first = s1.findIndex((s, i) => s !== s2[i]);
      expect('md editado relido com a mesma estrutura', first < 0 && s1.length === s2.length, { i: first, editado: s1[first], relido: s2[first] });
    }

    // 3. Estrutura do Markdown: callouts, links do Obsidian, anexo e comentário
    {
      await open('nota-obsidian.md');
      const doc = app.view.state.doc;
      let callouts = 0, heads = 0, wiki = 0, img = null, raw = 0, front = 0;
      doc.descendants((n) => {
        if (n.type.name === 'paragraph' && n.attrs.md && n.attrs.md.callout) { callouts++; if (n.attrs.md.head) heads++; }
        if (n.type.name === 'paragraph' && n.attrs.styleId === 'FrontMatter') front++;
        if (n.isText && n.marks.some((m) => m.type.name === 'hyperlink' && /^wiki:/.test(m.attrs.href || ''))) wiki++;
        if (n.type.name === 'drawing') img = n.attrs;
        if (n.type.name === 'opaque_block' && n.attrs.kind === 'md') raw++;
        return true;
      });
      expect('md: propriedades do Obsidian viram bloco próprio', front === 5, { front });
      expect('md: três callouts reconhecidos', heads === 3 && callouts >= 5, { heads, callouts });
      expect('md: links [[...]] reconhecidos', wiki >= 4, { wiki });
      expect('md: anexo ![[...]] encontrado com tamanho', !!img && /figura\.png/.test(img.src || '') && img.cx > 0, img);
      expect('md: comentário e definição de link preservados', raw >= 2, { raw });
      const found = host.findNote ? await host.findNote(FIX + 'nota-obsidian.md', 'figura.png') : null;
      expect('busca de nota no cofre', !!found && /figura\.png$/i.test(found), { found });
    }

    // 4. Texto em Windows-1252 com CRLF e tabulações volta igual
    {
      const { p, bytes } = await open('texto-ansi.txt');
      const { data } = await app.serialize('txt', p);
      expect('txt Windows-1252 sem edição igual ao original', sameBytes(data, bytes), { original: bytes.length, gravado: data.length });
      const docx = await rt.writeDocx(app.model, app.view.state.doc, { author: 'Teste' });
      const stylesXml = await (await rt.JSZip.loadAsync(docx)).file('word/styles.xml').async('string');
      expect('txt salvo como docx leva o estilo de texto simples', stylesXml.includes('w:styleId="PlainTextNotepad"'));
    }

    // 3b. PDF: vira documento editável com títulos, tabela, imagem e lista, na ordem de leitura
    {
      const { p } = await open('relatorio.pdf');
      const doc = app.view.state.doc;
      const text = doc.textBetween(0, doc.content.size, '\n', ' ');
      let heads = 0, tables = 0, imgs = 0, bullets = 0, rows = 0, cells = 0, shaded = 0;
      doc.descendants((n) => {
        if (n.type.name === 'paragraph' && n.attrs.outlineLvl != null) heads++;
        if (n.type.name === 'table') { tables++; rows += n.childCount; n.forEach((r) => { cells += r.childCount; r.forEach((c) => { if (c.attrs.shd) shaded++; }); }); }
        if (n.type.name === 'drawing') imgs++;
        if (n.type.name === 'paragraph' && n.attrs.numId) bullets++;
        return true;
      });
      const at = (s) => text.indexOf(s);
      expect('pdf: texto na ordem de leitura', at('Relatório de Atividades') >= 0 && at('Relatório de Atividades') < at('Indicadores do trimestre') && at('Indicadores do trimestre') < at('Próximos passos'), text.slice(0, 200));
      expect('pdf: títulos, tabela 5x4 com cores, gráfico e lista', heads >= 4 && tables === 1 && rows === 5 && cells === 20 && shaded >= 8 && imgs === 1 && bullets === 3, { heads, tables, rows, cells, shaded, imgs, bullets });
      expect('pdf: abre convertido e salvar pede um .docx', app.format === 'docx' && !app.filePath && app.importPath === p && app.importKind === 'pdf', { format: app.format, importPath: app.importPath });
      const docx = await rt.writeDocx(app.model, doc, { author: 'Teste' });
      expect('pdf salvo como docx sem XML inválido', (await rt.validateZip(docx)).length === 0);
      app.pristine = true; app.dirty = false; app.filePath = null; app.importPath = null;
    }

    // 3b2. PDF digitalizado: abre como imagem e o reconhecimento de texto do Windows lê a página
    {
      const p = FIX + 'digitalizado.pdf';
      const f = await host.readFile(p);
      const count = (doc) => { let n = 0; doc.descendants((x) => { if (x.type.name === 'drawing') n++; return true; }); return n; };
      const plain = await app.readPdfBytes(f.data, p);
      expect('pdf digitalizado: abre como imagem e é reconhecido como escaneado', plain.scanned === 1 && count(plain.doc) === 1, { scanned: plain.scanned, imagens: count(plain.doc) });
      let res = null;
      let err = null;
      try { res = await app.readPdfBytes(f.data, p, { ocr: true }); } catch (e) { err = e.message; }
      if (err && /instalado|só existe no Windows|não respondeu/.test(err)) pass('pdf digitalizado: sem reconhecimento de texto nesta máquina, conferência pulada (' + err + ')');
      else {
        const text = res ? res.doc.textBetween(0, res.doc.content.size, '\n', ' ') : '';
        expect('pdf digitalizado: texto reconhecido vira parágrafos editáveis', /Indicadores/i.test(text) && /trimestre/i.test(text) && /Resumo/i.test(text) && count(res.doc) === 0, { err, inicio: text.slice(0, 200) });
      }
    }

    // 3c. CSV vira tabela e volta igual; editar uma célula muda só a linha dela
    {
      const { p, bytes } = await open('planilha.csv');
      const table = app.view.state.doc.firstChild;
      const cell = (r, c) => table.child(r).child(c).textContent;
      expect('csv: abre como tabela', app.format === 'csv' && table.type.name === 'table' && table.childCount === 6 && table.firstChild.childCount === 4, { format: app.format, tipo: table.type.name, linhas: table.childCount });
      expect('csv: aspas, separador no texto e quebra de linha na célula', cell(1, 3) === 'Capa dura; 200 folhas' && cell(3, 0) === 'Mochila "Aventura"' && cell(3, 3).includes('segunda-feira') && cell(4, 3) === '', [cell(1, 3), cell(3, 0), cell(3, 3)]);
      const { data } = await app.serialize('csv', p);
      expect('csv sem edição igual ao original', sameBytes(data, bytes), new TextDecoder().decode(data).slice(0, 200));
      let at = null;
      app.view.state.doc.descendants((n, pos) => { if (at == null && n.type.name === 'table_cell' && n.textContent === '25') at = pos; return at == null; });
      app.view.dispatch(app.view.state.tr.insertText('0', at + 4));
      const text = new TextDecoder().decode((await app.serialize('csv', p)).data);
      const d = diffLines(new TextDecoder().decode(bytes), text);
      expect('csv editado muda só a linha editada', d.removed.length === 1 && d.added.length === 1 && d.added[0] === 'Caneta azul;250;2,30;\r', d);
      app.pristine = true; app.dirty = false; app.filePath = null;
    }

    // 3c2. XLSX abre convertido para ver: aba aberta primeiro, ocultas de fora, formato de cada célula
    {
      const fmt = (v, code) => rt.formatXlsxNumber(v, code).text;
      const casos = [
        [1234.5, '#,##0.00', '1.234,50'], [0.398, '0.0%', '39,8%'], [0.0525, '0.0%', '5,3%'], [46331, 'dd/mm/yyyy', '05/11/2026'],
        [46331.5, 'dd/mm/yyyy hh:mm', '05/11/2026 12:00'], [46331, 'd "de" mmmm "de" yyyy', '5 de novembro de 2026'], [0.75, 'h:mm AM/PM', '6:00 PM'],
        [1.5, '[h]:mm:ss', '36:00:00'], [1500, '"R$" #,##0.00', 'R$ 1.500,00'], [-1500, '"R$" #,##0.00', '-R$ 1.500,00'],
        [0, '_-"R$" * #,##0.00_-;-"R$" * #,##0.00_-;_-"R$" * "-"??_-;_-@_-', 'R$ -'], [-42, '#,##0;[Red](#,##0)', '(42)'],
        [123456, '0.00E+00', '1,23E+05'], [40402740000179, 'General', '4,04027E+13'], [0.3981270352, 'General', '0,3981270352'], [7, '000', '007'],
        [1.005, '0.00', '1,01'], [2.675, '#,##0.00', '2,68'], [0.145 * 3, '0.00', '0,44'],
      ];
      const errados = casos.filter(([v, code, want]) => fmt(v, code) !== want).map(([v, code, want]) => [v, code, want, fmt(v, code)]);
      expect('xlsx: formatos de número, data, hora e moeda como o Excel mostra', errados.length === 0, errados);
      expect('xlsx: seção [Red] pinta o negativo de vermelho', rt.formatXlsxNumber(-42, '#,##0;[Red](#,##0)').color === 'FF0000');
      const perto = (a, b) => [0, 2, 4].every((i) => Math.abs(parseInt(a.substr(i, 2), 16) - parseInt(b.substr(i, 2), 16)) <= 2);
      expect('xlsx: tint clareia e escurece a cor do tema', perto(rt.xlsxTint('4472C4', 0.5999), 'B4C6E7') && perto(rt.xlsxTint('4472C4', -0.25), '2F5597'), [rt.xlsxTint('4472C4', 0.5999), rt.xlsxTint('4472C4', -0.25)]);

      await open('planilha.xlsx');
      const doc = app.view.state.doc;
      const all = doc.textBetween(0, doc.content.size, '\n', ' ');
      const heads = [];
      const tables = [];
      doc.forEach((n) => { if (n.type.name === 'table') tables.push(n); else if (n.attrs.styleId && n.textContent) heads.push(n.textContent); });
      await sleep(400);
      expect('xlsx: abre convertido, no modo planilha', app.importKind === 'xlsx' && app.format === 'docx' && app.sheetView.active && app.root.classList.contains('sheet-mode'), { kind: app.importKind, format: app.format, ativo: app.sheetView.active });
      expect('xlsx: a aba aberta no Excel vem primeiro e a oculta fica de fora', heads.join('|') === 'Resumo|Notas' && tables.length === 2 && !/Listas|não deve aparecer/.test(all), heads);
      expect('xlsx: linha e coluna ocultas ficam de fora', !/Oculta|segredo/.test(all) && /depois/.test(all), all.slice(0, 300));
      const t = tables[0];
      const row = (k) => { const out = []; t.child(k).forEach((c) => out.push(c)); return out; };
      expect('xlsx: letras das colunas no topo, sem a F oculta', row(0).map((c) => c.textContent).join('|') === '|A|B|C|D|E|G', row(0).map((c) => c.textContent));
      const nums = [];
      t.forEach((r, _o, k) => { if (k) nums.push(r.firstChild.textContent); });
      expect('xlsx: números das linhas na primeira coluna, sem a 6 oculta', nums.join('|') === '1|2|3|4|5|7|8', nums);
      const achar = (txt) => { let hit = null; t.descendants((n) => { if (!hit && n.type.name === 'table_cell' && n.textContent === txt) hit = n; return !hit; }); return hit; };
      const valores = ['1.234,50', '39,8%', '05/11/2026', '12', '2.469,00', '5,3%', 'VERDADEIRO', '0,3981270352', '#DIV/0!', 'R$ 1.500,00', '(42)'];
      const faltam = valores.filter((v) => !achar(v));
      expect('xlsx: valores já calculados no formato de cada célula', faltam.length === 0, faltam);
      const titulo = achar('Relatório de vendas');
      const grupo = achar('Grupo');
      expect('xlsx: células mescladas na largura e na altura', titulo && titulo.attrs.colspan === 3 && grupo && grupo.attrs.rowspan === 2, { titulo: titulo && titulo.attrs.colspan, grupo: grupo && grupo.attrs.rowspan });
      const produto = achar('Produto');
      const bold = produto && produto.firstChild.firstChild && produto.firstChild.firstChild.marks.some((m) => m.type.name === 'b');
      expect('xlsx: negrito, preenchimento do tema e de cor fixa', bold && produto.attrs.shd.fill === 'D9E2F3' && titulo.attrs.shd && perto(titulo.attrs.shd.fill, 'B4C6E7'), { bold, produto: produto && produto.attrs.shd, titulo: titulo && titulo.attrs.shd });
      const negativo = achar('(42)');
      const vermelho = negativo && negativo.firstChild.firstChild.marks.some((m) => m.type.name === 'color' && m.attrs.a.val === 'FF0000');
      let mochila = null;
      t.descendants((n) => { if (!mochila && n.type.name === 'table_cell' && n.textContent.startsWith('Mochila')) mochila = n; return !mochila; });
      expect('xlsx: negativo em vermelho e quebra de linha dentro da célula', vermelho && mochila && mochila.firstChild.childCount === 3 && achar('1.234,50').firstChild.attrs.jc === 'right', { vermelho, mochila: mochila && mochila.firstChild.childCount });
      const caderno = achar('Caderno');
      const regras = [];
      t.forEach((r) => regras.push(r.attrs.hRule));
      expect('xlsx convertido: texto quebra dentro da célula e a linha cresce, sem cortar', caderno && !caderno.attrs.noWrap && regras.every((h) => h !== 'exact') && t.child(2).attrs.height === 600, { caderno: caderno && caderno.attrs.noWrap, regras: [...new Set(regras)], altura: t.child(2).attrs.height });
      const encolhe = achar('Texto comprido que encolhe');
      const tamanho = encolhe && encolhe.firstChild.firstChild.marks.find((m) => m.type.name === 'sz');
      expect('xlsx convertido: reduzir para caber não deixa a letra ilegível', tamanho && tamanho.attrs.val === 22, tamanho && tamanho.attrs.val);
      expect('xlsx convertido: bloco mesclado de várias linhas fica no meio da altura', grupo.attrs.vAlign === 'center' && caderno.attrs.vAlign === 'bottom', [grupo.attrs.vAlign, caderno.attrs.vAlign]);
      expect('xlsx: abre só para leitura, sem cursor de edição', app.documentReadOnly === true && app.view.editable === false, { leitura: app.documentReadOnly, editavel: app.view.editable });
      // a grade do modo planilha
      const sv = app.sheetView;
      const shown = (el) => !!el && getComputedStyle(el).display !== 'none' && el.getClientRects().length > 0;
      expect('planilha: grade no lugar da página, sem a faixa, a régua e a página do Word', shown(sv.el) && !shown(app.ribbon.el) && !shown(app.scrollEl) && !shown(app.status.el) && !shown(document.querySelector('.ruler')),
        { grade: shown(sv.el), faixa: shown(app.ribbon.el), pagina: shown(app.scrollEl) });
      const abas = sv.tabBtns.map((b) => b.textContent);
      expect('planilha: abas embaixo na ordem do Excel, com a que estava aberta marcada', abas.join('|') === 'Resumo|Notas' && sv.tabBtns[0].classList.contains('active') && sv.sheet.name === 'Resumo', abas);
      expect('planilha: célula ativa, linhas congeladas e barra de fórmula vêm do arquivo', sv.nameBox.value === 'B3' && sv.formula.textContent === '1234,5' && sv.fr === 2 && sv.fc === 0, { nome: sv.nameBox.value, formula: sv.formula.textContent, congeladas: [sv.fr, sv.fc] });
      sv.select(4, 2);
      expect('planilha: a barra de fórmula mostra a fórmula da célula', sv.nameBox.value === 'B4' && sv.formula.textContent === '=B3*2', [sv.nameBox.value, sv.formula.textContent]);
      sv.select(3, 2, 4, 2);
      expect('planilha: Média, Contagem e Soma da seleção na barra de status', /Média: 1\.851,75/.test(sv.statsEl.textContent) && /Contagem: 2/.test(sv.statsEl.textContent) && /Soma: 3\.703,5/.test(sv.statsEl.textContent), sv.statsEl.textContent);
      sv.select(1, 2);
      expect('planilha: clicar numa célula mesclada seleciona a área inteira', sv.nameBox.value === 'A1' && sv.sel.c2 === 3 && sv.formula.textContent === 'Relatório de vendas', [sv.nameBox.value, sv.sel]);
      sv.select(3, 1);
      sv.scroller.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true, cancelable: true }));
      sv.scroller.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', shiftKey: true, bubbles: true, cancelable: true }));
      expect('planilha: setas andam e Shift+seta estende a seleção', sv.nameBox.value === 'B3' && sv.sel.r2 === 4 && sv.sel.c2 === 2, sv.sel);
      sv.select(3, 1, 4, 2);
      expect('planilha: copiar leva o texto como aparece, em colunas', sv.copyText() === 'Caderno\t1.234,50\nCaneta\t2.469,00', sv.copyText());
      sv.select(6, 1);
      expect('planilha: linha oculta é pulada', sv.rowH(6) === 0 && sv.nameBox.value === 'A6' && (() => { sv.select(5, 1); sv.move(1, 0); return sv.nameBox.value === 'A7'; })(), sv.nameBox.value);
      expect('planilha: fórmula compartilhada anda com a célula', rt.xlsxShift('IFERROR(G3/E3,0)', 1, 0) === 'IFERROR(G4/E4,0)' && rt.xlsxShift('$A$1+B2+LOG10(C1)', 1, 1) === '$A$1+C3+LOG10(D2)' && rt.xlsxShift('"B2"&B2', 2, 0) === '"B2"&B4');
      sv.setSheet(1);
      const vaza = sv.textBox(1, 1);
      const corta = sv.textBox(2, 1);
      const cheio = sv.textBox(3, 1);
      expect('planilha: texto sem quebra invade a vizinha vazia e é cortado na que tem valor', sv.sheet.name === 'Notas' && vaza && vaza.c1 > 1 && corta && corta.c1 === 1, { vaza: vaza && vaza.c1, corta: corta && corta.c1 });
      expect('planilha: número que não cabe na coluna vira ###', cheio && /^#+$/.test(cheio.text), cheio && cheio.text);
      sv.setZoom(1.5);
      expect('planilha: zoom na barra de status', sv.zoomText.textContent === '150%' && sv.zoomRange.value === '150', sv.zoomText.textContent);
      sv.setSheet(0);
      expect('planilha: voltar à aba guarda a seleção dela', sv.sheet.name === 'Resumo' && sv.nameBox.value === 'A7', sv.nameBox.value);
      expect('xlsx salvo como docx sem XML inválido', (await rt.validateZip(await rt.writeDocx(app.model, doc, { author: 'Teste' }))).length === 0);
      app.pristine = true; app.dirty = false; app.filePath = null;
      await open('planilha.csv');
      expect('xlsx: o próximo documento volta à página do Word, editável', app.viewMode === 'print' && !app.sheetView.active && !app.root.classList.contains('sheet-mode') && app.documentReadOnly === false && app.view.editable === true, { modo: app.viewMode, ativo: app.sheetView.active, leitura: app.documentReadOnly });
      app.pristine = true; app.dirty = false; app.filePath = null;
    }

    // 3d. EPUB, página MHT, e-mail e OpenDocument plano
    {
      const scan = (doc) => {
        const c = { imgs: [], bullets: 0, links: [], bold: [] };
        doc.descendants((n) => {
          if (n.type.name === 'drawing') c.imgs.push(n.attrs);
          if (n.type.name === 'paragraph' && n.attrs.numId) c.bullets++;
          if (n.isText) {
            const l = n.marks.find((m) => m.type.name === 'hyperlink');
            if (l) c.links.push([n.text, l.attrs.href]);
            if (n.marks.some((m) => m.type.name === 'b')) c.bold.push(n.text);
          }
          return true;
        });
        return c;
      };
      const para = (doc, t) => { let f = null; doc.forEach((n) => { if (!f && n.textContent === t) f = n; }); return f; };
      const textOf = (doc) => doc.textBetween(0, doc.content.size, '\n', ' ');

      let r = await open('livro.epub');
      let doc = app.view.state.doc;
      let c = scan(doc);
      const c1 = para(doc, 'Capítulo 1: O começo');
      const c2 = para(doc, 'Capítulo 2: O fim');
      expect('epub: capítulos na ordem, cada um numa página, com título', !!c1 && !!c2 && !!c1.attrs.styleId && c2.attrs.styleId === c1.attrs.styleId && c2.attrs.pageBreakBefore === true && textOf(doc).indexOf('O começo') < textOf(doc).indexOf('O fim'), { c1: c1 && c1.attrs.styleId, c2: c2 && c2.attrs });
      expect('epub: imagem de dentro do livro, lista e só o link externo', c.imgs.length === 1 && /^blob:/.test(c.imgs[0].src || '') && c.bullets === 2 && c.links.length === 1 && c.links[0][1] === 'https://example.com/', c);
      expect('epub: abre convertido com o título do livro', app.importKind === 'epub' && app.format === 'docx' && app.model.properties.title === 'Livro de Teste' && app.importPath === r.p, { kind: app.importKind, title: app.model.properties.title });
      expect('epub salvo como docx sem XML inválido', (await rt.validateZip(await rt.writeDocx(app.model, doc, { author: 'Teste' }))).length === 0);

      await open('pagina.mht');
      doc = app.view.state.doc;
      c = scan(doc);
      expect('mht: texto com acentos, imagem de dentro do arquivo e sem botões', textOf(doc).includes('Notícia arquivada') && textOf(doc).includes('ação, pão e você') && !textOf(doc).includes('Compartilhar') && c.imgs.length === 1 && c.imgs[0].cx > 0 && app.importKind === 'mht', { texto: textOf(doc).slice(0, 120), imgs: c.imgs.length });

      await open('mensagem.eml');
      doc = app.view.state.doc;
      c = scan(doc);
      const t = textOf(doc);
      expect('eml: assunto, remetente, corpo em HTML, imagem e anexo', doc.firstChild.textContent === 'Relatório de reunião ✔' && t.includes('De: João Silva <joao@example.com>') && t.includes('Para: Maria') && c.bold.includes('resumo') && c.imgs.length === 1 && t.includes('notas.txt'), { inicio: t.slice(0, 160), imgs: c.imgs.length, bold: c.bold });

      await open('documento.fodt');
      doc = app.view.state.doc;
      c = scan(doc);
      expect('fodt: título, negrito e imagem do XML', textOf(doc).includes('Documento plano') && c.bold.includes('negrito') && c.imgs.length === 1 && app.importKind === 'fodt' && app.format === 'odt', { texto: textOf(doc).slice(0, 80), bold: c.bold, imgs: c.imgs.length, fmt: app.format });
      app.pristine = true; app.dirty = false; app.filePath = null; app.importPath = null;
    }

    // 4a. Página salva da web: só o conteúdo
    {
      await open('pagina-salva.html');
      const doc = app.view.state.doc;
      const text = doc.textBetween(0, doc.content.size, '\n', ' ');
      const junk = ['SEM SCRIPT', 'MENU ESCONDIDO', 'BANNER ESCONDIDO', 'BOTAO', 'CAMPO DE BUSCA', 'OPCAO', 'ICONE', 'DECORACAO', 'rastreio'].filter((s) => text.includes(s));
      let imgs = 0, tables = 0;
      doc.descendants((n) => { if (n.type.name === 'drawing') imgs++; if (n.type.name === 'table') tables++; return true; });
      expect('html: página salva sem botões, scripts e partes escondidas', !junk.length && imgs === 0, { junk, imgs });
      expect('html: conteúdo da página mantido', ['Título do artigo', 'Primeiro parágrafo com negrito e um link.', 'Segundo parágrafo.', 'Gráfico de vendas', 'Item um', 'Item marcado'].every((s) => text.includes(s)) && tables === 1, text.slice(0, 300));
    }

    // 4c. Arquivo alterado por outro programa: recarrega sozinho; com alterações aqui, pergunta
    if (window.__tmp) {
      const p = window.__tmp + 'externo.md';
      const enc = (t) => new TextEncoder().encode(t);
      await host.writeFile(p, enc('# Nota\n\nPrimeira versão.\n'));
      app.pristine = true; app.dirty = false; app.filePath = null; app.importPath = null;
      await app.loadPath(p);
      await sleep(50);
      await host.writeFile(p, enc('# Nota\n\nSegunda versão, gravada por outro programa.\n'));
      await app.checkExternalChange();
      expect('arquivo alterado fora: recarrega sozinho', app.view.state.doc.textContent.includes('Segunda versão') && !app.dirty, app.view.state.doc.textContent);
      app.view.dispatch(app.view.state.tr.insertText('minha edição ', 2));
      await host.writeFile(p, enc('# Nota\n\nTerceira versão.\n'));
      const check = app.checkExternalChange();
      let dlg = null;
      for (let i = 0; i < 40 && !(dlg = document.querySelector('.dlg-overlay')); i++) await sleep(25);
      const keep = dlg && [...dlg.querySelectorAll('button')].find((b) => b.textContent.trim() === 'Manter as minhas');
      if (keep) keep.click();
      await check;
      expect('arquivo alterado fora com edição aqui: pergunta e mantém', !!keep && app.dirty && app.view.state.doc.textContent.includes('minha edição') && !app.view.state.doc.textContent.includes('Terceira'), { dialogo: !!dlg, texto: app.view.state.doc.textContent });
      const canceledSave = app.writeTo(p, 'md');
      await chooseDialog('Cancelar');
      const canceled = await canceledSave;
      const diskBefore = new TextDecoder().decode((await host.readFile(p)).data);
      expect('salvar com conflito: cancelar mantém ambas as versões', !canceled && app.dirty && diskBefore.includes('Terceira versão') && app.view.state.doc.textContent.includes('minha edição'));
      const overwriteSave = app.writeTo(p, 'md');
      await chooseDialog('Substituir');
      expect('salvar com conflito: substituição exige escolha explícita', await overwriteSave);
      await app.checkExternalChange();
      expect('gravação do próprio Redator não conta como mudança de fora', !document.querySelector('.dlg-overlay') && app.view.state.doc.textContent.includes('minha edição'));
      app.pristine = true; app.dirty = false; app.filePath = null;
    }

    // 4b. AutoRecuperação: a cópia guardada volta com as alterações
    {
      const { p, bytes } = await open('readme-crlf.md');
      insertAtStart(app.view, 'Um README comum', 'RECUPERADO ');
      const edited = app.view.state.doc.textContent;
      await app.saveRecovery(true);
      if (app.recoverJob) await app.recoverJob;
      const okMd = !!app.recoverId && await app.restoreRecovered(app.recoverId);
      expect('recuperação: md volta com a edição', okMd && app.view.state.doc.textContent === edited && app.format === 'md' && app.dirty && app.recovered && app.importPath === p && !app.filePath,
        { okMd, format: app.format, dirty: app.dirty, importPath: app.importPath });
      const text = new TextDecoder().decode((await app.serialize('md', p)).data);
      const d = diffLines(new TextDecoder().decode(bytes), text);
      expect('recuperação: md salvo muda só a linha editada', d.removed.length === 1 && d.added.length === 1 && d.added[0].startsWith('RECUPERADO Um README') && text.includes('\r\n'), d);
      await open('word.rtf');
      insertAtStart(app.view, 'Título principal', 'NOVO ');
      const t2 = app.view.state.doc.textContent;
      await app.saveRecovery(true);
      if (app.recoverJob) await app.recoverJob;
      const okRtf = await app.restoreRecovered(app.recoverId);
      expect('recuperação: rtf volta com a edição', okRtf && app.view.state.doc.textContent === t2 && app.format === 'rtf', { okRtf, format: app.format });
      await open('texto-ansi.txt');
      const firstText = app.view.state.doc.firstChild.textContent;
      insertAtStart(app.view, firstText.slice(0, 6), 'ÇÃO ');
      const t3 = app.view.state.doc.textContent;
      await app.saveRecovery(true);
      if (app.recoverJob) await app.recoverJob;
      const okTxt = await app.restoreRecovered(app.recoverId);
      const enc = app.model.extra.text && app.model.extra.text.encoding;
      expect('recuperação: txt volta como texto, na mesma codificação', okTxt && app.view.state.doc.textContent === t3 && app.format === 'txt' && enc === 'windows-1252', { okTxt, format: app.format, enc });
      const id = app.recoverId;
      app.markClean();
      await sleep(100);
      expect('recuperação: salvar apaga a cópia', (await host.takeRecovery(id)) === null);
      app.pristine = true; app.dirty = false; app.filePath = null; app.importPath = null;
    }

    // 5a. RTF no formato em que o Word grava
    {
      await open('word.rtf');
      const doc = app.view.state.doc;
      const text = doc.textBetween(0, doc.content.size, '\n', ' ');
      const has = (s) => text.includes(s);
      const count = (d) => {
        const c = { outline: 0, bold: 0, red: 0, hl: 0, links: 0, bullets: 0, numbers: 0, tables: 0, images: 0, notes: 0 };
        d.descendants((n) => {
          if (n.type.name === 'paragraph' && n.attrs.outlineLvl === 0) c.outline++;
          if (n.type.name === 'paragraph' && n.attrs.numId) { if (app.model.numbering.kindOf(n.attrs.numId, n.attrs.ilvl || 0) === 'bullet') c.bullets++; else c.numbers++; }
          if (n.type.name === 'table') c.tables++;
          if (n.type.name === 'drawing') c.images++;
          if (n.type.name === 'footnote_ref') c.notes++;
          if (n.isText) {
            if (n.marks.some((m) => m.type.name === 'b' && m.attrs.val)) c.bold++;
            if (n.marks.some((m) => m.type.name === 'color' && m.attrs.a && m.attrs.a.val === 'FF0000')) c.red++;
            if (n.marks.some((m) => m.type.name === 'highlight')) c.hl++;
            if (n.marks.some((m) => m.type.name === 'hyperlink' && m.attrs.href === 'https://example.com/')) c.links++;
          }
          return true;
        });
        return c;
      };
      const c1 = count(doc);
      expect('rtf: texto com acentos e unicode', has('acentuação: ação, pão, você') && has('Unicode: € e …') && has('Título principal'), text.slice(0, 300));
      expect('rtf: título, negrito, cor, realce e link', c1.outline === 1 && c1.bold >= 2 && c1.red >= 1 && c1.hl === 1 && c1.links === 1, c1);
      expect('rtf: listas, tabela, imagem e nota de rodapé', c1.bullets === 2 && c1.numbers === 2 && c1.tables === 1 && c1.images === 1 && c1.notes === 1, c1);
      const hdr = app.model.headerFor('header', 1, false);
      const ftr = app.model.headerFor('footer', 1, false);
      expect('rtf: cabeçalho e rodapé', !!hdr && /Cabeçalho de teste/.test(hdr.doc.textContent) && !!ftr && ftr.doc.textContent.includes('Página'), { hdr: hdr && hdr.doc.textContent, ftr: ftr && ftr.doc.textContent });
      const out = await rt.writeRtf(doc, app.model);
      const back = await rt.readRtf(new TextEncoder().encode(out));
      const t2 = back.doc.textBetween(0, back.doc.content.size, '\n', ' ');
      expect('rtf: ida e volta mantém o texto', t2.replace(/\s+/g, ' ').trim() === text.replace(/\s+/g, ' ').trim(), { antes: text.slice(0, 160), depois: t2.slice(0, 160) });
      const c2 = count(back.doc);
      expect('rtf: ida e volta mantém a estrutura', c2.outline === 1 && c2.bullets === 2 && c2.numbers === 2 && c2.tables === 1 && c2.images === 1 && c2.notes === 1 && c2.links === 1, c2);
      const docx = await rt.writeDocx(app.model, doc, { author: 'Teste' });
      expect('rtf salvo como docx sem XML inválido', (await rt.validateZip(docx)).length === 0);
    }
    // 5. docx: gravar, reler e gravar de novo dá o mesmo documento
    {
      await open('nota-obsidian.md');
      const b1 = await rt.writeDocx(app.model, app.view.state.doc, { author: 'Teste' });
      const bad1 = await rt.validateZip(b1);
      const r1 = await rt.readDocx(b1);
      const b2 = await rt.writeDocx(r1.model, r1.doc, { author: 'Teste' });
      const r2 = await rt.readDocx(b2);
      const d = rt.firstDiff(rt.normalize(r1.doc.toJSON()), rt.normalize(r2.doc.toJSON()));
      expect('docx gerado sem XML inválido', bad1.length === 0, bad1);
      expect('docx estável em ida e volta', !d, d);
      const b3 = await rt.writeDocx(app.model, app.view.state.doc, { author: 'Teste' });
      const media = async (b) => Object.keys((await rt.JSZip.loadAsync(b)).files).filter((f) => f.startsWith('word/media/')).length;
      const m1 = await media(b1), m3 = await media(b3);
      expect('gravar de novo não duplica imagens de link', m1 >= 1 && m3 === m1, { primeira: m1, segunda: m3 });
      app.pristine = true; app.dirty = false; app.filePath = null;
      await app.loadBytes(b2, FIX + 'gerado.docx', false);
      app.layout.runNow(8);
      expect('docx gerado abre e pagina', app.layout.pageCount >= 1 && app.view.state.doc.childCount > 20, { paginas: app.layout.pageCount });
      for (const fmt of ['odt', 'html', 'txt', 'md', 'rtf']) {
        try {
          const { data } = await app.serialize(fmt, FIX + 'saida.' + fmt);
          expect('exporta ' + fmt, data && data.length > 100, { tamanho: data && data.length });
        } catch (e) { bad('exporta ' + fmt, e.stack); }
      }
    }

    // 6. Paginação de um documento longo
    {
      app.pristine = true; app.dirty = false; app.filePath = null;
      await app.newDocument();
      const v = app.view;
      const schema = v.state.schema;
      const paras = [];
      for (let i = 0; i < 1500; i++) paras.push(schema.nodes.paragraph.create(null, schema.text('Linha ' + i + ' com texto suficiente para ocupar espaço na página e quebrar em algum momento.\tfim')));
      v.dispatch(v.state.tr.replaceWith(0, v.state.doc.content.size, paras));
      const t0 = performance.now();
      app.layout.runNow(10);
      const ms = performance.now() - t0;
      expect('pagina 1500 parágrafos rápido', app.layout.pageCount > 20 && ms < (window.__ci ? 15000 : 4000), { paginas: app.layout.pageCount, ms: Math.round(ms) });
      const t1 = performance.now();
      for (let k = 0; k < 20; k++) v.dispatch(v.state.tr.insertText('x', 5));
      app.layout.runNow(4);
      expect('digitação em documento longo', performance.now() - t1 < (window.__ci ? 12000 : 3000), { ms: Math.round(performance.now() - t1) });
    }

    // 7. Faixa de opções e caixas de diálogo não quebram
    {
      const before = errs.length;
      const v = app.view;
      v.dispatch(v.state.tr.setSelection(rt.TextSelection.create(v.state.doc, 2, 10)));
      for (const id of ['b', 'i', 'u', 'strike', 'sub', 'sup', 'bullets', 'numbering', 'indent', 'outdent', 'alignCenter', 'justify', 'alignLeft', 'marks', 'marks', 'clearFmt']) {
        const c = app.ribbon.controls.get(id);
        if (c) (c.el.querySelector('.rb-split-main') || c.el).click();
        await sleep(20);
      }
      for (const [name, arg] of [['font'], ['paragraph'], ['pageSetup'], ['find', 1], ['insertTable'], ['link'], ['wordCount'], ['symbol'], ['dateTime'], ['zoom'], ['options']]) {
        app.dialog(name, arg);
        await sleep(80);
        for (let k = 0; k < 3 && document.querySelector('.dlg-overlay'); k++) { document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })); await sleep(40); }
      }
      for (const tab of ['insert', 'layout', 'references', 'review', 'view', 'home']) { app.ribbon.select(tab); await sleep(40); }
      expect('botões e diálogos sem erro', errs.length === before, errs.slice(before));
    }
    await window.runEditorRegressions(app, rt, expect);
    await window.runDocumentRegressions({ app, expect, sleep, rt });
    await window.runUiRegressions({ app, expect, sleep, rt });
    expect('nenhum erro no console durante os testes', errs.length === 0, errs.slice(0, 5));
  } catch (err) {
    bad('execução', err && err.stack);
  }
  out('FIM ok=' + ok + ' falhas=' + fail);
  console.log('TEST:QUIT');
})();
