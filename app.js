/* Tela da Calculadora de Bonificação. Depende de bonificacao.js (window.Bonif) e SheetJS (window.XLSX). */
(function () {
  'use strict';
  const B = window.Bonif;
  const CHAVE = 'bonificacao.v1';
  const $ = (id) => document.getElementById(id);
  const NOMES_AREA = Object.fromEntries(B.AREAS.map((a) => [a.id, a.nome]));
  const ROTULO_PROVA = ['Prova 1', 'Prova 2'];

  /* ---------------- armazenamento local ---------------- */
  let store = carregar();
  let filtro = { busca: '', turma: '' };
  let selecionado = null;
  let regraRascunho = null;
  let downloads = null;

  function novoId() { return Math.random().toString(36).slice(2, 10); }
  function agora() { return new Date().toISOString(); }
  function dataBR(iso) {
    try { return new Date(iso).toLocaleString('pt-BR', { dateStyle: 'short', timeStyle: 'short' }); } catch (e) { return iso; }
  }

  function carregar() {
    try {
      const s = JSON.parse(localStorage.getItem(CHAVE));
      if (s && Array.isArray(s.avaliacoes) && s.avaliacoes.length) return s;
    } catch (e) { /* sem armazenamento: segue com exemplo */ }
    const ex = avaliacaoExemplo();
    return { avaliacoes: [ex], atualId: ex.id };
  }
  function salvar() {
    try { localStorage.setItem(CHAVE, JSON.stringify(store)); }
    catch (e) { toast('Não foi possível guardar neste navegador. Baixe a planilha para não perder o resultado.'); }
  }
  function atual() { return store.avaliacoes.find((a) => a.id === store.atualId) || store.avaliacoes[0]; }

  function novaAvaliacao(nome) {
    const regra = B.regraPadrao();
    return { id: novoId(), nome, criadaEm: agora(), regra, historico: [{ em: agora(), regra, motivo: 'Regra inicial' }], modo: 'area', provas: [null, null] };
  }

  /* Dados fictícios para a primeira visita, no formato da Evolucional (áreas + geral). */
  function avaliacaoExemplo() {
    const a = novaAvaliacao('Exemplo – Simulados 1 e 2 (fictício)');
    a.exemplo = true;
    const nomes = ['Ana Clara Souza', 'Bruno Lima', 'Carla Mendes', 'Davi Rocha', 'Elisa Prado', 'Felipe Nunes', 'Giovana Reis', 'Heitor Alves', 'Isadora Melo', 'João Pedro Dias', 'Lara Campos', 'Miguel Torres', 'Nina Barros', 'Otávio Pires'];
    let seed = 7;
    const rnd = () => { seed = (seed * 9301 + 49297) % 233280; return seed / 233280; };
    const gerar = (rotulo, desloc) => {
      const linhas = [['Matrícula', 'Estudante', 'Turma', 'Ciências Humanas (%)', 'Ciências da Natureza (%)', 'Linguagens (%)', 'Matemática (%)', 'Geral (%)']];
      nomes.forEach((n, i) => {
        if (rotulo === 'Prova 2' && i === 5) return; // faltou na 2ª prova
        const areas = [0, 1, 2, 3].map(() => Math.max(0, Math.min(100, Math.round((20 + rnd() * 75 + desloc) * 100) / 100)));
        if (rotulo === 'Prova 1' && i === 9) areas.fill(0);
        if (rotulo === 'Prova 1' && i === 12) { linhas.push(['900' + (100 + i), n, i < 7 ? '9º A' : '9º B', '', '', '', '', '']); return; }
        const geral = Math.round((areas.reduce((s, v) => s + v, 0) / 4) * 100) / 100;
        linhas.push(['900' + (100 + i), n, i < 7 ? '9º A' : '9º B', ...areas, geral]);
      });
      return linhas;
    };
    a.provas = [criarProva(gerar('Prova 1', 0), 'exemplo-simulado-1.xlsx', a.regra), criarProva(gerar('Prova 2', 4), 'exemplo-simulado-2.xlsx', a.regra)];
    a.provas[0].origem = a.provas[1].origem = 'Evolucional (exemplo)';
    return a;
  }

  function criarProva(linhas, arquivo, regra) {
    const deteccao = B.detectarColunas(linhas);
    const { estudantes, areas } = B.lerEstudantes(linhas, deteccao);
    return {
      arquivo, origem: B.detectarOrigem(linhas, arquivo), importadoEm: agora(),
      regraNaImportacao: JSON.parse(JSON.stringify(regra)),
      linhas: linhas.slice(0, 5000), deteccao, estudantes, areas,
    };
  }

  /* ---------------- leitura de arquivos ---------------- */
  async function lerArquivo(file) {
    const buf = await file.arrayBuffer();
    const inicio = new TextDecoder('utf-8').decode(buf.slice(0, 512)).replace(/^﻿/, '').trimStart().toLowerCase();
    if (inicio.startsWith('<')) {
      // Estuda e outros exportam "xls" que na verdade é uma tabela HTML
      const doc = new DOMParser().parseFromString(new TextDecoder('utf-8').decode(buf), 'text/html');
      const tabelas = [...doc.querySelectorAll('table')];
      if (!tabelas.length) throw new Error('O arquivo não tem nenhuma tabela.');
      const tab = tabelas.sort((x, y) => y.rows.length - x.rows.length)[0];
      return [...tab.rows].map((tr) => [...tr.cells].map((c) => c.textContent.replace(/\s+/g, ' ').trim()));
    }
    if (!window.XLSX) throw new Error('O leitor de planilhas não carregou. Verifique a conexão e recarregue a página.');
    const wb = XLSX.read(buf, { type: 'array' });
    let melhor = null;
    for (const nome of wb.SheetNames) {
      const linhas = XLSX.utils.sheet_to_json(wb.Sheets[nome], { header: 1, raw: true, defval: '' });
      const det = B.detectarColunas(linhas);
      if (det.mapa.matricula !== undefined) return linhas;
      if (!melhor) melhor = linhas;
    }
    return melhor || [];
  }

  async function importar(file, slot) {
    let a = atual();
    try {
      const linhas = await lerArquivo(file);
      if (a.exemplo) {
        // a primeira importação substitui o exemplo por uma avaliação real
        const nova = novaAvaliacao(nomeDoArquivo(file.name));
        store.avaliacoes = store.avaliacoes.filter((x) => x.id !== a.id);
        store.avaliacoes.unshift(nova);
        store.atualId = nova.id;
        a = nova;
      }
      const prova = criarProva(linhas, file.name, a.regra);
      a.provas[slot] = prova;
      selecionado = null;
      salvar();
      renderTudo();
      const semMat = prova.deteccao.mapa.matricula === undefined;
      toast(semMat ? 'Não achei a coluna de matrícula. Ajuste as colunas da prova.' : `${ROTULO_PROVA[slot]}: ${prova.estudantes.length} estudantes importados.`);
    } catch (e) {
      toast('Não consegui ler "' + file.name + '". ' + (e.message || ''));
    }
  }

  function nomeDoArquivo(n) {
    return n.replace(/\.[^.]+$/, '').replace(/^.*?Alunos_+/i, '').replace(/^[0-9a-f]{8}-/i, '').replace(/_\d{8}_\d+$/, '').replace(/_+/g, ' ').slice(0, 80).trim() || 'Nova avaliação';
  }

  /* ---------------- cálculo ---------------- */
  function calcular(a) {
    const provas = a.provas.filter(Boolean);
    if (!provas.length) return { resultados: [], areas: [], indices: [] };
    const indices = a.provas.map((p, i) => (p ? i : -1)).filter((i) => i >= 0);
    const r = B.calcularResultados(provas, a.regra, a.modo);
    return { ...r, indices };
  }

  /* ---------------- render ---------------- */
  function renderTudo() {
    renderAvaliacoes();
    renderProvas();
    renderFaixas();
    renderResultados();
  }

  function renderAvaliacoes() {
    const sel = $('avalSel');
    sel.replaceChildren(...store.avaliacoes.map((a) => {
      const o = document.createElement('option');
      o.value = a.id; o.textContent = a.nome;
      return o;
    }));
    sel.value = atual().id;
    $('modoSel').value = atual().modo || 'area';
  }

  function el(tag, attrs, ...filhos) {
    const e = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (k === 'class') e.className = v;
      else if (k === 'text') e.textContent = v;
      else if (k.startsWith('on')) e.addEventListener(k.slice(2), v);
      else if (v !== undefined && v !== null && v !== false) e.setAttribute(k, v === true ? '' : v);
    }
    for (const f of filhos.flat()) if (f !== null && f !== undefined) e.append(f.nodeType ? f : document.createTextNode(f));
    return e;
  }

  function renderProvas() {
    const a = atual();
    const box = $('slots');
    box.replaceChildren(...[0, 1].map((slot) => {
      const p = a.provas[slot];
      const input = el('input', { type: 'file', id: 'file' + slot, accept: '.xls,.xlsx,.csv,.html,.htm,.ods', 'aria-label': 'Escolher arquivo da ' + ROTULO_PROVA[slot] });
      input.addEventListener('change', () => { if (input.files[0]) importar(input.files[0], slot); input.value = ''; });
      const botao = el('span', { class: 'filebtn' }, el('button', { type: 'button', class: p ? '' : 'primary', tabindex: '-1' }, p ? 'Trocar arquivo' : 'Escolher arquivo'), input);
      const card = el('div', { class: 'slot' + (p ? ' filled' : '') });
      card.addEventListener('dragover', (ev) => { ev.preventDefault(); card.classList.add('drag'); });
      card.addEventListener('dragleave', () => card.classList.remove('drag'));
      card.addEventListener('drop', (ev) => { ev.preventDefault(); card.classList.remove('drag'); const f = ev.dataTransfer.files[0]; if (f) importar(f, slot); });

      if (!p) {
        card.append(
          el('span', { class: 'eyebrow' }, ROTULO_PROVA[slot] + (slot === 1 ? ' (opcional)' : '')),
          el('span', { class: 'muted small' }, 'Arraste o arquivo aqui ou'),
          el('div', { class: 'row' }, botao),
        );
        return card;
      }
      const mapa = p.deteccao.mapa;
      const semResultado = p.estudantes.filter((e) => p.areas.every((ar) => e.pct[ar] === null)).length;
      const chips = el('div', { class: 'chips' },
        el('span', { class: 'chip ok' }, p.origem),
        ...p.areas.map((ar) => el('span', { class: 'chip' }, ar === 'GERAL' ? 'Geral' : ar)),
        mapa.matricula === undefined ? el('span', { class: 'chip warn' }, 'Sem matrícula') : null,
        !p.areas.length ? el('span', { class: 'chip warn' }, 'Nenhum percentual encontrado') : null,
      );
      const det = el('details', {}, el('summary', {}, 'Ajustar colunas'), mapeamentoUI(p, slot));
      if (mapa.matricula === undefined || !p.areas.length) det.open = true;
      card.append(
        el('div', { class: 'row' }, el('span', { class: 'eyebrow' }, ROTULO_PROVA[slot]), el('span', { class: 'spacer' }),
          el('button', { type: 'button', class: 'ghost danger', onclick: () => { a.provas[slot] = null; salvar(); renderTudo(); } }, 'Remover')),
        el('span', { class: 'fname' }, p.arquivo),
        el('span', { class: 'meta num' }, `${p.estudantes.length} estudantes · ${semResultado} sem resultado · importado em ${dataBR(p.importadoEm)}`),
        chips, det, el('div', { class: 'row' }, botao),
      );
      return card;
    }));
  }

  function mapeamentoUI(p, slot) {
    const grid = el('div', { class: 'mapping', style: 'margin-top:8px' });
    const cab = p.deteccao.cabecalho.map((h, i) => (String(h).trim() || `Coluna ${i + 1}`));
    for (const campo of B.CAMPOS) {
      const id = `map-${slot}-${campo.id}`;
      const sel = el('select', { id },
        el('option', { value: '' }, '— não usar —'),
        ...cab.map((h, i) => el('option', { value: String(i) }, h.slice(0, 40))));
      sel.value = p.deteccao.mapa[campo.id] !== undefined ? String(p.deteccao.mapa[campo.id]) : '';
      sel.addEventListener('change', () => {
        if (sel.value === '') delete p.deteccao.mapa[campo.id];
        else p.deteccao.mapa[campo.id] = Number(sel.value);
        const r = B.lerEstudantes(p.linhas, p.deteccao);
        p.estudantes = r.estudantes; p.areas = r.areas;
        salvar(); renderProvas(); renderResultados();
        const novo = document.getElementById(id); if (novo) { novo.closest('details').open = true; novo.focus(); }
      });
      grid.append(el('label', { for: id }, campo.rotulo), sel);
    }
    const linhaSel = el('input', { type: 'number', id: `cab-${slot}`, min: '1', value: String(p.deteccao.linhaCabecalho + 1), style: 'width:80px' });
    linhaSel.addEventListener('change', () => {
      const n = Math.max(1, parseInt(linhaSel.value, 10) || 1) - 1;
      const cab = p.linhas[n] || [];
      p.deteccao = { linhaCabecalho: n, cabecalho: cab, mapa: B.detectarColunas([cab]).mapa };
      const r = B.lerEstudantes(p.linhas, p.deteccao);
      p.estudantes = r.estudantes; p.areas = r.areas;
      salvar(); renderProvas(); renderResultados();
    });
    grid.append(el('label', { for: `cab-${slot}` }, 'Linha do cabeçalho'), linhaSel);
    return grid;
  }

  /* ---------- faixas ---------- */
  function regraIgual(x, y) { return JSON.stringify(B.normalizarRegra(x)) === JSON.stringify(B.normalizarRegra(y)); }

  function renderFaixas() {
    const a = atual();
    if (!regraRascunho) regraRascunho = JSON.parse(JSON.stringify(B.normalizarRegra(a.regra)));
    const r = regraRascunho;
    const desc = B.descreverFaixas(r);
    const body = $('faixasBody');
    const linhas = r.faixas.map((f, i) => {
      const min = el('input', { type: 'number', id: `fmin-${i}`, step: '0.01', min: '0', max: '100', value: String(f.min), 'aria-label': 'Percentual mínimo' });
      const bon = el('input', { type: 'number', id: `fbon-${i}`, step: '0.1', value: String(f.bonus), 'aria-label': 'Bônus' });
      min.addEventListener('change', () => { f.min = Number(min.value); rascunhoMudou(); });
      bon.addEventListener('change', () => { f.bonus = Number(bon.value); rascunhoMudou(); });
      const minCell = f.min <= 0 && i === r.faixas.length - 1 ? el('td', { class: 'small muted' }, 'acima de 0%') : el('td', {}, min, ' %');
      return el('tr', {}, el('td', {}, desc[i] ? desc[i].texto : ''), minCell, el('td', {}, bon),
        el('td', {}, r.faixas.length > 1 ? el('button', { type: 'button', class: 'ghost', 'aria-label': 'Remover faixa', onclick: () => { r.faixas.splice(i, 1); rascunhoMudou(); } }, '×') : ''));
    });
    const zero = el('input', { type: 'number', id: 'fzero', step: '0.1', value: String(r.zeroBonus), 'aria-label': 'Bônus para 0%' });
    zero.addEventListener('change', () => { r.zeroBonus = Number(zero.value); rascunhoMudou(); });
    linhas.push(el('tr', {}, el('td', {}, '0%'), el('td', { class: 'small muted' }, 'exatamente 0%'), el('td', {}, zero), el('td')));
    linhas.push(el('tr', {}, el('td', {}, 'Em branco'), el('td', { class: 'small muted' }, 'não fez / vazio'), el('td', { class: 'small' }, 'Sem resultado'), el('td')));
    body.replaceChildren(...linhas);
    $('btnSalvarRegra').disabled = regraIgual(r, a.regra);

    // avisos: provas importadas com outra regra
    const avisos = a.provas.map((p, i) => (p && p.regraNaImportacao && !regraIgual(p.regraNaImportacao, a.regra)
      ? `${ROTULO_PROVA[i]} foi importada com outra regra (${dataBR(p.importadoEm)}). O resultado usa a regra atual.` : null)).filter(Boolean);
    $('regraAviso').replaceChildren(...avisos.map((t) => el('div', { class: 'notice' }, t)));

    $('hist').replaceChildren(...(a.historico || []).slice().reverse().map((h) => el('div', {},
      el('b', {}, dataBR(h.em)), ' · ', h.motivo, ': ',
      B.descreverFaixas(h.regra).map((l) => `${l.texto} → ${B.formatarBonus(l.bonus)}`).join('; '))));
  }

  function rascunhoMudou() {
    regraRascunho.faixas.sort((x, y) => y.min - x.min);
    renderFaixas();
    renderResultados();
  }

  /* ---------- resultados ---------- */
  function corBonus(b, regra) {
    if (b === null) return null;
    if (b === 0) return null;
    const vals = [...new Set(B.normalizarRegra(regra).faixas.map((f) => f.bonus))].sort((x, y) => y - x);
    const pal = ['--b10', '--b08', '--b07', '--b05', '--b03'];
    const i = vals.indexOf(b);
    return `var(${pal[Math.min(i < 0 ? pal.length - 1 : i, pal.length - 1)]})`;
  }

  function pill(b, regra) {
    if (b === null) return el('span', { class: 'pill none' }, 'Sem resultado');
    if (b === 0) return el('span', { class: 'pill zero' }, '0 ponto');
    const p = el('span', { class: 'pill' }, B.formatarBonus(b));
    p.style.background = corBonus(b, regra);
    return p;
  }

  function regraEmUso() { return regraRascunho || atual().regra; }

  function renderResultados() {
    const a = atual();
    const regra = regraEmUso();
    const calc = B.calcularResultados(a.provas.filter(Boolean), regra, a.modo);
    const indices = a.provas.map((p, i) => (p ? i : -1)).filter((i) => i >= 0);
    const { resultados, areas } = calc;
    $('exemploTag').hidden = !a.exemplo;

    // turmas
    const turmas = [...new Set(resultados.map((r) => r.turma).filter(Boolean))].sort((x, y) => x.localeCompare(y, 'pt-BR'));
    const ts = $('turmaSel');
    if (!turmas.includes(filtro.turma)) filtro.turma = '';
    ts.replaceChildren(el('option', { value: '' }, 'Todas as turmas'), ...turmas.map((t) => el('option', { value: t }, t)));
    ts.value = filtro.turma;

    const q = B.normalizarTexto(filtro.busca);
    const visiveis = resultados.filter((r) => (!filtro.turma || r.turma === filtro.turma)
      && (!q || B.normalizarTexto(r.nome).includes(q) || r.matricula.includes(q)));

    // distribuição pelo bônus geral (ou da primeira área)
    const areaResumo = areas.includes('GERAL') ? 'GERAL' : areas[0];
    const desc = B.descreverFaixas(regra);
    const cont = new Map();
    for (const r of visiveis) { const b = r.areas[areaResumo]?.bonus ?? null; cont.set(b, (cont.get(b) || 0) + 1); }
    const cells = desc.map((l) => ({ b: l.bonus, rot: l.texto }));
    cells.push({ b: null, rot: 'Sem resultado' });
    const vistos = new Set();
    $('dist').replaceChildren(...(areaResumo ? cells.filter((c) => { const k = String(c.b); if (vistos.has(k)) return false; vistos.add(k); return true; }).map((c) => {
      const barra = el('i'); barra.style.background = corBonus(c.b, regra) || 'var(--line)';
      return el('div', { class: 'cell' }, barra, el('b', {}, String(cont.get(c.b) || 0)), el('span', {}, c.b === null ? 'Sem resultado' : `${B.formatarBonus(c.b)} · ${c.rot}`));
    }) : []));

    // tabela
    const tab = $('tabela');
    if (!resultados.length) {
      tab.replaceChildren(el('tbody', {}, el('tr', {}, el('td', { class: 'empty' }, 'Importe a 1ª prova para ver o resultado de cada estudante.'))));
      $('rodape').textContent = '';
      renderDetalhe(null);
      return;
    }
    const grp = el('tr', { class: 'grp' }, el('th', { colspan: '3' }, ''), ...areas.map((ar) => el('th', { colspan: '2', class: 'sep' }, NOMES_AREA[ar])));
    const hdr = el('tr', {}, el('th', {}, 'Matrícula'), el('th', {}, 'Estudante'), el('th', {}, 'Turma'),
      ...areas.flatMap((ar) => [el('th', { class: 'c sep' }, 'Acertos'), el('th', { class: 'c' }, 'Bônus')]));
    const corpo = el('tbody');
    for (const r of visiveis) {
      const tr = el('tr', { tabindex: '0' }, el('td', { class: 'mat' }, r.matricula), el('td', {}, r.nome), el('td', {}, r.turma),
        ...areas.flatMap((ar) => {
          const x = r.areas[ar];
          const pctTd = el('td', { class: 'pct sep' }, B.formatarPct(x.pct));
          if (indices.length > 1 && x.origem !== null) pctTd.append(el('span', { class: 'src' }, 'P' + (indices[x.origem] + 1)));
          return [pctTd, el('td', { class: 'b' }, pill(x.bonus, regra))];
        }));
      const abrir = () => { selecionado = r.matricula; renderDetalhe(r, areas, indices, regra); };
      tr.addEventListener('click', abrir);
      tr.addEventListener('keydown', (ev) => { if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); abrir(); } });
      corpo.append(tr);
    }
    tab.replaceChildren(el('thead', {}, grp, hdr), corpo);
    const modoTxt = indices.length > 1 ? (a.modo === 'geral' ? ' · vale a prova com maior Geral (P1/P2 indica a prova usada)' : ' · vale o maior percentual de cada área (P1/P2 indica a prova usada)') : '';
    $('rodape').textContent = `${visiveis.length} de ${resultados.length} estudantes${modoTxt}. Clique em um estudante para ver a conferência.`;
    const sel = selecionado && resultados.find((r) => r.matricula === selecionado);
    renderDetalhe(sel || null, areas, indices, regra);
  }

  function renderDetalhe(r, areas, indices, regra) {
    const box = $('detalhe');
    if (!r) { box.hidden = true; box.replaceChildren(); return; }
    box.hidden = false;
    const thead = el('tr', {}, el('th', {}, 'Resultado'),
      ...(indices.length > 1 ? indices.map((i) => el('th', { class: 'r' }, ROTULO_PROVA[i])) : []),
      el('th', { class: 'r' }, indices.length > 1 ? 'Acertos considerados' : 'Acertos'), el('th', { class: 'r' }, 'Bonificação'));
    const linhas = areas.map((ar) => {
      const x = r.areas[ar];
      return el('tr', { class: ar === 'GERAL' ? 'geral' : '' }, el('td', {}, NOMES_AREA[ar]),
        ...(indices.length > 1 ? x.porProva.map((v) => el('td', { class: 'r muted' }, B.formatarPct(v))) : []),
        el('td', { class: 'r' }, B.formatarPct(x.pct)), el('td', { class: 'r' }, pill(x.bonus, regra)));
    });
    box.replaceChildren(
      el('div', { class: 'detail-head' }, el('h3', {}, r.nome || 'Estudante'), el('span', { class: 'muted small' }, `Matrícula ${r.matricula} · ${r.turma || 'sem turma'}`),
        el('span', { class: 'spacer' }), el('button', { type: 'button', class: 'ghost', onclick: () => { selecionado = null; renderDetalhe(null); } }, 'Fechar')),
      el('div', { style: 'overflow-x:auto' }, el('table', { class: 'conf' }, el('thead', {}, thead), el('tbody', {}, linhas))),
      areas.includes('GERAL') ? el('span', { class: 'small muted' }, 'O bônus geral vem direto do percentual geral do arquivo, não da média das áreas.') : null,
    );
  }

  /* ---------------- exportação ---------------- */
  async function exportar() {
    const a = atual();
    const regra = a.regra;
    const provas = a.provas.filter(Boolean);
    if (!provas.length) { toast('Importe pelo menos uma prova antes de baixar.'); return; }
    if (!window.XLSX) { toast('O gerador de planilhas não carregou. Recarregue a página.'); return; }
    const indices = a.provas.map((p, i) => (p ? i : -1)).filter((i) => i >= 0);
    const { resultados, areas } = B.calcularResultados(provas, regra, a.modo);

    const cab = ['Matrícula', 'Estudante', 'Turma'];
    for (const ar of areas) {
      if (indices.length > 1) indices.forEach((i) => cab.push(`${NOMES_AREA[ar]} – ${ROTULO_PROVA[i]}`));
      cab.push(`${NOMES_AREA[ar]} – Acertos${indices.length > 1 ? ' considerados' : ''}`, `${NOMES_AREA[ar]} – Bonificação`);
    }
    const aoa = [cab];
    for (const r of resultados) {
      const l = [r.matricula, r.nome, r.turma];
      for (const ar of areas) {
        const x = r.areas[ar];
        if (indices.length > 1) x.porProva.forEach((v) => l.push(v === null ? '' : v / 100));
        l.push(x.pct === null ? '' : x.pct / 100, x.bonus === null ? 'Sem resultado' : x.bonus);
      }
      aoa.push(l);
    }
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let R = 1; R <= range.e.r; R++) {
      for (let C = 3; C <= range.e.c; C++) {
        const cell = ws[XLSX.utils.encode_cell({ r: R, c: C })];
        if (!cell || typeof cell.v !== 'number') continue;
        cell.z = /Bonificação/.test(cab[C]) ? '+0.0;-0.0;"0 ponto"' : '0.0#%';
      }
    }
    ws['!cols'] = cab.map((h, i) => ({ wch: i === 1 ? 38 : Math.max(12, Math.min(28, h.length + 2)) }));
    ws['!autofilter'] = { ref: ws['!ref'] };

    const info = [['Avaliação', a.nome], ['Gerado em', dataBR(agora())],
      ['Comparação', indices.length > 1 ? (a.modo === 'geral' ? 'Prova inteira com maior percentual Geral' : 'Maior percentual de cada área') : 'Uma prova'],
      [], ['Faixa de acertos', 'Bonificação'], ...B.descreverFaixas(regra).map((l) => [l.texto, B.formatarBonus(l.bonus)]), ['Em branco', 'Sem resultado'],
      [], ['Prova', 'Arquivo', 'Origem', 'Importado em', 'Estudantes', 'Regra na importação']];
    a.provas.forEach((p, i) => {
      if (!p) return;
      info.push([ROTULO_PROVA[i], p.arquivo, p.origem, dataBR(p.importadoEm), p.estudantes.length,
        B.descreverFaixas(p.regraNaImportacao || regra).map((l) => `${l.texto}: ${B.formatarBonus(l.bonus)}`).join('; ')]);
    });
    info.push([], ['Histórico da regra']);
    (a.historico || []).forEach((h) => info.push([dataBR(h.em), h.motivo, B.descreverFaixas(h.regra).map((l) => `${l.texto}: ${B.formatarBonus(l.bonus)}`).join('; ')]));
    const wsInfo = XLSX.utils.aoa_to_sheet(info);
    wsInfo['!cols'] = [{ wch: 30 }, { wch: 44 }, { wch: 20 }, { wch: 18 }, { wch: 12 }, { wch: 90 }];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Bonificação');
    XLSX.utils.book_append_sheet(wb, wsInfo, 'Regra e importações');
    const nome = ('Bonificacao - ' + a.nome).replace(/[\\/:*?"<>|]+/g, ' ').slice(0, 120) + '.xlsx';
    const dados = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });

    if (downloads) {
      try { await downloads.save({ filename: nome, data: new Uint8Array(dados) }); toast('Planilha salva.'); }
      catch (e) {
        if (e && e.code === 'declined') return;
        if (e && e.code === 'rate_limited') { toast('Já há um download aguardando. Tente de novo em instantes.'); return; }
        toast('Este visualizador não permite baixar arquivos. Abra a página em um navegador.');
      }
      return;
    }
    XLSX.writeFile(wb, nome);
  }

  /* ---------------- ações da barra ---------------- */
  function confirmar(texto, rotuloOk, acao) {
    const box = $('confirmBox');
    box.hidden = false;
    box.replaceChildren(el('div', { class: 'inline-confirm' }, texto, el('span', { class: 'spacer' }),
      el('button', { type: 'button', onclick: () => { box.hidden = true; } }, 'Cancelar'),
      el('button', { type: 'button', class: 'primary', onclick: () => { box.hidden = true; acao(); } }, rotuloOk)));
  }

  function renomear() {
    const a = atual();
    const box = $('confirmBox');
    const inp = el('input', { type: 'text', id: 'novoNome', value: a.nome, style: 'flex:1;min-width:180px' });
    const ok = () => { const v = inp.value.trim(); if (v) { a.nome = v; salvar(); renderAvaliacoes(); } box.hidden = true; };
    inp.addEventListener('keydown', (ev) => { if (ev.key === 'Enter') ok(); if (ev.key === 'Escape') box.hidden = true; });
    box.hidden = false;
    box.replaceChildren(el('div', { class: 'row panel' }, el('label', { for: 'novoNome' }, 'Nome da avaliação'), inp,
      el('button', { type: 'button', onclick: () => { box.hidden = true; } }, 'Cancelar'), el('button', { type: 'button', class: 'primary', onclick: ok }, 'Salvar')));
    inp.focus(); inp.select();
  }

  let toastTimer;
  function toast(t) {
    const e = $('toast'); e.textContent = t; e.hidden = false;
    clearTimeout(toastTimer); toastTimer = setTimeout(() => { e.hidden = true; }, 4200);
  }

  function trocarAvaliacao(id) { store.atualId = id; regraRascunho = null; selecionado = null; filtro.turma = ''; salvar(); renderTudo(); }

  $('avalSel').addEventListener('change', (e) => trocarAvaliacao(e.target.value));
  $('btnNova').addEventListener('click', () => {
    const a = novaAvaliacao('Avaliação ' + (store.avaliacoes.filter((x) => !x.exemplo).length + 1));
    store.avaliacoes.unshift(a);
    trocarAvaliacao(a.id);
    renomear();
  });
  $('btnRenomear').addEventListener('click', renomear);
  $('btnExcluir').addEventListener('click', () => {
    const a = atual();
    confirmar(`Excluir "${a.nome}" e as provas importadas nela?`, 'Excluir', () => {
      store.avaliacoes = store.avaliacoes.filter((x) => x.id !== a.id);
      if (!store.avaliacoes.length) store.avaliacoes.push(novaAvaliacao('Avaliação 1'));
      trocarAvaliacao(store.avaliacoes[0].id);
      toast('Avaliação excluída.');
    });
  });
  $('modoSel').addEventListener('change', (e) => { atual().modo = e.target.value; salvar(); renderResultados(); });
  $('btnPadrao').addEventListener('click', () => { regraRascunho = B.regraPadrao(); rascunhoMudou(); });
  $('btnAddFaixa').addEventListener('click', () => {
    const r = regraRascunho; const ult = r.faixas[r.faixas.length - 1];
    r.faixas.push({ min: ult ? Math.max(0, ult.min / 2) : 0, bonus: ult ? ult.bonus : 0 });
    rascunhoMudou();
  });
  $('btnSalvarRegra').addEventListener('click', () => {
    const a = atual();
    a.regra = B.normalizarRegra(regraRascunho);
    a.historico = a.historico || [];
    a.historico.push({ em: agora(), regra: JSON.parse(JSON.stringify(a.regra)), motivo: 'Faixas alteradas' });
    regraRascunho = null; salvar(); renderFaixas(); renderResultados(); toast('Faixas salvas para esta avaliação.');
  });
  $('busca').addEventListener('input', (e) => { filtro.busca = e.target.value; renderResultados(); });
  $('turmaSel').addEventListener('change', (e) => { filtro.turma = e.target.value; renderResultados(); });
  $('btnExport').addEventListener('click', exportar);

  renderTudo();

  // download pelo visualizador de artefatos, quando disponível
  if (window.claude && typeof window.claude.use === 'function') {
    window.claude.use('downloads').then((d) => { downloads = d; }).catch(() => {});
  }
})();
