/*
 * Regras de cálculo da bonificação por faixa de acertos.
 * Sem dependências: roda no navegador (window.Bonif) e no Node (require).
 *
 * Percentuais são guardados de 0 a 100 (ex.: 79.99), nunca como fração.
 * Um percentual null significa "Sem resultado" (campo em branco / não fez).
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.Bonif = api;
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const AREAS = [
    { id: 'CH', nome: 'Ciências Humanas' },
    { id: 'CN', nome: 'Ciências da Natureza' },
    { id: 'LC', nome: 'Linguagens' },
    { id: 'MT', nome: 'Matemática' },
    { id: 'GERAL', nome: 'Geral' },
  ];

  /* Faixas em ordem decrescente de mínimo. "min" é inclusivo,
     exceto quando min = 0: aí vale "acima de 0%". 0% exato recebe zeroBonus. */
  function regraPadrao() {
    return {
      faixas: [
        { min: 80, bonus: 1.0 },
        { min: 60, bonus: 0.8 },
        { min: 40, bonus: 0.7 },
        { min: 20, bonus: 0.5 },
        { min: 0, bonus: 0.3 },
      ],
      zeroBonus: 0,
    };
  }

  function normalizarRegra(regra) {
    const faixas = (regra.faixas || [])
      .map((f) => ({ min: Number(f.min), bonus: Number(f.bonus) }))
      .filter((f) => Number.isFinite(f.min) && Number.isFinite(f.bonus))
      .sort((a, b) => b.min - a.min);
    return { faixas, zeroBonus: Number(regra.zeroBonus) || 0 };
  }

  /** Bônus de um percentual (0–100). null → null ("Sem resultado"). */
  function calcularBonus(pct, regra) {
    if (pct === null || pct === undefined || Number.isNaN(pct)) return null;
    const r = normalizarRegra(regra);
    if (pct <= 0) return r.zeroBonus;
    for (const f of r.faixas) {
      if (f.min <= 0 ? pct > 0 : pct >= f.min) return f.bonus;
    }
    return r.zeroBonus;
  }

  /** Texto da faixa, ex.: "De 60% a menos de 80%". */
  function descreverFaixas(regra) {
    const r = normalizarRegra(regra);
    const fmt = (n) => formatarNumero(n, n % 1 ? 2 : 0) + '%';
    const linhas = r.faixas.map((f, i) => {
      const teto = i === 0 ? null : r.faixas[i - 1].min;
      let texto;
      if (f.min <= 0) texto = teto === null ? 'Acima de 0%' : `Acima de 0% e abaixo de ${fmt(teto)}`;
      else if (teto === null) texto = `De ${fmt(f.min)} a 100%`;
      else texto = `De ${fmt(f.min)} a menos de ${fmt(teto)}`;
      return { texto, bonus: f.bonus };
    });
    linhas.push({ texto: '0%', bonus: r.zeroBonus });
    return linhas;
  }

  function formatarNumero(n, casas) {
    return Number(n).toLocaleString('pt-BR', { minimumFractionDigits: casas, maximumFractionDigits: casas });
  }

  function formatarBonus(b) {
    if (b === null || b === undefined) return 'Sem resultado';
    if (b === 0) return '0 ponto';
    return '+' + formatarNumero(b, 1);
  }

  function formatarPct(p) {
    if (p === null || p === undefined) return '—';
    const casas = Math.abs(p - Math.round(p)) < 1e-9 ? 0 : (Math.abs(p * 10 - Math.round(p * 10)) < 1e-9 ? 1 : 2);
    return formatarNumero(p, casas) + '%';
  }

  /* ------------------------------------------------------------------ */
  /* Leitura de planilhas                                                */
  /* ------------------------------------------------------------------ */

  function normalizarTexto(s) {
    return String(s === null || s === undefined ? '' : s)
      .normalize('NFD').replace(/[̀-ͯ]/g, '')
      .toLowerCase().replace(/\s+/g, ' ').trim();
  }

  /**
   * Converte um valor de célula em percentual 0–100.
   * Aceita 79.99, "79,99%", "80 %", "0,8" (com escala=100) etc.
   * Retorna null para vazio, "-", ".%" e similares.
   */
  function lerPercentual(v) {
    if (v === null || v === undefined) return null;
    if (typeof v === 'number') return Number.isFinite(v) ? v : null;
    let s = String(v).trim();
    if (!s) return null;
    s = s.replace('%', '').replace(/\s/g, '');
    if (!/\d/.test(s)) return null;
    // 1.234,56 → 1234.56 ; 79,99 → 79.99
    if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.');
    const n = parseFloat(s);
    return Number.isFinite(n) ? n : null;
  }

  const CAMPOS = [
    { id: 'matricula', rotulo: 'Matrícula', re: /matric|^ra$|^r\.a\.?$|registro academico|codigo (do )?(aluno|estudante)|^id (do )?(aluno|estudante)/ },
    { id: 'turma', rotulo: 'Turma', re: /^turma|^classe|serie ?\/ ?turma/ },
    { id: 'status', rotulo: 'Status', re: /^status|^situacao/ },
    { id: 'CH', rotulo: 'Ciências Humanas', re: /humanas|^ch\b|\bch$|\(ch\)/ },
    { id: 'CN', rotulo: 'Ciências da Natureza', re: /natureza|^cn\b|\bcn$|\(cn\)/ },
    { id: 'LC', rotulo: 'Linguagens', re: /linguage|^lc\b|\blc$|\(lc\)/ },
    { id: 'MT', rotulo: 'Matemática', re: /matematica|^mt\b|\bmt$|\(mt\)/ },
    { id: 'GERAL', rotulo: 'Geral', re: /geral|desempenho|aproveitamento|percentual|% ?(de )?acerto|^total|^media/ },
    { id: 'nome', rotulo: 'Estudante', re: /nome|aluno|estudante/ },
  ];
  const DICA_PERCENTUAL = /%|percent|aproveitamento|desempenho/;

  function pareceCabecalho(linha) {
    return (linha || []).some((c) => CAMPOS[0].re.test(normalizarTexto(c)));
  }

  /** Acha a linha de cabeçalho e sugere qual coluna é cada campo. */
  function detectarColunas(linhas) {
    let idx = linhas.findIndex((l, i) => i < 30 && pareceCabecalho(l));
    if (idx < 0) idx = 0;
    const cab = (linhas[idx] || []).map(normalizarTexto);
    const mapa = {};
    const usadas = new Set();
    for (const campo of CAMPOS) {
      const candidatas = [];
      cab.forEach((h, col) => {
        if (!h || usadas.has(col) || !campo.re.test(h)) return;
        let pontos = 1;
        if (DICA_PERCENTUAL.test(h)) pontos += 2;
        if (campo.id === 'GERAL' && /geral/.test(h)) pontos += 3; // "Geral" explícito vence "% de acertos"
        if (/acertos?$/.test(h) && !/%/.test(h)) pontos -= 1; // contagem de acertos, não percentual
        candidatas.push({ col, pontos });
      });
      candidatas.sort((a, b) => b.pontos - a.pontos || a.col - b.col);
      if (candidatas.length) {
        mapa[campo.id] = candidatas[0].col;
        usadas.add(candidatas[0].col);
      }
    }
    return { linhaCabecalho: idx, cabecalho: linhas[idx] || [], mapa };
  }

  function detectarOrigem(linhas, nomeArquivo) {
    const txt = normalizarTexto((nomeArquivo || '') + ' ' + (linhas.slice(0, 5).flat().join(' ')));
    if (/evolucional/.test(txt)) return 'Evolucional';
    if (/estuda/.test(txt)) return 'Estuda';
    const cab = detectarColunas(linhas).cabecalho.map(normalizarTexto);
    if (cab.some((h) => /desempenho/.test(h)) && cab.some((h) => /status/.test(h))) return 'Estuda';
    if (cab.some((h) => /humanas|natureza|linguage/.test(h))) return 'Evolucional';
    return 'Planilha';
  }

  function limparMatricula(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'number') return Number.isInteger(v) ? String(v) : String(v);
    return String(v).trim().replace(/\.0+$/, '');
  }

  const NAO_FEZ = /nao fez|ausente|faltou|nao realizou|nao iniciad/;

  /**
   * Transforma as linhas brutas em estudantes.
   * Colunas de percentual escritas como fração (0,8) são convertidas para 80.
   */
  function lerEstudantes(linhas, deteccao) {
    const { linhaCabecalho, mapa } = deteccao;
    const corpo = linhas.slice(linhaCabecalho + 1);
    const areas = AREAS.map((a) => a.id).filter((id) => mapa[id] !== undefined);

    // Escala por coluna: se todo número for ≤ 1 e nenhum vier com "%", é fração.
    const escala = {};
    for (const id of areas) {
      const col = mapa[id];
      let max = -Infinity, temPct = false, temNum = false;
      for (const l of corpo) {
        const v = l[col];
        if (typeof v === 'string' && v.includes('%')) temPct = true;
        const n = lerPercentual(v);
        if (n !== null) { temNum = true; max = Math.max(max, n); }
      }
      escala[id] = temNum && !temPct && max <= 1 && max > 0 ? 100 : 1;
    }

    const estudantes = [];
    for (const l of corpo) {
      const matricula = limparMatricula(mapa.matricula !== undefined ? l[mapa.matricula] : '');
      if (!matricula || !/\d|[a-z]/i.test(matricula)) continue;
      const status = mapa.status !== undefined ? String(l[mapa.status] ?? '').trim() : '';
      const naoFez = NAO_FEZ.test(normalizarTexto(status));
      const pct = {};
      for (const id of areas) {
        const n = lerPercentual(l[mapa[id]]);
        pct[id] = naoFez || n === null ? null : Math.round(n * escala[id] * 1e6) / 1e6;
      }
      estudantes.push({
        matricula,
        nome: mapa.nome !== undefined ? String(l[mapa.nome] ?? '').trim() : '',
        turma: mapa.turma !== undefined ? String(l[mapa.turma] ?? '').replace(/\s+/g, '') : '',
        status,
        pct,
      });
    }
    return { estudantes, areas };
  }

  /* ------------------------------------------------------------------ */
  /* Comparação entre a 1ª e a 2ª prova                                  */
  /* ------------------------------------------------------------------ */

  function maior(a, b) {
    if (a === null || a === undefined) return b ?? null;
    if (b === null || b === undefined) return a;
    return Math.max(a, b);
  }

  /**
   * Junta as provas pela matrícula e calcula o resultado de cada estudante.
   * modo "area": em cada área vale o maior percentual entre as provas.
   * modo "geral": vale a prova inteira com maior percentual Geral.
   */
  function calcularResultados(provas, regra, modo) {
    const areas = AREAS.map((a) => a.id).filter((id) => provas.some((p) => p.areas.includes(id)));
    const porMatricula = new Map();
    provas.forEach((prova, i) => {
      for (const e of prova.estudantes) {
        if (!porMatricula.has(e.matricula)) {
          porMatricula.set(e.matricula, { matricula: e.matricula, nome: e.nome, turma: e.turma, provas: [] });
        }
        const reg = porMatricula.get(e.matricula);
        if (!reg.nome && e.nome) reg.nome = e.nome;
        if (!reg.turma && e.turma) reg.turma = e.turma;
        reg.provas[i] = e;
      }
    });

    const resultados = [];
    for (const reg of porMatricula.values()) {
      const linhas = {};
      let escolhida = null;
      if (modo === 'geral') {
        let melhor = -1;
        provas.forEach((_, i) => {
          const g = reg.provas[i]?.pct.GERAL;
          if (g !== null && g !== undefined && g > melhor) { melhor = g; escolhida = i; }
        });
      }
      for (const id of areas) {
        const porProva = provas.map((_, i) => reg.provas[i]?.pct[id] ?? null);
        let final, origem;
        if (modo === 'geral') {
          final = escolhida === null ? null : porProva[escolhida];
          origem = escolhida;
        } else {
          final = porProva.reduce((acc, v) => maior(acc, v), null);
          origem = final === null ? null : porProva.indexOf(final);
        }
        linhas[id] = { porProva, pct: final, origem, bonus: calcularBonus(final, regra) };
      }
      resultados.push({ ...reg, areas: linhas });
    }
    resultados.sort((a, b) => a.turma.localeCompare(b.turma, 'pt-BR') || a.nome.localeCompare(b.nome, 'pt-BR'));
    return { resultados, areas };
  }

  return {
    AREAS, CAMPOS, regraPadrao, normalizarRegra, calcularBonus, descreverFaixas,
    formatarBonus, formatarPct, formatarNumero, lerPercentual, normalizarTexto,
    detectarColunas, detectarOrigem, lerEstudantes, calcularResultados,
  };
});
