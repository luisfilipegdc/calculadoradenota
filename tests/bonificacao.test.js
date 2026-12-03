const test = require('node:test');
const assert = require('node:assert');
const B = require('../bonificacao.js');

const regra = B.regraPadrao();

test('faixas da tabela, incluindo os limites', () => {
  const casos = [
    [100, 1.0], [80, 1.0], [79.99, 0.8], [60, 0.8], [59.99, 0.7], [40, 0.7],
    [39.99, 0.5], [20, 0.5], [19.99, 0.3], [0.01, 0.3], [0, 0], [null, null],
  ];
  for (const [pct, esperado] of casos) assert.strictEqual(B.calcularBonus(pct, regra), esperado, `pct ${pct}`);
});

test('formatação', () => {
  assert.strictEqual(B.formatarBonus(1), '+1,0');
  assert.strictEqual(B.formatarBonus(0.8), '+0,8');
  assert.strictEqual(B.formatarBonus(0), '0 ponto');
  assert.strictEqual(B.formatarBonus(null), 'Sem resultado');
  assert.strictEqual(B.formatarPct(79.99), '79,99%');
  assert.strictEqual(B.formatarPct(82.5), '82,5%');
  assert.strictEqual(B.formatarPct(80), '80%');
});

test('lerPercentual', () => {
  assert.strictEqual(B.lerPercentual('79,99%'), 79.99);
  assert.strictEqual(B.lerPercentual('71.1%'), 71.1);
  assert.strictEqual(B.lerPercentual('.%'), null);
  assert.strictEqual(B.lerPercentual(''), null);
  assert.strictEqual(B.lerPercentual('-'), null);
  assert.strictEqual(B.lerPercentual(55), 55);
});

test('faixas configuráveis', () => {
  const r = { faixas: [{ min: 90, bonus: 2 }, { min: 0, bonus: 0.1 }], zeroBonus: 0 };
  assert.strictEqual(B.calcularBonus(95, r), 2);
  assert.strictEqual(B.calcularBonus(89, r), 0.1);
  assert.deepStrictEqual(B.descreverFaixas(regra).map((l) => l.texto), [
    'De 80% a 100%', 'De 60% a menos de 80%', 'De 40% a menos de 60%',
    'De 20% a menos de 40%', 'Acima de 0% e abaixo de 20%', '0%',
  ]);
});

test('lê formato Estuda (Desempenho → Geral, "Não fez" → sem resultado)', () => {
  const linhas = [
    ['Matrícula', '2 alunos', 'Turma', 'Tempo', 'Questões', 'Nota', 'Desempenho', 'Status', ''],
    ['10420220317', 'Daniel', 'EF6DM-2026', '-', '35 de 35', '2.86', '28.6%', 'Finalizada', ''],
    ['10420250235', 'Alice', 'EF7HM-2026', '-', '', '0.0', '.%', 'Não fez', ''],
  ];
  const d = B.detectarColunas(linhas);
  assert.strictEqual(d.mapa.matricula, 0);
  assert.strictEqual(d.mapa.nome, 1);
  assert.strictEqual(d.mapa.GERAL, 6);
  assert.strictEqual(B.detectarOrigem(linhas, 'x.xls'), 'Estuda');
  const { estudantes, areas } = B.lerEstudantes(linhas, d);
  assert.deepStrictEqual(areas, ['GERAL']);
  assert.strictEqual(estudantes[0].pct.GERAL, 28.6);
  assert.strictEqual(estudantes[1].pct.GERAL, null);
});

test('lê formato por áreas com título acima e percentuais em fração', () => {
  const linhas = [
    ['Relatório Evolucional – Simulado'],
    [],
    ['Matrícula', 'Nome do estudante', 'Turma', 'CH', 'CN', 'LC', 'MT', 'Geral'],
    [123, 'Ana', '3A', 0.82, 0.65, 0.55, 0.38, 0.6],
    [124, 'Bia', '3A', '', 0, 0.8, 0.7999, ''],
  ];
  const d = B.detectarColunas(linhas);
  assert.strictEqual(d.linhaCabecalho, 2);
  const { estudantes, areas } = B.lerEstudantes(linhas, d);
  assert.deepStrictEqual(areas, ['CH', 'CN', 'LC', 'MT', 'GERAL']);
  assert.strictEqual(estudantes[0].matricula, '123');
  assert.deepStrictEqual(estudantes[0].pct, { CH: 82, CN: 65, LC: 55, MT: 38, GERAL: 60 });
  const bon = Object.fromEntries(Object.entries(estudantes[0].pct).map(([k, v]) => [k, B.calcularBonus(v, regra)]));
  assert.deepStrictEqual(bon, { CH: 1, CN: 0.8, LC: 0.7, MT: 0.5, GERAL: 0.8 });
  assert.strictEqual(estudantes[1].pct.CH, null);
  assert.strictEqual(B.calcularBonus(estudantes[1].pct.CN, regra), 0);
  assert.strictEqual(B.calcularBonus(estudantes[1].pct.MT, regra), 0.8);
});

test('prefere a coluna de % quando há acertos e % da mesma área', () => {
  const linhas = [['Matrícula', 'Aluno', 'CH Acertos', 'CH %', 'Geral %']];
  const d = B.detectarColunas(linhas);
  assert.strictEqual(d.mapa.CH, 3);
  assert.strictEqual(d.mapa.GERAL, 4);
});

test('compara 1ª e 2ª prova pela maior nota', () => {
  const p1 = { areas: ['CH', 'GERAL'], estudantes: [
    { matricula: '1', nome: 'Ana', turma: 'A', pct: { CH: 90, GERAL: 50 } },
    { matricula: '2', nome: 'Bia', turma: 'A', pct: { CH: null, GERAL: null } },
  ] };
  const p2 = { areas: ['CH', 'GERAL'], estudantes: [
    { matricula: '1', nome: 'Ana', turma: 'A', pct: { CH: 30, GERAL: 70 } },
    { matricula: '3', nome: 'Caio', turma: 'A', pct: { CH: 10, GERAL: 10 } },
  ] };
  const porArea = B.calcularResultados([p1, p2], regra, 'area').resultados;
  const ana = porArea.find((r) => r.matricula === '1');
  assert.strictEqual(ana.areas.CH.pct, 90);
  assert.strictEqual(ana.areas.CH.origem, 0);
  assert.strictEqual(ana.areas.GERAL.pct, 70);
  assert.strictEqual(ana.areas.GERAL.bonus, 0.8);
  assert.strictEqual(porArea.find((r) => r.matricula === '2').areas.GERAL.bonus, null);
  assert.strictEqual(porArea.find((r) => r.matricula === '3').areas.GERAL.bonus, 0.3);

  const porGeral = B.calcularResultados([p1, p2], regra, 'geral').resultados;
  const ana2 = porGeral.find((r) => r.matricula === '1');
  assert.strictEqual(ana2.areas.CH.pct, 30);
  assert.strictEqual(ana2.areas.GERAL.pct, 70);
});

test('coluna "Geral" vence "% de acertos" de cada simulado', () => {
  const d = B.detectarColunas([['Matrícula', 'Nome', 'Turma', '% acertos 1º Simulado', '% acertos 2º Simulado', 'Geral (%)', 'Bonificação']]);
  assert.strictEqual(d.mapa.GERAL, 5);
});
