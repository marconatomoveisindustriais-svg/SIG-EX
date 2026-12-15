import test from 'node:test';
import assert from 'node:assert/strict';
import { createBlankWorkbook } from '../src/data/templates';
import { applyAgentActions } from '../src/utils/agentActions';
import { cellKey } from '../src/utils/cellCoords';

test('applyAgentActions: retorna resumo não vazio e aplica células, gráficos, regras e seleção', () => {
  const wb = createBlankWorkbook();
  const res = applyAgentActions(wb, {
    reply: 'Pronto',
    setCells: [
      { cell: 'A1', value: 'Produto', bold: true, backgroundColor: '#E0F2FE', textColor: '#0C4A6E' },
      { cell: 'B1', value: 1234.5 as unknown as string, numberFormat: 'currency' },
    ],
    createCharts: [
      { title: 'Vendas 1', chartType: 'bar', labelRange: 'A1:A5', dataRange: 'B1:B5' },
      { title: 'Vendas 2', chartType: 'pie', labelRange: 'A1:A5', dataRange: 'B1:B5' },
    ],
    conditionalRules: [
      { range: 'B1:B5', ruleType: 'greaterThan', value: '100', preset: 'mint' },
      { range: 'B1:B5', ruleType: 'invalidRule', value: '1', preset: 'sky' },
    ],
    selectRange: 'A1:B5',
  });

  assert.ok(res.summary.length >= 3);
  assert.ok(res.summary.some((s) => s.includes('2 célula(s) atualizada(s)')));
  assert.ok(res.summary.some((s) => s.includes('Gráfico "Vendas 1" criado')));
  assert.ok(res.summary.some((s) => s.includes('Gráfico "Vendas 2" criado')));

  const sheet = res.workbook.sheets[0];
  assert.equal(sheet.cells[cellKey(0, 0)].raw, 'Produto');
  assert.equal(sheet.cells[cellKey(0, 1)].raw, '1234.5');
  assert.equal(sheet.cells[cellKey(0, 1)].style?.numberFormat, 'currency');
  assert.equal(sheet.charts.length, 2);
  assert.equal(sheet.conditionalRules.length, 1);
  assert.ok(res.newChartId);
  assert.deepEqual(res.selectRange, { startRow: 0, startCol: 0, endRow: 4, endCol: 1 });
});

test('applyAgentActions: respeita aba protegida mas permite createSheet', () => {
  const wb = createBlankWorkbook();
  wb.sheets[0].protected = true;

  const res = applyAgentActions(wb, {
    reply: 'Tentativa',
    setCells: [{ cell: 'A1', value: 'Bloqueado' }],
    createChart: { title: 'Chart', chartType: 'column', labelRange: 'A1:A2', dataRange: 'B1:B2' },
    createSheet: {
      name: 'Resumo Seguro',
      cells: [{ cell: 'A1', value: 'OK' }],
    },
  });

  assert.equal(res.skippedReason, 'A aba está protegida: nenhuma alteração foi aplicada.');
  assert.ok(res.summary.includes('A aba está protegida: nenhuma alteração foi aplicada.'));
  assert.equal(res.workbook.sheets[0].cells[cellKey(0, 0)], undefined);
  assert.equal(res.workbook.sheets[0].charts.length, 0);
  assert.equal(res.workbook.sheets.length, 2);
  assert.equal(res.workbook.sheets[1].name, 'Resumo Seguro');
});

test('applyAgentActions: limita a 2000 células por resposta e registra excedente', () => {
  const wb = createBlankWorkbook();
  const manyCells = Array.from({ length: 2050 }, (_, i) => ({
    cell: `A${i + 1}`,
    value: String(i + 1),
  }));

  const res = applyAgentActions(wb, {
    reply: 'Muitas células',
    setCells: manyCells,
  });

  assert.ok(res.summary.includes('2000 célula(s) atualizada(s)'));
  assert.ok(res.summary.includes('50 células ignoradas (limite de 2000)'));
  assert.equal(res.workbook.sheets[0].cells[cellKey(1999, 0)]?.raw, '2000');
  assert.equal(res.workbook.sheets[0].cells[cellKey(2000, 0)], undefined);
});

test('applyAgentActions: sanitiza e torna único o nome de nova aba', () => {
  const wb = createBlankWorkbook();
  wb.sheets[0].name = 'Vendas 2026';

  const res = applyAgentActions(wb, {
    reply: 'Abas',
    createSheets: [
      { name: 'Vendas 2026', cells: [{ cell: 'A1', value: '1' }] },
      { name: 'Relatório:[2026]/Resumo*?MuitoLongoDemaisParaExcel', cells: [{ cell: 'A1', value: '2' }] },
    ],
  });

  assert.equal(res.workbook.sheets.length, 3);
  assert.equal(res.workbook.sheets[1].name, 'Vendas 2026 (2)');
  const sanitizedName = res.workbook.sheets[2].name;
  assert.ok(sanitizedName.length <= 31);
  assert.ok(!/[\\/?*[\]:]/.test(sanitizedName));
});

test('applyAgentActions: faz fallback de chartType inválido para column e valida cores/formatos', () => {
  const wb = createBlankWorkbook();

  const res = applyAgentActions(wb, {
    reply: 'Validação',
    setCells: [
      {
        cell: 'A1',
        value: '10',
        numberFormat: 'formato_invalido',
        backgroundColor: 'red',
        textColor: '#123456',
      },
    ],
    createChart: {
      title: 'Teste',
      chartType: 'radar3d_invalido',
      labelRange: 'A1:A5',
      dataRange: 'B1:B5',
    },
    createSheet: {
      name: 'Com Gráfico',
      cells: [{ cell: 'A1', value: 'ok' }],
      chart: {
        title: 'Sub',
        chartType: 'desconhecido',
        labelRange: 'A1:A2',
        dataRange: 'B1:B2',
      },
    },
  });

  const c = res.workbook.sheets[0].cells[cellKey(0, 0)];
  assert.equal(c.style?.numberFormat, undefined);
  assert.equal(c.style?.backgroundColor, undefined);
  assert.equal(c.style?.color, '#123456');
  assert.equal(res.workbook.sheets[0].charts[0].type, 'column');
  assert.equal(res.workbook.sheets[1].charts[0].type, 'column');
});

test('applyAgentActions: ignora endereços fora do limite (linha > 5000 ou coluna > CV)', () => {
  const wb = createBlankWorkbook();

  const res = applyAgentActions(wb, {
    reply: 'Limites',
    setCells: [
      { cell: 'CV5000', value: 'DentroLimite' },
      { cell: 'CW1', value: 'ForaColuna' },
      { cell: 'A5001', value: 'ForaLinha' },
      { cell: '', value: 'Invalido' },
    ],
  });

  assert.ok(res.summary.includes('1 célula(s) atualizada(s)'));
  assert.equal(res.workbook.sheets[0].cells[cellKey(4999, 99)]?.raw, 'DentroLimite');
  assert.equal(res.workbook.sheets[0].cells[cellKey(0, 100)], undefined);
  assert.equal(res.workbook.sheets[0].cells[cellKey(5000, 0)], undefined);
});

test('applyAgentActions: preserva edições concorrentes feitas após o início da consulta IA', () => {
  const original = createBlankWorkbook();
  original.sheets[0].cells[cellKey(0, 0)] = { raw: 'SKU' };

  // Usuário edita Z10 enquanto a requisição ao servidor está em andamento
  const editedDuringWait = {
    ...original,
    sheets: original.sheets.map((s, idx) =>
      idx === 0
        ? {
            ...s,
            cells: {
              ...s.cells,
              [cellKey(9, 25)]: { raw: 'Edição do usuário durante espera' },
            },
          }
        : s
    ),
  };

  const res = applyAgentActions(editedDuringWait, {
    reply: 'Preenchi A2',
    setCells: [{ cell: 'A2', value: 'ITEM-001' }],
  });

  // Edição do usuário em Z10 preservada e ação da IA aplicada sobre o estado mais recente
  assert.equal(
    res.workbook.sheets[0].cells[cellKey(9, 25)]?.raw,
    'Edição do usuário durante espera'
  );
  assert.equal(res.workbook.sheets[0].cells[cellKey(1, 0)]?.raw, 'ITEM-001');
  // Workbook original permanece imutável (função pura)
  assert.equal(editedDuringWait.sheets[0].cells[cellKey(1, 0)], undefined);
});

test('applyAgentActions: não devolve selectRange quando createSheet cria nova aba', () => {
  const wb = createBlankWorkbook();
  const res = applyAgentActions(wb, {
    reply: 'Nova aba criada',
    createSheet: {
      name: 'Resumo',
      cells: [{ cell: 'A1', value: 'Total' }],
    },
    selectRange: 'A1:B5',
  });

  assert.equal(res.workbook.sheets.length, 2);
  assert.equal(res.workbook.activeSheetId, res.workbook.sheets[1].id);
  assert.equal(res.selectRange, undefined);
});

test('applyAgentActions: sortColumn informa quando não há linhas para ordenar ou já está ordenada', () => {
  const wb = createBlankWorkbook();
  wb.sheets[0].cells[cellKey(0, 0)] = { raw: 'Valor' };
  wb.sheets[0].cells[cellKey(1, 0)] = { raw: '10' };
  wb.sheets[0].cells[cellKey(2, 0)] = { raw: '20' };

  const alreadySorted = applyAgentActions(wb, {
    reply: 'Ordenado',
    sortColumn: { column: 'A', direction: 'asc' },
  });
  assert.ok(
    alreadySorted.summary.includes(
      'Coluna A: nada para ordenar (menos de 2 linhas de dados ou já ordenada).'
    )
  );

  const reversed = applyAgentActions(wb, {
    reply: 'Invertido',
    sortColumn: { column: 'A', direction: 'desc' },
  });
  assert.ok(reversed.summary.includes('Coluna A classificada (Z-A)'));
  assert.equal(reversed.workbook.sheets[0].cells[cellKey(1, 0)]?.raw, '20');
  assert.equal(reversed.workbook.sheets[0].cells[cellKey(2, 0)]?.raw, '10');
});
