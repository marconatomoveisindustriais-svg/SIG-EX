import assert from 'node:assert/strict';
import test from 'node:test';
import { evaluateWorkbook } from '../src/engine/formulaEngine';
import { Sheet, Workbook } from '../src/types/spreadsheet';
import { cellKey } from '../src/utils/cellCoords';
import {
  applyStructuralEditToWorkbook,
  buildPivotSheetContent,
  computeFilteredOutRows,
  refreshPivotSheetInWorkbook,
} from '../src/utils/sheetOperations';
import {
  buildXlsxBytes,
  excelEnFormulaToPtBr,
  importBufferToWorkbook,
  ptBrFormulaToExcelEn,
} from '../src/utils/xlsxIO';

function makeSheet(name: string, cells: Sheet['cells'], extra: Partial<Sheet> = {}): Sheet {
  return {
    id: `sheet-${name}`,
    name,
    rowCount: 40,
    colCount: 12,
    cells,
    colWidths: {},
    rowHeights: {},
    hiddenRows: [],
    hiddenCols: [],
    merges: [],
    conditionalRules: [],
    charts: [],
    freezePane: { rows: 0, cols: 0 },
    showGridlines: true,
    showHeaders: true,
    protected: false,
    ...extra,
  };
}

function makeWorkbook(sheets: Sheet[]): Workbook {
  return {
    id: 'wb-stage6',
    title: 'Testes Etapa 6',
    activeSheetId: sheets[0].id,
    sheets,
    themeAccent: 'sky',
    pageSetup: { orientation: 'landscape', margins: 'normal' },
  };
}

test('MÍNIMOSES e MÁXIMOSES (MINIFS / MAXIFS) com critérios simples, múltiplos, vazios e erros', () => {
  const sheet = makeSheet('Dados', {
    [cellKey(0, 0)]: { raw: 'Categoria' },
    [cellKey(0, 1)]: { raw: 'Regiao' },
    [cellKey(0, 2)]: { raw: 'Valor' },
    [cellKey(1, 0)]: { raw: 'Áudio' },
    [cellKey(1, 1)]: { raw: 'Sul' },
    [cellKey(1, 2)]: { raw: '120' },
    [cellKey(2, 0)]: { raw: 'Áudio' },
    [cellKey(2, 1)]: { raw: 'Norte' },
    [cellKey(2, 2)]: { raw: '350' },
    [cellKey(3, 0)]: { raw: 'Áudio' },
    [cellKey(3, 1)]: { raw: 'Sul' },
    [cellKey(3, 2)]: { raw: '80' },
    [cellKey(4, 0)]: { raw: 'Vídeo' },
    [cellKey(4, 1)]: { raw: 'Sul' },
    [cellKey(4, 2)]: { raw: '500' },

    [cellKey(6, 0)]: { raw: '=MÍNIMOSES(C2:C5;A2:A5;"Áudio";B2:B5;"Sul")' },
    [cellKey(6, 1)]: { raw: '=MÁXIMOSES(C2:C5;A2:A5;"Áudio";B2:B5;"Sul")' },
    [cellKey(6, 2)]: { raw: '=MÍNIMO.SE(C2:C5;A2:A5;"Vídeo")' },
    [cellKey(6, 3)]: { raw: '=MÁXIMO.SE(C2:C5;C2:C5;"<400")' },
    [cellKey(6, 4)]: { raw: '=MÍNIMOSES(C2:C5;A2:A5;"Inexistente")' },
    [cellKey(6, 5)]: { raw: '=MÁXIMOSES(C2:C5;A2:A4;"Áudio")' },
  });

  const wb = makeWorkbook([sheet]);
  const res = evaluateWorkbook(wb)[sheet.id];

  assert.equal(res[cellKey(6, 0)].value, 80);
  assert.equal(res[cellKey(6, 1)].value, 120);
  assert.equal(res[cellKey(6, 2)].value, 500);
  assert.equal(res[cellKey(6, 3)].value, 350);
  assert.equal(res[cellKey(6, 4)].value, 0);
  assert.equal(res[cellKey(6, 5)].error, '#VALOR!');
});

test('XLSX round-trip preserva fórmulas MÍNIMOSES e MÁXIMOSES', () => {
  assert.equal(ptBrFormulaToExcelEn('=MÍNIMOSES(B2:B3;A2:A3;"A")'), 'MINIFS(B2:B3,A2:A3,"A")');
  assert.equal(ptBrFormulaToExcelEn('=MÁXIMOSES(B2:B3;A2:A3;"A")'), 'MAXIFS(B2:B3,A2:A3,"A")');
  assert.equal(excelEnFormulaToPtBr('MINIFS(B2:B3,A2:A3,"A")'), '=MÍNIMOSES(B2:B3;A2:A3;"A")');
  assert.equal(excelEnFormulaToPtBr('MAXIFS(B2:B3,A2:A3,"A")'), '=MÁXIMOSES(B2:B3;A2:A3;"A")');

  const sheet = makeSheet('Resumo', {
    [cellKey(0, 0)]: { raw: 'Grupo' },
    [cellKey(0, 1)]: { raw: 'Valor' },
    [cellKey(1, 0)]: { raw: 'A' },
    [cellKey(1, 1)]: { raw: '10' },
    [cellKey(2, 0)]: { raw: 'A' },
    [cellKey(2, 1)]: { raw: '45' },
    [cellKey(3, 0)]: { raw: '=MÍNIMOSES(B2:B3;A2:A3;"A")' },
    [cellKey(3, 1)]: { raw: '=MÁXIMOSES(B2:B3;A2:A3;"A")' },
  });
  const wb = makeWorkbook([sheet]);
  const evaluated = evaluateWorkbook(wb);
  const bytes = buildXlsxBytes(wb, evaluated);
  const imported = importBufferToWorkbook(bytes, 'stage6.xlsx');

  assert.equal(imported.sheets[0].cells[cellKey(3, 0)]?.raw, '=MÍNIMOSES(B2:B3;A2:A3;"A")');
  assert.equal(imported.sheets[0].cells[cellKey(3, 1)]?.raw, '=MÁXIMOSES(B2:B3;A2:A3;"A")');
});

test('Filtros avançados por condição numérica/textual e deslocamento em edição estrutural', () => {
  const sheet = makeSheet(
    'Estoque',
    {
      [cellKey(0, 0)]: { raw: 'Produto' },
      [cellKey(0, 1)]: { raw: 'Preço' },
      [cellKey(1, 0)]: { raw: 'Mouse Óptico' },
      [cellKey(1, 1)]: { raw: '85', style: { numberFormat: 'currency', decimals: 2 } },
      [cellKey(2, 0)]: { raw: 'Teclado Mecânico' },
      [cellKey(2, 1)]: { raw: '320', style: { numberFormat: 'currency', decimals: 2 } },
      [cellKey(3, 0)]: { raw: 'Monitor 4K' },
      [cellKey(3, 1)]: { raw: '1850', style: { numberFormat: 'currency', decimals: 2 } },
      [cellKey(4, 0)]: { raw: 'Cabo HDMI' },
      [cellKey(4, 1)]: { raw: '' },
      [cellKey(5, 0)]: { raw: 'TOTAL GERAL' },
      [cellKey(5, 1)]: { raw: '=SOMA(B2:B5)' },
    },
    {
      autoFilter: {
        enabled: true,
        headerRow: 0,
        startCol: 0,
        endCol: 1,
        columnFilters: {},
        advancedFilters: {
          1: { operator: 'between', value: '100', value2: '1500' },
        },
      },
    }
  );

  const wb = makeWorkbook([sheet]);
  const evalMap = evaluateWorkbook(wb)[sheet.id];
  const hidden = computeFilteredOutRows(sheet, evalMap);

  assert.equal(hidden.has(1), true); // 85 < 100
  assert.equal(hidden.has(2), false); // 320 entre 100 e 1500
  assert.equal(hidden.has(3), true); // 1850 > 1500
  assert.equal(hidden.has(4), true); // vazio
  assert.equal(hidden.has(5), false); // TOTAL GERAL nunca é ocultado

  // Testar filtro de célula vazia combinado com texto
  const emptyFilteredSheet: Sheet = {
    ...sheet,
    autoFilter: {
      ...sheet.autoFilter!,
      advancedFilters: {
        0: { operator: 'contains', value: 'cabo' },
        1: { operator: 'empty', value: '' },
      },
    },
  };
  const hiddenEmpty = computeFilteredOutRows(emptyFilteredSheet, evalMap);
  assert.equal(hiddenEmpty.has(4), false); // Cabo HDMI com preço vazio passa
  assert.equal(hiddenEmpty.has(2), true);

  // Testar deslocamento de advancedFilters ao inserir coluna à esquerda de B (index 1)
  const shiftedWb = applyStructuralEditToWorkbook(wb, sheet.id, 'col', 1, 1);
  const shiftedAf = shiftedWb.sheets[0].autoFilter;
  assert.equal(shiftedAf?.advancedFilters?.[1], undefined);
  assert.deepEqual(shiftedAf?.advancedFilters?.[2], {
    operator: 'between',
    value: '100',
    value2: '1500',
  });
});

test('Tabela Dinâmica suporta MÍNIMO/MÁXIMO e atualização dinâmica após novos dados na origem', () => {
  const sourceSheet = makeSheet('Vendas', {
    [cellKey(0, 0)]: { raw: 'Categoria' },
    [cellKey(0, 1)]: { raw: 'Valor' },
    [cellKey(1, 0)]: { raw: 'Monitores' },
    [cellKey(1, 1)]: { raw: '1200' },
    [cellKey(2, 0)]: { raw: 'Monitores' },
    [cellKey(2, 1)]: { raw: '1900' },
    [cellKey(3, 0)]: { raw: 'Periféricos' },
    [cellKey(3, 1)]: { raw: '150' },
  });

  const baseWb = makeWorkbook([sourceSheet]);
  const baseEval = evaluateWorkbook(baseWb);

  const builtMax = buildPivotSheetContent(sourceSheet, baseEval[sourceSheet.id], 0, 1, 'MAX');
  const pivotSheet = makeSheet('Dinâmica 2', builtMax.cells, {
    charts: [builtMax.defaultChart],
    pivotMeta: {
      sourceSheetId: sourceSheet.id,
      sourceSheetName: sourceSheet.name,
      groupCol: 0,
      valueCol: 1,
      agg: 'MAX',
    },
  });

  const wbWithPivot = makeWorkbook([sourceSheet, pivotSheet]);
  const evalPivot1 = evaluateWorkbook(wbWithPivot)[pivotSheet.id];
  assert.equal(evalPivot1[cellKey(1, 1)].value, 1900); // Máx Monitores
  assert.equal(evalPivot1[cellKey(2, 1)].value, 150); // Máx Periféricos
  assert.equal(evalPivot1[cellKey(3, 0)].value, 'Total Geral');
  assert.equal(evalPivot1[cellKey(3, 1)].value, 1900); // =MÁXIMO(B2:B3)

  // Inserir nova categoria e novo máximo na aba de origem
  const updatedSource: Sheet = {
    ...sourceSheet,
    cells: {
      ...sourceSheet.cells,
      [cellKey(4, 0)]: { raw: 'Cadeiras' },
      [cellKey(4, 1)]: { raw: '2400' },
    },
  };
  const wbBeforeRefresh = makeWorkbook([updatedSource, pivotSheet]);
  const evalBeforeRefresh = evaluateWorkbook(wbBeforeRefresh);
  const refreshed = refreshPivotSheetInWorkbook(wbBeforeRefresh, pivotSheet.id, evalBeforeRefresh);

  assert.equal(refreshed.refreshed, true);
  const evalAfterRefresh = evaluateWorkbook(refreshed.workbook)[pivotSheet.id];
  assert.equal(evalAfterRefresh[cellKey(3, 0)].value, 'Cadeiras');
  assert.equal(evalAfterRefresh[cellKey(3, 1)].value, 2400);
  assert.equal(evalAfterRefresh[cellKey(4, 0)].value, 'Total Geral');
  assert.equal(evalAfterRefresh[cellKey(4, 1)].value, 2400);
  assert.equal(refreshed.workbook.sheets[1].charts[0].labelRange, 'A2:A4');
  assert.equal(refreshed.workbook.sheets[1].charts[0].dataRange, 'B2:B4');

  // Validar também agregação MIN (MÍNIMOSES)
  const builtMin = buildPivotSheetContent(updatedSource, evalBeforeRefresh[updatedSource.id], 0, 1, 'MIN');
  const minPivotSheet = makeSheet('Dinâmica Mín', builtMin.cells);
  const minEval = evaluateWorkbook(makeWorkbook([updatedSource, minPivotSheet]))[minPivotSheet.id];
  assert.equal(minEval[cellKey(1, 1)].value, 1200); // Mín Monitores
  assert.equal(minEval[cellKey(2, 1)].value, 150); // Mín Periféricos
  assert.equal(minEval[cellKey(4, 1)].value, 150); // =MÍNIMO(B2:B4)
});
