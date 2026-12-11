import test from 'node:test';
import assert from 'node:assert/strict';
import { Sheet, Workbook } from '../src/types/spreadsheet.ts';
import { adjustFormulaReferences, cellKey } from '../src/utils/cellCoords.ts';
import { evaluateWorkbook } from '../src/engine/formulaEngine.ts';
import {
  adjustFormulaOnStructuralEdit,
  applyStructuralEditToWorkbook,
  buildClipboardFromSelection,
  computeFilteredOutRows,
  getCtrlJumpTarget,
  getDataRegionBounds,
  makeUniqueSheetName,
  moveSheetInWorkbook,
  pasteClipboardIntoSheet,
  renameSheetInWorkbook,
} from '../src/utils/sheetOperations.ts';

function makeSheet(id: string, name: string, cells: Record<string, string> = {}): Sheet {
  return {
    id,
    name,
    rowCount: 30,
    colCount: 15,
    cells: Object.fromEntries(Object.entries(cells).map(([k, raw]) => [k, { raw }])),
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
  };
}

function makeWorkbook(sheets: Sheet[]): Workbook {
  return {
    id: 'wb-ops-test',
    title: 'Operacoes.xlsx',
    activeSheetId: sheets[0].id,
    sheets,
    themeAccent: 'sky',
    pageSetup: { orientation: 'landscape', margins: 'normal' },
  };
}

test('ETAPA 4.1: Insercao/exclusao de linhas e colunas ajusta formulas locais, cruzadas e metadados', () => {
  const s1 = makeSheet('s1', 'Estoque Atual', {
    [cellKey(0, 0)]: 'Item',
    [cellKey(1, 0)]: 'A',
    [cellKey(2, 0)]: 'B',
    [cellKey(3, 0)]: 'Total',
    [cellKey(3, 1)]: '=SOMA($B$2:B3)+B2',
  });
  s1.colWidths = { 1: 140 };
  s1.rowHeights = { 2: 36 };
  s1.merges = [{ startRow: 3, startCol: 2, endRow: 3, endCol: 4 }];
  s1.conditionalRules = [
    {
      id: 'r1',
      range: { startRow: 1, startCol: 1, endRow: 2, endCol: 1 },
      type: 'greaterThan',
      value: '10',
      backgroundColor: '#FEE2E2',
      textColor: '#991B1B',
    },
  ];
  s1.autoFilter = {
    enabled: true,
    headerRow: 0,
    startCol: 0,
    endCol: 2,
    columnFilters: { 1: ['10'] },
  };
  s1.freezePane = { rows: 1, cols: 1 };

  const s2 = makeSheet('s2', 'Resumo', {
    [cellKey(0, 0)]: "='Estoque Atual'!$B$2+'Estoque Atual'!B3",
    [cellKey(1, 0)]: '=SOMA("A1",1)',
  });

  const wb = makeWorkbook([s1, s2]);

  // Insert row at index 1 (before row 2)
  const afterInsRow = applyStructuralEditToWorkbook(wb, 's1', 'row', 1, 1);
  const s1Ins = afterInsRow.sheets[0];
  const s2Ins = afterInsRow.sheets[1];

  assert.equal(s1Ins.rowCount, 31);
  assert.equal(s1Ins.cells[cellKey(4, 1)]?.raw, '=SOMA($B$3:B4)+B3');
  assert.equal(s1Ins.rowHeights[3], 36);
  assert.deepEqual(s1Ins.merges[0], { startRow: 4, startCol: 2, endRow: 4, endCol: 4 });
  assert.deepEqual(s1Ins.conditionalRules[0].range, {
    startRow: 2,
    startCol: 1,
    endRow: 3,
    endCol: 1,
  });
  assert.equal(s1Ins.freezePane.rows, 1); // index 1 >= freezePane.rows 1, so stays 1
  assert.equal(s2Ins.cells[cellKey(0, 0)]?.raw, "='Estoque Atual'!$B$3+'Estoque Atual'!B4");
  assert.equal(s2Ins.cells[cellKey(1, 0)]?.raw, '=SOMA("A1",1)'); // string literal untouched

  // Delete row 1 (index 1 in original wb where B2 is referenced directly)
  const afterDelRow = applyStructuralEditToWorkbook(wb, 's1', 'row', 1, -1);
  assert.equal(afterDelRow.sheets[0].cells[cellKey(2, 1)]?.raw, '=SOMA($B$2:B2)+#REF!');
  assert.equal(afterDelRow.sheets[1].cells[cellKey(0, 0)]?.raw, "=#REF!+'Estoque Atual'!B2");

  // Insert col at index 0 -> shifts B->C across local & cross-sheet + autoFilter columnFilters key 1->2
  const afterInsCol = applyStructuralEditToWorkbook(wb, 's1', 'col', 0, 1);
  assert.equal(afterInsCol.sheets[0].colWidths[2], 140);
  assert.deepEqual(afterInsCol.sheets[0].autoFilter?.columnFilters, { 2: ['10'] });
  assert.equal(afterInsCol.sheets[0].autoFilter?.startCol, 1);
  assert.equal(afterInsCol.sheets[0].autoFilter?.endCol, 3);
  assert.equal(afterInsCol.sheets[0].freezePane.cols, 2);
  assert.equal(
    adjustFormulaOnStructuralEdit('=SOMA(B1:D3)', 'Plan1', 'Plan1', 'col', 1, -1),
    '=SOMA(B1:C3)'
  );
});

test('ETAPA 4.2: Renomear aba reescreve referencias cruzadas e valida duplicidade/vazio', () => {
  const s1 = makeSheet('s1', 'Estoque Atual', { [cellKey(0, 0)]: '100' });
  const s2 = makeSheet('s2', 'Dados', { [cellKey(0, 0)]: '50' });
  const s3 = makeSheet('s3', 'Painel', {
    [cellKey(0, 0)]: "='Estoque Atual'!A1+Dados!A1",
  });
  const wb = makeWorkbook([s1, s2, s3]);

  const emptyErr = renameSheetInWorkbook(wb, 's1', '   ');
  assert.ok(emptyErr.error);

  const dupErr = renameSheetInWorkbook(wb, 's1', 'dados');
  assert.ok(dupErr.error);

  const r1 = renameSheetInWorkbook(wb, 's1', 'Inventario');
  assert.equal(r1.error, undefined);
  assert.equal(r1.workbook.sheets[2].cells[cellKey(0, 0)]?.raw, '=Inventario!A1+Dados!A1');

  const r2 = renameSheetInWorkbook(r1.workbook, 's2', 'Base Principal');
  assert.equal(r2.error, undefined);
  assert.equal(
    r2.workbook.sheets[2].cells[cellKey(0, 0)]?.raw,
    "=Inventario!A1+'Base Principal'!A1"
  );
});

test('ETAPA 4.3: Mover abas e gerar nomes unicos de abas', () => {
  const wb = makeWorkbook([
    makeSheet('s1', 'Aba 1'),
    makeSheet('s2', 'Aba 2'),
    makeSheet('s3', 'Aba 3'),
  ]);

  const movedRight = moveSheetInWorkbook(wb, 's1', 'right');
  assert.deepEqual(
    movedRight.sheets.map((s) => s.id),
    ['s2', 's1', 's3']
  );

  const movedLeftEdge = moveSheetInWorkbook(wb, 's1', 'left');
  assert.deepEqual(
    movedLeftEdge.sheets.map((s) => s.id),
    ['s1', 's2', 's3']
  );

  assert.equal(makeUniqueSheetName('Aba 1', wb.sheets), 'Aba 1 (2)');
});

test('ETAPA 4.4: Copiar, recortar, colar com deslocamento relativo correto, tiling 1x1 e somente valores', () => {
  const s1 = makeSheet('s1', 'Plan1', {
    [cellKey(0, 0)]: '10',
    [cellKey(1, 0)]: '20',
    [cellKey(0, 1)]: '=A1*2',
  });
  const wb = makeWorkbook([s1]);
  const evaluated = evaluateWorkbook(wb).s1;

  // Copy B1 (=A1*2) and paste to B2 -> should become =A2*2 (and second paste at B3 -> =A3*2)
  const { clipboard } = buildClipboardFromSelection(
    s1,
    { startRow: 0, startCol: 1, endRow: 0, endCol: 1 },
    evaluated,
    false
  );
  assert.deepEqual(clipboard.sourceRange, { startRow: 0, startCol: 1, endRow: 0, endCol: 1 });

  const afterPasteSingle = pasteClipboardIntoSheet(
    s1,
    clipboard,
    { startRow: 1, startCol: 1, endRow: 1, endCol: 1 },
    evaluated,
    adjustFormulaReferences,
    false
  );
  assert.equal(afterPasteSingle.cells[cellKey(1, 1)]?.raw, '=A2*2');

  // Tile 1x1 clipboard onto B2:B4
  const afterTilePaste = pasteClipboardIntoSheet(
    s1,
    clipboard,
    { startRow: 1, startCol: 1, endRow: 3, endCol: 1 },
    evaluated,
    adjustFormulaReferences,
    false
  );
  assert.equal(afterTilePaste.cells[cellKey(1, 1)]?.raw, '=A2*2');
  assert.equal(afterTilePaste.cells[cellKey(2, 1)]?.raw, '=A3*2');
  assert.equal(afterTilePaste.cells[cellKey(3, 1)]?.raw, '=A4*2');

  // Values-only paste preserves formatted value even on another sheet
  const afterValuesPaste = pasteClipboardIntoSheet(
    makeSheet('s2', 'Plan2'),
    clipboard,
    { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
    {},
    adjustFormulaReferences,
    true
  );
  assert.equal(afterValuesPaste.cells[cellKey(0, 0)]?.raw, '20');

  // Cut preserves formula exact reference and clears source
  const { clipboard: cutClip } = buildClipboardFromSelection(
    s1,
    { startRow: 0, startCol: 1, endRow: 0, endCol: 1 },
    evaluated,
    true
  );
  const afterCutPaste = pasteClipboardIntoSheet(
    s1,
    cutClip,
    { startRow: 4, startCol: 4, endRow: 4, endCol: 4 },
    evaluated,
    adjustFormulaReferences,
    false
  );
  assert.equal(afterCutPaste.cells[cellKey(0, 1)], undefined);
  assert.equal(afterCutPaste.cells[cellKey(4, 4)]?.raw, '=A1*2');
});

test('ETAPA 4.5: Navegacao Ctrl+Setas, Ctrl+A regiao de dados e linhas filtradas', () => {
  const s1 = makeSheet('s1', 'Plan1', {
    [cellKey(0, 0)]: 'Categoria',
    [cellKey(0, 1)]: 'Valor',
    [cellKey(1, 0)]: 'Hardware',
    [cellKey(1, 1)]: '100',
    [cellKey(2, 0)]: 'Software',
    [cellKey(2, 1)]: '200',
    [cellKey(5, 0)]: 'Outro Bloco',
  });
  s1.autoFilter = {
    enabled: true,
    headerRow: 0,
    startCol: 0,
    endCol: 1,
    columnFilters: { 0: ['Hardware'] },
  };
  const wb = makeWorkbook([s1]);
  const ev = evaluateWorkbook(wb).s1;

  // Ctrl+Down from A1 stops at end of contiguous block (A3)
  assert.deepEqual(getCtrlJumpTarget(s1, { row: 0, col: 0 }, 1, 0), { row: 2, col: 0 });
  // Ctrl+Down from A3 jumps across blank A4:A5 to A6 (row 5)
  assert.deepEqual(getCtrlJumpTarget(s1, { row: 2, col: 0 }, 1, 0), { row: 5, col: 0 });
  // Ctrl+A data region around B2 returns A1:B3
  assert.deepEqual(getDataRegionBounds(s1, { row: 1, col: 1 }), {
    startRow: 0,
    startCol: 0,
    endRow: 2,
    endCol: 1,
  });

  // AutoFilter hides row 2 (Software), keeps row 1 (Hardware)
  const hiddenByFilter = computeFilteredOutRows(s1, ev);
  assert.equal(hiddenByFilter.has(1), false);
  assert.equal(hiddenByFilter.has(2), true);
});
