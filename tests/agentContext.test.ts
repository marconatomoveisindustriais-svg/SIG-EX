import test from 'node:test';
import assert from 'node:assert/strict';
import { createBlankWorkbook } from '../src/data/templates';
import { evaluateWorkbook } from '../src/engine/formulaEngine';
import { buildSheetContext } from '../src/utils/agentContext';
import { cellKey } from '../src/utils/cellCoords';

test('buildSheetContext: não trunca planilhas dentro de 60 linhas x 20 colunas', () => {
  const wb = createBlankWorkbook();
  const s = wb.sheets[0];
  s.cells[cellKey(0, 0)] = { raw: 'Item' };
  s.cells[cellKey(0, 1)] = { raw: 'Valor' };
  s.cells[cellKey(59, 0)] = { raw: 'Último' };
  s.cells[cellKey(59, 19)] = { raw: '99' };

  const ev = evaluateWorkbook(wb)[s.id];
  const ctx = buildSheetContext({
    workbook: wb,
    activeSheet: s,
    evaluatedMap: ev,
    activeCell: { row: 0, col: 0 },
    selection: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
  });

  assert.equal(ctx.truncated, false);
  assert.ok(!ctx.tableMarkdown.includes('[AVISO: tabela truncada'));
  assert.ok(ctx.tableMarkdown.includes('60 | Último'));
  assert.ok(ctx.tableMarkdown.includes('| T'));
});

test('buildSheetContext: inclui aviso de truncamento e truncated=true quando excede 60 linhas ou 20 colunas', () => {
  const wb = createBlankWorkbook();
  const s = wb.sheets[0];
  s.rowCount = 90;
  s.colCount = 30;
  s.cells[cellKey(0, 0)] = { raw: 'Header' };
  s.cells[cellKey(79, 24)] = { raw: 'ForaDoCorte' };

  const ev = evaluateWorkbook(wb)[s.id];
  const ctx = buildSheetContext({
    workbook: wb,
    activeSheet: s,
    evaluatedMap: ev,
    activeCell: { row: 0, col: 0 },
    selection: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
  });

  assert.equal(ctx.truncated, true);
  assert.ok(
    ctx.tableMarkdown.includes(
      '[AVISO: tabela truncada. A planilha tem 80 linhas e 25 colunas com dados; apenas as primeiras 60 linhas e 20 colunas foram enviadas. Não afirme totais de dados que você não viu.]'
    )
  );
  assert.ok(!ctx.tableMarkdown.includes('ForaDoCorte'));
});
