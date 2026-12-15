import test from 'node:test';
import assert from 'node:assert/strict';
import {
  MAX_AGENT_MESSAGE_CHARS,
  MAX_HISTORY_ITEMS,
  MAX_HISTORY_ITEM_CHARS,
  MAX_OTHER_SHEETS_SUMMARY_CHARS,
  MAX_SERVER_ARRAY_ACTIONS,
  MAX_SERVER_SET_CELLS,
  MAX_TABLE_MARKDOWN_CHARS,
  RATE_LIMIT_MAX_REQUESTS,
  RATE_LIMIT_WINDOW_MS,
  RateLimitEntry,
  TABLE_TRUNCATION_WARNING,
  capCollectedActions,
  checkAiRateLimit,
  parseTrustProxySetting,
  sanitizeAgentRequestBody,
} from '../src/server/aiAgentHelpers';

test('parseTrustProxySetting interpreta valores numéricos, strings e indefinido corretamente', () => {
  assert.equal(parseTrustProxySetting(undefined), undefined);
  assert.equal(parseTrustProxySetting(''), undefined);
  assert.equal(parseTrustProxySetting('   '), undefined);
  assert.equal(parseTrustProxySetting('1'), 1);
  assert.equal(parseTrustProxySetting('2'), 2);
  assert.equal(parseTrustProxySetting('loopback'), 'loopback');
});

test('checkAiRateLimit bloqueia após 20 req/min com Retry-After e libera após expiração da janela', () => {
  const store = new Map<string, RateLimitEntry>();
  const t0 = 1_000_000;

  for (let i = 0; i < RATE_LIMIT_MAX_REQUESTS; i++) {
    const res = checkAiRateLimit(store, '203.0.113.10', t0 + i * 100);
    assert.equal(res.allowed, true);
  }

  // 21a requisição aos 15 segundos da janela -> Retry-After = 45s
  const blocked = checkAiRateLimit(store, '203.0.113.10', t0 + 15_000);
  assert.equal(blocked.allowed, false);
  assert.equal(blocked.retryAfterSeconds, 45);

  // Outro IP não é afetado
  const otherIp = checkAiRateLimit(store, '203.0.113.11', t0 + 15_000);
  assert.equal(otherIp.allowed, true);

  // Após expirar os 60s da janela, libera novamente
  const afterWindow = checkAiRateLimit(store, '203.0.113.10', t0 + RATE_LIMIT_WINDOW_MS + 1);
  assert.equal(afterWindow.allowed, true);
  assert.equal(afterWindow.retryAfterSeconds, 0);
});

test('sanitizeAgentRequestBody valida mensagem até 8000 chars, filtra history malformado e trunca contexto', () => {
  // Rejeita mensagem > 8000 caracteres
  const tooLong = sanitizeAgentRequestBody({
    message: 'a'.repeat(MAX_AGENT_MESSAGE_CHARS + 1),
    sheetContext: { tableMarkdown: '' },
  });
  assert.equal(tooLong.ok, false);

  // Aceita mensagem válida, filtra history malformado e trunca textos/contexto
  const longHistoryText = 'H'.repeat(MAX_HISTORY_ITEM_CHARS + 200);
  const longTable = 'T'.repeat(MAX_TABLE_MARKDOWN_CHARS + 500);
  const longSummary = 'S'.repeat(MAX_OTHER_SHEETS_SUMMARY_CHARS + 300);

  const historyInput = [
    null,
    { role: 'system', text: 'invalido' },
    { role: 'user', text: 123 },
    ...Array.from({ length: 10 }, (_, idx) => ({
      role: idx % 2 === 0 ? 'user' : 'assistant',
      text: idx === 9 ? longHistoryText : `msg-${idx}`,
    })),
  ];

  const valid = sanitizeAgentRequestBody({
    message: 'Analise a planilha',
    history: historyInput,
    sheetContext: {
      workbookTitle: 'Logistica.xlsx',
      activeSheetName: 'Estoque',
      activeCell: 'A1',
      selection: 'A1:D10',
      tableMarkdown: longTable,
      otherSheetsSummary: longSummary,
    },
  });

  assert.equal(valid.ok, true);
  if (!valid.ok) return;

  assert.equal(valid.history.length, MAX_HISTORY_ITEMS);
  assert.equal(valid.history[0].text, 'msg-2');
  assert.equal(valid.history[MAX_HISTORY_ITEMS - 1].text.length, MAX_HISTORY_ITEM_CHARS);

  assert.ok(valid.sheetContext.tableMarkdown.endsWith(TABLE_TRUNCATION_WARNING));
  assert.equal(
    valid.sheetContext.tableMarkdown.length,
    MAX_TABLE_MARKDOWN_CHARS + 1 + TABLE_TRUNCATION_WARNING.length
  );
  assert.equal(valid.sheetContext.otherSheetsSummary.length, MAX_OTHER_SHEETS_SUMMARY_CHARS);
});

test('capCollectedActions limita setCells a 2000 e arrays estruturais a 10 itens cada', () => {
  const capped = capCollectedActions({
    setCells: Array.from({ length: 2100 }, (_, i) => ({ cell: `A${i + 1}`, value: '1' })),
    createCharts: Array.from({ length: 15 }, (_, i) => ({
      title: `G${i}`,
      chartType: 'column',
      labelRange: 'A1:A2',
      dataRange: 'B1:B2',
    })),
    conditionalRules: Array.from({ length: 14 }, () => ({
      range: 'A1:A5',
      ruleType: 'greaterThan',
      value: '10',
      preset: 'sky',
    })),
    createSheets: Array.from({ length: 12 }, (_, i) => ({
      name: `S${i}`,
      cells: [{ cell: 'A1', value: 'x' }],
    })),
    sortColumn: { column: 'A', direction: 'asc' },
    selectRange: 'A1:B5',
  });

  assert.equal(capped.setCells.length, MAX_SERVER_SET_CELLS);
  assert.equal(capped.createCharts.length, MAX_SERVER_ARRAY_ACTIONS);
  assert.equal(capped.conditionalRules.length, MAX_SERVER_ARRAY_ACTIONS);
  assert.equal(capped.createSheets.length, MAX_SERVER_ARRAY_ACTIONS);
  assert.deepEqual(capped.sortColumn, { column: 'A', direction: 'asc' });
  assert.equal(capped.selectRange, 'A1:B5');
});
