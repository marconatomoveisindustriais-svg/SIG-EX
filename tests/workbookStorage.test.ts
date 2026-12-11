import test from 'node:test';
import assert from 'node:assert/strict';
import { createInventoryWorkbook } from '../src/data/templates.ts';
import { cellKey } from '../src/utils/cellCoords.ts';
import {
  LEGACY_LOCAL_META_KEY,
  LEGACY_LOCAL_STORAGE_KEY,
  MAX_VERSION_SNAPSHOTS,
  MemoryStorageAdapter,
  StorageBackendAdapter,
  WorkbookRepository,
  loadLocalStorageWorkbookSync,
  parseAndValidateWorkbookBackupJson,
  serializeWorkbookBackupJson,
} from '../src/utils/workbookStorage.ts';

function installMockLocalStorage(failWithQuota = false) {
  const store = new Map<string, string>();
  const mock = {
    getItem: (k: string) => (store.has(k) ? store.get(k)! : null),
    setItem: (k: string, v: string) => {
      if (failWithQuota) {
        const err = new Error('Quota exceeded');
        err.name = 'QuotaExceededError';
        throw err;
      }
      store.set(k, v);
    },
    removeItem: (k: string) => {
      store.delete(k);
    },
    clear: () => store.clear(),
  };
  (globalThis as Record<string, unknown>).localStorage = mock;
  return () => {
    delete (globalThis as Record<string, unknown>).localStorage;
  };
}

test('ETAPA 5.1: Migracao de localStorage legado (azulplan_workbook_v1) e recuperacao do IndexedDB mais recente', async () => {
  const cleanup = installMockLocalStorage(false);
  try {
    const legacyWb = createInventoryWorkbook();
    legacyWb.title = 'Legado_AzulPlan.xlsx';
    globalThis.localStorage.setItem(LEGACY_LOCAL_STORAGE_KEY, JSON.stringify(legacyWb));
    globalThis.localStorage.setItem(
      LEGACY_LOCAL_META_KEY,
      JSON.stringify({ updatedAt: 1_000 })
    );

    const localRec = loadLocalStorageWorkbookSync();
    assert.ok(localRec);
    assert.equal(localRec.workbook.title, 'Legado_AzulPlan.xlsx');

    const adapter = new MemoryStorageAdapter();
    const repo = new WorkbookRepository(adapter);

    // First startup migrates localStorage -> primary adapter
    const hydrated1 = await repo.hydrateStartup(localRec);
    assert.ok(hydrated1);
    assert.equal(hydrated1.migrated, true);
    assert.equal(hydrated1.workbook.title, 'Legado_AzulPlan.xlsx');

    // Simulate a newer save in primary adapter (e.g., IndexedDB holds newer edits than stale localStorage)
    const newerWb = structuredClone(legacyWb);
    newerWb.title = 'Versao_IndexedDB_Mais_Recente.xlsx';
    await adapter.saveActiveWorkbook(newerWb, 5_000);

    const hydrated2 = await repo.hydrateStartup(localRec);
    assert.ok(hydrated2);
    assert.equal(hydrated2.workbook.title, 'Versao_IndexedDB_Mais_Recente.xlsx');
    assert.equal(hydrated2.migrated, false);
  } finally {
    cleanup();
  }
});

test('ETAPA 5.2: Exposicao real de erros de cota / armazenamento ao salvar', async () => {
  const cleanup = installMockLocalStorage(true);
  try {
    // Case A: Primary IDB adapter succeeds, localStorage mirror throws QuotaExceededError -> warns clearly
    const idbLikeAdapter: StorageBackendAdapter = {
      kind: 'indexeddb',
      async getActiveWorkbook() {
        return null;
      },
      async saveActiveWorkbook() {},
      async listVersions() {
        return [];
      },
      async putVersion() {},
      async deleteVersion() {},
      async clearVersions() {},
    };
    const repoA = new WorkbookRepository(idbLikeAdapter);
    const wb = createInventoryWorkbook();
    const resA = await repoA.saveWorkbook(wb);
    assert.equal(resA.ok, true);
    assert.equal(resA.backend, 'indexeddb');
    assert.match(resA.warning || '', /armazenamento rápido limitado/i);

    // Case B: Both IDB and localStorage fail -> returns ok: false with clear PT-BR error
    const failingAdapter: StorageBackendAdapter = {
      kind: 'indexeddb',
      async getActiveWorkbook() {
        return null;
      },
      async saveActiveWorkbook() {
        throw new Error('Falha no IndexedDB');
      },
      async listVersions() {
        return [];
      },
      async putVersion() {},
      async deleteVersion() {},
      async clearVersions() {},
    };
    const repoB = new WorkbookRepository(failingAdapter);
    const resB = await repoB.saveWorkbook(wb);
    assert.equal(resB.ok, false);
    assert.match(resB.error || '', /Cota do navegador/i);
  } finally {
    cleanup();
  }
});

test('ETAPA 5.3: Historico de versoes (criar, limitar quantidade, listar, restaurar e excluir)', async () => {
  const adapter = new MemoryStorageAdapter();
  const repo = new WorkbookRepository(adapter);
  const wb1 = createInventoryWorkbook();
  wb1.title = 'V1.xlsx';

  const snap1 = await repo.createVersionSnapshot(wb1, 'Versão inicial', { force: true });
  assert.ok(snap1);

  // Non-forced auto snapshot within minAutoIntervalMs is skipped
  const skipped = await repo.createVersionSnapshot(wb1, 'Salvamento automático', {
    force: false,
    minAutoIntervalMs: 60_000,
  });
  assert.equal(skipped, null);

  // Forced snapshots exceeding MAX_VERSION_SNAPSHOTS prune oldest ones
  for (let i = 2; i <= MAX_VERSION_SNAPSHOTS + 3; i++) {
    const wbN = structuredClone(wb1);
    wbN.title = `V${i}.xlsx`;
    await repo.createVersionSnapshot(wbN, `Ponto ${i}`, { force: true });
  }

  const list = await repo.listVersions();
  assert.equal(list.length, MAX_VERSION_SNAPSHOTS);

  const restored = await repo.restoreVersion(snap1.id).catch(() => null);
  // snap1 was pruned after exceeding MAX_VERSION_SNAPSHOTS; restoring latest existing works
  assert.equal(restored, null);
  const latest = list[0];
  const restoredLatest = await repo.restoreVersion(latest.id);
  assert.ok(restoredLatest);
  assert.equal(restoredLatest.title, latest.title);

  await repo.deleteVersion(latest.id);
  const afterDelete = await repo.listVersions();
  assert.equal(afterDelete.length, MAX_VERSION_SNAPSHOTS - 1);
});

test('ETAPA 5.4: Backup e restauracao JSON com validacao estrutural e sanitizacao de hyperlinks', () => {
  const wb = createInventoryWorkbook();
  wb.sheets[0].cells[cellKey(0, 0)] = {
    raw: 'Link Seguro',
    hyperlink: 'https://ecxell.example.com',
  };
  wb.sheets[0].cells[cellKey(0, 1)] = {
    raw: 'XSS Link',
    hyperlink: 'javascript:alert(1)',
  };

  const json = serializeWorkbookBackupJson(wb);
  const restored = parseAndValidateWorkbookBackupJson(json);

  assert.equal(restored.workbook.title, wb.title);
  assert.equal(restored.workbook.sheets.length, wb.sheets.length);
  assert.equal(
    restored.workbook.sheets[0].cells[cellKey(0, 0)]?.hyperlink,
    'https://ecxell.example.com'
  );
  // Malicious hyperlink stripped during validation
  assert.equal(restored.workbook.sheets[0].cells[cellKey(0, 1)]?.hyperlink, undefined);

  // Direct workbook JSON without envelope is also accepted
  const directRes = parseAndValidateWorkbookBackupJson(JSON.stringify(wb));
  assert.equal(directRes.workbook.title, wb.title);

  // Malformed or invalid JSON is rejected cleanly
  assert.throws(() => parseAndValidateWorkbookBackupJson('{invalid'), /JSON inválido/i);
  assert.throws(
    () => parseAndValidateWorkbookBackupJson(JSON.stringify({ sheets: [] })),
    /nenhuma aba/i
  );
  assert.throws(
    () =>
      parseAndValidateWorkbookBackupJson(
        JSON.stringify({ format: 'outro-app', workbook: wb })
      ),
    /não reconhecido/i
  );
});

test('ETAPA 5.5: Workbook maior que 2 MB pula espelho no localStorage sem erro ou aviso', async () => {
  const cleanup = installMockLocalStorage(false);
  try {
    const wb = createInventoryWorkbook();
    // Preenche uma célula grande (> 2 MB) para ultrapassar MAX_LOCAL_STORAGE_MIRROR_BYTES
    wb.sheets[0].cells[cellKey(50, 0)] = { raw: 'X'.repeat(2_200_000) };

    let idbSaved = false;
    const idbAdapter: StorageBackendAdapter = {
      kind: 'indexeddb',
      async getActiveWorkbook() {
        return null;
      },
      async saveActiveWorkbook() {
        idbSaved = true;
      },
      async listVersions() {
        return [];
      },
      async putVersion() {},
      async deleteVersion() {},
      async clearVersions() {},
    };

    const repo = new WorkbookRepository(idbAdapter);
    const res = await repo.saveWorkbook(wb);
    assert.equal(idbSaved, true);
    assert.equal(res.ok, true);
    assert.equal(res.backend, 'indexeddb');
    assert.equal(res.warning, undefined);
    assert.equal(res.error, undefined);
    assert.equal(globalThis.localStorage.getItem(LEGACY_LOCAL_STORAGE_KEY), null);
  } finally {
    cleanup();
  }
});
