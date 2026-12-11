import {
  CellMap,
  PageSetup,
  Sheet,
  ThemeAccent,
  Workbook,
} from '../types/spreadsheet';
import { sanitizeHyperlink } from './xlsxIO';

export const LEGACY_LOCAL_STORAGE_KEY = 'azulplan_workbook_v1';
export const LEGACY_LOCAL_META_KEY = 'azulplan_workbook_meta_v1';
export const INDEXED_DB_NAME = 'ecxell_workbook_db';
export const INDEXED_DB_VERSION = 1;
export const MAX_VERSION_SNAPSHOTS = 25;
export const MAX_JSON_BACKUP_BYTES = 25 * 1024 * 1024;

export type StorageBackendType = 'indexeddb' | 'localstorage' | 'memory';

export interface SaveWorkbookResult {
  ok: boolean;
  backend: StorageBackendType;
  savedAtLabel: string;
  updatedAt: number;
  warning?: string;
  error?: string;
}

export interface WorkbookVersionSnapshot {
  id: string;
  workbookId: string;
  title: string;
  reason: string;
  createdAt: number;
  createdAtLabel: string;
  sheetCount: number;
  filledCellCount: number;
  workbook: Workbook;
}

export interface WorkbookBackupEnvelope {
  format: 'ecxell-backup';
  schemaVersion: 1;
  exportedAt: string;
  workbook: Workbook;
}

export interface StorageBackendAdapter {
  readonly kind: StorageBackendType;
  getActiveWorkbook(): Promise<{ workbook: Workbook; updatedAt: number } | null>;
  saveActiveWorkbook(workbook: Workbook, updatedAt: number): Promise<void>;
  listVersions(): Promise<WorkbookVersionSnapshot[]>;
  putVersion(snapshot: WorkbookVersionSnapshot): Promise<void>;
  deleteVersion(id: string): Promise<void>;
  clearVersions(): Promise<void>;
}

const VALID_ACCENTS: ThemeAccent[] = ['sky', 'ocean', 'cobalt', 'indigo'];

export function countWorkbookFilledCells(workbook: Workbook): number {
  let count = 0;
  for (const s of workbook.sheets) {
    for (const cell of Object.values(s.cells)) {
      if (cell && cell.raw !== '') count++;
    }
  }
  return count;
}

/**
 * Validates and normalizes an untrusted Workbook object (from localStorage, IndexedDB, or JSON backup).
 * Sanitizes hyperlinks and enforces safe bounds without discarding valid user data.
 */
export function normalizeAndValidateWorkbook(input: unknown): Workbook {
  if (!input || typeof input !== 'object') {
    throw new Error('Estrutura de pasta de trabalho inválida.');
  }
  const obj = input as Record<string, unknown>;
  if (!Array.isArray(obj.sheets) || obj.sheets.length === 0) {
    throw new Error('O arquivo não possui nenhuma aba de planilha válida.');
  }

  const normalizedSheets: Sheet[] = obj.sheets.map((rawSheet, idx) => {
    if (!rawSheet || typeof rawSheet !== 'object') {
      throw new Error(`Aba na posição ${idx + 1} está corrompida.`);
    }
    const rs = rawSheet as Record<string, unknown>;
    const rawName = typeof rs.name === 'string' && rs.name.trim() ? rs.name.trim() : `Planilha${idx + 1}`;
    const rawId = typeof rs.id === 'string' && rs.id.trim() ? rs.id : `sheet-${idx + 1}-${Date.now()}`;

    const rawCellsObj =
      rs.cells && typeof rs.cells === 'object' && !Array.isArray(rs.cells)
        ? (rs.cells as Record<string, unknown>)
        : {};
    const sanitizedCells: CellMap = {};

    for (const [k, cellVal] of Object.entries(rawCellsObj)) {
      if (!/^\d+,\d+$/.test(k) || !cellVal || typeof cellVal !== 'object') continue;
      const cv = cellVal as Record<string, unknown>;
      const rawStr = typeof cv.raw === 'string' ? cv.raw : cv.raw != null ? String(cv.raw) : '';
      const safeLink =
        typeof cv.hyperlink === 'string' ? sanitizeHyperlink(cv.hyperlink) : undefined;
      sanitizedCells[k] = {
        raw: rawStr,
        ...(cv.style && typeof cv.style === 'object' ? { style: cv.style as Sheet['cells'][string]['style'] } : {}),
        ...(typeof cv.comment === 'string' && cv.comment ? { comment: cv.comment } : {}),
        ...(safeLink ? { hyperlink: safeLink } : {}),
        ...(cv.validation && typeof cv.validation === 'object'
          ? { validation: cv.validation as Sheet['cells'][string]['validation'] }
          : {}),
      };
    }

    const rowCount =
      typeof rs.rowCount === 'number' && Number.isFinite(rs.rowCount)
        ? Math.max(20, Math.min(5000, Math.floor(rs.rowCount)))
        : 80;
    const colCount =
      typeof rs.colCount === 'number' && Number.isFinite(rs.colCount)
        ? Math.max(10, Math.min(200, Math.floor(rs.colCount)))
        : 26;

    const freezeRaw =
      rs.freezePane && typeof rs.freezePane === 'object'
        ? (rs.freezePane as Record<string, unknown>)
        : {};

    return {
      id: rawId,
      name: rawName.slice(0, 31),
      tabColor: typeof rs.tabColor === 'string' && rs.tabColor ? rs.tabColor : undefined,
      rowCount,
      colCount,
      cells: sanitizedCells,
      colWidths:
        rs.colWidths && typeof rs.colWidths === 'object'
          ? (rs.colWidths as Record<number, number>)
          : {},
      rowHeights:
        rs.rowHeights && typeof rs.rowHeights === 'object'
          ? (rs.rowHeights as Record<number, number>)
          : {},
      hiddenRows: Array.isArray(rs.hiddenRows)
        ? rs.hiddenRows.filter((n): n is number => typeof n === 'number')
        : [],
      hiddenCols: Array.isArray(rs.hiddenCols)
        ? rs.hiddenCols.filter((n): n is number => typeof n === 'number')
        : [],
      merges: Array.isArray(rs.merges) ? (rs.merges as Sheet['merges']) : [],
      conditionalRules: Array.isArray(rs.conditionalRules)
        ? (rs.conditionalRules as Sheet['conditionalRules'])
        : [],
      charts: Array.isArray(rs.charts) ? (rs.charts as Sheet['charts']) : [],
      autoFilter:
        rs.autoFilter && typeof rs.autoFilter === 'object'
          ? (rs.autoFilter as Sheet['autoFilter'])
          : undefined,
      freezePane: {
        rows: typeof freezeRaw.rows === 'number' ? Math.max(0, freezeRaw.rows) : 0,
        cols: typeof freezeRaw.cols === 'number' ? Math.max(0, freezeRaw.cols) : 0,
      },
      showGridlines: typeof rs.showGridlines === 'boolean' ? rs.showGridlines : true,
      showHeaders: typeof rs.showHeaders === 'boolean' ? rs.showHeaders : true,
      protected: typeof rs.protected === 'boolean' ? rs.protected : false,
    };
  });

  const activeId =
    typeof obj.activeSheetId === 'string' &&
    normalizedSheets.some((s) => s.id === obj.activeSheetId)
      ? obj.activeSheetId
      : normalizedSheets[0].id;

  const themeAccent: ThemeAccent =
    typeof obj.themeAccent === 'string' &&
    VALID_ACCENTS.includes(obj.themeAccent as ThemeAccent)
      ? (obj.themeAccent as ThemeAccent)
      : 'sky';

  const rawPage =
    obj.pageSetup && typeof obj.pageSetup === 'object'
      ? (obj.pageSetup as Record<string, unknown>)
      : {};
  const pageSetup: PageSetup = {
    orientation: rawPage.orientation === 'portrait' ? 'portrait' : 'landscape',
    margins:
      rawPage.margins === 'narrow' || rawPage.margins === 'wide' ? rawPage.margins : 'normal',
  };

  return {
    id: typeof obj.id === 'string' && obj.id.trim() ? obj.id : `wb-${Date.now()}`,
    title:
      typeof obj.title === 'string' && obj.title.trim()
        ? obj.title.trim()
        : 'Planilha_Sem_Titulo.xlsx',
    activeSheetId: activeId,
    sheets: normalizedSheets,
    themeAccent,
    pageSetup,
    lastSavedAt: typeof obj.lastSavedAt === 'string' ? obj.lastSavedAt : undefined,
  };
}

/**
 * Synchronous read from localStorage for instant initial render and backwards compatibility
 * with existing `azulplan_workbook_v1` data.
 */
export function loadLocalStorageWorkbookSync(): {
  workbook: Workbook;
  updatedAt: number;
} | null {
  try {
    if (typeof localStorage === 'undefined') return null;
    const saved = localStorage.getItem(LEGACY_LOCAL_STORAGE_KEY);
    if (!saved) return null;
    const parsed = JSON.parse(saved);
    const workbook = normalizeAndValidateWorkbook(parsed);
    let updatedAt = 0;
    const metaRaw = localStorage.getItem(LEGACY_LOCAL_META_KEY);
    if (metaRaw) {
      const meta = JSON.parse(metaRaw) as { updatedAt?: unknown };
      if (typeof meta?.updatedAt === 'number') updatedAt = meta.updatedAt;
    }
    return { workbook, updatedAt };
  } catch {
    return null;
  }
}

export const MAX_LOCAL_STORAGE_MIRROR_BYTES = 2 * 1024 * 1024;

export function writeLocalStorageMirror(
  workbook: Workbook,
  updatedAt: number
): { ok: boolean; skipped?: boolean; error?: string } {
  try {
    if (typeof localStorage === 'undefined') {
      return { ok: false, error: 'localStorage indisponível.' };
    }
    const serialized = JSON.stringify(workbook);
    if (serialized.length > MAX_LOCAL_STORAGE_MIRROR_BYTES) {
      return { ok: false, skipped: true };
    }
    localStorage.setItem(LEGACY_LOCAL_STORAGE_KEY, serialized);
    localStorage.setItem(LEGACY_LOCAL_META_KEY, JSON.stringify({ updatedAt }));
    return { ok: true };
  } catch (err) {
    const msg =
      err instanceof Error && err.name === 'QuotaExceededError'
        ? 'Cota do navegador (localStorage) excedida.'
        : err instanceof Error
        ? err.message
        : 'Erro ao gravar no armazenamento rápido.';
    return { ok: false, error: msg };
  }
}

export class MemoryStorageAdapter implements StorageBackendAdapter {
  readonly kind: StorageBackendType = 'memory';
  private active: { workbook: Workbook; updatedAt: number } | null = null;
  private versions: WorkbookVersionSnapshot[] = [];

  async getActiveWorkbook() {
    return this.active ? { ...this.active, workbook: structuredClone(this.active.workbook) } : null;
  }

  async saveActiveWorkbook(workbook: Workbook, updatedAt: number) {
    this.active = { workbook: structuredClone(workbook), updatedAt };
  }

  async listVersions() {
    return [...this.versions]
      .sort((a, b) => b.createdAt - a.createdAt)
      .map((v) => structuredClone(v));
  }

  async putVersion(snapshot: WorkbookVersionSnapshot) {
    const idx = this.versions.findIndex((v) => v.id === snapshot.id);
    if (idx >= 0) this.versions[idx] = structuredClone(snapshot);
    else this.versions.push(structuredClone(snapshot));
  }

  async deleteVersion(id: string) {
    this.versions = this.versions.filter((v) => v.id !== id);
  }

  async clearVersions() {
    this.versions = [];
  }
}

class IndexedDbStorageAdapter implements StorageBackendAdapter {
  readonly kind: StorageBackendType = 'indexeddb';

  private openDb(): Promise<IDBDatabase> {
    return new Promise((resolve, reject) => {
      if (typeof indexedDB === 'undefined') {
        reject(new Error('IndexedDB indisponível neste navegador.'));
        return;
      }
      const req = indexedDB.open(INDEXED_DB_NAME, INDEXED_DB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains('workbooks')) {
          db.createObjectStore('workbooks', { keyPath: 'key' });
        }
        if (!db.objectStoreNames.contains('versions')) {
          const vs = db.createObjectStore('versions', { keyPath: 'id' });
          vs.createIndex('by_createdAt', 'createdAt', { unique: false });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error || new Error('Falha ao abrir IndexedDB.'));
    });
  }

  async getActiveWorkbook(): Promise<{ workbook: Workbook; updatedAt: number } | null> {
    const db = await this.openDb();
    try {
      return await new Promise((resolve, reject) => {
        const tx = db.transaction('workbooks', 'readonly');
        const store = tx.objectStore('workbooks');
        const req = store.get('active');
        req.onsuccess = () => {
          const rec = req.result as { workbook?: unknown; updatedAt?: unknown } | undefined;
          if (!rec || !rec.workbook) {
            resolve(null);
            return;
          }
          try {
            const workbook = normalizeAndValidateWorkbook(rec.workbook);
            const updatedAt = typeof rec.updatedAt === 'number' ? rec.updatedAt : 0;
            resolve({ workbook, updatedAt });
          } catch {
            resolve(null);
          }
        };
        req.onerror = () => reject(req.error || new Error('Erro ao ler IndexedDB.'));
      });
    } finally {
      db.close();
    }
  }

  async saveActiveWorkbook(workbook: Workbook, updatedAt: number): Promise<void> {
    const db = await this.openDb();
    try {
      await new Promise<void>((resolve, reject) => {
        const tx = db.transaction('workbooks', 'readwrite');
        tx.objectStore('workbooks').put({ key: 'active', updatedAt, workbook });
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error || new Error('Erro ao gravar no IndexedDB.'));
      });
    } finally {
      db.close();
    }
  }

  async listVersions(): Promise<WorkbookVersionSnapshot[]> {
    const db = await this.openDb();
    try {
      return await new Promise((resolve, reject) => {
        const tx = db.transaction('versions', 'readonly');
        const req = tx.objectStore('versions').getAll();
        req.onsuccess = () => {
          const list = Array.isArray(req.result)
            ? (req.result as WorkbookVersionSnapshot[])
            : [];
          list.sort((a, b) => b.createdAt - a.createdAt);
          resolve(list);
        };
        req.onerror = () => reject(req.error || new Error('Erro ao listar versões no IndexedDB.'));
      });
    } finally {
      db.close();
    }
  }

  async putVersion(snapshot: WorkbookVersionSnapshot): Promise<void> {
    const db = await this.openDb();
    try {
      await new Promise<void>((resolve, reject) => {
        const tx = db.transaction('versions', 'readwrite');
        tx.objectStore('versions').put(snapshot);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error || new Error('Erro ao salvar versão no IndexedDB.'));
      });
    } finally {
      db.close();
    }
  }

  async deleteVersion(id: string): Promise<void> {
    const db = await this.openDb();
    try {
      await new Promise<void>((resolve, reject) => {
        const tx = db.transaction('versions', 'readwrite');
        tx.objectStore('versions').delete(id);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error || new Error('Erro ao remover versão no IndexedDB.'));
      });
    } finally {
      db.close();
    }
  }

  async clearVersions(): Promise<void> {
    const db = await this.openDb();
    try {
      await new Promise<void>((resolve, reject) => {
        const tx = db.transaction('versions', 'readwrite');
        tx.objectStore('versions').clear();
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error || new Error('Erro ao limpar histórico de versões.'));
      });
    } finally {
      db.close();
    }
  }
}

export class WorkbookRepository {
  private primary: StorageBackendAdapter;
  private fallback: MemoryStorageAdapter;

  constructor(adapter?: StorageBackendAdapter) {
    this.fallback = new MemoryStorageAdapter();
    this.primary =
      adapter ??
      (typeof indexedDB !== 'undefined' ? new IndexedDbStorageAdapter() : this.fallback);
  }

  async hydrateStartup(
    localRecord: { workbook: Workbook; updatedAt: number } | null
  ): Promise<{
    workbook: Workbook;
    source: StorageBackendType;
    updatedAt: number;
    migrated: boolean;
  } | null> {
    let idbRecord: { workbook: Workbook; updatedAt: number } | null = null;
    try {
      idbRecord = await this.primary.getActiveWorkbook();
    } catch {
      idbRecord = null;
    }

    if (idbRecord && (!localRecord || idbRecord.updatedAt > localRecord.updatedAt)) {
      return {
        workbook: idbRecord.workbook,
        source: this.primary.kind,
        updatedAt: idbRecord.updatedAt,
        migrated: false,
      };
    }

    if (localRecord && !idbRecord) {
      // Silently migrate existing localStorage data into IndexedDB
      const ts = localRecord.updatedAt || Date.now();
      try {
        await this.primary.saveActiveWorkbook(localRecord.workbook, ts);
      } catch {
        // Non-fatal if IndexedDB fails in private browsing
      }
      return {
        workbook: localRecord.workbook,
        source: 'localstorage',
        updatedAt: ts,
        migrated: true,
      };
    }

    if (localRecord) {
      return {
        workbook: localRecord.workbook,
        source: 'localstorage',
        updatedAt: localRecord.updatedAt,
        migrated: false,
      };
    }

    return null;
  }

  async saveWorkbook(
    workbook: Workbook,
    options?: { mirrorToLocalStorage?: boolean }
  ): Promise<SaveWorkbookResult> {
    const updatedAt = Date.now();
    const savedAtLabel = new Date(updatedAt).toLocaleTimeString('pt-BR');
    const stampedWorkbook: Workbook = { ...workbook, lastSavedAt: savedAtLabel };

    let primarySaved = false;
    let primaryError: string | undefined;

    try {
      await this.primary.saveActiveWorkbook(stampedWorkbook, updatedAt);
      primarySaved = this.primary.kind !== 'memory';
    } catch (err) {
      primaryError = err instanceof Error ? err.message : 'Erro ao gravar no IndexedDB.';
    }

    let localOk = false;
    let localError: string | undefined;
    if (options?.mirrorToLocalStorage !== false && typeof localStorage !== 'undefined') {
      const mirror = writeLocalStorageMirror(stampedWorkbook, updatedAt);
      localOk = mirror.ok;
      localError = mirror.error;
    }

    if (primarySaved) {
      return {
        ok: true,
        backend: this.primary.kind,
        savedAtLabel,
        updatedAt,
        warning:
          localError && options?.mirrorToLocalStorage !== false
            ? `Salvo no IndexedDB (armazenamento rápido limitado: ${localError})`
            : undefined,
      };
    }

    if (localOk) {
      return {
        ok: true,
        backend: 'localstorage',
        savedAtLabel,
        updatedAt,
        warning: primaryError ? `Salvo via localStorage (${primaryError})` : undefined,
      };
    }

    if (this.primary.kind === 'memory' && !primaryError && typeof localStorage === 'undefined') {
      return {
        ok: true,
        backend: 'memory',
        savedAtLabel,
        updatedAt,
      };
    }

    return {
      ok: false,
      backend: this.primary.kind,
      savedAtLabel,
      updatedAt,
      error:
        localError ||
        primaryError ||
        'Não foi possível salvar localmente. Exporte um backup JSON ou .xlsx.',
    };
  }

  async createVersionSnapshot(
    workbook: Workbook,
    reason: string,
    options?: { force?: boolean; minAutoIntervalMs?: number }
  ): Promise<WorkbookVersionSnapshot | null> {
    const minInterval = options?.minAutoIntervalMs ?? 60_000;
    const now = Date.now();

    let existing: WorkbookVersionSnapshot[] = [];
    try {
      existing = await this.primary.listVersions();
    } catch {
      existing = await this.fallback.listVersions();
    }

    if (!options?.force && existing.length > 0) {
      const latest = existing[0];
      if (now - latest.createdAt < minInterval) {
        return null;
      }
      // Skip auto-snapshot if exact same sheet contents
      if (
        latest.title === workbook.title &&
        JSON.stringify(latest.workbook.sheets) === JSON.stringify(workbook.sheets)
      ) {
        return null;
      }
    }

    const snapshot: WorkbookVersionSnapshot = {
      id: `ver-${now}-${Math.random().toString(36).slice(2, 7)}`,
      workbookId: workbook.id,
      title: workbook.title,
      reason,
      createdAt: now,
      createdAtLabel: new Date(now).toLocaleString('pt-BR'),
      sheetCount: workbook.sheets.length,
      filledCellCount: countWorkbookFilledCells(workbook),
      workbook: structuredClone(workbook),
    };

    try {
      await this.primary.putVersion(snapshot);
      const all = await this.primary.listVersions();
      for (const old of all.slice(MAX_VERSION_SNAPSHOTS)) {
        await this.primary.deleteVersion(old.id);
      }
    } catch {
      await this.fallback.putVersion(snapshot);
    }

    return snapshot;
  }

  async listVersions(): Promise<WorkbookVersionSnapshot[]> {
    try {
      const list = await this.primary.listVersions();
      if (list.length > 0 || this.primary.kind === 'memory') return list;
      return await this.fallback.listVersions();
    } catch {
      return await this.fallback.listVersions();
    }
  }

  async restoreVersion(id: string): Promise<Workbook | null> {
    const versions = await this.listVersions();
    const hit = versions.find((v) => v.id === id);
    if (!hit) return null;
    return normalizeAndValidateWorkbook(structuredClone(hit.workbook));
  }

  async deleteVersion(id: string): Promise<void> {
    try {
      await this.primary.deleteVersion(id);
    } catch {
      await this.fallback.deleteVersion(id);
    }
  }
}

export const defaultWorkbookRepository = new WorkbookRepository();

/**
 * Serializes a workbook into a versioned JSON backup envelope.
 */
export function serializeWorkbookBackupJson(workbook: Workbook): string {
  const envelope: WorkbookBackupEnvelope = {
    format: 'ecxell-backup',
    schemaVersion: 1,
    exportedAt: new Date().toISOString(),
    workbook: structuredClone(workbook),
  };
  return JSON.stringify(envelope, null, 2);
}

/**
 * Parses and validates a JSON backup string (either envelope or raw Workbook format).
 */
export function parseAndValidateWorkbookBackupJson(rawText: string): {
  workbook: Workbook;
  exportedAt?: string;
} {
  let parsed: unknown;
  try {
    parsed = JSON.parse(rawText);
  } catch {
    throw new Error('Arquivo JSON inválido ou malformado.');
  }

  if (!parsed || typeof parsed !== 'object') {
    throw new Error('Conteúdo JSON inválido para restauração.');
  }

  const obj = parsed as Record<string, unknown>;
  if ('workbook' in obj && obj.workbook && typeof obj.workbook === 'object') {
    if (obj.format !== undefined && obj.format !== 'ecxell-backup') {
      throw new Error('Formato de backup JSON não reconhecido.');
    }
    const workbook = normalizeAndValidateWorkbook(obj.workbook);
    return {
      workbook,
      exportedAt: typeof obj.exportedAt === 'string' ? obj.exportedAt : undefined,
    };
  }

  // Fallback: direct Workbook JSON export
  const workbook = normalizeAndValidateWorkbook(parsed);
  return { workbook };
}

export function downloadWorkbookBackupJson(workbook: Workbook): void {
  const json = serializeWorkbookBackupJson(workbook);
  const blob = new Blob([json], { type: 'application/json;charset=utf-8' });
  const baseName = (workbook.title || 'ECXELL_Planilha')
    .replace(/\.(xlsx|xls|csv|json)$/i, '')
    .trim();
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${baseName || 'ECXELL_Planilha'}.backup.json`;
  a.click();
  URL.revokeObjectURL(url);
}

export async function importWorkbookBackupFile(file: File): Promise<{
  workbook: Workbook;
  exportedAt?: string;
}> {
  if (file.size > MAX_JSON_BACKUP_BYTES) {
    throw new Error('Arquivo de backup excede o limite de 25 MB.');
  }
  if (!/\.json$/i.test(file.name)) {
    throw new Error('Selecione um arquivo de backup com extensão .json.');
  }
  const text = await file.text();
  return parseAndValidateWorkbookBackupJson(text);
}
