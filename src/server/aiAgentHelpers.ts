export const RATE_LIMIT_WINDOW_MS = 60_000;
export const RATE_LIMIT_MAX_REQUESTS = 20;
export const MAX_AGENT_MESSAGE_CHARS = 8000;
export const MAX_HISTORY_ITEMS = 8;
export const MAX_HISTORY_ITEM_CHARS = 4000;
export const MAX_TABLE_MARKDOWN_CHARS = 60_000;
export const MAX_OTHER_SHEETS_SUMMARY_CHARS = 20_000;
export const MAX_SERVER_SET_CELLS = 2000;
export const MAX_SERVER_ARRAY_ACTIONS = 10;
export const TABLE_TRUNCATION_WARNING =
  '[AVISO: contexto truncado pelo servidor por excesso de tamanho.]';

export interface RateLimitEntry {
  count: number;
  windowStart: number;
}

export interface RateLimitResult {
  allowed: boolean;
  retryAfterSeconds: number;
}

export interface AgentHistoryItem {
  role: 'user' | 'assistant';
  text: string;
}

export interface SheetContextPayload {
  workbookTitle: string;
  activeSheetName: string;
  activeCell: string;
  selection: string;
  tableMarkdown: string;
  otherSheetsSummary: string;
}

export type AgentChartAction = {
  title: string;
  chartType: string;
  labelRange: string;
  dataRange: string;
};

export type AgentConditionalAction = {
  range: string;
  ruleType: string;
  value: string;
  preset: string;
};

export type AgentCellPatchAction = {
  cell: string;
  value: string;
  bold?: boolean;
  numberFormat?: string;
  backgroundColor?: string;
  textColor?: string;
};

export type AgentCreateSheetAction = {
  name: string;
  cells: AgentCellPatchAction[];
  chart?: AgentChartAction;
};

export interface CollectedActions {
  setCells: AgentCellPatchAction[];
  createCharts: AgentChartAction[];
  conditionalRules: AgentConditionalAction[];
  sortColumn?: {
    column: string;
    direction: 'asc' | 'desc';
  };
  createSheets: AgentCreateSheetAction[];
  selectRange?: string;
}

export function parseTrustProxySetting(
  raw: string | undefined
): number | string | undefined {
  if (raw === undefined) return undefined;
  const trimmed = raw.trim();
  if (!trimmed) return undefined;
  if (/^\d+$/.test(trimmed)) {
    return Number(trimmed);
  }
  return trimmed;
}

export function checkAiRateLimit(
  store: Map<string, RateLimitEntry>,
  ip: string,
  now = Date.now()
): RateLimitResult {
  for (const [key, entry] of store.entries()) {
    if (now - entry.windowStart >= RATE_LIMIT_WINDOW_MS) {
      store.delete(key);
    }
  }
  const current = store.get(ip);
  if (!current || now - current.windowStart >= RATE_LIMIT_WINDOW_MS) {
    store.set(ip, { count: 1, windowStart: now });
    return { allowed: true, retryAfterSeconds: 0 };
  }
  if (current.count >= RATE_LIMIT_MAX_REQUESTS) {
    const remainingMs = Math.max(1000, RATE_LIMIT_WINDOW_MS - (now - current.windowStart));
    return {
      allowed: false,
      retryAfterSeconds: Math.ceil(remainingMs / 1000),
    };
  }
  current.count += 1;
  return { allowed: true, retryAfterSeconds: 0 };
}

export function sanitizeAgentRequestBody(body: unknown):
  | {
      ok: true;
      message: string;
      history: AgentHistoryItem[];
      sheetContext: SheetContextPayload;
    }
  | { ok: false; error: string } {
  if (!body || typeof body !== 'object' || Array.isArray(body)) {
    return { ok: false, error: 'Corpo da requisição inválido.' };
  }

  const { message, history = [], sheetContext } = body as {
    message?: unknown;
    history?: unknown;
    sheetContext?: unknown;
  };

  if (typeof message !== 'string' || message.trim().length === 0) {
    return { ok: false, error: 'Mensagem inválida.' };
  }
  if (message.length > MAX_AGENT_MESSAGE_CHARS) {
    return { ok: false, error: 'Mensagem excede o tamanho máximo permitido.' };
  }

  if (!sheetContext || typeof sheetContext !== 'object' || Array.isArray(sheetContext)) {
    return { ok: false, error: 'Contexto da planilha inválido.' };
  }

  if (history !== undefined && !Array.isArray(history)) {
    return { ok: false, error: 'Histórico inválido.' };
  }

  const rawContext = sheetContext as Partial<SheetContextPayload>;
  const rawTable = String(rawContext.tableMarkdown ?? '');
  const tableTruncated = rawTable.length > MAX_TABLE_MARKDOWN_CHARS;
  const tableMarkdown = tableTruncated
    ? `${rawTable.slice(0, MAX_TABLE_MARKDOWN_CHARS)}\n${TABLE_TRUNCATION_WARNING}`
    : rawTable;

  const otherSheetsSummary = String(rawContext.otherSheetsSummary ?? '').slice(
    0,
    MAX_OTHER_SHEETS_SUMMARY_CHARS
  );

  const safeContext: SheetContextPayload = {
    workbookTitle: String(rawContext.workbookTitle ?? 'Planilha.xlsx').slice(0, 200),
    activeSheetName: String(rawContext.activeSheetName ?? 'Plan1').slice(0, 100),
    activeCell: String(rawContext.activeCell ?? 'A1').slice(0, 32),
    selection: String(rawContext.selection ?? 'A1').slice(0, 64),
    tableMarkdown,
    otherSheetsSummary,
  };

  const safeHistory: AgentHistoryItem[] = Array.isArray(history)
    ? history
        .filter(
          (item): item is AgentHistoryItem =>
            Boolean(item) &&
            typeof item === 'object' &&
            typeof (item as AgentHistoryItem).text === 'string' &&
            ((item as AgentHistoryItem).role === 'user' ||
              (item as AgentHistoryItem).role === 'assistant')
        )
        .slice(-MAX_HISTORY_ITEMS)
        .map((item) => ({
          role: item.role,
          text: item.text.slice(0, MAX_HISTORY_ITEM_CHARS),
        }))
    : [];

  return {
    ok: true,
    message,
    history: safeHistory,
    sheetContext: safeContext,
  };
}

export function capCollectedActions(collected: CollectedActions): CollectedActions {
  return {
    setCells: collected.setCells.slice(0, MAX_SERVER_SET_CELLS),
    createCharts: collected.createCharts.slice(0, MAX_SERVER_ARRAY_ACTIONS),
    conditionalRules: collected.conditionalRules.slice(0, MAX_SERVER_ARRAY_ACTIONS),
    sortColumn: collected.sortColumn,
    createSheets: collected.createSheets.slice(0, MAX_SERVER_ARRAY_ACTIONS),
    selectRange: collected.selectRange,
  };
}
