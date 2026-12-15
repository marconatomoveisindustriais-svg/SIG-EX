import { evaluateWorkbook } from '../engine/formulaEngine';
import {
  CellMap,
  CellStyle,
  ChartConfig,
  ChartType,
  ConditionalRule,
  NumberFormatType,
  SelectionRange,
  Sheet,
  Workbook,
} from '../types/spreadsheet';
import {
  addressToCoords,
  cellKey,
  letterToColIndex,
  parseA1Range,
} from './cellCoords';
import { makeUniqueSheetName, sortSheetColumn } from './sheetOperations';
import { sanitizeSheetNameBase } from './sheetNames';

export interface AICellPatch {
  cell: string;
  value: string | number | boolean;
  bold?: boolean;
  numberFormat?: NumberFormatType | string;
  backgroundColor?: string;
  textColor?: string;
}

export interface AIChartSpec {
  title: string;
  chartType: ChartType | string;
  labelRange: string;
  dataRange: string;
}

export interface AIConditionalSpec {
  range: string;
  ruleType: 'greaterThan' | 'lessThan' | 'equal' | 'contains' | 'duplicate' | string;
  value: string;
  preset: 'sky' | 'mint' | 'amber' | 'rose' | string;
}

export interface AICreateSheetSpec {
  name: string;
  cells: AICellPatch[];
  chart?: AIChartSpec;
}

export interface AIAgentResponse {
  reply: string;
  setCells?: AICellPatch[];
  createChart?: AIChartSpec;
  createCharts?: AIChartSpec[];
  addConditionalRule?: AIConditionalSpec;
  conditionalRules?: AIConditionalSpec[];
  sortColumn?: { column: string; direction: 'asc' | 'desc' | string };
  createSheet?: AICreateSheetSpec;
  createSheets?: AICreateSheetSpec[];
  selectRange?: string;
}

export interface ApplyAgentActionsResult {
  workbook: Workbook;
  summary: string[];
  selectRange?: SelectionRange;
  newChartId?: string;
  skippedReason?: string;
}

export const MAX_AGENT_CELLS = 2000;
export const MAX_AGENT_ROW = 5000;
export const MAX_AGENT_COL = 100;

const VALID_NUMBER_FORMATS = new Set<NumberFormatType>([
  'general',
  'number',
  'currency',
  'accounting',
  'percent',
  'date',
  'text',
]);

const VALID_CHART_TYPES = new Set<ChartType>([
  'column',
  'bar',
  'line',
  'area',
  'pie',
  'doughnut',
]);

const VALID_RULE_TYPES = new Set<ConditionalRule['type']>([
  'greaterThan',
  'lessThan',
  'equal',
  'contains',
  'duplicate',
]);

const HEX_COLOR_RE = /^#[0-9a-fA-F]{6}$/;

const PRESET_COLORS: Record<string, { bg: string; fg: string }> = {
  sky: { bg: '#E0F2FE', fg: '#0369A1' },
  mint: { bg: '#DCFCE7', fg: '#15803D' },
  amber: { bg: '#FEF3C7', fg: '#B45309' },
  rose: { bg: '#FEE2E2', fg: '#B91C1C' },
};

function sanitizeChartType(raw: unknown): ChartType {
  if (typeof raw === 'string' && VALID_CHART_TYPES.has(raw as ChartType)) {
    return raw as ChartType;
  }
  return 'column';
}

function sanitizeNumberFormat(raw: unknown): NumberFormatType | undefined {
  if (typeof raw === 'string' && VALID_NUMBER_FORMATS.has(raw as NumberFormatType)) {
    return raw as NumberFormatType;
  }
  return undefined;
}

function sanitizeHexColor(raw: unknown): string | undefined {
  if (typeof raw === 'string' && HEX_COLOR_RE.test(raw.trim())) {
    return raw.trim();
  }
  return undefined;
}

function isValidAgentCoords(cellAddr: unknown): { row: number; col: number } | null {
  if (typeof cellAddr !== 'string' || !cellAddr.trim()) return null;
  const coords = addressToCoords(cellAddr.trim());
  if (!coords) return null;
  if (coords.row < 0 || coords.row >= MAX_AGENT_ROW) return null;
  if (coords.col < 0 || coords.col >= MAX_AGENT_COL) return null;
  return coords;
}

export function applyAgentActions(
  workbook: Workbook,
  resp: AIAgentResponse
): ApplyAgentActionsResult {
  const summary: string[] = [];
  let nextWorkbook = workbook;
  let newChartId: string | undefined;
  let selectRange: SelectionRange | undefined;
  let skippedReason: string | undefined;
  let uidCounter = 0;
  const nextUid = (prefix: string) => `${prefix}-${Date.now()}-${++uidCounter}`;

  const activeSheet =
    nextWorkbook.sheets.find((s) => s.id === nextWorkbook.activeSheetId) ||
    nextWorkbook.sheets[0];

  const chartSpecs: AIChartSpec[] = [
    ...(Array.isArray(resp.createCharts) ? resp.createCharts : []),
    ...(resp.createChart ? [resp.createChart] : []),
  ];

  const ruleSpecs: AIConditionalSpec[] = [
    ...(Array.isArray(resp.conditionalRules) ? resp.conditionalRules : []),
    ...(resp.addConditionalRule ? [resp.addConditionalRule] : []),
  ];

  const sheetSpecs: AICreateSheetSpec[] = [
    ...(Array.isArray(resp.createSheets) ? resp.createSheets : []),
    ...(resp.createSheet ? [resp.createSheet] : []),
  ];

  const hasSetCells = Array.isArray(resp.setCells) && resp.setCells.length > 0;
  const hasActiveMutations =
    hasSetCells ||
    chartSpecs.length > 0 ||
    ruleSpecs.length > 0 ||
    Boolean(resp.sortColumn);

  if (activeSheet && activeSheet.protected && hasActiveMutations) {
    skippedReason = 'A aba está protegida: nenhuma alteração foi aplicada.';
    summary.push(skippedReason);
  } else if (activeSheet) {
    let updatedSheet = activeSheet;
    let activeSheetModified = false;

    // 1. setCells
    if (hasSetCells && resp.setCells) {
      const nextCells = { ...updatedSheet.cells };
      const nextColWidths = { ...updatedSheet.colWidths };
      let maxRowSeen = updatedSheet.rowCount;
      let maxColSeen = updatedSheet.colCount;

      const totalRequested = resp.setCells.length;
      const toProcess =
        totalRequested > MAX_AGENT_CELLS
          ? resp.setCells.slice(0, MAX_AGENT_CELLS)
          : resp.setCells;
      const ignoredByLimit = totalRequested - toProcess.length;

      let appliedCount = 0;
      for (const patch of toProcess) {
        if (!patch || typeof patch !== 'object') continue;
        const coords = isValidAgentCoords(patch.cell);
        if (!coords) continue;

        if (coords.row >= maxRowSeen) maxRowSeen = coords.row + 10;
        if (coords.col >= maxColSeen) maxColSeen = coords.col + 5;

        const k = cellKey(coords.row, coords.col);
        const prev = nextCells[k] || { raw: '' };
        const nextStyle: CellStyle = { ...(prev.style || {}) };

        if (typeof patch.bold === 'boolean') {
          nextStyle.bold = patch.bold;
        }
        const nf = sanitizeNumberFormat(patch.numberFormat);
        if (nf) {
          nextStyle.numberFormat = nf;
        }
        const bg = sanitizeHexColor(patch.backgroundColor);
        if (bg) {
          nextStyle.backgroundColor = bg;
        }
        const fg = sanitizeHexColor(patch.textColor);
        if (fg) {
          nextStyle.color = fg;
        }

        const rawValue = patch.value === undefined || patch.value === null ? '' : String(patch.value);

        nextCells[k] = {
          ...prev,
          raw: rawValue,
          ...(Object.keys(nextStyle).length > 0 ? { style: nextStyle } : {}),
        };

        if (!nextColWidths[coords.col]) {
          nextColWidths[coords.col] = 140;
        }
        appliedCount++;
      }

      if (appliedCount > 0) {
        updatedSheet = {
          ...updatedSheet,
          rowCount: maxRowSeen,
          colCount: maxColSeen,
          cells: nextCells,
          colWidths: nextColWidths,
        };
        activeSheetModified = true;
        summary.push(`${appliedCount} célula(s) atualizada(s)`);
      }

      if (ignoredByLimit > 0) {
        summary.push(`${ignoredByLimit} células ignoradas (limite de ${MAX_AGENT_CELLS})`);
      }
    }

    // 2. createCharts / createChart
    if (chartSpecs.length > 0) {
      const nextCharts = [...updatedSheet.charts];
      for (const spec of chartSpecs) {
        if (!spec || typeof spec !== 'object') continue;
        const newChart: ChartConfig = {
          id: nextUid('chart-ai'),
          title: String(spec.title || 'Gráfico Gemini'),
          type: sanitizeChartType(spec.chartType),
          labelRange: String(spec.labelRange || ''),
          dataRange: String(spec.dataRange || ''),
          x: 100 + (nextCharts.length % 3) * 30,
          y: 120 + (nextCharts.length % 3) * 30,
          width: 490,
          height: 290,
        };
        nextCharts.push(newChart);
        newChartId = newChart.id;
        summary.push(`Gráfico "${newChart.title}" criado`);
      }
      if (nextCharts.length !== updatedSheet.charts.length) {
        updatedSheet = { ...updatedSheet, charts: nextCharts };
        activeSheetModified = true;
      }
    }

    // 3. conditionalRules / addConditionalRule
    if (ruleSpecs.length > 0) {
      const nextRules = [...updatedSheet.conditionalRules];
      for (const spec of ruleSpecs) {
        if (!spec || typeof spec !== 'object') continue;
        if (typeof spec.ruleType !== 'string' || !VALID_RULE_TYPES.has(spec.ruleType as ConditionalRule['type'])) {
          continue;
        }
        const parsedRng = typeof spec.range === 'string' ? parseA1Range(spec.range) : null;
        if (!parsedRng) continue;

        const presetKey = typeof spec.preset === 'string' ? spec.preset : 'sky';
        const presetColors = PRESET_COLORS[presetKey] || PRESET_COLORS.sky;

        nextRules.push({
          id: nextUid('cr-ai'),
          range: parsedRng,
          type: spec.ruleType as ConditionalRule['type'],
          value: spec.value === undefined || spec.value === null ? '' : String(spec.value),
          backgroundColor: presetColors.bg,
          textColor: presetColors.fg,
          bold: true,
        });
        summary.push(`Formatação condicional em ${spec.range}`);
      }
      if (nextRules.length !== updatedSheet.conditionalRules.length) {
        updatedSheet = { ...updatedSheet, conditionalRules: nextRules };
        activeSheetModified = true;
      }
    }

    if (activeSheetModified) {
      nextWorkbook = {
        ...nextWorkbook,
        sheets: nextWorkbook.sheets.map((s) => (s.id === activeSheet.id ? updatedSheet : s)),
      };
    }

    // 4. sortColumn (evaluate latest state so any newly added cells/formulas are sorted accurately)
    if (resp.sortColumn && typeof resp.sortColumn.column === 'string') {
      const colIdx = letterToColIndex(resp.sortColumn.column.trim());
      if (colIdx >= 0 && colIdx < MAX_AGENT_COL) {
        const dir: 'asc' | 'desc' = resp.sortColumn.direction === 'desc' ? 'desc' : 'asc';
        const evalMap = evaluateWorkbook(nextWorkbook)[activeSheet.id] || {};
        const sortedSheet = sortSheetColumn(updatedSheet, evalMap, colIdx, dir);
        if (sortedSheet !== updatedSheet) {
          updatedSheet = sortedSheet;
          nextWorkbook = {
            ...nextWorkbook,
            sheets: nextWorkbook.sheets.map((s) => (s.id === activeSheet.id ? updatedSheet : s)),
          };
          summary.push(
            `Coluna ${resp.sortColumn.column} classificada (${dir === 'asc' ? 'A-Z' : 'Z-A'})`
          );
        } else {
          summary.push(
            `Coluna ${resp.sortColumn.column}: nada para ordenar (menos de 2 linhas de dados ou já ordenada).`
          );
        }
      }
    }

    // 5. selectRange on active sheet
    if (resp.selectRange && typeof resp.selectRange === 'string') {
      const rng = parseA1Range(resp.selectRange);
      if (rng) {
        selectRange = rng;
      }
    }
  }

  // 6. createSheets / createSheet (allowed even if active sheet is protected)
  if (sheetSpecs.length > 0) {
    let workingSheets = [...nextWorkbook.sheets];
    let lastCreatedSheetId: string | undefined;

    for (const spec of sheetSpecs) {
      if (!spec || typeof spec !== 'object') continue;
      const cellsMap: CellMap = {};
      const colWidths: Record<number, number> = {};
      let maxRow = 60;
      let maxCol = 16;

      const rawCells = Array.isArray(spec.cells) ? spec.cells : [];
      const toProcess =
        rawCells.length > MAX_AGENT_CELLS ? rawCells.slice(0, MAX_AGENT_CELLS) : rawCells;
      const ignoredByLimit = rawCells.length - toProcess.length;

      for (const patch of toProcess) {
        if (!patch || typeof patch !== 'object') continue;
        const coords = isValidAgentCoords(patch.cell);
        if (!coords) continue;

        if (coords.row >= maxRow) maxRow = coords.row + 15;
        if (coords.col >= maxCol) maxCol = coords.col + 5;

        const nf = sanitizeNumberFormat(patch.numberFormat);
        const bg = sanitizeHexColor(patch.backgroundColor);
        const fg = sanitizeHexColor(patch.textColor);
        const style: CellStyle = {};
        if (typeof patch.bold === 'boolean') style.bold = patch.bold;
        if (nf) style.numberFormat = nf;
        if (bg) style.backgroundColor = bg;
        if (fg) style.color = fg;

        cellsMap[cellKey(coords.row, coords.col)] = {
          raw: patch.value === undefined || patch.value === null ? '' : String(patch.value),
          ...(Object.keys(style).length > 0 ? { style } : {}),
        };
        if (!colWidths[coords.col]) colWidths[coords.col] = 150;
      }

      const charts: ChartConfig[] = spec.chart
        ? [
            {
              id: nextUid('chart-sheet'),
              title: String(spec.chart.title || 'Gráfico'),
              type: sanitizeChartType(spec.chart.chartType),
              labelRange: String(spec.chart.labelRange || ''),
              dataRange: String(spec.chart.dataRange || ''),
              x: 40,
              y: 280,
              width: 490,
              height: 290,
            },
          ]
        : [];

      const requestedName =
        typeof spec.name === 'string' && spec.name.trim()
          ? spec.name
          : `Análise ${workingSheets.length + 1}`;
      const sanitizedBase = sanitizeSheetNameBase(requestedName);
      const uniqueName = makeUniqueSheetName(sanitizedBase, workingSheets);

      const newSheet: Sheet = {
        id: nextUid('sheet-ai'),
        name: uniqueName,
        tabColor: '#0284C7',
        rowCount: maxRow,
        colCount: maxCol,
        cells: cellsMap,
        colWidths,
        rowHeights: { 0: 32 },
        hiddenRows: [],
        hiddenCols: [],
        merges: [],
        conditionalRules: [],
        charts,
        freezePane: { rows: 1, cols: 0 },
        showGridlines: true,
        showHeaders: true,
        protected: false,
      };

      workingSheets = [...workingSheets, newSheet];
      lastCreatedSheetId = newSheet.id;
      if (charts[0]) {
        newChartId = charts[0].id;
      }
      summary.push(`Nova aba "${newSheet.name}" criada`);
      if (ignoredByLimit > 0) {
        summary.push(`${ignoredByLimit} células ignoradas (limite de ${MAX_AGENT_CELLS})`);
      }
    }

    if (lastCreatedSheetId) {
      nextWorkbook = {
        ...nextWorkbook,
        activeSheetId: lastCreatedSheetId,
        sheets: workingSheets,
      };
      selectRange = undefined;
    }
  }

  return {
    workbook: nextWorkbook,
    summary,
    selectRange,
    newChartId,
    skippedReason,
  };
}
