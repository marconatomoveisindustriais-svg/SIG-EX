import { EvaluatedCell, SelectionRange, Sheet, Workbook } from '../types/spreadsheet';
import { cellKey, colIndexToLetter, coordsToAddress, parseCellKey, rangeToA1 } from './cellCoords';

export interface SheetContextPayload {
  workbookTitle: string;
  activeSheetName: string;
  activeCell: string;
  selection: string;
  tableMarkdown: string;
  otherSheetsSummary: string;
  truncated?: boolean;
}

export interface BuildSheetContextParams {
  workbook: Workbook;
  activeSheet: Sheet;
  evaluatedMap: Record<string, EvaluatedCell>;
  activeCell: { row: number; col: number };
  selection: SelectionRange;
}

const MAX_CONTEXT_ROWS = 60;
const MAX_CONTEXT_COLS = 20;

export function buildSheetContext({
  workbook,
  activeSheet,
  evaluatedMap,
  activeCell,
  selection,
}: BuildSheetContextParams): SheetContextPayload {
  let actualMaxR = 0;
  let actualMaxC = 0;
  let hasAnyCell = false;

  for (const k of Object.keys(activeSheet.cells)) {
    if (!activeSheet.cells[k]?.raw) continue;
    hasAnyCell = true;
    const { row, col } = parseCellKey(k);
    if (row > actualMaxR) actualMaxR = row;
    if (col > actualMaxC) actualMaxC = col;
  }

  const totalRows = hasAnyCell ? actualMaxR + 1 : 0;
  const totalCols = hasAnyCell ? actualMaxC + 1 : 0;
  const truncated =
    hasAnyCell && (totalRows > MAX_CONTEXT_ROWS || totalCols > MAX_CONTEXT_COLS);

  const maxR = hasAnyCell ? Math.min(actualMaxR, MAX_CONTEXT_ROWS - 1) : 0;
  const maxC = hasAnyCell ? Math.min(actualMaxC, MAX_CONTEXT_COLS - 1) : 0;

  const rowsText: string[] = [];
  const colLetters = Array.from({ length: maxC + 1 }, (_, c) => colIndexToLetter(c));
  rowsText.push(`Linha | ${colLetters.join(' | ')}`);

  for (let r = 0; r <= maxR; r++) {
    const rowCells: string[] = [];
    let hasAny = false;
    for (let c = 0; c <= maxC; c++) {
      const k = cellKey(r, c);
      const raw = activeSheet.cells[k]?.raw || '';
      const fmt = evaluatedMap[k]?.formatted || '';
      if (raw) hasAny = true;
      if (raw.startsWith('=')) {
        rowCells.push(`${fmt} [fórmula: ${raw}]`);
      } else {
        rowCells.push(fmt || raw);
      }
    }
    if (hasAny) {
      rowsText.push(`${r + 1} | ${rowCells.join(' | ')}`);
    }
  }

  if (truncated) {
    rowsText.push(
      `[AVISO: tabela truncada. A planilha tem ${totalRows} linhas e ${totalCols} colunas com dados; apenas as primeiras ${MAX_CONTEXT_ROWS} linhas e ${MAX_CONTEXT_COLS} colunas foram enviadas. Não afirme totais de dados que você não viu.]`
    );
  }

  const otherSheetsSummary = workbook.sheets
    .filter((s) => s.id !== activeSheet.id)
    .map((s) => {
      const headers: string[] = [];
      for (let c = 0; c < s.colCount; c++) {
        const h = s.cells[cellKey(0, c)]?.raw;
        if (h) headers.push(`${colIndexToLetter(c)}1:${h}`);
      }
      return `- "${s.name}": cabeçalhos [${headers.join(', ')}]`;
    })
    .join('\n');

  return {
    workbookTitle: workbook.title,
    activeSheetName: activeSheet.name,
    activeCell: coordsToAddress(activeCell.row, activeCell.col),
    selection: rangeToA1(selection),
    tableMarkdown: rowsText.join('\n'),
    otherSheetsSummary,
    truncated,
  };
}
