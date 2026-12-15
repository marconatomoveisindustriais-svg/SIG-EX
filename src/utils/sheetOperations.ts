import {
  AdvancedColumnFilter,
  CellData,
  CellMap,
  ChartConfig,
  ConditionalRule,
  EvaluatedCell,
  MergedRange,
  PivotAggregation,
  SelectionRange,
  Sheet,
  Workbook,
} from '../types/spreadsheet';
import {
  adjustFormulaReferences,
  cellKey,
  colIndexToLetter,
  coordsToAddress,
  letterToColIndex,
  normalizeRange,
  parseCellKey,
} from './cellCoords';

export interface ClipboardData {
  rows: number;
  cols: number;
  cells: Array<Array<CellData | null>>;
  formattedValues?: Array<Array<string>>;
  isCut?: boolean;
  sourceRange: SelectionRange;
}

function formatSheetPrefix(sheetName: string): string {
  const needsQuotes = /[^A-Za-z0-9_À-ÿ]/.test(sheetName) || /^\d/.test(sheetName);
  if (needsQuotes) {
    return `'${sheetName.replace(/'/g, "''")}'!`;
  }
  return `${sheetName}!`;
}

function normalizeSheetNameCompare(name: string): string {
  return name.trim().toLowerCase();
}

function shiftCoordForEdit(
  coord: number,
  index: number,
  delta: 1 | -1
): { coord: number; deleted: boolean } {
  if (delta === 1) {
    return { coord: coord >= index ? coord + 1 : coord, deleted: false };
  }
  if (coord === index) {
    return { coord, deleted: true };
  }
  return { coord: coord > index ? coord - 1 : coord, deleted: false };
}

/**
 * Adjusts cell & range references in a formula when a row or column is inserted (+1) or deleted (-1)
 * on `editSheetName`. Handles local references (when activeSheetName === editSheetName) AND
 * cross-sheet references ('Edit Sheet'!A1:B5 or EditSheet!A1).
 */
export function adjustFormulaOnStructuralEdit(
  formula: string,
  activeSheetName: string,
  editSheetName: string,
  kind: 'row' | 'col',
  index: number,
  delta: 1 | -1
): string {
  if (!formula.startsWith('=')) return formula;

  const isSameSheet =
    normalizeSheetNameCompare(activeSheetName) === normalizeSheetNameCompare(editSheetName);
  let out = '';
  let i = 0;

  while (i < formula.length) {
    const ch = formula[i];

    // Preserve string literals
    if (ch === '"') {
      const start = i++;
      while (i < formula.length) {
        if (formula[i] === '"' && formula[i + 1] === '"') i += 2;
        else if (formula[i] === '"') {
          i++;
          break;
        } else i++;
      }
      out += formula.slice(start, i);
      continue;
    }

    // Check quoted sheet prefix: 'Sheet Name'!
    let prefixStr = '';
    let targetSheet: string | null = null;
    let afterPrefixIdx = i;

    if (ch === "'") {
      let j = i + 1;
      let parsedName = '';
      while (j < formula.length) {
        if (formula[j] === "'" && formula[j + 1] === "'") {
          parsedName += "'";
          j += 2;
        } else if (formula[j] === "'") {
          j++;
          break;
        } else {
          parsedName += formula[j++];
        }
      }
      if (formula[j] === '!') {
        j++;
        prefixStr = formula.slice(i, j);
        targetSheet = parsedName;
        afterPrefixIdx = j;
      } else {
        out += formula.slice(i, j);
        i = j;
        continue;
      }
    } else if (/[A-Za-zÀ-ÿ_]/.test(ch)) {
      const prevChar = i > 0 ? formula[i - 1] : '';
      if (!/[A-Za-z0-9_.$À-ÿ]/.test(prevChar)) {
        const unquotedMatch = formula
          .slice(i)
          .match(/^([A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9_.]*)!/);
        if (unquotedMatch) {
          prefixStr = unquotedMatch[0];
          targetSheet = unquotedMatch[1];
          afterPrefixIdx = i + unquotedMatch[0].length;
        }
      }
    }

    // Match range or single cell ref starting at afterPrefixIdx
    const slice = formula.slice(afterPrefixIdx);
    const rangeOrCellMatch = slice.match(
      /^(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)(?::(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*))?\b/
    );

    const prevBeforeStart = afterPrefixIdx > 0 ? formula[afterPrefixIdx - 1] : '';
    const validStart =
      prefixStr !== '' || !/[A-Za-z0-9_.$À-ÿ]/.test(prevBeforeStart);

    if (rangeOrCellMatch && validStart) {
      const nextAfterMatch = formula[afterPrefixIdx + rangeOrCellMatch[0].length] || '';
      if (nextAfterMatch !== '(') {
        const appliesToEditSheet = targetSheet
          ? normalizeSheetNameCompare(targetSheet) === normalizeSheetNameCompare(editSheetName)
          : isSameSheet;

        if (!appliesToEditSheet) {
          out += prefixStr + rangeOrCellMatch[0];
          i = afterPrefixIdx + rangeOrCellMatch[0].length;
          continue;
        }

        const absCol1 = rangeOrCellMatch[1] === '$';
        const col1 = letterToColIndex(rangeOrCellMatch[2]);
        const absRow1 = rangeOrCellMatch[3] === '$';
        const row1 = parseInt(rangeOrCellMatch[4], 10) - 1;

        const hasSecond = Boolean(rangeOrCellMatch[6]);
        if (!hasSecond) {
          const res =
            kind === 'row'
              ? shiftCoordForEdit(row1, index, delta)
              : shiftCoordForEdit(col1, index, delta);
          if (res.deleted) {
            out += '#REF!';
          } else {
            const nr = kind === 'row' ? res.coord : row1;
            const nc = kind === 'col' ? res.coord : col1;
            out += prefixStr + coordsToAddress(nr, nc, absRow1, absCol1);
          }
        } else {
          const absCol2 = rangeOrCellMatch[5] === '$';
          const col2 = letterToColIndex(rangeOrCellMatch[6]);
          const absRow2 = rangeOrCellMatch[7] === '$';
          const row2 = parseInt(rangeOrCellMatch[8], 10) - 1;

          const startVal = kind === 'row' ? Math.min(row1, row2) : Math.min(col1, col2);
          const endVal = kind === 'row' ? Math.max(row1, row2) : Math.max(col1, col2);

          if (delta === -1 && startVal === index && endVal === index) {
            out += '#REF!';
          } else {
            let new1 = kind === 'row' ? row1 : col1;
            let new2 = kind === 'row' ? row2 : col2;

            if (delta === 1) {
              if (new1 >= index) new1++;
              if (new2 >= index) new2++;
            } else {
              // Shrink or shift range cleanly when deleting a row/col
              if (new1 === index && new2 > index) {
                new2--;
              } else if (new2 === index && new1 < index) {
                new2 = index - 1;
              } else if (new1 === index && new2 < index) {
                new1 = index - 1;
              } else if (new2 === index && new1 > index) {
                new1--;
              } else {
                if (new1 > index) new1--;
                if (new2 > index) new2--;
              }
            }

            const addr1 = coordsToAddress(
              kind === 'row' ? new1 : row1,
              kind === 'col' ? new1 : col1,
              absRow1,
              absCol1
            );
            const addr2 = coordsToAddress(
              kind === 'row' ? new2 : row2,
              kind === 'col' ? new2 : col2,
              absRow2,
              absCol2
            );
            out += `${prefixStr}${addr1}:${addr2}`;
          }
        }

        i = afterPrefixIdx + rangeOrCellMatch[0].length;
        continue;
      }
    }

    if (prefixStr) {
      out += prefixStr;
      i = afterPrefixIdx;
      continue;
    }

    out += ch;
    i++;
  }

  return out;
}

/**
 * Rewrites cross-sheet references inside a formula when a sheet is renamed.
 */
export function rewriteFormulaOnSheetRename(
  formula: string,
  oldName: string,
  newName: string
): string {
  if (!formula.startsWith('=')) return formula;
  const oldNorm = normalizeSheetNameCompare(oldName);
  const newPrefix = formatSheetPrefix(newName);
  let out = '';
  let i = 0;

  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      const start = i++;
      while (i < formula.length) {
        if (formula[i] === '"' && formula[i + 1] === '"') i += 2;
        else if (formula[i] === '"') {
          i++;
          break;
        } else i++;
      }
      out += formula.slice(start, i);
      continue;
    }

    if (ch === "'") {
      let j = i + 1;
      let parsedName = '';
      while (j < formula.length) {
        if (formula[j] === "'" && formula[j + 1] === "'") {
          parsedName += "'";
          j += 2;
        } else if (formula[j] === "'") {
          j++;
          break;
        } else {
          parsedName += formula[j++];
        }
      }
      if (formula[j] === '!') {
        j++;
        if (normalizeSheetNameCompare(parsedName) === oldNorm) {
          out += newPrefix;
        } else {
          out += formula.slice(i, j);
        }
        i = j;
        continue;
      }
      out += formula.slice(i, j);
      i = j;
      continue;
    }

    if (/[A-Za-zÀ-ÿ_]/.test(ch)) {
      const prevChar = i > 0 ? formula[i - 1] : '';
      if (!/[A-Za-z0-9_.$À-ÿ]/.test(prevChar)) {
        const unquotedMatch = formula
          .slice(i)
          .match(/^([A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9_.]*)!/);
        if (unquotedMatch) {
          if (normalizeSheetNameCompare(unquotedMatch[1]) === oldNorm) {
            out += newPrefix;
          } else {
            out += unquotedMatch[0];
          }
          i += unquotedMatch[0].length;
          continue;
        }
      }
    }

    out += ch;
    i++;
  }

  return out;
}

function shiftRangeForEdit(
  rng: SelectionRange,
  kind: 'row' | 'col',
  index: number,
  delta: 1 | -1
): SelectionRange | null {
  const norm = normalizeRange(rng);
  if (kind === 'row') {
    if (delta === 1) {
      return {
        ...norm,
        startRow: norm.startRow >= index ? norm.startRow + 1 : norm.startRow,
        endRow: norm.endRow >= index ? norm.endRow + 1 : norm.endRow,
      };
    }
    if (norm.startRow === index && norm.endRow === index) return null;
    const startRow = norm.startRow > index ? norm.startRow - 1 : norm.startRow;
    const endRow = norm.endRow >= index ? norm.endRow - 1 : norm.endRow;
    if (endRow < startRow) return null;
    return { ...norm, startRow, endRow };
  }

  if (delta === 1) {
    return {
      ...norm,
      startCol: norm.startCol >= index ? norm.startCol + 1 : norm.startCol,
      endCol: norm.endCol >= index ? norm.endCol + 1 : norm.endCol,
    };
  }
  if (norm.startCol === index && norm.endCol === index) return null;
  const startCol = norm.startCol > index ? norm.startCol - 1 : norm.startCol;
  const endCol = norm.endCol >= index ? norm.endCol - 1 : norm.endCol;
  if (endCol < startCol) return null;
  return { ...norm, startCol, endCol };
}

function shiftIndexMap<T>(
  map: Record<number, T>,
  index: number,
  delta: 1 | -1
): Record<number, T> {
  const next: Record<number, T> = {};
  for (const [kStr, val] of Object.entries(map)) {
    const k = Number(kStr);
    if (delta === 1) {
      next[k >= index ? k + 1 : k] = val;
    } else {
      if (k === index) continue;
      next[k > index ? k - 1 : k] = val;
    }
  }
  return next;
}

function shiftIndexArray(arr: number[], index: number, delta: 1 | -1): number[] {
  const next: number[] = [];
  for (const v of arr) {
    if (delta === 1) {
      next.push(v >= index ? v + 1 : v);
    } else if (v !== index) {
      next.push(v > index ? v - 1 : v);
    }
  }
  return next;
}

export function applyStructuralEditToWorkbook(
  workbook: Workbook,
  sheetId: string,
  kind: 'row' | 'col',
  index: number,
  delta: 1 | -1
): Workbook {
  const targetSheet = workbook.sheets.find((s) => s.id === sheetId);
  if (!targetSheet) return workbook;

  return {
    ...workbook,
    sheets: workbook.sheets.map((s) => {
      if (s.id !== sheetId) {
        // Only rewrite formulas referencing targetSheet
        let changed = false;
        const nextCells: CellMap = {};
        for (const [k, cell] of Object.entries(s.cells)) {
          if (cell && cell.raw.startsWith('=')) {
            const updatedRaw = adjustFormulaOnStructuralEdit(
              cell.raw,
              s.name,
              targetSheet.name,
              kind,
              index,
              delta
            );
            if (updatedRaw !== cell.raw) {
              changed = true;
              nextCells[k] = { ...cell, raw: updatedRaw };
              continue;
            }
          }
          nextCells[k] = cell;
        }
        return changed ? { ...s, cells: nextCells } : s;
      }

      // Target sheet: shift cells, rewrite formulas, shift metadata
      const nextCells: CellMap = {};
      for (const [k, cell] of Object.entries(s.cells)) {
        if (!cell) continue;
        const { row, col } = parseCellKey(k);
        let nextRow = row;
        let nextCol = col;
        if (kind === 'row') {
          if (delta === 1) {
            if (row >= index) nextRow = row + 1;
          } else {
            if (row === index) continue;
            if (row > index) nextRow = row - 1;
          }
        } else {
          if (delta === 1) {
            if (col >= index) nextCol = col + 1;
          } else {
            if (col === index) continue;
            if (col > index) nextCol = col - 1;
          }
        }
        const adjustedRaw = cell.raw.startsWith('=')
          ? adjustFormulaOnStructuralEdit(cell.raw, s.name, targetSheet.name, kind, index, delta)
          : cell.raw;
        nextCells[cellKey(nextRow, nextCol)] =
          adjustedRaw === cell.raw ? cell : { ...cell, raw: adjustedRaw };
      }

      const nextMerges: MergedRange[] = s.merges
        .map((m) => shiftRangeForEdit(m, kind, index, delta))
        .filter((m): m is MergedRange => m !== null && (m.startRow !== m.endRow || m.startCol !== m.endCol));

      const nextRules: ConditionalRule[] = s.conditionalRules
        .map((r) => {
          const shifted = shiftRangeForEdit(r.range, kind, index, delta);
          return shifted ? { ...r, range: shifted } : null;
        })
        .filter((r): r is ConditionalRule => r !== null);

      let nextAutoFilter = s.autoFilter;
      if (s.autoFilter?.enabled) {
        if (kind === 'row') {
          const hr = s.autoFilter.headerRow;
          if (delta === -1 && hr === index) {
            nextAutoFilter = undefined;
          } else {
            const newHr =
              delta === 1 ? (hr >= index ? hr + 1 : hr) : hr > index ? hr - 1 : hr;
            nextAutoFilter = { ...s.autoFilter, headerRow: newHr };
          }
        } else {
          const shiftedAf = shiftRangeForEdit(
            {
              startRow: s.autoFilter.headerRow,
              endRow: s.autoFilter.headerRow,
              startCol: s.autoFilter.startCol,
              endCol: s.autoFilter.endCol,
            },
            'col',
            index,
            delta
          );
          if (!shiftedAf) {
            nextAutoFilter = undefined;
          } else {
            nextAutoFilter = {
              ...s.autoFilter,
              startCol: shiftedAf.startCol,
              endCol: shiftedAf.endCol,
              columnFilters: shiftIndexMap(s.autoFilter.columnFilters, index, delta),
              advancedFilters: s.autoFilter.advancedFilters
                ? shiftIndexMap(s.autoFilter.advancedFilters, index, delta)
                : undefined,
            };
          }
        }
      }

      let nextFreeze = s.freezePane;
      if (kind === 'row' && s.freezePane.rows > 0) {
        if (delta === 1 && index < s.freezePane.rows) {
          nextFreeze = { ...s.freezePane, rows: s.freezePane.rows + 1 };
        } else if (delta === -1 && index < s.freezePane.rows) {
          nextFreeze = { ...s.freezePane, rows: Math.max(0, s.freezePane.rows - 1) };
        }
      } else if (kind === 'col' && s.freezePane.cols > 0) {
        if (delta === 1 && index < s.freezePane.cols) {
          nextFreeze = { ...s.freezePane, cols: s.freezePane.cols + 1 };
        } else if (delta === -1 && index < s.freezePane.cols) {
          nextFreeze = { ...s.freezePane, cols: Math.max(0, s.freezePane.cols - 1) };
        }
      }

      return {
        ...s,
        rowCount:
          kind === 'row'
            ? delta === 1
              ? s.rowCount + 1
              : Math.max(20, s.rowCount - 1)
            : s.rowCount,
        colCount:
          kind === 'col'
            ? delta === 1
              ? s.colCount + 1
              : Math.max(10, s.colCount - 1)
            : s.colCount,
        cells: nextCells,
        colWidths: kind === 'col' ? shiftIndexMap(s.colWidths, index, delta) : s.colWidths,
        rowHeights: kind === 'row' ? shiftIndexMap(s.rowHeights, index, delta) : s.rowHeights,
        hiddenRows: kind === 'row' ? shiftIndexArray(s.hiddenRows, index, delta) : s.hiddenRows,
        hiddenCols: kind === 'col' ? shiftIndexArray(s.hiddenCols, index, delta) : s.hiddenCols,
        merges: nextMerges,
        conditionalRules: nextRules,
        autoFilter: nextAutoFilter,
        freezePane: nextFreeze,
      };
    }),
  };
}

export function renameSheetInWorkbook(
  workbook: Workbook,
  sheetId: string,
  requestedName: string
): { workbook: Workbook; error?: string } {
  const cleanName = requestedName.replace(/[\\/?*[\]:]/g, '').trim().slice(0, 31);
  if (!cleanName) {
    return { workbook, error: 'O nome da aba não pode ficar em branco.' };
  }
  const target = workbook.sheets.find((s) => s.id === sheetId);
  if (!target) return { workbook };
  if (target.name === cleanName) return { workbook };

  const duplicate = workbook.sheets.some(
    (s) => s.id !== sheetId && normalizeSheetNameCompare(s.name) === normalizeSheetNameCompare(cleanName)
  );
  if (duplicate) {
    return { workbook, error: `Já existe uma aba chamada "${cleanName}".` };
  }

  const oldName = target.name;
  const nextWorkbook: Workbook = {
    ...workbook,
    sheets: workbook.sheets.map((s) => {
      const updatedCells: CellMap = {};
      let cellsChanged = false;
      for (const [k, cell] of Object.entries(s.cells)) {
        if (cell && cell.raw.startsWith('=')) {
          const rewritten = rewriteFormulaOnSheetRename(cell.raw, oldName, cleanName);
          if (rewritten !== cell.raw) {
            cellsChanged = true;
            updatedCells[k] = { ...cell, raw: rewritten };
            continue;
          }
        }
        updatedCells[k] = cell;
      }

      if (s.id === sheetId) {
        return {
          ...s,
          name: cleanName,
          cells: cellsChanged ? updatedCells : s.cells,
        };
      }
      return cellsChanged ? { ...s, cells: updatedCells } : s;
    }),
  };

  return { workbook: nextWorkbook };
}

export function moveSheetInWorkbook(
  workbook: Workbook,
  sheetId: string,
  direction: 'left' | 'right'
): Workbook {
  const idx = workbook.sheets.findIndex((s) => s.id === sheetId);
  if (idx === -1) return workbook;
  const targetIdx = direction === 'left' ? idx - 1 : idx + 1;
  if (targetIdx < 0 || targetIdx >= workbook.sheets.length) return workbook;
  const nextSheets = [...workbook.sheets];
  const [moved] = nextSheets.splice(idx, 1);
  nextSheets.splice(targetIdx, 0, moved);
  return { ...workbook, sheets: nextSheets };
}

export function makeUniqueSheetName(baseName: string, existingSheets: Sheet[]): string {
  const used = new Set(existingSheets.map((s) => normalizeSheetNameCompare(s.name)));
  const trimmed = baseName.slice(0, 31).trim() || 'Planilha';
  if (!used.has(normalizeSheetNameCompare(trimmed))) return trimmed;
  let counter = 2;
  while (true) {
    const suffix = ` (${counter++})`;
    const candidate = `${trimmed.slice(0, 31 - suffix.length)}${suffix}`;
    if (!used.has(normalizeSheetNameCompare(candidate))) return candidate;
  }
}

export function buildClipboardFromSelection(
  sheet: Sheet,
  selection: SelectionRange,
  evaluatedMap: Record<string, EvaluatedCell>,
  isCut = false
): { clipboard: ClipboardData; tsv: string } {
  const norm = normalizeRange(selection);
  const rows = norm.endRow - norm.startRow + 1;
  const cols = norm.endCol - norm.startCol + 1;
  const cells: Array<Array<CellData | null>> = [];
  const formattedValues: Array<Array<string>> = [];
  const tsvLines: string[] = [];

  for (let r = norm.startRow; r <= norm.endRow; r++) {
    const rowArr: Array<CellData | null> = [];
    const fmtArr: string[] = [];
    const tsvCols: string[] = [];
    for (let c = norm.startCol; c <= norm.endCol; c++) {
      const k = cellKey(r, c);
      const cell = sheet.cells[k] ? structuredClone(sheet.cells[k]) : null;
      const fmtVal = evaluatedMap[k]?.formatted ?? cell?.raw ?? '';
      rowArr.push(cell);
      fmtArr.push(fmtVal);
      tsvCols.push(fmtVal);
    }
    cells.push(rowArr);
    formattedValues.push(fmtArr);
    tsvLines.push(tsvCols.join('\t'));
  }

  return {
    clipboard: {
      rows,
      cols,
      cells,
      formattedValues,
      isCut,
      sourceRange: norm,
    },
    tsv: tsvLines.join('\n'),
  };
}

export function pasteClipboardIntoSheet(
  sheet: Sheet,
  clipboard: ClipboardData,
  destRange: SelectionRange,
  evaluatedMap: Record<string, EvaluatedCell>,
  adjustFormulaFn: (formula: string, dRow: number, dCol: number) => string,
  valuesOnly = false
): Sheet {
  const destNorm = normalizeRange(destRange);
  const destSelRows = destNorm.endRow - destNorm.startRow + 1;
  const destSelCols = destNorm.endCol - destNorm.startCol + 1;

  // Excel rule: if clipboard is 1x1 (or tiles cleanly) and user selected a multi-cell range, tile across destination
  const tileRows =
    clipboard.rows === 1 && destSelRows > 1 ? destSelRows : clipboard.rows;
  const tileCols =
    clipboard.cols === 1 && destSelCols > 1 ? destSelCols : clipboard.cols;

  const nextCells: CellMap = { ...sheet.cells };

  if (clipboard.isCut) {
    const sr = clipboard.sourceRange;
    for (let r = sr.startRow; r <= sr.endRow; r++) {
      for (let c = sr.startCol; c <= sr.endCol; c++) {
        delete nextCells[cellKey(r, c)];
      }
    }
  }

  let maxRowNeeded = sheet.rowCount;
  let maxColNeeded = sheet.colCount;

  for (let rOff = 0; rOff < tileRows; rOff++) {
    for (let cOff = 0; cOff < tileCols; cOff++) {
      const srcR = rOff % clipboard.rows;
      const srcC = cOff % clipboard.cols;
      const src = clipboard.cells[srcR][srcC];
      const targetRow = destNorm.startRow + rOff;
      const targetCol = destNorm.startCol + cOff;
      if (targetRow >= maxRowNeeded) maxRowNeeded = targetRow + 15;
      if (targetCol >= maxColNeeded) maxColNeeded = targetCol + 5;
      const tk = cellKey(targetRow, targetCol);

      if (!src) {
        delete nextCells[tk];
        continue;
      }

      const dRow = targetRow - (clipboard.sourceRange.startRow + srcR);
      const dCol = targetCol - (clipboard.sourceRange.startCol + srcC);

      if (valuesOnly) {
        const savedFmt = clipboard.formattedValues?.[srcR]?.[srcC];
        const origKey = cellKey(
          clipboard.sourceRange.startRow + srcR,
          clipboard.sourceRange.startCol + srcC
        );
        const val = savedFmt !== undefined ? savedFmt : evaluatedMap[origKey]?.formatted ?? src.raw;
        nextCells[tk] = { ...(nextCells[tk] || { raw: '' }), raw: val };
      } else {
        const shiftedRaw =
          src.raw.startsWith('=') && !clipboard.isCut
            ? adjustFormulaFn(src.raw, dRow, dCol)
            : src.raw;
        nextCells[tk] = { ...structuredClone(src), raw: shiftedRaw };
      }
    }
  }

  return {
    ...sheet,
    rowCount: maxRowNeeded,
    colCount: maxColNeeded,
    cells: nextCells,
  };
}

function parseFilterNumeric(raw: unknown): number | null {
  if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
  const str = String(raw ?? '').trim();
  if (!str) return null;
  let cleaned = str.replace(/R\$/gi, '').replace(/%/g, '').replace(/\s+/g, '');
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(cleaned)) {
    cleaned = cleaned.replace(/\./g, '').replace(',', '.');
  } else if (/^-?\d+,\d+$/.test(cleaned)) {
    cleaned = cleaned.replace(',', '.');
  }
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
}

export function matchesAdvancedFilter(
  evaluated: EvaluatedCell | undefined,
  filter: AdvancedColumnFilter
): boolean {
  const formatted = evaluated?.formatted ?? '';
  const trimmed = formatted.trim();
  const query = filter.value.trim();

  switch (filter.operator) {
    case 'empty':
      return trimmed === '';
    case 'nonEmpty':
      return trimmed !== '';
    case 'contains':
      return query === '' ? true : trimmed.toLowerCase().includes(query.toLowerCase());
    case 'notContains':
      return query === '' ? true : !trimmed.toLowerCase().includes(query.toLowerCase());
    case 'startsWith':
      return query === '' ? true : trimmed.toLowerCase().startsWith(query.toLowerCase());
    case 'equals': {
      const nCell = parseFilterNumeric(
        typeof evaluated?.value === 'number' ? evaluated.value : formatted
      );
      const nTarget = parseFilterNumeric(query);
      if (nCell !== null && nTarget !== null) {
        return nCell === nTarget;
      }
      return trimmed.toLowerCase() === query.toLowerCase();
    }
    case 'greaterThan': {
      const nCell = parseFilterNumeric(
        typeof evaluated?.value === 'number' ? evaluated.value : formatted
      );
      const nTarget = parseFilterNumeric(query);
      return nCell !== null && nTarget !== null && nCell > nTarget;
    }
    case 'greaterOrEqual': {
      const nCell = parseFilterNumeric(
        typeof evaluated?.value === 'number' ? evaluated.value : formatted
      );
      const nTarget = parseFilterNumeric(query);
      return nCell !== null && nTarget !== null && nCell >= nTarget;
    }
    case 'lessThan': {
      const nCell = parseFilterNumeric(
        typeof evaluated?.value === 'number' ? evaluated.value : formatted
      );
      const nTarget = parseFilterNumeric(query);
      return nCell !== null && nTarget !== null && nCell < nTarget;
    }
    case 'lessOrEqual': {
      const nCell = parseFilterNumeric(
        typeof evaluated?.value === 'number' ? evaluated.value : formatted
      );
      const nTarget = parseFilterNumeric(query);
      return nCell !== null && nTarget !== null && nCell <= nTarget;
    }
    case 'between': {
      const nCell = parseFilterNumeric(
        typeof evaluated?.value === 'number' ? evaluated.value : formatted
      );
      const n1 = parseFilterNumeric(filter.value);
      const n2 = parseFilterNumeric(filter.value2 ?? '');
      if (nCell === null || n1 === null || n2 === null) return false;
      const lo = Math.min(n1, n2);
      const hi = Math.max(n1, n2);
      return nCell >= lo && nCell <= hi;
    }
    default:
      return true;
  }
}

/**
 * Computes rows hidden by active AutoFilter criteria (value lists + advanced conditions),
 * excluding TOTAL / TOTAL GERAL rows.
 */
export function computeFilteredOutRows(
  sheet: Sheet,
  evaluatedMap: Record<string, EvaluatedCell>
): Set<number> {
  const out = new Set<number>();
  const af = sheet.autoFilter;
  if (!af || !af.enabled) return out;
  const activeCols = Object.entries(af.columnFilters || {}).filter(
    ([, allowed]) => Array.isArray(allowed)
  );
  const activeAdvCols = Object.entries(af.advancedFilters || {}).filter(
    ([, cond]) => Boolean(cond)
  );
  if (activeCols.length === 0 && activeAdvCols.length === 0) return out;

  for (let r = af.headerRow + 1; r < sheet.rowCount; r++) {
    const vStart = String(sheet.cells[cellKey(r, af.startCol)]?.raw ?? '')
      .trim()
      .toUpperCase();
    const vZero = String(sheet.cells[cellKey(r, 0)]?.raw ?? '')
      .trim()
      .toUpperCase();
    if (
      vStart === 'TOTAL' ||
      vStart === 'TOTAL GERAL' ||
      vZero === 'TOTAL' ||
      vZero === 'TOTAL GERAL'
    ) {
      continue;
    }

    let rowHasContent = false;
    for (let c = af.startCol; c <= af.endCol; c++) {
      if (sheet.cells[cellKey(r, c)]?.raw) {
        rowHasContent = true;
        break;
      }
    }
    if (!rowHasContent) continue;

    let hidden = false;
    for (const [colStr, allowed] of activeCols) {
      const c = Number(colStr);
      const ev = evaluatedMap[cellKey(r, c)];
      const valStr = ev?.formatted ?? '';
      if (!allowed.includes(valStr)) {
        hidden = true;
        break;
      }
    }
    if (hidden) {
      out.add(r);
      continue;
    }

    for (const [colStr, cond] of activeAdvCols) {
      const c = Number(colStr);
      const ev = evaluatedMap[cellKey(r, c)];
      if (!matchesAdvancedFilter(ev, cond)) {
        out.add(r);
        break;
      }
    }
  }
  return out;
}

/**
 * Finds the next cell coordinate for Ctrl+Arrow Excel jump behavior.
 */
export function getCtrlJumpTarget(
  sheet: Sheet,
  from: { row: number; col: number },
  dRow: number,
  dCol: number
): { row: number; col: number } {
  const hasContent = (r: number, c: number) =>
    (sheet.cells[cellKey(r, c)]?.raw ?? '') !== '';

  let r = from.row;
  let c = from.col;
  const maxR = sheet.rowCount - 1;
  const maxC = sheet.colCount - 1;

  const nextR = r + dRow;
  const nextC = c + dCol;
  if (nextR < 0 || nextR > maxR || nextC < 0 || nextC > maxC) return { row: r, col: c };

  const curFilled = hasContent(r, c);
  const nextFilled = hasContent(nextR, nextC);

  if (curFilled && nextFilled) {
    // Move along filled block until the last filled cell before a gap
    while (
      r + dRow >= 0 &&
      r + dRow <= maxR &&
      c + dCol >= 0 &&
      c + dCol <= maxC &&
      hasContent(r + dRow, c + dCol)
    ) {
      r += dRow;
      c += dCol;
    }
    return { row: r, col: c };
  }

  // Otherwise jump across empty cells until first filled cell or grid boundary
  r = nextR;
  c = nextC;
  while (
    !hasContent(r, c) &&
    r + dRow >= 0 &&
    r + dRow <= maxR &&
    c + dCol >= 0 &&
    c + dCol <= maxC
  ) {
    r += dRow;
    c += dCol;
  }
  return { row: r, col: c };
}

/**
 * Finds the bounding contiguous data region for Ctrl+A around activeCell.
 */
export function getDataRegionBounds(
  sheet: Sheet,
  active: { row: number; col: number }
): SelectionRange | null {
  const hasContent = (r: number, c: number) =>
    (sheet.cells[cellKey(r, c)]?.raw ?? '') !== '';

  if (!hasContent(active.row, active.col)) {
    return null;
  }

  let minR = active.row;
  let maxR = active.row;
  let minC = active.col;
  let maxC = active.col;

  let expanded = true;
  while (expanded) {
    expanded = false;
    if (minR > 0) {
      for (let c = minC; c <= maxC; c++) {
        if (hasContent(minR - 1, c)) {
          minR--;
          expanded = true;
          break;
        }
      }
    }
    if (maxR < sheet.rowCount - 1) {
      for (let c = minC; c <= maxC; c++) {
        if (hasContent(maxR + 1, c)) {
          maxR++;
          expanded = true;
          break;
        }
      }
    }
    if (minC > 0) {
      for (let r = minR; r <= maxR; r++) {
        if (hasContent(r, minC - 1)) {
          minC--;
          expanded = true;
          break;
        }
      }
    }
    if (maxC < sheet.colCount - 1) {
      for (let r = minR; r <= maxR; r++) {
        if (hasContent(r, maxC + 1)) {
          maxC++;
          expanded = true;
          break;
        }
      }
    }
  }

  return { startRow: minR, startCol: minC, endRow: maxR, endCol: maxC };
}

const PIVOT_AGG_LABELS: Record<PivotAggregation, string> = {
  SUM: 'Soma',
  COUNT: 'Contagem',
  AVG: 'Média',
  MIN: 'Mínimo',
  MAX: 'Máximo',
};

export function buildPivotSheetContent(
  sourceSheet: Sheet,
  sourceEvaluatedMap: Record<string, EvaluatedCell>,
  groupCol: number,
  valueCol: number,
  agg: PivotAggregation
): {
  cells: CellMap;
  totalRow: number;
  groupHeader: string;
  valHeader: string;
  defaultChart: ChartConfig;
} {
  const quotedSrc = formatSheetPrefix(sourceSheet.name).slice(0, -1);
  const groupLetter = colIndexToLetter(groupCol);
  const valLetter = colIndexToLetter(valueCol);

  let maxRow = 1;
  const groups = new Set<string>();
  for (const k of Object.keys(sourceSheet.cells)) {
    const { row, col } = parseCellKey(k);
    if (row > 0 && row > maxRow) maxRow = row;
    if (row > 0 && col === groupCol) {
      const firstCol = (sourceSheet.cells[cellKey(row, 0)]?.raw || '').trim().toUpperCase();
      if (firstCol === 'TOTAL' || firstCol === 'TOTAL GERAL') continue;
      const v = (sourceEvaluatedMap[k]?.formatted || sourceSheet.cells[k]?.raw || '').trim();
      if (v) groups.add(v);
    }
  }

  const groupHeader =
    sourceEvaluatedMap[cellKey(0, groupCol)]?.formatted ||
    sourceSheet.cells[cellKey(0, groupCol)]?.raw ||
    `Coluna ${groupLetter}`;
  const valHeader =
    sourceEvaluatedMap[cellKey(0, valueCol)]?.formatted ||
    sourceSheet.cells[cellKey(0, valueCol)]?.raw ||
    `Coluna ${valLetter}`;

  const sourceValFmt = sourceSheet.cells[cellKey(1, valueCol)]?.style?.numberFormat;
  const valNumberFormat =
    agg === 'COUNT'
      ? 'number'
      : sourceValFmt && sourceValFmt !== 'general'
      ? sourceValFmt
      : 'currency';
  const valDecimals =
    agg === 'COUNT'
      ? 0
      : sourceSheet.cells[cellKey(1, valueCol)]?.style?.decimals ?? 2;

  const cells: CellMap = {
    [cellKey(0, 0)]: {
      raw: groupHeader,
      style: { bold: true, backgroundColor: '#0284C7', color: '#FFFFFF' },
    },
    [cellKey(0, 1)]: {
      raw: `${PIVOT_AGG_LABELS[agg]} de ${valHeader}`,
      style: { bold: true, backgroundColor: '#0284C7', color: '#FFFFFF', horizontalAlign: 'right' },
    },
  };

  const groupList = Array.from(groups);
  const endExcelRow = Math.max(2, maxRow + 1);
  groupList.forEach((g, idx) => {
    const r = idx + 1;
    const er = r + 1;
    cells[cellKey(r, 0)] = { raw: g, style: { bold: true } };
    let formula = '';
    if (agg === 'SUM') {
      formula = `=SOMASE(${quotedSrc}!${groupLetter}2:${groupLetter}${endExcelRow};A${er};${quotedSrc}!${valLetter}2:${valLetter}${endExcelRow})`;
    } else if (agg === 'COUNT') {
      formula = `=CONT.SE(${quotedSrc}!${groupLetter}2:${groupLetter}${endExcelRow};A${er})`;
    } else if (agg === 'AVG') {
      formula = `=MÉDIASE(${quotedSrc}!${groupLetter}2:${groupLetter}${endExcelRow};A${er};${quotedSrc}!${valLetter}2:${valLetter}${endExcelRow})`;
    } else if (agg === 'MIN') {
      formula = `=MÍNIMOSES(${quotedSrc}!${valLetter}2:${valLetter}${endExcelRow};${quotedSrc}!${groupLetter}2:${groupLetter}${endExcelRow};A${er})`;
    } else {
      formula = `=MÁXIMOSES(${quotedSrc}!${valLetter}2:${valLetter}${endExcelRow};${quotedSrc}!${groupLetter}2:${groupLetter}${endExcelRow};A${er})`;
    }
    cells[cellKey(r, 1)] = {
      raw: formula,
      style: {
        horizontalAlign: 'right',
        numberFormat: valNumberFormat,
        decimals: valDecimals,
      },
    };
  });

  const totalRow = groupList.length + 1;
  let totalFormula = '0';
  if (groupList.length > 0) {
    if (agg === 'AVG') totalFormula = `=MÉDIA(B2:B${totalRow})`;
    else if (agg === 'MIN') totalFormula = `=MÍNIMO(B2:B${totalRow})`;
    else if (agg === 'MAX') totalFormula = `=MÁXIMO(B2:B${totalRow})`;
    else totalFormula = `=SOMA(B2:B${totalRow})`;
  }

  cells[cellKey(totalRow, 0)] = {
    raw: 'Total Geral',
    style: { bold: true, backgroundColor: '#E0F2FE', color: '#0C4A6E' },
  };
  cells[cellKey(totalRow, 1)] = {
    raw: totalFormula,
    style: {
      bold: true,
      backgroundColor: '#E0F2FE',
      color: '#0C4A6E',
      horizontalAlign: 'right',
      numberFormat: valNumberFormat,
      decimals: valDecimals,
    },
  };

  const chartEndRow = Math.max(2, totalRow);
  const defaultChart: ChartConfig = {
    id: `chart-piv-${Date.now()}`,
    title: `${PIVOT_AGG_LABELS[agg]} de ${valHeader} por ${groupHeader}`,
    type: 'column',
    labelRange: `A2:A${chartEndRow}`,
    dataRange: `B2:B${chartEndRow}`,
    x: 24,
    y: Math.max(120, (totalRow + 3) * 28),
    width: 480,
    height: 280,
  };

  return { cells, totalRow, groupHeader, valHeader, defaultChart };
}

export function refreshPivotSheetInWorkbook(
  workbook: Workbook,
  pivotSheetId: string,
  evaluatedWorkbook: Record<string, Record<string, EvaluatedCell>>
): { workbook: Workbook; refreshed: boolean; message?: string } {
  const pivotSheet = workbook.sheets.find((s) => s.id === pivotSheetId);
  if (!pivotSheet?.pivotMeta) {
    return { workbook, refreshed: false, message: 'Esta aba não é uma Tabela Dinâmica vinculada.' };
  }

  const meta = pivotSheet.pivotMeta;
  const sourceSheet =
    workbook.sheets.find((s) => s.id === meta.sourceSheetId) ||
    workbook.sheets.find((s) => s.name === meta.sourceSheetName);

  if (!sourceSheet) {
    return {
      workbook,
      refreshed: false,
      message: `Aba de origem "${meta.sourceSheetName}" não encontrada.`,
    };
  }

  const sourceEval = evaluatedWorkbook[sourceSheet.id] || {};
  const built = buildPivotSheetContent(
    sourceSheet,
    sourceEval,
    meta.groupCol,
    meta.valueCol,
    meta.agg
  );
  const chartEndRow = Math.max(2, built.totalRow);

  const updatedCharts: ChartConfig[] =
    pivotSheet.charts.length > 0
      ? pivotSheet.charts.map((ch, idx) =>
          idx === 0
            ? {
                ...ch,
                labelRange: `A2:A${chartEndRow}`,
                dataRange: `B2:B${chartEndRow}`,
              }
            : ch
        )
      : [built.defaultChart];

  const nextWorkbook: Workbook = {
    ...workbook,
    sheets: workbook.sheets.map((s) =>
      s.id === pivotSheetId
        ? {
            ...s,
            rowCount: Math.max(s.rowCount, built.totalRow + 25),
            cells: built.cells,
            charts: updatedCharts,
            pivotMeta: {
              ...meta,
              sourceSheetId: sourceSheet.id,
              sourceSheetName: sourceSheet.name,
              lastRefreshedAt: new Date().toISOString(),
            },
          }
        : s
    ),
  };

  return { workbook: nextWorkbook, refreshed: true };
}

export function sortSheetColumn(
  sheet: Sheet,
  evaluatedMap: Record<string, EvaluatedCell>,
  sortCol: number,
  dir: 'asc' | 'desc'
): Sheet {
  if (sortCol < 0) return sheet;
  const startRow = sheet.autoFilter?.enabled ? sheet.autoFilter.headerRow + 1 : 1;
  const rowIndices: number[] = [];
  let maxCol = 0;

  for (const k of Object.keys(sheet.cells)) {
    const { row, col } = parseCellKey(k);
    if (col > maxCol) maxCol = col;
    if (row >= startRow && sheet.cells[k]?.raw && !rowIndices.includes(row)) {
      const firstCell = (sheet.cells[cellKey(row, 0)]?.raw || '').toUpperCase();
      if (firstCell === 'TOTAL' || firstCell === 'TOTAL GERAL') continue;
      rowIndices.push(row);
    }
  }
  if (rowIndices.length < 2) return sheet;

  rowIndices.sort((a, b) => a - b);
  const minR = rowIndices[0];
  const maxR = rowIndices[rowIndices.length - 1];

  const rowSnapshots: Array<{
    origRow: number;
    rowCells: Record<number, CellData>;
    sortVal: string | number;
  }> = [];
  for (let r = minR; r <= maxR; r++) {
    const rowCells: Record<number, CellData> = {};
    for (let c = 0; c <= maxCol; c++) {
      const cell = sheet.cells[cellKey(r, c)];
      if (cell) rowCells[c] = cell;
    }
    const ev = evaluatedMap[cellKey(r, sortCol)];
    const rawFallback = sheet.cells[cellKey(r, sortCol)]?.raw ?? '';
    const val = typeof ev?.value === 'number' ? ev.value : ev?.formatted ?? rawFallback;
    rowSnapshots.push({ origRow: r, rowCells, sortVal: val });
  }

  rowSnapshots.sort((a, b) => {
    let cmp = 0;
    if (typeof a.sortVal === 'number' && typeof b.sortVal === 'number') {
      cmp = a.sortVal - b.sortVal;
    } else {
      cmp = String(a.sortVal).localeCompare(String(b.sortVal), 'pt-BR');
    }
    return dir === 'asc' ? cmp : -cmp;
  });

  const orderChanged = rowSnapshots.some((snap, idx) => snap.origRow !== minR + idx);
  if (!orderChanged) return sheet;

  const nextCells = { ...sheet.cells };
  for (let r = minR; r <= maxR; r++) {
    for (let c = 0; c <= maxCol; c++) {
      delete nextCells[cellKey(r, c)];
    }
  }
  rowSnapshots.forEach((snap, idx) => {
    const targetRow = minR + idx;
    const delta = targetRow - snap.origRow;
    for (const [cStr, cell] of Object.entries(snap.rowCells)) {
      const c = Number(cStr);
      const shiftedRaw = cell.raw.startsWith('=')
        ? adjustFormulaReferences(cell.raw, delta, 0)
        : cell.raw;
      nextCells[cellKey(targetRow, c)] = { ...cell, raw: shiftedRaw };
    }
  });

  return { ...sheet, cells: nextCells };
}
