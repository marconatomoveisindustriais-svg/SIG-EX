import React, { useEffect, useMemo, useRef, useState } from 'react';
import { ArrowDownAZ, ArrowUpZA, ChevronDown, Filter, Search } from 'lucide-react';
import { extractFormulaReferences } from '../engine/formulaEngine';
import {
  AdvancedColumnFilter,
  AdvancedFilterOperator,
  ChartConfig,
  ConditionalRule,
  EvaluatedCell,
  SelectionRange,
  Sheet,
} from '../types/spreadsheet';
import {
  cellKey,
  colIndexToLetter,
  findMergeForCell,
  isCellInRange,
  normalizeRange,
  rangeToA1,
} from '../utils/cellCoords';
import { computeFilteredOutRows } from '../utils/sheetOperations';
import { sanitizeHyperlink } from '../utils/xlsxIO';
import { FloatingChart } from './FloatingChart';

interface SpreadsheetGridProps {
  sheet: Sheet;
  evaluatedMap: Record<string, EvaluatedCell>;
  selection: SelectionRange;
  activeCell: { row: number; col: number };
  isEditing: boolean;
  editValue: string;
  showFormulas: boolean;
  tracePrecedents: boolean;
  formatPainterActive: boolean;
  zoom: number;
  selectedChartId: string | null;
  onSelectRange: (range: SelectionRange, active?: { row: number; col: number }) => void;
  onStartEdit: (initialValue?: string) => void;
  onChangeEditValue: (val: string) => void;
  onCommitEdit: (moveDir?: 'down' | 'right' | 'up' | 'left' | 'none') => void;
  onCancelEdit: () => void;
  onResizeCol: (col: number, width: number) => void;
  onResizeRow: (row: number, height: number) => void;
  onAutoFitCol: (col: number) => void;
  onFillRange: (source: SelectionRange, target: SelectionRange) => void;
  onContextMenu: (x: number, y: number, row: number, col: number) => void;
  onSetCellValueDirect: (row: number, col: number, value: string) => void;
  onSortColumn: (col: number, dir: 'asc' | 'desc') => void;
  onUpdateColumnFilter: (col: number, allowedValues: string[] | null) => void;
  onUpdateAdvancedFilter?: (col: number, filter: AdvancedColumnFilter | null) => void;
  onSelectChart: (id: string | null) => void;
  onUpdateChart: (chart: ChartConfig) => void;
  onDeleteChart: (id: string) => void;
  onApplyFormatPainter: (target: SelectionRange) => void;
}

const DEFAULT_COL_WIDTH = 112;
const DEFAULT_ROW_HEIGHT = 28;
const ROW_HEADER_WIDTH = 46;
const COL_HEADER_HEIGHT = 28;

const PRECEDENT_COLORS = ['#0284C7', '#0D9488', '#7C3AED', '#D97706', '#DB2777'];

function evaluateConditionalRule(
  rule: ConditionalRule,
  rawVal: string | number | boolean | null,
  formatted: string,
  duplicateSet: Set<string>
): boolean {
  const numVal = typeof rawVal === 'number' ? rawVal : Number(String(rawVal ?? '').replace(',', '.'));
  const targetStr = (rule.value ?? '').trim();
  const targetNum = Number(targetStr.replace(',', '.'));

  switch (rule.type) {
    case 'greaterThan':
      return typeof rawVal === 'number' && !isNaN(targetNum) && rawVal > targetNum;
    case 'lessThan':
      return typeof rawVal === 'number' && !isNaN(targetNum) && rawVal < targetNum;
    case 'equal':
      if (!isNaN(numVal) && !isNaN(targetNum) && targetStr !== '') {
        return numVal === targetNum;
      }
      return formatted.trim().toLowerCase() === targetStr.toLowerCase();
    case 'contains':
      return targetStr !== '' && formatted.toLowerCase().includes(targetStr.toLowerCase());
    case 'duplicate':
      return formatted !== '' && duplicateSet.has(formatted.toLowerCase());
    default:
      return false;
  }
}

export const SpreadsheetGrid: React.FC<SpreadsheetGridProps> = ({
  sheet,
  evaluatedMap,
  selection,
  activeCell,
  isEditing,
  editValue,
  showFormulas,
  tracePrecedents,
  formatPainterActive,
  zoom,
  selectedChartId,
  onSelectRange,
  onStartEdit,
  onChangeEditValue,
  onCommitEdit,
  onCancelEdit,
  onResizeCol,
  onResizeRow,
  onAutoFitCol,
  onFillRange,
  onContextMenu,
  onSetCellValueDirect,
  onSortColumn,
  onUpdateColumnFilter,
  onUpdateAdvancedFilter,
  onSelectChart,
  onUpdateChart,
  onDeleteChart,
  onApplyFormatPainter,
}) => {
  const containerRef = useRef<HTMLDivElement>(null);
  const editorRef = useRef<HTMLInputElement>(null);

  const [isDraggingSelect, setIsDraggingSelect] = useState(false);
  const [dragAnchor, setDragAnchor] = useState<{ row: number; col: number } | null>(null);

  const [isDraggingFill, setIsDraggingFill] = useState(false);
  const [fillTarget, setFillTarget] = useState<SelectionRange | null>(null);

  const [isFormulaPointing, setIsFormulaPointing] = useState(false);
  const [formulaPointAnchor, setFormulaPointAnchor] = useState<{ row: number; col: number } | null>(
    null
  );
  const formulaBaseRef = useRef<string>('');

  const [validationMenuCell, setValidationMenuCell] = useState<{
    row: number;
    col: number;
    left: number;
    top: number;
    width: number;
  } | null>(null);

  const [filterPopover, setFilterPopover] = useState<{
    col: number;
    left: number;
    top: number;
  } | null>(null);
  const [filterTab, setFilterTab] = useState<'values' | 'condition'>('values');
  const [filterSearch, setFilterSearch] = useState('');
  const [filterTempSelected, setFilterTempSelected] = useState<Set<string>>(new Set());
  const [filterCondOp, setFilterCondOp] = useState<AdvancedFilterOperator>('contains');
  const [filterCondVal, setFilterCondVal] = useState('');
  const [filterCondVal2, setFilterCondVal2] = useState('');
  const filterPopoverRef = useRef<HTMLDivElement>(null);
  const validationPopoverRef = useRef<HTMLDivElement>(null);

  const [hoveredComment, setHoveredComment] = useState<{
    text: string;
    x: number;
    y: number;
  } | null>(null);

  const normSel = normalizeRange(selection);
  const isMultiCellSelection =
    normSel.startRow !== normSel.endRow || normSel.startCol !== normSel.endCol;

  // Focus editor and put caret at end when entering edit mode
  useEffect(() => {
    if (isEditing && editorRef.current) {
      editorRef.current.focus();
      const len = editorRef.current.value.length;
      editorRef.current.setSelectionRange(len, len);
    }
  }, [isEditing, activeCell]);

  // Visible columns & rows (respecting hiddenCols / hiddenRows + autoFilter)
  const hiddenColSet = useMemo(() => new Set(sheet.hiddenCols), [sheet.hiddenCols]);
  const hiddenRowSet = useMemo(() => new Set(sheet.hiddenRows), [sheet.hiddenRows]);

  const isSummaryTotalRow = (r: number) => {
    const af = sheet.autoFilter;
    if (!af) return false;
    const vStart = String(sheet.cells[cellKey(r, af.startCol)]?.raw ?? '')
      .trim()
      .toUpperCase();
    const vZero = String(sheet.cells[cellKey(r, 0)]?.raw ?? '')
      .trim()
      .toUpperCase();
    return (
      vStart === 'TOTAL' ||
      vStart === 'TOTAL GERAL' ||
      vZero === 'TOTAL' ||
      vZero === 'TOTAL GERAL'
    );
  };

  const filteredOutRows = useMemo(
    () => computeFilteredOutRows(sheet, evaluatedMap),
    [sheet, evaluatedMap]
  );

  // Cumulative sticky offsets for frozen panes
  const colPositions = useMemo(() => {
    const lefts: number[] = [];
    let acc = ROW_HEADER_WIDTH;
    for (let c = 0; c < sheet.colCount; c++) {
      lefts.push(acc);
      if (!hiddenColSet.has(c)) {
        acc += sheet.colWidths[c] ?? DEFAULT_COL_WIDTH;
      }
    }
    return lefts;
  }, [sheet.colCount, sheet.colWidths, hiddenColSet]);

  const rowPositions = useMemo(() => {
    const tops: number[] = [];
    let acc = COL_HEADER_HEIGHT;
    for (let r = 0; r < sheet.rowCount; r++) {
      tops.push(acc);
      if (!hiddenRowSet.has(r) && !filteredOutRows.has(r)) {
        acc += sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT;
      }
    }
    return tops;
  }, [sheet.rowCount, sheet.rowHeights, hiddenRowSet, filteredOutRows]);

  // Auto-scroll focus cursor (selection.endRow/endCol during Shift+Arrows, or activeCell) into viewport
  const focusCellRow = selection.endRow;
  const focusCellCol = selection.endCol;

  useEffect(() => {
    const el = containerRef.current;
    if (!el) return;
    const scaleFactor = zoom / 100;
    const colLeft = colPositions[focusCellCol];
    const rowTop = rowPositions[focusCellRow];
    if (colLeft === undefined || rowTop === undefined) return;

    const colW = sheet.colWidths[focusCellCol] ?? DEFAULT_COL_WIDTH;
    const rowH = sheet.rowHeights[focusCellRow] ?? DEFAULT_ROW_HEIGHT;

    const frozenW =
      (sheet.showHeaders ? ROW_HEADER_WIDTH : 0) +
      (sheet.freezePane.cols > 0
        ? (colPositions[sheet.freezePane.cols] ?? ROW_HEADER_WIDTH) - ROW_HEADER_WIDTH
        : 0);
    const frozenH =
      (sheet.showHeaders ? COL_HEADER_HEIGHT : 0) +
      (sheet.freezePane.rows > 0
        ? (rowPositions[sheet.freezePane.rows] ?? COL_HEADER_HEIGHT) - COL_HEADER_HEIGHT
        : 0);

    const cellLeft = colLeft * scaleFactor;
    const cellRight = (colLeft + colW) * scaleFactor;
    const cellTop = rowTop * scaleFactor;
    const cellBottom = (rowTop + rowH) * scaleFactor;

    const minVisibleX = el.scrollLeft + frozenW * scaleFactor;
    const maxVisibleX = el.scrollLeft + el.clientWidth;
    if (focusCellCol >= sheet.freezePane.cols) {
      if (cellLeft < minVisibleX) {
        el.scrollLeft = Math.max(0, cellLeft - frozenW * scaleFactor);
      } else if (cellRight > maxVisibleX) {
        el.scrollLeft = Math.max(0, cellRight - el.clientWidth + 16);
      }
    }

    const minVisibleY = el.scrollTop + frozenH * scaleFactor;
    const maxVisibleY = el.scrollTop + el.clientHeight;
    if (focusCellRow >= sheet.freezePane.rows) {
      if (cellTop < minVisibleY) {
        el.scrollTop = Math.max(0, cellTop - frozenH * scaleFactor);
      } else if (cellBottom > maxVisibleY) {
        el.scrollTop = Math.max(0, cellBottom - el.clientHeight + 16);
      }
    }
  }, [
    focusCellRow,
    focusCellCol,
    activeCell,
    sheet.id,
    sheet.freezePane.cols,
    sheet.freezePane.rows,
    sheet.showHeaders,
    sheet.colWidths,
    sheet.rowHeights,
    colPositions,
    rowPositions,
    zoom,
  ]);

  // Duplicate detection cache per conditional rule
  const duplicateSetsByRule = useMemo(() => {
    const map: Record<string, Set<string>> = {};
    for (const rule of sheet.conditionalRules) {
      if (rule.type !== 'duplicate') continue;
      const counts = new Map<string, number>();
      const rn = normalizeRange(rule.range);
      for (let r = rn.startRow; r <= rn.endRow; r++) {
        for (let c = rn.startCol; c <= rn.endCol; c++) {
          const fmt = (evaluatedMap[cellKey(r, c)]?.formatted ?? '').toLowerCase();
          if (fmt) counts.set(fmt, (counts.get(fmt) || 0) + 1);
        }
      }
      const dups = new Set<string>();
      for (const [k, v] of counts.entries()) {
        if (v > 1) dups.add(k);
      }
      map[rule.id] = dups;
    }
    return map;
  }, [sheet.conditionalRules, evaluatedMap]);

  // Precedent highlights (while editing formula OR when tracePrecedents is active)
  const precedentRanges = useMemo(() => {
    const activeFormula = isEditing
      ? editValue
      : tracePrecedents
      ? sheet.cells[cellKey(activeCell.row, activeCell.col)]?.raw || ''
      : '';
    if (!activeFormula.startsWith('=')) return [];
    return extractFormulaReferences(activeFormula).filter(
      (ref) => !ref.sheetName || ref.sheetName.toLowerCase() === sheet.name.toLowerCase()
    );
  }, [isEditing, editValue, tracePrecedents, sheet.cells, sheet.name, activeCell]);

  // Global mouse up to finish dragging select, fill, or formula pointing
  useEffect(() => {
    const handleUp = () => {
      if (isDraggingSelect) {
        setIsDraggingSelect(false);
        setDragAnchor(null);
        if (formatPainterActive) {
          onApplyFormatPainter(selection);
        }
      }
      if (isDraggingFill && fillTarget) {
        onFillRange(normSel, fillTarget);
        setIsDraggingFill(false);
        setFillTarget(null);
      } else {
        setIsDraggingFill(false);
        setFillTarget(null);
      }
      if (isFormulaPointing) {
        setIsFormulaPointing(false);
        setFormulaPointAnchor(null);
        editorRef.current?.focus();
      }
    };
    window.addEventListener('mouseup', handleUp);
    return () => window.removeEventListener('mouseup', handleUp);
  }, [
    isDraggingSelect,
    isDraggingFill,
    fillTarget,
    normSel,
    onFillRange,
    isFormulaPointing,
    formatPainterActive,
    onApplyFormatPainter,
    selection,
  ]);

  const canFormulaPoint = () => {
    if (!isEditing || !editValue.startsWith('=')) return false;
    const trimmed = editValue.trimEnd();
    return /(?:[=(;,+\-*/^&:<>]|<=|>=|<>)$/.test(trimmed);
  };

  const handleCellMouseDown = (e: React.MouseEvent, row: number, col: number) => {
    if (e.button === 2) {
      // Right-click: if outside selection, move selection to clicked cell
      if (!isCellInRange(row, col, normSel)) {
        onSelectRange({ startRow: row, startCol: col, endRow: row, endCol: col }, { row, col });
      }
      return;
    }

    onSelectChart(null);
    setValidationMenuCell(null);
    setFilterPopover(null);

    // Formula range pointing mode!
    if (isEditing && editValue.startsWith('=') && canFormulaPoint()) {
      e.preventDefault();
      formulaBaseRef.current = editValue;
      setIsFormulaPointing(true);
      setFormulaPointAnchor({ row, col });
      const addr = rangeToA1({ startRow: row, startCol: col, endRow: row, endCol: col });
      onChangeEditValue(formulaBaseRef.current + addr);
      return;
    }

    if (isEditing) {
      onCommitEdit('none');
    }

    containerRef.current?.focus({ preventScroll: true });

    if (e.shiftKey) {
      onSelectRange(
        {
          startRow: activeCell.row,
          startCol: activeCell.col,
          endRow: row,
          endCol: col,
        },
        activeCell
      );
      return;
    }

    setIsDraggingSelect(true);
    setDragAnchor({ row, col });
    onSelectRange({ startRow: row, startCol: col, endRow: row, endCol: col }, { row, col });
  };

  const handleCellMouseEnter = (row: number, col: number) => {
    if (isFormulaPointing && formulaPointAnchor) {
      const addr = rangeToA1({
        startRow: formulaPointAnchor.row,
        startCol: formulaPointAnchor.col,
        endRow: row,
        endCol: col,
      });
      onChangeEditValue(formulaBaseRef.current + addr);
      return;
    }

    if (isDraggingSelect && dragAnchor) {
      onSelectRange(
        {
          startRow: dragAnchor.row,
          startCol: dragAnchor.col,
          endRow: row,
          endCol: col,
        },
        dragAnchor
      );
    }

    if (isDraggingFill) {
      // Expand fill either vertically or horizontally from normSel
      const dRow = Math.max(0, row - normSel.endRow);
      const dCol = Math.max(0, col - normSel.endCol);
      if (dRow >= dCol && row > normSel.endRow) {
        setFillTarget({
          startRow: normSel.startRow,
          startCol: normSel.startCol,
          endRow: row,
          endCol: normSel.endCol,
        });
      } else if (col > normSel.endCol) {
        setFillTarget({
          startRow: normSel.startRow,
          startCol: normSel.startCol,
          endRow: normSel.endRow,
          endCol: col,
        });
      } else {
        setFillTarget(null);
      }
    }
  };

  const startResizeCol = (e: React.MouseEvent, col: number) => {
    e.stopPropagation();
    e.preventDefault();
    const startX = e.clientX;
    const startW = sheet.colWidths[col] ?? DEFAULT_COL_WIDTH;
    const onMove = (me: MouseEvent) => {
      const newW = Math.max(44, Math.round(startW + (me.clientX - startX) / (zoom / 100)));
      onResizeCol(col, newW);
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const startResizeRow = (e: React.MouseEvent, row: number) => {
    e.stopPropagation();
    e.preventDefault();
    const startY = e.clientY;
    const startH = sheet.rowHeights[row] ?? DEFAULT_ROW_HEIGHT;
    const onMove = (me: MouseEvent) => {
      const newH = Math.max(20, Math.round(startH + (me.clientY - startY) / (zoom / 100)));
      onResizeRow(row, newH);
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  // Close popovers when clicking outside
  useEffect(() => {
    if (!filterPopover && !validationMenuCell) return;
    const handleOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      if (filterPopover && filterPopoverRef.current && !filterPopoverRef.current.contains(target)) {
        setFilterPopover(null);
      }
      if (
        validationMenuCell &&
        validationPopoverRef.current &&
        !validationPopoverRef.current.contains(target)
      ) {
        setValidationMenuCell(null);
      }
    };
    window.addEventListener('mousedown', handleOutside);
    return () => window.removeEventListener('mousedown', handleOutside);
  }, [filterPopover, validationMenuCell]);

  const openFilterForCol = (col: number, btnEl: HTMLElement) => {
    if (filterPopover?.col === col) {
      setFilterPopover(null);
      return;
    }
    const af = sheet.autoFilter;
    if (!af) return;
    const unique = new Set<string>();
    for (let r = af.headerRow + 1; r < sheet.rowCount; r++) {
      if (isSummaryTotalRow(r)) continue;
      let hasRowData = false;
      for (let c = af.startCol; c <= af.endCol; c++) {
        if (sheet.cells[cellKey(r, c)]?.raw) {
          hasRowData = true;
          break;
        }
      }
      if (!hasRowData) continue;
      unique.add(evaluatedMap[cellKey(r, col)]?.formatted ?? '');
    }
    const existing = af.columnFilters[col];
    const existingAdv = af.advancedFilters?.[col];
    setFilterTempSelected(new Set(existing ?? Array.from(unique)));
    setFilterSearch('');
    setFilterCondOp(existingAdv?.operator ?? 'contains');
    setFilterCondVal(existingAdv?.value ?? '');
    setFilterCondVal2(existingAdv?.value2 ?? '');
    setFilterTab(existingAdv && !existing ? 'condition' : 'values');
    const rect = btnEl.getBoundingClientRect();
    setFilterPopover({
      col,
      left: Math.max(8, Math.min(rect.right - 256, window.innerWidth - 268)),
      top: Math.max(8, Math.min(rect.bottom + 4, window.innerHeight - 400)),
    });
  };

  // Unique values for currently open filter popover
  const filterUniqueValues = useMemo(() => {
    if (!filterPopover || !sheet.autoFilter) return [];
    const af = sheet.autoFilter;
    const vals = new Set<string>();
    for (let r = af.headerRow + 1; r < sheet.rowCount; r++) {
      if (isSummaryTotalRow(r)) continue;
      let hasRowData = false;
      for (let c = af.startCol; c <= af.endCol; c++) {
        if (sheet.cells[cellKey(r, c)]?.raw) {
          hasRowData = true;
          break;
        }
      }
      if (!hasRowData) continue;
      vals.add(evaluatedMap[cellKey(r, filterPopover.col)]?.formatted ?? '');
    }
    return Array.from(vals).sort((a, b) => a.localeCompare(b, 'pt-BR'));
  }, [filterPopover, sheet.autoFilter, sheet.rowCount, sheet.cells, evaluatedMap]);

  const scale = zoom / 100;

  return (
    <div
      ref={containerRef}
      tabIndex={0}
      onKeyDown={(e) => {
        if (isEditing) return;
        // Let App global keyboard handler process shortcuts; handle direct typing here
        if (
          !e.ctrlKey &&
          !e.metaKey &&
          !e.altKey &&
          e.key.length === 1 &&
          document.activeElement === containerRef.current
        ) {
          e.preventDefault();
          e.stopPropagation();
          onStartEdit(e.key);
        }
      }}
      className={`sheet-scroll relative flex-1 overflow-auto bg-[#F8FAFC] outline-none ${
        formatPainterActive ? 'cursor-crosshair' : ''
      }`}
    >
      <div
        style={{
          transform: `scale(${scale})`,
          transformOrigin: 'top left',
          width: `${100 / scale}%`,
        }}
        className="relative inline-block min-w-full"
      >
        <table className="border-collapse bg-white select-none" style={{ tableLayout: 'fixed' }}>
          <colgroup>
            {sheet.showHeaders && <col style={{ width: ROW_HEADER_WIDTH }} />}
            {Array.from({ length: sheet.colCount }).map((_, c) =>
              hiddenColSet.has(c) ? null : (
                <col key={c} style={{ width: sheet.colWidths[c] ?? DEFAULT_COL_WIDTH }} />
              )
            )}
          </colgroup>

          {/* Column Headers */}
          {sheet.showHeaders && (
            <thead>
              <tr style={{ height: COL_HEADER_HEIGHT }}>
                {/* Top-Left Corner Select All */}
                <th
                  onClick={() =>
                    onSelectRange(
                      {
                        startRow: 0,
                        startCol: 0,
                        endRow: sheet.rowCount - 1,
                        endCol: sheet.colCount - 1,
                      },
                      { row: 0, col: 0 }
                    )
                  }
                  title="Selecionar tudo"
                  className="sticky top-0 left-0 z-30 border-r border-b border-sky-200 bg-[#EBF5FF] transition-colors hover:bg-sky-200/70"
                >
                  <div className="mx-auto h-2.5 w-2.5 border-r-2 border-b-2 border-sky-400" />
                </th>

                {Array.from({ length: sheet.colCount }).map((_, c) => {
                  if (hiddenColSet.has(c)) return null;
                  const isColSelected = c >= normSel.startCol && c <= normSel.endCol;
                  const isFrozenCol = c < sheet.freezePane.cols;
                  return (
                    <th
                      key={c}
                      onClick={(e) => {
                        if (e.shiftKey) {
                          onSelectRange(
                            {
                              startRow: 0,
                              startCol: normSel.startCol,
                              endRow: sheet.rowCount - 1,
                              endCol: c,
                            },
                            { row: 0, col: normSel.startCol }
                          );
                        } else {
                          onSelectRange(
                            {
                              startRow: 0,
                              startCol: c,
                              endRow: sheet.rowCount - 1,
                              endCol: c,
                            },
                            { row: 0, col: c }
                          );
                        }
                      }}
                      style={
                        isFrozenCol
                          ? { left: colPositions[c], zIndex: 28 }
                          : { zIndex: 20 }
                      }
                      className={`sticky top-0 border-r border-b border-sky-200 px-1 text-center text-[11px] font-semibold transition-colors ${
                        isColSelected
                          ? 'bg-sky-300/85 text-sky-950 font-bold'
                          : 'bg-[#EBF5FF] text-slate-600 hover:bg-sky-100'
                      } ${
                        c === sheet.freezePane.cols - 1 ? 'border-r-2 border-r-sky-400' : ''
                      }`}
                    >
                      {colIndexToLetter(c)}
                      <div
                        onMouseDown={(e) => startResizeCol(e, c)}
                        onDoubleClick={(e) => {
                          e.stopPropagation();
                          onAutoFitCol(c);
                        }}
                        title="Arraste para redimensionar ou clique duplo para autoajustar"
                        className="absolute top-0 right-0 h-full w-1.5 cursor-col-resize hover:bg-sky-400"
                      />
                    </th>
                  );
                })}
              </tr>
            </thead>
          )}

          {/* Body Rows */}
          <tbody>
            {Array.from({ length: sheet.rowCount }).map((_, r) => {
              if (hiddenRowSet.has(r) || filteredOutRows.has(r)) return null;
              const isRowSelected = r >= normSel.startRow && r <= normSel.endRow;
              const rowH = sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT;
              const isFrozenRow = r < sheet.freezePane.rows;

              return (
                <tr key={r} style={{ height: rowH }}>
                  {/* Row Header */}
                  {sheet.showHeaders && (
                    <th
                      onClick={(e) => {
                        if (e.shiftKey) {
                          onSelectRange(
                            {
                              startRow: normSel.startRow,
                              startCol: 0,
                              endRow: r,
                              endCol: sheet.colCount - 1,
                            },
                            { row: normSel.startRow, col: 0 }
                          );
                        } else {
                          onSelectRange(
                            {
                              startRow: r,
                              startCol: 0,
                              endRow: r,
                              endCol: sheet.colCount - 1,
                            },
                            { row: r, col: 0 }
                          );
                        }
                      }}
                      style={
                        isFrozenRow
                          ? { top: rowPositions[r], zIndex: 25 }
                          : { zIndex: 15 }
                      }
                      className={`tabular-nums sticky left-0 border-r border-b border-sky-200 text-center text-[11px] font-medium transition-colors ${
                        isRowSelected
                          ? 'bg-sky-300/85 text-sky-950 font-bold'
                          : 'bg-[#EBF5FF] text-slate-600 hover:bg-sky-100'
                      } ${
                        r === sheet.freezePane.rows - 1 ? 'border-b-2 border-b-sky-400' : ''
                      }`}
                    >
                      {r + 1}
                      <div
                        onMouseDown={(e) => startResizeRow(e, r)}
                        className="absolute bottom-0 left-0 h-1.5 w-full cursor-row-resize hover:bg-sky-400"
                      />
                    </th>
                  )}

                  {/* Data Cells */}
                  {Array.from({ length: sheet.colCount }).map((__, c) => {
                    if (hiddenColSet.has(c)) return null;

                    const merge = findMergeForCell(r, c, sheet.merges);
                    if (merge && (merge.startRow !== r || merge.startCol !== c)) {
                      return null;
                    }

                    const k = cellKey(r, c);
                    const cell = sheet.cells[k];
                    const ev = evaluatedMap[k];
                    const raw = cell?.raw ?? '';
                    const cellEndRow = merge ? merge.endRow : r;
                    const cellEndCol = merge ? merge.endCol : c;
                    const isActive = activeCell.row === r && activeCell.col === c;
                    const inSelection =
                      cellEndRow >= normSel.startRow &&
                      r <= normSel.endRow &&
                      cellEndCol >= normSel.startCol &&
                      c <= normSel.endCol;
                    const inFillTarget = fillTarget && isCellInRange(r, c, fillTarget) && !inSelection;

                    const selEdgeShadows: string[] = [];
                    if (inSelection && (!isActive || !isMultiCellSelection)) {
                      if (!isActive) {
                        // Semi-transparent sky tint stays clearly visible over any cell background
                        selEdgeShadows.push('inset 0 0 0 9999px rgba(14, 165, 233, 0.22)');
                      }
                    }
                    if (inSelection && isMultiCellSelection) {
                      if (r <= normSel.startRow) selEdgeShadows.push('inset 0 2px 0 0 #0284C7');
                      if (cellEndRow >= normSel.endRow) selEdgeShadows.push('inset 0 -2px 0 0 #0284C7');
                      if (c <= normSel.startCol) selEdgeShadows.push('inset 2px 0 0 0 #0284C7');
                      if (cellEndCol >= normSel.endCol) selEdgeShadows.push('inset -2px 0 0 0 #0284C7');
                    }

                    // Precedent highlight check
                    const precIdx = precedentRanges.findIndex(
                      (pr) => r >= pr.startRow && r <= pr.endRow && c >= pr.startCol && c <= pr.endCol
                    );
                    const precColor = precIdx >= 0 ? PRECEDENT_COLORS[precIdx % PRECEDENT_COLORS.length] : null;

                    // Conditional formatting check
                    let condBg: string | undefined;
                    let condText: string | undefined;
                    let condBold = false;
                    for (const rule of sheet.conditionalRules) {
                      if (isCellInRange(r, c, rule.range)) {
                        const dupSet = duplicateSetsByRule[rule.id] || new Set<string>();
                        if (evaluateConditionalRule(rule, ev?.value ?? null, ev?.formatted ?? '', dupSet)) {
                          condBg = rule.backgroundColor;
                          condText = rule.textColor;
                          condBold = !!rule.bold;
                        }
                      }
                    }

                    const st = cell?.style || {};
                    const isNumeric = typeof ev?.value === 'number';
                    const align = st.horizontalAlign || (isNumeric ? 'right' : 'left');
                    const vAlign = st.verticalAlign || 'middle';

                    const displayVal = showFormulas && raw.startsWith('=') ? raw : ev?.formatted ?? '';

                    // Sticky frozen pane positioning
                    const isFrozenCol = c < sheet.freezePane.cols;
                    const stickyStyle: React.CSSProperties = {};
                    if (isFrozenRow && isFrozenCol) {
                      stickyStyle.position = 'sticky';
                      stickyStyle.top = rowPositions[r];
                      stickyStyle.left = colPositions[c];
                      stickyStyle.zIndex = 24;
                    } else if (isFrozenRow) {
                      stickyStyle.position = 'sticky';
                      stickyStyle.top = rowPositions[r];
                      stickyStyle.zIndex = 18;
                    } else if (isFrozenCol) {
                      stickyStyle.position = 'sticky';
                      stickyStyle.left = colPositions[c];
                      stickyStyle.zIndex = 14;
                    }

                    const hasAutoFilterBtn =
                      sheet.autoFilter?.enabled &&
                      sheet.autoFilter.headerRow === r &&
                      c >= sheet.autoFilter.startCol &&
                      c <= sheet.autoFilter.endCol;

                    const isColFiltered =
                      hasAutoFilterBtn &&
                      (!!sheet.autoFilter?.columnFilters[c] ||
                        !!sheet.autoFilter?.advancedFilters?.[c]);

                    const isBottomRightSelCell =
                      r <= normSel.endRow &&
                      cellEndRow >= normSel.endRow &&
                      c <= normSel.endCol &&
                      cellEndCol >= normSel.endCol &&
                      !isEditing;

                    return (
                      <td
                        key={c}
                        rowSpan={merge ? merge.endRow - merge.startRow + 1 : 1}
                        colSpan={merge ? merge.endCol - merge.startCol + 1 : 1}
                        onMouseDown={(e) => handleCellMouseDown(e, r, c)}
                        onMouseEnter={() => handleCellMouseEnter(r, c)}
                        onDoubleClick={() => {
                          onStartEdit();
                        }}
                        onContextMenu={(e) => {
                          e.preventDefault();
                          if (!isCellInRange(r, c, normSel)) {
                            onSelectRange(
                              { startRow: r, startCol: c, endRow: r, endCol: c },
                              { row: r, col: c }
                            );
                          }
                          onContextMenu(e.clientX, e.clientY, r, c);
                        }}
                        style={{
                          ...stickyStyle,
                          backgroundColor: condBg || st.backgroundColor || '#FFFFFF',
                          boxShadow:
                            selEdgeShadows.length > 0 ? selEdgeShadows.join(', ') : undefined,
                          color: ev?.error ? '#DC2626' : condText || st.color || '#0F172A',
                          fontFamily: st.fontFamily || 'inherit',
                          fontSize: st.fontSize ? `${st.fontSize}px` : '12px',
                          fontWeight: condBold || st.bold ? 600 : 400,
                          fontStyle: st.italic ? 'italic' : 'normal',
                          textDecoration: [
                            st.underline ? 'underline' : '',
                            st.strikethrough ? 'line-through' : '',
                          ]
                            .filter(Boolean)
                            .join(' ') || undefined,
                          textAlign: align,
                          verticalAlign: vAlign,
                          borderTop: st.borders?.top,
                          borderRight:
                            st.borders?.right ||
                            (c === sheet.freezePane.cols - 1
                              ? '2px solid #38BDF8'
                              : sheet.showGridlines
                              ? '1px solid #E2E8F0'
                              : '1px solid transparent'),
                          borderBottom:
                            st.borders?.bottom ||
                            (r === sheet.freezePane.rows - 1
                              ? '2px solid #38BDF8'
                              : sheet.showGridlines
                              ? '1px solid #E2E8F0'
                              : '1px solid transparent'),
                          borderLeft: st.borders?.left,
                          outline: isActive
                            ? '2px solid #0284C7'
                            : precColor
                            ? `2px dashed ${precColor}`
                            : inFillTarget
                            ? '1px dashed #0EA5E9'
                            : undefined,
                          outlineOffset: isActive ? '-2px' : '-1px',
                        }}
                        className={`relative px-1.5 py-0.5 ${
                          isNumeric ? 'tabular-nums' : ''
                        } ${st.wrapText ? 'whitespace-normal break-words' : 'whitespace-nowrap overflow-hidden text-ellipsis'}`}
                      >
                        {/* Active In-Cell Editor */}
                        {isActive && isEditing ? (
                          <input
                            ref={editorRef}
                            type="text"
                            value={editValue}
                            onChange={(e) => onChangeEditValue(e.target.value)}
                            onMouseDown={(e) => e.stopPropagation()}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') {
                                e.preventDefault();
                                onCommitEdit(e.shiftKey ? 'up' : 'down');
                              } else if (e.key === 'Tab') {
                                e.preventDefault();
                                onCommitEdit(e.shiftKey ? 'left' : 'right');
                              } else if (e.key === 'Escape') {
                                e.preventDefault();
                                onCancelEdit();
                              }
                            }}
                            className="font-mono-grid absolute inset-0 z-30 h-full w-full bg-white px-1.5 text-xs text-slate-900 outline-none ring-2 ring-sky-500"
                          />
                        ) : (
                          <div className="flex h-full w-full items-center justify-between gap-1 overflow-hidden">
                            {(() => {
                              const safeHref = cell?.hyperlink
                                ? sanitizeHyperlink(cell.hyperlink)
                                : undefined;
                              return safeHref ? (
                                <a
                                  href={safeHref}
                                  target="_blank"
                                  rel="noopener noreferrer"
                                  onClick={(e) => e.stopPropagation()}
                                  className="truncate text-sky-600 underline hover:text-sky-800"
                                >
                                  {displayVal}
                                </a>
                              ) : (
                                <span
                                  className={`min-w-0 flex-1 ${
                                    st.wrapText ? 'whitespace-normal' : 'truncate'
                                  }`}
                                >
                                  {displayVal}
                                </span>
                              );
                            })()}

                            {/* Data Validation Dropdown Trigger */}
                            {isActive && cell?.validation?.type === 'list' && cell.validation.options && (
                              <button
                                type="button"
                                onMouseDown={(e) => {
                                  e.stopPropagation();
                                  const rect = e.currentTarget.getBoundingClientRect();
                                  setValidationMenuCell(
                                    validationMenuCell?.row === r && validationMenuCell?.col === c
                                      ? null
                                      : {
                                          row: r,
                                          col: c,
                                          left: Math.max(8, Math.min(rect.right - 176, window.innerWidth - 184)),
                                          top: Math.max(8, Math.min(rect.bottom + 2, window.innerHeight - 200)),
                                          width: 176,
                                        }
                                  );
                                }}
                                onClick={(e) => e.stopPropagation()}
                                onDoubleClick={(e) => e.stopPropagation()}
                                className="ml-0.5 shrink-0 rounded bg-sky-100 p-0.5 text-sky-700 hover:bg-sky-200"
                              >
                                <ChevronDown className="h-3 w-3" />
                              </button>
                            )}

                            {/* AutoFilter Dropdown Trigger */}
                            {hasAutoFilterBtn && (
                              <button
                                type="button"
                                onMouseDown={(e) => {
                                  e.stopPropagation();
                                  openFilterForCol(c, e.currentTarget);
                                }}
                                onClick={(e) => e.stopPropagation()}
                                onDoubleClick={(e) => e.stopPropagation()}
                                title="Filtrar e classificar coluna"
                                className={`ml-0.5 shrink-0 rounded p-0.5 transition-colors ${
                                  isColFiltered
                                    ? 'bg-sky-600 text-white'
                                    : 'bg-white/70 text-sky-700 hover:bg-sky-200'
                                }`}
                              >
                                <Filter className="h-2.5 w-2.5" />
                              </button>
                            )}
                          </div>
                        )}

                        {/* Comment Triangle Indicator */}
                        {cell?.comment && (
                          <div
                            onMouseEnter={(e) =>
                              setHoveredComment({
                                text: cell.comment!,
                                x: e.clientX + 10,
                                y: e.clientY + 10,
                              })
                            }
                            onMouseLeave={() => setHoveredComment(null)}
                            className="absolute top-0 right-0 h-0 w-0 border-t-[7px] border-l-[7px] border-t-sky-500 border-l-transparent"
                          />
                        )}

                        {/* Fill Handle (Alça de Preenchimento) */}
                        {isBottomRightSelCell && !sheet.protected && (
                          <div
                            onMouseDown={(e) => {
                              e.stopPropagation();
                              e.preventDefault();
                              setIsDraggingFill(true);
                            }}
                            title="Arraste para preencher células adjacentes"
                            className="absolute -right-[3px] -bottom-[3px] z-30 h-2 w-2 cursor-crosshair border border-white bg-sky-600"
                          />
                        )}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>

        {/* Embedded Floating Charts */}
        {sheet.charts.map((chart) => (
          <FloatingChart
            key={chart.id}
            chart={chart}
            sheet={sheet}
            evaluatedMap={evaluatedMap}
            isSelected={selectedChartId === chart.id}
            onSelect={() => onSelectChart(chart.id)}
            onUpdate={onUpdateChart}
            onDelete={() => onDeleteChart(chart.id)}
          />
        ))}
      </div>

      {/* Fixed Data Validation Dropdown Menu (Outside table overflow) */}
      {validationMenuCell &&
        sheet.cells[cellKey(validationMenuCell.row, validationMenuCell.col)]?.validation
          ?.options && (
          <div
            ref={validationPopoverRef}
            style={{
              left: validationMenuCell.left,
              top: validationMenuCell.top,
              width: validationMenuCell.width,
            }}
            onMouseDown={(e) => e.stopPropagation()}
            className="fixed z-50 max-h-48 overflow-y-auto rounded-lg border border-sky-200 bg-white py-1 shadow-xl"
          >
            {sheet.cells[
              cellKey(validationMenuCell.row, validationMenuCell.col)
            ]!.validation!.options!.map((opt) => {
              const curRaw =
                sheet.cells[cellKey(validationMenuCell.row, validationMenuCell.col)]?.raw ?? '';
              return (
                <button
                  key={opt}
                  type="button"
                  onClick={() => {
                    onSetCellValueDirect(validationMenuCell.row, validationMenuCell.col, opt);
                    setValidationMenuCell(null);
                  }}
                  className={`block w-full px-3 py-1.5 text-left text-xs transition-colors hover:bg-sky-50 ${
                    curRaw === opt ? 'bg-sky-50 font-semibold text-sky-800' : 'text-slate-700'
                  }`}
                >
                  {opt}
                </button>
              );
            })}
          </div>
        )}

      {/* Fixed AutoFilter Popover (Outside table overflow) */}
      {filterPopover && sheet.autoFilter?.enabled && (
        <div
          ref={filterPopoverRef}
          style={{ left: filterPopover.left, top: filterPopover.top }}
          onMouseDown={(e) => e.stopPropagation()}
          className="fixed z-50 w-64 rounded-xl border border-sky-200 bg-white p-3 text-left shadow-xl"
        >
          <div className="mb-2 flex flex-col gap-1 border-b border-slate-100 pb-2">
            <button
              type="button"
              onClick={() => {
                onSortColumn(filterPopover.col, 'asc');
                setFilterPopover(null);
              }}
              className="flex items-center gap-2 rounded-md px-2 py-1.5 text-xs font-medium text-slate-700 hover:bg-sky-50 hover:text-sky-800"
            >
              <ArrowDownAZ className="h-3.5 w-3.5 text-sky-600" />
              Classificar de A a Z
            </button>
            <button
              type="button"
              onClick={() => {
                onSortColumn(filterPopover.col, 'desc');
                setFilterPopover(null);
              }}
              className="flex items-center gap-2 rounded-md px-2 py-1.5 text-xs font-medium text-slate-700 hover:bg-sky-50 hover:text-sky-800"
            >
              <ArrowUpZA className="h-3.5 w-3.5 text-sky-600" />
              Classificar de Z a A
            </button>
          </div>

          <div className="mb-2.5 grid grid-cols-2 rounded-lg bg-slate-100 p-0.5 text-[11px] font-semibold">
            <button
              type="button"
              onClick={() => setFilterTab('values')}
              className={`rounded-md py-1 transition-colors ${
                filterTab === 'values'
                  ? 'bg-white text-sky-700 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Valores
            </button>
            <button
              type="button"
              onClick={() => setFilterTab('condition')}
              className={`rounded-md py-1 transition-colors ${
                filterTab === 'condition'
                  ? 'bg-white text-sky-700 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Condição
            </button>
          </div>

          {filterTab === 'values' ? (
            <>
              <div className="relative mb-2">
                <Search className="absolute top-2 left-2 h-3.5 w-3.5 text-slate-400" />
                <input
                  type="text"
                  value={filterSearch}
                  onChange={(e) => setFilterSearch(e.target.value)}
                  placeholder="Pesquisar valores..."
                  className="w-full rounded-md border border-slate-200 py-1 pr-2 pl-7 text-xs outline-none focus:border-sky-400"
                />
              </div>

              <div className="mb-2 flex items-center justify-between text-[11px]">
                <button
                  type="button"
                  onClick={() => setFilterTempSelected(new Set(filterUniqueValues))}
                  className="font-medium text-sky-600 hover:underline"
                >
                  Selecionar Tudo
                </button>
                <button
                  type="button"
                  onClick={() => setFilterTempSelected(new Set())}
                  className="font-medium text-slate-500 hover:underline"
                >
                  Desmarcar Tudo
                </button>
              </div>

              <div className="max-h-40 space-y-1 overflow-y-auto border-y border-slate-100 py-1.5">
                {filterUniqueValues
                  .filter((v) => v.toLowerCase().includes(filterSearch.toLowerCase()))
                  .map((val) => {
                    const checked = filterTempSelected.has(val);
                    return (
                      <label
                        key={val}
                        className="flex cursor-pointer items-center gap-2 rounded px-1.5 py-1 text-xs text-slate-700 hover:bg-slate-50"
                      >
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => {
                            const next = new Set(filterTempSelected);
                            if (checked) next.delete(val);
                            else next.add(val);
                            setFilterTempSelected(next);
                          }}
                          className="rounded accent-sky-600"
                        />
                        <span className="truncate">{val || '(Vazias)'}</span>
                      </label>
                    );
                  })}
              </div>

              <div className="mt-2.5 flex items-center justify-end gap-2">
                <button
                  type="button"
                  onClick={() => {
                    onUpdateColumnFilter(filterPopover.col, null);
                    onUpdateAdvancedFilter?.(filterPopover.col, null);
                    setFilterPopover(null);
                  }}
                  className="rounded-md px-2.5 py-1 text-xs font-medium text-slate-600 hover:bg-slate-100"
                >
                  Limpar
                </button>
                <button
                  type="button"
                  onClick={() => {
                    if (filterTempSelected.size === filterUniqueValues.length) {
                      onUpdateColumnFilter(filterPopover.col, null);
                    } else {
                      onUpdateColumnFilter(filterPopover.col, Array.from(filterTempSelected));
                    }
                    setFilterPopover(null);
                  }}
                  className="rounded-md bg-sky-600 px-3 py-1 text-xs font-medium text-white hover:bg-sky-700"
                >
                  Aplicar
                </button>
              </div>
            </>
          ) : (
            <div className="space-y-2.5 text-xs">
              <div>
                <label className="mb-1 block text-[11px] font-medium text-slate-600">
                  Regra de Filtro:
                </label>
                <select
                  value={filterCondOp}
                  onChange={(e) => setFilterCondOp(e.target.value as AdvancedFilterOperator)}
                  className="w-full rounded-md border border-slate-200 bg-white px-2 py-1.5 text-xs outline-none focus:border-sky-400"
                >
                  <option value="contains">Texto contém</option>
                  <option value="notContains">Texto não contém</option>
                  <option value="equals">É igual a</option>
                  <option value="startsWith">Começa com</option>
                  <option value="greaterThan">Maior que (&gt;)</option>
                  <option value="greaterOrEqual">Maior ou igual (&gt;=)</option>
                  <option value="lessThan">Menor que (&lt;)</option>
                  <option value="lessOrEqual">Menor ou igual (&lt;=)</option>
                  <option value="between">Está entre</option>
                  <option value="nonEmpty">Célula não vazia</option>
                  <option value="empty">Célula vazia</option>
                </select>
              </div>

              {filterCondOp !== 'empty' && filterCondOp !== 'nonEmpty' && (
                <div>
                  <label className="mb-1 block text-[11px] font-medium text-slate-600">
                    {filterCondOp === 'between' ? 'Valor Mínimo:' : 'Valor / Critério:'}
                  </label>
                  <input
                    type="text"
                    value={filterCondVal}
                    onChange={(e) => setFilterCondVal(e.target.value)}
                    placeholder={
                      filterCondOp === 'greaterThan' ||
                      filterCondOp === 'lessThan' ||
                      filterCondOp === 'between'
                        ? 'Ex: 100'
                        : 'Digite o critério...'
                    }
                    className="w-full rounded-md border border-slate-200 px-2.5 py-1.5 text-xs outline-none focus:border-sky-400"
                  />
                </div>
              )}

              {filterCondOp === 'between' && (
                <div>
                  <label className="mb-1 block text-[11px] font-medium text-slate-600">
                    Valor Máximo:
                  </label>
                  <input
                    type="text"
                    value={filterCondVal2}
                    onChange={(e) => setFilterCondVal2(e.target.value)}
                    placeholder="Ex: 500"
                    className="w-full rounded-md border border-slate-200 px-2.5 py-1.5 text-xs outline-none focus:border-sky-400"
                  />
                </div>
              )}

              <div className="mt-2 flex items-center justify-end gap-2 pt-1">
                <button
                  type="button"
                  onClick={() => {
                    onUpdateAdvancedFilter?.(filterPopover.col, null);
                    setFilterPopover(null);
                  }}
                  className="rounded-md px-2.5 py-1 text-xs font-medium text-slate-600 hover:bg-slate-100"
                >
                  Limpar
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const needsVal = filterCondOp !== 'empty' && filterCondOp !== 'nonEmpty';
                    if (needsVal && filterCondVal.trim() === '') {
                      onUpdateAdvancedFilter?.(filterPopover.col, null);
                    } else {
                      onUpdateAdvancedFilter?.(filterPopover.col, {
                        operator: filterCondOp,
                        value: filterCondVal,
                        value2: filterCondOp === 'between' ? filterCondVal2 : undefined,
                      });
                    }
                    setFilterPopover(null);
                  }}
                  className="rounded-md bg-sky-600 px-3 py-1 text-xs font-medium text-white hover:bg-sky-700"
                >
                  Aplicar
                </button>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Comment Hover Tooltip */}
      {hoveredComment && (
        <div
          style={{ left: hoveredComment.x, top: hoveredComment.y }}
          className="pointer-events-none fixed z-50 max-w-xs rounded-lg border border-sky-200 bg-sky-50 px-3 py-2 text-xs text-sky-950 shadow-lg"
        >
          <p className="mb-0.5 text-[10px] font-semibold text-sky-700">Nota da célula</p>
          <p>{hoveredComment.text}</p>
        </div>
      )}
    </div>
  );
};
