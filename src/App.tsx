import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { RefreshCw, TableProperties } from 'lucide-react';
import { AIAgentPanel, AIAgentResponse } from './components/AIAgentPanel';
import { ContextMenu } from './components/ContextMenu';
import { FormulaBar } from './components/FormulaBar';
import {
  ConditionalFormattingModal,
  ConfirmActionModal,
  DataValidationModal,
  FileBackstageModal,
  FindReplaceModal,
  InsertFunctionModal,
  PivotTableModal,
  SheetStatsModal,
  SimplePromptModal,
  VersionHistoryModal,
} from './components/Modals';
import { Ribbon } from './components/Ribbon';
import { SheetTabsBar } from './components/SheetTabsBar';
import { SpreadsheetGrid } from './components/SpreadsheetGrid';
import {
  createBlankWorkbook,
  createFinanceWorkbook,
  createInventoryWorkbook,
} from './data/templates';
import { evaluateWorkbook } from './engine/formulaEngine';
import {
  CellData,
  CellMap,
  CellStyle,
  ChartConfig,
  ChartType,
  ConditionalRule,
  DataValidation,
  PivotAggregation,
  RibbonTab,
  SelectionRange,
  Sheet,
  Workbook,
} from './types/spreadsheet';
import {
  addressToCoords,
  adjustFormulaReferences,
  cellKey,
  colIndexToLetter,
  coordsToAddress,
  findMergeForCell,
  letterToColIndex,
  normalizeRange,
  parseA1Range,
  parseCellKey,
  rangeToA1,
} from './utils/cellCoords';
import {
  ClipboardData,
  applyStructuralEditToWorkbook,
  buildClipboardFromSelection,
  buildPivotSheetContent,
  computeFilteredOutRows,
  getCtrlJumpTarget,
  getDataRegionBounds,
  makeUniqueSheetName,
  moveSheetInWorkbook,
  pasteClipboardIntoSheet,
  refreshPivotSheetInWorkbook,
  renameSheetInWorkbook,
} from './utils/sheetOperations';
import {
  WorkbookVersionSnapshot,
  defaultWorkbookRepository,
  downloadWorkbookBackupJson,
  importWorkbookBackupFile,
  loadLocalStorageWorkbookSync,
} from './utils/workbookStorage';
import { exportWorkbookToXlsx, importFileToWorkbook, sanitizeHyperlink } from './utils/xlsxIO';

const INITIAL_LOCAL_LOAD = loadLocalStorageWorkbookSync();

function loadInitialWorkbook(): Workbook {
  if (INITIAL_LOCAL_LOAD) {
    return INITIAL_LOCAL_LOAD.workbook;
  }
  return createInventoryWorkbook();
}

export function App() {
  const [docState, setDocState] = useState<{
    past: Workbook[];
    present: Workbook;
    future: Workbook[];
  }>(() => ({
    past: [],
    present: loadInitialWorkbook(),
    future: [],
  }));

  const workbook = docState.present;
  const history = { past: docState.past, future: docState.future };

  const setWorkbook = useCallback((updater: React.SetStateAction<Workbook>) => {
    setDocState((prev) => ({
      ...prev,
      present: typeof updater === 'function' ? updater(prev.present) : updater,
    }));
  }, []);

  const [activeTab, setActiveTab] = useState<RibbonTab>('inicio');
  const [selection, setSelection] = useState<SelectionRange>({
    startRow: 0,
    startCol: 0,
    endRow: 0,
    endCol: 0,
  });
  const [activeCell, setActiveCell] = useState<{ row: number; col: number }>({ row: 0, col: 0 });
  const [isEditing, setIsEditing] = useState(false);
  const [editValue, setEditValue] = useState('');

  const [showFormulaBar, setShowFormulaBar] = useState(true);
  const [showFormulas, setShowFormulas] = useState(false);
  const [tracePrecedents, setTracePrecedents] = useState(false);
  const [zoom, setZoom] = useState(100);
  const [selectedChartId, setSelectedChartId] = useState<string | null>(null);

  const [clipboard, setClipboard] = useState<ClipboardData | null>(null);
  const [formatPainterStyle, setFormatPainterStyle] = useState<CellStyle | null>(null);
  const [toast, setToast] = useState<string | null>(null);

  const [contextMenu, setContextMenu] = useState<{
    x: number;
    y: number;
    row: number;
    col: number;
  } | null>(null);

  // Modals
  const [showFileBackstage, setShowFileBackstage] = useState(false);
  const [showFindReplace, setShowFindReplace] = useState(false);
  const [functionModalCat, setFunctionModalCat] = useState<string | null | undefined>(undefined);
  const [showConditionalModal, setShowConditionalModal] = useState(false);
  const [showValidationModal, setShowValidationModal] = useState(false);
  const [showPivotModal, setShowPivotModal] = useState(false);
  const [showCommentModal, setShowCommentModal] = useState(false);
  const [showHyperlinkModal, setShowHyperlinkModal] = useState(false);
  const [showTextToColsModal, setShowTextToColsModal] = useState(false);
  const [showStatsModal, setShowStatsModal] = useState(false);
  const [showAiPanel, setShowAiPanel] = useState(false);
  const [showVersionHistory, setShowVersionHistory] = useState(false);
  const [versionSnapshots, setVersionSnapshots] = useState<WorkbookVersionSnapshot[]>([]);
  const [pendingDeleteSheetId, setPendingDeleteSheetId] = useState<string | null>(null);

  const [savedAtLabel, setSavedAtLabel] = useState<string | undefined>(
    () => INITIAL_LOCAL_LOAD?.workbook.lastSavedAt
  );
  const [storageBackend, setStorageBackend] = useState<string>('IndexedDB');
  const [storageError, setStorageError] = useState<string | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const backupInputRef = useRef<HTMLInputElement>(null);
  const hasUserEditedRef = useRef(false);
  const warnedMirrorQuotaRef = useRef(false);
  const latestWorkbookRef = useRef(workbook);
  latestWorkbookRef.current = workbook;

  const showToast = useCallback((msg: string) => {
    setToast(msg);
    setTimeout(() => setToast((cur) => (cur === msg ? null : cur)), 2600);
  }, []);

  const refreshVersions = useCallback(async () => {
    const list = await defaultWorkbookRepository.listVersions();
    setVersionSnapshots(list);
  }, []);

  const persistWorkbookNow = useCallback(
    async (
      targetWorkbook: Workbook,
      options?: { showSuccessToast?: boolean; snapshotReason?: string; forceSnapshot?: boolean }
    ) => {
      const res = await defaultWorkbookRepository.saveWorkbook(targetWorkbook);
      setStorageBackend(
        res.backend === 'indexeddb'
          ? 'IndexedDB'
          : res.backend === 'localstorage'
          ? 'localStorage'
          : 'Memória'
      );

      if (!res.ok) {
        const errMsg = res.error || 'Falha ao salvar alterações localmente.';
        setStorageError(errMsg);
        showToast(errMsg);
        return res;
      }

      setSavedAtLabel(res.savedAtLabel);
      setStorageError(res.warning || null);

      if (res.warning && (!warnedMirrorQuotaRef.current || options?.showSuccessToast)) {
        warnedMirrorQuotaRef.current = true;
        showToast(res.warning);
      } else if (options?.showSuccessToast) {
        showToast(`Planilha salva (${res.backend === 'indexeddb' ? 'IndexedDB' : 'local'})`);
      }

      if (options?.snapshotReason) {
        await defaultWorkbookRepository.createVersionSnapshot(
          targetWorkbook,
          options.snapshotReason,
          { force: options.forceSnapshot }
        );
        await refreshVersions();
      }
      return res;
    },
    [refreshVersions, showToast]
  );

  // Hydrate from IndexedDB on startup (recovers larger workbooks & migrates legacy localStorage)
  useEffect(() => {
    let active = true;
    (async () => {
      const hydrated = await defaultWorkbookRepository.hydrateStartup(INITIAL_LOCAL_LOAD);
      if (!active || !hydrated) return;
      setStorageBackend(
        hydrated.source === 'indexeddb'
          ? 'IndexedDB'
          : hydrated.source === 'localstorage'
          ? 'localStorage'
          : 'Memória'
      );
      if (
        hydrated.source === 'indexeddb' &&
        !hasUserEditedRef.current &&
        hydrated.updatedAt > (INITIAL_LOCAL_LOAD?.updatedAt ?? 0)
      ) {
        setDocState({ past: [], present: hydrated.workbook, future: [] });
        setSavedAtLabel(hydrated.workbook.lastSavedAt);
        showToast('Pasta de trabalho recuperada do IndexedDB');
      }
      await refreshVersions();
    })();
    return () => {
      active = false;
    };
  }, [refreshVersions, showToast]);

  const activeSheet = useMemo(
    () => workbook.sheets.find((s) => s.id === workbook.activeSheetId) || workbook.sheets[0],
    [workbook]
  );

  // Evaluate all formulas across workbook
  const evaluated = useMemo(() => evaluateWorkbook(workbook), [workbook]);
  const activeEvaluatedMap = evaluated[activeSheet.id] || {};

  const hiddenRowSet = useMemo(() => new Set(activeSheet.hiddenRows), [activeSheet.hiddenRows]);
  const hiddenColSet = useMemo(() => new Set(activeSheet.hiddenCols), [activeSheet.hiddenCols]);
  const filteredOutRows = useMemo(
    () => computeFilteredOutRows(activeSheet, activeEvaluatedMap),
    [activeSheet, activeEvaluatedMap]
  );

  // Debounced auto-save to IndexedDB + localStorage mirror
  useEffect(() => {
    const timer = setTimeout(() => {
      void persistWorkbookNow(workbook, { showSuccessToast: false });
    }, 600);
    return () => clearTimeout(timer);
  }, [workbook, persistWorkbookNow]);

  // Periodic automatic recovery version snapshot every 3 minutes when changes exist
  useEffect(() => {
    const interval = setInterval(() => {
      if (!hasUserEditedRef.current) return;
      void defaultWorkbookRepository
        .createVersionSnapshot(latestWorkbookRef.current, 'Salvamento automático', {
          minAutoIntervalMs: 120_000,
        })
        .then((snap) => {
          if (snap) void refreshVersions();
        });
    }, 180_000);
    return () => clearInterval(interval);
  }, [refreshVersions]);

  // Sync formula bar value when active cell changes (if not editing)
  useEffect(() => {
    if (!isEditing) {
      const cell = activeSheet.cells[cellKey(activeCell.row, activeCell.col)];
      setEditValue(cell?.raw ?? '');
    }
  }, [activeCell, activeSheet, isEditing]);

  // Atomic Mutator with Undo history
  const commitWorkbookChange = useCallback((updater: (prev: Workbook) => Workbook) => {
    hasUserEditedRef.current = true;
    setDocState((prev) => {
      const next = updater(prev.present);
      if (next === prev.present) return prev;
      return {
        past: [...prev.past.slice(-39), prev.present],
        present: next,
        future: [],
      };
    });
  }, []);

  const updateActiveSheet = useCallback(
    (updater: (sheet: Sheet) => Sheet, recordHistory = true) => {
      const apply = (prev: Workbook): Workbook => ({
        ...prev,
        sheets: prev.sheets.map((s) => (s.id === prev.activeSheetId ? updater(s) : s)),
      });
      if (recordHistory) {
        commitWorkbookChange(apply);
      } else {
        setWorkbook(apply);
      }
    },
    [commitWorkbookChange, setWorkbook]
  );

  const clampSelectionToSheet = useCallback((sheet: Sheet) => {
    setActiveCell((prev) => ({
      row: Math.max(0, Math.min(sheet.rowCount - 1, prev.row)),
      col: Math.max(0, Math.min(sheet.colCount - 1, prev.col)),
    }));
    setSelection((prev) => ({
      startRow: Math.max(0, Math.min(sheet.rowCount - 1, prev.startRow)),
      startCol: Math.max(0, Math.min(sheet.colCount - 1, prev.startCol)),
      endRow: Math.max(0, Math.min(sheet.rowCount - 1, prev.endRow)),
      endCol: Math.max(0, Math.min(sheet.colCount - 1, prev.endCol)),
    }));
  }, []);

  const handleUndo = useCallback(() => {
    setIsEditing(false);
    setDocState((prev) => {
      if (prev.past.length === 0) return prev;
      const previous = prev.past[prev.past.length - 1];
      const restoredSheet =
        previous.sheets.find((s) => s.id === previous.activeSheetId) || previous.sheets[0];
      if (restoredSheet) {
        queueMicrotask(() => clampSelectionToSheet(restoredSheet));
      }
      return {
        past: prev.past.slice(0, -1),
        present: previous,
        future: [prev.present, ...prev.future],
      };
    });
  }, [clampSelectionToSheet]);

  const handleRedo = useCallback(() => {
    setIsEditing(false);
    setDocState((prev) => {
      if (prev.future.length === 0) return prev;
      const next = prev.future[0];
      const restoredSheet =
        next.sheets.find((s) => s.id === next.activeSheetId) || next.sheets[0];
      if (restoredSheet) {
        queueMicrotask(() => clampSelectionToSheet(restoredSheet));
      }
      return {
        past: [...prev.past, prev.present],
        present: next,
        future: prev.future.slice(1),
      };
    });
  }, [clampSelectionToSheet]);

  const checkProtected = useCallback(() => {
    if (activeSheet.protected) {
      showToast('Planilha protegida. Desproteja na aba Revisão para editar.');
      return true;
    }
    return false;
  }, [activeSheet.protected, showToast]);

  // Selection & Edit Handlers
  const handleSelectRange = (range: SelectionRange, active?: { row: number; col: number }) => {
    setSelection(range);
    if (active) setActiveCell(active);
  };

  const handleStartEdit = useCallback(
    (initialValue?: string) => {
      if (checkProtected()) return;
      const currentRaw = activeSheet.cells[cellKey(activeCell.row, activeCell.col)]?.raw ?? '';
      setEditValue(initialValue !== undefined ? initialValue : currentRaw);
      setIsEditing(true);
    },
    [activeSheet, activeCell, checkProtected]
  );

  const stepVisibleIndex = useCallback(
    (
      start: number,
      delta: number,
      maxIdx: number,
      isSkipped: (idx: number) => boolean
    ): number => {
      if (delta === 0) return Math.max(0, Math.min(maxIdx, start));
      const dir = delta > 0 ? 1 : -1;
      const steps = Math.abs(delta);
      let cur = Math.max(0, Math.min(maxIdx, start));
      for (let s = 0; s < steps; s++) {
        let probe = cur + dir;
        while (probe >= 0 && probe <= maxIdx && isSkipped(probe)) {
          probe += dir;
        }
        if (probe >= 0 && probe <= maxIdx) {
          cur = probe;
        } else {
          break;
        }
      }
      return cur;
    },
    []
  );

  const moveSelection = useCallback(
    (dRow: number, dCol: number, extend = false) => {
      const origin = extend
        ? { row: selection.endRow, col: selection.endCol }
        : activeCell;
      const nr = stepVisibleIndex(
        origin.row,
        dRow,
        activeSheet.rowCount - 1,
        (r) => hiddenRowSet.has(r) || filteredOutRows.has(r)
      );
      const nc = stepVisibleIndex(
        origin.col,
        dCol,
        activeSheet.colCount - 1,
        (c) => hiddenColSet.has(c)
      );
      if (extend) {
        setSelection({
          startRow: activeCell.row,
          startCol: activeCell.col,
          endRow: nr,
          endCol: nc,
        });
      } else {
        setActiveCell({ row: nr, col: nc });
        setSelection({ startRow: nr, startCol: nc, endRow: nr, endCol: nc });
      }
    },
    [
      activeCell,
      selection.endRow,
      selection.endCol,
      activeSheet.rowCount,
      activeSheet.colCount,
      hiddenRowSet,
      hiddenColSet,
      filteredOutRows,
      stepVisibleIndex,
    ]
  );

  const jumpSelection = useCallback(
    (dRow: number, dCol: number, extend = false) => {
      const origin = extend
        ? { row: selection.endRow, col: selection.endCol }
        : activeCell;
      const target = getCtrlJumpTarget(activeSheet, origin, dRow, dCol);
      if (extend) {
        setSelection({
          startRow: activeCell.row,
          startCol: activeCell.col,
          endRow: target.row,
          endCol: target.col,
        });
      } else {
        setActiveCell(target);
        setSelection({
          startRow: target.row,
          startCol: target.col,
          endRow: target.row,
          endCol: target.col,
        });
      }
    },
    [activeSheet, activeCell, selection.endRow, selection.endCol]
  );

  const handleCommitEdit = useCallback(
    (moveDir: 'down' | 'right' | 'up' | 'left' | 'none' = 'down') => {
      if (!isEditing) return;
      const k = cellKey(activeCell.row, activeCell.col);
      const prevCell = activeSheet.cells[k];
      if ((prevCell?.raw ?? '') !== editValue) {
        updateActiveSheet((s) => {
          const nextCells = { ...s.cells };
          if (editValue === '' && !prevCell?.style && !prevCell?.comment && !prevCell?.validation) {
            delete nextCells[k];
          } else {
            nextCells[k] = { ...(prevCell || { raw: '' }), raw: editValue };
          }
          return { ...s, cells: nextCells };
        });
      }
      setIsEditing(false);
      if (moveDir === 'down') moveSelection(1, 0);
      else if (moveDir === 'up') moveSelection(-1, 0);
      else if (moveDir === 'right') moveSelection(0, 1);
      else if (moveDir === 'left') moveSelection(0, -1);
    },
    [isEditing, activeCell, activeSheet.cells, editValue, updateActiveSheet, moveSelection]
  );

  const handleCancelEdit = useCallback(() => {
    setIsEditing(false);
    const cell = activeSheet.cells[cellKey(activeCell.row, activeCell.col)];
    setEditValue(cell?.raw ?? '');
  }, [activeSheet, activeCell]);

  // Style Updates
  const activeCellStyle: CellStyle =
    activeSheet.cells[cellKey(activeCell.row, activeCell.col)]?.style || {};

  const handleUpdateStyle = useCallback(
    (patch: Partial<CellStyle>) => {
      if (checkProtected()) return;
      const norm = normalizeRange(selection);
      updateActiveSheet((s) => {
        const nextCells = { ...s.cells };
        for (let r = norm.startRow; r <= norm.endRow; r++) {
          for (let c = norm.startCol; c <= norm.endCol; c++) {
            const k = cellKey(r, c);
            const cur = nextCells[k] || { raw: '' };
            nextCells[k] = {
              ...cur,
              style: { ...(cur.style || {}), ...patch },
            };
          }
        }
        return { ...s, cells: nextCells };
      });
    },
    [selection, updateActiveSheet, checkProtected]
  );

  const handleApplyBorder = (preset: 'all' | 'outer' | 'bottom' | 'top' | 'none') => {
    if (checkProtected()) return;
    const norm = normalizeRange(selection);
    const line = '1px solid #0284C7';
    updateActiveSheet((s) => {
      const nextCells = { ...s.cells };
      for (let r = norm.startRow; r <= norm.endRow; r++) {
        for (let c = norm.startCol; c <= norm.endCol; c++) {
          const k = cellKey(r, c);
          const cur = nextCells[k] || { raw: '' };
          const curBorders = { ...(cur.style?.borders || {}) };
          if (preset === 'none') {
            nextCells[k] = { ...cur, style: { ...(cur.style || {}), borders: undefined } };
          } else if (preset === 'all') {
            nextCells[k] = {
              ...cur,
              style: {
                ...(cur.style || {}),
                borders: { top: line, right: line, bottom: line, left: line },
              },
            };
          } else if (preset === 'bottom') {
            nextCells[k] = {
              ...cur,
              style: { ...(cur.style || {}), borders: { ...curBorders, bottom: line } },
            };
          } else if (preset === 'top') {
            nextCells[k] = {
              ...cur,
              style: { ...(cur.style || {}), borders: { ...curBorders, top: line } },
            };
          } else if (preset === 'outer') {
            nextCells[k] = {
              ...cur,
              style: {
                ...(cur.style || {}),
                borders: {
                  top: r === norm.startRow ? line : curBorders.top,
                  bottom: r === norm.endRow ? line : curBorders.bottom,
                  left: c === norm.startCol ? line : curBorders.left,
                  right: c === norm.endCol ? line : curBorders.right,
                },
              },
            };
          }
        }
      }
      return { ...s, cells: nextCells };
    });
  };

  const handleToggleMerge = () => {
    if (checkProtected()) return;
    const norm = normalizeRange(selection);
    const existing = findMergeForCell(norm.startRow, norm.startCol, activeSheet.merges);
    updateActiveSheet((s) => {
      if (existing) {
        return { ...s, merges: s.merges.filter((m) => m !== existing) };
      }
      if (norm.startRow === norm.endRow && norm.startCol === norm.endCol) return s;
      // Remove overlapping merges
      const filtered = s.merges.filter(
        (m) =>
          m.endRow < norm.startRow ||
          m.startRow > norm.endRow ||
          m.endCol < norm.startCol ||
          m.startCol > norm.endCol
      );
      const nextCells = { ...s.cells };
      const topLeftKey = cellKey(norm.startRow, norm.startCol);
      const curTopLeft = nextCells[topLeftKey] || { raw: '' };
      nextCells[topLeftKey] = {
        ...curTopLeft,
        style: { ...(curTopLeft.style || {}), horizontalAlign: 'center', verticalAlign: 'middle' },
      };
      return {
        ...s,
        merges: [...filtered, norm],
        cells: nextCells,
      };
    });
  };

  const handleAdjustDecimals = (delta: number) => {
    if (checkProtected()) return;
    const curDec = activeCellStyle.decimals ?? 2;
    const nextDec = Math.max(0, Math.min(8, curDec + delta));
    handleUpdateStyle({
      decimals: nextDec,
      numberFormat:
        activeCellStyle.numberFormat === 'general' || !activeCellStyle.numberFormat
          ? 'number'
          : activeCellStyle.numberFormat,
    });
  };

  // Copy, Cut, Paste
  const handleCopy = useCallback(
    (isCut = false) => {
      if (isCut && checkProtected()) return;
      const { clipboard: nextClipboard, tsv } = buildClipboardFromSelection(
        activeSheet,
        selection,
        activeEvaluatedMap,
        isCut
      );
      setClipboard(nextClipboard);
      navigator.clipboard?.writeText(tsv).catch(() => {});
      showToast(isCut ? 'Recortado para área de transferência' : 'Copiado');
    },
    [selection, activeSheet, activeEvaluatedMap, checkProtected, showToast]
  );

  const handlePaste = useCallback(
    async (valuesOnly = false) => {
      if (checkProtected()) return;
      const destRow = activeCell.row;
      const destCol = activeCell.col;

      if (clipboard) {
        updateActiveSheet((s) =>
          pasteClipboardIntoSheet(
            s,
            clipboard,
            selection,
            activeEvaluatedMap,
            adjustFormulaReferences,
            valuesOnly
          )
        );
        if (clipboard.isCut) setClipboard(null);
        return;
      }

      // Fallback: paste from OS clipboard (Excel / Google Sheets TSV)
      try {
        const txt = await navigator.clipboard.readText();
        if (!txt) return;
        const lines = txt.split(/\r?\n/).filter((l, i, arr) => i < arr.length - 1 || l !== '');
        updateActiveSheet((s) => {
          const nextCells = { ...s.cells };
          let maxRow = s.rowCount;
          let maxCol = s.colCount;
          lines.forEach((line, rOff) => {
            line.split('\t').forEach((val, cOff) => {
              const tr = destRow + rOff;
              const tc = destCol + cOff;
              if (tr >= maxRow) maxRow = tr + 15;
              if (tc >= maxCol) maxCol = tc + 5;
              const k = cellKey(tr, tc);
              nextCells[k] = { ...(nextCells[k] || { raw: '' }), raw: val };
            });
          });
          return { ...s, rowCount: maxRow, colCount: maxCol, cells: nextCells };
        });
      } catch {
        // Clipboard permission denied
      }
    },
    [clipboard, activeCell, selection, updateActiveSheet, activeEvaluatedMap, checkProtected]
  );

  // Fill Handle / Fill Down
  const handleFillRange = (source: SelectionRange, target: SelectionRange) => {
    if (checkProtected()) return;
    const src = normalizeRange(source);
    const tgt = normalizeRange(target);

    updateActiveSheet((s) => {
      const nextCells = { ...s.cells };

      // Vertical fill
      if (tgt.endRow > src.endRow) {
        const srcHeight = src.endRow - src.startRow + 1;
        for (let c = src.startCol; c <= src.endCol; c++) {
          // Check numeric sequence if 2+ numeric rows selected
          let stepNum: number | null = null;
          if (srcHeight >= 2) {
            const v1 = Number(s.cells[cellKey(src.startRow, c)]?.raw);
            const v2 = Number(s.cells[cellKey(src.startRow + 1, c)]?.raw);
            if (!isNaN(v1) && !isNaN(v2) && s.cells[cellKey(src.startRow, c)]?.raw !== '') {
              stepNum = v2 - v1;
            }
          }

          for (let r = src.endRow + 1; r <= tgt.endRow; r++) {
            const srcRow = src.startRow + ((r - src.startRow) % srcHeight);
            const srcCell = s.cells[cellKey(srcRow, c)];
            const destK = cellKey(r, c);
            if (!srcCell) {
              delete nextCells[destK];
              continue;
            }
            let newRaw = srcCell.raw;
            if (srcCell.raw.startsWith('=')) {
              newRaw = adjustFormulaReferences(srcCell.raw, r - srcRow, 0);
            } else if (stepNum !== null) {
              const baseVal = Number(s.cells[cellKey(src.startRow, c)]?.raw);
              newRaw = String(baseVal + stepNum * (r - src.startRow));
            }
            nextCells[destK] = { ...structuredClone(srcCell), raw: newRaw };
          }
        }
      } else if (tgt.endCol > src.endCol) {
        // Horizontal fill
        const srcWidth = src.endCol - src.startCol + 1;
        for (let r = src.startRow; r <= src.endRow; r++) {
          for (let c = src.endCol + 1; c <= tgt.endCol; c++) {
            const srcCol = src.startCol + ((c - src.startCol) % srcWidth);
            const srcCell = s.cells[cellKey(r, srcCol)];
            const destK = cellKey(r, c);
            if (!srcCell) {
              delete nextCells[destK];
              continue;
            }
            const newRaw = srcCell.raw.startsWith('=')
              ? adjustFormulaReferences(srcCell.raw, 0, c - srcCol)
              : srcCell.raw;
            nextCells[destK] = { ...structuredClone(srcCell), raw: newRaw };
          }
        }
      }

      return { ...s, cells: nextCells };
    });
    setSelection(tgt);
  };

  // Clear Selection
  const handleClear = useCallback(
    (mode: 'all' | 'formats' | 'contents') => {
      if (checkProtected()) return;
      const norm = normalizeRange(selection);
      updateActiveSheet((s) => {
        const nextCells = { ...s.cells };
        for (let r = norm.startRow; r <= norm.endRow; r++) {
          for (let c = norm.startCol; c <= norm.endCol; c++) {
            const k = cellKey(r, c);
            const cur = nextCells[k];
            if (!cur) continue;
            if (mode === 'all') {
              delete nextCells[k];
            } else if (mode === 'formats') {
              nextCells[k] = { ...cur, style: undefined };
            } else {
              if (!cur.style && !cur.comment && !cur.validation) delete nextCells[k];
              else nextCells[k] = { ...cur, raw: '' };
            }
          }
        }
        return { ...s, cells: nextCells };
      });
    },
    [selection, updateActiveSheet, checkProtected]
  );

  // Insert / Delete Row & Column (adjusting formulas, merges, filters, conditional rules & frozen panes)
  const handleInsertRow = () => {
    if (checkProtected()) return;
    const atRow = normalizeRange(selection).startRow;
    commitWorkbookChange((w) =>
      applyStructuralEditToWorkbook(w, activeSheet.id, 'row', atRow, 1)
    );
    showToast(`Linha ${atRow + 1} inserida`);
  };

  const handleInsertCol = () => {
    if (checkProtected()) return;
    const atCol = normalizeRange(selection).startCol;
    commitWorkbookChange((w) =>
      applyStructuralEditToWorkbook(w, activeSheet.id, 'col', atCol, 1)
    );
    showToast(`Coluna ${colIndexToLetter(atCol)} inserida`);
  };

  const handleDeleteRow = () => {
    if (checkProtected()) return;
    const delRow = normalizeRange(selection).startRow;
    const nextMaxRow = Math.max(20, activeSheet.rowCount - 1) - 1;
    commitWorkbookChange((w) =>
      applyStructuralEditToWorkbook(w, activeSheet.id, 'row', delRow, -1)
    );
    const safeRow = Math.min(delRow, nextMaxRow);
    setActiveCell((prev) => ({ row: Math.min(prev.row, nextMaxRow), col: prev.col }));
    setSelection({
      startRow: safeRow,
      startCol: activeCell.col,
      endRow: safeRow,
      endCol: activeCell.col,
    });
    showToast(`Linha ${delRow + 1} excluída`);
  };

  const handleDeleteCol = () => {
    if (checkProtected()) return;
    const delCol = normalizeRange(selection).startCol;
    const nextMaxCol = Math.max(10, activeSheet.colCount - 1) - 1;
    commitWorkbookChange((w) =>
      applyStructuralEditToWorkbook(w, activeSheet.id, 'col', delCol, -1)
    );
    const safeCol = Math.min(delCol, nextMaxCol);
    setActiveCell((prev) => ({ row: prev.row, col: Math.min(prev.col, nextMaxCol) }));
    setSelection({
      startRow: activeCell.row,
      startCol: safeCol,
      endRow: activeCell.row,
      endCol: safeCol,
    });
    showToast(`Coluna ${colIndexToLetter(delCol)} excluída`);
  };

  // AutoSum
  const handleAutoSum = (fn: 'SOMA' | 'MÉDIA' | 'CONT.NÚM' | 'MÁXIMO' | 'MÍNIMO') => {
    if (checkProtected()) return;
    const norm = normalizeRange(selection);
    if (norm.startRow === norm.endRow && norm.startCol === norm.endCol) {
      // Single cell: scan upward for contiguous numbers
      const c = norm.startCol;
      let topRow = norm.startRow - 1;
      while (topRow >= 0 && typeof activeEvaluatedMap[cellKey(topRow, c)]?.value === 'number') {
        topRow--;
      }
      topRow++;
      if (topRow <= norm.startRow - 1) {
        const rng = rangeToA1({ startRow: topRow, startCol: c, endRow: norm.startRow - 1, endCol: c });
        const formula = `=${fn}(${rng})`;
        updateActiveSheet((s) => ({
          ...s,
          cells: {
            ...s.cells,
            [cellKey(norm.startRow, c)]: {
              ...(s.cells[cellKey(norm.startRow, c)] || { raw: '' }),
              raw: formula,
              style: { ...(s.cells[cellKey(norm.startRow, c)]?.style || {}), bold: true },
            },
          },
        }));
      } else {
        setEditValue(`=${fn}()`);
        setIsEditing(true);
      }
    } else {
      // Multi-cell selection: place sum below each column
      updateActiveSheet((s) => {
        const nextCells = { ...s.cells };
        for (let c = norm.startCol; c <= norm.endCol; c++) {
          const rng = rangeToA1({ startRow: norm.startRow, startCol: c, endRow: norm.endRow, endCol: c });
          const destK = cellKey(norm.endRow + 1, c);
          nextCells[destK] = {
            ...(nextCells[destK] || { raw: '' }),
            raw: `=${fn}(${rng})`,
            style: { ...(nextCells[destK]?.style || {}), bold: true },
          };
        }
        return { ...s, cells: nextCells };
      });
    }
  };

  // Sort Column
  const handleSortColumn = (sortCol: number, dir: 'asc' | 'desc') => {
    if (checkProtected()) return;
    updateActiveSheet((s) => {
      // Find contiguous data rows starting from row 1 (keep row 0 as header if autoFilter or row 0 has text)
      const startRow = s.autoFilter?.enabled ? s.autoFilter.headerRow + 1 : 1;
      const rowIndices: number[] = [];
      let maxCol = 0;

      for (const k of Object.keys(s.cells)) {
        const { row, col } = parseCellKey(k);
        if (col > maxCol) maxCol = col;
        if (row >= startRow && s.cells[k]?.raw && !rowIndices.includes(row)) {
          // Exclude explicit TOTAL row if labeled TOTAL
          const firstCell = (s.cells[cellKey(row, 0)]?.raw || '').toUpperCase();
          if (firstCell === 'TOTAL' || firstCell === 'TOTAL GERAL') continue;
          rowIndices.push(row);
        }
      }
      if (rowIndices.length < 2) return s;

      rowIndices.sort((a, b) => a - b);
      const minR = rowIndices[0];
      const maxR = rowIndices[rowIndices.length - 1];

      const rowSnapshots: Array<{ origRow: number; rowCells: Record<number, CellData>; sortVal: string | number }> = [];
      for (let r = minR; r <= maxR; r++) {
        const rowCells: Record<number, CellData> = {};
        for (let c = 0; c <= maxCol; c++) {
          const cell = s.cells[cellKey(r, c)];
          if (cell) rowCells[c] = cell;
        }
        const ev = activeEvaluatedMap[cellKey(r, sortCol)];
        const val = typeof ev?.value === 'number' ? ev.value : ev?.formatted ?? '';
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

      const nextCells = { ...s.cells };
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

      return { ...s, cells: nextCells };
    });
    showToast(`Ordenado por coluna ${colIndexToLetter(sortCol)} (${dir === 'asc' ? 'A-Z' : 'Z-A'})`);
  };

  // Format as Table
  const handleFormatAsTable = (palette: 'sky' | 'ocean' | 'slate') => {
    if (checkProtected()) return;
    const norm = normalizeRange(selection);
    const themes = {
      sky: { hBg: '#0EA5E9', hFg: '#FFFFFF', stripe: '#F0F9FF', border: '1px solid #BAE6FD' },
      ocean: { hBg: '#0369A1', hFg: '#FFFFFF', stripe: '#E0F2FE', border: '1px solid #7DD3FC' },
      slate: { hBg: '#334155', hFg: '#FFFFFF', stripe: '#F8FAFC', border: '1px solid #CBD5E1' },
    }[palette];

    updateActiveSheet((s) => {
      const nextCells = { ...s.cells };
      for (let r = norm.startRow; r <= norm.endRow; r++) {
        for (let c = norm.startCol; c <= norm.endCol; c++) {
          const k = cellKey(r, c);
          const cur = nextCells[k] || { raw: '' };
          if (r === norm.startRow) {
            nextCells[k] = {
              ...cur,
              style: {
                ...(cur.style || {}),
                bold: true,
                backgroundColor: themes.hBg,
                color: themes.hFg,
              },
            };
          } else {
            const isAlt = (r - norm.startRow) % 2 === 0;
            nextCells[k] = {
              ...cur,
              style: {
                ...(cur.style || {}),
                backgroundColor: isAlt ? themes.stripe : '#FFFFFF',
                borders: { bottom: themes.border },
              },
            };
          }
        }
      }
      return {
        ...s,
        cells: nextCells,
        autoFilter: {
          enabled: true,
          headerRow: norm.startRow,
          startCol: norm.startCol,
          endCol: norm.endCol,
          columnFilters: {},
        },
      };
    });
    showToast('Tabela formatada com filtro automático');
  };

  // Insert Chart from selection
  const handleInsertChart = (type: ChartType) => {
    const norm = normalizeRange(selection);
    let labelRange = 'A2:A7';
    let dataRange = 'D2:D7';

    if (norm.endRow > norm.startRow) {
      if (norm.endCol > norm.startCol) {
        labelRange = rangeToA1({
          startRow: norm.startRow,
          startCol: norm.startCol,
          endRow: norm.endRow,
          endCol: norm.startCol,
        });
        dataRange = rangeToA1({
          startRow: norm.startRow,
          startCol: norm.endCol,
          endRow: norm.endRow,
          endCol: norm.endCol,
        });
      } else {
        labelRange = rangeToA1({
          startRow: norm.startRow,
          startCol: Math.max(0, norm.startCol - 1),
          endRow: norm.endRow,
          endCol: Math.max(0, norm.startCol - 1),
        });
        dataRange = rangeToA1(norm);
      }
    }

    const newChart: ChartConfig = {
      id: `chart-${Date.now()}`,
      title: `Gráfico (${dataRange})`,
      type,
      labelRange,
      dataRange,
      x: 120,
      y: 120,
      width: 480,
      height: 280,
    };

    updateActiveSheet((s) => ({
      ...s,
      charts: [...s.charts, newChart],
    }));
    setSelectedChartId(newChart.id);
    showToast('Gráfico inserido sobre a planilha');
  };

  // Generate Pivot Table Sheet
  const handleGeneratePivot = (groupCol: number, valueCol: number, agg: PivotAggregation) => {
    const built = buildPivotSheetContent(activeSheet, activeEvaluatedMap, groupCol, valueCol, agg);
    const pivotName = makeUniqueSheetName(`Dinâmica ${workbook.sheets.length + 1}`, workbook.sheets);

    const newSheet: Sheet = {
      id: `sheet-pivot-${Date.now()}`,
      name: pivotName,
      tabColor: '#0284C7',
      rowCount: Math.max(60, built.totalRow + 25),
      colCount: 16,
      cells: built.cells,
      colWidths: { 0: 190, 1: 190 },
      rowHeights: { 0: 32 },
      hiddenRows: [],
      hiddenCols: [],
      merges: [],
      conditionalRules: [],
      charts: [built.defaultChart],
      pivotMeta: {
        sourceSheetId: activeSheet.id,
        sourceSheetName: activeSheet.name,
        groupCol,
        valueCol,
        agg,
        lastRefreshedAt: new Date().toISOString(),
      },
      freezePane: { rows: 1, cols: 0 },
      showGridlines: true,
      showHeaders: true,
      protected: false,
    };

    commitWorkbookChange((prev) => ({
      ...prev,
      activeSheetId: newSheet.id,
      sheets: [...prev.sheets, newSheet],
    }));
    showToast('Tabela Dinâmica criada em nova aba');
  };

  const handleRefreshPivotTable = () => {
    if (!activeSheet.pivotMeta) return;
    const res = refreshPivotSheetInWorkbook(workbook, activeSheet.id, evaluated);
    if (!res.refreshed) {
      showToast(res.message || 'Não foi possível atualizar a Tabela Dinâmica.');
      return;
    }
    commitWorkbookChange(() => res.workbook);
    showToast('Tabela Dinâmica atualizada com os dados mais recentes');
  };

  // Text to Columns & Remove Duplicates
  const handleTextToColumns = (delimiter: string) => {
    if (checkProtected() || !delimiter) return;
    const norm = normalizeRange(selection);
    updateActiveSheet((s) => {
      const nextCells = { ...s.cells };
      for (let r = norm.startRow; r <= norm.endRow; r++) {
        const raw = nextCells[cellKey(r, norm.startCol)]?.raw || '';
        if (!raw) continue;
        const parts = raw.split(delimiter);
        parts.forEach((p, idx) => {
          const tk = cellKey(r, norm.startCol + idx);
          nextCells[tk] = { ...(nextCells[tk] || { raw: '' }), raw: p.trim() };
        });
      }
      return { ...s, cells: nextCells };
    });
    showToast('Texto dividido em colunas');
  };

  const handleRemoveDuplicates = () => {
    if (checkProtected()) return;
    const norm = normalizeRange(selection);
    const seen = new Set<string>();
    let removed = 0;

    updateActiveSheet((s) => {
      const nextCells = { ...s.cells };
      for (let r = norm.startRow; r <= norm.endRow; r++) {
        const rowSignature = [];
        for (let c = norm.startCol; c <= norm.endCol; c++) {
          rowSignature.push(activeEvaluatedMap[cellKey(r, c)]?.formatted || '');
        }
        const sig = rowSignature.join('||');
        if (sig.replace(/\|/g, '') === '') continue;
        if (seen.has(sig)) {
          removed++;
          for (let c = norm.startCol; c <= norm.endCol; c++) {
            delete nextCells[cellKey(r, c)];
          }
        } else {
          seen.add(sig);
        }
      }
      return { ...s, cells: nextCells };
    });
    showToast(
      removed > 0
        ? `${removed} linha(s) duplicada(s) removida(s)`
        : 'Nenhuma duplicata encontrada na seleção'
    );
  };

  // Global Keyboard Shortcuts
  useEffect(() => {
    const isAnyModalOpen =
      showFileBackstage ||
      showFindReplace ||
      functionModalCat !== undefined ||
      showConditionalModal ||
      showValidationModal ||
      showPivotModal ||
      showCommentModal ||
      showHyperlinkModal ||
      showTextToColsModal ||
      showStatsModal ||
      showVersionHistory ||
      !!pendingDeleteSheetId ||
      !!contextMenu;

    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement;
      const inInput =
        target.tagName === 'INPUT' ||
        target.tagName === 'TEXTAREA' ||
        target.tagName === 'SELECT' ||
        target.isContentEditable;

      const ctrlOrMeta = e.ctrlKey || e.metaKey;
      const lowerKey = e.key.toLowerCase();

      if (ctrlOrMeta && lowerKey === 's') {
        e.preventDefault();
        void persistWorkbookNow(workbook, {
          showSuccessToast: true,
          snapshotReason: 'Salvamento manual (Ctrl+S)',
          forceSnapshot: true,
        });
        return;
      }

      if (ctrlOrMeta && (lowerKey === 'f' || lowerKey === 'h')) {
        e.preventDefault();
        setShowFindReplace(true);
        return;
      }

      if (inInput || isEditing || isAnyModalOpen) return;

      if (ctrlOrMeta && lowerKey === 'z') {
        e.preventDefault();
        if (e.shiftKey) handleRedo();
        else handleUndo();
      } else if (ctrlOrMeta && lowerKey === 'y') {
        e.preventDefault();
        handleRedo();
      } else if (ctrlOrMeta && lowerKey === 'c') {
        e.preventDefault();
        handleCopy(false);
      } else if (ctrlOrMeta && lowerKey === 'x') {
        e.preventDefault();
        handleCopy(true);
      } else if (ctrlOrMeta && lowerKey === 'v') {
        e.preventDefault();
        handlePaste(e.shiftKey);
      } else if (ctrlOrMeta && lowerKey === 'b') {
        e.preventDefault();
        handleUpdateStyle({ bold: !activeCellStyle.bold });
      } else if (ctrlOrMeta && lowerKey === 'i') {
        e.preventDefault();
        handleUpdateStyle({ italic: !activeCellStyle.italic });
      } else if (ctrlOrMeta && lowerKey === 'u') {
        e.preventDefault();
        handleUpdateStyle({ underline: !activeCellStyle.underline });
      } else if (ctrlOrMeta && lowerKey === 'a') {
        e.preventDefault();
        const region = getDataRegionBounds(activeSheet, activeCell);
        const norm = normalizeRange(selection);
        const fullSheet: SelectionRange = {
          startRow: 0,
          startCol: 0,
          endRow: activeSheet.rowCount - 1,
          endCol: activeSheet.colCount - 1,
        };
        if (
          region &&
          (norm.startRow !== region.startRow ||
            norm.startCol !== region.startCol ||
            norm.endRow !== region.endRow ||
            norm.endCol !== region.endCol)
        ) {
          setSelection(region);
        } else {
          setSelection(fullSheet);
        }
      } else if (ctrlOrMeta && (e.key === 'PageDown' || e.key === 'PageUp')) {
        e.preventDefault();
        const idx = workbook.sheets.findIndex((s) => s.id === activeSheet.id);
        if (idx !== -1 && workbook.sheets.length > 1) {
          const nextIdx =
            e.key === 'PageDown'
              ? Math.min(workbook.sheets.length - 1, idx + 1)
              : Math.max(0, idx - 1);
          const nextId = workbook.sheets[nextIdx].id;
          if (nextId !== activeSheet.id) {
            setSelectedChartId(null);
            setWorkbook((w) => ({ ...w, activeSheetId: nextId }));
            setActiveCell({ row: 0, col: 0 });
            setSelection({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
          }
        }
      } else if (ctrlOrMeta && e.key === 'Home') {
        e.preventDefault();
        if (e.shiftKey) {
          setSelection({
            startRow: activeCell.row,
            startCol: activeCell.col,
            endRow: 0,
            endCol: 0,
          });
        } else {
          setActiveCell({ row: 0, col: 0 });
          setSelection({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
        }
      } else if (ctrlOrMeta && e.key === 'End') {
        e.preventDefault();
        let maxR = 0;
        let maxC = 0;
        for (const [k, cell] of Object.entries(activeSheet.cells)) {
          if (!cell || cell.raw === '') continue;
          const { row, col } = parseCellKey(k);
          if (row > maxR) maxR = row;
          if (col > maxC) maxC = col;
        }
        if (e.shiftKey) {
          setSelection({
            startRow: activeCell.row,
            startCol: activeCell.col,
            endRow: maxR,
            endCol: maxC,
          });
        } else {
          setActiveCell({ row: maxR, col: maxC });
          setSelection({ startRow: maxR, startCol: maxC, endRow: maxR, endCol: maxC });
        }
      } else if (e.key === 'Home') {
        e.preventDefault();
        if (e.shiftKey) {
          setSelection((prev) => ({
            startRow: activeCell.row,
            startCol: activeCell.col,
            endRow: prev.endRow,
            endCol: 0,
          }));
        } else {
          setActiveCell((prev) => ({ row: prev.row, col: 0 }));
          setSelection({
            startRow: activeCell.row,
            startCol: 0,
            endRow: activeCell.row,
            endCol: 0,
          });
        }
      } else if (e.key === 'PageDown') {
        e.preventDefault();
        moveSelection(15, 0, e.shiftKey);
      } else if (e.key === 'PageUp') {
        e.preventDefault();
        moveSelection(-15, 0, e.shiftKey);
      } else if (e.key === 'ArrowDown') {
        e.preventDefault();
        if (ctrlOrMeta) jumpSelection(1, 0, e.shiftKey);
        else moveSelection(1, 0, e.shiftKey);
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        if (ctrlOrMeta) jumpSelection(-1, 0, e.shiftKey);
        else moveSelection(-1, 0, e.shiftKey);
      } else if (e.key === 'ArrowRight') {
        e.preventDefault();
        if (ctrlOrMeta) jumpSelection(0, 1, e.shiftKey);
        else moveSelection(0, 1, e.shiftKey);
      } else if (e.key === 'ArrowLeft') {
        e.preventDefault();
        if (ctrlOrMeta) jumpSelection(0, -1, e.shiftKey);
        else moveSelection(0, -1, e.shiftKey);
      } else if (e.key === 'Tab') {
        e.preventDefault();
        moveSelection(0, e.shiftKey ? -1 : 1, false);
      } else if (e.key === 'F2' || e.key === 'Enter') {
        e.preventDefault();
        handleStartEdit();
      } else if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        handleClear('contents');
      } else if (e.key === 'Escape') {
        if (formatPainterStyle) {
          setFormatPainterStyle(null);
        } else {
          setSelection({
            startRow: activeCell.row,
            startCol: activeCell.col,
            endRow: activeCell.row,
            endCol: activeCell.col,
          });
        }
      } else if (!ctrlOrMeta && !e.altKey && e.key.length === 1) {
        e.preventDefault();
        handleStartEdit(e.key);
      }
    };

    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [
    workbook,
    activeSheet,
    activeCell,
    selection,
    isEditing,
    formatPainterStyle,
    showFileBackstage,
    showFindReplace,
    functionModalCat,
    showConditionalModal,
    showValidationModal,
    showPivotModal,
    showCommentModal,
    showHyperlinkModal,
    showTextToColsModal,
    showStatsModal,
    showVersionHistory,
    pendingDeleteSheetId,
    contextMenu,
    handleUndo,
    handleRedo,
    handleCopy,
    handlePaste,
    handleUpdateStyle,
    activeCellStyle,
    handleStartEdit,
    handleClear,
    moveSelection,
    jumpSelection,
    setWorkbook,
    persistWorkbookNow,
    showToast,
  ]);

  return (
    <div className="flex h-screen w-screen flex-col overflow-hidden bg-[#F4F8FD]">
      {/* Hidden File Input for Import (.xlsx, .xls, .csv) */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xlsm,.xls,.csv,.tsv"
        className="hidden"
        onChange={async (e) => {
          const file = e.target.files?.[0];
          if (!file) return;
          try {
            await defaultWorkbookRepository.createVersionSnapshot(
              workbook,
              `Antes de importar "${file.name}"`,
              { force: true }
            );
            const imported = await importFileToWorkbook(file);
            commitWorkbookChange(() => imported);
            setActiveCell({ row: 0, col: 0 });
            setSelection({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
            void refreshVersions();
            showToast(`Arquivo "${file.name}" importado com sucesso`);
          } catch (err) {
            showToast(err instanceof Error ? err.message : 'Erro ao importar arquivo. Verifique o formato.');
          }
          e.target.value = '';
        }}
      />

      {/* Hidden File Input for JSON Backup Restore */}
      <input
        ref={backupInputRef}
        type="file"
        accept=".json,application/json"
        className="hidden"
        onChange={async (e) => {
          const file = e.target.files?.[0];
          if (!file) return;
          try {
            await defaultWorkbookRepository.createVersionSnapshot(
              workbook,
              `Antes de restaurar backup "${file.name}"`,
              { force: true }
            );
            const restored = await importWorkbookBackupFile(file);
            commitWorkbookChange(() => restored.workbook);
            setIsEditing(false);
            setSelectedChartId(null);
            setActiveCell({ row: 0, col: 0 });
            setSelection({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
            void refreshVersions();
            showToast(`Backup "${file.name}" restaurado com sucesso`);
          } catch (err) {
            showToast(
              err instanceof Error ? err.message : 'Falha ao restaurar backup JSON.'
            );
          }
          e.target.value = '';
        }}
      />

      {/* Excel Ribbon Menu */}
      <Ribbon
        activeTab={activeTab}
        onSelectTab={setActiveTab}
        workbookTitle={workbook.title}
        onRenameWorkbook={(title) => setWorkbook((w) => ({ ...w, title }))}
        themeAccent={workbook.themeAccent}
        onChangeThemeAccent={(themeAccent) => setWorkbook((w) => ({ ...w, themeAccent }))}
        pageSetup={workbook.pageSetup}
        onChangePageSetup={(pageSetup) => setWorkbook((w) => ({ ...w, pageSetup }))}
        sheet={activeSheet}
        activeCellStyle={activeCellStyle}
        canUndo={history.past.length > 0}
        canRedo={history.future.length > 0}
        formatPainterActive={!!formatPainterStyle}
        showFormulaBar={showFormulaBar}
        showFormulas={showFormulas}
        tracePrecedents={tracePrecedents}
        zoom={zoom}
        onSaveNow={() => {
          void persistWorkbookNow(workbook, {
            showSuccessToast: true,
            snapshotReason: 'Salvamento manual',
            forceSnapshot: true,
          });
        }}
        onUndo={handleUndo}
        onRedo={handleRedo}
        onPrint={() => window.print()}
        onExportXlsx={() => {
          exportWorkbookToXlsx(workbook, evaluated, 'xlsx');
          showToast('Exportado como .xlsx');
        }}
        onOpenFileBackstage={() => setShowFileBackstage(true)}
        onImportFile={() => fileInputRef.current?.click()}
        onCut={() => handleCopy(true)}
        onCopy={() => handleCopy(false)}
        onPaste={() => handlePaste(false)}
        onPasteValues={() => handlePaste(true)}
        onToggleFormatPainter={() => {
          if (formatPainterStyle) {
            setFormatPainterStyle(null);
          } else {
            setFormatPainterStyle(structuredClone(activeCellStyle));
            showToast('Pincel ativado: clique na célula de destino');
          }
        }}
        onUpdateStyle={handleUpdateStyle}
        onApplyBorder={handleApplyBorder}
        onToggleMerge={handleToggleMerge}
        onAdjustDecimals={handleAdjustDecimals}
        onOpenConditionalModal={() => setShowConditionalModal(true)}
        onFormatAsTable={handleFormatAsTable}
        onInsertRow={handleInsertRow}
        onInsertCol={handleInsertCol}
        onDeleteRow={handleDeleteRow}
        onDeleteCol={handleDeleteCol}
        onAutoFitSelection={() => {
          const norm = normalizeRange(selection);
          updateActiveSheet((s) => {
            const nextWidths = { ...s.colWidths };
            for (let c = norm.startCol; c <= norm.endCol; c++) {
              let maxLen = 8;
              for (let r = 0; r < s.rowCount; r++) {
                const text = activeEvaluatedMap[cellKey(r, c)]?.formatted || '';
                if (text.length > maxLen) maxLen = text.length;
              }
              nextWidths[c] = Math.min(340, Math.max(72, maxLen * 7.5 + 24));
            }
            return { ...s, colWidths: nextWidths };
          });
        }}
        onAutoSum={handleAutoSum}
        onFillDown={() => {
          const norm = normalizeRange(selection);
          if (norm.endRow > norm.startRow) {
            handleFillRange(
              { startRow: norm.startRow, startCol: norm.startCol, endRow: norm.startRow, endCol: norm.endCol },
              norm
            );
          }
        }}
        onClear={handleClear}
        onSort={(dir) => handleSortColumn(activeCell.col, dir)}
        onToggleAutoFilter={() => {
          updateActiveSheet((s) => {
            if (s.autoFilter?.enabled) {
              return { ...s, autoFilter: undefined };
            }
            const norm = normalizeRange(selection);
            let headerRow = norm.startRow;
            let startCol = norm.startCol;
            let endCol = norm.endCol;

            if (norm.startRow === norm.endRow && norm.startCol === norm.endCol) {
              const rowHasAny = (r: number) => {
                for (let c = 0; c < s.colCount; c++) {
                  if ((s.cells[cellKey(r, c)]?.raw ?? '') !== '') return true;
                }
                return false;
              };

              while (headerRow > 0 && rowHasAny(headerRow - 1)) {
                headerRow--;
              }

              if (rowHasAny(headerRow)) {
                let firstCol = -1;
                let lastCol = -1;
                for (let c = 0; c < s.colCount; c++) {
                  if ((s.cells[cellKey(headerRow, c)]?.raw ?? '') !== '') {
                    if (firstCol === -1) firstCol = c;
                    lastCol = c;
                  }
                }
                if (firstCol !== -1) {
                  startCol = firstCol;
                  endCol = lastCol;
                }
              }
            } else if (norm.startCol === norm.endCol) {
              for (let c = 0; c < s.colCount; c++) {
                if (s.cells[cellKey(headerRow, c)]?.raw) endCol = c;
              }
            }

            return {
              ...s,
              autoFilter: {
                enabled: true,
                headerRow,
                startCol,
                endCol: Math.max(startCol, endCol),
                columnFilters: {},
              },
            };
          });
        }}
        onClearFilters={() => {
          updateActiveSheet((s) =>
            s.autoFilter
              ? {
                  ...s,
                  autoFilter: {
                    ...s.autoFilter,
                    columnFilters: {},
                    advancedFilters: {},
                  },
                }
              : s
          );
          showToast('Filtros limpos');
        }}
        onOpenFindReplace={() => setShowFindReplace(true)}
        onInsertChart={handleInsertChart}
        onOpenPivotModal={() => setShowPivotModal(true)}
        onRefreshPivot={handleRefreshPivotTable}
        onOpenHyperlinkModal={() => setShowHyperlinkModal(true)}
        onOpenCommentModal={() => setShowCommentModal(true)}
        onDeleteComment={() => {
          updateActiveSheet((s) => {
            const k = cellKey(activeCell.row, activeCell.col);
            const cur = s.cells[k];
            if (!cur) return s;
            return { ...s, cells: { ...s.cells, [k]: { ...cur, comment: undefined } } };
          });
        }}
        onInsertSymbol={(sym) => {
          const k = cellKey(activeCell.row, activeCell.col);
          const cur = activeSheet.cells[k]?.raw || '';
          updateActiveSheet((s) => ({
            ...s,
            cells: { ...s.cells, [k]: { ...(s.cells[k] || { raw: '' }), raw: cur + sym } },
          }));
        }}
        onToggleGridlines={() =>
          updateActiveSheet((s) => ({ ...s, showGridlines: !s.showGridlines }), false)
        }
        onToggleHeaders={() =>
          updateActiveSheet((s) => ({ ...s, showHeaders: !s.showHeaders }), false)
        }
        onFreezePanes={(mode) => {
          updateActiveSheet((s) => {
            if (mode === 'none') return { ...s, freezePane: { rows: 0, cols: 0 } };
            if (mode === 'topRow') return { ...s, freezePane: { rows: 1, cols: 0 } };
            if (mode === 'firstCol') return { ...s, freezePane: { rows: 0, cols: 1 } };
            return { ...s, freezePane: { rows: activeCell.row, cols: activeCell.col } };
          }, false);
        }}
        onOpenFunctionModal={(cat) => setFunctionModalCat(cat ?? null)}
        onToggleShowFormulas={() => setShowFormulas((v) => !v)}
        onToggleTracePrecedents={() => setTracePrecedents((v) => !v)}
        onRecalculate={() => {
          setWorkbook((w) => ({ ...w }));
          showToast('Todas as fórmulas recalculadas');
        }}
        onOpenValidationModal={() => setShowValidationModal(true)}
        onOpenTextToColsModal={() => setShowTextToColsModal(true)}
        onOpenRemoveDuplicatesModal={handleRemoveDuplicates}
        onOpenStatsModal={() => setShowStatsModal(true)}
        onToggleProtect={() =>
          updateActiveSheet((s) => ({ ...s, protected: !s.protected }), false)
        }
        onToggleFormulaBar={() => setShowFormulaBar((v) => !v)}
        onToggleFullscreen={() => {
          if (!document.fullscreenElement) {
            document.documentElement.requestFullscreen().catch(() => {});
          } else {
            document.exitFullscreen().catch(() => {});
          }
        }}
        onChangeZoom={setZoom}
        aiPanelOpen={showAiPanel}
        onToggleAiPanel={() => setShowAiPanel((v) => !v)}
      />

      {/* Formula Bar */}
      {showFormulaBar && (
        <FormulaBar
          selection={selection}
          activeCell={activeCell}
          formulaValue={editValue}
          isEditing={isEditing}
          onStartEdit={() => handleStartEdit()}
          onChangeFormula={setEditValue}
          onCommitEdit={() => handleCommitEdit('down')}
          onCancelEdit={handleCancelEdit}
          onOpenFunctionModal={() => setFunctionModalCat(null)}
          onNavigateRange={(rng) => {
            setSelection(rng);
            setActiveCell({ row: rng.startRow, col: rng.startCol });
          }}
        />
      )}

      {/* Main Spreadsheet Grid + Docked AI Agent Side Panel */}
      <div className="flex flex-1 min-h-0 overflow-hidden">
        <div className="flex flex-1 min-w-0 min-h-0 flex-col overflow-hidden">
          {activeSheet.pivotMeta && (
            <div className="flex items-center justify-between border-b border-sky-200 bg-sky-50/90 px-4 py-1.5 text-xs text-sky-900">
              <div className="flex items-center gap-2">
                <TableProperties className="h-3.5 w-3.5 text-sky-600" />
                <span>
                  Tabela Dinâmica vinculada à aba{' '}
                  <strong>{activeSheet.pivotMeta.sourceSheetName}</strong>
                </span>
              </div>
              <button
                type="button"
                onClick={handleRefreshPivotTable}
                className="flex items-center gap-1.5 rounded-md bg-sky-600 px-2.5 py-1 text-[11px] font-medium text-white shadow-sm hover:bg-sky-700"
              >
                <RefreshCw className="h-3 w-3" />
                Atualizar Tabela Dinâmica
              </button>
            </div>
          )}
          <SpreadsheetGrid
            sheet={activeSheet}
            evaluatedMap={activeEvaluatedMap}
            selection={selection}
            activeCell={activeCell}
            isEditing={isEditing}
            editValue={editValue}
            showFormulas={showFormulas}
            tracePrecedents={tracePrecedents}
            formatPainterActive={!!formatPainterStyle}
            zoom={zoom}
            selectedChartId={selectedChartId}
            onSelectRange={handleSelectRange}
            onStartEdit={handleStartEdit}
            onChangeEditValue={setEditValue}
            onCommitEdit={handleCommitEdit}
            onCancelEdit={handleCancelEdit}
            onResizeCol={(col, width) =>
              updateActiveSheet((s) => ({ ...s, colWidths: { ...s.colWidths, [col]: width } }), false)
            }
            onResizeRow={(row, height) =>
              updateActiveSheet(
                (s) => ({ ...s, rowHeights: { ...s.rowHeights, [row]: height } }),
                false
              )
            }
            onAutoFitCol={(col) => {
              updateActiveSheet((s) => {
                let maxLen = 8;
                for (let r = 0; r < s.rowCount; r++) {
                  const text = activeEvaluatedMap[cellKey(r, col)]?.formatted || '';
                  if (text.length > maxLen) maxLen = text.length;
                }
                return {
                  ...s,
                  colWidths: { ...s.colWidths, [col]: Math.min(340, Math.max(72, maxLen * 7.5 + 24)) },
                };
              }, false);
            }}
            onFillRange={handleFillRange}
            onContextMenu={(x, y, row, col) => setContextMenu({ x, y, row, col })}
            onSetCellValueDirect={(row, col, val) => {
              if (checkProtected()) return;
              const k = cellKey(row, col);
              updateActiveSheet((s) => ({
                ...s,
                cells: { ...s.cells, [k]: { ...(s.cells[k] || { raw: '' }), raw: val } },
              }));
            }}
            onSortColumn={handleSortColumn}
            onUpdateColumnFilter={(col, allowedValues) => {
              updateActiveSheet((s) => {
                if (!s.autoFilter) return s;
                const nextFilters = { ...s.autoFilter.columnFilters };
                if (allowedValues === null) delete nextFilters[col];
                else nextFilters[col] = allowedValues;
                return { ...s, autoFilter: { ...s.autoFilter, columnFilters: nextFilters } };
              }, false);
            }}
            onUpdateAdvancedFilter={(col, filter) => {
              updateActiveSheet((s) => {
                if (!s.autoFilter) return s;
                const nextAdv = { ...(s.autoFilter.advancedFilters || {}) };
                if (filter === null) delete nextAdv[col];
                else nextAdv[col] = filter;
                return { ...s, autoFilter: { ...s.autoFilter, advancedFilters: nextAdv } };
              }, false);
            }}
            onSelectChart={setSelectedChartId}
            onUpdateChart={(updated) =>
              updateActiveSheet(
                (s) => ({
                  ...s,
                  charts: s.charts.map((ch) => (ch.id === updated.id ? updated : ch)),
                }),
                false
              )
            }
            onDeleteChart={(id) =>
              updateActiveSheet((s) => ({
                ...s,
                charts: s.charts.filter((ch) => ch.id !== id),
              }))
            }
            onApplyFormatPainter={(target) => {
              if (!formatPainterStyle) return;
              const norm = normalizeRange(target);
              updateActiveSheet((s) => {
                const nextCells = { ...s.cells };
                for (let r = norm.startRow; r <= norm.endRow; r++) {
                  for (let c = norm.startCol; c <= norm.endCol; c++) {
                    const k = cellKey(r, c);
                    const cur = nextCells[k] || { raw: '' };
                    nextCells[k] = { ...cur, style: structuredClone(formatPainterStyle) };
                  }
                }
                return { ...s, cells: nextCells };
              });
              setFormatPainterStyle(null);
            }}
          />
        </div>

        {showAiPanel && (
          <AIAgentPanel
            activeSheetName={activeSheet.name}
            activeCellAddr={coordsToAddress(activeCell.row, activeCell.col)}
            selectionAddr={rangeToA1(selection)}
            onClose={() => setShowAiPanel(false)}
            canUndo={history.past.length > 0}
            onUndoLast={handleUndo}
            buildSheetContext={() => {
              // Build clean tabular markdown of active sheet (rows with data + column letters)
              let maxR = 0;
              let maxC = 0;
              for (const k of Object.keys(activeSheet.cells)) {
                if (!activeSheet.cells[k]?.raw) continue;
                const { row, col } = parseCellKey(k);
                if (row > maxR) maxR = row;
                if (col > maxC) maxC = col;
              }
              maxR = Math.min(maxR, 60);
              maxC = Math.min(maxC, 20);

              const rowsText: string[] = [];
              const colLetters = Array.from({ length: maxC + 1 }, (_, c) => colIndexToLetter(c));
              rowsText.push(`Linha | ${colLetters.join(' | ')}`);

              for (let r = 0; r <= maxR; r++) {
                const rowCells: string[] = [];
                let hasAny = false;
                for (let c = 0; c <= maxC; c++) {
                  const k = cellKey(r, c);
                  const raw = activeSheet.cells[k]?.raw || '';
                  const fmt = activeEvaluatedMap[k]?.formatted || '';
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
              };
            }}
            onApplyAgentActions={(resp: AIAgentResponse) => {
              const summary: string[] = [];
              const hasMutations =
                (resp.setCells && resp.setCells.length > 0) ||
                !!resp.createChart ||
                !!resp.addConditionalRule;

              if (hasMutations && !activeSheet.protected) {
                updateActiveSheet((s) => {
                  const nextCells = { ...s.cells };
                  const nextColWidths = { ...s.colWidths };
                  let maxRowSeen = s.rowCount;
                  let maxColSeen = s.colCount;

                  if (resp.setCells && resp.setCells.length > 0) {
                    let count = 0;
                    for (const patch of resp.setCells) {
                      const coords = addressToCoords(patch.cell);
                      if (!coords) continue;
                      if (coords.row >= maxRowSeen) maxRowSeen = coords.row + 10;
                      if (coords.col >= maxColSeen) maxColSeen = coords.col + 5;
                      const k = cellKey(coords.row, coords.col);
                      const prev = nextCells[k] || { raw: '' };
                      const nextStyle: CellStyle = { ...(prev.style || {}) };
                      if (patch.bold !== undefined) nextStyle.bold = patch.bold;
                      if (patch.numberFormat) nextStyle.numberFormat = patch.numberFormat;
                      if (patch.backgroundColor) nextStyle.backgroundColor = patch.backgroundColor;
                      if (patch.textColor) nextStyle.color = patch.textColor;
                      nextCells[k] = {
                        ...prev,
                        raw: patch.value,
                        style: nextStyle,
                      };
                      if (!nextColWidths[coords.col]) {
                        nextColWidths[coords.col] = 140;
                      }
                      count++;
                    }
                    if (count > 0) summary.push(`${count} célula(s) atualizada(s)`);
                  }

                  const nextCharts = [...s.charts];
                  if (resp.createChart) {
                    const chartType: ChartType = [
                      'column',
                      'bar',
                      'line',
                      'area',
                      'pie',
                      'doughnut',
                    ].includes(resp.createChart.chartType)
                      ? resp.createChart.chartType
                      : 'column';
                    const newChart: ChartConfig = {
                      id: `chart-ai-${Date.now()}`,
                      title: resp.createChart.title || 'Gráfico Gemini',
                      type: chartType,
                      labelRange: resp.createChart.labelRange,
                      dataRange: resp.createChart.dataRange,
                      x: 100 + (nextCharts.length % 3) * 30,
                      y: 120 + (nextCharts.length % 3) * 30,
                      width: 490,
                      height: 290,
                    };
                    nextCharts.push(newChart);
                    setSelectedChartId(newChart.id);
                    summary.push(`Gráfico "${newChart.title}" criado`);
                  }

                  const nextRules = [...s.conditionalRules];
                  if (resp.addConditionalRule) {
                    const parsedRng = parseA1Range(resp.addConditionalRule.range);
                    if (parsedRng) {
                      const presetColors = {
                        sky: { bg: '#E0F2FE', fg: '#0369A1' },
                        mint: { bg: '#DCFCE7', fg: '#15803D' },
                        amber: { bg: '#FEF3C7', fg: '#B45309' },
                        rose: { bg: '#FEE2E2', fg: '#B91C1C' },
                      }[resp.addConditionalRule.preset || 'sky'] || {
                        bg: '#E0F2FE',
                        fg: '#0369A1',
                      };
                      nextRules.push({
                        id: `cr-ai-${Date.now()}`,
                        range: parsedRng,
                        type: resp.addConditionalRule.ruleType,
                        value: resp.addConditionalRule.value,
                        backgroundColor: presetColors.bg,
                        textColor: presetColors.fg,
                        bold: true,
                      });
                      summary.push(`Formatação condicional em ${resp.addConditionalRule.range}`);
                    }
                  }

                  return {
                    ...s,
                    rowCount: maxRowSeen,
                    colCount: maxColSeen,
                    cells: nextCells,
                    colWidths: nextColWidths,
                    charts: nextCharts,
                    conditionalRules: nextRules,
                  };
                });
              }

              if (resp.sortColumn) {
                const colIdx = letterToColIndex(resp.sortColumn.column);
                if (colIdx >= 0) {
                  handleSortColumn(colIdx, resp.sortColumn.direction);
                  summary.push(
                    `Coluna ${resp.sortColumn.column} classificada (${
                      resp.sortColumn.direction === 'asc' ? 'A-Z' : 'Z-A'
                    })`
                  );
                }
              }

              if (resp.createSheet) {
                const cellsMap: CellMap = {};
                const colWidths: Record<number, number> = {};
                let maxRow = 60;
                let maxCol = 16;
                for (const patch of resp.createSheet.cells) {
                  const coords = addressToCoords(patch.cell);
                  if (!coords) continue;
                  if (coords.row >= maxRow) maxRow = coords.row + 15;
                  if (coords.col >= maxCol) maxCol = coords.col + 5;
                  cellsMap[cellKey(coords.row, coords.col)] = {
                    raw: patch.value,
                    style: {
                      bold: patch.bold,
                      numberFormat: patch.numberFormat,
                      backgroundColor: patch.backgroundColor,
                      color: patch.textColor,
                    },
                  };
                  if (!colWidths[coords.col]) colWidths[coords.col] = 150;
                }
                const charts: ChartConfig[] = resp.createSheet.chart
                  ? [
                      {
                        id: `chart-sheet-${Date.now()}`,
                        title: resp.createSheet.chart.title || 'Gráfico',
                        type: resp.createSheet.chart.chartType || 'column',
                        labelRange: resp.createSheet.chart.labelRange,
                        dataRange: resp.createSheet.chart.dataRange,
                        x: 40,
                        y: 280,
                        width: 490,
                        height: 290,
                      },
                    ]
                  : [];
                const newSheet: Sheet = {
                  id: `sheet-ai-${Date.now()}`,
                  name: resp.createSheet.name || `Análise ${workbook.sheets.length + 1}`,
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
                commitWorkbookChange((prev) => ({
                  ...prev,
                  activeSheetId: newSheet.id,
                  sheets: [...prev.sheets, newSheet],
                }));
                summary.push(`Nova aba "${newSheet.name}" criada`);
              }

              if (resp.selectRange) {
                const rng = parseA1Range(resp.selectRange);
                if (rng) {
                  setSelection(rng);
                  setActiveCell({ row: rng.startRow, col: rng.startCol });
                }
              }

              return summary;
            }}
          />
        )}
      </div>

      {/* Bottom Sheet Tabs & Status Bar */}
      <SheetTabsBar
        sheets={workbook.sheets}
        activeSheetId={activeSheet.id}
        selection={selection}
        evaluatedMap={activeEvaluatedMap}
        zoom={zoom}
        onSelectSheet={(id) => {
          setIsEditing(false);
          setSelectedChartId(null);
          setWorkbook((w) => ({ ...w, activeSheetId: id }));
          setActiveCell({ row: 0, col: 0 });
          setSelection({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
        }}
        onAddSheet={() => {
          const newId = `sheet-${Date.now()}`;
          const newName = makeUniqueSheetName(`Planilha${workbook.sheets.length + 1}`, workbook.sheets);
          const newSheet: Sheet = {
            id: newId,
            name: newName,
            rowCount: 80,
            colCount: 26,
            cells: {},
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
          commitWorkbookChange((w) => ({
            ...w,
            activeSheetId: newId,
            sheets: [...w.sheets, newSheet],
          }));
          setIsEditing(false);
          setSelectedChartId(null);
          setActiveCell({ row: 0, col: 0 });
          setSelection({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
        }}
        onRenameSheet={(id, name) => {
          const check = renameSheetInWorkbook(workbook, id, name);
          if (check.error) {
            showToast(check.error);
            return;
          }
          commitWorkbookChange((w) => {
            const res = renameSheetInWorkbook(w, id, name);
            return res.error ? w : res.workbook;
          });
        }}
        onDuplicateSheet={(id) => {
          const src = workbook.sheets.find((s) => s.id === id);
          if (!src) return;
          const dup: Sheet = {
            ...structuredClone(src),
            id: `sheet-${Date.now()}`,
            name: makeUniqueSheetName(`${src.name} (Cópia)`, workbook.sheets),
          };
          commitWorkbookChange((w) => ({
            ...w,
            activeSheetId: dup.id,
            sheets: [...w.sheets, dup],
          }));
          setIsEditing(false);
          setSelectedChartId(null);
          setActiveCell({ row: 0, col: 0 });
          setSelection({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
        }}
        onDeleteSheet={(id) => {
          if (workbook.sheets.length <= 1) {
            showToast('Mantenha pelo menos uma aba na pasta de trabalho.');
            return;
          }
          setPendingDeleteSheetId(id);
        }}
        onMoveSheet={(id, direction) =>
          commitWorkbookChange((w) => moveSheetInWorkbook(w, id, direction))
        }
        onChangeTabColor={(id, color) =>
          commitWorkbookChange((w) => ({
            ...w,
            sheets: w.sheets.map((s) => (s.id === id ? { ...s, tabColor: color } : s)),
          }))
        }
        onChangeZoom={setZoom}
        onToggleProtect={() =>
          updateActiveSheet((s) => ({ ...s, protected: !s.protected }), false)
        }
      />

      {/* Right-Click Context Menu */}
      {contextMenu && (
        <ContextMenu
          x={contextMenu.x}
          y={contextMenu.y}
          onClose={() => setContextMenu(null)}
          onCut={() => handleCopy(true)}
          onCopy={() => handleCopy(false)}
          onPaste={() => handlePaste(false)}
          onPasteValues={() => handlePaste(true)}
          onInsertRow={handleInsertRow}
          onInsertCol={handleInsertCol}
          onDeleteRow={handleDeleteRow}
          onDeleteCol={handleDeleteCol}
          onClearContents={() => handleClear('contents')}
          onClearFormats={() => handleClear('formats')}
          onToggleMerge={handleToggleMerge}
          onOpenComment={() => setShowCommentModal(true)}
          onOpenHyperlink={() => setShowHyperlinkModal(true)}
          onOpenValidation={() => setShowValidationModal(true)}
        />
      )}

      {/* Modals */}
      {showFileBackstage && (
        <FileBackstageModal
          workbookTitle={workbook.title}
          lastSavedAt={savedAtLabel || workbook.lastSavedAt}
          storageBackend={storageBackend}
          storageError={storageError}
          onClose={() => setShowFileBackstage(false)}
          onNewTemplate={(tpl) => {
            void defaultWorkbookRepository
              .createVersionSnapshot(workbook, 'Antes de abrir novo modelo', { force: true })
              .then(() => refreshVersions());
            const nextWb =
              tpl === 'blank'
                ? createBlankWorkbook()
                : tpl === 'finance'
                ? createFinanceWorkbook()
                : createInventoryWorkbook();
            commitWorkbookChange(() => nextWb);
            setActiveCell({ row: 0, col: 0 });
            setSelection({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
          }}
          onImportFile={() => fileInputRef.current?.click()}
          onSaveNow={() => {
            void persistWorkbookNow(workbook, {
              showSuccessToast: true,
              snapshotReason: 'Salvamento manual',
              forceSnapshot: true,
            });
          }}
          onExportXlsx={() => {
            exportWorkbookToXlsx(workbook, evaluated, 'xlsx');
            showToast('Exportado como .xlsx');
          }}
          onExportCsv={(delimiter) => {
            exportWorkbookToXlsx(workbook, evaluated, 'csv', { delimiter });
            showToast('Exportado como .csv');
          }}
          onExportJsonBackup={() => {
            downloadWorkbookBackupJson(workbook);
            showToast('Backup .json exportado');
          }}
          onImportJsonBackup={() => backupInputRef.current?.click()}
          onOpenVersionHistory={() => {
            void refreshVersions();
            setShowVersionHistory(true);
          }}
          onPrint={() => window.print()}
        />
      )}

      {showFindReplace && (
        <FindReplaceModal
          sheet={activeSheet}
          evaluatedMap={activeEvaluatedMap}
          onClose={() => setShowFindReplace(false)}
          onJumpToCell={(row, col) => {
            setActiveCell({ row, col });
            setSelection({ startRow: row, startCol: col, endRow: row, endCol: col });
          }}
          onReplaceCell={(row, col, newRaw) => {
            if (checkProtected()) return;
            const k = cellKey(row, col);
            updateActiveSheet((s) => ({
              ...s,
              cells: { ...s.cells, [k]: { ...(s.cells[k] || { raw: '' }), raw: newRaw } },
            }));
          }}
          onReplaceAll={(findText, replaceText) => {
            if (checkProtected() || !findText) return 0;
            let count = 0;
            const regex = new RegExp(findText.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
            updateActiveSheet((s) => {
              const nextCells = { ...s.cells };
              for (const [k, cell] of Object.entries(nextCells)) {
                if (cell && regex.test(cell.raw)) {
                  count++;
                  nextCells[k] = { ...cell, raw: cell.raw.replace(regex, replaceText) };
                }
              }
              return { ...s, cells: nextCells };
            });
            return count;
          }}
        />
      )}

      {functionModalCat !== undefined && (
        <InsertFunctionModal
          initialCategory={functionModalCat || undefined}
          onClose={() => setFunctionModalCat(undefined)}
          onInsert={(prefix) => {
            setEditValue(prefix);
            setIsEditing(true);
          }}
        />
      )}

      {showConditionalModal && (
        <ConditionalFormattingModal
          selection={selection}
          rules={activeSheet.conditionalRules}
          onClose={() => setShowConditionalModal(false)}
          onAddRule={(rule: ConditionalRule) =>
            updateActiveSheet((s) => ({
              ...s,
              conditionalRules: [...s.conditionalRules, rule],
            }))
          }
          onDeleteRule={(id) =>
            updateActiveSheet((s) => ({
              ...s,
              conditionalRules: s.conditionalRules.filter((r) => r.id !== id),
            }))
          }
        />
      )}

      {showValidationModal && (
        <DataValidationModal
          selection={selection}
          currentValidation={activeSheet.cells[cellKey(activeCell.row, activeCell.col)]?.validation}
          onClose={() => setShowValidationModal(false)}
          onApply={(validation?: DataValidation) => {
            if (checkProtected()) return;
            const norm = normalizeRange(selection);
            updateActiveSheet((s) => {
              const nextCells = { ...s.cells };
              for (let r = norm.startRow; r <= norm.endRow; r++) {
                for (let c = norm.startCol; c <= norm.endCol; c++) {
                  const k = cellKey(r, c);
                  const cur = nextCells[k] || { raw: '' };
                  nextCells[k] = { ...cur, validation };
                }
              }
              return { ...s, cells: nextCells };
            });
          }}
        />
      )}

      {showPivotModal && (
        <PivotTableModal
          sheet={activeSheet}
          evaluatedMap={activeEvaluatedMap}
          onClose={() => setShowPivotModal(false)}
          onGeneratePivot={handleGeneratePivot}
        />
      )}

      {showCommentModal && (
        <SimplePromptModal
          title="Comentário / Nota da Célula"
          label={`Nota para ${colIndexToLetter(activeCell.col)}${activeCell.row + 1}:`}
          placeholder="Digite uma observação..."
          initialValue={activeSheet.cells[cellKey(activeCell.row, activeCell.col)]?.comment || ''}
          onClose={() => setShowCommentModal(false)}
          onConfirm={(val) => {
            const k = cellKey(activeCell.row, activeCell.col);
            updateActiveSheet((s) => ({
              ...s,
              cells: {
                ...s.cells,
                [k]: { ...(s.cells[k] || { raw: '' }), comment: val.trim() || undefined },
              },
            }));
          }}
        />
      )}

      {showHyperlinkModal && (
        <SimplePromptModal
          title="Inserir Hiperlink"
          label={`URL de destino para ${colIndexToLetter(activeCell.col)}${activeCell.row + 1}:`}
          placeholder="https://exemplo.com.br"
          initialValue={
            activeSheet.cells[cellKey(activeCell.row, activeCell.col)]?.hyperlink || 'https://'
          }
          onClose={() => setShowHyperlinkModal(false)}
          onConfirm={(url) => {
            const safeUrl = sanitizeHyperlink(url);
            if (url.trim() && !safeUrl) {
              showToast('URL inválida ou esquema não permitido.');
              return;
            }
            const k = cellKey(activeCell.row, activeCell.col);
            updateActiveSheet((s) => {
              const cur = s.cells[k] || { raw: safeUrl || '' };
              return {
                ...s,
                cells: {
                  ...s.cells,
                  [k]: { ...cur, raw: cur.raw || safeUrl || '', hyperlink: safeUrl },
                },
              };
            });
          }}
        />
      )}

      {showTextToColsModal && (
        <SimplePromptModal
          title="Texto para Colunas"
          label="Caractere delimitador para separar a coluna selecionada:"
          placeholder="Ex: , ou ; ou -"
          initialValue=";"
          confirmLabel="Dividir Colunas"
          onClose={() => setShowTextToColsModal(false)}
          onConfirm={handleTextToColumns}
        />
      )}

      {showStatsModal && (
        <SheetStatsModal
          sheet={activeSheet}
          evaluatedMap={activeEvaluatedMap}
          onClose={() => setShowStatsModal(false)}
        />
      )}

      {pendingDeleteSheetId && (
        <ConfirmActionModal
          title="Excluir aba"
          message={`Deseja realmente excluir a aba "${
            workbook.sheets.find((s) => s.id === pendingDeleteSheetId)?.name ?? ''
          }"? Você poderá desfazer com Ctrl+Z caso precise recuperá-la.`}
          confirmLabel="Excluir aba"
          danger
          onClose={() => setPendingDeleteSheetId(null)}
          onConfirm={() => {
            const targetId = pendingDeleteSheetId;
            const targetName = workbook.sheets.find((s) => s.id === targetId)?.name ?? '';
            commitWorkbookChange((w) => {
              if (w.sheets.length <= 1) return w;
              const remaining = w.sheets.filter((s) => s.id !== targetId);
              return {
                ...w,
                sheets: remaining,
                activeSheetId: w.activeSheetId === targetId ? remaining[0].id : w.activeSheetId,
              };
            });
            setIsEditing(false);
            setSelectedChartId(null);
            setActiveCell({ row: 0, col: 0 });
            setSelection({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
            showToast(`Aba "${targetName}" excluída`);
          }}
        />
      )}

      {showVersionHistory && (
        <VersionHistoryModal
          versions={versionSnapshots}
          onClose={() => setShowVersionHistory(false)}
          onCreateSnapshot={(reason) => {
            void defaultWorkbookRepository
              .createVersionSnapshot(workbook, reason, { force: true })
              .then(() => refreshVersions())
              .then(() => showToast('Versão salva no histórico'));
          }}
          onRestoreVersion={(id) => {
            void (async () => {
              await defaultWorkbookRepository.createVersionSnapshot(
                workbook,
                'Antes de restaurar versão',
                { force: true }
              );
              const restored = await defaultWorkbookRepository.restoreVersion(id);
              if (!restored) {
                showToast('Não foi possível localizar a versão selecionada.');
                return;
              }
              commitWorkbookChange(() => restored);
              setIsEditing(false);
              setSelectedChartId(null);
              setActiveCell({ row: 0, col: 0 });
              setSelection({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
              setShowVersionHistory(false);
              await refreshVersions();
              showToast('Versão restaurada (reversível com Ctrl+Z)');
            })();
          }}
          onDeleteVersion={(id) => {
            void defaultWorkbookRepository
              .deleteVersion(id)
              .then(() => refreshVersions());
          }}
          onExportJsonBackup={() => {
            downloadWorkbookBackupJson(workbook);
            showToast('Backup .json exportado');
          }}
          onImportJsonBackup={() => backupInputRef.current?.click()}
        />
      )}

      {/* Subtle Action Feedback Toast */}
      {toast && (
        <div className="no-print pointer-events-none fixed right-5 bottom-14 z-50 rounded-lg border border-sky-200 bg-sky-900 px-3.5 py-2 text-xs font-medium text-white shadow-lg">
          {toast}
        </div>
      )}
    </div>
  );
}

export default App;
