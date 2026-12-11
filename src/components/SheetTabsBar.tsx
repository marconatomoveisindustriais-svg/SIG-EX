import React, { useEffect, useRef, useState } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  Copy,
  Lock,
  Minus,
  Palette,
  Pencil,
  Plus,
  Trash2,
  Unlock,
  X,
} from 'lucide-react';
import { EvaluatedCell, SelectionRange, Sheet } from '../types/spreadsheet';
import { cellKey, normalizeRange } from '../utils/cellCoords';

const TAB_COLORS = [
  { label: 'Sem cor', value: '' },
  { label: 'Azul Celeste', value: '#0EA5E9' },
  { label: 'Azul Oceano', value: '#0284C7' },
  { label: 'Verde', value: '#10B981' },
  { label: 'Âmbar', value: '#F59E0B' },
  { label: 'Vermelho', value: '#EF4444' },
  { label: 'Roxo', value: '#8B5CF6' },
  { label: 'Ardósia', value: '#64748B' },
];

interface SheetTabsBarProps {
  sheets: Sheet[];
  activeSheetId: string;
  selection: SelectionRange;
  evaluatedMap: Record<string, EvaluatedCell>;
  zoom: number;
  onSelectSheet: (id: string) => void;
  onAddSheet: () => void;
  onRenameSheet: (id: string, name: string) => void;
  onDuplicateSheet: (id: string) => void;
  onDeleteSheet: (id: string) => void;
  onMoveSheet: (id: string, direction: 'left' | 'right') => void;
  onChangeTabColor: (id: string, color?: string) => void;
  onChangeZoom: (zoom: number) => void;
  onToggleProtect: () => void;
}

export const SheetTabsBar: React.FC<SheetTabsBarProps> = ({
  sheets,
  activeSheetId,
  selection,
  evaluatedMap,
  zoom,
  onSelectSheet,
  onAddSheet,
  onRenameSheet,
  onDuplicateSheet,
  onDeleteSheet,
  onMoveSheet,
  onChangeTabColor,
  onChangeZoom,
  onToggleProtect,
}) => {
  const [editingTabId, setEditingTabId] = useState<string | null>(null);
  const [editingName, setEditingName] = useState('');
  const [tabMenu, setTabMenu] = useState<{ id: string; left: number; bottom: number } | null>(null);
  const tabMenuRef = useRef<HTMLDivElement>(null);
  const tabsScrollRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!tabMenu) return;
    const handleOutside = (e: MouseEvent) => {
      if (tabMenuRef.current && !tabMenuRef.current.contains(e.target as Node)) {
        setTabMenu(null);
      }
    };
    const handleEsc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setTabMenu(null);
    };
    window.addEventListener('mousedown', handleOutside);
    window.addEventListener('keydown', handleEsc);
    return () => {
      window.removeEventListener('mousedown', handleOutside);
      window.removeEventListener('keydown', handleEsc);
    };
  }, [tabMenu]);

  const activeSheet = sheets.find((s) => s.id === activeSheetId) || sheets[0];

  // Calculate quick selection statistics (like Excel's status bar)
  const norm = normalizeRange(selection);
  let nonEmptyCount = 0;
  const nums: number[] = [];
  const totalCells = (norm.endRow - norm.startRow + 1) * (norm.endCol - norm.startCol + 1);
  if (totalCells <= 2500) {
    for (let r = norm.startRow; r <= norm.endRow; r++) {
      for (let c = norm.startCol; c <= norm.endCol; c++) {
        const ev = evaluatedMap[cellKey(r, c)];
        if (ev && ev.value !== null && ev.value !== '') {
          nonEmptyCount++;
          if (typeof ev.value === 'number' && !isNaN(ev.value)) {
            nums.push(ev.value);
          }
        }
      }
    }
  }

  const sum = nums.reduce((a, b) => a + b, 0);
  const avg = nums.length > 0 ? sum / nums.length : 0;

  const commitTabRename = (id: string) => {
    const trimmed = editingName.trim();
    if (trimmed) onRenameSheet(id, trimmed);
    setEditingTabId(null);
  };

  const menuSheetIdx = tabMenu ? sheets.findIndex((s) => s.id === tabMenu.id) : -1;
  const menuSheet = menuSheetIdx >= 0 ? sheets[menuSheetIdx] : null;

  return (
    <div className="no-print flex flex-col border-t border-sky-200 bg-[#F0F7FF]">
      {/* Sheet Tabs Row */}
      <div className="flex items-center justify-between border-b border-sky-100 px-3 py-0.5">
        <div className="flex min-w-0 flex-1 items-center gap-1">
          <div className="flex shrink-0 items-center">
            <button
              type="button"
              onClick={() => tabsScrollRef.current?.scrollBy({ left: -140, behavior: 'smooth' })}
              title="Rolar abas para a esquerda"
              className="rounded p-0.5 text-slate-500 hover:bg-sky-200/60 hover:text-sky-800"
            >
              <ChevronLeft className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              onClick={() => tabsScrollRef.current?.scrollBy({ left: 140, behavior: 'smooth' })}
              title="Rolar abas para a direita"
              className="rounded p-0.5 text-slate-500 hover:bg-sky-200/60 hover:text-sky-800"
            >
              <ChevronRight className="h-3.5 w-3.5" />
            </button>
          </div>

          <div
            ref={tabsScrollRef}
            className="flex min-w-0 items-center gap-1 overflow-x-auto"
          >
            {sheets.map((sheet) => {
              const isActive = sheet.id === activeSheetId;
              const isRenaming = editingTabId === sheet.id;
              return (
                <div key={sheet.id} className="relative flex shrink-0 items-center">
                  {isRenaming ? (
                    <input
                      autoFocus
                      value={editingName}
                      onChange={(e) => setEditingName(e.target.value)}
                      onBlur={() => commitTabRename(sheet.id)}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          e.preventDefault();
                          commitTabRename(sheet.id);
                        } else if (e.key === 'Escape') {
                          e.preventDefault();
                          setEditingTabId(null);
                        }
                      }}
                      className="w-32 rounded border border-sky-400 bg-white px-2 py-1 text-xs font-medium text-slate-900 outline-none"
                    />
                  ) : (
                    <button
                      type="button"
                      onClick={() => onSelectSheet(sheet.id)}
                      onDoubleClick={() => {
                        setEditingTabId(sheet.id);
                        setEditingName(sheet.name);
                      }}
                      onContextMenu={(e) => {
                        e.preventDefault();
                        const rect = e.currentTarget.getBoundingClientRect();
                        setTabMenu({
                          id: sheet.id,
                          left: Math.max(8, Math.min(rect.left, window.innerWidth - 220)),
                          bottom: window.innerHeight - rect.top + 4,
                        });
                      }}
                      style={
                        sheet.tabColor
                          ? { borderBottomColor: sheet.tabColor, borderBottomWidth: '2px' }
                          : undefined
                      }
                      className={`group flex items-center gap-1.5 rounded-t-md border py-1 pl-3 ${
                        sheets.length > 1 ? 'pr-1.5' : 'pr-3'
                      } text-xs font-medium whitespace-nowrap transition-colors ${
                        isActive
                          ? 'border-sky-300 border-b-white bg-white text-sky-800 shadow-xs'
                          : 'border-transparent text-slate-600 hover:bg-sky-100/70 hover:text-slate-900'
                      }`}
                    >
                      {sheet.tabColor && (
                        <span
                          className="h-2 w-2 rounded-full"
                          style={{ backgroundColor: sheet.tabColor }}
                        />
                      )}
                      <span>{sheet.name}</span>
                      {sheets.length > 1 && (
                        <span
                          role="button"
                          tabIndex={-1}
                          title={`Excluir aba "${sheet.name}"`}
                          aria-label={`Excluir aba ${sheet.name}`}
                          onClick={(e) => {
                            e.stopPropagation();
                            onDeleteSheet(sheet.id);
                          }}
                          className={`ml-0.5 rounded p-0.5 transition-opacity hover:bg-rose-100 hover:text-rose-600 ${
                            isActive
                              ? 'text-slate-400 opacity-100'
                              : 'text-slate-400 opacity-0 group-hover:opacity-100'
                          }`}
                        >
                          <X className="h-3 w-3" strokeWidth={2.2} />
                        </span>
                      )}
                    </button>
                  )}
                </div>
              );
            })}

            <button
              type="button"
              onClick={onAddSheet}
              title="Nova Planilha"
              className="ml-1 flex h-6 w-6 shrink-0 items-center justify-center rounded-md text-sky-700 transition-colors hover:bg-sky-200/70"
            >
              <Plus className="h-3.5 w-3.5" strokeWidth={2} />
            </button>
            {sheets.length > 1 && activeSheet && (
              <button
                type="button"
                onClick={() => onDeleteSheet(activeSheet.id)}
                title={`Excluir aba atual (${activeSheet.name})`}
                className="flex h-6 w-6 shrink-0 items-center justify-center rounded-md text-slate-500 transition-colors hover:bg-rose-100 hover:text-rose-600"
              >
                <Trash2 className="h-3.5 w-3.5" strokeWidth={1.8} />
              </button>
            )}
          </div>
        </div>

        <span className="hidden shrink-0 pl-3 text-[11px] text-slate-400 md:inline">
          Clique duplo para renomear · Clique direito para opções
        </span>
      </div>

      {/* Fixed Tab Context Menu (never clipped by overflow-x-auto) */}
      {tabMenu && menuSheet && (
        <div
          ref={tabMenuRef}
          style={{ left: tabMenu.left, bottom: tabMenu.bottom }}
          onMouseDown={(e) => e.stopPropagation()}
          className="fixed z-50 w-52 rounded-lg border border-sky-200 bg-white py-1.5 shadow-xl"
        >
          <button
            type="button"
            onClick={() => {
              setEditingTabId(menuSheet.id);
              setEditingName(menuSheet.name);
              setTabMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-1.5 text-left text-xs text-slate-700 hover:bg-sky-50"
          >
            <Pencil className="h-3.5 w-3.5 text-sky-600" />
            Renomear aba
          </button>
          <button
            type="button"
            onClick={() => {
              onDuplicateSheet(menuSheet.id);
              setTabMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-1.5 text-left text-xs text-slate-700 hover:bg-sky-50"
          >
            <Copy className="h-3.5 w-3.5 text-sky-600" />
            Duplicar aba
          </button>
          <button
            type="button"
            disabled={menuSheetIdx <= 0}
            onClick={() => {
              onMoveSheet(menuSheet.id, 'left');
              setTabMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-1.5 text-left text-xs text-slate-700 hover:bg-sky-50 disabled:cursor-not-allowed disabled:opacity-40"
          >
            <ChevronLeft className="h-3.5 w-3.5 text-sky-600" />
            Mover para a esquerda
          </button>
          <button
            type="button"
            disabled={menuSheetIdx >= sheets.length - 1}
            onClick={() => {
              onMoveSheet(menuSheet.id, 'right');
              setTabMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-1.5 text-left text-xs text-slate-700 hover:bg-sky-50 disabled:cursor-not-allowed disabled:opacity-40"
          >
            <ChevronRight className="h-3.5 w-3.5 text-sky-600" />
            Mover para a direita
          </button>

          <div className="my-1 border-t border-slate-100 px-3 py-1.5">
            <div className="mb-1.5 flex items-center gap-1.5 text-[11px] font-medium text-slate-500">
              <Palette className="h-3 w-3 text-sky-600" />
              Cor da aba
            </div>
            <div className="flex flex-wrap gap-1.5">
              {TAB_COLORS.map((tc) => (
                <button
                  key={tc.label}
                  type="button"
                  title={tc.label}
                  onClick={() => {
                    onChangeTabColor(menuSheet.id, tc.value || undefined);
                    setTabMenu(null);
                  }}
                  style={{ backgroundColor: tc.value || '#FFFFFF' }}
                  className={`h-4 w-4 rounded-full border transition-transform hover:scale-110 ${
                    (menuSheet.tabColor || '') === tc.value
                      ? 'border-sky-600 ring-2 ring-sky-300'
                      : 'border-slate-300'
                  }`}
                />
              ))}
            </div>
          </div>

          {sheets.length > 1 && (
            <>
              <div className="my-1 border-t border-slate-100" />
              <button
                type="button"
                onClick={() => {
                  onDeleteSheet(menuSheet.id);
                  setTabMenu(null);
                }}
                className="flex w-full items-center gap-2 px-3 py-1.5 text-left text-xs text-rose-600 hover:bg-rose-50"
              >
                <Trash2 className="h-3.5 w-3.5" />
                Excluir aba
              </button>
            </>
          )}
        </div>
      )}

      {/* Excel Status Bar */}
      <div className="flex items-center justify-between bg-[#E6F2FE] px-4 py-0.5 text-[11px] text-slate-600">
        <div className="flex items-center gap-3">
          <span className="font-medium text-sky-900">
            {activeSheet?.protected ? 'Modo Somente Leitura' : 'Pronto'}
          </span>
          <button
            type="button"
            onClick={onToggleProtect}
            title={activeSheet?.protected ? 'Desproteger planilha' : 'Proteger planilha'}
            className="flex items-center gap-1 rounded px-1.5 py-0.5 text-[11px] text-sky-700 transition-colors hover:bg-sky-200/60"
          >
            {activeSheet?.protected ? (
              <>
                <Lock className="h-3 w-3" /> Protegida
              </>
            ) : (
              <>
                <Unlock className="h-3 w-3" /> Editável
              </>
            )}
          </button>
        </div>

        {/* Live Selection Summary + Zoom */}
        <div className="flex items-center gap-5">
          {nonEmptyCount > 1 && (
            <div className="tabular-nums flex items-center gap-3 text-slate-700">
              {nums.length > 0 && (
                <span>
                  Média:{' '}
                  <strong className="font-semibold text-sky-900">
                    {avg.toLocaleString('pt-BR', { maximumFractionDigits: 2 })}
                  </strong>
                </span>
              )}
              <span>
                Contagem: <strong className="font-semibold text-sky-900">{nonEmptyCount}</strong>
              </span>
              {nums.length > 0 && (
                <span>
                  Soma:{' '}
                  <strong className="font-semibold text-sky-900">
                    {sum.toLocaleString('pt-BR', { maximumFractionDigits: 2 })}
                  </strong>
                </span>
              )}
            </div>
          )}

          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={() => onChangeZoom(Math.max(60, zoom - 10))}
              title="Diminuir zoom"
              className="rounded p-0.5 text-slate-600 hover:bg-sky-200/70"
            >
              <Minus className="h-3 w-3" />
            </button>
            <input
              type="range"
              min={60}
              max={150}
              step={5}
              value={zoom}
              onChange={(e) => onChangeZoom(Number(e.target.value))}
              className="h-1 w-20 cursor-pointer accent-sky-600"
            />
            <button
              type="button"
              onClick={() => onChangeZoom(Math.min(150, zoom + 10))}
              title="Aumentar zoom"
              className="rounded p-0.5 text-slate-600 hover:bg-sky-200/70"
            >
              <Plus className="h-3 w-3" />
            </button>
            <button
              type="button"
              onClick={() => onChangeZoom(100)}
              title="Restaurar 100%"
              className="tabular-nums w-10 text-right font-medium text-sky-900 hover:underline"
            >
              {zoom}%
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
