import React, { useEffect, useRef, useState } from 'react';
import { Check, FunctionSquare, X } from 'lucide-react';
import { FUNCTION_CATALOG, FunctionDef } from '../engine/catalog';
import { SelectionRange } from '../types/spreadsheet';
import { parseA1Range, rangeToA1 } from '../utils/cellCoords';

interface FormulaBarProps {
  selection: SelectionRange;
  activeCell: { row: number; col: number };
  formulaValue: string;
  isEditing: boolean;
  onStartEdit: () => void;
  onChangeFormula: (val: string) => void;
  onCommitEdit: () => void;
  onCancelEdit: () => void;
  onOpenFunctionModal: () => void;
  onNavigateRange: (range: SelectionRange) => void;
}

export const FormulaBar: React.FC<FormulaBarProps> = ({
  selection,
  activeCell,
  formulaValue,
  isEditing,
  onStartEdit,
  onChangeFormula,
  onCommitEdit,
  onCancelEdit,
  onOpenFunctionModal,
  onNavigateRange,
}) => {
  const [nameBoxText, setNameBoxText] = useState('');
  const [nameFocused, setNameFocused] = useState(false);
  const [suggestions, setSuggestions] = useState<FunctionDef[]>([]);
  const [selectedSuggIdx, setSelectedSuggIdx] = useState(0);
  const inputRef = useRef<HTMLInputElement>(null);

  const displayAddress = rangeToA1({
    startRow: activeCell.row,
    startCol: activeCell.col,
    endRow:
      selection.startRow === selection.endRow && selection.startCol === selection.endCol
        ? activeCell.row
        : selection.endRow,
    endCol:
      selection.startRow === selection.endRow && selection.startCol === selection.endCol
        ? activeCell.col
        : selection.endCol,
  });

  useEffect(() => {
    if (!nameFocused) {
      setNameBoxText(displayAddress);
    }
  }, [displayAddress, nameFocused]);

  // Autocomplete function names when typing after '='
  useEffect(() => {
    if (!isEditing || !formulaValue.startsWith('=')) {
      setSuggestions([]);
      return;
    }
    const match = formulaValue.match(/(?:^|[=+\-*/;(,\s])([A-Za-zÀ-ÿ.]{1,20})$/);
    if (match && match[1]) {
      const q = match[1].toUpperCase();
      const hits = FUNCTION_CATALOG.filter((f) => f.name.startsWith(q)).slice(0, 6);
      setSuggestions(hits);
      setSelectedSuggIdx(0);
    } else {
      setSuggestions([]);
    }
  }, [formulaValue, isEditing]);

  const applySuggestion = (fn: FunctionDef) => {
    const updated = formulaValue.replace(/([A-Za-zÀ-ÿ.]{1,20})$/, `${fn.name}(`);
    onChangeFormula(updated);
    setSuggestions([]);
    inputRef.current?.focus();
  };

  const handleNameKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter') {
      const parsed = parseA1Range(nameBoxText);
      if (parsed) {
        onNavigateRange(parsed);
      } else {
        setNameBoxText(displayAddress);
      }
      (e.target as HTMLInputElement).blur();
    } else if (e.key === 'Escape') {
      setNameBoxText(displayAddress);
      (e.target as HTMLInputElement).blur();
    }
  };

  return (
    <div className="no-print relative flex h-8 items-center gap-1.5 border-b border-sky-200/80 bg-[#F4F9FF] px-3 text-sm">
      {/* Caixa de Nome (Name Box) */}
      <input
        type="text"
        value={nameFocused ? nameBoxText : displayAddress}
        onFocus={() => {
          setNameFocused(true);
          setNameBoxText(displayAddress);
        }}
        onBlur={() => setNameFocused(false)}
        onChange={(e) => setNameBoxText(e.target.value.toUpperCase())}
        onKeyDown={handleNameKeyDown}
        title="Caixa de Nome — digite uma célula ou intervalo (ex: A1:D10)"
        className="font-mono-grid h-6 w-20 shrink-0 rounded border border-sky-200/90 bg-white px-2 text-center text-[11px] font-semibold text-sky-900 outline-none transition-colors focus:border-sky-400"
      />

      {/* Action controls: Cancel / Confirm / fx */}
      <div className="flex items-center gap-0.5 pr-1">
        <button
          type="button"
          onClick={onCancelEdit}
          disabled={!isEditing}
          title="Cancelar (Esc)"
          className={`rounded p-0.5 transition-colors ${
            isEditing
              ? 'text-rose-500 hover:bg-rose-50'
              : 'cursor-default text-slate-300'
          }`}
        >
          <X className="h-3.5 w-3.5" strokeWidth={2} />
        </button>
        <button
          type="button"
          onClick={onCommitEdit}
          disabled={!isEditing}
          title="Confirmar (Enter)"
          className={`rounded p-0.5 transition-colors ${
            isEditing
              ? 'text-sky-600 hover:bg-sky-50'
              : 'cursor-default text-slate-300'
          }`}
        >
          <Check className="h-3.5 w-3.5" strokeWidth={2} />
        </button>
        <button
          type="button"
          onClick={onOpenFunctionModal}
          title="Inserir Função (fx)"
          className="ml-0.5 flex items-center gap-1 rounded px-1 py-0.5 text-xs font-semibold text-sky-600 transition-colors hover:bg-sky-100/70"
        >
          <FunctionSquare className="h-3.5 w-3.5" strokeWidth={1.75} />
        </button>
      </div>

      {/* Formula Input */}
      <div className="relative flex-1">
        <input
          ref={inputRef}
          type="text"
          value={formulaValue}
          onFocus={() => {
            if (!isEditing) onStartEdit();
          }}
          onChange={(e) => {
            if (!isEditing) onStartEdit();
            onChangeFormula(e.target.value);
          }}
          onKeyDown={(e) => {
            if (suggestions.length > 0) {
              if (e.key === 'ArrowDown') {
                e.preventDefault();
                setSelectedSuggIdx((i) => (i + 1) % suggestions.length);
                return;
              }
              if (e.key === 'ArrowUp') {
                e.preventDefault();
                setSelectedSuggIdx((i) => (i - 1 + suggestions.length) % suggestions.length);
                return;
              }
              if (e.key === 'Tab') {
                e.preventDefault();
                applySuggestion(suggestions[selectedSuggIdx]);
                return;
              }
            }
            if (e.key === 'Enter') {
              e.preventDefault();
              setSuggestions([]);
              onCommitEdit();
            } else if (e.key === 'Escape') {
              e.preventDefault();
              setSuggestions([]);
              onCancelEdit();
            }
          }}
          placeholder="Digite um valor ou fórmula iniciando com = (ex: =SOMA(E2:E15))"
          className="font-mono-grid h-6 w-full rounded border border-sky-200/80 bg-white px-2.5 text-xs text-slate-800 outline-none placeholder:font-sans placeholder:text-slate-400 focus:border-sky-400 focus:ring-1 focus:ring-sky-200"
        />

        {/* Function Autocomplete Dropdown */}
        {suggestions.length > 0 && (
          <div className="absolute top-full left-0 z-50 mt-1 w-96 rounded-lg border border-sky-200 bg-white py-1 shadow-lg">
            {suggestions.map((fn, idx) => (
              <button
                key={fn.name}
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  applySuggestion(fn);
                }}
                className={`flex w-full items-start justify-between gap-3 px-3 py-1.5 text-left text-xs transition-colors ${
                  idx === selectedSuggIdx ? 'bg-sky-50 text-sky-900' : 'text-slate-700 hover:bg-slate-50'
                }`}
              >
                <div>
                  <span className="font-mono-grid font-semibold text-sky-700">{fn.name}</span>
                  <span className="ml-2 text-[11px] text-slate-400">{fn.category}</span>
                  <p className="mt-0.5 line-clamp-1 text-[11px] text-slate-500">{fn.description}</p>
                </div>
                <span className="font-mono-grid shrink-0 text-[10px] text-slate-400">Tab</span>
              </button>
            ))}
          </div>
        )}
      </div>
    </div>
  );
};
