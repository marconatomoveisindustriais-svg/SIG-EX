import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowLeft,
  Download,
  FileJson,
  FilePlus2,
  FileSpreadsheet,
  FolderOpen,
  History,
  Printer,
  RotateCcw,
  Save,
  Search,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { FUNCTION_CATALOG } from '../engine/catalog';
import {
  ConditionalRule,
  DataValidation,
  EvaluatedCell,
  PivotAggregation,
  SelectionRange,
  Sheet,
} from '../types/spreadsheet';
import { cellKey, colIndexToLetter, normalizeRange, rangeToA1 } from '../utils/cellCoords';
import { WorkbookVersionSnapshot } from '../utils/workbookStorage';

const ModalShell: React.FC<{
  title: string;
  onClose: () => void;
  widthClass?: string;
  children: React.ReactNode;
}> = ({ title, onClose, widthClass = 'max-w-lg', children }) => {
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  return (
    <div
      onMouseDown={onClose}
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/35 p-4 backdrop-blur-[1px]"
    >
      <div
        onMouseDown={(e) => e.stopPropagation()}
        className={`w-full ${widthClass} rounded-xl border border-sky-200 bg-white shadow-2xl`}
      >
        <div className="flex items-center justify-between border-b border-sky-100 bg-[#F4F9FF] px-5 py-3 rounded-t-xl">
          <h2 className="text-sm font-semibold text-sky-950">{title}</h2>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md p-1 text-slate-400 transition-colors hover:bg-sky-100 hover:text-slate-700"
          >
            <X className="h-4 w-4" />
          </button>
        </div>
        <div className="p-5">{children}</div>
      </div>
    </div>
  );
};

/* 1. FILE BACKSTAGE (Arquivo) */
export const FileBackstageModal: React.FC<{
  workbookTitle: string;
  lastSavedAt?: string;
  storageBackend?: string;
  storageError?: string | null;
  onClose: () => void;
  onNewTemplate: (tpl: 'blank' | 'inventory' | 'finance') => void;
  onImportFile: () => void;
  onSaveNow: () => void;
  onExportXlsx: () => void;
  onExportCsv: (delimiter: ';' | ',' | '\t') => void;
  onExportJsonBackup: () => void;
  onImportJsonBackup: () => void;
  onOpenVersionHistory: () => void;
  onPrint: () => void;
}> = ({
  workbookTitle,
  lastSavedAt,
  storageBackend,
  storageError,
  onClose,
  onNewTemplate,
  onImportFile,
  onSaveNow,
  onExportXlsx,
  onExportCsv,
  onExportJsonBackup,
  onImportJsonBackup,
  onOpenVersionHistory,
  onPrint,
}) => {
  const [csvDelimiter, setCsvDelimiter] = useState<';' | ',' | '\t'>(';');

  return (
    <div className="fixed inset-0 z-50 flex bg-white">
      {/* Left Sky Sidebar */}
      <div className="flex w-72 flex-col justify-between overflow-y-auto bg-sky-700 p-5 text-white">
        <div>
          <button
            type="button"
            onClick={onClose}
            className="mb-5 flex items-center gap-2 rounded-lg bg-sky-600/80 px-3 py-2 text-xs font-medium hover:bg-sky-600"
          >
            <ArrowLeft className="h-4 w-4" />
            Voltar à Planilha
          </button>

          <div className="space-y-1">
            <button
              type="button"
              onClick={() => {
                onSaveNow();
                onClose();
              }}
              className="flex w-full items-center gap-3 rounded-lg px-3 py-2 text-left text-xs font-medium hover:bg-sky-600"
            >
              <Save className="h-4 w-4 shrink-0" /> Salvar Agora
            </button>
            <button
              type="button"
              onClick={() => {
                onClose();
                onOpenVersionHistory();
              }}
              className="flex w-full items-center gap-3 rounded-lg px-3 py-2 text-left text-xs font-medium hover:bg-sky-600"
            >
              <History className="h-4 w-4 shrink-0" /> Histórico de Versões
            </button>
            <button
              type="button"
              onClick={() => {
                onImportFile();
                onClose();
              }}
              className="flex w-full items-center gap-3 rounded-lg px-3 py-2 text-left text-xs font-medium hover:bg-sky-600"
            >
              <FolderOpen className="h-4 w-4 shrink-0" /> Abrir / Importar (.xlsx, .xls, .csv)
            </button>
            <button
              type="button"
              onClick={() => {
                onExportXlsx();
                onClose();
              }}
              className="flex w-full items-center gap-3 rounded-lg px-3 py-2 text-left text-xs font-medium hover:bg-sky-600"
            >
              <Download className="h-4 w-4 shrink-0" /> Exportar como Excel (.xlsx)
            </button>
            <div className="rounded-lg px-3 py-2 hover:bg-sky-600/40">
              <button
                type="button"
                onClick={() => {
                  onExportCsv(csvDelimiter);
                  onClose();
                }}
                className="flex w-full items-center gap-3 text-left text-xs font-medium"
              >
                <Download className="h-4 w-4 shrink-0" /> Exportar como CSV (.csv)
              </button>
              <div className="mt-1.5 flex items-center gap-1 pl-7 text-[10px] text-sky-100">
                <span className="opacity-80">Separador:</span>
                {([';', ',', '\t'] as const).map((sep) => (
                  <button
                    key={sep}
                    type="button"
                    onClick={() => setCsvDelimiter(sep)}
                    className={`rounded px-1.5 py-0.5 font-mono-grid transition-colors ${
                      csvDelimiter === sep
                        ? 'bg-white font-semibold text-sky-800'
                        : 'bg-sky-800/70 text-sky-100 hover:bg-sky-600'
                    }`}
                  >
                    {sep === '\t' ? 'Tab' : sep}
                  </button>
                ))}
              </div>
            </div>

            <div className="my-2 border-t border-sky-600/70 pt-2">
              <button
                type="button"
                onClick={() => {
                  onExportJsonBackup();
                  onClose();
                }}
                className="flex w-full items-center gap-3 rounded-lg px-3 py-2 text-left text-xs font-medium hover:bg-sky-600"
              >
                <FileJson className="h-4 w-4 shrink-0" /> Exportar Backup (.json)
              </button>
              <button
                type="button"
                onClick={() => {
                  onImportJsonBackup();
                  onClose();
                }}
                className="flex w-full items-center gap-3 rounded-lg px-3 py-2 text-left text-xs font-medium hover:bg-sky-600"
              >
                <Upload className="h-4 w-4 shrink-0" /> Restaurar Backup (.json)
              </button>
            </div>

            <button
              type="button"
              onClick={() => {
                onClose();
                setTimeout(onPrint, 100);
              }}
              className="flex w-full items-center gap-3 rounded-lg px-3 py-2 text-left text-xs font-medium hover:bg-sky-600"
            >
              <Printer className="h-4 w-4 shrink-0" /> Imprimir / PDF
            </button>
          </div>
        </div>

      <div className="mt-4 border-t border-sky-600 pt-4 text-[11px] text-sky-100">
        <p className="truncate font-semibold text-white">{workbookTitle}</p>
        {lastSavedAt && <p className="mt-1 opacity-85">Salvo às {lastSavedAt}</p>}
        {storageBackend && (
          <p className="mt-0.5 opacity-75">Armazenamento: {storageBackend}</p>
        )}
        {storageError && (
          <p className="mt-1.5 flex items-start gap-1 rounded bg-rose-900/50 p-1.5 text-[10px] text-rose-100">
            <AlertTriangle className="mt-0.5 h-3 w-3 shrink-0" />
            <span>{storageError}</span>
          </p>
        )}
      </div>
    </div>

    {/* Right Templates Gallery */}
    <div className="flex-1 overflow-y-auto bg-[#F4F8FD] p-10">
      <h1 className="text-xl font-bold text-slate-900">Novo Arquivo ou Modelo</h1>
      <p className="mt-1 text-sm text-slate-500">
        Inicie uma pasta de trabalho em branco ou utilize um modelo estruturado.
      </p>

      <div className="mt-8 grid max-w-4xl grid-cols-1 gap-5 md:grid-cols-3">
        <button
          type="button"
          onClick={() => {
            onNewTemplate('blank');
            onClose();
          }}
          className="group flex flex-col items-start rounded-xl border border-sky-200 bg-white p-5 text-left transition-all hover:border-sky-400 hover:shadow-md"
        >
          <div className="mb-4 flex h-11 w-11 items-center justify-center rounded-lg bg-sky-50 text-sky-600 group-hover:bg-sky-600 group-hover:text-white">
            <FilePlus2 className="h-5 w-5" />
          </div>
          <h3 className="text-sm font-semibold text-slate-900">Pasta em Branco</h3>
          <p className="mt-1 text-xs leading-relaxed text-slate-500">
            Grade limpa pronta para suas próprias fórmulas, tabelas e gráficos.
          </p>
        </button>

        <button
          type="button"
          onClick={() => {
            onNewTemplate('inventory');
            onClose();
          }}
          className="group flex flex-col items-start rounded-xl border border-sky-200 bg-white p-5 text-left transition-all hover:border-sky-400 hover:shadow-md"
        >
          <div className="mb-4 flex h-11 w-11 items-center justify-center rounded-lg bg-sky-100 text-sky-700 group-hover:bg-sky-600 group-hover:text-white">
            <FileSpreadsheet className="h-5 w-5" />
          </div>
          <h3 className="text-sm font-semibold text-slate-900">Controle de Estoque</h3>
          <p className="mt-1 text-xs leading-relaxed text-slate-500">
            SKU, ponto de pedido, alerta automático (SE), PROCV de movimentações e gráfico por categoria.
          </p>
        </button>

        <button
          type="button"
          onClick={() => {
            onNewTemplate('finance');
            onClose();
          }}
          className="group flex flex-col items-start rounded-xl border border-sky-200 bg-white p-5 text-left transition-all hover:border-sky-400 hover:shadow-md"
        >
          <div className="mb-4 flex h-11 w-11 items-center justify-center rounded-lg bg-sky-50 text-sky-600 group-hover:bg-sky-600 group-hover:text-white">
            <FileSpreadsheet className="h-5 w-5" />
          </div>
          <h3 className="text-sm font-semibold text-slate-900">Fluxo de Caixa Mensal</h3>
          <p className="mt-1 text-xs leading-relaxed text-slate-500">
            Receitas, custos fixos, variáveis, saldo líquido automático e evolução em gráfico de linha.
          </p>
        </button>
      </div>
    </div>
  </div>
  );
};

/* 2. FIND & REPLACE */
export const FindReplaceModal: React.FC<{
  sheet: Sheet;
  evaluatedMap: Record<string, EvaluatedCell>;
  onClose: () => void;
  onJumpToCell: (row: number, col: number) => void;
  onReplaceCell: (row: number, col: number, newRaw: string) => void;
  onReplaceAll: (findText: string, replaceText: string) => number;
}> = ({ sheet, evaluatedMap, onClose, onJumpToCell, onReplaceCell, onReplaceAll }) => {
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [matchIdx, setMatchIdx] = useState(0);
  const [feedback, setFeedback] = useState('');

  const matches = useMemo(() => {
    if (!findText) return [];
    const q = findText.toLowerCase();
    const list: { row: number; col: number; raw: string; formatted: string }[] = [];
    for (let r = 0; r < sheet.rowCount; r++) {
      for (let c = 0; c < sheet.colCount; c++) {
        const k = cellKey(r, c);
        const raw = sheet.cells[k]?.raw || '';
        const fmt = evaluatedMap[k]?.formatted || '';
        if (raw.toLowerCase().includes(q) || fmt.toLowerCase().includes(q)) {
          list.push({ row: r, col: c, raw, formatted: fmt });
        }
      }
    }
    return list;
  }, [findText, sheet, evaluatedMap]);

  const goNext = () => {
    if (matches.length === 0) {
      setFeedback('Nenhuma ocorrência encontrada.');
      return;
    }
    const idx = matchIdx % matches.length;
    const hit = matches[idx];
    onJumpToCell(hit.row, hit.col);
    setMatchIdx((idx + 1) % matches.length);
    setFeedback(`${idx + 1} de ${matches.length} em ${colIndexToLetter(hit.col)}${hit.row + 1}`);
  };

  const replaceCurrent = () => {
    if (matches.length === 0 || !findText) return;
    const idx = (matchIdx === 0 ? 0 : matchIdx - 1) % matches.length;
    const hit = matches[idx];
    const regex = new RegExp(findText.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
    const updated = hit.raw.replace(regex, replaceText);
    onReplaceCell(hit.row, hit.col, updated);
    setFeedback(`Substituído em ${colIndexToLetter(hit.col)}${hit.row + 1}`);
  };

  return (
    <ModalShell title="Localizar e Substituir" onClose={onClose} widthClass="max-w-md">
      <div className="space-y-3 text-xs">
        <div>
          <label className="mb-1 block font-medium text-slate-700">Localizar:</label>
          <input
            autoFocus
            type="text"
            value={findText}
            onChange={(e) => {
              setFindText(e.target.value);
              setMatchIdx(0);
              setFeedback('');
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') goNext();
            }}
            placeholder="Texto ou valor..."
            className="w-full rounded-lg border border-slate-200 px-3 py-2 outline-none focus:border-sky-400"
          />
        </div>
        <div>
          <label className="mb-1 block font-medium text-slate-700">Substituir por:</label>
          <input
            type="text"
            value={replaceText}
            onChange={(e) => setReplaceText(e.target.value)}
            placeholder="Novo texto..."
            className="w-full rounded-lg border border-slate-200 px-3 py-2 outline-none focus:border-sky-400"
          />
        </div>

        {feedback && <p className="text-[11px] font-medium text-sky-700">{feedback}</p>}

        <div className="flex flex-wrap items-center justify-end gap-2 pt-2">
          <button
            type="button"
            onClick={goNext}
            className="rounded-lg border border-sky-200 bg-sky-50 px-3 py-1.5 font-medium text-sky-800 hover:bg-sky-100"
          >
            Localizar Próxima
          </button>
          <button
            type="button"
            onClick={replaceCurrent}
            className="rounded-lg border border-slate-200 px-3 py-1.5 font-medium text-slate-700 hover:bg-slate-50"
          >
            Substituir
          </button>
          <button
            type="button"
            onClick={() => {
              const count = onReplaceAll(findText, replaceText);
              setFeedback(`${count} substituição(ões) realizada(s).`);
            }}
            className="rounded-lg bg-sky-600 px-3 py-1.5 font-medium text-white hover:bg-sky-700"
          >
            Substituir Tudo
          </button>
        </div>
      </div>
    </ModalShell>
  );
};

/* 3. INSERT FUNCTION (fx) */
export const InsertFunctionModal: React.FC<{
  initialCategory?: string;
  onClose: () => void;
  onInsert: (formulaPrefix: string) => void;
}> = ({ initialCategory, onClose, onInsert }) => {
  const [search, setSearch] = useState('');
  const [category, setCategory] = useState(initialCategory || 'Todas');
  const [selectedName, setSelectedName] = useState(FUNCTION_CATALOG[0].name);

  const categories = [
    'Todas',
    'Matemática',
    'Estatística',
    'Lógica',
    'Pesquisa',
    'Texto',
    'Data',
    'Financeira',
  ];

  const filtered = FUNCTION_CATALOG.filter((fn) => {
    const catOk = category === 'Todas' || fn.category === category;
    const q = search.toLowerCase();
    const searchOk =
      !q || fn.name.toLowerCase().includes(q) || fn.description.toLowerCase().includes(q);
    return catOk && searchOk;
  });

  const selectedFn =
    filtered.find((f) => f.name === selectedName) || filtered[0] || FUNCTION_CATALOG[0];

  return (
    <ModalShell title="Inserir Função (fx)" onClose={onClose} widthClass="max-w-xl">
      <div className="space-y-3 text-xs">
        <div className="flex gap-2">
          <div className="relative flex-1">
            <Search className="absolute top-2.5 left-2.5 h-3.5 w-3.5 text-slate-400" />
            <input
              autoFocus
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Pesquisar função (ex: SOMA, PROCV, SE)..."
              className="w-full rounded-lg border border-slate-200 py-2 pr-3 pl-8 outline-none focus:border-sky-400"
            />
          </div>
          <select
            value={category}
            onChange={(e) => setCategory(e.target.value)}
            className="rounded-lg border border-slate-200 px-3 py-2 outline-none focus:border-sky-400"
          >
            {categories.map((c) => (
              <option key={c} value={c}>
                {c}
              </option>
            ))}
          </select>
        </div>

        <div className="max-h-52 overflow-y-auto rounded-lg border border-slate-200 divide-y divide-slate-100">
          {filtered.map((fn) => (
            <button
              key={fn.name}
              type="button"
              onClick={() => setSelectedName(fn.name)}
              onDoubleClick={() => {
                onInsert(`=${fn.name}(`);
                onClose();
              }}
              className={`flex w-full items-center justify-between px-3 py-2 text-left transition-colors ${
                selectedFn?.name === fn.name ? 'bg-sky-50 text-sky-900' : 'hover:bg-slate-50'
              }`}
            >
              <div>
                <span className="font-mono-grid font-semibold text-sky-700">{fn.name}</span>
                <span className="ml-2 text-[11px] text-slate-400">{fn.category}</span>
              </div>
              <span className="font-mono-grid text-[11px] text-slate-500">{fn.syntax}</span>
            </button>
          ))}
        </div>

        {selectedFn && (
          <div className="rounded-lg border border-sky-100 bg-sky-50/60 p-3">
            <p className="font-mono-grid text-xs font-semibold text-sky-900">{selectedFn.syntax}</p>
            <p className="mt-1 text-xs text-slate-600">{selectedFn.description}</p>
            <p className="font-mono-grid mt-1.5 text-[11px] text-sky-700">
              Exemplo: {selectedFn.example}
            </p>
          </div>
        )}

        <div className="flex justify-end gap-2 pt-1">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg px-3 py-1.5 font-medium text-slate-600 hover:bg-slate-100"
          >
            Cancelar
          </button>
          <button
            type="button"
            onClick={() => {
              if (selectedFn) {
                onInsert(`=${selectedFn.name}(`);
                onClose();
              }
            }}
            className="rounded-lg bg-sky-600 px-4 py-1.5 font-medium text-white hover:bg-sky-700"
          >
            Inserir Função
          </button>
        </div>
      </div>
    </ModalShell>
  );
};

/* 4. CONDITIONAL FORMATTING */
export const ConditionalFormattingModal: React.FC<{
  selection: SelectionRange;
  rules: ConditionalRule[];
  onClose: () => void;
  onAddRule: (rule: ConditionalRule) => void;
  onDeleteRule: (id: string) => void;
}> = ({ selection, rules, onClose, onAddRule, onDeleteRule }) => {
  const [type, setType] = useState<ConditionalRule['type']>('greaterThan');
  const [value, setValue] = useState('');
  const [preset, setPreset] = useState<'rose' | 'amber' | 'mint' | 'sky'>('sky');

  const presets = {
    sky: { bg: '#E0F2FE', fg: '#0369A1', label: 'Azul Destaque' },
    mint: { bg: '#DCFCE7', fg: '#15803D', label: 'Verde Positivo' },
    amber: { bg: '#FEF3C7', fg: '#B45309', label: 'Âmbar Atenção' },
    rose: { bg: '#FEE2E2', fg: '#B91C1C', label: 'Vermelho Crítico' },
  };

  return (
    <ModalShell title="Formatação Condicional" onClose={onClose}>
      <div className="space-y-4 text-xs">
        <div className="rounded-lg border border-sky-100 bg-sky-50/50 p-3">
          <p className="mb-2 font-semibold text-sky-900">
            Nova regra para intervalo: <span className="font-mono-grid">{rangeToA1(selection)}</span>
          </p>
          <div className="grid grid-cols-2 gap-2">
            <select
              value={type}
              onChange={(e) => setType(e.target.value as ConditionalRule['type'])}
              className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 outline-none focus:border-sky-400"
            >
              <option value="greaterThan">É maior que</option>
              <option value="lessThan">É menor que</option>
              <option value="equal">É igual a</option>
              <option value="contains">Texto contém</option>
              <option value="duplicate">Valores duplicados</option>
            </select>

            <input
              type="text"
              disabled={type === 'duplicate'}
              value={value}
              onChange={(e) => setValue(e.target.value)}
              placeholder={type === 'duplicate' ? 'Automático' : 'Valor ou texto...'}
              className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 outline-none focus:border-sky-400 disabled:bg-slate-100"
            />
          </div>

          <div className="mt-2.5 flex items-center justify-between gap-2">
            <div className="flex items-center gap-1.5">
              {(Object.keys(presets) as Array<keyof typeof presets>).map((p) => (
                <button
                  key={p}
                  type="button"
                  onClick={() => setPreset(p)}
                  style={{ backgroundColor: presets[p].bg, color: presets[p].fg }}
                  className={`rounded px-2 py-1 text-[11px] font-semibold transition-all ${
                    preset === p ? 'ring-2 ring-sky-500' : 'opacity-80 hover:opacity-100'
                  }`}
                >
                  Aa
                </button>
              ))}
            </div>
            <button
              type="button"
              onClick={() => {
                onAddRule({
                  id: `cr-${Date.now()}`,
                  range: normalizeRange(selection),
                  type,
                  value,
                  backgroundColor: presets[preset].bg,
                  textColor: presets[preset].fg,
                  bold: true,
                });
                setValue('');
              }}
              className="rounded-lg bg-sky-600 px-3 py-1.5 font-medium text-white hover:bg-sky-700"
            >
              Adicionar Regra
            </button>
          </div>
        </div>

        <div>
          <p className="mb-1.5 font-semibold text-slate-700">Regras ativas nesta planilha ({rules.length})</p>
          <div className="max-h-44 space-y-1.5 overflow-y-auto">
            {rules.length === 0 ? (
              <p className="text-slate-400">Nenhuma regra configurada.</p>
            ) : (
              rules.map((r) => (
                <div
                  key={r.id}
                  className="flex items-center justify-between rounded-lg border border-slate-200 px-3 py-2"
                >
                  <div className="flex items-center gap-2">
                    <span
                      style={{ backgroundColor: r.backgroundColor, color: r.textColor }}
                      className="rounded px-2 py-0.5 text-[10px] font-bold"
                    >
                      Aa
                    </span>
                    <span className="font-mono-grid text-[11px] text-slate-600">
                      {rangeToA1(r.range)}
                    </span>
                    <span className="text-slate-700">
                      {r.type === 'duplicate' ? 'Duplicados' : `${r.type}: "${r.value}"`}
                    </span>
                  </div>
                  <button
                    type="button"
                    onClick={() => onDeleteRule(r.id)}
                    className="rounded p-1 text-slate-400 hover:bg-rose-50 hover:text-rose-600"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
              ))
            )}
          </div>
        </div>
      </div>
    </ModalShell>
  );
};

/* 5. DATA VALIDATION (Lista Suspensa) */
export const DataValidationModal: React.FC<{
  selection: SelectionRange;
  currentValidation?: DataValidation;
  onClose: () => void;
  onApply: (validation?: DataValidation) => void;
}> = ({ selection, currentValidation, onClose, onApply }) => {
  const [listText, setListText] = useState(
    currentValidation?.options?.join('; ') || 'Normal; Atenção; Repor Urgente'
  );

  return (
    <ModalShell title="Validação de Dados (Lista Suspensa)" onClose={onClose} widthClass="max-w-md">
      <div className="space-y-3 text-xs">
        <p className="text-slate-600">
          Intervalo selecionado: <strong className="font-mono-grid text-sky-800">{rangeToA1(selection)}</strong>
        </p>
        <div>
          <label className="mb-1 block font-medium text-slate-700">
            Opções da lista (separadas por ponto e vírgula `;`):
          </label>
          <input
            autoFocus
            type="text"
            value={listText}
            onChange={(e) => setListText(e.target.value)}
            className="w-full rounded-lg border border-slate-200 px-3 py-2 outline-none focus:border-sky-400"
          />
        </div>
        <div className="flex justify-between pt-2">
          <button
            type="button"
            onClick={() => {
              onApply(undefined);
              onClose();
            }}
            className="rounded-lg px-3 py-1.5 font-medium text-rose-600 hover:bg-rose-50"
          >
            Remover Validação
          </button>
          <div className="flex gap-2">
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg px-3 py-1.5 font-medium text-slate-600 hover:bg-slate-100"
            >
              Cancelar
            </button>
            <button
              type="button"
              onClick={() => {
                const opts = listText
                  .split(/[;,]/)
                  .map((s) => s.trim())
                  .filter(Boolean);
                if (opts.length > 0) {
                  onApply({ type: 'list', options: opts });
                }
                onClose();
              }}
              className="rounded-lg bg-sky-600 px-4 py-1.5 font-medium text-white hover:bg-sky-700"
            >
              Aplicar Lista
            </button>
          </div>
        </div>
      </div>
    </ModalShell>
  );
};

/* 6. PIVOT TABLE GENERATOR (Tabela Dinâmica) */
export const PivotTableModal: React.FC<{
  sheet: Sheet;
  evaluatedMap: Record<string, EvaluatedCell>;
  onClose: () => void;
  onGeneratePivot: (groupCol: number, valueCol: number, agg: PivotAggregation) => void;
}> = ({ sheet, evaluatedMap, onClose, onGeneratePivot }) => {
  const columns = useMemo(() => {
    const cols: { col: number; label: string }[] = [];
    for (let c = 0; c < sheet.colCount; c++) {
      const h = evaluatedMap[cellKey(0, c)]?.formatted || sheet.cells[cellKey(0, c)]?.raw;
      if (h) cols.push({ col: c, label: `${colIndexToLetter(c)} — ${h}` });
    }
    return cols;
  }, [sheet, evaluatedMap]);

  const [groupCol, setGroupCol] = useState(columns[2]?.col ?? columns[0]?.col ?? 0);
  const [valueCol, setValueCol] = useState(columns[9]?.col ?? columns[1]?.col ?? 0);
  const [agg, setAgg] = useState<PivotAggregation>('SUM');

  return (
    <ModalShell title="Criar Tabela Dinâmica" onClose={onClose} widthClass="max-w-md">
      <div className="space-y-3 text-xs">
        <p className="text-slate-600">
          Gera uma nova aba resumida usando fórmulas dinâmicas da planilha{' '}
          <strong className="text-sky-900">{sheet.name}</strong>.
        </p>

        {columns.length === 0 ? (
          <p className="rounded-lg bg-amber-50 p-3 text-amber-800">
            Adicione cabeçalhos na Linha 1 antes de criar uma Tabela Dinâmica.
          </p>
        ) : (
          <>
            <div>
              <label className="mb-1 block font-medium text-slate-700">Agrupar Linhas por:</label>
              <select
                value={groupCol}
                onChange={(e) => setGroupCol(Number(e.target.value))}
                className="w-full rounded-lg border border-slate-200 px-3 py-2 outline-none focus:border-sky-400"
              >
                {columns.map((c) => (
                  <option key={c.col} value={c.col}>
                    {c.label}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="mb-1 block font-medium text-slate-700">Coluna de Valores:</label>
              <select
                value={valueCol}
                onChange={(e) => setValueCol(Number(e.target.value))}
                className="w-full rounded-lg border border-slate-200 px-3 py-2 outline-none focus:border-sky-400"
              >
                {columns.map((c) => (
                  <option key={c.col} value={c.col}>
                    {c.label}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="mb-1 block font-medium text-slate-700">Função de Resumo:</label>
              <select
                value={agg}
                onChange={(e) => setAgg(e.target.value as PivotAggregation)}
                className="w-full rounded-lg border border-slate-200 px-3 py-2 outline-none focus:border-sky-400"
              >
                <option value="SUM">Soma (SOMASE)</option>
                <option value="COUNT">Contagem (CONT.SE)</option>
                <option value="AVG">Média (MÉDIASE)</option>
                <option value="MIN">Mínimo (MÍNIMOSES)</option>
                <option value="MAX">Máximo (MÁXIMOSES)</option>
              </select>
            </div>
          </>
        )}

        <div className="flex justify-end gap-2 pt-2">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg px-3 py-1.5 font-medium text-slate-600 hover:bg-slate-100"
          >
            Cancelar
          </button>
          <button
            type="button"
            disabled={columns.length === 0}
            onClick={() => {
              onGeneratePivot(groupCol, valueCol, agg);
              onClose();
            }}
            className="rounded-lg bg-sky-600 px-4 py-1.5 font-medium text-white hover:bg-sky-700 disabled:opacity-40"
          >
            Gerar Tabela Dinâmica
          </button>
        </div>
      </div>
    </ModalShell>
  );
};

/* 7. SIMPLE INPUT MODAL (Comment, Hyperlink, Text-to-Columns) */
export const SimplePromptModal: React.FC<{
  title: string;
  label: string;
  placeholder?: string;
  initialValue?: string;
  confirmLabel?: string;
  onClose: () => void;
  onConfirm: (val: string) => void;
}> = ({ title, label, placeholder, initialValue = '', confirmLabel = 'Salvar', onClose, onConfirm }) => {
  const [val, setVal] = useState(initialValue);

  return (
    <ModalShell title={title} onClose={onClose} widthClass="max-w-md">
      <div className="space-y-3 text-xs">
        <label className="block font-medium text-slate-700">{label}</label>
        <input
          autoFocus
          type="text"
          value={val}
          onChange={(e) => setVal(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              onConfirm(val);
              onClose();
            }
          }}
          placeholder={placeholder}
          className="w-full rounded-lg border border-slate-200 px-3 py-2 outline-none focus:border-sky-400"
        />
        <div className="flex justify-end gap-2 pt-1">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg px-3 py-1.5 font-medium text-slate-600 hover:bg-slate-100"
          >
            Cancelar
          </button>
          <button
            type="button"
            onClick={() => {
              onConfirm(val);
              onClose();
            }}
            className="rounded-lg bg-sky-600 px-4 py-1.5 font-medium text-white hover:bg-sky-700"
          >
            {confirmLabel}
          </button>
        </div>
      </div>
    </ModalShell>
  );
};

/* 8. SHEET STATISTICS MODAL (Estatísticas da Planilha) */
export const SheetStatsModal: React.FC<{
  sheet: Sheet;
  evaluatedMap: Record<string, EvaluatedCell>;
  onClose: () => void;
}> = ({ sheet, evaluatedMap, onClose }) => {
  const entries = Object.entries(sheet.cells).filter(([, c]) => c && c.raw !== '');
  const formulaCount = entries.filter(([, c]) => c.raw.startsWith('=')).length;
  const errorCount = entries.filter(([k]) => evaluatedMap[k]?.error).length;
  const commentCount = entries.filter(([, c]) => !!c.comment).length;

  return (
    <ModalShell title={`Estatísticas — ${sheet.name}`} onClose={onClose} widthClass="max-w-sm">
      <div className="space-y-2.5 text-xs">
        <div className="flex justify-between border-b border-slate-100 py-1.5">
          <span className="text-slate-600">Células preenchidas</span>
          <strong className="tabular-nums text-sky-900">{entries.length}</strong>
        </div>
        <div className="flex justify-between border-b border-slate-100 py-1.5">
          <span className="text-slate-600">Fórmulas ativas</span>
          <strong className="tabular-nums text-sky-900">{formulaCount}</strong>
        </div>
        <div className="flex justify-between border-b border-slate-100 py-1.5">
          <span className="text-slate-600">Gráficos inseridos</span>
          <strong className="tabular-nums text-sky-900">{sheet.charts.length}</strong>
        </div>
        <div className="flex justify-between border-b border-slate-100 py-1.5">
          <span className="text-slate-600">Notas / Comentários</span>
          <strong className="tabular-nums text-sky-900">{commentCount}</strong>
        </div>
        <div className="flex justify-between py-1.5">
          <span className="text-slate-600">Células com erro</span>
          <strong className={`tabular-nums ${errorCount > 0 ? 'text-rose-600' : 'text-emerald-700'}`}>
            {errorCount}
          </strong>
        </div>
      </div>
    </ModalShell>
  );
};

/* 9. CONFIRMATION MODAL */
export const ConfirmActionModal: React.FC<{
  title: string;
  message: string;
  confirmLabel?: string;
  danger?: boolean;
  onClose: () => void;
  onConfirm: () => void;
}> = ({
  title,
  message,
  confirmLabel = 'Confirmar',
  danger = true,
  onClose,
  onConfirm,
}) => (
  <ModalShell title={title} onClose={onClose} widthClass="max-w-sm">
    <div className="space-y-4 text-xs">
      <p className="leading-relaxed text-slate-600">{message}</p>
      <div className="flex justify-end gap-2">
        <button
          type="button"
          onClick={onClose}
          className="rounded-lg px-3 py-1.5 font-medium text-slate-600 hover:bg-slate-100"
        >
          Cancelar
        </button>
        <button
          type="button"
          onClick={() => {
            onConfirm();
            onClose();
          }}
          className={`rounded-lg px-4 py-1.5 font-medium text-white ${
            danger ? 'bg-rose-600 hover:bg-rose-700' : 'bg-sky-600 hover:bg-sky-700'
          }`}
        >
          {confirmLabel}
        </button>
      </div>
    </div>
  </ModalShell>
);

/* 10. VERSION HISTORY & BACKUP MODAL */
export const VersionHistoryModal: React.FC<{
  versions: WorkbookVersionSnapshot[];
  onClose: () => void;
  onCreateSnapshot: (label: string) => void;
  onRestoreVersion: (id: string) => void;
  onDeleteVersion: (id: string) => void;
  onExportJsonBackup: () => void;
  onImportJsonBackup: () => void;
}> = ({
  versions,
  onClose,
  onCreateSnapshot,
  onRestoreVersion,
  onDeleteVersion,
  onExportJsonBackup,
  onImportJsonBackup,
}) => {
  const [label, setLabel] = useState('');

  return (
    <ModalShell title="Histórico de Versões e Backup" onClose={onClose} widthClass="max-w-xl">
      <div className="space-y-4 text-xs">
        <div className="flex flex-wrap items-center gap-2 rounded-lg border border-sky-100 bg-sky-50/70 p-3">
          <input
            type="text"
            value={label}
            onChange={(e) => setLabel(e.target.value)}
            placeholder="Descrição do ponto de restauração (opcional)..."
            className="min-w-0 flex-1 rounded-lg border border-slate-200 bg-white px-3 py-1.5 outline-none focus:border-sky-400"
          />
          <button
            type="button"
            onClick={() => {
              onCreateSnapshot(label.trim() || 'Ponto de restauração manual');
              setLabel('');
            }}
            className="shrink-0 rounded-lg bg-sky-600 px-3 py-1.5 font-medium text-white hover:bg-sky-700"
          >
            Salvar Versão Agora
          </button>
        </div>

        <div className="max-h-72 space-y-2 overflow-y-auto pr-1">
          {versions.length === 0 ? (
            <p className="rounded-lg border border-dashed border-slate-200 py-6 text-center text-slate-400">
              Nenhuma versão salva no histórico ainda. Salve uma versão acima ou aguarde o salvamento automático.
            </p>
          ) : (
            versions.map((ver) => (
              <div
                key={ver.id}
                className="flex items-center justify-between gap-3 rounded-lg border border-slate-200 bg-white px-3 py-2.5 transition-colors hover:border-sky-200"
              >
                <div className="min-w-0">
                  <div className="flex items-center gap-2">
                    <span className="truncate font-semibold text-slate-800">{ver.reason}</span>
                    <span className="rounded bg-sky-50 px-1.5 py-0.5 text-[10px] font-medium text-sky-700">
                      {ver.sheetCount} aba(s) · {ver.filledCellCount} célula(s)
                    </span>
                  </div>
                  <p className="mt-0.5 text-[11px] text-slate-500">
                    {ver.createdAtLabel} · {ver.title}
                  </p>
                </div>

                <div className="flex shrink-0 items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => onRestoreVersion(ver.id)}
                    className="flex items-center gap-1 rounded-md border border-sky-200 bg-sky-50 px-2.5 py-1 text-[11px] font-medium text-sky-800 hover:bg-sky-100"
                  >
                    <RotateCcw className="h-3 w-3" />
                    Restaurar
                  </button>
                  <button
                    type="button"
                    title="Excluir versão"
                    onClick={() => onDeleteVersion(ver.id)}
                    className="rounded-md p-1 text-slate-400 hover:bg-rose-50 hover:text-rose-600"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>
            ))
          )}
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 pt-3">
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onExportJsonBackup}
              className="flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 font-medium text-slate-700 hover:bg-slate-50"
            >
              <FileJson className="h-3.5 w-3.5 text-sky-600" />
              Exportar Backup (.json)
            </button>
            <button
              type="button"
              onClick={onImportJsonBackup}
              className="flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 font-medium text-slate-700 hover:bg-slate-50"
            >
              <Upload className="h-3.5 w-3.5 text-sky-600" />
              Restaurar Backup (.json)
            </button>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg px-3 py-1.5 font-medium text-slate-600 hover:bg-slate-100"
          >
            Fechar
          </button>
        </div>
      </div>
    </ModalShell>
  );
};
