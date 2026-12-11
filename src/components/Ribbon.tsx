import React, { useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownAZ,
  ArrowDownToLine,
  ArrowUpToLine,
  ArrowUpZA,
  BarChart3,
  BarChartHorizontal,
  Bold,
  BookOpen,
  Bot,
  Calculator,
  CheckCircle2,
  ChevronDown,
  CircleDot,
  Clipboard,
  ClipboardPaste,
  Columns3,
  Copy,
  Download,
  Eraser,
  Eye,
  FileSpreadsheet,
  Filter,
  FilterX,
  FunctionSquare,
  GitBranch,
  Grid3X3,
  Highlighter,
  Italic,
  LayoutGrid,
  LineChart,
  Link2,
  ListChecks,
  Lock,
  Maximize2,
  Merge,
  MessageSquarePlus,
  PaintBucket,
  Paintbrush,
  PanelTop,
  Percent,
  PieChart,
  Plus,
  Printer,
  Redo2,
  RefreshCw,
  Rows3,
  Save,
  Scissors,
  Search,
  Sigma,
  Snowflake,
  SplitSquareHorizontal,
  Strikethrough,
  Table,
  TableProperties,
  Trash2,
  TrendingUp,
  Type,
  Underline,
  Undo2,
  Unlock,
  Upload,
  WrapText,
} from 'lucide-react';
import {
  CellStyle,
  ChartType,
  NumberFormatType,
  PageSetup,
  RibbonTab,
  Sheet,
  ThemeAccent,
} from '../types/spreadsheet';

interface RibbonProps {
  activeTab: RibbonTab;
  onSelectTab: (tab: RibbonTab) => void;
  workbookTitle: string;
  onRenameWorkbook: (title: string) => void;
  themeAccent: ThemeAccent;
  onChangeThemeAccent: (accent: ThemeAccent) => void;
  pageSetup: PageSetup;
  onChangePageSetup: (ps: PageSetup) => void;
  sheet: Sheet;
  activeCellStyle: CellStyle;
  canUndo: boolean;
  canRedo: boolean;
  formatPainterActive: boolean;
  showFormulaBar: boolean;
  showFormulas: boolean;
  tracePrecedents: boolean;
  zoom: number;
  onSaveNow: () => void;
  onUndo: () => void;
  onRedo: () => void;
  onPrint: () => void;
  onExportXlsx: () => void;
  onOpenFileBackstage: () => void;
  onImportFile: () => void;
  onCut: () => void;
  onCopy: () => void;
  onPaste: () => void;
  onPasteValues: () => void;
  onToggleFormatPainter: () => void;
  onUpdateStyle: (patch: Partial<CellStyle>) => void;
  onApplyBorder: (preset: 'all' | 'outer' | 'bottom' | 'top' | 'none') => void;
  onToggleMerge: () => void;
  onAdjustDecimals: (delta: number) => void;
  onOpenConditionalModal: () => void;
  onFormatAsTable: (palette: 'sky' | 'ocean' | 'slate') => void;
  onInsertRow: () => void;
  onInsertCol: () => void;
  onDeleteRow: () => void;
  onDeleteCol: () => void;
  onAutoFitSelection: () => void;
  onAutoSum: (fn: 'SOMA' | 'MÉDIA' | 'CONT.NÚM' | 'MÁXIMO' | 'MÍNIMO') => void;
  onFillDown: () => void;
  onClear: (mode: 'all' | 'formats' | 'contents') => void;
  onSort: (dir: 'asc' | 'desc') => void;
  onToggleAutoFilter: () => void;
  onClearFilters: () => void;
  onOpenFindReplace: () => void;
  onInsertChart: (type: ChartType) => void;
  onOpenPivotModal: () => void;
  onRefreshPivot?: () => void;
  onOpenHyperlinkModal: () => void;
  onOpenCommentModal: () => void;
  onDeleteComment: () => void;
  onInsertSymbol: (sym: string) => void;
  onToggleGridlines: () => void;
  onToggleHeaders: () => void;
  onFreezePanes: (mode: 'none' | 'topRow' | 'firstCol' | 'selection') => void;
  onOpenFunctionModal: (category?: string) => void;
  onToggleShowFormulas: () => void;
  onToggleTracePrecedents: () => void;
  onRecalculate: () => void;
  onOpenValidationModal: () => void;
  onOpenTextToColsModal: () => void;
  onOpenRemoveDuplicatesModal: () => void;
  onOpenStatsModal: () => void;
  onToggleProtect: () => void;
  onToggleFormulaBar: () => void;
  onToggleFullscreen: () => void;
  onChangeZoom: (z: number) => void;
  aiPanelOpen: boolean;
  onToggleAiPanel: () => void;
}

const FILL_SWATCHES = [
  { label: 'Sem cor', value: '' },
  { label: 'Azul Celeste', value: '#E0F2FE' },
  { label: 'Azul Gelo', value: '#F0F9FF' },
  { label: 'Azul Claro', value: '#BAE6FD' },
  { label: 'Verde Menta', value: '#DCFCE7' },
  { label: 'Âmbar Suave', value: '#FEF3C7' },
  { label: 'Rosa Suave', value: '#FEE2E2' },
  { label: 'Ardósia', value: '#F1F5F9' },
];

const TEXT_SWATCHES = [
  { label: 'Padrão', value: '#0F172A' },
  { label: 'Azul Oceano', value: '#0369A1' },
  { label: 'Azul Marinho', value: '#0C4A6E' },
  { label: 'Cinza Médio', value: '#475569' },
  { label: 'Verde', value: '#15803D' },
  { label: 'Âmbar', value: '#B45309' },
  { label: 'Vermelho', value: '#B91C1C' },
  { label: 'Branco', value: '#FFFFFF' },
];

export const Ribbon: React.FC<RibbonProps> = (props) => {
  const {
    activeTab,
    onSelectTab,
    workbookTitle,
    onRenameWorkbook,
    themeAccent,
    onChangeThemeAccent,
    pageSetup,
    onChangePageSetup,
    sheet,
    activeCellStyle,
    canUndo,
    canRedo,
    formatPainterActive,
    showFormulaBar,
    showFormulas,
    tracePrecedents,
    zoom,
  } = props;

  // Mantém compatibilidade com props de workbook sem exibir seletor de tema no menu
  void themeAccent;
  void onChangeThemeAccent;

  const [openMenu, setOpenMenu] = useState<string | null>(null);
  const [commandQuery, setCommandQuery] = useState('');
  const [editingTitle, setEditingTitle] = useState(false);

  const toggleMenu = (id: string) => setOpenMenu((cur) => (cur === id ? null : id));
  const closeMenus = () => setOpenMenu(null);

  const quickCommands = [
    { label: 'Soma Automática (SOMA)', run: () => props.onAutoSum('SOMA') },
    { label: 'Inserir Gráfico de Colunas', run: () => props.onInsertChart('column') },
    { label: 'Tabela Dinâmica', run: props.onOpenPivotModal },
    { label: 'Formatação Condicional', run: props.onOpenConditionalModal },
    { label: 'Validação de Dados (Lista)', run: props.onOpenValidationModal },
    { label: 'Localizar e Substituir', run: props.onOpenFindReplace },
    { label: 'Congelar Linha Superior', run: () => props.onFreezePanes('topRow') },
    { label: 'Ativar/Desativar Filtro', run: props.onToggleAutoFilter },
    { label: 'Remover Duplicadas', run: props.onOpenRemoveDuplicatesModal },
    { label: 'Exportar para Excel (.xlsx)', run: props.onExportXlsx },
  ].filter((c) => commandQuery && c.label.toLowerCase().includes(commandQuery.toLowerCase()));

  const tabs: { id: RibbonTab; label: string }[] = [
    { id: 'arquivo', label: 'Arquivo' },
    { id: 'inicio', label: 'Página Inicial' },
    { id: 'inserir', label: 'Inserir' },
    { id: 'layout', label: 'Layout da Página' },
    { id: 'formulas', label: 'Fórmulas' },
    { id: 'dados', label: 'Dados' },
    { id: 'revisao', label: 'Revisão' },
    { id: 'exibir', label: 'Exibir' },
  ];

  const IconBtn: React.FC<{
    onClick: () => void;
    title: string;
    active?: boolean;
    disabled?: boolean;
    onGreenBg?: boolean;
    children: React.ReactNode;
    label?: string;
  }> = ({ onClick, title, active, disabled, onGreenBg, children, label }) => (
    <button
      type="button"
      disabled={disabled}
      title={title}
      onClick={() => {
        closeMenus();
        onClick();
      }}
      className={`flex items-center gap-1 rounded-md px-1.5 py-0.5 text-[11px] transition-colors whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-black ${
        disabled
          ? onGreenBg
            ? 'cursor-not-allowed text-black/35'
            : 'cursor-not-allowed text-slate-300'
          : onGreenBg
          ? 'text-black hover:bg-black/10'
          : active
          ? 'bg-[#76B900]/20 text-black ring-1 ring-[#76B900]'
          : 'text-[#0A0A0A] hover:bg-[#76B900]/12 hover:text-black'
      }`}
    >
      {children}
      {label && <span className="font-medium">{label}</span>}
    </button>
  );

  const BigBtn: React.FC<{
    onClick: () => void;
    icon: React.ReactNode;
    label: string;
    active?: boolean;
  }> = ({ onClick, icon, label, active }) => (
    <button
      type="button"
      onClick={() => {
        closeMenus();
        onClick();
      }}
      className={`flex flex-col items-center justify-center gap-0.5 rounded-lg px-2 py-1 text-[10.5px] font-medium leading-tight transition-colors whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-black ${
        active
          ? 'bg-[#76B900]/20 text-black ring-1 ring-[#76B900]'
          : 'text-[#0A0A0A] hover:bg-[#76B900]/12 hover:text-black'
      }`}
    >
      <span className="text-[#76B900]">{icon}</span>
      <span>{label}</span>
    </button>
  );

  return (
    <header className="no-print select-none">
      {/* Top Window Bar (NVIDIA Green & Black Menu Header) */}
      <div className="flex items-center justify-between gap-3 border-b border-[#5E9400] bg-[#76B900] px-3 py-1 text-black">
        {/* Brand + Quick Access Toolbar */}
        <div className="flex items-center gap-3 shrink-0">
          <div className="flex items-center gap-2">
            <div className="flex h-7 w-7 items-center justify-center rounded-lg bg-black text-[#76B900] shadow-xs">
              <FileSpreadsheet className="h-4 w-4" strokeWidth={1.75} />
            </div>
            <span className="text-sm font-bold tracking-tight text-black whitespace-nowrap">
              Logistica.Excel
            </span>
          </div>

          <div className="h-4 w-px bg-black/20" />

          {/* Barra de Acesso Rápido */}
          <div className="flex items-center gap-0.5">
            <IconBtn onGreenBg onClick={props.onSaveNow} title="Salvar alterações (Ctrl+S)">
              <Save className="h-3.5 w-3.5 text-black" strokeWidth={1.75} />
            </IconBtn>
            <IconBtn onGreenBg onClick={props.onUndo} disabled={!canUndo} title="Desfazer (Ctrl+Z)">
              <Undo2 className="h-3.5 w-3.5" strokeWidth={1.75} />
            </IconBtn>
            <IconBtn onGreenBg onClick={props.onRedo} disabled={!canRedo} title="Refazer (Ctrl+Y)">
              <Redo2 className="h-3.5 w-3.5" strokeWidth={1.75} />
            </IconBtn>
            <IconBtn onGreenBg onClick={props.onPrint} title="Imprimir (Ctrl+P)">
              <Printer className="h-3.5 w-3.5" strokeWidth={1.75} />
            </IconBtn>
          </div>
        </div>

        {/* Document Title */}
        <div className="flex min-w-0 items-center justify-center">
          {editingTitle ? (
            <input
              autoFocus
              defaultValue={workbookTitle}
              onBlur={(e) => {
                if (e.target.value.trim()) onRenameWorkbook(e.target.value.trim());
                setEditingTitle(false);
              }}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  const val = (e.target as HTMLInputElement).value.trim();
                  if (val) onRenameWorkbook(val);
                  setEditingTitle(false);
                } else if (e.key === 'Escape') {
                  setEditingTitle(false);
                }
              }}
              className="w-64 rounded-md border border-black bg-white px-2.5 py-0.5 text-center text-xs font-semibold text-black outline-none"
            />
          ) : (
            <button
              type="button"
              onClick={() => setEditingTitle(true)}
              title="Clique para renomear o arquivo"
              className="truncate max-w-xs rounded-md px-2.5 py-0.5 text-xs font-semibold text-black transition-colors hover:bg-white/75 focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-black"
            >
              {workbookTitle}
            </button>
          )}
        </div>

        {/* Command Search + Export CTA */}
        <div className="flex items-center gap-3 shrink-0">
          <div className="relative hidden md:block">
            <Search className="absolute top-1.5 left-2.5 h-3.5 w-3.5 text-black/70" />
            <input
              type="text"
              value={commandQuery}
              onChange={(e) => setCommandQuery(e.target.value)}
              placeholder="Pesquisar comando..."
              className="w-48 rounded-lg border border-black/25 bg-white/95 py-1 pr-2.5 pl-8 text-xs text-black outline-none placeholder:text-neutral-500 focus:border-black focus:bg-white"
            />
            {quickCommands.length > 0 && (
              <div className="absolute top-full right-0 z-50 mt-1 w-64 rounded-lg border border-[#76B900]/60 bg-white py-1 shadow-xl">
                {quickCommands.map((cmd) => (
                  <button
                    key={cmd.label}
                    type="button"
                    onClick={() => {
                      cmd.run();
                      setCommandQuery('');
                    }}
                    className="block w-full px-3 py-1.5 text-left text-xs text-[#0A0A0A] hover:bg-[#76B900]/15 hover:text-black"
                  >
                    {cmd.label}
                  </button>
                ))}
              </div>
            )}
          </div>

          <button
            type="button"
            onClick={props.onToggleAiPanel}
            className={`flex items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-black ${
              props.aiPanelOpen
                ? 'border-black bg-black text-[#76B900] shadow-xs'
                : 'border-black/40 bg-white text-black hover:bg-neutral-100'
            }`}
          >
            <Bot
              className={`h-3.5 w-3.5 ${props.aiPanelOpen ? 'text-[#76B900]' : 'text-[#5E9400]'}`}
              strokeWidth={1.75}
            />
            Agente IA
          </button>

          <button
            type="button"
            onClick={props.onExportXlsx}
            className="flex items-center gap-1.5 rounded-lg bg-black px-3 py-1.5 text-xs font-semibold text-[#76B900] shadow-xs transition-colors hover:bg-neutral-900 whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-white"
          >
            <Download className="h-3.5 w-3.5" strokeWidth={1.75} />
            Exportar .xlsx
          </button>
        </div>
      </div>

      {/* Ribbon Tab Navigation Bar */}
      <nav className="flex items-center gap-0.5 border-b border-[#5E9400] bg-[#76B900] px-3 pt-0.5">
        {tabs.map((tab) => {
          const isFile = tab.id === 'arquivo';
          const isActive = activeTab === tab.id;
          return (
            <button
              key={tab.id}
              type="button"
              onClick={() => {
                closeMenus();
                if (isFile) {
                  props.onOpenFileBackstage();
                } else {
                  onSelectTab(tab.id);
                }
              }}
              className={`rounded-t-md px-3 py-1 text-[11.5px] font-medium whitespace-nowrap transition-colors focus-visible:outline-2 focus-visible:outline-offset-[-2px] focus-visible:outline-black ${
                isFile
                  ? 'mr-1 bg-black font-semibold text-[#76B900] hover:bg-neutral-900'
                  : isActive
                  ? 'border border-x-[#5E9400] border-t-[#5E9400] border-b-2 border-b-black bg-white font-semibold text-black -mb-px'
                  : 'text-black hover:bg-black/10'
              }`}
            >
              {tab.label}
            </button>
          );
        })}
      </nav>

      {/* Ribbon Toolbar Content */}
      <div className="relative flex min-h-[62px] items-stretch gap-2 overflow-x-auto border-b border-[#76B900]/40 bg-white px-3 py-1">
        {/* === PÁGINA INICIAL === */}
        {activeTab === 'inicio' && (
          <>
            {/* Área de Transferência */}
            <div className="flex flex-col justify-between border-r border-slate-200 pr-2">
              <div className="flex items-center gap-0.5">
                <div className="relative">
                  <BigBtn
                    onClick={props.onPaste}
                    icon={<ClipboardPaste className="h-4 w-4" strokeWidth={1.75} />}
                    label="Colar"
                  />
                </div>
                <div className="flex flex-col gap-0.5">
                  <IconBtn onClick={props.onCut} title="Recortar (Ctrl+X)" label="Recortar">
                    <Scissors className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn onClick={props.onCopy} title="Copiar (Ctrl+C)" label="Copiar">
                    <Copy className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={props.onToggleFormatPainter}
                    active={formatPainterActive}
                    title="Pincel de Formatação — copie o estilo da célula atual"
                    label="Pincel"
                  >
                    <Paintbrush className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                </div>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-slate-400">
                Transferência
              </span>
            </div>

            {/* Fonte */}
            <div className="flex flex-col justify-between border-r border-slate-200 pr-2">
              <div className="flex flex-col justify-center gap-1">
                <div className="flex items-center gap-1">
                  <select
                    value={activeCellStyle.fontFamily || 'Plus Jakarta Sans'}
                    onChange={(e) => props.onUpdateStyle({ fontFamily: e.target.value })}
                    className="h-[22px] w-24 rounded border border-slate-200 bg-slate-50/70 px-1.5 text-[11px] text-[#0A0A0A] outline-none focus:border-[#76B900] focus-visible:outline-2 focus-visible:outline-black"
                  >
                    <option value="Plus Jakarta Sans">Jakarta Sans</option>
                    <option value="Arial">Arial</option>
                    <option value="JetBrains Mono">JetBrains Mono</option>
                    <option value="Georgia">Georgia</option>
                    <option value="Times New Roman">Times</option>
                  </select>
                  <select
                    value={activeCellStyle.fontSize || 12}
                    onChange={(e) => props.onUpdateStyle({ fontSize: Number(e.target.value) })}
                    className="tabular-nums h-[22px] w-11 rounded border border-slate-200 bg-slate-50/70 px-1 text-[11px] text-[#0A0A0A] outline-none focus:border-[#76B900] focus-visible:outline-2 focus-visible:outline-black"
                  >
                    {[9, 10, 11, 12, 13, 14, 16, 18, 20, 24, 28].map((sz) => (
                      <option key={sz} value={sz}>
                        {sz}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="flex items-center gap-0.5">
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ bold: !activeCellStyle.bold })}
                    active={!!activeCellStyle.bold}
                    title="Negrito (Ctrl+B)"
                  >
                    <Bold className="h-3.5 w-3.5" strokeWidth={2.2} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ italic: !activeCellStyle.italic })}
                    active={!!activeCellStyle.italic}
                    title="Itálico (Ctrl+I)"
                  >
                    <Italic className="h-3.5 w-3.5" strokeWidth={2} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ underline: !activeCellStyle.underline })}
                    active={!!activeCellStyle.underline}
                    title="Sublinhado (Ctrl+U)"
                  >
                    <Underline className="h-3.5 w-3.5" strokeWidth={2} />
                  </IconBtn>
                  <IconBtn
                    onClick={() =>
                      props.onUpdateStyle({ strikethrough: !activeCellStyle.strikethrough })
                    }
                    active={!!activeCellStyle.strikethrough}
                    title="Tachado"
                  >
                    <Strikethrough className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>

                  <div className="mx-0.5 h-4 w-px bg-slate-200" />

                  {/* Bordas Dropdown */}
                  <div className="relative">
                    <button
                      type="button"
                      onClick={() => toggleMenu('borders')}
                      title="Bordas"
                      className="flex items-center gap-0.5 rounded px-1.5 py-1 text-[#0A0A0A] hover:bg-[#76B900]/12 focus-visible:outline-2 focus-visible:outline-black"
                    >
                      <Grid3X3 className="h-3.5 w-3.5" strokeWidth={1.75} />
                      <ChevronDown className="h-2.5 w-2.5 text-slate-500" />
                    </button>
                    {openMenu === 'borders' && (
                      <div className="fixed z-50 mt-1 w-40 rounded-lg border border-[#76B900]/60 bg-white py-1 shadow-xl">
                        {[
                          { id: 'all', label: 'Todas as bordas' },
                          { id: 'outer', label: 'Bordas externas' },
                          { id: 'bottom', label: 'Borda inferior' },
                          { id: 'top', label: 'Borda superior' },
                          { id: 'none', label: 'Sem borda' },
                        ].map((b) => (
                          <button
                            key={b.id}
                            type="button"
                            onClick={() => {
                              props.onApplyBorder(b.id as 'all' | 'outer' | 'bottom' | 'top' | 'none');
                              closeMenus();
                            }}
                            className="block w-full px-3 py-1.5 text-left text-xs text-[#0A0A0A] hover:bg-[#76B900]/15"
                          >
                            {b.label}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>

                  {/* Cor de Preenchimento */}
                  <div className="relative">
                    <button
                      type="button"
                      onClick={() => toggleMenu('fill')}
                      title="Cor de preenchimento"
                      className="flex items-center gap-0.5 rounded px-1.5 py-1 text-[#0A0A0A] hover:bg-[#76B900]/12 focus-visible:outline-2 focus-visible:outline-black"
                    >
                      <PaintBucket className="h-3.5 w-3.5 text-[#76B900]" strokeWidth={1.75} />
                      <ChevronDown className="h-2.5 w-2.5 text-slate-500" />
                    </button>
                    {openMenu === 'fill' && (
                      <div className="fixed z-50 mt-1 w-44 rounded-lg border border-[#76B900]/60 bg-white p-2 shadow-xl">
                        <p className="mb-1.5 text-[10px] font-semibold text-slate-500">Preenchimento</p>
                        <div className="grid grid-cols-4 gap-1.5">
                          {FILL_SWATCHES.map((sw) => (
                            <button
                              key={sw.label}
                              type="button"
                              title={sw.label}
                              onClick={() => {
                                props.onUpdateStyle({ backgroundColor: sw.value || undefined });
                                closeMenus();
                              }}
                              style={{ backgroundColor: sw.value || '#FFFFFF' }}
                              className="h-6 w-full rounded border border-slate-300 transition-transform hover:scale-105"
                            />
                          ))}
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Cor da Fonte */}
                  <div className="relative">
                    <button
                      type="button"
                      onClick={() => toggleMenu('textcolor')}
                      title="Cor da fonte"
                      className="flex items-center gap-0.5 rounded px-1.5 py-1 text-[#0A0A0A] hover:bg-[#76B900]/12 focus-visible:outline-2 focus-visible:outline-black"
                    >
                      <Type className="h-3.5 w-3.5" strokeWidth={1.75} />
                      <ChevronDown className="h-2.5 w-2.5 text-slate-500" />
                    </button>
                    {openMenu === 'textcolor' && (
                      <div className="fixed z-50 mt-1 w-44 rounded-lg border border-[#76B900]/60 bg-white p-2 shadow-xl">
                        <p className="mb-1.5 text-[10px] font-semibold text-slate-500">Cor do texto</p>
                        <div className="grid grid-cols-4 gap-1.5">
                          {TEXT_SWATCHES.map((sw) => (
                            <button
                              key={sw.label}
                              type="button"
                              title={sw.label}
                              onClick={() => {
                                props.onUpdateStyle({ color: sw.value });
                                closeMenus();
                              }}
                              style={{ backgroundColor: sw.value }}
                              className="h-6 w-full rounded border border-slate-300 transition-transform hover:scale-105"
                            />
                          ))}
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-slate-400">
                Fonte
              </span>
            </div>

            {/* Alinhamento */}
            <div className="flex flex-col justify-between border-r border-slate-200 pr-2">
              <div className="flex flex-col justify-center gap-1">
                <div className="flex items-center gap-0.5">
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ verticalAlign: 'top' })}
                    active={activeCellStyle.verticalAlign === 'top'}
                    title="Alinhar em cima"
                  >
                    <ArrowUpToLine className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ verticalAlign: 'middle' })}
                    active={activeCellStyle.verticalAlign === 'middle'}
                    title="Alinhar no meio"
                  >
                    <Rows3 className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ verticalAlign: 'bottom' })}
                    active={activeCellStyle.verticalAlign === 'bottom'}
                    title="Alinhar embaixo"
                  >
                    <ArrowDownToLine className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <div className="mx-0.5 h-3.5 w-px bg-slate-200" />
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ wrapText: !activeCellStyle.wrapText })}
                    active={!!activeCellStyle.wrapText}
                    title="Quebrar texto automaticamente"
                    label="Quebrar"
                  >
                    <WrapText className="h-3.5 w-3.5 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                </div>

                <div className="flex items-center gap-0.5">
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ horizontalAlign: 'left' })}
                    active={activeCellStyle.horizontalAlign === 'left'}
                    title="Alinhar à esquerda"
                  >
                    <AlignLeft className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ horizontalAlign: 'center' })}
                    active={activeCellStyle.horizontalAlign === 'center'}
                    title="Centralizar"
                  >
                    <AlignCenter className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ horizontalAlign: 'right' })}
                    active={activeCellStyle.horizontalAlign === 'right'}
                    title="Alinhar à direita"
                  >
                    <AlignRight className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <div className="mx-0.5 h-3.5 w-px bg-slate-200" />
                  <IconBtn
                    onClick={props.onToggleMerge}
                    title="Mesclar e Centralizar"
                    label="Mesclar"
                  >
                    <Merge className="h-3.5 w-3.5 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                </div>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-slate-400">
                Alinhamento
              </span>
            </div>

            {/* Número */}
            <div className="flex flex-col justify-between border-r border-slate-200 pr-2">
              <div className="flex flex-col justify-center gap-1">
                <select
                  value={activeCellStyle.numberFormat || 'general'}
                  onChange={(e) =>
                    props.onUpdateStyle({ numberFormat: e.target.value as NumberFormatType })
                  }
                  className="h-[22px] w-28 rounded border border-slate-200 bg-slate-50/70 px-1.5 text-[11px] text-[#0A0A0A] outline-none focus:border-[#76B900] focus-visible:outline-2 focus-visible:outline-black"
                >
                  <option value="general">Geral</option>
                  <option value="number">Número (1.000,00)</option>
                  <option value="currency">Moeda (R$)</option>
                  <option value="accounting">Contábil (R$)</option>
                  <option value="percent">Porcentagem (%)</option>
                  <option value="date">Data (DD/MM/AAAA)</option>
                  <option value="text">Texto</option>
                </select>

                <div className="flex items-center gap-0.5">
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ numberFormat: 'currency', decimals: 2 })}
                    active={activeCellStyle.numberFormat === 'currency'}
                    title="Formato Moeda R$"
                    label="R$"
                  >
                    <span className="sr-only">R$</span>
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ numberFormat: 'percent', decimals: 1 })}
                    active={activeCellStyle.numberFormat === 'percent'}
                    title="Estilo de Porcentagem"
                  >
                    <Percent className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onAdjustDecimals(1)}
                    title="Aumentar casas decimais"
                    label=".00"
                  >
                    <span className="text-[10px] font-bold text-[#76B900]">+</span>
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onAdjustDecimals(-1)}
                    title="Diminuir casas decimais"
                    label=".0"
                  >
                    <span className="text-[10px] text-slate-600">-</span>
                  </IconBtn>
                </div>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-slate-400">
                Número
              </span>
            </div>

            {/* Estilo */}
            <div className="flex flex-col justify-between border-r border-slate-200 pr-2">
              <div className="flex items-center gap-0.5">
                <BigBtn
                  onClick={props.onOpenConditionalModal}
                  icon={<Highlighter className="h-4 w-4" strokeWidth={1.75} />}
                  label="Condicional"
                />
                <div className="relative">
                  <BigBtn
                    onClick={() => toggleMenu('tableStyle')}
                    icon={<Table className="h-4 w-4" strokeWidth={1.75} />}
                    label="Tabela"
                  />
                  {openMenu === 'tableStyle' && (
                    <div className="fixed z-50 mt-1 w-48 rounded-lg border border-[#76B900]/60 bg-white p-2 shadow-xl">
                      <p className="mb-1.5 text-[10px] font-semibold text-slate-500">
                        Formatar seleção como tabela
                      </p>
                      <button
                        type="button"
                        onClick={() => {
                          props.onFormatAsTable('sky');
                          closeMenus();
                        }}
                        className="mb-1 flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-xs text-[#0A0A0A] hover:bg-[#76B900]/15"
                      >
                        <span className="h-3 w-5 rounded bg-sky-500" />
                        Azul Celeste
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          props.onFormatAsTable('ocean');
                          closeMenus();
                        }}
                        className="mb-1 flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-xs text-[#0A0A0A] hover:bg-[#76B900]/15"
                      >
                        <span className="h-3 w-5 rounded bg-blue-700" />
                        Azul Oceano
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          props.onFormatAsTable('slate');
                          closeMenus();
                        }}
                        className="flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-xs text-[#0A0A0A] hover:bg-[#76B900]/15"
                      >
                        <span className="h-3 w-5 rounded bg-slate-700" />
                        Ardósia Minimal
                      </button>
                    </div>
                  )}
                </div>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-slate-400">
                Estilo
              </span>
            </div>

            {/* Células */}
            <div className="flex flex-col justify-between border-r border-slate-200 pr-2">
              <div className="grid grid-cols-2 gap-x-1 gap-y-0.5">
                <IconBtn onClick={props.onInsertRow} title="Inserir linha acima" label="Linha">
                  <Plus className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                </IconBtn>
                <IconBtn onClick={props.onInsertCol} title="Inserir coluna à esquerda" label="Coluna">
                  <Columns3 className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                </IconBtn>
                <IconBtn onClick={props.onDeleteRow} title="Excluir linha" label="Excl. Lin.">
                  <Trash2 className="h-3 w-3 text-rose-500" strokeWidth={1.75} />
                </IconBtn>
                <IconBtn onClick={props.onAutoFitSelection} title="Autoajustar largura" label="Ajustar">
                  <Maximize2 className="h-3 w-3 text-slate-600" strokeWidth={1.75} />
                </IconBtn>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-slate-400">
                Células
              </span>
            </div>

            {/* Edição */}
            <div className="flex flex-col justify-between pr-1">
              <div className="flex items-center gap-0.5">
                <div className="relative">
                  <BigBtn
                    onClick={() => toggleMenu('autosum')}
                    icon={<Sigma className="h-4 w-4" strokeWidth={1.75} />}
                    label="AutoSoma"
                  />
                  {openMenu === 'autosum' && (
                    <div className="fixed z-50 mt-1 w-40 rounded-lg border border-[#76B900]/60 bg-white py-1 shadow-xl">
                      {(['SOMA', 'MÉDIA', 'CONT.NÚM', 'MÁXIMO', 'MÍNIMO'] as const).map((fn) => (
                        <button
                          key={fn}
                          type="button"
                          onClick={() => {
                            props.onAutoSum(fn);
                            closeMenus();
                          }}
                          className="block w-full px-3 py-1.5 text-left text-xs text-[#0A0A0A] hover:bg-[#76B900]/15"
                        >
                          {fn}
                        </button>
                      ))}
                    </div>
                  )}
                </div>

                <div className="grid grid-cols-2 gap-x-1 gap-y-0.5">
                  <IconBtn onClick={props.onFillDown} title="Preencher para baixo" label="Preencher">
                    <ArrowDownToLine className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={props.onToggleAutoFilter}
                    active={!!sheet.autoFilter?.enabled}
                    title="Ativar/Desativar Filtro"
                    label="Filtrar"
                  >
                    <Filter className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onClear('contents')}
                    title="Limpar conteúdo da seleção"
                    label="Limpar"
                  >
                    <Eraser className="h-3 w-3 text-slate-600" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={props.onOpenFindReplace}
                    title="Localizar e Substituir (Ctrl+F)"
                    label="Localizar"
                  >
                    <Search className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                </div>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-slate-400">
                Edição
              </span>
            </div>
          </>
        )}

        {/* === INSERIR === */}
        {activeTab === 'inserir' && (
          <>
            <div className="flex flex-col justify-between border-r border-slate-200 pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onOpenPivotModal}
                  icon={<TableProperties className="h-4 w-4" strokeWidth={1.75} />}
                  label="Tabela Dinâmica"
                />
                <BigBtn
                  onClick={() => props.onFormatAsTable('sky')}
                  icon={<Table className="h-4 w-4" strokeWidth={1.75} />}
                  label="Tabela"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Tabelas</span>
            </div>

            <div className="flex flex-col justify-between border-r border-slate-200 pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={() => props.onInsertChart('column')}
                  icon={<BarChart3 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Colunas"
                />
                <BigBtn
                  onClick={() => props.onInsertChart('bar')}
                  icon={<BarChartHorizontal className="h-4 w-4" strokeWidth={1.75} />}
                  label="Barras"
                />
                <BigBtn
                  onClick={() => props.onInsertChart('line')}
                  icon={<LineChart className="h-4 w-4" strokeWidth={1.75} />}
                  label="Linha"
                />
                <BigBtn
                  onClick={() => props.onInsertChart('area')}
                  icon={<TrendingUp className="h-4 w-4" strokeWidth={1.75} />}
                  label="Área"
                />
                <BigBtn
                  onClick={() => props.onInsertChart('pie')}
                  icon={<PieChart className="h-4 w-4" strokeWidth={1.75} />}
                  label="Pizza"
                />
                <BigBtn
                  onClick={() => props.onInsertChart('doughnut')}
                  icon={<CircleDot className="h-4 w-4" strokeWidth={1.75} />}
                  label="Rosca"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Gráficos</span>
            </div>

            <div className="flex flex-col justify-between border-r border-slate-200 pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onOpenHyperlinkModal}
                  icon={<Link2 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Link"
                />
                <BigBtn
                  onClick={props.onOpenCommentModal}
                  icon={<MessageSquarePlus className="h-4 w-4" strokeWidth={1.75} />}
                  label="Comentário"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Links e Notas</span>
            </div>

            <div className="flex flex-col justify-between pr-2">
              <div className="flex items-center gap-1">
                {['✓', '→', '±', '°', '€', 'R$'].map((sym) => (
                  <button
                    key={sym}
                    type="button"
                    onClick={() => props.onInsertSymbol(sym)}
                    className="rounded-md border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-medium text-[#0A0A0A] hover:border-[#76B900] hover:bg-[#76B900]/15 hover:text-black focus-visible:outline-2 focus-visible:outline-black"
                  >
                    {sym}
                  </button>
                ))}
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Símbolos</span>
            </div>
          </>
        )}

        {/* === LAYOUT DA PÁGINA === */}
        {activeTab === 'layout' && (
          <>
            <div className="flex flex-col justify-between border-r border-slate-200 pr-3">
              <div className="flex items-center gap-2">
                <div className="flex flex-col gap-1">
                  <label className="text-[10px] font-medium text-slate-500">Orientação</label>
                  <select
                    value={pageSetup.orientation}
                    onChange={(e) =>
                      onChangePageSetup({
                        ...pageSetup,
                        orientation: e.target.value as 'portrait' | 'landscape',
                      })
                    }
                    className="rounded border border-slate-200 px-2 py-1 text-xs text-[#0A0A0A] outline-none focus:border-[#76B900] focus-visible:outline-2 focus-visible:outline-black"
                  >
                    <option value="landscape">Paisagem</option>
                    <option value="portrait">Retrato</option>
                  </select>
                </div>
                <div className="flex flex-col gap-1">
                  <label className="text-[10px] font-medium text-slate-500">Margens</label>
                  <select
                    value={pageSetup.margins}
                    onChange={(e) =>
                      onChangePageSetup({
                        ...pageSetup,
                        margins: e.target.value as 'normal' | 'narrow' | 'wide',
                      })
                    }
                    className="rounded border border-slate-200 px-2 py-1 text-xs text-[#0A0A0A] outline-none focus:border-[#76B900] focus-visible:outline-2 focus-visible:outline-black"
                  >
                    <option value="normal">Normal</option>
                    <option value="narrow">Estreita</option>
                    <option value="wide">Larga</option>
                  </select>
                </div>
                <BigBtn
                  onClick={props.onPrint}
                  icon={<Printer className="h-4 w-4" strokeWidth={1.75} />}
                  label="Imprimir"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Configurar Página</span>
            </div>

            <div className="flex flex-col justify-between pr-2">
              <div className="flex items-center gap-2">
                <BigBtn
                  onClick={props.onToggleGridlines}
                  active={sheet.showGridlines}
                  icon={<Grid3X3 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Linhas Grade"
                />
                <BigBtn
                  onClick={props.onToggleHeaders}
                  active={sheet.showHeaders}
                  icon={<LayoutGrid className="h-4 w-4" strokeWidth={1.75} />}
                  label="Títulos A-Z"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Opções de Planilha</span>
            </div>
          </>
        )}

        {/* === FÓRMULAS === */}
        {activeTab === 'formulas' && (
          <>
            <div className="flex flex-col justify-between border-r border-slate-200 pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={() => props.onOpenFunctionModal()}
                  icon={<FunctionSquare className="h-4 w-4" strokeWidth={1.75} />}
                  label="Inserir Função"
                />
                <BigBtn
                  onClick={() => props.onAutoSum('SOMA')}
                  icon={<Sigma className="h-4 w-4" strokeWidth={1.75} />}
                  label="AutoSoma"
                />
                <BigBtn
                  onClick={() => props.onOpenFunctionModal('Financeira')}
                  icon={<Calculator className="h-4 w-4" strokeWidth={1.75} />}
                  label="Financeira"
                />
                <BigBtn
                  onClick={() => props.onOpenFunctionModal('Lógica')}
                  icon={<CheckCircle2 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Lógica"
                />
                <BigBtn
                  onClick={() => props.onOpenFunctionModal('Texto')}
                  icon={<Type className="h-4 w-4" strokeWidth={1.75} />}
                  label="Texto"
                />
                <BigBtn
                  onClick={() => props.onOpenFunctionModal('Pesquisa')}
                  icon={<BookOpen className="h-4 w-4" strokeWidth={1.75} />}
                  label="Pesquisa"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Biblioteca de Funções</span>
            </div>

            <div className="flex flex-col justify-between pr-2">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onToggleTracePrecedents}
                  active={tracePrecedents}
                  icon={<GitBranch className="h-4 w-4" strokeWidth={1.75} />}
                  label="Precedentes"
                />
                <BigBtn
                  onClick={props.onToggleShowFormulas}
                  active={showFormulas}
                  icon={<Eye className="h-4 w-4" strokeWidth={1.75} />}
                  label="Mostrar Fórmulas"
                />
                <BigBtn
                  onClick={props.onRecalculate}
                  icon={<RefreshCw className="h-4 w-4" strokeWidth={1.75} />}
                  label="Recalcular"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Auditoria e Cálculo</span>
            </div>
          </>
        )}

        {/* === DADOS === */}
        {activeTab === 'dados' && (
          <>
            <div className="flex flex-col justify-between border-r border-slate-200 pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onImportFile}
                  icon={<Upload className="h-4 w-4" strokeWidth={1.75} />}
                  label="Importar XLSX/CSV"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Obter Dados</span>
            </div>

            <div className="flex flex-col justify-between border-r border-slate-200 pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={() => props.onSort('asc')}
                  icon={<ArrowDownAZ className="h-4 w-4" strokeWidth={1.75} />}
                  label="Classif. A-Z"
                />
                <BigBtn
                  onClick={() => props.onSort('desc')}
                  icon={<ArrowUpZA className="h-4 w-4" strokeWidth={1.75} />}
                  label="Classif. Z-A"
                />
                <BigBtn
                  onClick={props.onToggleAutoFilter}
                  active={!!sheet.autoFilter?.enabled}
                  icon={<Filter className="h-4 w-4" strokeWidth={1.75} />}
                  label="Filtro"
                />
                <BigBtn
                  onClick={props.onClearFilters}
                  icon={<FilterX className="h-4 w-4" strokeWidth={1.75} />}
                  label="Limpar Filtro"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Classificar e Filtrar</span>
            </div>

            <div className="flex flex-col justify-between pr-2">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onOpenValidationModal}
                  icon={<ListChecks className="h-4 w-4" strokeWidth={1.75} />}
                  label="Validação de Dados"
                />
                <BigBtn
                  onClick={props.onOpenTextToColsModal}
                  icon={<SplitSquareHorizontal className="h-4 w-4" strokeWidth={1.75} />}
                  label="Texto p/ Colunas"
                />
                <BigBtn
                  onClick={props.onOpenRemoveDuplicatesModal}
                  icon={<Clipboard className="h-4 w-4" strokeWidth={1.75} />}
                  label="Remover Duplicadas"
                />
                {sheet.pivotMeta && props.onRefreshPivot && (
                  <BigBtn
                    onClick={props.onRefreshPivot}
                    icon={<RefreshCw className="h-4 w-4" strokeWidth={1.75} />}
                    label="Atualizar Dinâmica"
                  />
                )}
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Ferramentas de Dados</span>
            </div>
          </>
        )}

        {/* === REVISÃO === */}
        {activeTab === 'revisao' && (
          <>
            <div className="flex flex-col justify-between border-r border-slate-200 pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onOpenStatsModal}
                  icon={<BookOpen className="h-4 w-4" strokeWidth={1.75} />}
                  label="Estatísticas"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Revisão de Dados</span>
            </div>

            <div className="flex flex-col justify-between border-r border-slate-200 pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onOpenCommentModal}
                  icon={<MessageSquarePlus className="h-4 w-4" strokeWidth={1.75} />}
                  label="Novo Comentário"
                />
                <BigBtn
                  onClick={props.onDeleteComment}
                  icon={<Trash2 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Excluir Nota"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Comentários</span>
            </div>

            <div className="flex flex-col justify-between pr-2">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onToggleProtect}
                  active={sheet.protected}
                  icon={
                    sheet.protected ? (
                      <Lock className="h-4 w-4" strokeWidth={1.75} />
                    ) : (
                      <Unlock className="h-4 w-4" strokeWidth={1.75} />
                    )
                  }
                  label={sheet.protected ? 'Desproteger Planilha' : 'Proteger Planilha'}
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Proteção</span>
            </div>
          </>
        )}

        {/* === EXIBIR === */}
        {activeTab === 'exibir' && (
          <>
            <div className="flex flex-col justify-between border-r border-slate-200 pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onToggleFullscreen}
                  icon={<Maximize2 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Tela Inteira"
                />
                <BigBtn
                  onClick={props.onPrint}
                  icon={<Printer className="h-4 w-4" strokeWidth={1.75} />}
                  label="Visualizar Impressão"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Modos de Exibição</span>
            </div>

            <div className="flex flex-col justify-between border-r border-slate-200 pr-3">
              <div className="flex items-center gap-2">
                <BigBtn
                  onClick={props.onToggleFormulaBar}
                  active={showFormulaBar}
                  icon={<PanelTop className="h-4 w-4" strokeWidth={1.75} />}
                  label="Barra Fórmulas"
                />
                <BigBtn
                  onClick={props.onToggleGridlines}
                  active={sheet.showGridlines}
                  icon={<Grid3X3 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Linhas Grade"
                />
                <BigBtn
                  onClick={props.onToggleHeaders}
                  active={sheet.showHeaders}
                  icon={<LayoutGrid className="h-4 w-4" strokeWidth={1.75} />}
                  label="Títulos"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Mostrar</span>
            </div>

            <div className="flex flex-col justify-between border-r border-slate-200 pr-3">
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => props.onChangeZoom(100)}
                  className="rounded-lg border border-[#76B900] bg-[#76B900]/15 px-3 py-2 text-xs font-semibold text-black hover:bg-[#76B900]/25 focus-visible:outline-2 focus-visible:outline-black"
                >
                  100% ({zoom}%)
                </button>
                <div className="flex flex-col gap-0.5">
                  <IconBtn onClick={() => props.onChangeZoom(Math.min(150, zoom + 15))} title="Mais zoom" label="Ampliar" >
                    <Plus className="h-3 w-3 text-[#76B900]" />
                  </IconBtn>
                  <IconBtn onClick={() => props.onChangeZoom(Math.max(60, zoom - 15))} title="Menos zoom" label="Reduzir">
                    <span className="text-xs font-bold text-slate-700">-</span>
                  </IconBtn>
                </div>
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Zoom</span>
            </div>

            <div className="flex flex-col justify-between pr-2">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={() => props.onFreezePanes('topRow')}
                  active={sheet.freezePane.rows === 1 && sheet.freezePane.cols === 0}
                  icon={<Snowflake className="h-4 w-4" strokeWidth={1.75} />}
                  label="Congelar Linha 1"
                />
                <BigBtn
                  onClick={() => props.onFreezePanes('firstCol')}
                  active={sheet.freezePane.cols === 1 && sheet.freezePane.rows === 0}
                  icon={<Snowflake className="h-4 w-4" strokeWidth={1.75} />}
                  label="Congelar Col. A"
                />
                <BigBtn
                  onClick={() => props.onFreezePanes('selection')}
                  icon={<Snowflake className="h-4 w-4" strokeWidth={1.75} />}
                  label="Congelar Seleção"
                />
                {(sheet.freezePane.rows > 0 || sheet.freezePane.cols > 0) && (
                  <BigBtn
                    onClick={() => props.onFreezePanes('none')}
                    icon={<Eraser className="h-4 w-4" strokeWidth={1.75} />}
                    label="Descongelar"
                  />
                )}
              </div>
              <span className="mt-0.5 text-center text-[10px] text-slate-400">Janela</span>
            </div>
          </>
        )}
      </div>
    </header>
  );
};
