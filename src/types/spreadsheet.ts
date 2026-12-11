export type HorizontalAlign = 'left' | 'center' | 'right';
export type VerticalAlign = 'top' | 'middle' | 'bottom';

export type NumberFormatType =
  | 'general'
  | 'number'
  | 'currency'
  | 'accounting'
  | 'percent'
  | 'date'
  | 'text';

export interface CellBorders {
  top?: string;
  right?: string;
  bottom?: string;
  left?: string;
}

export interface CellStyle {
  fontFamily?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  color?: string;
  backgroundColor?: string;
  horizontalAlign?: HorizontalAlign;
  verticalAlign?: VerticalAlign;
  wrapText?: boolean;
  numberFormat?: NumberFormatType;
  decimals?: number;
  borders?: CellBorders;
}

export interface DataValidation {
  type: 'list' | 'number' | 'textLength';
  options?: string[];
  operator?: 'between' | 'greaterThan' | 'lessThan' | 'equal';
  min?: number;
  max?: number;
  prompt?: string;
}

export interface CellData {
  raw: string; // Raw user input or formula starting with '='
  style?: CellStyle;
  comment?: string;
  hyperlink?: string;
  validation?: DataValidation;
}

export type CellMap = Record<string, CellData>; // key: "R,C" e.g. "0,0"

export interface MergedRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export interface SelectionRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export interface ConditionalRule {
  id: string;
  range: SelectionRange;
  type: 'greaterThan' | 'lessThan' | 'equal' | 'contains' | 'duplicate';
  value?: string;
  backgroundColor: string;
  textColor: string;
  bold?: boolean;
}

export type ChartType = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut';
export type ChartPalette = 'sky' | 'emerald' | 'amber' | 'violet' | 'slate';

export interface ChartConfig {
  id: string;
  title: string;
  type: ChartType;
  dataRange: string; // e.g. "B1:B10" or "B1:C10"
  labelRange: string; // e.g. "A1:A10"
  palette?: ChartPalette;
  showValues?: boolean;
  x: number;
  y: number;
  width: number;
  height: number;
}

export type AdvancedFilterOperator =
  | 'contains'
  | 'notContains'
  | 'equals'
  | 'startsWith'
  | 'greaterThan'
  | 'greaterOrEqual'
  | 'lessThan'
  | 'lessOrEqual'
  | 'between'
  | 'nonEmpty'
  | 'empty';

export interface AdvancedColumnFilter {
  operator: AdvancedFilterOperator;
  value: string;
  value2?: string;
}

export interface AutoFilterConfig {
  enabled: boolean;
  headerRow: number;
  startCol: number;
  endCol: number;
  columnFilters: Record<number, string[]>; // colIndex -> allowed formatted values (if omitted, all allowed)
  advancedFilters?: Record<number, AdvancedColumnFilter>;
}

export type PivotAggregation = 'SUM' | 'COUNT' | 'AVG' | 'MIN' | 'MAX';

export interface PivotTableMeta {
  sourceSheetId: string;
  sourceSheetName: string;
  groupCol: number;
  valueCol: number;
  agg: PivotAggregation;
  lastRefreshedAt?: string;
}

export interface FreezePane {
  rows: number; // number of frozen top rows (0 = none)
  cols: number; // number of frozen left cols (0 = none)
}

export interface Sheet {
  id: string;
  name: string;
  tabColor?: string;
  rowCount: number;
  colCount: number;
  cells: CellMap;
  colWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  hiddenRows: number[];
  hiddenCols: number[];
  merges: MergedRange[];
  conditionalRules: ConditionalRule[];
  charts: ChartConfig[];
  autoFilter?: AutoFilterConfig;
  pivotMeta?: PivotTableMeta;
  freezePane: FreezePane;
  showGridlines: boolean;
  showHeaders: boolean;
  protected: boolean;
}

export type ThemeAccent = 'sky' | 'ocean' | 'cobalt' | 'indigo';

export interface PageSetup {
  orientation: 'portrait' | 'landscape';
  margins: 'normal' | 'narrow' | 'wide';
}

export interface Workbook {
  id: string;
  title: string;
  activeSheetId: string;
  sheets: Sheet[];
  themeAccent: ThemeAccent;
  pageSetup: PageSetup;
  lastSavedAt?: string;
}

export type RibbonTab =
  | 'arquivo'
  | 'inicio'
  | 'inserir'
  | 'layout'
  | 'formulas'
  | 'dados'
  | 'revisao'
  | 'exibir';

export type CellPrimitive = string | number | boolean | null;

export interface EvaluatedCell {
  value: CellPrimitive;
  error?: string;
  formatted: string;
  isFormula: boolean;
}
