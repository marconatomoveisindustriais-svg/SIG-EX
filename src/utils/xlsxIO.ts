import * as XLSX from 'xlsx';

const xlsxLib: typeof XLSX = (XLSX as unknown as { CFB?: typeof XLSX.CFB }).CFB
  ? XLSX
  : (XLSX as unknown as { default?: typeof XLSX }).default || XLSX;

type CfbContainer = ReturnType<typeof xlsxLib.CFB.read>;
import {
  AutoFilterConfig,
  CellBorders,
  CellData,
  CellStyle,
  ConditionalRule,
  DataValidation,
  EvaluatedCell,
  NumberFormatType,
  PageSetup,
  Sheet,
  Workbook,
} from '../types/spreadsheet';
import {
  cellKey,
  colIndexToLetter,
  letterToColIndex,
  normalizeRange,
  parseA1Range,
  parseCellKey,
  rangeToA1,
} from './cellCoords';
import { parseRawToPrimitive } from './formatters';
import { sanitizeSheetNameBase } from './sheetNames';

export { sanitizeSheetNameBase } from './sheetNames';

export type CsvDelimiter = ';' | ',' | '\t';

export interface CsvExportOptions {
  delimiter?: CsvDelimiter;
  includeBom?: boolean;
}

export interface CsvImportOptions {
  delimiter?: CsvDelimiter | 'auto';
}

export const MAX_IMPORT_FILE_BYTES = 25 * 1024 * 1024; // 25 MB
export const MAX_IMPORT_ROWS = 100_000;
export const MAX_IMPORT_COLS = 500;
export const MAX_IMPORT_CELLS = 1_000_000;
const IMPORT_DIMENSION_LIMIT_ERROR =
  'A planilha é grande demais para ser importada (limite: 100.000 linhas x 500 colunas).';
const ALLOWED_IMPORT_EXTENSIONS = new Set(['xlsx', 'xlsm', 'xls', 'csv', 'tsv', 'txt']);

/* ============================================================================
 * 1. BIDIRECTIONAL FORMULA TRANSLATION (PT-BR <-> EXCEL EN)
 * ========================================================================== */

const PT_TO_EN_FUNCTIONS: Record<string, string> = {
  // Math
  SOMA: 'SUM',
  SOMAQUAD: 'SUMSQ',
  SOMASE: 'SUMIF',
  SOMASES: 'SUMIFS',
  SOMARPRODUTO: 'SUMPRODUCT',
  ARRED: 'ROUND',
  'ARREDONDAR.PARA.CIMA': 'ROUNDUP',
  'ARREDONDAR.PARA.BAIXO': 'ROUNDDOWN',
  TRUNCAR: 'TRUNC',
  ABS: 'ABS',
  RAIZ: 'SQRT',
  POTENCIA: 'POWER',
  'POTÊNCIA': 'POWER',
  MOD: 'MOD',
  INT: 'INT',
  PI: 'PI',
  ALEATORIO: 'RAND',
  'ALEATÓRIO': 'RAND',
  ALEATORIOENTRE: 'RANDBETWEEN',
  'ALEATÓRIOENTRE': 'RANDBETWEEN',
  // Stats
  MEDIA: 'AVERAGE',
  'MÉDIA': 'AVERAGE',
  MEDIASE: 'AVERAGEIF',
  'MÉDIASE': 'AVERAGEIF',
  MEDIASES: 'AVERAGEIFS',
  'MÉDIASES': 'AVERAGEIFS',
  MINIMO: 'MIN',
  'MÍNIMO': 'MIN',
  MINIMOSES: 'MINIFS',
  'MÍNIMOSES': 'MINIFS',
  'MINIMO.SE': 'MINIFS',
  'MÍNIMO.SE': 'MINIFS',
  MAXIMO: 'MAX',
  'MÁXIMO': 'MAX',
  MAXIMOSES: 'MAXIFS',
  'MÁXIMOSES': 'MAXIFS',
  'MAXIMO.SE': 'MAXIFS',
  'MÁXIMO.SE': 'MAXIFS',
  'CONT.NUM': 'COUNT',
  'CONT.NÚM': 'COUNT',
  CONTAR: 'COUNT',
  'CONT.VALORES': 'COUNTA',
  'CONTAR.VAZIO': 'COUNTBLANK',
  'CONT.SE': 'COUNTIF',
  'CONT.SES': 'COUNTIFS',
  MED: 'MEDIAN',
  MAIOR: 'LARGE',
  MENOR: 'SMALL',
  // Logic
  SE: 'IF',
  SES: 'IFS',
  SEERRO: 'IFERROR',
  E: 'AND',
  OU: 'OR',
  XOR: 'XOR',
  NAO: 'NOT',
  'NÃO': 'NOT',
  VERDADEIRO: 'TRUE',
  FALSO: 'FALSE',
  // Lookup
  PROCV: 'VLOOKUP',
  PROCH: 'HLOOKUP',
  PROCX: 'XLOOKUP',
  INDICE: 'INDEX',
  'ÍNDICE': 'INDEX',
  CORRESP: 'MATCH',
  CORRESPX: 'XMATCH',
  ESCOLHER: 'CHOOSE',
  LINS: 'ROWS',
  COLS: 'COLUMNS',
  // Text
  CONCAT: 'CONCAT',
  CONCATENAR: 'CONCATENATE',
  MAIUSCULA: 'UPPER',
  'MAIÚSCULA': 'UPPER',
  MINUSCULA: 'LOWER',
  'MINÚSCULA': 'LOWER',
  'PRI.MAIUSCULA': 'PROPER',
  'PRI.MAIÚSCULA': 'PROPER',
  'NUM.CARACT': 'LEN',
  'NÚM.CARACT': 'LEN',
  ESQUERDA: 'LEFT',
  DIREITA: 'RIGHT',
  'EXT.TEXTO': 'MID',
  ARRUMAR: 'TRIM',
  SUBSTITUIR: 'SUBSTITUTE',
  LOCALIZAR: 'FIND',
  PROCURAR: 'SEARCH',
  VALOR: 'VALUE',
  TEXTO: 'TEXT',
  // Date & Time
  HOJE: 'TODAY',
  AGORA: 'NOW',
  ANO: 'YEAR',
  MES: 'MONTH',
  'MÊS': 'MONTH',
  DIA: 'DAY',
  HORA: 'HOUR',
  MINUTO: 'MINUTE',
  SEGUNDO: 'SECOND',
  DATA: 'DATE',
  DIAS: 'DAYS',
  FIMMES: 'EOMONTH',
  'FIMMÊS': 'EOMONTH',
  DIATRABALHO: 'WORKDAY',
  // Financial
  PGTO: 'PMT',
  VP: 'PV',
  VF: 'FV',
  NPER: 'NPER',
  TAXA: 'RATE',
  VPL: 'NPV',
  TIR: 'IRR',
};

const EN_TO_PT_FUNCTIONS: Record<string, string> = {
  // Math
  SUM: 'SOMA',
  SUMSQ: 'SOMAQUAD',
  SUMIF: 'SOMASE',
  SUMIFS: 'SOMASES',
  SUMPRODUCT: 'SOMARPRODUTO',
  ROUND: 'ARRED',
  ROUNDUP: 'ARREDONDAR.PARA.CIMA',
  ROUNDDOWN: 'ARREDONDAR.PARA.BAIXO',
  TRUNC: 'TRUNCAR',
  ABS: 'ABS',
  SQRT: 'RAIZ',
  POWER: 'POTÊNCIA',
  MOD: 'MOD',
  INT: 'INT',
  PI: 'PI',
  RAND: 'ALEATÓRIO',
  RANDBETWEEN: 'ALEATÓRIOENTRE',
  // Stats
  AVERAGE: 'MÉDIA',
  AVERAGEIF: 'MÉDIASE',
  AVERAGEIFS: 'MÉDIASES',
  MIN: 'MÍNIMO',
  MINIFS: 'MÍNIMOSES',
  MAX: 'MÁXIMO',
  MAXIFS: 'MÁXIMOSES',
  COUNT: 'CONT.NÚM',
  COUNTA: 'CONT.VALORES',
  COUNTBLANK: 'CONTAR.VAZIO',
  COUNTIF: 'CONT.SE',
  COUNTIFS: 'CONT.SES',
  MEDIAN: 'MED',
  LARGE: 'MAIOR',
  SMALL: 'MENOR',
  // Logic
  IF: 'SE',
  IFS: 'SES',
  IFERROR: 'SEERRO',
  AND: 'E',
  OR: 'OU',
  XOR: 'XOR',
  NOT: 'NÃO',
  TRUE: 'VERDADEIRO',
  FALSE: 'FALSO',
  // Lookup
  VLOOKUP: 'PROCV',
  HLOOKUP: 'PROCH',
  XLOOKUP: 'PROCX',
  INDEX: 'ÍNDICE',
  MATCH: 'CORRESP',
  XMATCH: 'CORRESPX',
  CHOOSE: 'ESCOLHER',
  ROWS: 'LINS',
  COLUMNS: 'COLS',
  // Text
  CONCAT: 'CONCAT',
  CONCATENATE: 'CONCATENAR',
  UPPER: 'MAIÚSCULA',
  LOWER: 'MINÚSCULA',
  PROPER: 'PRI.MAIÚSCULA',
  LEN: 'NÚM.CARACT',
  LEFT: 'ESQUERDA',
  RIGHT: 'DIREITA',
  MID: 'EXT.TEXTO',
  TRIM: 'ARRUMAR',
  SUBSTITUTE: 'SUBSTITUIR',
  FIND: 'LOCALIZAR',
  SEARCH: 'PROCURAR',
  VALUE: 'VALOR',
  TEXT: 'TEXTO',
  // Date & Time
  TODAY: 'HOJE',
  NOW: 'AGORA',
  YEAR: 'ANO',
  MONTH: 'MÊS',
  DAY: 'DIA',
  HOUR: 'HORA',
  MINUTE: 'MINUTO',
  SECOND: 'SEGUNDO',
  DATE: 'DATA',
  DAYS: 'DIAS',
  EOMONTH: 'FIMMÊS',
  WORKDAY: 'DIATRABALHO',
  // Financial
  PMT: 'PGTO',
  PV: 'VP',
  FV: 'VF',
  NPER: 'NPER',
  RATE: 'TAXA',
  NPV: 'VPL',
  IRR: 'TIR',
};

const PT_SINGLE_ARG_FNS = new Set([
  'ABS',
  'RAIZ',
  'SQRT',
  'INT',
  'NAO',
  'NÃO',
  'NOT',
  'NUM.CARACT',
  'NÚM.CARACT',
  'LEN',
  'ARRUMAR',
  'TRIM',
  'MAIUSCULA',
  'MAIÚSCULA',
  'UPPER',
  'MINUSCULA',
  'MINÚSCULA',
  'LOWER',
  'PRI.MAIUSCULA',
  'PRI.MAIÚSCULA',
  'PROPER',
  'VALOR',
  'VALUE',
  'ANO',
  'YEAR',
  'MES',
  'MÊS',
  'MONTH',
  'DIA',
  'DAY',
  'HORA',
  'HOUR',
  'MINUTO',
  'MINUTE',
  'SEGUNDO',
  'SECOND',
]);

function stripAccentsUpper(s: string): string {
  return s
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

function hasCharOutsideQuotes(expr: string, target: string): boolean {
  let inStr = false;
  let inSheet = false;
  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i];
    if (!inSheet && ch === '"') {
      if (inStr && expr[i + 1] === '"') {
        i++;
        continue;
      }
      inStr = !inStr;
      continue;
    }
    if (!inStr && ch === "'") {
      if (inSheet && expr[i + 1] === "'") {
        i++;
        continue;
      }
      inSheet = !inSheet;
      continue;
    }
    if (!inStr && !inSheet && ch === target) return true;
  }
  return false;
}

/**
 * Converts a PT-BR formula (with or without leading '=') into Excel OpenXML English syntax
 * (without leading '=', comma argument separators, dot decimals, English function names).
 */
export function ptBrFormulaToExcelEn(formula: string): string {
  const expr = formula.startsWith('=') ? formula.slice(1) : formula;
  const hasSemicolon = hasCharOutsideQuotes(expr, ';');
  const parenStack: Array<string | null> = [];
  let out = '';
  let i = 0;

  while (i < expr.length) {
    const ch = expr[i];

    // String literal "..."
    if (ch === '"') {
      const start = i++;
      while (i < expr.length) {
        if (expr[i] === '"' && expr[i + 1] === '"') {
          i += 2;
        } else if (expr[i] === '"') {
          i++;
          break;
        } else {
          i++;
        }
      }
      out += expr.slice(start, i);
      continue;
    }

    // Quoted sheet prefix '...'!
    if (ch === "'") {
      const start = i++;
      while (i < expr.length) {
        if (expr[i] === "'" && expr[i + 1] === "'") {
          i += 2;
        } else if (expr[i] === "'") {
          i++;
          break;
        } else {
          i++;
        }
      }
      if (expr[i] === '!') i++;
      out += expr.slice(start, i);
      continue;
    }

    // Error literal
    if (ch === '#') {
      const slice = expr.slice(i);
      const errMatch = slice.match(
        /^#(?:DIV\/0!|N\/D|N\/A|VALOR!|VALUE!|REF!|NOME\?|NAME\?|NUM!|NULO!|NULL!|CIRC!)/i
      );
      if (errMatch) {
        const u = errMatch[0].toUpperCase();
        const mapped =
          u === '#N/D'
            ? '#N/A'
            : u === '#VALOR!'
              ? '#VALUE!'
              : u === '#NOME?'
                ? '#NAME?'
                : u === '#NULO!'
                  ? '#NULL!'
                  : u;
        out += mapped;
        i += errMatch[0].length;
        continue;
      }
    }

    // Numeric literal: convert PT-BR decimal comma to dot when semicolon is present,
    // or at top level, or inside a single-argument function (e.g. ABS(-42,5))
    const activeFn = [...parenStack].reverse().find((fn) => fn !== null) || null;
    const allowDecimalComma =
      hasSemicolon || activeFn === null || PT_SINGLE_ARG_FNS.has(activeFn);
    if (/[0-9]/.test(ch)) {
      const start = i;
      let hasDotOrComma = false;
      let numStr = '';
      while (i < expr.length) {
        const c = expr[i];
        if (/[0-9]/.test(c)) {
          numStr += c;
          i++;
        } else if (c === '.' && !hasDotOrComma && /[0-9]/.test(expr[i + 1] || '')) {
          hasDotOrComma = true;
          numStr += '.';
          i++;
        } else if (
          c === ',' &&
          allowDecimalComma &&
          !hasDotOrComma &&
          /[0-9]/.test(expr[i + 1] || '')
        ) {
          hasDotOrComma = true;
          numStr += '.';
          i++;
        } else {
          break;
        }
      }
      if ((expr[i] === 'e' || expr[i] === 'E') && /[0-9+-]/.test(expr[i + 1] || '')) {
        numStr += expr[i++];
        if (expr[i] === '+' || expr[i] === '-') numStr += expr[i++];
        while (i < expr.length && /[0-9]/.test(expr[i])) numStr += expr[i++];
      }
      out += numStr;
      continue;
    }

    // Argument separator ; -> ,
    if (ch === ';') {
      out += ',';
      i++;
      continue;
    }

    // Parentheses tracking
    if (ch === '(') {
      // Look behind in output for function name
      const fnMatch = out.match(/([A-Za-zÀ-ÿ0-9_.]+)$/);
      parenStack.push(fnMatch ? stripAccentsUpper(fnMatch[1]) : null);
      out += '(';
      i++;
      continue;
    }
    if (ch === ')') {
      parenStack.pop();
      out += ')';
      i++;
      continue;
    }

    // Identifier / Function / Sheet! / Bool
    if (/[A-Za-zÀ-ÿ_$]/.test(ch)) {
      const start = i;
      while (i < expr.length && /[A-Za-zÀ-ÿ0-9_.$]/.test(expr[i])) i++;
      const word = expr.slice(start, i);

      if (expr[i] === '!') {
        // Unquoted sheet prefix
        out += word + '!';
        i++;
        continue;
      }

      const stripped = stripAccentsUpper(word);
      if (expr[i] === '(') {
        const mappedFn = PT_TO_EN_FUNCTIONS[word.toUpperCase()] ?? PT_TO_EN_FUNCTIONS[stripped] ?? word;
        out += mappedFn;
        continue;
      }

      if (stripped === 'VERDADEIRO') {
        out += 'TRUE';
        continue;
      }
      if (stripped === 'FALSO') {
        out += 'FALSE';
        continue;
      }

      out += word;
      continue;
    }

    out += ch;
    i++;
  }

  return out;
}

/**
 * Converts an Excel OpenXML English formula (without or with leading '=') into PT-BR syntax
 * (with leading '=', ';' separators, PT-BR function names, and decimal commas where safe).
 */
export function excelEnFormulaToPtBr(formula: string): string {
  const expr = formula.startsWith('=') ? formula.slice(1) : formula;
  const hasComma = hasCharOutsideQuotes(expr, ',');
  const parenStack: Array<string | null> = [];
  let out = '';
  let i = 0;

  while (i < expr.length) {
    const ch = expr[i];

    // String literal "..."
    if (ch === '"') {
      const start = i++;
      while (i < expr.length) {
        if (expr[i] === '"' && expr[i + 1] === '"') {
          i += 2;
        } else if (expr[i] === '"') {
          i++;
          break;
        } else {
          i++;
        }
      }
      out += expr.slice(start, i);
      continue;
    }

    // Quoted sheet prefix '...'!
    if (ch === "'") {
      const start = i++;
      while (i < expr.length) {
        if (expr[i] === "'" && expr[i + 1] === "'") {
          i += 2;
        } else if (expr[i] === "'") {
          i++;
          break;
        } else {
          i++;
        }
      }
      if (expr[i] === '!') i++;
      out += expr.slice(start, i);
      continue;
    }

    // Error literal
    if (ch === '#') {
      const slice = expr.slice(i);
      const errMatch = slice.match(
        /^#(?:DIV\/0!|N\/D|N\/A|VALOR!|VALUE!|REF!|NOME\?|NAME\?|NUM!|NULO!|NULL!|CIRC!)/i
      );
      if (errMatch) {
        const u = errMatch[0].toUpperCase();
        const mapped =
          u === '#N/A'
            ? '#N/D'
            : u === '#VALUE!'
              ? '#VALOR!'
              : u === '#NAME?'
                ? '#NOME?'
                : u === '#NULL!'
                  ? '#NULO!'
                  : u;
        out += mapped;
        i += errMatch[0].length;
        continue;
      }
    }

    // Numeric literal: convert '.' -> ',' only if semicolon will exist in output OR at top-level/single-arg fn
    const activeFn = [...parenStack].reverse().find((fn) => fn !== null) || null;
    const convertDotToComma =
      hasComma || activeFn === null || PT_SINGLE_ARG_FNS.has(activeFn);
    if (/[0-9]/.test(ch)) {
      let numStr = '';
      let hasDec = false;
      while (i < expr.length) {
        const c = expr[i];
        if (/[0-9]/.test(c)) {
          numStr += c;
          i++;
        } else if (c === '.' && !hasDec && /[0-9]/.test(expr[i + 1] || '')) {
          hasDec = true;
          numStr += convertDotToComma ? ',' : '.';
          i++;
        } else {
          break;
        }
      }
      if ((expr[i] === 'e' || expr[i] === 'E') && /[0-9+-]/.test(expr[i + 1] || '')) {
        numStr += expr[i++];
        if (expr[i] === '+' || expr[i] === '-') numStr += expr[i++];
        while (i < expr.length && /[0-9]/.test(expr[i])) numStr += expr[i++];
      }
      out += numStr;
      continue;
    }

    // Argument separator , -> ;
    if (ch === ',') {
      out += ';';
      i++;
      continue;
    }

    if (ch === '(') {
      const fnMatch = out.match(/([A-Za-zÀ-ÿ0-9_.]+)$/);
      parenStack.push(fnMatch ? stripAccentsUpper(fnMatch[1]) : null);
      out += '(';
      i++;
      continue;
    }
    if (ch === ')') {
      parenStack.pop();
      out += ')';
      i++;
      continue;
    }

    if (/[A-Za-zÀ-ÿ_$]/.test(ch)) {
      const start = i;
      while (i < expr.length && /[A-Za-zÀ-ÿ0-9_.$]/.test(expr[i])) i++;
      const word = expr.slice(start, i);

      if (expr[i] === '!') {
        out += word + '!';
        i++;
        continue;
      }

      const cleanWord = word.replace(/^_xlfn\.(?:_xlws\.)?/i, '');
      const upper = cleanWord.toUpperCase();

      if (expr[i] === '(') {
        const mappedPt = EN_TO_PT_FUNCTIONS[upper];
        out += mappedPt ?? cleanWord;
        continue;
      }

      if (upper === 'TRUE') {
        out += 'VERDADEIRO';
        continue;
      }
      if (upper === 'FALSE') {
        out += 'FALSO';
        continue;
      }

      out += word;
      continue;
    }

    out += ch;
    i++;
  }

  return `=${out}`;
}

/* ============================================================================
 * 2. SANITIZATION & NUMBER FORMAT HELPERS
 * ========================================================================== */

export function sanitizeHyperlink(rawUrl?: string): string | undefined {
  if (!rawUrl || typeof rawUrl !== 'string') return undefined;
  const cleaned = rawUrl.replace(/[\u0000-\u001f\u007f]/g, '').trim();
  if (!cleaned) return undefined;

  if (cleaned.startsWith('#')) {
    return cleaned;
  }
  if (cleaned.startsWith('/') && !cleaned.startsWith('//')) {
    return cleaned;
  }

  const noWhitespace = cleaned.replace(/\s+/g, '');
  const schemeMatch = noWhitespace.match(/^([a-zA-Z][a-zA-Z0-9+.-]*):/);
  if (!schemeMatch) {
    return noWhitespace.startsWith('//') ? undefined : cleaned;
  }

  const scheme = schemeMatch[1].toLowerCase();
  if (scheme === 'http' || scheme === 'https' || scheme === 'mailto' || scheme === 'tel') {
    return cleaned;
  }
  return undefined;
}

export function sanitizeSheetName(rawName: string, usedNames: Set<string>): string {
  const clean = sanitizeSheetNameBase(rawName);
  let candidate = clean;
  let n = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    const suffix = ` (${n++})`;
    candidate = `${clean.slice(0, 31 - suffix.length)}${suffix}`;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
}

function parsePtBrOrIsoDateToExcelSerial(raw: string): number | null {
  const trimmed = raw.trim();
  const br = trimmed.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (br) {
    const d = Number(br[1]);
    const m = Number(br[2]);
    const y = Number(br[3]);
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      const epoch = Date.UTC(1899, 11, 30);
      const ms = Date.UTC(y, m - 1, d);
      return Math.round((ms - epoch) / 86400000);
    }
  }
  const iso = trimmed.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (iso) {
    const y = Number(iso[1]);
    const m = Number(iso[2]);
    const d = Number(iso[3]);
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      const epoch = Date.UTC(1899, 11, 30);
      const ms = Date.UTC(y, m - 1, d);
      return Math.round((ms - epoch) / 86400000);
    }
  }
  return null;
}

function excelSerialToPtBrDate(serial: number): string {
  const epoch = Date.UTC(1899, 11, 30);
  const d = new Date(Math.round(epoch + serial * 86400000));
  const dd = String(d.getUTCDate()).padStart(2, '0');
  const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
  const yyyy = d.getUTCFullYear();
  return `${dd}/${mm}/${yyyy}`;
}

function styleToExcelNumFmt(style?: CellStyle): string | undefined {
  if (!style?.numberFormat || style.numberFormat === 'general') {
    if (style?.decimals !== undefined) {
      const dec = Math.max(0, Math.min(8, style.decimals));
      return dec > 0 ? `#,##0.${'0'.repeat(dec)}` : '#,##0';
    }
    return undefined;
  }
  const dec = Math.max(0, Math.min(8, style.decimals ?? (style.numberFormat === 'percent' ? 1 : 2)));
  const zeros = dec > 0 ? `.${'0'.repeat(dec)}` : '';
  switch (style.numberFormat) {
    case 'currency':
      return `"R$" #,##0${zeros}`;
    case 'accounting':
      return `_("R$"* #,##0${zeros}_);_("R$"* \\(#,##0${zeros}\\);_("R$"* "-"??_);_(@_)`;
    case 'percent':
      return `0${zeros}%`;
    case 'number':
      return `#,##0${zeros}`;
    case 'date':
      return 'dd/mm/yyyy';
    case 'text':
      return '@';
    default:
      return undefined;
  }
}

function excelNumFmtToStyle(
  fmtCode: string | number | undefined
): { numberFormat?: NumberFormatType; decimals?: number } {
  if (fmtCode === undefined || fmtCode === null) return {};
  const code = String(fmtCode).trim();
  if (!code || code.toLowerCase() === 'general') return {};
  if (code === '@') return { numberFormat: 'text' };

  try {
    if (xlsxLib.SSF?.is_date(code)) {
      return { numberFormat: 'date' };
    }
  } catch {
    // ignore SSF parse issues
  }

  const lower = code.toLowerCase();
  if (/(yyyy|yy|dd|mm\/|\/mm)/.test(lower) && !/#|0/.test(lower.replace(/\[.*?\]/g, ''))) {
    return { numberFormat: 'date' };
  }

  const decMatch = code.match(/\.([0#]+)/);
  const decimals = decMatch ? decMatch[1].length : 0;

  if (code.includes('%')) {
    return { numberFormat: 'percent', decimals: decMatch ? decimals : 0 };
  }
  if (/_\(.*\*|#\*|R\$|\$|€|£/.test(code)) {
    const isAccounting = /_\(.*\*/.test(code) || code.includes('* ');
    return {
      numberFormat: isAccounting ? 'accounting' : 'currency',
      decimals: decMatch ? decimals : 2,
    };
  }
  if (/0|#|,\s*#/.test(code)) {
    return { numberFormat: 'number', decimals: decMatch ? decimals : 0 };
  }
  return {};
}

/* ============================================================================
 * 3. XML & COLOR HELPERS (OOXML STYLES, FREEZE, VALIDATIONS, CF)
 * ========================================================================== */

function xmlEscape(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function xmlUnescape(s: string): string {
  return s
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function decodeTextBuffer(buf: Uint8Array | Buffer): string {
  return new TextDecoder('utf-8').decode(buf);
}

function encodeTextBuffer(str: string): Uint8Array {
  return new TextEncoder().encode(str);
}

function parseXmlAttrs(tagAttrs: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const re = /([A-Za-z0-9_:-]+)\s*=\s*"([^"]*)"/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(tagAttrs)) !== null) {
    attrs[m[1]] = xmlUnescape(m[2]);
  }
  return attrs;
}

function cssColorToArgb(color?: string): string | null {
  if (!color) return null;
  const c = color.trim();
  if (/^#[0-9a-fA-F]{6}$/.test(c)) {
    return 'FF' + c.slice(1).toUpperCase();
  }
  if (/^#[0-9a-fA-F]{3}$/.test(c)) {
    const r = c[1] + c[1];
    const g = c[2] + c[2];
    const b = c[3] + c[3];
    return ('FF' + r + g + b).toUpperCase();
  }
  if (/^#[0-9a-fA-F]{8}$/.test(c)) {
    return c.slice(1).toUpperCase();
  }
  const rgb = c.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (rgb) {
    const hex = [rgb[1], rgb[2], rgb[3]]
      .map((n) => Math.max(0, Math.min(255, Number(n))).toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase();
    return 'FF' + hex;
  }
  return null;
}

const INDEXED_PALETTE: Record<number, string> = {
  0: '#000000',
  1: '#FFFFFF',
  2: '#FF0000',
  3: '#00FF00',
  4: '#0000FF',
  5: '#FFFF00',
  6: '#FF00FF',
  7: '#00FFFF',
  8: '#000000',
  9: '#FFFFFF',
  10: '#FF0000',
  11: '#00FF00',
  12: '#0000FF',
  13: '#FFFF00',
  14: '#FF00FF',
  15: '#00FFFF',
  16: '#800000',
  17: '#008000',
  18: '#000080',
  19: '#808000',
  20: '#800080',
  21: '#008080',
  22: '#C0C0C0',
  23: '#808080',
  24: '#9999FF',
  25: '#993366',
  26: '#FFFFCC',
  27: '#CCFFFF',
  28: '#660066',
  29: '#FF8080',
  30: '#0066CC',
  31: '#CCCCFF',
  40: '#00CCFF',
  41: '#CCFFFF',
  42: '#CCFFCC',
  43: '#FFFF99',
  44: '#99CCFF',
  45: '#FF99CC',
  46: '#CC99FF',
  47: '#FFCC99',
  48: '#3366FF',
  49: '#33CCCC',
  50: '#99CC00',
  51: '#FFCC00',
  52: '#FF9900',
  53: '#FF6600',
  54: '#666699',
  55: '#969696',
  56: '#003366',
  57: '#339966',
  58: '#003300',
  59: '#333300',
  60: '#993300',
  61: '#993366',
  62: '#333399',
  63: '#333333',
  64: '#000000',
};

const DEFAULT_THEME_COLORS = [
  '#FFFFFF', // 0: lt1
  '#000000', // 1: dk1
  '#EEECE1', // 2: lt2
  '#1F497D', // 3: dk2
  '#4F81BD', // 4: accent1
  '#C0504D', // 5: accent2
  '#9BBB59', // 6: accent3
  '#8064A2', // 7: accent4
  '#4BACC6', // 8: accent5
  '#F79646', // 9: accent6
];

function applyTint(hex: string, tint: number): string {
  const clean = hex.replace('#', '');
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  const adjust = (c: number) => {
    const v = tint < 0 ? c * (1 + tint) : c * (1 - tint) + 255 * tint;
    return Math.max(0, Math.min(255, Math.round(v)))
      .toString(16)
      .padStart(2, '0');
  };
  return `#${adjust(r)}${adjust(g)}${adjust(b)}`.toUpperCase();
}

function parseThemeColors(themeXml: string | null): string[] {
  const colors = [...DEFAULT_THEME_COLORS];
  if (!themeXml) return colors;
  const tagOrder = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];
  tagOrder.forEach((tag, idx) => {
    const m = themeXml.match(new RegExp(`<a:${tag}>([\\s\\S]*?)<\\/a:${tag}>`));
    if (!m) return;
    const srgb = m[1].match(/srgbClr\s+val="([0-9A-Fa-f]{6})"/);
    const sys = m[1].match(/lastClr="([0-9A-Fa-f]{6})"/);
    const hex = srgb?.[1] || sys?.[1];
    if (hex) colors[idx] = '#' + hex.toUpperCase();
  });
  return colors;
}

function resolveColorXml(colorTag: string | undefined, themeColors: string[]): string | undefined {
  if (!colorTag) return undefined;
  const attrs = parseXmlAttrs(colorTag);
  if (attrs.rgb) {
    const rgb = attrs.rgb.trim();
    if (rgb === '00000000') return undefined;
    const hex = rgb.length === 8 ? rgb.slice(2) : rgb;
    if (/^[0-9A-Fa-f]{6}$/.test(hex)) return '#' + hex.toUpperCase();
  }
  if (attrs.theme !== undefined) {
    const base = themeColors[Number(attrs.theme)];
    if (base) {
      const tint = attrs.tint !== undefined ? Number(attrs.tint) : 0;
      return tint !== 0 && !isNaN(tint) ? applyTint(base, tint) : base;
    }
  }
  if (attrs.indexed !== undefined) {
    const idx = Number(attrs.indexed);
    if (idx !== 64 && INDEXED_PALETTE[idx]) return INDEXED_PALETTE[idx];
  }
  return undefined;
}

const BUILTIN_NUMFMTS: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  14: 'mm-dd-yy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yy h:mm',
  44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  49: '@',
};

interface ParsedStyles {
  cellXfs: CellStyle[];
  dxfs: Array<{ backgroundColor?: string; textColor?: string; bold?: boolean }>;
}

function parseStylesXml(stylesXml: string | null, themeColors: string[]): ParsedStyles {
  if (!stylesXml) return { cellXfs: [], dxfs: [] };

  // 1. numFmts
  const numFmts: Record<number, string> = { ...BUILTIN_NUMFMTS };
  const numFmtMatches = stylesXml.matchAll(/<numFmt\b([^/>]*)\/>/g);
  for (const m of numFmtMatches) {
    const a = parseXmlAttrs(m[1]);
    if (a.numFmtId !== undefined && a.formatCode !== undefined) {
      numFmts[Number(a.numFmtId)] = a.formatCode;
    }
  }

  // 2. fonts
  const fonts: Array<Partial<CellStyle>> = [];
  const fontsBlock = stylesXml.match(/<fonts\b[^>]*>([\s\S]*?)<\/fonts>/)?.[1] || '';
  for (const m of fontsBlock.matchAll(/<font\b[^>]*>([\s\S]*?)<\/font>/g)) {
    const inner = m[1];
    const f: Partial<CellStyle> = {};
    if (/<b(?:\s+val="([^"]*)")?\s*\/>/.test(inner)) {
      const bVal = inner.match(/<b\b([^/>]*)\/>/)?.[1] || '';
      const val = parseXmlAttrs(bVal).val;
      if (val !== '0' && val !== 'false') f.bold = true;
    }
    if (/<i(?:\s+val="([^"]*)")?\s*\/>/.test(inner)) {
      const iVal = inner.match(/<i\b([^/>]*)\/>/)?.[1] || '';
      const val = parseXmlAttrs(iVal).val;
      if (val !== '0' && val !== 'false') f.italic = true;
    }
    if (/<u\b([^/>]*)\/>/.test(inner)) {
      const uVal = parseXmlAttrs(inner.match(/<u\b([^/>]*)\/>/)?.[1] || '').val;
      if (uVal !== 'none') f.underline = true;
    }
    if (/<strike\b([^/>]*)\/>/.test(inner)) {
      const sVal = parseXmlAttrs(inner.match(/<strike\b([^/>]*)\/>/)?.[1] || '').val;
      if (sVal !== '0' && sVal !== 'false') f.strikethrough = true;
    }
    const szMatch = inner.match(/<sz\b([^/>]*)\/>/);
    if (szMatch) {
      const sz = Number(parseXmlAttrs(szMatch[1]).val);
      if (sz > 0) f.fontSize = sz;
    }
    const nameMatch = inner.match(/<name\b([^/>]*)\/>/);
    if (nameMatch) {
      const name = parseXmlAttrs(nameMatch[1]).val;
      if (name) f.fontFamily = name;
    }
    const colorMatch = inner.match(/<color\b([^/>]*)\/>/);
    if (colorMatch) {
      const c = resolveColorXml(colorMatch[1], themeColors);
      if (c) f.color = c;
    }
    fonts.push(f);
  }

  // 3. fills
  const fills: Array<string | undefined> = [];
  const fillsBlock = stylesXml.match(/<fills\b[^>]*>([\s\S]*?)<\/fills>/)?.[1] || '';
  for (const m of fillsBlock.matchAll(/<fill\b[^>]*>([\s\S]*?)<\/fill>/g)) {
    const inner = m[1];
    const patMatch = inner.match(/<patternFill\b([^>]*)>/);
    const patType = patMatch ? parseXmlAttrs(patMatch[1]).patternType : '';
    if (patType === 'solid') {
      const fgMatch = inner.match(/<fgColor\b([^/>]*)\/>/);
      const bgMatch = inner.match(/<bgColor\b([^/>]*)\/>/);
      const color =
        resolveColorXml(fgMatch?.[1], themeColors) ||
        resolveColorXml(bgMatch?.[1], themeColors);
      fills.push(color);
    } else {
      fills.push(undefined);
    }
  }

  // 4. borders
  const borders: Array<CellBorders | undefined> = [];
  const bordersBlock = stylesXml.match(/<borders\b[^>]*>([\s\S]*?)<\/borders>/)?.[1] || '';
  const mapBorderSide = (sideName: string, inner: string): string | undefined => {
    const tag = inner.match(new RegExp(`<${sideName}\\b([^>]*?)(?:\\/>|>([\\s\\S]*?)<\\/${sideName}>)`));
    if (!tag) return undefined;
    const attrs = parseXmlAttrs(tag[1]);
    if (!attrs.style || attrs.style === 'none') return undefined;
    const width =
      attrs.style === 'medium' || attrs.style === 'thick' || attrs.style === 'double'
        ? '2px'
        : '1px';
    const lineStyle =
      attrs.style === 'dashed' || attrs.style === 'mediumDashed'
        ? 'dashed'
        : attrs.style === 'dotted'
          ? 'dotted'
          : 'solid';
    const cTag = tag[2]?.match(/<color\b([^/>]*)\/>/);
    const color = resolveColorXml(cTag?.[1], themeColors) || '#94A3B8';
    return `${width} ${lineStyle} ${color}`;
  };
  for (const m of bordersBlock.matchAll(/<border\b[^>]*>([\s\S]*?)<\/border>/g)) {
    const inner = m[1];
    const b: CellBorders = {};
    const top = mapBorderSide('top', inner);
    const right = mapBorderSide('right', inner);
    const bottom = mapBorderSide('bottom', inner);
    const left = mapBorderSide('left', inner);
    if (top) b.top = top;
    if (right) b.right = right;
    if (bottom) b.bottom = bottom;
    if (left) b.left = left;
    borders.push(Object.keys(b).length > 0 ? b : undefined);
  }

  // 5. cellXfs
  const cellXfs: CellStyle[] = [];
  const xfsBlock = stylesXml.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/)?.[1] || '';
  for (const m of xfsBlock.matchAll(/<xf\b([^>]*?)(?:\/>|>([\s\S]*?)<\/xf>)/g)) {
    const attrs = parseXmlAttrs(m[1]);
    const inner = m[2] || '';
    const style: CellStyle = {};

    const fontId = Number(attrs.fontId);
    if (!isNaN(fontId) && fonts[fontId]) {
      Object.assign(style, fonts[fontId]);
    }
    const fillId = Number(attrs.fillId);
    if (!isNaN(fillId) && fills[fillId]) {
      style.backgroundColor = fills[fillId];
    }
    const borderId = Number(attrs.borderId);
    if (!isNaN(borderId) && borders[borderId]) {
      style.borders = borders[borderId];
    }
    const numFmtId = Number(attrs.numFmtId);
    if (!isNaN(numFmtId) && numFmts[numFmtId]) {
      const nf = excelNumFmtToStyle(numFmts[numFmtId]);
      if (nf.numberFormat) style.numberFormat = nf.numberFormat;
      if (nf.decimals !== undefined) style.decimals = nf.decimals;
    }

    const alignMatch = inner.match(/<alignment\b([^/>]*)\/>/);
    if (alignMatch) {
      const al = parseXmlAttrs(alignMatch[1]);
      if (al.horizontal === 'left' || al.horizontal === 'center' || al.horizontal === 'right') {
        style.horizontalAlign = al.horizontal;
      }
      if (al.vertical === 'top' || al.vertical === 'center' || al.vertical === 'bottom') {
        style.verticalAlign = al.vertical === 'center' ? 'middle' : al.vertical;
      }
      if (al.wrapText === '1' || al.wrapText === 'true') {
        style.wrapText = true;
      }
    }

    cellXfs.push(style);
  }

  // 6. dxfs (for conditional formatting)
  const dxfs: Array<{ backgroundColor?: string; textColor?: string; bold?: boolean }> = [];
  const dxfsBlock = stylesXml.match(/<dxfs\b[^>]*>([\s\S]*?)<\/dxfs>/)?.[1] || '';
  for (const m of dxfsBlock.matchAll(/<dxf\b[^>]*>([\s\S]*?)<\/dxf>/g)) {
    const inner = m[1];
    const dxf: { backgroundColor?: string; textColor?: string; bold?: boolean } = {};
    const fontSec = inner.match(/<font\b[^>]*>([\s\S]*?)<\/font>/)?.[1] || '';
    if (/<b(?:\s|\/|>)/.test(fontSec)) dxf.bold = true;
    const fc = fontSec.match(/<color\b([^/>]*)\/>/);
    if (fc) dxf.textColor = resolveColorXml(fc[1], themeColors);

    const fillSec = inner.match(/<fill\b[^>]*>([\s\S]*?)<\/fill>/)?.[1] || '';
    const bgc = fillSec.match(/<bgColor\b([^/>]*)\/>/);
    const fgc = fillSec.match(/<fgColor\b([^/>]*)\/>/);
    dxf.backgroundColor =
      resolveColorXml(bgc?.[1], themeColors) || resolveColorXml(fgc?.[1], themeColors);

    dxfs.push(dxf);
  }

  return { cellXfs, dxfs };
}

function cssBorderToOoxml(side: string, cssBorder?: string): string {
  if (!cssBorder) return `<${side}/>`;
  const parts = cssBorder.trim().split(/\s+/);
  const widthStr = parts[0] || '1px';
  const lineStr = parts[1] || 'solid';
  const colorStr = parts[2] || '#94A3B8';

  const px = parseFloat(widthStr) || 1;
  let style = 'thin';
  if (lineStr === 'dashed') style = 'dashed';
  else if (lineStr === 'dotted') style = 'dotted';
  else if (px >= 2) style = 'medium';

  const argb = cssColorToArgb(colorStr) || 'FF94A3B8';
  return `<${side} style="${style}"><color rgb="${argb}"/></${side}>`;
}

function buildStylesXmlForExport(
  workbook: Workbook,
  conditionalDxfList: Array<{ backgroundColor: string; textColor: string; bold?: boolean }>
): {
  stylesXml: string;
  getXfId: (style?: CellStyle, numFmtCode?: string) => number;
} {
  const numFmtsMap = new Map<string, number>();
  let nextNumFmtId = 164;
  const ensureNumFmt = (code?: string): number => {
    if (!code || code.toLowerCase() === 'general') return 0;
    if (code === '@') return 49;
    const existing = numFmtsMap.get(code);
    if (existing !== undefined) return existing;
    const id = nextNumFmtId++;
    numFmtsMap.set(code, id);
    return id;
  };

  const fonts: string[] = [
    '<font><sz val="11"/><color rgb="FF0F172A"/><name val="Inter"/></font>',
  ];
  const fontIndexMap = new Map<string, number>([[fonts[0], 0]]);

  const fills: string[] = [
    '<fill><patternFill patternType="none"/></fill>',
    '<fill><patternFill patternType="gray125"/></fill>',
  ];
  const fillIndexMap = new Map<string, number>([
    [fills[0], 0],
    [fills[1], 1],
  ]);

  const borders: string[] = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
  const borderIndexMap = new Map<string, number>([[borders[0], 0]]);

  const xfs: string[] = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  const xfIndexMap = new Map<string, number>([['0|0|0|0|', 0]]);

  const ensureFont = (style?: CellStyle): number => {
    if (!style) return 0;
    const hasFontProps =
      style.bold ||
      style.italic ||
      style.underline ||
      style.strikethrough ||
      style.fontSize ||
      style.fontFamily ||
      style.color;
    if (!hasFontProps) return 0;

    const b = style.bold ? '<b/>' : '';
    const i = style.italic ? '<i/>' : '';
    const u = style.underline ? '<u/>' : '';
    const strike = style.strikethrough ? '<strike/>' : '';
    const sz = `<sz val="${style.fontSize || 11}"/>`;
    const color = `<color rgb="${cssColorToArgb(style.color) || 'FF0F172A'}"/>`;
    const name = `<name val="${xmlEscape(style.fontFamily || 'Inter')}"/>`;
    const xml = `<font>${b}${i}${u}${strike}${sz}${color}${name}</font>`;
    const existing = fontIndexMap.get(xml);
    if (existing !== undefined) return existing;
    const idx = fonts.length;
    fonts.push(xml);
    fontIndexMap.set(xml, idx);
    return idx;
  };

  const ensureFill = (style?: CellStyle): number => {
    const argb = cssColorToArgb(style?.backgroundColor);
    if (!argb) return 0;
    const xml = `<fill><patternFill patternType="solid"><fgColor rgb="${argb}"/><bgColor indexed="64"/></patternFill></fill>`;
    const existing = fillIndexMap.get(xml);
    if (existing !== undefined) return existing;
    const idx = fills.length;
    fills.push(xml);
    fillIndexMap.set(xml, idx);
    return idx;
  };

  const ensureBorder = (style?: CellStyle): number => {
    const br = style?.borders;
    if (!br || (!br.top && !br.right && !br.bottom && !br.left)) return 0;
    const xml = `<border>${cssBorderToOoxml('left', br.left)}${cssBorderToOoxml('right', br.right)}${cssBorderToOoxml('top', br.top)}${cssBorderToOoxml('bottom', br.bottom)}<diagonal/></border>`;
    const existing = borderIndexMap.get(xml);
    if (existing !== undefined) return existing;
    const idx = borders.length;
    borders.push(xml);
    borderIndexMap.set(xml, idx);
    return idx;
  };

  const getXfId = (style?: CellStyle, numFmtCode?: string): number => {
    const numFmtId = ensureNumFmt(numFmtCode);
    const fontId = ensureFont(style);
    const fillId = ensureFill(style);
    const borderId = ensureBorder(style);
    const h = style?.horizontalAlign || '';
    const v = style?.verticalAlign === 'middle' ? 'center' : style?.verticalAlign || '';
    const wrap = style?.wrapText ? '1' : '';
    const alignKey = `${h},${v},${wrap}`;
    const cacheKey = `${numFmtId}|${fontId}|${fillId}|${borderId}|${alignKey}`;
    const existing = xfIndexMap.get(cacheKey);
    if (existing !== undefined) return existing;

    const applyNumFmt = numFmtId !== 0 ? ' applyNumberFormat="1"' : '';
    const applyFont = fontId !== 0 ? ' applyFont="1"' : '';
    const applyFill = fillId !== 0 ? ' applyFill="1"' : '';
    const applyBorder = borderId !== 0 ? ' applyBorder="1"' : '';
    const hasAlign = Boolean(h || v || wrap);
    const applyAlign = hasAlign ? ' applyAlignment="1"' : '';
    const alignAttrs = [
      h ? `horizontal="${h}"` : '',
      v ? `vertical="${v}"` : '',
      wrap ? 'wrapText="1"' : '',
    ]
      .filter(Boolean)
      .join(' ');
    const alignTag = hasAlign ? `<alignment ${alignAttrs}/>` : '';

    const xml = `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"${applyNumFmt}${applyFont}${applyFill}${applyBorder}${applyAlign}>${alignTag}</xf>`;
    const idx = xfs.length;
    xfs.push(xml);
    xfIndexMap.set(cacheKey, idx);
    return idx;
  };

  // Pre-register every cell style in workbook
  for (const sheet of workbook.sheets) {
    for (const cell of Object.values(sheet.cells)) {
      if (!cell) continue;
      const fmtCode = styleToExcelNumFmt(cell.style);
      if (cell.style || fmtCode) {
        getXfId(cell.style, fmtCode);
      }
    }
  }

  const numFmtsXml =
    numFmtsMap.size > 0
      ? `<numFmts count="${numFmtsMap.size}">${Array.from(numFmtsMap.entries())
          .map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${xmlEscape(code)}"/>`)
          .join('')}</numFmts>`
      : '';

  const dxfsXml =
    conditionalDxfList.length > 0
      ? `<dxfs count="${conditionalDxfList.length}">${conditionalDxfList
          .map((d) => {
            const fg = cssColorToArgb(d.textColor) || 'FF0F172A';
            const bg = cssColorToArgb(d.backgroundColor) || 'FFE0F2FE';
            const bTag = d.bold ? '<b/>' : '';
            return `<dxf><font>${bTag}<color rgb="${fg}"/></font><fill><patternFill patternType="solid"><fgColor rgb="${bg}"/><bgColor rgb="${bg}"/></patternFill></fill></dxf>`;
          })
          .join('')}</dxfs>`
      : '<dxfs count="0"/>';

  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    numFmtsXml +
    `<fonts count="${fonts.length}">${fonts.join('')}</fonts>` +
    `<fills count="${fills.length}">${fills.join('')}</fills>` +
    `<borders count="${borders.length}">${borders.join('')}</borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>` +
    `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
    dxfsXml +
    `<tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleMedium4"/>` +
    `</styleSheet>`;

  return { stylesXml, getXfId };
}

function mapWorkbookSheetPaths(cfb: CfbContainer): Record<string, string> {
  const map: Record<string, string> = {};
  const wbEntry = xlsxLib.CFB.find(cfb, '/xl/workbook.xml');
  const relsEntry = xlsxLib.CFB.find(cfb, '/xl/_rels/workbook.xml.rels');
  if (!wbEntry || !relsEntry) return map;

  const wbXml = decodeTextBuffer(wbEntry.content);
  const relsXml = decodeTextBuffer(relsEntry.content);

  const relTargets: Record<string, string> = {};
  for (const m of relsXml.matchAll(/<Relationship\b([^/>]*)\/>/g)) {
    const a = parseXmlAttrs(m[1]);
    if (a.Id && a.Target) {
      const target = a.Target.startsWith('/') ? a.Target : `/xl/${a.Target.replace(/^\.\//, '')}`;
      relTargets[a.Id] = target;
    }
  }

  for (const m of wbXml.matchAll(/<sheet\b([^/>]*)\/>/g)) {
    const a = parseXmlAttrs(m[1]);
    const rId = a['r:id'] || a.id;
    if (a.name && rId && relTargets[rId]) {
      map[a.name] = relTargets[rId];
    }
  }
  return map;
}

const EXCEL_ERROR_NUM_BY_CODE: Record<string, number> = {
  '#NULO!': 0x00,
  '#NULL!': 0x00,
  '#DIV/0!': 0x07,
  '#VALOR!': 0x0f,
  '#VALUE!': 0x0f,
  '#REF!': 0x17,
  '#NOME?': 0x1d,
  '#NAME?': 0x1d,
  '#NUM!': 0x24,
  '#N/D': 0x2a,
  '#N/A': 0x2a,
  '#CIRC!': 0x0f,
};

function ptBrErrorToExcelNum(err: string): number {
  return EXCEL_ERROR_NUM_BY_CODE[err.toUpperCase()] ?? 0x0f;
}

function excelErrorToPtBr(err: string): string {
  const u = err.trim().toUpperCase();
  if (u === '#N/A') return '#N/D';
  if (u === '#VALUE!') return '#VALOR!';
  if (u === '#NAME?') return '#NOME?';
  if (u === '#NULL!') return '#NULO!';
  return u;
}

/* ============================================================================
 * 4. XLSX EXPORT (FULL STYLE, FORMULA, VALIDATION, FREEZE, AUTOFILTER, PRINT)
 * ========================================================================== */

function insertBeforeFirstMatchingTag(
  xml: string,
  snippet: string,
  candidateClosingOrNextTags: string[]
): string {
  if (!snippet) return xml;
  for (const tag of candidateClosingOrNextTags) {
    const idx = xml.indexOf(tag);
    if (idx !== -1) {
      return xml.slice(0, idx) + snippet + xml.slice(idx);
    }
  }
  return xml.replace('</worksheet>', `${snippet}</worksheet>`);
}

function buildDataValidationsXml(sheet: Sheet): string {
  // Group contiguous identical validations by column or individual cells cleanly
  const entries: Array<{ sqref: string; v: DataValidation }> = [];
  const grouped = new Map<string, { v: DataValidation; rowsByCol: Map<number, number[]> }>();

  for (const [k, cell] of Object.entries(sheet.cells)) {
    if (!cell?.validation) continue;
    const { row, col } = parseCellKey(k);
    const sig = JSON.stringify(cell.validation);
    let bucket = grouped.get(sig);
    if (!bucket) {
      bucket = { v: cell.validation, rowsByCol: new Map() };
      grouped.set(sig, bucket);
    }
    const list = bucket.rowsByCol.get(col) || [];
    list.push(row);
    bucket.rowsByCol.set(col, list);
  }

  for (const { v, rowsByCol } of grouped.values()) {
    const refs: string[] = [];
    for (const [col, rows] of rowsByCol.entries()) {
      const sorted = [...rows].sort((a, b) => a - b);
      let start = sorted[0];
      let prev = sorted[0];
      const letter = colIndexToLetter(col);
      for (let i = 1; i <= sorted.length; i++) {
        if (i < sorted.length && sorted[i] === prev + 1) {
          prev = sorted[i];
        } else {
          refs.push(
            start === prev ? `${letter}${start + 1}` : `${letter}${start + 1}:${letter}${prev + 1}`
          );
          if (i < sorted.length) {
            start = sorted[i];
            prev = sorted[i];
          }
        }
      }
    }
    if (refs.length > 0) {
      entries.push({ sqref: refs.join(' '), v });
    }
  }

  if (entries.length === 0) return '';

  const items = entries
    .map(({ sqref, v }) => {
      if (v.type === 'list' && v.options && v.options.length > 0) {
        const listFormula = `"${v.options.join(',')}"`;
        return `<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="${sqref}"><formula1>${xmlEscape(listFormula)}</formula1></dataValidation>`;
      }
      const typeAttr = v.type === 'textLength' ? 'textLength' : 'decimal';
      const opAttr = v.operator || 'between';
      const f1 = v.min !== undefined ? `<formula1>${v.min}</formula1>` : '';
      const f2 = v.max !== undefined ? `<formula2>${v.max}</formula2>` : '';
      return `<dataValidation type="${typeAttr}" operator="${opAttr}" allowBlank="1" sqref="${sqref}">${f1}${f2}</dataValidation>`;
    })
    .join('');

  return `<dataValidations count="${entries.length}">${items}</dataValidations>`;
}

function buildConditionalFormattingXml(
  sheet: Sheet,
  dxfOffset: number
): { xml: string; addedDxfs: Array<{ backgroundColor: string; textColor: string; bold?: boolean }> } {
  if (!sheet.conditionalRules || sheet.conditionalRules.length === 0) {
    return { xml: '', addedDxfs: [] };
  }

  const addedDxfs: Array<{ backgroundColor: string; textColor: string; bold?: boolean }> = [];
  const blocks: string[] = [];

  sheet.conditionalRules.forEach((rule, idx) => {
    const sqref = rangeToA1(rule.range);
    const dxfId = dxfOffset + addedDxfs.length;
    addedDxfs.push({
      backgroundColor: rule.backgroundColor,
      textColor: rule.textColor,
      bold: rule.bold,
    });
    const priority = idx + 1;

    if (rule.type === 'duplicate') {
      blocks.push(
        `<conditionalFormatting sqref="${sqref}"><cfRule type="duplicateValues" dxfId="${dxfId}" priority="${priority}"/></conditionalFormatting>`
      );
      return;
    }

    const rawVal = (rule.value ?? '').trim();
    const isNum = /^-?\d+([.,]\d+)?$/.test(rawVal);
    const formulaVal = isNum ? rawVal.replace(',', '.') : `"${xmlEscape(rawVal)}"`;

    if (rule.type === 'contains') {
      const topLeft = rangeToA1({
        startRow: rule.range.startRow,
        startCol: rule.range.startCol,
        endRow: rule.range.startRow,
        endCol: rule.range.startCol,
      });
      const textEsc = xmlEscape(rawVal);
      blocks.push(
        `<conditionalFormatting sqref="${sqref}"><cfRule type="containsText" dxfId="${dxfId}" priority="${priority}" operator="containsText" text="${textEsc}"><formula>NOT(ISERROR(SEARCH("${textEsc}",${topLeft})))</formula></cfRule></conditionalFormatting>`
      );
      return;
    }

    const op =
      rule.type === 'greaterThan'
        ? 'greaterThan'
        : rule.type === 'lessThan'
          ? 'lessThan'
          : 'equal';
    blocks.push(
      `<conditionalFormatting sqref="${sqref}"><cfRule type="cellIs" dxfId="${dxfId}" priority="${priority}" operator="${op}"><formula>${formulaVal}</formula></cfRule></conditionalFormatting>`
    );
  });

  return { xml: blocks.join(''), addedDxfs };
}

export function buildXlsxBytes(
  workbook: Workbook,
  evaluated: Record<string, Record<string, EvaluatedCell>>
): Uint8Array {
  const wb = xlsxLib.utils.book_new();
  const usedNames = new Set<string>();
  const sheetMeta: Array<{ sheet: Sheet; exportedName: string; cellXfByAddr: Record<string, number> }> = [];

  const allDxfs: Array<{ backgroundColor: string; textColor: string; bold?: boolean }> = [];
  const cfXmlPerSheet: string[] = [];

  for (const sheet of workbook.sheets) {
    const cfBuilt = buildConditionalFormattingXml(sheet, allDxfs.length);
    allDxfs.push(...cfBuilt.addedDxfs);
    cfXmlPerSheet.push(cfBuilt.xml);
  }

  const { stylesXml, getXfId } = buildStylesXmlForExport(workbook, allDxfs);

  workbook.sheets.forEach((sheet, sIdx) => {
    const exportedName = sanitizeSheetName(sheet.name, usedNames);
    let maxRow = 0;
    let maxCol = 0;

    for (const k of Object.keys(sheet.cells)) {
      const { row, col } = parseCellKey(k);
      if (row > maxRow) maxRow = row;
      if (col > maxCol) maxCol = col;
    }
    for (const m of sheet.merges) {
      if (m.endRow > maxRow) maxRow = m.endRow;
      if (m.endCol > maxCol) maxCol = m.endCol;
    }
    if (sheet.autoFilter?.enabled) {
      if (sheet.autoFilter.headerRow > maxRow) maxRow = sheet.autoFilter.headerRow;
      if (sheet.autoFilter.endCol > maxCol) maxCol = sheet.autoFilter.endCol;
    }

    const ws: XLSX.WorkSheet = {};
    const evalMap = evaluated[sheet.id] || {};
    const cellXfByAddr: Record<string, number> = {};

    for (const [k, cell] of Object.entries(sheet.cells)) {
      if (!cell) continue;
      const hasContent = cell.raw !== '';
      const hasMeta =
        Boolean(cell.style) ||
        Boolean(cell.comment) ||
        Boolean(cell.hyperlink) ||
        Boolean(cell.validation);
      if (!hasContent && !hasMeta) continue;

      const { row, col } = parseCellKey(k);
      const addr = xlsxLib.utils.encode_cell({ r: row, c: col });
      const ev = evalMap[k];
      const numFmtCode = styleToExcelNumFmt(cell.style);

      let cellObj: XLSX.CellObject;
      if (cell.raw.startsWith('=')) {
        const enFormula = ptBrFormulaToExcelEn(cell.raw.slice(1));
        if (ev?.error) {
          cellObj = {
            t: 'e',
            v: ptBrErrorToExcelNum(ev.error),
            f: enFormula,
          };
        } else {
          const val = ev?.value;
          cellObj = {
            t: typeof val === 'number' ? 'n' : typeof val === 'boolean' ? 'b' : 's',
            v: val ?? '',
            f: enFormula,
          };
        }
      } else if (!hasContent) {
        cellObj = { t: 's', v: '' };
      } else if (cell.style?.numberFormat === 'date') {
        const serial = parsePtBrOrIsoDateToExcelSerial(cell.raw);
        if (serial !== null) {
          cellObj = { t: 'n', v: serial };
        } else {
          const val = ev?.value ?? parseRawToPrimitive(cell.raw);
          cellObj = {
            t: typeof val === 'number' ? 'n' : typeof val === 'boolean' ? 'b' : 's',
            v: val ?? '',
          };
        }
      } else if (cell.style?.numberFormat === 'text') {
        cellObj = { t: 's', v: cell.raw };
      } else {
        const val = ev?.value ?? parseRawToPrimitive(cell.raw);
        cellObj = {
          t: typeof val === 'number' ? 'n' : typeof val === 'boolean' ? 'b' : 's',
          v: val ?? '',
        };
      }

      if (numFmtCode) {
        cellObj.z = numFmtCode;
      }
      const safeLink = sanitizeHyperlink(cell.hyperlink);
      if (safeLink) {
        cellObj.l = { Target: safeLink };
      }
      if (cell.comment) {
        cellObj.c = [{ a: 'ECXELL', t: cell.comment }];
      }

      ws[addr] = cellObj;

      if (cell.style || numFmtCode) {
        cellXfByAddr[addr] = getXfId(cell.style, numFmtCode);
      }
    }

    ws['!ref'] = xlsxLib.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: maxRow, c: maxCol },
    });

    // Columns (width + hidden)
    const maxColWidthIdx = Math.max(
      maxCol,
      ...Object.keys(sheet.colWidths).map(Number),
      ...(sheet.hiddenCols || []),
      0
    );
    const cols: XLSX.ColInfo[] = [];
    const hiddenColSet = new Set(sheet.hiddenCols || []);
    for (let c = 0; c <= maxColWidthIdx; c++) {
      const px = sheet.colWidths[c] || 110;
      const colInfo: XLSX.ColInfo = { wpx: px };
      if (hiddenColSet.has(c)) colInfo.hidden = true;
      cols.push(colInfo);
    }
    ws['!cols'] = cols;

    // Rows (height + hidden)
    const maxRowHeightIdx = Math.max(
      maxRow,
      ...Object.keys(sheet.rowHeights).map(Number),
      ...(sheet.hiddenRows || []),
      0
    );
    const rows: XLSX.RowInfo[] = [];
    const hiddenRowSet = new Set(sheet.hiddenRows || []);
    let hasRowCustom = false;
    for (let r = 0; r <= maxRowHeightIdx; r++) {
      const h = sheet.rowHeights[r];
      const hidden = hiddenRowSet.has(r);
      if (h !== undefined || hidden) {
        hasRowCustom = true;
        const info: XLSX.RowInfo = {};
        if (h !== undefined) info.hpx = h;
        if (hidden) info.hidden = true;
        rows[r] = info;
      }
    }
    if (hasRowCustom) {
      ws['!rows'] = rows;
    }

    // Merges
    if (sheet.merges.length > 0) {
      ws['!merges'] = sheet.merges.map((m) => {
        const norm = normalizeRange({
          startRow: m.startRow,
          startCol: m.startCol,
          endRow: m.endRow,
          endCol: m.endCol,
        });
        return {
          s: { r: norm.startRow, c: norm.startCol },
          e: { r: norm.endRow, c: norm.endCol },
        };
      });
    }

    // AutoFilter
    if (sheet.autoFilter?.enabled) {
      const afEndRow = Math.max(sheet.autoFilter.headerRow, maxRow);
      ws['!autofilter'] = {
        ref: rangeToA1({
          startRow: sheet.autoFilter.headerRow,
          startCol: sheet.autoFilter.startCol,
          endRow: afEndRow,
          endCol: Math.max(sheet.autoFilter.startCol, sheet.autoFilter.endCol),
        }),
      };
    }

    // Margins
    const margins = workbook.pageSetup?.margins || 'normal';
    ws['!margins'] =
      margins === 'narrow'
        ? { left: 0.25, right: 0.25, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }
        : margins === 'wide'
          ? { left: 1.0, right: 1.0, top: 1.0, bottom: 1.0, header: 0.5, footer: 0.5 }
          : { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };

    xlsxLib.utils.book_append_sheet(wb, ws, exportedName);
    sheetMeta.push({ sheet, exportedName, cellXfByAddr });
    void sIdx;
  });

  const baseArray = xlsxLib.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer | Uint8Array;
  const cfb = xlsxLib.CFB.read(new Uint8Array(baseArray), { type: 'array' });

  // Patch styles.xml
  const stylesEntry = xlsxLib.CFB.find(cfb, '/xl/styles.xml');
  if (stylesEntry) {
    stylesEntry.content = encodeTextBuffer(stylesXml);
  }

  const sheetPathMap = mapWorkbookSheetPaths(cfb);
  const orientation = workbook.pageSetup?.orientation || 'landscape';

  sheetMeta.forEach((meta, idx) => {
    const { sheet, exportedName, cellXfByAddr } = meta;
    const sheetPath = sheetPathMap[exportedName] || `/xl/worksheets/sheet${idx + 1}.xml`;
    const sheetEntry = xlsxLib.CFB.find(cfb, sheetPath);
    if (!sheetEntry) return;

    let xml = decodeTextBuffer(sheetEntry.content);

    // 1. Sheet tabColor (<sheetPr><tabColor rgb="..."/></sheetPr>)
    const tabArgb = cssColorToArgb(sheet.tabColor);
    if (tabArgb) {
      const sheetPrTag = `<sheetPr><tabColor rgb="${tabArgb}"/></sheetPr>`;
      if (xml.includes('<sheetPr')) {
        xml = xml.replace(/<sheetPr[\s\S]*?(?:\/>|<\/sheetPr>)/, sheetPrTag);
      } else {
        xml = xml.replace(/(<worksheet\b[^>]*>)/, `$1${sheetPrTag}`);
      }
    }

    // 2. sheetView (showGridLines + freezePane)
    const showGridAttr = sheet.showGridlines === false ? ' showGridLines="0"' : '';
    const fRows = sheet.freezePane?.rows || 0;
    const fCols = sheet.freezePane?.cols || 0;
    let paneTag = '';
    if (fRows > 0 || fCols > 0) {
      const topLeft = `${colIndexToLetter(fCols)}${fRows + 1}`;
      const activePane =
        fRows > 0 && fCols > 0 ? 'bottomRight' : fRows > 0 ? 'bottomLeft' : 'topRight';
      const xAttr = fCols > 0 ? ` xSplit="${fCols}"` : '';
      const yAttr = fRows > 0 ? ` ySplit="${fRows}"` : '';
      paneTag = `<pane${xAttr}${yAttr} topLeftCell="${topLeft}" activePane="${activePane}" state="frozen"/>`;
    }
    const newSheetView = paneTag
      ? `<sheetView workbookViewId="0"${showGridAttr}>${paneTag}</sheetView>`
      : `<sheetView workbookViewId="0"${showGridAttr}/>`;
    xml = xml.replace(/<sheetView\b[^>]*?(?:\/>|>[\s\S]*?<\/sheetView>)/, newSheetView);

    // 3. Apply exact cell xfId attributes
    xml = xml.replace(/<c r="([A-Z]+[0-9]+)"([^>]*)>/g, (full, addr: string, rest: string) => {
      const xfId = cellXfByAddr[addr];
      if (xfId === undefined) return full;
      const cleaned = rest.replace(/\s+s="\d+"/, '');
      return `<c r="${addr}" s="${xfId}"${cleaned}>`;
    });

    // 4. Conditional Formatting
    const cfXml = cfXmlPerSheet[idx];
    if (cfXml) {
      xml = insertBeforeFirstMatchingTag(xml, cfXml, [
        '<dataValidations',
        '<hyperlinks',
        '<printOptions',
        '<pageMargins',
        '<pageSetup',
        '<ignoredErrors',
        '<legacyDrawing',
        '</worksheet>',
      ]);
    }

    // 5. Data Validations
    const dvXml = buildDataValidationsXml(sheet);
    if (dvXml) {
      xml = insertBeforeFirstMatchingTag(xml, dvXml, [
        '<hyperlinks',
        '<printOptions',
        '<pageMargins',
        '<pageSetup',
        '<ignoredErrors',
        '<legacyDrawing',
        '</worksheet>',
      ]);
    }

    // 6. Page Setup orientation
    const pageSetupTag = `<pageSetup orientation="${orientation}" paperSize="9"/>`;
    if (xml.includes('<pageSetup')) {
      xml = xml.replace(/<pageSetup\b[^>]*\/>/, pageSetupTag);
    } else {
      xml = insertBeforeFirstMatchingTag(xml, pageSetupTag, [
        '<headerFooter',
        '<ignoredErrors',
        '<legacyDrawing',
        '</worksheet>',
      ]);
    }

    sheetEntry.content = encodeTextBuffer(xml);
  });

  return xlsxLib.CFB.write(cfb, { type: 'array', fileType: 'zip' }) as Uint8Array;
}

/* ============================================================================
 * 5. CSV BUILD & PARSE (RFC-4180 + UTF-8 BOM + PT-BR / EN)
 * ========================================================================== */

function escapeCsvField(value: string, delimiter: string): string {
  const needsQuotes =
    value.includes(delimiter) ||
    value.includes('"') ||
    value.includes('\n') ||
    value.includes('\r');
  if (!needsQuotes) return value;
  return `"${value.replace(/"/g, '""')}"`;
}

function protectCsvFormulaInjection(value: string, isNumericValue: boolean): string {
  if (!value) return value;
  const first = value[0];
  if (first === '-' && isNumericValue) {
    return value;
  }
  if (first === '=' || first === '+' || first === '-' || first === '@' || first === '\t') {
    return `'${value}`;
  }
  return value;
}

export function buildCsvString(
  workbook: Workbook,
  evaluated: Record<string, Record<string, EvaluatedCell>>,
  options: CsvExportOptions = {}
): string {
  const delimiter = options.delimiter || ';';
  const includeBom = options.includeBom !== false;
  const active =
    workbook.sheets.find((s) => s.id === workbook.activeSheetId) || workbook.sheets[0];
  const evalMap = evaluated[active.id] || {};

  let maxRow = 0;
  let maxCol = 0;
  for (const [k, cell] of Object.entries(active.cells)) {
    if (!cell || cell.raw === '') continue;
    const { row, col } = parseCellKey(k);
    if (row > maxRow) maxRow = row;
    if (col > maxCol) maxCol = col;
  }

  const lines: string[] = [];
  for (let r = 0; r <= maxRow; r++) {
    const rowVals: string[] = [];
    for (let c = 0; c <= maxCol; c++) {
      const k = cellKey(r, c);
      const cell = active.cells[k];
      if (!cell || cell.raw === '') {
        rowVals.push('');
        continue;
      }
      const ev = evalMap[k];
      const text = ev?.formatted ?? cell.raw;
      const isLegitNegativeNumber =
        typeof ev?.value === 'number' ||
        /^-\d+(?:\.\d{3})*(?:[.,]\d+)?%?$/.test(text.trim());
      const safeText = protectCsvFormulaInjection(text, isLegitNegativeNumber);
      rowVals.push(escapeCsvField(safeText, delimiter));
    }
    lines.push(rowVals.join(delimiter));
  }

  const body = lines.join('\r\n');
  return includeBom ? '\uFEFF' + body : body;
}

export function detectCsvDelimiter(sampleText: string): CsvDelimiter {
  const candidates: CsvDelimiter[] = [';', ',', '\t'];
  const scores: Record<CsvDelimiter, number[]> = { ';': [], ',': [], '\t': [] };

  let lineCount = 0;
  let inQuotes = false;
  const counts: Record<CsvDelimiter, number> = { ';': 0, ',': 0, '\t': 0 };

  for (let i = 0; i < sampleText.length && lineCount < 10; i++) {
    const ch = sampleText[i];
    if (ch === '"') {
      if (inQuotes && sampleText[i + 1] === '"') {
        i++;
      } else {
        inQuotes = !inQuotes;
      }
      continue;
    }
    if (!inQuotes) {
      if (ch === ';' || ch === ',' || ch === '\t') {
        counts[ch]++;
      } else if (ch === '\n') {
        candidates.forEach((d) => {
          scores[d].push(counts[d]);
          counts[d] = 0;
        });
        lineCount++;
      }
    }
  }
  if (counts[';'] > 0 || counts[','] > 0 || counts['\t'] > 0) {
    candidates.forEach((d) => scores[d].push(counts[d]));
  }

  let best: CsvDelimiter = ';';
  let bestScore = -1;
  for (const d of candidates) {
    const arr = scores[d];
    const total = arr.reduce((a, b) => a + b, 0);
    if (total === 0) continue;
    const min = Math.min(...arr);
    const max = Math.max(...arr);
    // Reward consistent column counts across lines
    const consistencyBonus = arr.length > 1 && min === max ? total * 2 : 0;
    const score = total + consistencyBonus;
    if (score > bestScore) {
      bestScore = score;
      best = d;
    }
  }
  return best;
}

export function parseCsvRows(text: string, delimiter: CsvDelimiter): string[][] {
  const clean = text.replace(/^\uFEFF/, '');
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;
  let i = 0;

  while (i < clean.length) {
    const ch = clean[i];
    if (inQuotes) {
      if (ch === '"') {
        if (clean[i + 1] === '"') {
          field += '"';
          i += 2;
        } else {
          inQuotes = false;
          i++;
        }
      } else {
        field += ch;
        i++;
      }
    } else {
      if (ch === '"' && field === '') {
        inQuotes = true;
        i++;
      } else if (ch === delimiter) {
        row.push(field);
        field = '';
        i++;
      } else if (ch === '\r') {
        if (clean[i + 1] === '\n') i++;
        row.push(field);
        rows.push(row);
        row = [];
        field = '';
        i++;
      } else if (ch === '\n') {
        row.push(field);
        rows.push(row);
        row = [];
        field = '';
        i++;
      } else {
        field += ch;
        i++;
      }
    }
  }

  if (field !== '' || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  // Drop trailing empty line caused by final newline
  if (rows.length > 0) {
    const last = rows[rows.length - 1];
    if (last.length === 1 && last[0] === '') {
      rows.pop();
    }
  }

  return rows;
}

function decodeCsvBytes(bytes: Uint8Array): string {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

function exceedsCsvRowLimit(text: string, maxRows: number): boolean {
  let rows = 0;
  let inQuotes = false;
  let hasContentInRow = false;
  const start = text.charCodeAt(0) === 0xfeff ? 1 : 0;

  for (let i = start; i < text.length; i++) {
    const ch = text.charCodeAt(i);
    if (ch === 34) {
      hasContentInRow = true;
      if (inQuotes && text.charCodeAt(i + 1) === 34) {
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (!inQuotes && (ch === 10 || ch === 13)) {
      if (ch === 13 && text.charCodeAt(i + 1) === 10) i++;
      rows++;
      if (rows > maxRows) return true;
      hasContentInRow = false;
    } else {
      hasContentInRow = true;
    }
  }

  if (hasContentInRow) rows++;
  return rows > maxRows;
}

function importCsvBytesToWorkbook(
  bytes: Uint8Array,
  filename: string,
  options: CsvImportOptions = {}
): Workbook {
  const text = decodeCsvBytes(bytes);
  if (exceedsCsvRowLimit(text, MAX_IMPORT_ROWS)) {
    throw new Error(IMPORT_DIMENSION_LIMIT_ERROR);
  }
  const delimiter: CsvDelimiter =
    options.delimiter && options.delimiter !== 'auto'
      ? options.delimiter
      : filename.toLowerCase().endsWith('.tsv')
        ? '\t'
        : detectCsvDelimiter(text);

  const rows = parseCsvRows(text, delimiter);
  if (rows.length === 0) {
    throw new Error('O arquivo CSV está vazio.');
  }
  if (rows.length > MAX_IMPORT_ROWS) {
    throw new Error(IMPORT_DIMENSION_LIMIT_ERROR);
  }

  let totalFilledCells = 0;
  let maxColCount = 0;
  for (const cols of rows) {
    if (cols.length > maxColCount) maxColCount = cols.length;
    if (maxColCount > MAX_IMPORT_COLS) {
      throw new Error(IMPORT_DIMENSION_LIMIT_ERROR);
    }
    for (const rawVal of cols) {
      if (rawVal !== '') {
        totalFilledCells++;
        if (totalFilledCells > MAX_IMPORT_CELLS) {
          throw new Error(IMPORT_DIMENSION_LIMIT_ERROR);
        }
      }
    }
  }

  const cells: Record<string, CellData> = {};
  let maxCol = 0;

  rows.forEach((cols, r) => {
    if (cols.length - 1 > maxCol) maxCol = cols.length - 1;
    cols.forEach((rawVal, c) => {
      if (rawVal === '') return;
      const trimmed = rawVal.trim();
      let style: CellStyle | undefined;
      let storedRaw = rawVal;

      if (trimmed.startsWith('=')) {
        storedRaw = trimmed.includes(';')
          ? trimmed
          : excelEnFormulaToPtBr(trimmed.slice(1));
      } else if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(trimmed)) {
        storedRaw = trimmed;
        style = { numberFormat: 'date' };
      } else if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) {
        const [y, m, d] = trimmed.split('-');
        storedRaw = `${d}/${m}/${y}`;
        style = { numberFormat: 'date' };
      } else if (/^-?\d+([.,]\d+)?%$/.test(trimmed)) {
        storedRaw = trimmed;
        style = { numberFormat: 'percent', decimals: 1 };
      } else if (/^R\$\s*-?[\d.,]+$/i.test(trimmed)) {
        const parsed = parseRawToPrimitive(trimmed);
        if (typeof parsed === 'number') {
          storedRaw = String(parsed);
          style = { numberFormat: 'currency', decimals: 2 };
        }
      }

      cells[cellKey(r, c)] = { raw: storedRaw, ...(style ? { style } : {}) };
    });
  });

  const sheet: Sheet = {
    id: `sheet-csv-${Date.now()}`,
    name: filename.replace(/\.(csv|tsv|txt)$/i, '').slice(0, 31) || 'Dados CSV',
    rowCount: Math.max(80, rows.length + 25),
    colCount: Math.max(26, maxCol + 5),
    cells,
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

  return {
    id: `wb-imp-${Date.now()}`,
    title: filename,
    activeSheetId: sheet.id,
    sheets: [sheet],
    themeAccent: 'sky',
    pageSetup: { orientation: 'landscape', margins: 'normal' },
  };
}

/* ============================================================================
 * 6. PUBLIC EXPORT & IMPORT ENTRYPOINTS
 * ========================================================================== */

export function exportWorkbookToXlsx(
  workbook: Workbook,
  evaluated: Record<string, Record<string, EvaluatedCell>>,
  format: 'xlsx' | 'csv' = 'xlsx',
  csvOptions: CsvExportOptions = {}
) {
  const baseName = workbook.title.replace(/\.(xlsx|xlsm|xls|csv|tsv)$/i, '') || 'ECXELL';

  if (format === 'csv') {
    const csv = buildCsvString(workbook, evaluated, csvOptions);
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    triggerDownload(blob, `${baseName}.csv`);
    return;
  }

  const bytes = buildXlsxBytes(workbook, evaluated);
  const blob = new Blob([bytes.buffer as ArrayBuffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  triggerDownload(blob, `${baseName}.xlsx`);
}

function triggerDownload(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

interface ParsedSheetExtras {
  tabColor?: string;
  showGridlines: boolean;
  freezePane: { rows: number; cols: number };
  cellStyleIndices: Record<string, number>;
  validations: Array<{ sqref: string; validation: DataValidation }>;
  conditionalRules: ConditionalRule[];
  pageSetup?: PageSetup;
}

function parseWorksheetXmlExtras(
  sheetXml: string,
  dxfs: ParsedStyles['dxfs'],
  themeColors: string[]
): ParsedSheetExtras {
  const extras: ParsedSheetExtras = {
    showGridlines: true,
    freezePane: { rows: 0, cols: 0 },
    cellStyleIndices: {},
    validations: [],
    conditionalRules: [],
  };

  // Tab color
  const tabColorMatch = sheetXml.match(/<tabColor\b([^/>]*)\/>/);
  if (tabColorMatch) {
    extras.tabColor = resolveColorXml(tabColorMatch[1], themeColors);
  }

  // SheetView (showGridLines & freezePane)
  const svMatch = sheetXml.match(/<sheetView\b([^>]*?)(?:\/>|>([\s\S]*?)<\/sheetView>)/);
  if (svMatch) {
    const svAttrs = parseXmlAttrs(svMatch[1]);
    if (svAttrs.showGridLines === '0' || svAttrs.showGridLines === 'false') {
      extras.showGridlines = false;
    }
    const svInner = svMatch[2] || '';
    const paneMatch = svInner.match(/<pane\b([^/>]*)\/>/);
    if (paneMatch) {
      const pAttrs = parseXmlAttrs(paneMatch[1]);
      if (pAttrs.state === 'frozen' || pAttrs.state === 'frozenSplit') {
        extras.freezePane = {
          rows: Math.max(0, Math.round(Number(pAttrs.ySplit) || 0)),
          cols: Math.max(0, Math.round(Number(pAttrs.xSplit) || 0)),
        };
      }
    }
  }

  // Cell style index s="..."
  for (const m of sheetXml.matchAll(/<c\b([^>]*)>/g)) {
    const attrs = parseXmlAttrs(m[1]);
    if (attrs.r && attrs.s !== undefined) {
      const sIdx = Number(attrs.s);
      if (!isNaN(sIdx)) {
        extras.cellStyleIndices[attrs.r] = sIdx;
      }
    }
  }

  // Data Validations
  for (const m of sheetXml.matchAll(/<dataValidation\b([^>]*)>([\s\S]*?)<\/dataValidation>/g)) {
    const attrs = parseXmlAttrs(m[1]);
    const inner = m[2];
    if (!attrs.sqref) continue;
    if (attrs.type === 'list') {
      const f1 = inner.match(/<formula1>([\s\S]*?)<\/formula1>/)?.[1];
      if (f1) {
        const cleaned = xmlUnescape(f1.trim()).replace(/^"|"$/g, '');
        const options = cleaned
          .split(/[,;]/)
          .map((o) => o.trim())
          .filter(Boolean);
        if (options.length > 0) {
          extras.validations.push({
            sqref: attrs.sqref,
            validation: { type: 'list', options },
          });
        }
      }
    } else if (attrs.type === 'whole' || attrs.type === 'decimal' || attrs.type === 'textLength') {
      const f1 = inner.match(/<formula1>([\s\S]*?)<\/formula1>/)?.[1];
      const f2 = inner.match(/<formula2>([\s\S]*?)<\/formula2>/)?.[1];
      const opMap: Record<string, DataValidation['operator']> = {
        between: 'between',
        greaterThan: 'greaterThan',
        lessThan: 'lessThan',
        equal: 'equal',
      };
      extras.validations.push({
        sqref: attrs.sqref,
        validation: {
          type: attrs.type === 'textLength' ? 'textLength' : 'number',
          operator: opMap[attrs.operator || 'between'] || 'between',
          min: f1 !== undefined && !isNaN(Number(f1)) ? Number(f1) : undefined,
          max: f2 !== undefined && !isNaN(Number(f2)) ? Number(f2) : undefined,
        },
      });
    }
  }

  // Conditional Formatting
  let cfCount = 0;
  for (const cfBlock of sheetXml.matchAll(
    /<conditionalFormatting\b([^>]*)>([\s\S]*?)<\/conditionalFormatting>/g
  )) {
    const cfAttrs = parseXmlAttrs(cfBlock[1]);
    const sqref = cfAttrs.sqref;
    if (!sqref) continue;
    const firstRangeToken = sqref.split(/\s+/)[0];
    const parsedRange = parseA1Range(firstRangeToken);
    if (!parsedRange) continue;

    for (const ruleMatch of cfBlock[2].matchAll(
      /<cfRule\b([^>]*?)(?:\/>|>([\s\S]*?)<\/cfRule>)/g
    )) {
      const rAttrs = parseXmlAttrs(ruleMatch[1]);
      const rInner = ruleMatch[2] || '';
      const dxf = rAttrs.dxfId !== undefined ? dxfs[Number(rAttrs.dxfId)] : undefined;
      const bg = dxf?.backgroundColor || '#E0F2FE';
      const fg = dxf?.textColor || '#0369A1';
      const bold = dxf?.bold;

      if (rAttrs.type === 'duplicateValues') {
        extras.conditionalRules.push({
          id: `cr-imp-${++cfCount}`,
          range: parsedRange,
          type: 'duplicate',
          backgroundColor: bg,
          textColor: fg,
          bold,
        });
      } else if (rAttrs.type === 'containsText') {
        extras.conditionalRules.push({
          id: `cr-imp-${++cfCount}`,
          range: parsedRange,
          type: 'contains',
          value: rAttrs.text || '',
          backgroundColor: bg,
          textColor: fg,
          bold,
        });
      } else if (rAttrs.type === 'cellIs') {
        const fVal = rInner.match(/<formula>([\s\S]*?)<\/formula>/)?.[1];
        const cleanVal = fVal ? xmlUnescape(fVal).replace(/^"|"$/g, '') : '';
        const op = rAttrs.operator;
        if (op === 'greaterThan' || op === 'lessThan' || op === 'equal') {
          extras.conditionalRules.push({
            id: `cr-imp-${++cfCount}`,
            range: parsedRange,
            type: op,
            value: cleanVal,
            backgroundColor: bg,
            textColor: fg,
            bold,
          });
        }
      }
    }
  }

  // Page setup
  const psMatch = sheetXml.match(/<pageSetup\b([^/>]*)\/>/);
  if (psMatch) {
    const psAttrs = parseXmlAttrs(psMatch[1]);
    extras.pageSetup = {
      orientation: psAttrs.orientation === 'portrait' ? 'portrait' : 'landscape',
      margins: 'normal',
    };
  }
  const pmMatch = sheetXml.match(/<pageMargins\b([^/>]*)\/>/);
  if (pmMatch) {
    const pmAttrs = parseXmlAttrs(pmMatch[1]);
    const left = Number(pmAttrs.left);
    if (!isNaN(left)) {
      const m: PageSetup['margins'] = left <= 0.35 ? 'narrow' : left >= 0.9 ? 'wide' : 'normal';
      extras.pageSetup = {
        orientation: extras.pageSetup?.orientation || 'landscape',
        margins: m,
      };
    }
  }

  return extras;
}

export function importBufferToWorkbook(
  data: ArrayBuffer | Uint8Array,
  filename: string,
  csvOptions: CsvImportOptions = {}
): Workbook {
  const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
  if (bytes.byteLength === 0) {
    throw new Error('O arquivo selecionado está vazio.');
  }
  if (bytes.byteLength > MAX_IMPORT_FILE_BYTES) {
    throw new Error('Arquivo excede o limite máximo permitido de 25 MB.');
  }

  const extMatch = filename.toLowerCase().match(/\.([a-z0-9]+)$/);
  const ext = extMatch ? extMatch[1] : '';
  if (ext && !ALLOWED_IMPORT_EXTENSIONS.has(ext)) {
    throw new Error(`Formato ".${ext}" não suportado. Use .xlsx, .xls ou .csv.`);
  }

  if (ext === 'csv' || ext === 'tsv' || ext === 'txt') {
    return importCsvBytesToWorkbook(bytes, filename, csvOptions);
  }

  if ((ext === 'xlsx' || ext === 'xlsm') && (bytes.byteLength < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b)) {
    throw new Error('Arquivo Excel inválido ou corrompido (assinatura XLSX/ZIP ausente).');
  }

  let wb: XLSX.WorkBook;
  try {
    wb = xlsxLib.read(bytes, {
      type: 'array',
      cellFormula: true,
      cellNF: true,
      cellStyles: true,
      cellDates: false,
      sheetRows: MAX_IMPORT_ROWS + 1,
    });
  } catch {
    throw new Error('Não foi possível ler a pasta de trabalho. O arquivo pode estar corrompido.');
  }

  if (!wb.SheetNames || wb.SheetNames.length === 0) {
    throw new Error('Nenhuma planilha encontrada no arquivo.');
  }

  // Inspect OOXML zip entries when available (.xlsx / .xlsm)
  let cfb: CfbContainer | null = null;
  let themeColors = [...DEFAULT_THEME_COLORS];
  let parsedStyles: ParsedStyles = { cellXfs: [], dxfs: [] };
  let sheetPathsByName: Record<string, string> = {};

  try {
    const candidate = xlsxLib.CFB.read(bytes, { type: 'array' });
    if (xlsxLib.CFB.find(candidate, '/xl/workbook.xml')) {
      cfb = candidate;
      const themeEntry = xlsxLib.CFB.find(cfb, '/xl/theme/theme1.xml');
      themeColors = parseThemeColors(themeEntry ? decodeTextBuffer(themeEntry.content) : null);
      const stylesEntry = xlsxLib.CFB.find(cfb, '/xl/styles.xml');
      parsedStyles = parseStylesXml(
        stylesEntry ? decodeTextBuffer(stylesEntry.content) : null,
        themeColors
      );
      sheetPathsByName = mapWorkbookSheetPaths(cfb);
    }
  } catch {
    // Non-OOXML container (e.g. legacy .xls BIFF8): proceed gracefully with SheetJS base data
  }

  let totalFilledCells = 0;
  const decodedSheetMeta = wb.SheetNames.map((name) => {
    const ws = wb.Sheets[name] || {};
    const ref = ws['!ref'] || 'A1';
    const range = xlsxLib.utils.decode_range(ref);
    const sheetRows = range.e.r - range.s.r + 1;
    const sheetCols = range.e.c - range.s.c + 1;
    if (
      range.e.r >= MAX_IMPORT_ROWS ||
      range.e.c >= MAX_IMPORT_COLS ||
      sheetRows > MAX_IMPORT_ROWS ||
      sheetCols > MAX_IMPORT_COLS
    ) {
      throw new Error(IMPORT_DIMENSION_LIMIT_ERROR);
    }

    let sheetCellCount = 0;
    for (const key of Object.keys(ws)) {
      if (!key.startsWith('!')) sheetCellCount++;
    }
    totalFilledCells += sheetCellCount;
    if (totalFilledCells > MAX_IMPORT_CELLS) {
      throw new Error(IMPORT_DIMENSION_LIMIT_ERROR);
    }

    return { name, ws, range };
  });

  let importedPageSetup: PageSetup = { orientation: 'landscape', margins: 'normal' };

  const sheets: Sheet[] = decodedSheetMeta.map(({ name, ws, range }, idx) => {
    let extras: ParsedSheetExtras = {
      showGridlines: true,
      freezePane: { rows: 0, cols: 0 },
      cellStyleIndices: {},
      validations: [],
      conditionalRules: [],
    };

    if (cfb) {
      const sheetPath = sheetPathsByName[name] || `/xl/worksheets/sheet${idx + 1}.xml`;
      const sheetEntry = xlsxLib.CFB.find(cfb, sheetPath);
      if (sheetEntry) {
        extras = parseWorksheetXmlExtras(
          decodeTextBuffer(sheetEntry.content),
          parsedStyles.dxfs,
          themeColors
        );
        if (idx === 0 && extras.pageSetup) {
          importedPageSetup = extras.pageSetup;
        }
      }
    }

    const cells: Record<string, CellData> = {};

    for (const addr of Object.keys(ws)) {
      if (addr.startsWith('!') || !/^[A-Z]+\d+$/.test(addr)) continue;
      const { r, c } = xlsxLib.utils.decode_cell(addr);
      if (r < range.s.r || r > range.e.r || c < range.s.c || c > range.e.c) continue;
      const cell = ws[addr] as XLSX.CellObject | undefined;
      if (!cell) continue;

      // Style from XML cellXfs, with SheetJS cell.s & cell.z fallback
      let style: CellStyle | undefined;
      const xfIdx = extras.cellStyleIndices[addr];
      if (xfIdx !== undefined && parsedStyles.cellXfs[xfIdx]) {
        style = structuredClone(parsedStyles.cellXfs[xfIdx]);
      } else if (cell.s || cell.z) {
        style = {};
        if (cell.s?.fgColor?.rgb && cell.s.fgColor.rgb !== '00000000') {
          const hex = cell.s.fgColor.rgb.length === 8 ? cell.s.fgColor.rgb.slice(2) : cell.s.fgColor.rgb;
          if (/^[0-9A-Fa-f]{6}$/.test(hex)) style.backgroundColor = `#${hex.toUpperCase()}`;
        }
        if (cell.z) {
          const nf = excelNumFmtToStyle(cell.z);
          if (nf.numberFormat) style.numberFormat = nf.numberFormat;
          if (nf.decimals !== undefined) style.decimals = nf.decimals;
        }
        if (Object.keys(style).length === 0) style = undefined;
      }

      // Number format fallback from cell.z if not set from xf
      if (cell.z && (!style || !style.numberFormat)) {
        const nf = excelNumFmtToStyle(cell.z);
        if (nf.numberFormat) {
          style = style || {};
          style.numberFormat = nf.numberFormat;
          if (nf.decimals !== undefined && style.decimals === undefined) {
            style.decimals = nf.decimals;
          }
        }
      }

      // Determine raw cell value / formula
      let raw = '';
      if (cell.f) {
        raw = excelEnFormulaToPtBr(cell.f);
      } else if (cell.t === 'e') {
        raw = excelErrorToPtBr(String(cell.w || cell.v || '#VALOR!'));
      } else if (cell.t === 'b') {
        raw = cell.v ? 'VERDADEIRO' : 'FALSO';
      } else if (
        style?.numberFormat === 'date' &&
        typeof cell.v === 'number' &&
        isFinite(cell.v)
      ) {
        raw = excelSerialToPtBrDate(cell.v);
      } else if (cell.v !== undefined && cell.v !== null) {
        raw = String(cell.v);
      }

      const hyperlink = sanitizeHyperlink(cell.l?.Target);
      const comment =
        cell.c && cell.c.length > 0
          ? cell.c
              .map((cm) => cm.t)
              .filter(Boolean)
              .join('\n')
          : undefined;

      if (raw !== '' || style || hyperlink || comment) {
        cells[cellKey(r, c)] = {
          raw,
          ...(style && Object.keys(style).length > 0 ? { style } : {}),
          ...(hyperlink ? { hyperlink } : {}),
          ...(comment ? { comment } : {}),
        };
      }
    }

    // Apply data validations parsed from XML
    for (const dv of extras.validations) {
      const tokens = dv.sqref.trim().split(/\s+/);
      for (const tok of tokens) {
        const rng = parseA1Range(tok);
        if (!rng) continue;
        for (let r = rng.startRow; r <= rng.endRow; r++) {
          for (let c = rng.startCol; c <= rng.endCol; c++) {
            const k = cellKey(r, c);
            cells[k] = {
              ...(cells[k] || { raw: '' }),
              validation: dv.validation,
            };
          }
        }
      }
    }

    // Column widths & hidden columns
    const colWidths: Record<number, number> = {};
    const hiddenCols: number[] = [];
    if (ws['!cols']) {
      ws['!cols'].forEach((colInfo, cIdx) => {
        if (!colInfo) return;
        if (colInfo.wpx && colInfo.wpx > 0) {
          colWidths[cIdx] = Math.round(colInfo.wpx);
        } else if (colInfo.wch && colInfo.wch > 0) {
          colWidths[cIdx] = Math.round(colInfo.wch * 7.5 + 12);
        } else if (colInfo.width && colInfo.width > 0) {
          colWidths[cIdx] = Math.round(colInfo.width * 7.5);
        }
        if (colInfo.hidden) hiddenCols.push(cIdx);
      });
    }

    // Row heights & hidden rows
    const rowHeights: Record<number, number> = {};
    const hiddenRows: number[] = [];
    if (ws['!rows']) {
      ws['!rows'].forEach((rowInfo, rIdx) => {
        if (!rowInfo) return;
        if (rowInfo.hpx && rowInfo.hpx > 0) {
          rowHeights[rIdx] = Math.round(rowInfo.hpx);
        } else if (rowInfo.hpt && rowInfo.hpt > 0) {
          rowHeights[rIdx] = Math.round(rowInfo.hpt);
        }
        if (rowInfo.hidden) hiddenRows.push(rIdx);
      });
    }

    // AutoFilter
    let autoFilter: AutoFilterConfig | undefined;
    if (ws['!autofilter']?.ref) {
      const afRange = parseA1Range(ws['!autofilter'].ref);
      if (afRange) {
        autoFilter = {
          enabled: true,
          headerRow: afRange.startRow,
          startCol: afRange.startCol,
          endCol: afRange.endCol,
          columnFilters: {},
        };
      }
    }

    // Merges
    const merges = (ws['!merges'] || []).map((m) => ({
      startRow: m.s.r,
      startCol: m.s.c,
      endRow: m.e.r,
      endCol: m.e.c,
    }));

    const rowCount = Math.max(80, range.e.r + 25);
    const colCount = Math.max(26, range.e.c + 5);

    return {
      id: `sheet-imp-${Date.now()}-${idx}`,
      name,
      ...(extras.tabColor ? { tabColor: extras.tabColor } : {}),
      rowCount,
      colCount,
      cells,
      colWidths,
      rowHeights,
      hiddenRows,
      hiddenCols,
      merges,
      conditionalRules: extras.conditionalRules,
      charts: [],
      ...(autoFilter ? { autoFilter } : {}),
      freezePane: extras.freezePane,
      showGridlines: extras.showGridlines,
      showHeaders: true,
      protected: false,
    };
  });

  return {
    id: `wb-imp-${Date.now()}`,
    title: filename,
    activeSheetId: sheets[0].id,
    sheets,
    themeAccent: 'sky',
    pageSetup: importedPageSetup,
  };
}

export async function importFileToWorkbook(
  file: File,
  csvOptions: CsvImportOptions = {}
): Promise<Workbook> {
  if (!file) {
    throw new Error('Nenhum arquivo selecionado.');
  }
  if (file.size > MAX_IMPORT_FILE_BYTES) {
    throw new Error('Arquivo excede o limite máximo permitido de 25 MB.');
  }
  const data = await file.arrayBuffer();
  return importBufferToWorkbook(data, file.name, csvOptions);
}

// Keep helper exported for external tooling/tests
export { letterToColIndex };
