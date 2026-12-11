import { CellPrimitive, EvaluatedCell, Sheet, Workbook } from '../types/spreadsheet';
import { cellKey, letterToColIndex } from '../utils/cellCoords';
import { formatCellValue, parseRawToPrimitive, toNumber } from '../utils/formatters';

export class FormulaError extends Error {
  code: string;
  constructor(code: string) {
    super(code);
    this.code = code;
  }
}

type EvalValue = CellPrimitive | EvalValue[][];

interface Token {
  type:
    | 'NUMBER'
    | 'STRING'
    | 'BOOL'
    | 'ERROR'
    | 'IDENT'
    | 'CELL'
    | 'SHEET_PREFIX'
    | 'OP'
    | 'LPAREN'
    | 'RPAREN'
    | 'COLON'
    | 'SEP'
    | 'PERCENT';
  value: string;
  pos: number;
}

const KNOWN_ERRORS = new Set([
  '#N/D',
  '#N/A',
  '#DIV/0!',
  '#VALOR!',
  '#VALUE!',
  '#REF!',
  '#NOME?',
  '#NAME?',
  '#NUM!',
  '#NULO!',
  '#NULL!',
  '#CIRC!',
]);

function normalizeErrorCode(code: string): string {
  const u = code.toUpperCase();
  if (u === '#N/A') return '#N/D';
  if (u === '#VALUE!') return '#VALOR!';
  if (u === '#NAME?') return '#NOME?';
  if (u === '#NULL!') return '#NULO!';
  return u;
}

function hasSemicolonOutsideQuotes(expr: string): boolean {
  let inStr = false;
  let inSheetQuote = false;
  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i];
    if (!inSheetQuote && ch === '"') {
      if (inStr && expr[i + 1] === '"') {
        i++;
        continue;
      }
      inStr = !inStr;
      continue;
    }
    if (!inStr && ch === "'") {
      if (inSheetQuote && expr[i + 1] === "'") {
        i++;
        continue;
      }
      inSheetQuote = !inSheetQuote;
      continue;
    }
    if (!inStr && !inSheetQuote && ch === ';') return true;
  }
  return false;
}

const SINGLE_ARG_FNS = new Set([
  'ABS',
  'RAIZ',
  'SQRT',
  'INT',
  'NAO',
  'NOT',
  'NUM.CARACT',
  'LEN',
  'ARRUMAR',
  'TRIM',
  'MAIUSCULA',
  'UPPER',
  'MINUSCULA',
  'LOWER',
  'PRI.MAIUSCULA',
  'PROPER',
  'VALOR',
  'VALUE',
  'ANO',
  'YEAR',
  'MES',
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

function tokenize(expr: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  const len = expr.length;
  const usePtBrDecimalComma = hasSemicolonOutsideQuotes(expr);
  // Track parentheses stack: function name if function call paren, or null if grouping paren
  const parenStack: Array<string | null> = [];

  while (i < len) {
    const ch = expr[i];

    if (/\s/.test(ch)) {
      i++;
      continue;
    }

    // String literal
    if (ch === '"') {
      let str = '';
      const start = i;
      i++;
      let closed = false;
      while (i < len) {
        if (expr[i] === '"' && expr[i + 1] === '"') {
          str += '"';
          i += 2;
        } else if (expr[i] === '"') {
          i++;
          closed = true;
          break;
        } else {
          str += expr[i++];
        }
      }
      if (!closed) throw new FormulaError('#VALOR!');
      tokens.push({ type: 'STRING', value: str, pos: start });
      continue;
    }

    // Quoted sheet prefix: 'Sheet Name'!
    if (ch === "'") {
      let sheetName = '';
      const start = i;
      i++;
      while (i < len) {
        if (expr[i] === "'" && expr[i + 1] === "'") {
          sheetName += "'";
          i += 2;
        } else if (expr[i] === "'") {
          i++;
          break;
        } else {
          sheetName += expr[i++];
        }
      }
      if (expr[i] === '!') {
        i++;
        tokens.push({ type: 'SHEET_PREFIX', value: sheetName, pos: start });
        continue;
      }
      throw new FormulaError('#NOME?');
    }

    // Error literal e.g. #N/D, #DIV/0!, #VALOR!
    if (ch === '#') {
      const start = i;
      const slice = expr.slice(i);
      const errMatch = slice.match(/^#(?:DIV\/0!|N\/D|N\/A|VALOR!|VALUE!|REF!|NOME\?|NAME\?|NUM!|NULO!|NULL!|CIRC!)/i);
      if (errMatch) {
        i += errMatch[0].length;
        tokens.push({ type: 'ERROR', value: normalizeErrorCode(errMatch[0]), pos: start });
        continue;
      }
      throw new FormulaError('#VALOR!');
    }

    // Operators (multi-char first)
    const two = expr.slice(i, i + 2);
    if (two === '<>' || two === '!=' || two === '<=' || two === '>=') {
      tokens.push({ type: 'OP', value: two, pos: i });
      i += 2;
      continue;
    }

    if ('+-*/^=&<>'.includes(ch)) {
      tokens.push({ type: 'OP', value: ch, pos: i });
      i++;
      continue;
    }

    if (ch === '%') {
      tokens.push({ type: 'PERCENT', value: '%', pos: i });
      i++;
      continue;
    }

    if (ch === '(') {
      const prev = tokens[tokens.length - 1];
      parenStack.push(prev?.type === 'IDENT' ? normalizeFnName(prev.value) : null);
      tokens.push({ type: 'LPAREN', value: '(', pos: i });
      i++;
      continue;
    }
    if (ch === ')') {
      parenStack.pop();
      tokens.push({ type: 'RPAREN', value: ')', pos: i });
      i++;
      continue;
    }
    if (ch === ':') {
      tokens.push({ type: 'COLON', value: ':', pos: i });
      i++;
      continue;
    }
    if (ch === ';' || ch === ',') {
      tokens.push({ type: 'SEP', value: ch, pos: i });
      i++;
      continue;
    }

    // Number literal (supports PT-BR comma decimal when semicolon is present, outside function call args, or inside single-arg functions)
    const activeFn = [...parenStack].reverse().find((fn) => fn !== null) || null;
    const allowDecimalComma =
      usePtBrDecimalComma || activeFn === null || SINGLE_ARG_FNS.has(activeFn);
    if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(expr[i + 1] || ''))) {
      const start = i;
      let rawNum = '';
      let hasDotOrComma = false;
      while (i < len) {
        const c = expr[i];
        if (/[0-9]/.test(c)) {
          rawNum += c;
          i++;
        } else if (c === '.' && !hasDotOrComma) {
          hasDotOrComma = true;
          rawNum += '.';
          i++;
        } else if (
          c === ',' &&
          allowDecimalComma &&
          !hasDotOrComma &&
          /[0-9]/.test(expr[i + 1] || '')
        ) {
          hasDotOrComma = true;
          rawNum += '.';
          i++;
        } else {
          break;
        }
      }
      if ((expr[i] === 'e' || expr[i] === 'E') && /[0-9+-]/.test(expr[i + 1] || '')) {
        rawNum += expr[i++];
        if (expr[i] === '+' || expr[i] === '-') rawNum += expr[i++];
        while (i < len && /[0-9]/.test(expr[i])) rawNum += expr[i++];
      }
      tokens.push({ type: 'NUMBER', value: rawNum, pos: start });
      continue;
    }

    // Identifier, Cell Reference, or Unquoted Sheet Prefix
    if (/[$A-Za-zÀ-ÿ_]/.test(ch)) {
      const start = i;
      while (i < len && /[$A-Za-zÀ-ÿ0-9_.]/.test(expr[i])) {
        i++;
      }
      const word = expr.slice(start, i);

      // Unquoted sheet prefix e.g. Movimentações!A1
      if (expr[i] === '!') {
        i++;
        tokens.push({ type: 'SHEET_PREFIX', value: word, pos: start });
        continue;
      }

      const upper = word.toUpperCase();
      if ((upper === 'TRUE' || upper === 'VERDADEIRO') && expr[i] !== '(') {
        tokens.push({ type: 'BOOL', value: 'TRUE', pos: start });
        continue;
      }
      if ((upper === 'FALSE' || upper === 'FALSO') && expr[i] !== '(') {
        tokens.push({ type: 'BOOL', value: 'FALSE', pos: start });
        continue;
      }

      // Check if it's a cell reference (not followed by '(')
      if (expr[i] !== '(' && /^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$/.test(word)) {
        tokens.push({ type: 'CELL', value: word, pos: start });
        continue;
      }

      tokens.push({ type: 'IDENT', value: word, pos: start });
      continue;
    }

    throw new FormulaError('#VALOR!');
  }

  return tokens;
}

function parseCellRef(tokenVal: string): { row: number; col: number } {
  const m = tokenVal.match(/^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$/);
  if (!m) throw new FormulaError('#REF!');
  const col = letterToColIndex(m[1]);
  const row = parseInt(m[2], 10) - 1;
  if (col < 0 || row < 0 || col > 16383 || row > 1048575) {
    throw new FormulaError('#REF!');
  }
  return { row, col };
}

function flattenArgs(args: EvalValue[]): CellPrimitive[] {
  const out: CellPrimitive[] = [];
  for (const a of args) {
    if (Array.isArray(a)) {
      for (const row of a) {
        if (Array.isArray(row)) {
          for (const cell of row) {
            out.push(cell as CellPrimitive);
          }
        } else {
          out.push(row as CellPrimitive);
        }
      }
    } else {
      out.push(a);
    }
  }
  return out;
}

/**
 * Extracts numeric values following Excel semantics:
 * - Inside a range/matrix: only numbers are counted (strings/booleans/nulls ignored).
 * - Direct scalar args: numbers, booleans (1/0), and numeric strings are coerced; non-numeric string throws #VALOR!.
 */
function collectNumericArgs(args: EvalValue[]): number[] {
  const nums: number[] = [];
  for (const a of args) {
    if (Array.isArray(a)) {
      for (const row of a) {
        for (const cell of row) {
          if (typeof cell === 'number') {
            nums.push(cell);
          }
        }
      }
    } else {
      if (a === null || a === '') continue;
      if (typeof a === 'number') {
        nums.push(a);
      } else if (typeof a === 'boolean') {
        nums.push(a ? 1 : 0);
      } else {
        const n = toNumber(a);
        if (n === null) throw new FormulaError('#VALOR!');
        nums.push(n);
      }
    }
  }
  return nums;
}

function asScalar(v: EvalValue): CellPrimitive {
  if (Array.isArray(v)) {
    return asScalar(v[0]?.[0] ?? null);
  }
  return v;
}

function asMatrix(v: EvalValue): CellPrimitive[][] {
  if (Array.isArray(v)) return v as CellPrimitive[][];
  return [[v]];
}

function asNumber(v: EvalValue): number {
  const s = asScalar(v);
  if (s === null || s === '') return 0;
  if (typeof s === 'number') return s;
  if (typeof s === 'boolean') return s ? 1 : 0;
  const n = toNumber(s);
  if (n === null) throw new FormulaError('#VALOR!');
  return n;
}

function asBoolean(v: EvalValue): boolean {
  const s = asScalar(v);
  if (typeof s === 'boolean') return s;
  if (typeof s === 'number') return s !== 0;
  if (typeof s === 'string') {
    const u = s.trim().toUpperCase();
    if (u === 'TRUE' || u === 'VERDADEIRO') return true;
    if (u === 'FALSE' || u === 'FALSO' || u === '') return false;
  }
  if (s === null) return false;
  throw new FormulaError('#VALOR!');
}

function asString(v: EvalValue): string {
  const s = asScalar(v);
  if (s === null || s === undefined) return '';
  if (typeof s === 'boolean') return s ? 'VERDADEIRO' : 'FALSO';
  return String(s);
}

function wildcardToRegex(pattern: string, flags = 'i'): RegExp {
  // Supports Excel ~* and ~? escapes as well as * and ?
  let out = '^';
  for (let i = 0; i < pattern.length; i++) {
    const c = pattern[i];
    if (c === '~' && i + 1 < pattern.length) {
      const next = pattern[++i];
      out += next.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    } else if (c === '*') {
      out += '.*';
    } else if (c === '?') {
      out += '.';
    } else {
      out += c.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
  }
  out += '$';
  return new RegExp(out, flags);
}

function matchCriteria(cellVal: CellPrimitive, criteria: CellPrimitive): boolean {
  if (criteria === null || criteria === '') {
    return cellVal === null || cellVal === '';
  }
  const critStr = String(criteria).trim();

  const opMatch = critStr.match(/^(<>|!=|<=|>=|<|>|=)(.*)$/);
  if (opMatch) {
    const op = opMatch[1];
    const rhsRaw = opMatch[2].trim();
    if (rhsRaw === '') {
      const isEmpty = cellVal === null || cellVal === '';
      if (op === '=') return isEmpty;
      if (op === '<>' || op === '!=') return !isEmpty;
    }

    const rhsNum = toNumber(rhsRaw);
    const lhsNum = typeof cellVal === 'number' ? cellVal : toNumber(cellVal);

    if (rhsNum !== null && lhsNum !== null && cellVal !== null && cellVal !== '') {
      switch (op) {
        case '>':
          return lhsNum > rhsNum;
        case '<':
          return lhsNum < rhsNum;
        case '>=':
          return lhsNum >= rhsNum;
        case '<=':
          return lhsNum <= rhsNum;
        case '=':
          return lhsNum === rhsNum;
        case '<>':
        case '!=':
          return lhsNum !== rhsNum;
      }
    }

    if (cellVal === null || cellVal === '') {
      // Empty cells do not satisfy numeric inequalities like ">0" or "<10" in COUNTIF/SUMIF
      if (rhsNum !== null) {
        return op === '<>' || op === '!=';
      }
    }

    const lStr = String(cellVal ?? '').toLowerCase();
    const rStr = rhsRaw.toLowerCase();
    switch (op) {
      case '=':
        return lStr === rStr;
      case '<>':
      case '!=':
        return lStr !== rStr;
      case '>':
        return lStr > rStr;
      case '<':
        return lStr < rStr;
      case '>=':
        return lStr >= rStr;
      case '<=':
        return lStr <= rStr;
    }
  }

  // Wildcards * and ?
  if (critStr.includes('*') || critStr.includes('?')) {
    if (cellVal === null) return false;
    return wildcardToRegex(critStr, 'i').test(String(cellVal));
  }

  if (typeof cellVal === 'number' && typeof criteria === 'number') {
    return cellVal === criteria;
  }
  const n1 = toNumber(cellVal);
  const n2 = toNumber(criteria);
  if (n1 !== null && n2 !== null && cellVal !== null && cellVal !== '') {
    return n1 === n2;
  }

  return String(cellVal ?? '').toLowerCase() === critStr.toLowerCase();
}

function compareValues(a: CellPrimitive, b: CellPrimitive): number {
  if (a === null && b === null) return 0;
  if (a === null) {
    if (typeof b === 'number') return 0 - b;
    if (typeof b === 'boolean') return (false ? 1 : 0) - (b ? 1 : 0);
    return ''.localeCompare(String(b).toLowerCase());
  }
  if (b === null) {
    if (typeof a === 'number') return a - 0;
    if (typeof a === 'boolean') return (a ? 1 : 0) - (false ? 1 : 0);
    return String(a).toLowerCase().localeCompare('');
  }

  if (typeof a === 'number' && typeof b === 'number') {
    return a - b;
  }
  if (typeof a === 'boolean' && typeof b === 'boolean') {
    return (a ? 1 : 0) - (b ? 1 : 0);
  }
  // Excel ordering across distinct types: number < string < boolean
  const rank = (v: CellPrimitive) =>
    typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2;
  const ra = rank(a);
  const rb = rank(b);
  if (ra !== rb) return ra - rb;

  const sa = String(a).toLowerCase();
  const sb = String(b).toLowerCase();
  if (sa < sb) return -1;
  if (sa > sb) return 1;
  return 0;
}

function toExcelDateSerial(d: Date, includeTime = false): number {
  const epoch = Date.UTC(1899, 11, 30);
  if (includeTime) {
    const localAsUtc = Date.UTC(
      d.getFullYear(),
      d.getMonth(),
      d.getDate(),
      d.getHours(),
      d.getMinutes(),
      d.getSeconds(),
      d.getMilliseconds()
    );
    return (localAsUtc - epoch) / 86400000;
  }
  const cur = Date.UTC(d.getFullYear(), d.getMonth(), d.getDate());
  return Math.round((cur - epoch) / 86400000);
}

function utcMsToExcelSerial(utcMs: number): number {
  const epoch = Date.UTC(1899, 11, 30);
  return (utcMs - epoch) / 86400000;
}

function fromExcelDateSerial(val: CellPrimitive): Date | null {
  if (typeof val === 'number') {
    if (!isFinite(val)) return null;
    const epochMs = Date.UTC(1899, 11, 30);
    return new Date(Math.round(epochMs + val * 86400000));
  }
  if (typeof val === 'string') {
    const trimmed = val.trim();
    // Support DD/MM/YYYY[ HH:MM[:SS]]
    const br = trimmed.match(
      /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/
    );
    if (br) {
      return new Date(
        Date.UTC(
          Number(br[3]),
          Number(br[2]) - 1,
          Number(br[1]),
          Number(br[4] || 0),
          Number(br[5] || 0),
          Number(br[6] || 0)
        )
      );
    }
    // Support YYYY-MM-DD[ HH:MM[:SS]]
    const iso = trimmed.match(
      /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/
    );
    if (iso) {
      return new Date(
        Date.UTC(
          Number(iso[1]),
          Number(iso[2]) - 1,
          Number(iso[3]),
          Number(iso[4] || 0),
          Number(iso[5] || 0),
          Number(iso[6] || 0)
        )
      );
    }
    // Support standalone time HH:MM[:SS]
    const timeOnly = trimmed.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
    if (timeOnly) {
      return new Date(
        Date.UTC(1899, 11, 30, Number(timeOnly[1]), Number(timeOnly[2]), Number(timeOnly[3] || 0))
      );
    }
  }
  return null;
}

function toDateSerialFromArg(v: EvalValue): number {
  const s = asScalar(v);
  if (typeof s === 'number') {
    if (!isFinite(s) || s < 0) throw new FormulaError('#NUM!');
    return s;
  }
  const d = fromExcelDateSerial(s);
  if (!d) throw new FormulaError('#VALOR!');
  return utcMsToExcelSerial(d.getTime());
}

function normalizeFnName(name: string): string {
  return name
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

function formatWithExcelPattern(val: CellPrimitive, fmt: string): string {
  if (typeof val !== 'number') return String(val ?? '');
  const lower = fmt.toLowerCase();

  // Date/time patterns
  if (/[dmhyas]/i.test(fmt) && !fmt.includes('#') && !fmt.includes('0')) {
    const d = fromExcelDateSerial(val);
    if (!d) throw new FormulaError('#VALOR!');
    const dd = String(d.getUTCDate()).padStart(2, '0');
    const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
    const yyyy = String(d.getUTCFullYear());
    const yy = yyyy.slice(-2);
    const hh = String(d.getUTCHours()).padStart(2, '0');
    const min = String(d.getUTCMinutes()).padStart(2, '0');
    const ss = String(d.getUTCSeconds()).padStart(2, '0');

    let out = fmt;
    out = out.replace(/dd/gi, dd);
    out = out.replace(/d/gi, String(d.getUTCDate()));
    out = out.replace(/yyyy|aaaa/gi, yyyy);
    out = out.replace(/yy|aa/gi, yy);
    // Replace MM/mm based on whether adjacent to hh/ss
    if (/hh/i.test(lower)) {
      out = out.replace(/hh/gi, hh);
      out = out.replace(/ss/gi, ss);
      out = out.replace(/(?<=:)mm|mm(?=:)/gi, min);
    }
    out = out.replace(/mm/gi, mm);
    out = out.replace(/m/gi, String(d.getUTCMonth() + 1));
    return out;
  }

  if (fmt.includes('%')) {
    const decMatch = fmt.match(/[.,](0+|#+)/);
    const dec = decMatch ? decMatch[1].length : 0;
    return `${(val * 100).toLocaleString('pt-BR', {
      minimumFractionDigits: dec,
      maximumFractionDigits: dec,
    })}%`;
  }

  if (fmt.includes('R$')) {
    const decMatch = fmt.match(/[.,](0+)/);
    const dec = decMatch ? decMatch[1].length : 2;
    return val.toLocaleString('pt-BR', {
      style: 'currency',
      currency: 'BRL',
      minimumFractionDigits: dec,
      maximumFractionDigits: dec,
    });
  }

  const decMatch = fmt.match(/\.([0#]+)$|,([0#]+)$/);
  if (decMatch) {
    const decStr = decMatch[1] || decMatch[2] || '';
    const minDec = (decStr.match(/0/g) || []).length;
    const maxDec = decStr.length;
    const useGrouping = fmt.includes('#,##') || fmt.includes('#.##');
    return val.toLocaleString('pt-BR', {
      useGrouping,
      minimumFractionDigits: minDec,
      maximumFractionDigits: maxDec,
    });
  }

  if (/^0+$/.test(fmt)) {
    const rounded = Math.round(val);
    const sign = rounded < 0 ? '-' : '';
    return sign + String(Math.abs(rounded)).padStart(fmt.length, '0');
  }

  return val.toLocaleString('pt-BR');
}

function roundToDigits(n: number, d: number, mode: 'nearest' | 'up' | 'down'): number {
  const digits = Math.trunc(d);
  const factor = Math.pow(10, digits);
  if (!isFinite(factor) || factor === 0) return n;
  const scaled = n * factor;
  // Mitigate binary floating point artifacts like 1.005 * 100 = 100.49999999999999
  const eps = 1e-11 * Math.max(1, Math.abs(scaled));
  let res: number;
  if (mode === 'nearest') {
    const sign = scaled < 0 ? -1 : 1;
    res = sign * Math.round(Math.abs(scaled) + eps);
  } else if (mode === 'up') {
    res = scaled >= 0 ? Math.ceil(scaled - eps) : Math.floor(scaled + eps);
  } else {
    res = scaled >= 0 ? Math.floor(scaled + eps) : Math.ceil(scaled - eps);
  }
  return res / factor;
}

function solveRate(
  nper: number,
  pmt: number,
  pv: number,
  fv: number,
  type: number,
  guess: number
): number {
  if (nper <= 0) throw new FormulaError('#NUM!');
  const evalF = (r: number) => {
    if (Math.abs(r) < 1e-10) {
      return pv + pmt * nper + fv;
    }
    const pow = Math.pow(1 + r, nper);
    return pv * pow + pmt * (1 + r * type) * ((pow - 1) / r) + fv;
  };

  let rate = guess;
  for (let iter = 0; iter < 120; iter++) {
    if (rate <= -1) rate = -0.99;
    const y = evalF(rate);
    if (Math.abs(y) < 1e-9) return rate;

    const delta = 1e-6;
    const dy = (evalF(rate + delta) - evalF(rate - delta)) / (2 * delta);
    if (!isFinite(dy) || Math.abs(dy) < 1e-14) break;
    const nextRate = rate - y / dy;
    if (!isFinite(nextRate)) break;
    if (Math.abs(nextRate - rate) < 1e-9) return nextRate;
    rate = nextRate;
  }
  throw new FormulaError('#NUM!');
}

function solveIrr(values: number[], guess: number): number {
  const hasPos = values.some((v) => v > 0);
  const hasNeg = values.some((v) => v < 0);
  if (!hasPos || !hasNeg) throw new FormulaError('#NUM!');

  const npvAt = (r: number) => {
    let sum = 0;
    for (let t = 0; t < values.length; t++) {
      sum += values[t] / Math.pow(1 + r, t);
    }
    return sum;
  };
  const dNpvAt = (r: number) => {
    let sum = 0;
    for (let t = 1; t < values.length; t++) {
      sum -= (t * values[t]) / Math.pow(1 + r, t + 1);
    }
    return sum;
  };

  let rate = guess;
  for (let iter = 0; iter < 120; iter++) {
    if (rate <= -0.999999) rate = -0.99;
    const y = npvAt(rate);
    if (Math.abs(y) < 1e-7) return rate;
    const dy = dNpvAt(rate);
    if (!isFinite(dy) || Math.abs(dy) < 1e-14) break;
    const nextRate = rate - y / dy;
    if (!isFinite(nextRate)) break;
    if (Math.abs(nextRate - rate) < 1e-9) return nextRate;
    rate = nextRate;
  }

  // Fallback bracketing + bisection on (-0.99, 10]
  const grid = [-0.95, -0.8, -0.5, -0.2, 0, 0.05, 0.1, 0.25, 0.5, 1, 2, 5, 10];
  for (let i = 0; i < grid.length - 1; i++) {
    let lo = grid[i];
    let hi = grid[i + 1];
    let yLo = npvAt(lo);
    let yHi = npvAt(hi);
    if (yLo * yHi <= 0) {
      for (let step = 0; step < 80; step++) {
        const mid = (lo + hi) / 2;
        const yMid = npvAt(mid);
        if (Math.abs(yMid) < 1e-7 || hi - lo < 1e-9) return mid;
        if (yLo * yMid <= 0) {
          hi = mid;
          yHi = yMid;
        } else {
          lo = mid;
          yLo = yMid;
        }
      }
      return (lo + hi) / 2;
    }
  }

  throw new FormulaError('#NUM!');
}

export function evaluateWorkbook(workbook: Workbook): Record<string, Record<string, EvaluatedCell>> {
  const result: Record<string, Record<string, EvaluatedCell>> = {};
  const cache = new Map<string, { value: CellPrimitive; error?: string }>();
  const visiting = new Set<string>();

  const sheetById = new Map<string, Sheet>();
  const sheetByName = new Map<string, Sheet>();
  for (const s of workbook.sheets) {
    sheetById.set(s.id, s);
    sheetByName.set(s.name.toLowerCase(), s);
    result[s.id] = {};
  }

  function evalCell(sheet: Sheet, row: number, col: number): { value: CellPrimitive; error?: string } {
    const k = cellKey(row, col);
    const cacheKey = `${sheet.id}:${k}`;

    if (cache.has(cacheKey)) return cache.get(cacheKey)!;
    if (visiting.has(cacheKey)) {
      return { value: '#CIRC!', error: '#CIRC!' };
    }

    const cell = sheet.cells[k];
    if (!cell || cell.raw === '') {
      const emptyRes = { value: null };
      cache.set(cacheKey, emptyRes);
      return emptyRes;
    }

    if (!cell.raw.startsWith('=')) {
      const upperRaw = cell.raw.trim().toUpperCase();
      if (KNOWN_ERRORS.has(upperRaw)) {
        const errCode = normalizeErrorCode(upperRaw);
        const errRes = { value: errCode, error: errCode };
        cache.set(cacheKey, errRes);
        return errRes;
      }
      const prim =
        cell.style?.numberFormat === 'text' ? cell.raw : parseRawToPrimitive(cell.raw);
      const res = { value: prim };
      cache.set(cacheKey, res);
      return res;
    }

    visiting.add(cacheKey);
    try {
      const formulaBody = cell.raw.slice(1).trim();
      if (!formulaBody) {
        const res = { value: '#VALOR!', error: '#VALOR!' };
        cache.set(cacheKey, res);
        return res;
      }
      const val = evaluateFormulaExpression(formulaBody, sheet);
      const scalar = asScalar(val);
      if (typeof scalar === 'string' && KNOWN_ERRORS.has(scalar.toUpperCase())) {
        const code = normalizeErrorCode(scalar);
        const errRes = { value: code, error: code };
        cache.set(cacheKey, errRes);
        return errRes;
      }
      const res = { value: scalar };
      cache.set(cacheKey, res);
      return res;
    } catch (err) {
      const code = err instanceof FormulaError ? err.code : '#VALOR!';
      const res = { value: code, error: code };
      cache.set(cacheKey, res);
      return res;
    } finally {
      visiting.delete(cacheKey);
    }
  }

  function evaluateFormulaExpression(expr: string, currentSheet: Sheet): EvalValue {
    const tokens = tokenize(expr);
    let idx = 0;

    const peek = () => tokens[idx];
    const consume = () => tokens[idx++];

    function parseComparison(): EvalValue {
      let left = parseConcat();
      while (peek()?.type === 'OP' && ['=', '<>', '!=', '<', '>', '<=', '>='].includes(peek().value)) {
        const op = consume().value;
        const right = parseConcat();
        const cmp = compareValues(asScalar(left), asScalar(right));
        switch (op) {
          case '=':
            left = cmp === 0;
            break;
          case '<>':
          case '!=':
            left = cmp !== 0;
            break;
          case '<':
            left = cmp < 0;
            break;
          case '>':
            left = cmp > 0;
            break;
          case '<=':
            left = cmp <= 0;
            break;
          case '>=':
            left = cmp >= 0;
            break;
        }
      }
      return left;
    }

    function parseConcat(): EvalValue {
      let left = parseAddSub();
      while (peek()?.type === 'OP' && peek().value === '&') {
        consume();
        const right = parseAddSub();
        left = asString(left) + asString(right);
      }
      return left;
    }

    function parseAddSub(): EvalValue {
      let left = parseMulDiv();
      while (peek()?.type === 'OP' && (peek().value === '+' || peek().value === '-')) {
        const op = consume().value;
        const right = parseMulDiv();
        const a = asNumber(left);
        const b = asNumber(right);
        left = op === '+' ? a + b : a - b;
      }
      return left;
    }

    function parseMulDiv(): EvalValue {
      let left = parsePower();
      while (peek()?.type === 'OP' && (peek().value === '*' || peek().value === '/')) {
        const op = consume().value;
        const right = parsePower();
        const a = asNumber(left);
        const b = asNumber(right);
        if (op === '/') {
          if (b === 0) throw new FormulaError('#DIV/0!');
          left = a / b;
        } else {
          left = a * b;
        }
      }
      return left;
    }

    function parsePower(): EvalValue {
      let left = parseUnary();
      while (peek()?.type === 'OP' && peek().value === '^') {
        consume();
        const right = parseUnary();
        const base = asNumber(left);
        const exp = asNumber(right);
        if (base === 0 && exp < 0) throw new FormulaError('#DIV/0!');
        const pw = Math.pow(base, exp);
        if (isNaN(pw) || !isFinite(pw)) throw new FormulaError('#NUM!');
        left = pw;
      }
      return left;
    }

    function parseUnary(): EvalValue {
      if (peek()?.type === 'OP' && (peek().value === '-' || peek().value === '+')) {
        const op = consume().value;
        const val = parseUnary();
        const num = asNumber(val);
        return op === '-' ? -num : num;
      }
      return parsePostfix();
    }

    function parsePostfix(): EvalValue {
      let val = parsePrimary();
      while (peek()?.type === 'PERCENT') {
        consume();
        val = asNumber(val) / 100;
      }
      return val;
    }

    function getRangeMatrix(
      targetSheet: Sheet,
      r1: number,
      c1: number,
      r2: number,
      c2: number
    ): CellPrimitive[][] {
      const minR = Math.min(r1, r2);
      const maxR = Math.max(r1, r2);
      const minC = Math.min(c1, c2);
      const maxC = Math.max(c1, c2);
      const matrix: CellPrimitive[][] = [];
      for (let r = minR; r <= maxR; r++) {
        const rowArr: CellPrimitive[] = [];
        for (let c = minC; c <= maxC; c++) {
          const ev = evalCell(targetSheet, r, c);
          if (ev.error) throw new FormulaError(ev.error);
          rowArr.push(ev.value);
        }
        matrix.push(rowArr);
      }
      return matrix;
    }

    function parsePrimary(): EvalValue {
      const tok = peek();
      if (!tok) throw new FormulaError('#VALOR!');

      if (tok.type === 'NUMBER') {
        consume();
        const n = Number(tok.value);
        if (isNaN(n)) throw new FormulaError('#NUM!');
        return n;
      }

      if (tok.type === 'STRING') {
        consume();
        return tok.value;
      }

      if (tok.type === 'BOOL') {
        consume();
        return tok.value === 'TRUE';
      }

      if (tok.type === 'ERROR') {
        consume();
        throw new FormulaError(tok.value);
      }

      if (tok.type === 'LPAREN') {
        consume();
        const val = parseComparison();
        if (peek()?.type !== 'RPAREN') throw new FormulaError('#VALOR!');
        consume();
        return val;
      }

      // Sheet-prefixed cell or range
      if (tok.type === 'SHEET_PREFIX') {
        consume();
        const targetSheet = sheetByName.get(tok.value.toLowerCase());
        if (!targetSheet) throw new FormulaError('#REF!');
        const cellTok = peek();
        if (cellTok?.type !== 'CELL') throw new FormulaError('#REF!');
        consume();
        const start = parseCellRef(cellTok.value);

        if (peek()?.type === 'COLON') {
          consume();
          const endTok = peek();
          if (endTok?.type !== 'CELL') throw new FormulaError('#REF!');
          consume();
          const end = parseCellRef(endTok.value);
          return getRangeMatrix(targetSheet, start.row, start.col, end.row, end.col);
        }
        const ev = evalCell(targetSheet, start.row, start.col);
        if (ev.error) throw new FormulaError(ev.error);
        return ev.value;
      }

      // Local cell or range
      if (tok.type === 'CELL') {
        consume();
        const start = parseCellRef(tok.value);
        if (peek()?.type === 'COLON') {
          consume();
          const endTok = peek();
          if (endTok?.type !== 'CELL') throw new FormulaError('#REF!');
          consume();
          const end = parseCellRef(endTok.value);
          return getRangeMatrix(currentSheet, start.row, start.col, end.row, end.col);
        }
        const ev = evalCell(currentSheet, start.row, start.col);
        if (ev.error) throw new FormulaError(ev.error);
        return ev.value;
      }

      // Function call
      if (tok.type === 'IDENT') {
        consume();
        if (peek()?.type !== 'LPAREN') {
          throw new FormulaError('#NOME?');
        }
        consume(); // '('

        const fnNorm = normalizeFnName(tok.value);

        // Lazy / short-circuiting & error-catching functions
        if (fnNorm === 'IFERROR' || fnNorm === 'SEERRO') {
          const rawArgs = collectRawArgTokens();
          if (rawArgs.length !== 2) throw new FormulaError('#VALOR!');
          try {
            return evalTokens(rawArgs[0]);
          } catch {
            return evalTokens(rawArgs[1]);
          }
        }

        if (fnNorm === 'IF' || fnNorm === 'SE') {
          const rawArgs = collectRawArgTokens();
          if (rawArgs.length < 2 || rawArgs.length > 3) throw new FormulaError('#VALOR!');
          const cond = asBoolean(evalTokens(rawArgs[0]));
          if (cond) {
            return evalTokens(rawArgs[1]);
          } else {
            return rawArgs[2] ? evalTokens(rawArgs[2]) : false;
          }
        }

        if (fnNorm === 'IFS' || fnNorm === 'SES') {
          const rawArgs = collectRawArgTokens();
          if (rawArgs.length < 2 || rawArgs.length % 2 !== 0) throw new FormulaError('#VALOR!');
          for (let i = 0; i < rawArgs.length; i += 2) {
            if (asBoolean(evalTokens(rawArgs[i]))) {
              return evalTokens(rawArgs[i + 1]);
            }
          }
          throw new FormulaError('#N/D');
        }

        if (fnNorm === 'CHOOSE' || fnNorm === 'ESCOLHER') {
          const rawArgs = collectRawArgTokens();
          if (rawArgs.length < 2) throw new FormulaError('#VALOR!');
          const choiceIdx = Math.trunc(asNumber(evalTokens(rawArgs[0])));
          if (choiceIdx < 1 || choiceIdx >= rawArgs.length) throw new FormulaError('#VALOR!');
          return evalTokens(rawArgs[choiceIdx]);
        }

        const args: EvalValue[] = [];
        if (peek()?.type !== 'RPAREN') {
          while (true) {
            if (peek()?.type === 'SEP' || peek()?.type === 'RPAREN') {
              // Omitted optional argument e.g. PROCX(A1;B1:B5;C1:C5;;2)
              args.push(null);
            } else {
              args.push(parseComparison());
            }
            if (peek()?.type === 'SEP') {
              consume();
            } else {
              break;
            }
          }
        }
        if (peek()?.type !== 'RPAREN') throw new FormulaError('#VALOR!');
        consume();

        return invokeFunction(fnNorm, args);
      }

      throw new FormulaError('#VALOR!');
    }

    function collectRawArgTokens(): Token[][] {
      const argTokenLists: Token[][] = [];
      let current: Token[] = [];
      let depth = 0;

      while (idx < tokens.length) {
        const t = peek();
        if (t.type === 'LPAREN') {
          depth++;
          current.push(consume());
        } else if (t.type === 'RPAREN') {
          if (depth === 0) {
            consume();
            if (current.length > 0 || argTokenLists.length > 0) {
              argTokenLists.push(current);
            }
            return argTokenLists;
          }
          depth--;
          current.push(consume());
        } else if (t.type === 'SEP' && depth === 0) {
          consume();
          argTokenLists.push(current);
          current = [];
        } else {
          current.push(consume());
        }
      }
      throw new FormulaError('#VALOR!');
    }

    function evalTokens(subTokens: Token[]): EvalValue {
      if (subTokens.length === 0) return null;
      const savedIdx = idx;
      const savedTokens = tokens.slice();
      tokens.length = 0;
      tokens.push(...subTokens);
      idx = 0;
      try {
        const v = parseComparison();
        if (idx < tokens.length) throw new FormulaError('#VALOR!');
        return v;
      } finally {
        tokens.length = 0;
        tokens.push(...savedTokens);
        idx = savedIdx;
      }
    }

    function invokeFunction(fn: string, args: EvalValue[]): EvalValue {
      switch (fn) {
        // --- MATH & TRIG ---
        case 'SOMA':
        case 'SUM': {
          const nums = collectNumericArgs(args);
          return nums.reduce((a, b) => a + b, 0);
        }
        case 'SOMAQUAD':
        case 'SUMSQ': {
          const nums = collectNumericArgs(args);
          return nums.reduce((a, b) => a + b * b, 0);
        }
        case 'SOMASE':
        case 'SUMIF': {
          if (args.length < 2 || args.length > 3) throw new FormulaError('#VALOR!');
          const critMat = asMatrix(args[0]);
          const criteria = asScalar(args[1]);
          const sumMat = args[2] !== undefined && args[2] !== null ? asMatrix(args[2]) : critMat;
          let sum = 0;
          for (let r = 0; r < critMat.length; r++) {
            for (let c = 0; c < critMat[r].length; c++) {
              if (matchCriteria(critMat[r][c], criteria)) {
                const val = sumMat[r]?.[c];
                if (typeof val === 'number') sum += val;
              }
            }
          }
          return sum;
        }
        case 'SOMASES':
        case 'SUMIFS': {
          if (args.length < 3 || args.length % 2 === 0) throw new FormulaError('#VALOR!');
          const sumRange = flattenArgs([args[0]]);
          const critPairs: { arr: CellPrimitive[]; crit: CellPrimitive }[] = [];
          for (let j = 1; j < args.length; j += 2) {
            const critArr = flattenArgs([args[j]]);
            if (critArr.length !== sumRange.length) throw new FormulaError('#VALOR!');
            critPairs.push({ arr: critArr, crit: asScalar(args[j + 1]) });
          }
          let total = 0;
          for (let i = 0; i < sumRange.length; i++) {
            let match = true;
            for (const pair of critPairs) {
              if (!matchCriteria(pair.arr[i] ?? null, pair.crit)) {
                match = false;
                break;
              }
            }
            if (match && typeof sumRange[i] === 'number') {
              total += sumRange[i] as number;
            }
          }
          return total;
        }
        case 'SOMARPRODUTO':
        case 'SUMPRODUCT': {
          if (args.length === 0) throw new FormulaError('#VALOR!');
          const arrays = args.map((a) => flattenArgs([a]));
          const len = arrays[0].length;
          if (arrays.some((a) => a.length !== len)) throw new FormulaError('#VALOR!');
          let total = 0;
          for (let i = 0; i < len; i++) {
            let prod = 1;
            for (const arr of arrays) {
              const val = arr[i];
              prod *= typeof val === 'number' ? val : 0;
            }
            total += prod;
          }
          return total;
        }
        case 'ARRED':
        case 'ROUND': {
          if (args.length < 1 || args.length > 2) throw new FormulaError('#VALOR!');
          const n = asNumber(args[0]);
          const d = args[1] !== undefined && args[1] !== null ? asNumber(args[1]) : 0;
          return roundToDigits(n, d, 'nearest');
        }
        case 'ARREDONDAR.PARA.CIMA':
        case 'ROUNDUP': {
          if (args.length < 1 || args.length > 2) throw new FormulaError('#VALOR!');
          const n = asNumber(args[0]);
          const d = args[1] !== undefined && args[1] !== null ? asNumber(args[1]) : 0;
          return roundToDigits(n, d, 'up');
        }
        case 'ARREDONDAR.PARA.BAIXO':
        case 'ROUNDDOWN': {
          if (args.length < 1 || args.length > 2) throw new FormulaError('#VALOR!');
          const n = asNumber(args[0]);
          const d = args[1] !== undefined && args[1] !== null ? asNumber(args[1]) : 0;
          return roundToDigits(n, d, 'down');
        }
        case 'TRUNCAR':
        case 'TRUNC': {
          if (args.length < 1 || args.length > 2) throw new FormulaError('#VALOR!');
          const n = asNumber(args[0]);
          const d = args[1] !== undefined && args[1] !== null ? asNumber(args[1]) : 0;
          return roundToDigits(n, d, 'down');
        }
        case 'ABS':
          if (args.length !== 1) throw new FormulaError('#VALOR!');
          return Math.abs(asNumber(args[0]));
        case 'RAIZ':
        case 'SQRT': {
          if (args.length !== 1) throw new FormulaError('#VALOR!');
          const n = asNumber(args[0]);
          if (n < 0) throw new FormulaError('#NUM!');
          return Math.sqrt(n);
        }
        case 'POTENCIA':
        case 'POWER': {
          if (args.length !== 2) throw new FormulaError('#VALOR!');
          const base = asNumber(args[0]);
          const exp = asNumber(args[1]);
          if (base === 0 && exp < 0) throw new FormulaError('#DIV/0!');
          const res = Math.pow(base, exp);
          if (isNaN(res) || !isFinite(res)) throw new FormulaError('#NUM!');
          return res;
        }
        case 'MOD': {
          if (args.length !== 2) throw new FormulaError('#VALOR!');
          const n = asNumber(args[0]);
          const d = asNumber(args[1]);
          if (d === 0) throw new FormulaError('#DIV/0!');
          // Excel MOD formula: n - d * INT(n / d)
          return n - d * Math.floor(n / d);
        }
        case 'INT':
          if (args.length !== 1) throw new FormulaError('#VALOR!');
          return Math.floor(asNumber(args[0]));
        case 'PI':
          return Math.PI;
        case 'ALEATORIO':
        case 'RAND':
          return Math.random();
        case 'ALEATORIOENTRE':
        case 'RANDBETWEEN': {
          const min = Math.ceil(asNumber(args[0]));
          const max = Math.floor(asNumber(args[1]));
          if (min > max) throw new FormulaError('#NUM!');
          return Math.floor(Math.random() * (max - min + 1)) + min;
        }

        // --- STATISTICAL ---
        case 'MEDIA':
        case 'AVERAGE': {
          const nums = collectNumericArgs(args);
          if (nums.length === 0) throw new FormulaError('#DIV/0!');
          return nums.reduce((a, b) => a + b, 0) / nums.length;
        }
        case 'MEDIASE':
        case 'AVERAGEIF': {
          if (args.length < 2 || args.length > 3) throw new FormulaError('#VALOR!');
          const critMat = asMatrix(args[0]);
          const criteria = asScalar(args[1]);
          const avgMat = args[2] !== undefined && args[2] !== null ? asMatrix(args[2]) : critMat;
          let sum = 0;
          let count = 0;
          for (let r = 0; r < critMat.length; r++) {
            for (let c = 0; c < critMat[r].length; c++) {
              const val = avgMat[r]?.[c];
              if (matchCriteria(critMat[r][c], criteria) && typeof val === 'number') {
                sum += val;
                count++;
              }
            }
          }
          if (count === 0) throw new FormulaError('#DIV/0!');
          return sum / count;
        }
        case 'MEDIASES':
        case 'AVERAGEIFS': {
          if (args.length < 3 || args.length % 2 === 0) throw new FormulaError('#VALOR!');
          const avgRange = flattenArgs([args[0]]);
          const critPairs: { arr: CellPrimitive[]; crit: CellPrimitive }[] = [];
          for (let j = 1; j < args.length; j += 2) {
            const critArr = flattenArgs([args[j]]);
            if (critArr.length !== avgRange.length) throw new FormulaError('#VALOR!');
            critPairs.push({ arr: critArr, crit: asScalar(args[j + 1]) });
          }
          let sum = 0;
          let count = 0;
          for (let i = 0; i < avgRange.length; i++) {
            let match = true;
            for (const pair of critPairs) {
              if (!matchCriteria(pair.arr[i] ?? null, pair.crit)) {
                match = false;
                break;
              }
            }
            if (match && typeof avgRange[i] === 'number') {
              sum += avgRange[i] as number;
              count++;
            }
          }
          if (count === 0) throw new FormulaError('#DIV/0!');
          return sum / count;
        }
        case 'MINIMO':
        case 'MIN': {
          const nums = collectNumericArgs(args);
          return nums.length === 0 ? 0 : Math.min(...nums);
        }
        case 'MAXIMO':
        case 'MAX': {
          const nums = collectNumericArgs(args);
          return nums.length === 0 ? 0 : Math.max(...nums);
        }
        case 'MINIMOSES':
        case 'MINIMO.SE':
        case 'MINIFS': {
          if (args.length < 3 || args.length % 2 === 0) throw new FormulaError('#VALOR!');
          const minRange = flattenArgs([args[0]]);
          const critPairs: { arr: CellPrimitive[]; crit: CellPrimitive }[] = [];
          for (let j = 1; j < args.length; j += 2) {
            const critArr = flattenArgs([args[j]]);
            if (critArr.length !== minRange.length) throw new FormulaError('#VALOR!');
            critPairs.push({ arr: critArr, crit: asScalar(args[j + 1]) });
          }
          let found = false;
          let best = Infinity;
          for (let i = 0; i < minRange.length; i++) {
            let match = true;
            for (const pair of critPairs) {
              if (!matchCriteria(pair.arr[i] ?? null, pair.crit)) {
                match = false;
                break;
              }
            }
            if (match && typeof minRange[i] === 'number') {
              const val = minRange[i] as number;
              if (!found || val < best) {
                best = val;
                found = true;
              }
            }
          }
          return found ? best : 0;
        }
        case 'MAXIMOSES':
        case 'MAXIMO.SE':
        case 'MAXIFS': {
          if (args.length < 3 || args.length % 2 === 0) throw new FormulaError('#VALOR!');
          const maxRange = flattenArgs([args[0]]);
          const critPairs: { arr: CellPrimitive[]; crit: CellPrimitive }[] = [];
          for (let j = 1; j < args.length; j += 2) {
            const critArr = flattenArgs([args[j]]);
            if (critArr.length !== maxRange.length) throw new FormulaError('#VALOR!');
            critPairs.push({ arr: critArr, crit: asScalar(args[j + 1]) });
          }
          let found = false;
          let best = -Infinity;
          for (let i = 0; i < maxRange.length; i++) {
            let match = true;
            for (const pair of critPairs) {
              if (!matchCriteria(pair.arr[i] ?? null, pair.crit)) {
                match = false;
                break;
              }
            }
            if (match && typeof maxRange[i] === 'number') {
              const val = maxRange[i] as number;
              if (!found || val > best) {
                best = val;
                found = true;
              }
            }
          }
          return found ? best : 0;
        }
        case 'CONT.NUM':
        case 'CONTAR':
        case 'COUNT': {
          let cnt = 0;
          for (const a of args) {
            if (Array.isArray(a)) {
              for (const row of a) {
                for (const cell of row) {
                  if (typeof cell === 'number') cnt++;
                }
              }
            } else if (typeof a === 'number' || typeof a === 'boolean') {
              cnt++;
            } else if (typeof a === 'string' && toNumber(a) !== null) {
              cnt++;
            }
          }
          return cnt;
        }
        case 'CONT.VALORES':
        case 'COUNTA':
          return flattenArgs(args).filter((v) => v !== null && v !== '').length;
        case 'CONTAR.VAZIO':
        case 'COUNTBLANK':
          return flattenArgs(args).filter((v) => v === null || v === '').length;
        case 'CONT.SE':
        case 'COUNTIF': {
          if (args.length !== 2) throw new FormulaError('#VALOR!');
          const range = flattenArgs([args[0]]);
          const criteria = asScalar(args[1]);
          return range.filter((v) => matchCriteria(v, criteria)).length;
        }
        case 'CONT.SES':
        case 'COUNTIFS': {
          if (args.length < 2 || args.length % 2 !== 0) throw new FormulaError('#VALOR!');
          const firstArr = flattenArgs([args[0]]);
          const len = firstArr.length;
          const critPairs: { arr: CellPrimitive[]; crit: CellPrimitive }[] = [
            { arr: firstArr, crit: asScalar(args[1]) },
          ];
          for (let j = 2; j < args.length; j += 2) {
            const arr = flattenArgs([args[j]]);
            if (arr.length !== len) throw new FormulaError('#VALOR!');
            critPairs.push({ arr, crit: asScalar(args[j + 1]) });
          }
          let count = 0;
          for (let i = 0; i < len; i++) {
            let ok = true;
            for (const pair of critPairs) {
              if (!matchCriteria(pair.arr[i] ?? null, pair.crit)) {
                ok = false;
                break;
              }
            }
            if (ok) count++;
          }
          return count;
        }
        case 'MED':
        case 'MEDIAN': {
          const nums = collectNumericArgs(args).sort((a, b) => a - b);
          if (nums.length === 0) throw new FormulaError('#NUM!');
          const mid = Math.floor(nums.length / 2);
          return nums.length % 2 !== 0 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2;
        }
        case 'MAIOR':
        case 'LARGE': {
          if (args.length !== 2) throw new FormulaError('#VALOR!');
          const nums = collectNumericArgs([args[0]]).sort((a, b) => b - a);
          const k = Math.trunc(asNumber(args[1]));
          if (k < 1 || k > nums.length) throw new FormulaError('#NUM!');
          return nums[k - 1];
        }
        case 'MENOR':
        case 'SMALL': {
          if (args.length !== 2) throw new FormulaError('#VALOR!');
          const nums = collectNumericArgs([args[0]]).sort((a, b) => a - b);
          const k = Math.trunc(asNumber(args[1]));
          if (k < 1 || k > nums.length) throw new FormulaError('#NUM!');
          return nums[k - 1];
        }

        // --- LOGIC ---
        case 'E':
        case 'AND': {
          const vals = flattenArgs(args).filter((v) => v !== null);
          if (vals.length === 0) throw new FormulaError('#VALOR!');
          return vals.every((v) => asBoolean(v));
        }
        case 'OU':
        case 'OR': {
          const vals = flattenArgs(args).filter((v) => v !== null);
          if (vals.length === 0) throw new FormulaError('#VALOR!');
          return vals.some((v) => asBoolean(v));
        }
        case 'XOR': {
          const vals = flattenArgs(args).filter((v) => v !== null);
          if (vals.length === 0) throw new FormulaError('#VALOR!');
          let trueCount = 0;
          for (const v of vals) {
            if (asBoolean(v)) trueCount++;
          }
          return trueCount % 2 === 1;
        }
        case 'NAO':
        case 'NOT':
          if (args.length !== 1) throw new FormulaError('#VALOR!');
          return !asBoolean(args[0]);
        case 'VERDADEIRO':
        case 'TRUE':
          return true;
        case 'FALSO':
        case 'FALSE':
          return false;

        // --- LOOKUP & REFERENCE ---
        case 'PROCV':
        case 'VLOOKUP': {
          if (args.length < 3 || args.length > 4) throw new FormulaError('#VALOR!');
          const lookup = asScalar(args[0]);
          const table = asMatrix(args[1]);
          const colIdx = Math.floor(asNumber(args[2]));
          const approx =
            args[3] !== undefined && args[3] !== null ? asBoolean(args[3]) : true;
          if (colIdx < 1) throw new FormulaError('#VALOR!');
          if (colIdx > (table[0]?.length || 0)) throw new FormulaError('#REF!');

          if (!approx) {
            const isWild =
              typeof lookup === 'string' && (lookup.includes('*') || lookup.includes('?'));
            const rx = isWild ? wildcardToRegex(lookup as string, 'i') : null;
            for (const row of table) {
              const key = row[0];
              if (key === null && lookup !== null) continue;
              if (rx ? rx.test(String(key ?? '')) : compareValues(key, lookup) === 0) {
                return row[colIdx - 1] ?? null;
              }
            }
            throw new FormulaError('#N/D');
          } else {
            let bestRow: CellPrimitive[] | null = null;
            for (const row of table) {
              if (row[0] === null || row[0] === '') continue;
              const cmp = compareValues(row[0], lookup);
              if (cmp <= 0) {
                bestRow = row;
              } else {
                break;
              }
            }
            if (!bestRow) throw new FormulaError('#N/D');
            return bestRow[colIdx - 1] ?? null;
          }
        }
        case 'PROCH':
        case 'HLOOKUP': {
          if (args.length < 3 || args.length > 4) throw new FormulaError('#VALOR!');
          const lookup = asScalar(args[0]);
          const table = asMatrix(args[1]);
          const rowIdx = Math.floor(asNumber(args[2]));
          const approx =
            args[3] !== undefined && args[3] !== null ? asBoolean(args[3]) : true;
          if (rowIdx < 1) throw new FormulaError('#VALOR!');
          if (rowIdx > table.length) throw new FormulaError('#REF!');

          const headerRow = table[0] || [];
          if (!approx) {
            const isWild =
              typeof lookup === 'string' && (lookup.includes('*') || lookup.includes('?'));
            const rx = isWild ? wildcardToRegex(lookup as string, 'i') : null;
            for (let c = 0; c < headerRow.length; c++) {
              const key = headerRow[c];
              if (key === null && lookup !== null) continue;
              if (rx ? rx.test(String(key ?? '')) : compareValues(key, lookup) === 0) {
                return table[rowIdx - 1][c] ?? null;
              }
            }
            throw new FormulaError('#N/D');
          } else {
            let bestCol = -1;
            for (let c = 0; c < headerRow.length; c++) {
              if (headerRow[c] === null || headerRow[c] === '') continue;
              if (compareValues(headerRow[c], lookup) <= 0) {
                bestCol = c;
              } else {
                break;
              }
            }
            if (bestCol === -1) throw new FormulaError('#N/D');
            return table[rowIdx - 1][bestCol] ?? null;
          }
        }
        case 'PROCX':
        case 'XLOOKUP': {
          if (args.length < 3) throw new FormulaError('#VALOR!');
          const lookup = asScalar(args[0]);
          const lookupArr = flattenArgs([args[1]]);
          const returnMat = asMatrix(args[2]);
          const isRowVectorReturn = returnMat.length === 1 && lookupArr.length > 1;
          const returnFlat = isRowVectorReturn
            ? returnMat[0]
            : returnMat.length === lookupArr.length
            ? null
            : flattenArgs([args[2]]);

          const hasNotFound = args[3] !== undefined && args[3] !== null;
          const notFound = hasNotFound ? asScalar(args[3]) : undefined;
          const matchMode =
            args[4] !== undefined && args[4] !== null ? Math.trunc(asNumber(args[4])) : 0;
          const searchMode =
            args[5] !== undefined && args[5] !== null ? Math.trunc(asNumber(args[5])) : 1;

          const indices: number[] = [];
          if (searchMode === -1) {
            for (let i = lookupArr.length - 1; i >= 0; i--) indices.push(i);
          } else {
            for (let i = 0; i < lookupArr.length; i++) indices.push(i);
          }

          let foundIdx = -1;
          if (matchMode === 2) {
            const rx = wildcardToRegex(String(lookup ?? ''), 'i');
            for (const i of indices) {
              if (lookupArr[i] !== null && rx.test(String(lookupArr[i]))) {
                foundIdx = i;
                break;
              }
            }
          } else if (matchMode === 0) {
            for (const i of indices) {
              if (lookupArr[i] === null && lookup !== null) continue;
              if (compareValues(lookupArr[i], lookup) === 0) {
                foundIdx = i;
                break;
              }
            }
          } else if (matchMode === -1) {
            // Exact or next smaller
            let bestVal: CellPrimitive = null;
            for (const i of indices) {
              const v = lookupArr[i];
              if (v === null || v === '') continue;
              const cmp = compareValues(v, lookup);
              if (cmp === 0) {
                foundIdx = i;
                break;
              }
              if (cmp < 0 && (foundIdx === -1 || compareValues(v, bestVal) > 0)) {
                foundIdx = i;
                bestVal = v;
              }
            }
          } else if (matchMode === 1) {
            // Exact or next larger
            let bestVal: CellPrimitive = null;
            for (const i of indices) {
              const v = lookupArr[i];
              if (v === null || v === '') continue;
              const cmp = compareValues(v, lookup);
              if (cmp === 0) {
                foundIdx = i;
                break;
              }
              if (cmp > 0 && (foundIdx === -1 || compareValues(v, bestVal) < 0)) {
                foundIdx = i;
                bestVal = v;
              }
            }
          }

          if (foundIdx !== -1) {
            if (returnFlat) return returnFlat[foundIdx] ?? null;
            const row = returnMat[foundIdx];
            if (!row) return null;
            return row.length === 1 ? row[0] : [row];
          }
          if (hasNotFound) return notFound ?? null;
          throw new FormulaError('#N/D');
        }
        case 'INDICE':
        case 'INDEX': {
          if (args.length < 2 || args.length > 3) throw new FormulaError('#VALOR!');
          const table = asMatrix(args[0]);
          const r = Math.floor(asNumber(args[1]));
          if (args[2] === undefined || args[2] === null) {
            // 1D row or column array support
            if (table.length === 1 && table[0].length >= 1) {
              if (r < 1 || r > table[0].length) throw new FormulaError('#REF!');
              return table[0][r - 1] ?? null;
            }
            if (r < 1 || r > table.length) throw new FormulaError('#REF!');
            return table[r - 1][0] ?? null;
          }
          const c = Math.floor(asNumber(args[2]));
          if (r < 1 || r > table.length || c < 1 || c > (table[0]?.length || 0)) {
            throw new FormulaError('#REF!');
          }
          return table[r - 1][c - 1] ?? null;
        }
        case 'CORRESP':
        case 'MATCH': {
          if (args.length < 2 || args.length > 3) throw new FormulaError('#VALOR!');
          const lookup = asScalar(args[0]);
          const arr = flattenArgs([args[1]]);
          const matchType =
            args[2] !== undefined && args[2] !== null ? Math.trunc(asNumber(args[2])) : 1;

          if (matchType === 0) {
            const isWild =
              typeof lookup === 'string' && (lookup.includes('*') || lookup.includes('?'));
            const rx = isWild ? wildcardToRegex(lookup as string, 'i') : null;
            for (let i = 0; i < arr.length; i++) {
              if (arr[i] === null && lookup !== null) continue;
              if (rx ? rx.test(String(arr[i] ?? '')) : compareValues(arr[i], lookup) === 0) {
                return i + 1;
              }
            }
            throw new FormulaError('#N/D');
          } else if (matchType > 0) {
            // Largest value <= lookup (assumes ascending)
            let bestPos = -1;
            for (let i = 0; i < arr.length; i++) {
              if (arr[i] === null || arr[i] === '') continue;
              const cmp = compareValues(arr[i], lookup);
              if (cmp <= 0) bestPos = i + 1;
              else break;
            }
            if (bestPos === -1) throw new FormulaError('#N/D');
            return bestPos;
          } else {
            // matchType < 0: smallest value >= lookup (assumes descending)
            let bestPos = -1;
            for (let i = 0; i < arr.length; i++) {
              if (arr[i] === null || arr[i] === '') continue;
              const cmp = compareValues(arr[i], lookup);
              if (cmp >= 0) bestPos = i + 1;
              else break;
            }
            if (bestPos === -1) throw new FormulaError('#N/D');
            return bestPos;
          }
        }
        case 'CORRESPX':
        case 'XMATCH': {
          if (args.length < 2 || args.length > 4) throw new FormulaError('#VALOR!');
          const lookup = asScalar(args[0]);
          const arr = flattenArgs([args[1]]);
          const matchMode =
            args[2] !== undefined && args[2] !== null ? Math.trunc(asNumber(args[2])) : 0;
          const searchMode =
            args[3] !== undefined && args[3] !== null ? Math.trunc(asNumber(args[3])) : 1;

          const indices: number[] = [];
          if (searchMode === -1) {
            for (let i = arr.length - 1; i >= 0; i--) indices.push(i);
          } else {
            for (let i = 0; i < arr.length; i++) indices.push(i);
          }

          if (matchMode === 2) {
            const rx = wildcardToRegex(String(lookup ?? ''), 'i');
            for (const i of indices) {
              if (arr[i] !== null && rx.test(String(arr[i]))) return i + 1;
            }
            throw new FormulaError('#N/D');
          }
          if (matchMode === 0) {
            for (const i of indices) {
              if (arr[i] === null && lookup !== null) continue;
              if (compareValues(arr[i], lookup) === 0) return i + 1;
            }
            throw new FormulaError('#N/D');
          }
          let bestIdx = -1;
          let bestVal: CellPrimitive = null;
          for (const i of indices) {
            const v = arr[i];
            if (v === null || v === '') continue;
            const cmp = compareValues(v, lookup);
            if (cmp === 0) return i + 1;
            if (matchMode < 0 && cmp < 0 && (bestIdx === -1 || compareValues(v, bestVal) > 0)) {
              bestIdx = i;
              bestVal = v;
            }
            if (matchMode > 0 && cmp > 0 && (bestIdx === -1 || compareValues(v, bestVal) < 0)) {
              bestIdx = i;
              bestVal = v;
            }
          }
          if (bestIdx === -1) throw new FormulaError('#N/D');
          return bestIdx + 1;
        }
        case 'LINS':
        case 'ROWS':
          return asMatrix(args[0]).length;
        case 'COLS':
        case 'COLUMNS':
          return asMatrix(args[0])[0]?.length || 0;

        // --- TEXT ---
        case 'CONCAT':
        case 'CONCATENAR':
        case 'CONCATENATE':
          return flattenArgs(args)
            .map((v) => (v === null ? '' : typeof v === 'boolean' ? (v ? 'VERDADEIRO' : 'FALSO') : String(v)))
            .join('');
        case 'MAIUSCULA':
        case 'UPPER':
          return asString(args[0]).toUpperCase();
        case 'MINUSCULA':
        case 'LOWER':
          return asString(args[0]).toLowerCase();
        case 'PRI.MAIUSCULA':
        case 'PROPER':
          return asString(args[0])
            .toLowerCase()
            .replace(/(^|[^a-zA-ZÀ-ÿ0-9])([a-zA-ZÀ-ÿ])/g, (_, sep, ch) => sep + ch.toUpperCase());
        case 'NUM.CARACT':
        case 'LEN':
          return asString(args[0]).length;
        case 'ESQUERDA':
        case 'LEFT': {
          const s = asString(args[0]);
          const n = args[1] !== undefined && args[1] !== null ? Math.trunc(asNumber(args[1])) : 1;
          if (n < 0) throw new FormulaError('#VALOR!');
          return s.slice(0, n);
        }
        case 'DIREITA':
        case 'RIGHT': {
          const s = asString(args[0]);
          const n = args[1] !== undefined && args[1] !== null ? Math.trunc(asNumber(args[1])) : 1;
          if (n < 0) throw new FormulaError('#VALOR!');
          return n === 0 ? '' : s.slice(-n);
        }
        case 'EXT.TEXTO':
        case 'MID': {
          const s = asString(args[0]);
          const start = Math.trunc(asNumber(args[1]));
          const count = Math.trunc(asNumber(args[2]));
          if (start < 1 || count < 0) throw new FormulaError('#VALOR!');
          return s.slice(start - 1, start - 1 + count);
        }
        case 'ARRUMAR':
        case 'TRIM':
          return asString(args[0]).trim().replace(/\s+/g, ' ');
        case 'SUBSTITUIR':
        case 'SUBSTITUTE': {
          if (args.length < 3 || args.length > 4) throw new FormulaError('#VALOR!');
          const text = asString(args[0]);
          const oldText = asString(args[1]);
          const newText = asString(args[2]);
          if (oldText === '') return text;
          if (args[3] !== undefined && args[3] !== null) {
            const inst = Math.trunc(asNumber(args[3]));
            if (inst < 1) throw new FormulaError('#VALOR!');
            let occurrence = 0;
            let searchFrom = 0;
            while (true) {
              const foundAt = text.indexOf(oldText, searchFrom);
              if (foundAt === -1) return text;
              occurrence++;
              if (occurrence === inst) {
                return text.slice(0, foundAt) + newText + text.slice(foundAt + oldText.length);
              }
              searchFrom = foundAt + oldText.length;
            }
          }
          return text.split(oldText).join(newText);
        }
        case 'LOCALIZAR':
        case 'FIND': {
          if (args.length < 2 || args.length > 3) throw new FormulaError('#VALOR!');
          const findText = asString(args[0]);
          const withinText = asString(args[1]);
          const startNum =
            args[2] !== undefined && args[2] !== null ? Math.trunc(asNumber(args[2])) : 1;
          if (startNum < 1 || startNum > withinText.length + 1) throw new FormulaError('#VALOR!');
          const idxFound = withinText.indexOf(findText, startNum - 1);
          if (idxFound === -1) throw new FormulaError('#VALOR!');
          return idxFound + 1;
        }
        case 'PROCURAR':
        case 'SEARCH': {
          if (args.length < 2 || args.length > 3) throw new FormulaError('#VALOR!');
          const findText = asString(args[0]).toLowerCase();
          const withinText = asString(args[1]).toLowerCase();
          const startNum =
            args[2] !== undefined && args[2] !== null ? Math.trunc(asNumber(args[2])) : 1;
          if (startNum < 1 || startNum > withinText.length + 1) throw new FormulaError('#VALOR!');
          const idxFound = withinText.indexOf(findText, startNum - 1);
          if (idxFound === -1) throw new FormulaError('#VALOR!');
          return idxFound + 1;
        }
        case 'VALOR':
        case 'VALUE': {
          const n = toNumber(asScalar(args[0]));
          if (n === null) throw new FormulaError('#VALOR!');
          return n;
        }
        case 'TEXTO':
        case 'TEXT': {
          if (args.length !== 2) throw new FormulaError('#VALOR!');
          const val = asScalar(args[0]);
          const fmt = asString(args[1]);
          return formatWithExcelPattern(val, fmt);
        }

        // --- DATE & TIME ---
        case 'HOJE':
        case 'TODAY':
          return toExcelDateSerial(new Date(), false);
        case 'AGORA':
        case 'NOW':
          return toExcelDateSerial(new Date(), true);
        case 'ANO':
        case 'YEAR': {
          const d = fromExcelDateSerial(asScalar(args[0]));
          if (!d) throw new FormulaError('#VALOR!');
          return d.getUTCFullYear();
        }
        case 'MES':
        case 'MONTH': {
          const d = fromExcelDateSerial(asScalar(args[0]));
          if (!d) throw new FormulaError('#VALOR!');
          return d.getUTCMonth() + 1;
        }
        case 'DIA':
        case 'DAY': {
          const d = fromExcelDateSerial(asScalar(args[0]));
          if (!d) throw new FormulaError('#VALOR!');
          return d.getUTCDate();
        }
        case 'HORA':
        case 'HOUR': {
          const d = fromExcelDateSerial(asScalar(args[0]));
          if (!d) throw new FormulaError('#VALOR!');
          return d.getUTCHours();
        }
        case 'MINUTO':
        case 'MINUTE': {
          const d = fromExcelDateSerial(asScalar(args[0]));
          if (!d) throw new FormulaError('#VALOR!');
          return d.getUTCMinutes();
        }
        case 'SEGUNDO':
        case 'SECOND': {
          const d = fromExcelDateSerial(asScalar(args[0]));
          if (!d) throw new FormulaError('#VALOR!');
          return d.getUTCSeconds();
        }
        case 'DATA':
        case 'DATE': {
          if (args.length !== 3) throw new FormulaError('#VALOR!');
          let y = Math.trunc(asNumber(args[0]));
          const m = Math.trunc(asNumber(args[1]));
          const d = Math.trunc(asNumber(args[2]));
          if (y < 0 || y >= 10000) throw new FormulaError('#NUM!');
          if (y < 1900) y += 1900;
          const utcMs = Date.UTC(y, m - 1, d);
          return Math.round(utcMsToExcelSerial(utcMs));
        }
        case 'DIAS':
        case 'DAYS': {
          if (args.length !== 2) throw new FormulaError('#VALOR!');
          const endSerial = toDateSerialFromArg(args[0]);
          const startSerial = toDateSerialFromArg(args[1]);
          return Math.trunc(endSerial) - Math.trunc(startSerial);
        }
        case 'FIMMÊS':
        case 'FIMMES':
        case 'EOMONTH': {
          if (args.length !== 2) throw new FormulaError('#VALOR!');
          const startSerial = Math.trunc(toDateSerialFromArg(args[0]));
          const months = Math.trunc(asNumber(args[1]));
          const d = fromExcelDateSerial(startSerial);
          if (!d) throw new FormulaError('#VALOR!');
          // Day 0 of next target month gives last day of target month
          const eomUtc = Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + months + 1, 0);
          return Math.round(utcMsToExcelSerial(eomUtc));
        }
        case 'DIATRABALHO':
        case 'WORKDAY': {
          if (args.length < 2 || args.length > 3) throw new FormulaError('#VALOR!');
          const startSerial = Math.trunc(toDateSerialFromArg(args[0]));
          let days = Math.trunc(asNumber(args[1]));
          const holidaySet = new Set<number>();
          if (args[2] !== undefined && args[2] !== null) {
            for (const h of flattenArgs([args[2]])) {
              if (h === null || h === '') continue;
              holidaySet.add(Math.trunc(toDateSerialFromArg(h)));
            }
          }
          if (days === 0) return startSerial;
          const step = days > 0 ? 1 : -1;
          let remaining = Math.abs(days);
          let cur = startSerial;
          while (remaining > 0) {
            cur += step;
            const d = fromExcelDateSerial(cur);
            if (!d) throw new FormulaError('#NUM!');
            const dow = d.getUTCDay();
            if (dow !== 0 && dow !== 6 && !holidaySet.has(cur)) {
              remaining--;
            }
          }
          return cur;
        }

        // --- FINANCIAL ---
        case 'PGTO':
        case 'PMT': {
          if (args.length < 3 || args.length > 5) throw new FormulaError('#VALOR!');
          const rate = asNumber(args[0]);
          const nper = asNumber(args[1]);
          const pv = asNumber(args[2]);
          const fv = args[3] !== undefined && args[3] !== null ? asNumber(args[3]) : 0;
          const type = args[4] !== undefined && args[4] !== null ? (asNumber(args[4]) !== 0 ? 1 : 0) : 0;
          if (nper === 0 || rate <= -1) throw new FormulaError('#NUM!');
          if (rate === 0) return -(pv + fv) / nper;
          const pvif = Math.pow(1 + rate, nper);
          return -(rate * (pv * pvif + fv)) / ((1 + rate * type) * (pvif - 1));
        }
        case 'VP':
        case 'PV': {
          if (args.length < 3 || args.length > 5) throw new FormulaError('#VALOR!');
          const rate = asNumber(args[0]);
          const nper = asNumber(args[1]);
          const pmt = asNumber(args[2]);
          const fv = args[3] !== undefined && args[3] !== null ? asNumber(args[3]) : 0;
          const type = args[4] !== undefined && args[4] !== null ? (asNumber(args[4]) !== 0 ? 1 : 0) : 0;
          if (rate <= -1) throw new FormulaError('#NUM!');
          if (rate === 0) return -fv - pmt * nper;
          const pvif = Math.pow(1 + rate, nper);
          return (-fv - pmt * (1 + rate * type) * ((pvif - 1) / rate)) / pvif;
        }
        case 'VF':
        case 'FV': {
          if (args.length < 3 || args.length > 5) throw new FormulaError('#VALOR!');
          const rate = asNumber(args[0]);
          const nper = asNumber(args[1]);
          const pmt = asNumber(args[2]);
          const pv = args[3] !== undefined && args[3] !== null ? asNumber(args[3]) : 0;
          const type = args[4] !== undefined && args[4] !== null ? (asNumber(args[4]) !== 0 ? 1 : 0) : 0;
          if (rate <= -1) throw new FormulaError('#NUM!');
          if (rate === 0) return -pv - pmt * nper;
          const pow = Math.pow(1 + rate, nper);
          return -pv * pow - pmt * (1 + rate * type) * ((pow - 1) / rate);
        }
        case 'NPER': {
          if (args.length < 3 || args.length > 5) throw new FormulaError('#VALOR!');
          const rate = asNumber(args[0]);
          const pmt = asNumber(args[1]);
          const pv = asNumber(args[2]);
          const fv = args[3] !== undefined && args[3] !== null ? asNumber(args[3]) : 0;
          const type = args[4] !== undefined && args[4] !== null ? (asNumber(args[4]) !== 0 ? 1 : 0) : 0;
          if (rate <= -1) throw new FormulaError('#NUM!');
          if (rate === 0) {
            if (pmt === 0) throw new FormulaError('#NUM!');
            return -(pv + fv) / pmt;
          }
          const pmtAdj = pmt * (1 + rate * type);
          const num = pmtAdj - fv * rate;
          const den = pv * rate + pmtAdj;
          if (den === 0 || num / den <= 0) throw new FormulaError('#NUM!');
          return Math.log(num / den) / Math.log(1 + rate);
        }
        case 'TAXA':
        case 'RATE': {
          if (args.length < 3 || args.length > 6) throw new FormulaError('#VALOR!');
          const nper = asNumber(args[0]);
          const pmt = asNumber(args[1]);
          const pv = asNumber(args[2]);
          const fv = args[3] !== undefined && args[3] !== null ? asNumber(args[3]) : 0;
          const type = args[4] !== undefined && args[4] !== null ? (asNumber(args[4]) !== 0 ? 1 : 0) : 0;
          const guess = args[5] !== undefined && args[5] !== null ? asNumber(args[5]) : 0.1;
          return solveRate(nper, pmt, pv, fv, type, guess);
        }
        case 'VPL':
        case 'NPV': {
          if (args.length < 2) throw new FormulaError('#VALOR!');
          const rate = asNumber(args[0]);
          if (rate <= -1) throw new FormulaError('#NUM!');
          const cashFlows = collectNumericArgs(args.slice(1));
          let npv = 0;
          for (let t = 0; t < cashFlows.length; t++) {
            npv += cashFlows[t] / Math.pow(1 + rate, t + 1);
          }
          return npv;
        }
        case 'TIR':
        case 'IRR': {
          if (args.length < 1 || args.length > 2) throw new FormulaError('#VALOR!');
          const cashFlows = collectNumericArgs([args[0]]);
          const guess = args[1] !== undefined && args[1] !== null ? asNumber(args[1]) : 0.1;
          return solveIrr(cashFlows, guess);
        }

        default:
          throw new FormulaError('#NOME?');
      }
    }

    const res = parseComparison();
    if (idx < tokens.length) throw new FormulaError('#VALOR!');
    return res;
  }

  const MAX_PREPASS_RANGE_CELLS = 2000;
  const preVisited = new Set<string>();
  const inPreStack = new Set<string>();

  function preEvaluateDependencies(startSheet: Sheet, startRow: number, startCol: number) {
    const startKey = `${startSheet.id}:${cellKey(startRow, startCol)}`;
    if (cache.has(startKey) || preVisited.has(startKey)) return;

    interface PreStackFrame {
      sheet: Sheet;
      row: number;
      col: number;
      cacheKey: string;
      expanded: boolean;
    }

    const stack: PreStackFrame[] = [
      { sheet: startSheet, row: startRow, col: startCol, cacheKey: startKey, expanded: false },
    ];

    while (stack.length > 0) {
      const top = stack[stack.length - 1];
      if (cache.has(top.cacheKey)) {
        inPreStack.delete(top.cacheKey);
        stack.pop();
        continue;
      }

      const k = cellKey(top.row, top.col);
      const cell = top.sheet.cells[k];
      if (!cell || !cell.raw || !cell.raw.startsWith('=')) {
        evalCell(top.sheet, top.row, top.col);
        preVisited.add(top.cacheKey);
        inPreStack.delete(top.cacheKey);
        stack.pop();
        continue;
      }

      if (!top.expanded) {
        top.expanded = true;
        inPreStack.add(top.cacheKey);
        preVisited.add(top.cacheKey);

        const refs = extractFormulaReferences(cell.raw);
        for (let i = refs.length - 1; i >= 0; i--) {
          const ref = refs[i];
          const targetSheet = ref.sheetName
            ? sheetByName.get(ref.sheetName.toLowerCase())
            : top.sheet;
          if (!targetSheet) continue;

          const rowSpan = ref.endRow - ref.startRow + 1;
          const colSpan = ref.endCol - ref.startCol + 1;
          if (rowSpan * colSpan > MAX_PREPASS_RANGE_CELLS) continue;

          for (let r = ref.endRow; r >= ref.startRow; r--) {
            for (let c = ref.endCol; c >= ref.startCol; c--) {
              const depK = cellKey(r, c);
              const depCacheKey = `${targetSheet.id}:${depK}`;
              if (
                cache.has(depCacheKey) ||
                inPreStack.has(depCacheKey) ||
                preVisited.has(depCacheKey)
              ) {
                continue;
              }
              const depCell = targetSheet.cells[depK];
              if (!depCell || !depCell.raw.startsWith('=')) {
                evalCell(targetSheet, r, c);
                preVisited.add(depCacheKey);
                continue;
              }
              stack.push({
                sheet: targetSheet,
                row: r,
                col: c,
                cacheKey: depCacheKey,
                expanded: false,
              });
            }
          }
        }
      } else {
        stack.pop();
        inPreStack.delete(top.cacheKey);
        evalCell(top.sheet, top.row, top.col);
      }
    }
  }

  for (const sheet of workbook.sheets) {
    for (const [k, cell] of Object.entries(sheet.cells)) {
      if (!cell) continue;
      const parts = k.split(',');
      const r = Number(parts[0]);
      const c = Number(parts[1]);
      if (cell.raw.startsWith('=')) {
        preEvaluateDependencies(sheet, r, c);
      }
      const ev = evalCell(sheet, r, c);
      result[sheet.id][k] = {
        value: ev.value,
        error: ev.error,
        formatted: ev.error ? ev.error : formatCellValue(ev.value, cell.style),
        isFormula: cell.raw.startsWith('='),
      };
    }
  }

  return result;
}

export interface PrecedentRef {
  sheetName?: string;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export function extractFormulaReferences(formula: string): PrecedentRef[] {
  if (!formula.startsWith('=')) return [];
  const refs: PrecedentRef[] = [];
  const regex = /(?:(?:'([^']+)'|([A-Za-zÀ-ÿ0-9_]+))!)?(\$?[A-Za-z]{1,3}\$?[1-9][0-9]*)(?::(\$?[A-Za-z]{1,3}\$?[1-9][0-9]*))?/g;

  // Strip string literals first so we don't highlight text inside quotes
  const stripped = formula.replace(/"([^"]|"")*"/g, '""');

  let m: RegExpExecArray | null;
  while ((m = regex.exec(stripped)) !== null) {
    const sheetName = m[1] || m[2] || undefined;
    const c1 = parseCellRef(m[3]);
    const c2 = m[4] ? parseCellRef(m[4]) : c1;
    refs.push({
      sheetName,
      startRow: Math.min(c1.row, c2.row),
      startCol: Math.min(c1.col, c2.col),
      endRow: Math.max(c1.row, c2.row),
      endCol: Math.max(c1.col, c2.col),
    });
  }
  return refs;
}
