import { CellPrimitive, CellStyle, NumberFormatType } from '../types/spreadsheet';

export function formatCellValue(value: CellPrimitive, style?: CellStyle): string {
  if (value === null || value === undefined || value === '') return '';
  if (typeof value === 'boolean') return value ? 'VERDADEIRO' : 'FALSO';

  const fmt: NumberFormatType = style?.numberFormat || 'general';
  const decimals = style?.decimals;

  if (typeof value === 'string') {
    if (fmt === 'text') return value;
    // If user formatted as date and string looks like ISO date
    if (fmt === 'date' && /^\d{4}-\d{2}-\d{2}/.test(value)) {
      const d = new Date(value + 'T00:00:00');
      if (!isNaN(d.getTime())) {
        return d.toLocaleDateString('pt-BR');
      }
    }
    return value;
  }

  // Numeric formatting
  if (isNaN(value) || !isFinite(value)) return '#NUM!';

  switch (fmt) {
    case 'currency': {
      const dec = decimals ?? 2;
      return value.toLocaleString('pt-BR', {
        style: 'currency',
        currency: 'BRL',
        minimumFractionDigits: dec,
        maximumFractionDigits: dec,
      });
    }
    case 'accounting': {
      const dec = decimals ?? 2;
      const formatted = Math.abs(value).toLocaleString('pt-BR', {
        minimumFractionDigits: dec,
        maximumFractionDigits: dec,
      });
      return value < 0 ? `R$ (${formatted})` : `R$ ${formatted}`;
    }
    case 'percent': {
      const dec = decimals ?? 1;
      return `${(value * 100).toLocaleString('pt-BR', {
        minimumFractionDigits: dec,
        maximumFractionDigits: dec,
      })}%`;
    }
    case 'number': {
      const dec = decimals ?? 2;
      return value.toLocaleString('pt-BR', {
        minimumFractionDigits: dec,
        maximumFractionDigits: dec,
      });
    }
    case 'date': {
      // Excel serial date (days since 1899-12-30) or JS timestamp
      const excelEpoch = new Date(Date.UTC(1899, 11, 30));
      const d = new Date(excelEpoch.getTime() + value * 86400000);
      if (!isNaN(d.getTime())) {
        return d.toLocaleDateString('pt-BR', { timeZone: 'UTC' });
      }
      return String(value);
    }
    case 'text':
      return String(value);
    case 'general':
    default: {
      if (decimals !== undefined) {
        return value.toLocaleString('pt-BR', {
          minimumFractionDigits: decimals,
          maximumFractionDigits: decimals,
        });
      }
      // Clean float rounding artifacts (e.g. 0.1 + 0.2 = 0.30000000000000004)
      const rounded = Math.round(value * 1e10) / 1e10;
      if (Number.isInteger(rounded)) {
        return rounded.toLocaleString('pt-BR');
      }
      return rounded.toLocaleString('pt-BR', { maximumFractionDigits: 6 });
    }
  }
}

export function parseRawToPrimitive(raw: string): CellPrimitive {
  if (raw === '' || raw === undefined || raw === null) return null;
  const trimmed = raw.trim();
  if (trimmed === '') return raw;

  const upper = trimmed.toUpperCase();
  if (upper === 'VERDADEIRO' || upper === 'TRUE') return true;
  if (upper === 'FALSO' || upper === 'FALSE') return false;

  // Percentage input like "15%" or "15,5%"
  if (/^-?\d+([.,]\d+)?%$/.test(trimmed)) {
    const numStr = trimmed.slice(0, -1).replace(',', '.');
    const num = Number(numStr);
    if (!isNaN(num)) return num / 100;
  }

  // Currency input like "R$ 1.250,50" or "R$ 1250.50"
  if (/^R\$\s*-?[\d.,]+$/i.test(trimmed)) {
    let numStr = trimmed.replace(/^R\$\s*/i, '').trim();
    if (numStr.includes(',') && numStr.includes('.')) {
      numStr = numStr.replace(/\./g, '').replace(',', '.');
    } else if (numStr.includes(',')) {
      numStr = numStr.replace(',', '.');
    }
    const num = Number(numStr);
    if (!isNaN(num)) return num;
  }

  // Standard number (supports PT-BR comma decimal like "12,50" or EN "12.50")
  if (/^-?\d+([.,]\d+)?$/.test(trimmed)) {
    const normalized = trimmed.replace(',', '.');
    const num = Number(normalized);
    if (!isNaN(num)) return num;
  }

  // Thousands separator PT-BR like "1.250" or "1.250,50"
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(trimmed)) {
    const normalized = trimmed.replace(/\./g, '').replace(',', '.');
    const num = Number(normalized);
    if (!isNaN(num)) return num;
  }

  return raw;
}

export function toNumber(val: CellPrimitive): number | null {
  if (typeof val === 'number') return val;
  if (typeof val === 'boolean') return val ? 1 : 0;
  if (typeof val === 'string') {
    const parsed = parseRawToPrimitive(val);
    if (typeof parsed === 'number') return parsed;
  }
  return null;
}
