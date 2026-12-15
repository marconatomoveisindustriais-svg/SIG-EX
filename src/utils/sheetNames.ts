export function sanitizeSheetNameBase(rawName: string): string {
  let clean = rawName
    .replace(/[\\/?*[\]:]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!clean) clean = 'Planilha';
  return clean.slice(0, 31).trim() || 'Planilha';
}
