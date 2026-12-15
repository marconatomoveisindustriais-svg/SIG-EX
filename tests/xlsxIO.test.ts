import test from 'node:test';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import { createInventoryWorkbook } from '../src/data/templates';
import { evaluateWorkbook } from '../src/engine/formulaEngine';
import { Workbook } from '../src/types/spreadsheet';
import { cellKey } from '../src/utils/cellCoords';
import {
  buildCsvString,
  buildXlsxBytes,
  detectCsvDelimiter,
  excelEnFormulaToPtBr,
  importBufferToWorkbook,
  MAX_IMPORT_FILE_BYTES,
  parseCsvRows,
  ptBrFormulaToExcelEn,
  sanitizeHyperlink,
} from '../src/utils/xlsxIO';

test('1. Bidirectional PT-BR <-> Excel EN formula translation', () => {
  // Nested cross-sheet + quoted literals untouched
  const pt1 = `=SEERRO(PROCV(B2;'Estoque Atual'!A2:D15;2;FALSO);"SOMA;1,2")`;
  const en1 = ptBrFormulaToExcelEn(pt1);
  assert.equal(en1, `IFERROR(VLOOKUP(B2,'Estoque Atual'!A2:D15,2,FALSE),"SOMA;1,2")`);
  assert.equal(excelEnFormulaToPtBr(en1), pt1);

  // Decimal comma in multi-arg and single-arg functions
  const pt2 = '=PGTO(0,015;12;-5000)';
  const en2 = ptBrFormulaToExcelEn(pt2);
  assert.equal(en2, 'PMT(0.015,12,-5000)');
  assert.equal(excelEnFormulaToPtBr(en2), pt2);

  const pt3 = '=ABS(-42,5)';
  assert.equal(ptBrFormulaToExcelEn(pt3), 'ABS(-42.5)');
  assert.equal(excelEnFormulaToPtBr('ABS(-42.5)'), pt3);

  // _xlfn. stripping on import
  assert.equal(
    excelEnFormulaToPtBr('_xlfn.XLOOKUP(A1,B1:B5,C1:C5,"Não achou")'),
    '=PROCX(A1;B1:B5;C1:C5;"Não achou")'
  );

  // Error literal translation
  assert.equal(ptBrFormulaToExcelEn('=SE(A1=#N/D;#VALOR!;10)'), 'IF(A1=#N/A,#VALUE!,10)');
  assert.equal(excelEnFormulaToPtBr('IF(A1=#N/A,#VALUE!,10)'), '=SE(A1=#N/D;#VALOR!;10)');
});

test('2. Full XLSX Export -> OpenXML EN Verification -> Round-trip Import & Re-evaluation', () => {
  const wb = createInventoryWorkbook();
  const s1 = wb.sheets[0];

  // Add extra features: merges, hyperlink, comment, hidden row/col, wrapText, pageSetup portrait/narrow
  wb.pageSetup = { orientation: 'portrait', margins: 'narrow' };
  s1.merges = [{ startRow: 18, startCol: 0, endRow: 18, endCol: 2 }];
  s1.cells[cellKey(18, 0)] = {
    raw: 'Relatório Oficial ECXELL',
    style: {
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontSize: 13,
      fontFamily: 'Arial',
      color: '#FFFFFF',
      backgroundColor: '#0284C7',
      horizontalAlign: 'center',
      verticalAlign: 'middle',
      wrapText: true,
      borders: { top: '2px solid #0369A1', bottom: '1px dashed #38BDF8' },
    },
    hyperlink: 'https://ecxell.example.com/relatorio',
    comment: 'Observação exportada',
  };
  s1.cells[cellKey(19, 0)] = {
    raw: '15/12/2026',
    style: { numberFormat: 'date' },
  };
  s1.cells[cellKey(20, 0)] = {
    raw: '=PROCX("SKU-103";A2:A15;B2:B15;"N/E")',
  };
  s1.cells[cellKey(21, 0)] = {
    raw: 'Link bloqueado',
    hyperlink: 'javascript:alert(1)',
  };
  s1.hiddenRows = [17];
  s1.hiddenCols = [13];
  s1.rowHeights[18] = 40;
  s1.showGridlines = false;
  s1.conditionalRules.push({
    id: 'cr-gt',
    range: { startRow: 1, startCol: 4, endRow: 14, endCol: 4 },
    type: 'greaterThan',
    value: '30',
    backgroundColor: '#DCFCE7',
    textColor: '#15803D',
    bold: true,
  });

  const evaluatedBefore = evaluateWorkbook(wb);
  const bytes = buildXlsxBytes(wb, evaluatedBefore);
  assert.ok(bytes instanceof Uint8Array && bytes.byteLength > 2000);

  // Check raw SheetJS read: formulas in OOXML MUST be English Excel syntax
  const rawXlsx = XLSX.read(bytes, { type: 'array', cellFormula: true });
  assert.equal(rawXlsx.SheetNames.length, 3);
  const rawSheet1 = rawXlsx.Sheets['Estoque Atual'];
  assert.ok(rawSheet1['L2']?.f?.startsWith('IF('), `Expected EN IF formula, got ${rawSheet1['L2']?.f}`);
  assert.ok(rawSheet1['E16']?.f?.startsWith('SUM('), `Expected EN SUM formula, got ${rawSheet1['E16']?.f}`);
  assert.equal(rawSheet1['A20']?.t, 'n', 'Date should be exported as Excel serial number');

  // Round-trip import back into ECXELL Workbook
  const imported = importBufferToWorkbook(bytes, 'controle_estoque.xlsx');
  assert.equal(imported.sheets.length, 3);
  assert.equal(imported.pageSetup.orientation, 'portrait');
  assert.equal(imported.pageSetup.margins, 'narrow');

  const impS1 = imported.sheets[0];
  assert.equal(impS1.name, 'Estoque Atual');
  assert.equal(impS1.tabColor, '#0EA5E9');
  assert.equal(impS1.freezePane.rows, 1);
  assert.equal(impS1.freezePane.cols, 0);
  assert.equal(impS1.showGridlines, false);
  assert.ok(impS1.autoFilter?.enabled);
  assert.equal(impS1.autoFilter?.headerRow, 0);
  assert.equal(impS1.autoFilter?.endCol, 11);
  assert.deepEqual(impS1.merges, [{ startRow: 18, startCol: 0, endRow: 18, endCol: 2 }]);
  assert.equal(impS1.colWidths[1], 230);
  assert.equal(impS1.rowHeights[18], 40);
  assert.ok(impS1.hiddenRows.includes(17));
  assert.ok(impS1.hiddenCols.includes(13));

  // Styles preserved
  const mergedCell = impS1.cells[cellKey(18, 0)];
  assert.equal(mergedCell?.raw, 'Relatório Oficial ECXELL');
  assert.equal(mergedCell?.style?.bold, true);
  assert.equal(mergedCell?.style?.italic, true);
  assert.equal(mergedCell?.style?.underline, true);
  assert.equal(mergedCell?.style?.strikethrough, true);
  assert.equal(mergedCell?.style?.fontSize, 13);
  assert.equal(mergedCell?.style?.fontFamily, 'Arial');
  assert.equal(mergedCell?.style?.color, '#FFFFFF');
  assert.equal(mergedCell?.style?.backgroundColor, '#0284C7');
  assert.equal(mergedCell?.style?.horizontalAlign, 'center');
  assert.equal(mergedCell?.style?.verticalAlign, 'middle');
  assert.equal(mergedCell?.style?.wrapText, true);
  assert.equal(mergedCell?.style?.borders?.top, '2px solid #0369A1');
  assert.equal(mergedCell?.style?.borders?.bottom, '1px dashed #38BDF8');
  assert.equal(mergedCell?.hyperlink, 'https://ecxell.example.com/relatorio');
  assert.equal(mergedCell?.comment, 'Observação exportada');

  // Unsafe javascript: hyperlink must NOT survive export/import
  assert.equal(impS1.cells[cellKey(21, 0)]?.hyperlink, undefined);

  // Date & number formats preserved
  assert.equal(impS1.cells[cellKey(19, 0)]?.raw, '15/12/2026');
  assert.equal(impS1.cells[cellKey(19, 0)]?.style?.numberFormat, 'date');
  assert.equal(impS1.cells[cellKey(2, 7)]?.style?.numberFormat, 'currency');
  assert.equal(impS1.cells[cellKey(2, 10)]?.style?.numberFormat, 'percent');

  // Data validation list preserved
  assert.equal(impS1.cells[cellKey(1, 2)]?.validation?.type, 'list');
  assert.ok(impS1.cells[cellKey(1, 2)]?.validation?.options?.includes('Periféricos'));

  // Conditional rules preserved
  assert.ok(impS1.conditionalRules.some((r) => r.type === 'equal' && r.value === 'Repor Urgente'));
  assert.ok(impS1.conditionalRules.some((r) => r.type === 'greaterThan' && r.value === '30'));

  // Cross-sheet formula in Sheet 2 & Sheet 3 translated back to PT-BR & evaluates identically
  const impS2 = imported.sheets[1];
  const impS3 = imported.sheets[2];
  assert.ok(impS2.cells[cellKey(1, 2)]?.raw.startsWith('=SEERRO(PROCV('));
  assert.ok(impS3.cells[cellKey(1, 1)]?.raw.startsWith('=CONT.SE('));

  const evaluatedAfter = evaluateWorkbook(imported);
  assert.equal(
    evaluatedAfter[impS1.id][cellKey(15, 4)]?.value,
    evaluatedBefore[s1.id][cellKey(15, 4)]?.value
  );
  assert.equal(
    evaluatedAfter[impS1.id][cellKey(20, 0)]?.value,
    'Monitor IPS 27" QHD 144Hz'
  );
  assert.equal(
    evaluatedAfter[impS2.id][cellKey(1, 2)]?.value,
    'Teclado Mecânico Compacto ABNT2'
  );
  assert.equal(
    evaluatedAfter[impS3.id][cellKey(7, 3)]?.value,
    evaluatedBefore[wb.sheets[2].id][cellKey(7, 3)]?.value
  );
});

test('3. Import third-party Excel styles (theme colors & cellXfs)', () => {
  const xlsxLib: typeof XLSX = (XLSX as unknown as { CFB?: typeof XLSX.CFB }).CFB
    ? XLSX
    : (XLSX as unknown as { default?: typeof XLSX }).default || XLSX;
  const wb = xlsxLib.utils.book_new();
  const ws = xlsxLib.utils.aoa_to_sheet([
    ['Produto', 'Total'],
    ['Cadeira', 1250.5],
  ]);
  xlsxLib.utils.book_append_sheet(wb, ws, 'Vendas');
  const buf = xlsxLib.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const cfb = xlsxLib.CFB.read(buf, { type: 'buffer' });

  let styles = Buffer.from(xlsxLib.CFB.find(cfb, '/xl/styles.xml')!.content).toString('utf8');
  styles = styles
    .replace('<fonts count="1">', '<fonts count="2">')
    .replace('</fonts>', '<font><b/><sz val="12"/><color rgb="FFFFFFFF"/><name val="Verdana"/></font></fonts>')
    .replace('<fills count="2">', '<fills count="3">')
    .replace('</fills>', '<fill><patternFill patternType="solid"><fgColor rgb="FF0369A1"/></patternFill></fill></fills>')
    .replace('<cellXfs count="1">', '<cellXfs count="2">')
    .replace('</cellXfs>', '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>');
  xlsxLib.CFB.find(cfb, '/xl/styles.xml')!.content = Buffer.from(styles, 'utf8');

  let s1 = Buffer.from(xlsxLib.CFB.find(cfb, '/xl/worksheets/sheet1.xml')!.content).toString('utf8');
  s1 = s1
    .replace('<c r="A1"', '<c r="A1" s="1"')
    .replace('<sheetView workbookViewId="0"/>', '<sheetView workbookViewId="0"><pane ySplit="1" xSplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView>');
  xlsxLib.CFB.find(cfb, '/xl/worksheets/sheet1.xml')!.content = Buffer.from(s1, 'utf8');

  const patched = xlsxLib.CFB.write(cfb, { type: 'array', fileType: 'zip' }) as Uint8Array;
  const imported = importBufferToWorkbook(patched, 'terceiros.xlsx');
  const a1 = imported.sheets[0].cells[cellKey(0, 0)];
  assert.equal(a1?.style?.bold, true);
  assert.equal(a1?.style?.fontFamily, 'Verdana');
  assert.equal(a1?.style?.color, '#FFFFFF');
  assert.equal(a1?.style?.backgroundColor, '#0369A1');
  assert.deepEqual(imported.sheets[0].freezePane, { rows: 1, cols: 1 });
  // Unstyled cell B1 should NOT have forced blue header style injected
  assert.equal(imported.sheets[0].cells[cellKey(0, 1)]?.style, undefined);
});

test('4. CSV Export & Import: BOM, UTF-8 accents, quotes, empty cells, delimiters & Windows-1252', () => {
  const wb: Workbook = {
    id: 'wb-csv',
    title: 'Teste.xlsx',
    activeSheetId: 's1',
    themeAccent: 'sky',
    pageSetup: { orientation: 'landscape', margins: 'normal' },
    sheets: [
      {
        id: 's1',
        name: 'Dados',
        rowCount: 10,
        colCount: 5,
        cells: {
          [cellKey(0, 0)]: { raw: 'Descrição' },
          [cellKey(0, 1)]: { raw: 'Observação' },
          [cellKey(0, 2)]: { raw: 'Valor' },
          [cellKey(1, 0)]: { raw: 'Ação; "Especial"' },
          [cellKey(1, 1)]: { raw: '' },
          [cellKey(1, 2)]: { raw: '1250.5', style: { numberFormat: 'currency', decimals: 2 } },
        },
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
      },
    ],
  };

  const ev = evaluateWorkbook(wb);
  const csvSemi = buildCsvString(wb, ev, { delimiter: ';' });
  assert.ok(csvSemi.startsWith('\uFEFF'), 'CSV should start with UTF-8 BOM');
  assert.equal(detectCsvDelimiter(csvSemi), ';');

  const parsedRows = parseCsvRows(csvSemi, ';');
  assert.equal(parsedRows.length, 2);
  assert.equal(parsedRows[1][0], 'Ação; "Especial"');
  assert.equal(parsedRows[1][1], '');
  assert.ok(parsedRows[1][2].includes('1.250,50'));

  // Import comma-delimited CSV with multi-line quoted cell & dates
  const csvComma = `Nome,Data,Taxa,Total\r\n"Empresa ""Alfa"", Ltda",2026-12-05,15%,"1200,50"\r\nBeta,06/12/2026,,0`;
  const impComma = importBufferToWorkbook(new TextEncoder().encode(csvComma), 'clientes.csv');
  const s = impComma.sheets[0];
  assert.equal(s.cells[cellKey(1, 0)]?.raw, 'Empresa "Alfa", Ltda');
  assert.equal(s.cells[cellKey(1, 1)]?.raw, '05/12/2026');
  assert.equal(s.cells[cellKey(1, 1)]?.style?.numberFormat, 'date');
  assert.equal(s.cells[cellKey(1, 2)]?.raw, '15%');
  assert.equal(s.cells[cellKey(2, 2)], undefined);

  // Windows-1252 legacy Brazilian CSV (latin1 accents: Ação, Café)
  const latin1Bytes = new Uint8Array([
    0x49, 0x74, 0x65, 0x6d, 0x3b, 0x50, 0x72, 0x65, 0xe7, 0x6f, 0x0a, // Item;Preço\n
    0x43, 0x61, 0x66, 0xe9, 0x3b, 0x31, 0x32, 0x2c, 0x35, 0x30,       // Café;12,50
  ]);
  const impLatin1 = importBufferToWorkbook(latin1Bytes, 'legado.csv');
  assert.equal(impLatin1.sheets[0].cells[cellKey(0, 1)]?.raw, 'Preço');
  assert.equal(impLatin1.sheets[0].cells[cellKey(1, 0)]?.raw, 'Café');
});

test('5. Upload validation & hyperlink sanitization', () => {
  assert.throws(
    () => importBufferToWorkbook(new Uint8Array(0), 'vazio.xlsx'),
    /vazio/i
  );
  assert.throws(
    () => importBufferToWorkbook(new Uint8Array([1, 2, 3]), 'malware.exe'),
    /não suportado/i
  );
  assert.throws(
    () => importBufferToWorkbook(new Uint8Array(MAX_IMPORT_FILE_BYTES + 1), 'grande.xlsx'),
    /limite máximo/i
  );
  assert.throws(
    () => importBufferToWorkbook(new TextEncoder().encode('not-a-valid-zip'), 'corrompido.xlsx'),
    /Nenhuma planilha|corrompido/i
  );

  assert.equal(sanitizeHyperlink('javascript:alert(1)'), undefined);
  assert.equal(sanitizeHyperlink('java\tscript:alert(1)'), undefined);
  assert.equal(sanitizeHyperlink('  j\na\rv a\tscript:alert(1)'), undefined);
  assert.equal(sanitizeHyperlink('vbscript:msgbox(1)'), undefined);
  assert.equal(sanitizeHyperlink('data:text/html,<script>'), undefined);
  assert.equal(sanitizeHyperlink('file:///etc/passwd'), undefined);
  assert.equal(sanitizeHyperlink('https://ecxell.app/docs'), 'https://ecxell.app/docs');
  assert.equal(sanitizeHyperlink('http://localhost:3000'), 'http://localhost:3000');
  assert.equal(sanitizeHyperlink('mailto:contato@empresa.com'), 'mailto:contato@empresa.com');
  assert.equal(sanitizeHyperlink('tel:+5511999999999'), 'tel:+5511999999999');
  assert.equal(sanitizeHyperlink('/relatorio'), '/relatorio');
  assert.equal(sanitizeHyperlink('#sec1'), '#sec1');
});

test('6. Import dimension limits (XLSX and CSV > 100.000 rows or > 500 cols)', () => {
  const xlsxLib: typeof XLSX = (XLSX as unknown as { CFB?: typeof XLSX.CFB }).CFB
    ? XLSX
    : (XLSX as unknown as { default?: typeof XLSX }).default || XLSX;

  const wbTooTall = xlsxLib.utils.book_new();
  const wsTall: XLSX.WorkSheet = {
    A1: { t: 's', v: 'OK' },
    A100001: { t: 's', v: 'Excesso' },
    '!ref': 'A1:A100001',
  };
  xlsxLib.utils.book_append_sheet(wbTooTall, wsTall, 'Plan1');
  const bufTall = xlsxLib.write(wbTooTall, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  assert.throws(
    () => importBufferToWorkbook(bufTall, 'tall.xlsx'),
    /grande demais/i
  );

  const wbTooWide = xlsxLib.utils.book_new();
  const wsWide: XLSX.WorkSheet = {
    A1: { t: 's', v: 'OK' },
    SG1: { t: 's', v: 'Col501' }, // col 501 (0-based 500)
    '!ref': 'A1:SG1',
  };
  xlsxLib.utils.book_append_sheet(wbTooWide, wsWide, 'Plan1');
  const bufWide = xlsxLib.write(wbTooWide, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  assert.throws(
    () => importBufferToWorkbook(bufWide, 'wide.xlsx'),
    /grande demais/i
  );

  const csvTooManyCols = Array.from({ length: 501 }, (_, i) => `C${i}`).join(';');
  assert.throws(
    () => importBufferToWorkbook(new TextEncoder().encode(csvTooManyCols), 'wide.csv'),
    /grande demais/i
  );

  const csvTooManyRows = Array.from({ length: 100_001 }, () => '1').join('\n');
  assert.throws(
    () => importBufferToWorkbook(new TextEncoder().encode(csvTooManyRows), 'tall.csv'),
    /grande demais/i
  );
});

test('7. CSV formula injection protection preserves legitimate negative numbers', () => {
  const wb: Workbook = {
    id: 'wb-csv-sec',
    title: 'Sec.xlsx',
    activeSheetId: 's1',
    themeAccent: 'sky',
    pageSetup: { orientation: 'landscape', margins: 'normal' },
    sheets: [
      {
        id: 's1',
        name: 'Dados',
        rowCount: 10,
        colCount: 10,
        cells: {
          [cellKey(0, 0)]: { raw: '=1+1' },
          [cellKey(0, 1)]: { raw: '+cmd|calc' },
          [cellKey(0, 2)]: { raw: '-cmd|calc' },
          [cellKey(0, 3)]: { raw: '@SUM(1;1)' },
          [cellKey(0, 4)]: { raw: '\t=2+2' },
          [cellKey(0, 5)]: { raw: '-123.45' },
          [cellKey(0, 6)]: { raw: '=-10*2' },
        },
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
      },
    ],
  };

  const ev = evaluateWorkbook(wb);
  // Simulate evaluated formatted formula string starting with '='
  ev.s1[cellKey(0, 0)] = { value: '=1+1', formatted: '=1+1', isFormula: false };
  const csv = buildCsvString(wb, ev, { delimiter: ';', includeBom: false });
  const rows = parseCsvRows(csv, ';');

  assert.equal(rows[0][0], "'=1+1");
  assert.equal(rows[0][1], "'+cmd|calc");
  assert.equal(rows[0][2], "'-cmd|calc");
  assert.equal(rows[0][3], "'@SUM(1;1)");
  assert.equal(rows[0][4], "'\t=2+2");
  assert.equal(rows[0][5], '-123,45');
  assert.equal(rows[0][6], '-20');
});

test('8. XLSX com exatamente 100.000 linhas importa e com 100.002 linhas lança erro de limite', () => {
  const xlsxLib: typeof XLSX = (XLSX as unknown as { utils?: typeof XLSX.utils }).utils
    ? XLSX
    : (XLSX as unknown as { default?: typeof XLSX }).default || XLSX;

  const data100k: number[][] = new Array(100_000);
  for (let i = 0; i < 100_000; i++) {
    data100k[i] = [i + 1];
  }
  const wbOk = xlsxLib.utils.book_new();
  const wsOk = xlsxLib.utils.aoa_to_sheet(data100k);
  xlsxLib.utils.book_append_sheet(wbOk, wsOk, 'Dados');
  const bufOk = xlsxLib.write(wbOk, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;

  const importedOk = importBufferToWorkbook(bufOk, '100k.xlsx');
  assert.equal(importedOk.sheets[0].cells[cellKey(0, 0)]?.raw, '1');
  assert.equal(importedOk.sheets[0].cells[cellKey(99_999, 0)]?.raw, '100000');

  const data100kPlus2 = [...data100k, [100_001], [100_002]];
  const wbTooTall = xlsxLib.utils.book_new();
  const wsTooTall = xlsxLib.utils.aoa_to_sheet(data100kPlus2);
  xlsxLib.utils.book_append_sheet(wbTooTall, wsTooTall, 'Dados');
  const bufTooTall = xlsxLib.write(wbTooTall, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;

  assert.throws(
    () => importBufferToWorkbook(bufTooTall, '100k_plus_2.xlsx'),
    /grande demais/i
  );

  // CSV no limite exato (100.000 linhas com quebra final) também importa
  const csv100k = `${Array.from({ length: 100_000 }, (_, i) => String(i + 1)).join('\n')}\n`;
  const importedCsv = importBufferToWorkbook(new TextEncoder().encode(csv100k), '100k.csv');
  assert.equal(importedCsv.sheets[0].cells[cellKey(99_999, 0)]?.raw, '100000');
});
