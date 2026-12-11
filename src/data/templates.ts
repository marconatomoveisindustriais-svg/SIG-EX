import { CellData, CellStyle, Sheet, Workbook } from '../types/spreadsheet';
import { cellKey } from '../utils/cellCoords';

const headerStyle: CellStyle = {
  bold: true,
  backgroundColor: '#E0F2FE',
  color: '#0C4A6E',
  horizontalAlign: 'center',
  verticalAlign: 'middle',
  borders: {
    bottom: '2px solid #38BDF8',
    top: '1px solid #BAE6FD',
    left: '1px solid #BAE6FD',
    right: '1px solid #BAE6FD',
  },
};

function makeEmptySheet(id: string, name: string, rows = 80, cols = 26): Sheet {
  return {
    id,
    name,
    rowCount: rows,
    colCount: cols,
    cells: {},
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
}

export function createBlankWorkbook(): Workbook {
  const s1 = makeEmptySheet('sheet-1', 'Planilha1');
  return {
    id: `wb-${Date.now()}`,
    title: 'Pasta de Trabalho1.xlsx',
    activeSheetId: s1.id,
    sheets: [s1],
    themeAccent: 'sky',
    pageSetup: { orientation: 'landscape', margins: 'normal' },
  };
}

export function createInventoryWorkbook(): Workbook {
  // --- SHEET 1: Estoque Atual ---
  const s1 = makeEmptySheet('sheet-estoque', 'Estoque Atual', 80, 26);
  s1.tabColor = '#0EA5E9';
  s1.freezePane = { rows: 1, cols: 0 };
  s1.colWidths = {
    0: 96,
    1: 230,
    2: 130,
    3: 145,
    4: 95,
    5: 105,
    6: 110,
    7: 115,
    8: 115,
    9: 140,
    10: 95,
    11: 125,
  };
  s1.rowHeights = { 0: 34 };

  const headers = [
    'SKU',
    'Produto',
    'Categoria',
    'Fornecedor',
    'Qtd. Atual',
    'Estoque Mín.',
    'Ponto Pedido',
    'Custo Unit.',
    'Preço Venda',
    'Valor em Estoque',
    'Margem %',
    'Status',
  ];

  headers.forEach((h, c) => {
    s1.cells[cellKey(0, c)] = {
      raw: h,
      style: { ...headerStyle },
    };
  });

  const categories = ['Periféricos', 'Monitores', 'Áudio', 'Armazenamento', 'Mobiliário', 'Cabos e Rede'];

  const items: Array<[string, string, string, string, number, number, number, number, number]> = [
    ['SKU-101', 'Teclado Mecânico Compacto ABNT2', 'Periféricos', 'TechSul Dist.', 42, 15, 25, 210, 349.9],
    ['SKU-102', 'Mouse Ergonômico Sem Fio Pro', 'Periféricos', 'TechSul Dist.', 11, 15, 22, 135, 229.0],
    ['SKU-103', 'Monitor IPS 27" QHD 144Hz', 'Monitores', 'VisionMax BR', 8, 10, 14, 1280, 1899.0],
    ['SKU-104', 'Monitor Ultrawide 34" USB-C', 'Monitores', 'VisionMax BR', 16, 6, 10, 2150, 3190.0],
    ['SKU-105', 'Headset Studio Cancelamento Ruído', 'Áudio', 'SomClaro Imp.', 19, 12, 20, 320, 549.0],
    ['SKU-106', 'Caixa de Som Bluetooth Mesa', 'Áudio', 'SomClaro Imp.', 34, 10, 15, 145, 259.0],
    ['SKU-107', 'SSD NVMe 1TB PCIe 4.0', 'Armazenamento', 'MemóriaPrime', 6, 12, 20, 310, 489.0],
    ['SKU-108', 'HD Externo Portátil 2TB USB 3.2', 'Armazenamento', 'MemóriaPrime', 27, 10, 15, 340, 529.0],
    ['SKU-109', 'Cadeira Ergonômica Tela Mesh', 'Mobiliário', 'ConfortoCorp', 14, 8, 12, 790, 1290.0],
    ['SKU-110', 'Suporte Articulado Duplo Monitor', 'Mobiliário', 'ConfortoCorp', 9, 10, 15, 195, 339.0],
    ['SKU-111', 'Cabo HDMI 2.1 Ultra 2m', 'Cabos e Rede', 'ConectaFácil', 85, 30, 45, 28, 59.9],
    ['SKU-112', 'Switch Gigabit 8 Portas Gerenciável', 'Cabos e Rede', 'ConectaFácil', 18, 8, 14, 240, 399.0],
    ['SKU-113', 'Hub USB-C 7 em 1 Alumínio', 'Periféricos', 'TechSul Dist.', 23, 15, 25, 115, 199.0],
    ['SKU-114', 'Webcam Full HD 60fps Microfone', 'Periféricos', 'TechSul Dist.', 5, 10, 16, 220, 379.0],
  ];

  items.forEach((item, idx) => {
    const r = idx + 1;
    const excelRow = r + 1;
    const [sku, prod, cat, forn, qtd, minQ, ptPed, custo, venda] = item;

    s1.cells[cellKey(r, 0)] = { raw: sku, style: { horizontalAlign: 'center', color: '#334155' } };
    s1.cells[cellKey(r, 1)] = { raw: prod, style: { horizontalAlign: 'left' } };
    s1.cells[cellKey(r, 2)] = {
      raw: cat,
      style: { horizontalAlign: 'left' },
      validation: { type: 'list', options: categories },
    };
    s1.cells[cellKey(r, 3)] = { raw: forn, style: { horizontalAlign: 'left', color: '#475569' } };
    s1.cells[cellKey(r, 4)] = { raw: String(qtd), style: { horizontalAlign: 'right', numberFormat: 'number', decimals: 0 } };
    s1.cells[cellKey(r, 5)] = { raw: String(minQ), style: { horizontalAlign: 'right', numberFormat: 'number', decimals: 0 } };
    s1.cells[cellKey(r, 6)] = { raw: String(ptPed), style: { horizontalAlign: 'right', numberFormat: 'number', decimals: 0 } };
    s1.cells[cellKey(r, 7)] = { raw: String(custo), style: { horizontalAlign: 'right', numberFormat: 'currency', decimals: 2 } };
    s1.cells[cellKey(r, 8)] = { raw: String(venda), style: { horizontalAlign: 'right', numberFormat: 'currency', decimals: 2 } };
    s1.cells[cellKey(r, 9)] = {
      raw: `=E${excelRow}*H${excelRow}`,
      style: { horizontalAlign: 'right', numberFormat: 'currency', decimals: 2, bold: true },
    };
    s1.cells[cellKey(r, 10)] = {
      raw: `=(I${excelRow}-H${excelRow})/I${excelRow}`,
      style: { horizontalAlign: 'right', numberFormat: 'percent', decimals: 1 },
    };
    s1.cells[cellKey(r, 11)] = {
      raw: `=SE(E${excelRow}<=F${excelRow};"Repor Urgente";SE(E${excelRow}<=G${excelRow};"Atenção";"Normal"))`,
      style: { horizontalAlign: 'center', bold: true },
    };
  });

  // Totals row (row 15 -> Excel row 16)
  const totalStyle: CellStyle = {
    bold: true,
    backgroundColor: '#F0F9FF',
    color: '#0C4A6E',
    borders: { top: '2px solid #38BDF8', bottom: '1px solid #BAE6FD' },
  };
  s1.cells[cellKey(15, 0)] = { raw: 'TOTAL', style: { ...totalStyle, horizontalAlign: 'center' } };
  s1.cells[cellKey(15, 1)] = { raw: '=CONT.VALORES(A2:A15)&" itens cadastrados"', style: { ...totalStyle, horizontalAlign: 'left' } };
  s1.cells[cellKey(15, 2)] = { raw: '', style: { ...totalStyle } };
  s1.cells[cellKey(15, 3)] = { raw: '', style: { ...totalStyle } };
  s1.cells[cellKey(15, 4)] = { raw: '=SOMA(E2:E15)', style: { ...totalStyle, horizontalAlign: 'right', numberFormat: 'number', decimals: 0 } };
  s1.cells[cellKey(15, 5)] = { raw: '', style: { ...totalStyle } };
  s1.cells[cellKey(15, 6)] = { raw: '', style: { ...totalStyle } };
  s1.cells[cellKey(15, 7)] = { raw: '=MÉDIA(H2:H15)', style: { ...totalStyle, horizontalAlign: 'right', numberFormat: 'currency', decimals: 2 } };
  s1.cells[cellKey(15, 8)] = { raw: '=MÉDIA(I2:I15)', style: { ...totalStyle, horizontalAlign: 'right', numberFormat: 'currency', decimals: 2 } };
  s1.cells[cellKey(15, 9)] = { raw: '=SOMA(J2:J15)', style: { ...totalStyle, horizontalAlign: 'right', numberFormat: 'currency', decimals: 2 } };
  s1.cells[cellKey(15, 10)] = { raw: '=MÉDIA(K2:K15)', style: { ...totalStyle, horizontalAlign: 'right', numberFormat: 'percent', decimals: 1 } };
  s1.cells[cellKey(15, 11)] = {
    raw: '=CONT.SE(L2:L15;"Repor Urgente")&" críticos"',
    style: { ...totalStyle, horizontalAlign: 'center', color: '#B91C1C' },
    comment: 'Contagem automática de itens com estoque abaixo do mínimo.',
  };

  s1.conditionalRules = [
    {
      id: 'cr-1',
      range: { startRow: 1, startCol: 11, endRow: 14, endCol: 11 },
      type: 'equal',
      value: 'Repor Urgente',
      backgroundColor: '#FEE2E2',
      textColor: '#B91C1C',
      bold: true,
    },
    {
      id: 'cr-2',
      range: { startRow: 1, startCol: 11, endRow: 14, endCol: 11 },
      type: 'equal',
      value: 'Atenção',
      backgroundColor: '#FEF3C7',
      textColor: '#B45309',
      bold: true,
    },
    {
      id: 'cr-3',
      range: { startRow: 1, startCol: 11, endRow: 14, endCol: 11 },
      type: 'equal',
      value: 'Normal',
      backgroundColor: '#DCFCE7',
      textColor: '#15803D',
      bold: true,
    },
  ];

  s1.autoFilter = {
    enabled: true,
    headerRow: 0,
    startCol: 0,
    endCol: 11,
    columnFilters: {},
  };

  // --- SHEET 2: Movimentações ---
  const s2 = makeEmptySheet('sheet-mov', 'Movimentações', 60, 20);
  s2.tabColor = '#38BDF8';
  s2.freezePane = { rows: 1, cols: 0 };
  s2.colWidths = { 0: 110, 1: 100, 2: 240, 3: 110, 4: 105, 5: 130, 6: 180 };
  s2.rowHeights = { 0: 34 };

  const movHeaders = ['Data', 'SKU', 'Produto (PROCV)', 'Tipo', 'Quantidade', 'Responsável', 'Observação'];
  movHeaders.forEach((h, c) => {
    s2.cells[cellKey(0, c)] = { raw: h, style: { ...headerStyle } };
  });

  const movRows: Array<[string, string, string, number, string, string]> = [
    ['01/12/2026', 'SKU-101', 'Entrada', 20, 'Carlos Silva', 'Reposição mensal NF-4410'],
    ['02/12/2026', 'SKU-103', 'Saída', 4, 'Ana Paula', 'Pedido B2B #891'],
    ['02/12/2026', 'SKU-107', 'Saída', 8, 'Ana Paula', 'Venda e-commerce lote'],
    ['03/12/2026', 'SKU-114', 'Saída', 5, 'Marcos Lima', 'Saída para filial Sul'],
    ['04/12/2026', 'SKU-104', 'Entrada', 6, 'Carlos Silva', 'Compra direta fabricante'],
    ['05/12/2026', 'SKU-102', 'Saída', 6, 'Marcos Lima', 'Pedido corporativo #904'],
  ];

  movRows.forEach((m, idx) => {
    const r = idx + 1;
    const excelRow = r + 1;
    s2.cells[cellKey(r, 0)] = { raw: m[0], style: { horizontalAlign: 'center' } };
    s2.cells[cellKey(r, 1)] = { raw: m[1], style: { horizontalAlign: 'center', bold: true } };
    s2.cells[cellKey(r, 2)] = {
      raw: `=SEERRO(PROCV(B${excelRow};'Estoque Atual'!A2:D15;2;FALSO);"SKU não encontrado")`,
      style: { horizontalAlign: 'left' },
    };
    s2.cells[cellKey(r, 3)] = {
      raw: m[2],
      style: { horizontalAlign: 'center', bold: true },
      validation: { type: 'list', options: ['Entrada', 'Saída', 'Ajuste'] },
    };
    s2.cells[cellKey(r, 4)] = { raw: String(m[3]), style: { horizontalAlign: 'right', numberFormat: 'number', decimals: 0 } };
    s2.cells[cellKey(r, 5)] = { raw: m[4], style: { horizontalAlign: 'left' } };
    s2.cells[cellKey(r, 6)] = { raw: m[5], style: { horizontalAlign: 'left', color: '#475569' } };
  });

  s2.conditionalRules = [
    {
      id: 'cr-m1',
      range: { startRow: 1, startCol: 3, endRow: 20, endCol: 3 },
      type: 'equal',
      value: 'Entrada',
      backgroundColor: '#E0F2FE',
      textColor: '#0369A1',
      bold: true,
    },
    {
      id: 'cr-m2',
      range: { startRow: 1, startCol: 3, endRow: 20, endCol: 3 },
      type: 'equal',
      value: 'Saída',
      backgroundColor: '#FEE2E2',
      textColor: '#B91C1C',
      bold: true,
    },
  ];

  // --- SHEET 3: Resumo por Categoria ---
  const s3 = makeEmptySheet('sheet-resumo', 'Resumo por Categoria', 50, 16);
  s3.tabColor = '#0284C7';
  s3.colWidths = { 0: 160, 1: 120, 2: 140, 3: 170, 4: 130 };
  s3.rowHeights = { 0: 34 };

  const resHeaders = ['Categoria', 'Qtd. SKUs', 'Unidades Totais', 'Valor Total em Estoque', 'Participação %'];
  resHeaders.forEach((h, c) => {
    s3.cells[cellKey(0, c)] = { raw: h, style: { ...headerStyle } };
  });

  categories.forEach((cat, idx) => {
    const r = idx + 1;
    const excelRow = r + 1;
    s3.cells[cellKey(r, 0)] = { raw: cat, style: { bold: true } };
    s3.cells[cellKey(r, 1)] = {
      raw: `=CONT.SE('Estoque Atual'!C2:C15;A${excelRow})`,
      style: { horizontalAlign: 'right', numberFormat: 'number', decimals: 0 },
    };
    s3.cells[cellKey(r, 2)] = {
      raw: `=SOMASE('Estoque Atual'!C2:C15;A${excelRow};'Estoque Atual'!E2:E15)`,
      style: { horizontalAlign: 'right', numberFormat: 'number', decimals: 0 },
    };
    s3.cells[cellKey(r, 3)] = {
      raw: `=SOMASE('Estoque Atual'!C2:C15;A${excelRow};'Estoque Atual'!J2:J15)`,
      style: { horizontalAlign: 'right', numberFormat: 'currency', decimals: 2, bold: true },
    };
    s3.cells[cellKey(r, 4)] = {
      raw: `=D${excelRow}/$D$8`,
      style: { horizontalAlign: 'right', numberFormat: 'percent', decimals: 1 },
    };
  });

  s3.cells[cellKey(7, 0)] = { raw: 'Total Geral', style: { ...totalStyle, horizontalAlign: 'left' } };
  s3.cells[cellKey(7, 1)] = { raw: '=SOMA(B2:B7)', style: { ...totalStyle, horizontalAlign: 'right', numberFormat: 'number', decimals: 0 } };
  s3.cells[cellKey(7, 2)] = { raw: '=SOMA(C2:C7)', style: { ...totalStyle, horizontalAlign: 'right', numberFormat: 'number', decimals: 0 } };
  s3.cells[cellKey(7, 3)] = { raw: '=SOMA(D2:D7)', style: { ...totalStyle, horizontalAlign: 'right', numberFormat: 'currency', decimals: 2 } };
  s3.cells[cellKey(7, 4)] = { raw: '=SOMA(E2:E7)', style: { ...totalStyle, horizontalAlign: 'right', numberFormat: 'percent', decimals: 1 } };

  s3.charts = [
    {
      id: 'chart-resumo-1',
      title: 'Valor em Estoque por Categoria (R$)',
      type: 'column',
      labelRange: 'A2:A7',
      dataRange: 'D2:D7',
      x: 24,
      y: 295,
      width: 540,
      height: 290,
    },
  ];

  return {
    id: 'wb-estoque-default',
    title: 'Controle de Estoque 2026.xlsx',
    activeSheetId: s1.id,
    sheets: [s1, s2, s3],
    themeAccent: 'sky',
    pageSetup: { orientation: 'landscape', margins: 'normal' },
  };
}

export function createFinanceWorkbook(): Workbook {
  const s1 = makeEmptySheet('sheet-fluxo', 'Fluxo de Caixa', 60, 20);
  s1.tabColor = '#0284C7';
  s1.freezePane = { rows: 1, cols: 0 };
  s1.colWidths = { 0: 150, 1: 130, 2: 130, 3: 130, 4: 140 };
  s1.rowHeights = { 0: 34 };

  const headers = ['Mês', 'Receitas', 'Custos Fixos', 'Custos Variáveis', 'Saldo Líquido'];
  headers.forEach((h, c) => {
    s1.cells[cellKey(0, c)] = { raw: h, style: { ...headerStyle } };
  });

  const meses = [
    ['Janeiro', 48500, 14200, 16800],
    ['Fevereiro', 52300, 14200, 17900],
    ['Março', 61000, 14500, 20400],
    ['Abril', 57800, 14500, 18200],
    ['Maio', 66400, 15000, 21500],
    ['Junho', 72100, 15000, 23100],
  ];

  meses.forEach((m, i) => {
    const r = i + 1;
    const er = r + 1;
    s1.cells[cellKey(r, 0)] = { raw: String(m[0]), style: { bold: true } };
    s1.cells[cellKey(r, 1)] = { raw: String(m[1]), style: { numberFormat: 'currency', decimals: 2, horizontalAlign: 'right' } };
    s1.cells[cellKey(r, 2)] = { raw: String(m[2]), style: { numberFormat: 'currency', decimals: 2, horizontalAlign: 'right' } };
    s1.cells[cellKey(r, 3)] = { raw: String(m[3]), style: { numberFormat: 'currency', decimals: 2, horizontalAlign: 'right' } };
    s1.cells[cellKey(r, 4)] = {
      raw: `=B${er}-C${er}-D${er}`,
      style: { numberFormat: 'currency', decimals: 2, horizontalAlign: 'right', bold: true, color: '#0369A1' },
    };
  });

  s1.cells[cellKey(7, 0)] = { raw: 'Total Semestre', style: { bold: true, backgroundColor: '#F0F9FF' } };
  for (let c = 1; c <= 4; c++) {
    const colChar = String.fromCharCode(65 + c);
    s1.cells[cellKey(7, c)] = {
      raw: `=SOMA(${colChar}2:${colChar}7)`,
      style: { bold: true, backgroundColor: '#F0F9FF', numberFormat: 'currency', decimals: 2, horizontalAlign: 'right' },
    };
  }

  s1.charts = [
    {
      id: 'chart-fin-1',
      title: 'Evolução Receitas vs Saldo Líquido',
      type: 'line',
      labelRange: 'A2:A7',
      dataRange: 'B2:B7',
      x: 24,
      y: 280,
      width: 520,
      height: 270,
    },
  ];

  return {
    id: `wb-fin-${Date.now()}`,
    title: 'Fluxo de Caixa 2026.xlsx',
    activeSheetId: s1.id,
    sheets: [s1],
    themeAccent: 'sky',
    pageSetup: { orientation: 'landscape', margins: 'normal' },
  };
}
