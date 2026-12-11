import test from 'node:test';
import assert from 'node:assert/strict';
import { evaluateWorkbook } from '../src/engine/formulaEngine.ts';
import { createInventoryWorkbook } from '../src/data/templates.ts';
import { Sheet, Workbook } from '../src/types/spreadsheet.ts';
import { cellKey } from '../src/utils/cellCoords.ts';

function makeWb(cells: Record<string, string>, extraSheets: Sheet[] = []): Workbook {
  const s1: Sheet = {
    id: 's1',
    name: 'Plan1',
    rowCount: 40,
    colCount: 15,
    cells: Object.fromEntries(
      Object.entries(cells).map(([k, raw]) => [k, { raw }])
    ),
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
    id: 'wb-test',
    title: 'Teste.xlsx',
    activeSheetId: 's1',
    sheets: [s1, ...extraSheets],
    themeAccent: 'sky',
    pageSetup: { orientation: 'landscape', margins: 'normal' },
  };
}

function evalSingle(formula: string, extraCells: Record<string, string> = {}) {
  const wb = makeWb({ ...extraCells, [cellKey(0, 10)]: formula }); // K1
  const res = evaluateWorkbook(wb);
  return res.s1[cellKey(0, 10)];
}

test('Matemáticas: básicas, arredondamentos, MOD, POTÊNCIA, RAIZ e vírgula decimal PT-BR', () => {
  const wb = makeWb({
    [cellKey(0, 0)]: '10',
    [cellKey(1, 0)]: '20',
    [cellKey(2, 0)]: '30',
    [cellKey(0, 1)]: '=SOMA(A1:A3)',
    [cellKey(1, 1)]: '=SOMAQUAD(A1:A3)',
    [cellKey(2, 1)]: '=MÉDIA(A1:A3)',
    [cellKey(3, 1)]: '=MED(A1:A3)',
    [cellKey(4, 1)]: '=MÁXIMO(A1:A3)',
    [cellKey(5, 1)]: '=MÍNIMO(A1:A3)',
    [cellKey(6, 1)]: '=ABS(-42,5)',
    [cellKey(7, 1)]: '=ARRED(12,345;2)',
    [cellKey(8, 1)]: '=ARREDONDAR.PARA.CIMA(12,31;1)',
    [cellKey(9, 1)]: '=ARREDONDAR.PARA.BAIXO(12,39;1)',
    [cellKey(10, 1)]: '=INT(-3,2)',
    [cellKey(11, 1)]: '=TRUNCAR(-3,89;1)',
    [cellKey(12, 1)]: '=MOD(-3;2)',
    [cellKey(13, 1)]: '=POTÊNCIA(2;10)',
    [cellKey(14, 1)]: '=RAIZ(144)',
  });

  const ev = evaluateWorkbook(wb).s1;
  assert.equal(ev[cellKey(0, 1)].value, 60);
  assert.equal(ev[cellKey(1, 1)].value, 1400);
  assert.equal(ev[cellKey(2, 1)].value, 20);
  assert.equal(ev[cellKey(3, 1)].value, 20);
  assert.equal(ev[cellKey(4, 1)].value, 30);
  assert.equal(ev[cellKey(5, 1)].value, 10);
  assert.equal(ev[cellKey(6, 1)].value, 42.5);
  assert.equal(ev[cellKey(7, 1)].value, 12.35);
  assert.equal(ev[cellKey(8, 1)].value, 12.4);
  assert.equal(ev[cellKey(9, 1)].value, 12.3);
  assert.equal(ev[cellKey(10, 1)].value, -4);
  assert.equal(ev[cellKey(11, 1)].value, -3.8);
  assert.equal(ev[cellKey(12, 1)].value, 1); // Excel MOD(-3, 2) = 1
  assert.equal(ev[cellKey(13, 1)].value, 1024);
  assert.equal(ev[cellKey(14, 1)].value, 12);

  // Erros matemáticos
  assert.equal(evalSingle('=RAIZ(-4)').error, '#NUM!');
  assert.equal(evalSingle('=10/0').error, '#DIV/0!');
  assert.equal(evalSingle('=MOD(10;0)').error, '#DIV/0!');
});

test('Lógicas: SE, SES (lazy), SEERRO, E, OU, NÃO, XOR, VERDADEIRO, FALSO', () => {
  assert.equal(evalSingle('=SE(10>5;"Maior";"Menor")').value, 'Maior');
  // SES não deve falhar com #DIV/0! no ramo não escolhido
  assert.equal(evalSingle('=SES(1=1;"OK";1=0;10/0)').value, 'OK');
  assert.equal(evalSingle('=SES(1=2;"A";2=2;"B")').value, 'B');
  assert.equal(evalSingle('=SES(1=2;"A")').error, '#N/D');
  assert.equal(evalSingle('=SEERRO(10/0;"Tratado")').value, 'Tratado');
  assert.equal(evalSingle('=E(VERDADEIRO;10>2)').value, true);
  assert.equal(evalSingle('=OU(FALSO;10>2)').value, true);
  assert.equal(evalSingle('=NÃO(FALSO)').value, true);
  assert.equal(evalSingle('=XOR(VERDADEIRO;FALSO;FALSO)').value, true);
  assert.equal(evalSingle('=XOR(VERDADEIRO;VERDADEIRO)').value, false);
});

test('Estatísticas: CONT.NÚM, CONTAR, CONT.VALORES, CONTAR.VAZIO, CONT.SE, CONT.SES, SOMASE, SOMASES, MÉDIASE, MÉDIASES, MAIOR, MENOR', () => {
  const wb = makeWb({
    [cellKey(0, 0)]: 'Periféricos',
    [cellKey(1, 0)]: 'Periféricos',
    [cellKey(2, 0)]: 'Monitores',
    [cellKey(3, 0)]: 'Áudio',
    [cellKey(0, 1)]: 'Normal',
    [cellKey(1, 1)]: 'Crítico',
    [cellKey(2, 1)]: 'Normal',
    [cellKey(3, 1)]: 'Normal',
    [cellKey(0, 2)]: '10',
    [cellKey(1, 2)]: '20',
    [cellKey(2, 2)]: '30',
    [cellKey(3, 2)]: '', // vazio
    [cellKey(0, 4)]: '=CONT.NÚM(C1:C4)',
    [cellKey(1, 4)]: '=CONTAR(C1:C4)',
    [cellKey(2, 4)]: '=CONT.VALORES(C1:C4)',
    [cellKey(3, 4)]: '=CONTAR.VAZIO(C1:C4)',
    [cellKey(4, 4)]: '=CONT.SE(A1:A4;"Periféricos")',
    [cellKey(5, 4)]: '=CONT.SES(A1:A4;"Periféricos";B1:B4;"Normal")',
    [cellKey(6, 4)]: '=SOMASE(A1:A4;"Periféricos";C1:C4)',
    [cellKey(7, 4)]: '=SOMASES(C1:C4;A1:A4;"Periféricos";B1:B4;"Crítico")',
    [cellKey(8, 4)]: '=MÉDIASE(B1:B4;"Normal";C1:C4)',
    [cellKey(9, 4)]: '=MÉDIASES(C1:C4;A1:A4;"Periféricos";B1:B4;"Normal")',
    [cellKey(10, 4)]: '=MAIOR(C1:C4;2)',
    [cellKey(11, 4)]: '=MENOR(C1:C4;1)',
  });
  const ev = evaluateWorkbook(wb).s1;
  assert.equal(ev[cellKey(0, 4)].value, 3);
  assert.equal(ev[cellKey(1, 4)].value, 3);
  assert.equal(ev[cellKey(2, 4)].value, 3);
  assert.equal(ev[cellKey(3, 4)].value, 1);
  assert.equal(ev[cellKey(4, 4)].value, 2);
  assert.equal(ev[cellKey(5, 4)].value, 1);
  assert.equal(ev[cellKey(6, 4)].value, 30);
  assert.equal(ev[cellKey(7, 4)].value, 20);
  assert.equal(ev[cellKey(8, 4)].value, 20); // (10 + 30) / 2
  assert.equal(ev[cellKey(9, 4)].value, 10);
  assert.equal(ev[cellKey(10, 4)].value, 20);
  assert.equal(ev[cellKey(11, 4)].value, 10);
});

test('Pesquisa e Referência entre Abas: PROCV, PROCH, PROCX, ÍNDICE, CORRESP, CORRESPX, ESCOLHER', () => {
  const s2: Sheet = {
    id: 's2',
    name: 'Tabela Preços',
    rowCount: 20,
    colCount: 10,
    cells: {
      [cellKey(0, 0)]: { raw: 'SKU' },
      [cellKey(0, 1)]: { raw: 'Produto' },
      [cellKey(0, 2)]: { raw: 'Preço' },
      [cellKey(1, 0)]: { raw: 'SKU-101' },
      [cellKey(1, 1)]: { raw: 'Teclado' },
      [cellKey(1, 2)]: { raw: '250' },
      [cellKey(2, 0)]: { raw: 'SKU-102' },
      [cellKey(2, 1)]: { raw: 'Mouse' },
      [cellKey(2, 2)]: { raw: '120' },
      [cellKey(3, 0)]: { raw: 'SKU-103' },
      [cellKey(3, 1)]: { raw: 'Monitor' },
      [cellKey(3, 2)]: { raw: '1500' },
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
  };

  const wb = makeWb(
    {
      [cellKey(0, 0)]: '0',
      [cellKey(0, 1)]: 'Bronze',
      [cellKey(1, 0)]: '100',
      [cellKey(1, 1)]: 'Prata',
      [cellKey(2, 0)]: '500',
      [cellKey(2, 1)]: 'Ouro',
      [cellKey(0, 3)]: "=PROCV(\"SKU-102\";'Tabela Preços'!A2:C4;3;FALSO)",
      [cellKey(1, 3)]: "=PROCH(\"Produto\";'Tabela Preços'!A1:C4;4;FALSO)",
      [cellKey(2, 3)]: "=PROCX(\"SKU-103\";'Tabela Preços'!A2:A4;'Tabela Preços'!B2:B4;\"Não achou\")",
      [cellKey(3, 3)]: "=ÍNDICE('Tabela Preços'!B2:B4;CORRESP(\"SKU-101\";'Tabela Preços'!A2:A4;0))",
      [cellKey(4, 3)]: '=PROCV(250;A1:B3;2;VERDADEIRO)', // busca aproximada
      [cellKey(5, 3)]: '=CORRESP(250;A1:A3;1)', // maior <= 250 é posição 2 (100)
      [cellKey(6, 3)]: "=CORRESPX(\"SKU-103\";'Tabela Preços'!A2:A4;0)",
      [cellKey(7, 3)]: '=ESCOLHER(2;"Um";"Dois";"Três")',
    },
    [s2]
  );

  const ev = evaluateWorkbook(wb).s1;
  assert.equal(ev[cellKey(0, 3)].value, 120);
  assert.equal(ev[cellKey(1, 3)].value, 'Monitor');
  assert.equal(ev[cellKey(2, 3)].value, 'Monitor');
  assert.equal(ev[cellKey(3, 3)].value, 'Teclado');
  assert.equal(ev[cellKey(4, 3)].value, 'Prata');
  assert.equal(ev[cellKey(5, 3)].value, 2);
  assert.equal(ev[cellKey(6, 3)].value, 3);
  assert.equal(ev[cellKey(7, 3)].value, 'Dois');
});

test('Texto: CONCAT, CONCATENAR, TEXTO, ESQUERDA, DIREITA, EXT.TEXTO, NÚM.CARACT, ARRUMAR, MAIÚSCULA, MINÚSCULA, PRI.MAIÚSCULA, SUBSTITUIR, LOCALIZAR', () => {
  assert.equal(evalSingle('=CONCAT("SKU";"-";101)').value, 'SKU-101');
  assert.equal(evalSingle('=CONCATENAR("Olá ";"Mundo")').value, 'Olá Mundo');
  assert.equal(evalSingle('=ESQUERDA("ECXELL";2)').value, 'EC');
  assert.equal(evalSingle('=DIREITA("ECXELL";4)').value, 'XELL');
  assert.equal(evalSingle('=EXT.TEXTO("ECXELL-PRO";8;3)').value, 'PRO');
  assert.equal(evalSingle('=NÚM.CARACT("ECXELL")').value, 6);
  assert.equal(evalSingle('=ARRUMAR("  muito   espaço  ")').value, 'muito espaço');
  assert.equal(evalSingle('=MAIÚSCULA("ação")').value, 'AÇÃO');
  assert.equal(evalSingle('=MINÚSCULA("AÇÃO")').value, 'ação');
  assert.equal(evalSingle('=PRI.MAIÚSCULA("ação de joão")').value, 'Ação De João');
  assert.equal(evalSingle('=SUBSTITUIR("a-b-c";"-";"/";2)').value, 'a-b/c');
  assert.equal(evalSingle('=LOCALIZAR("X";"ECXELL")').value, 3);
  assert.equal(evalSingle('=TEXTO(0,255;"0,0%")').value, '25,5%');
});

test('Datas e Horas: DATA, DIA, MÊS, ANO, DIAS, DIATRABALHO, FIMMÊS, HORA, MINUTO, SEGUNDO, HOJE, AGORA', () => {
  const wb = makeWb({
    [cellKey(0, 0)]: '=DATA(2026;2;10)', // terça-feira 10/02/2026
    [cellKey(0, 1)]: '=DIA(A1)',
    [cellKey(0, 2)]: '=MÊS(A1)',
    [cellKey(0, 3)]: '=ANO(A1)',
    [cellKey(0, 4)]: '=DIAS(DATA(2026;2;20);A1)',
    [cellKey(0, 5)]: '=DIA(FIMMÊS(A1;0))', // 2026 não é bissexto -> 28
    [cellKey(0, 6)]: '=DIA(DIATRABALHO(DATA(2026;2;13);1))', // sexta 13/02 + 1 dia útil = segunda 16/02
    [cellKey(1, 0)]: '05/12/2026 14:35:09',
    [cellKey(1, 1)]: '=HORA(A2)',
    [cellKey(1, 2)]: '=MINUTO(A2)',
    [cellKey(1, 3)]: '=SEGUNDO(A2)',
    [cellKey(2, 0)]: '=HOJE()',
    [cellKey(2, 1)]: '=AGORA()',
  });
  const ev = evaluateWorkbook(wb).s1;
  assert.equal(ev[cellKey(0, 1)].value, 10);
  assert.equal(ev[cellKey(0, 2)].value, 2);
  assert.equal(ev[cellKey(0, 3)].value, 2026);
  assert.equal(ev[cellKey(0, 4)].value, 10);
  assert.equal(ev[cellKey(0, 5)].value, 28);
  assert.equal(ev[cellKey(0, 6)].value, 16);
  assert.equal(ev[cellKey(1, 1)].value, 14);
  assert.equal(ev[cellKey(1, 2)].value, 35);
  assert.equal(ev[cellKey(1, 3)].value, 9);
  assert.equal(typeof ev[cellKey(2, 0)].value, 'number');
  assert.equal(typeof ev[cellKey(2, 1)].value, 'number');
});

test('Financeiras (valores de referência Excel): VP, PGTO, VF, TAXA, NPER, VPL, TIR', () => {
  // VP(taxa; nper; pgto; [vf]; [tipo])
  // Caso 1: Excel =PV(0.01, 24, -500) -> 10621.6936288...
  const vp1 = evalSingle('=VP(0,01;24;-500)').value as number;
  assert.ok(Math.abs(vp1 - 10621.693629) < 1e-5, `vp1=${vp1}`);

  // Caso 2: VP com Valor Futuro diferente de zero (bug antigo!)
  // Excel =PV(0.05, 10, 0, -1000) -> 1000 / 1.05^10 = 613.9132535
  const vpFv = evalSingle('=VP(0,05;10;0;-1000)').value as number;
  assert.ok(Math.abs(vpFv - 613.9132535) < 1e-4, `vpFv=${vpFv}`);

  // Caso 3: VP com pagamento e valor futuro e tipo=1 (início do período)
  // Excel =PV(0.01, 12, -1000, -5000, 1) -> 15805.002975...
  const vpType1 = evalSingle('=VP(0,01;12;-1000;-5000;1)').value as number;
  const expectedType1 = (5000 + 1000 * 1.01 * ((Math.pow(1.01, 12) - 1) / 0.01)) / Math.pow(1.01, 12);
  assert.ok(Math.abs(vpType1 - expectedType1) < 1e-6, `vpType1=${vpType1}`);

  // Caso 4: VP com taxa zero
  assert.equal(evalSingle('=VP(0;10;-100;-500)').value, 1500);

  // Caso 5: VP com taxa <= -1 retorna #NUM!
  assert.equal(evalSingle('=VP(-1;10;-100)').error, '#NUM!');

  // Caso 6: VP com nper negativo (desconto reverso)
  const vpNegNper = evalSingle('=VP(0,05;-2;0;-100)').value as number;
  assert.ok(Math.abs(vpNegNper - 110.25) < 1e-6, `vpNegNper=${vpNegNper}`);

  // PGTO: Excel =PMT(0.015, 12, -5000) -> 458.399964...
  const pgto = evalSingle('=PGTO(0,015;12;-5000)').value as number;
  assert.ok(Math.abs(pgto - 458.399964) < 1e-4, `pgto=${pgto}`);

  // VF: Excel =FV(0.01, 12, -1000, -5000) -> 18316.62819...
  const vf = evalSingle('=VF(0,01;12;-1000;-5000)').value as number;
  assert.ok(Math.abs(vf - 18316.62819) < 1e-3, `vf=${vf}`);

  // NPER: Excel =NPER(0.01, -500, 5000) -> 10.588635...
  const nper = evalSingle('=NPER(0,01;-500;5000)').value as number;
  assert.ok(Math.abs(nper - 10.588635) < 1e-4, `nper=${nper}`);

  // TAXA: Excel =RATE(12, -458.399964, 5000) -> 0.015
  const taxa = evalSingle('=TAXA(12;-458,399964;5000)').value as number;
  assert.ok(Math.abs(taxa - 0.015) < 1e-5, `taxa=${taxa}`);

  // VPL e TIR
  const wbCash = makeWb({
    [cellKey(0, 0)]: '-1000',
    [cellKey(1, 0)]: '300',
    [cellKey(2, 0)]: '420',
    [cellKey(3, 0)]: '680',
    [cellKey(0, 1)]: '=VPL(0,1;A2:A4)',
    [cellKey(1, 1)]: '=TIR(A1:A4)',
  });
  const evCash = evaluateWorkbook(wbCash).s1;
  // VPL(10%, 300, 420, 680) = 300/1.1 + 420/1.21 + 680/1.331 = 1130.728775
  assert.ok(Math.abs((evCash[cellKey(0, 1)].value as number) - 1130.728775) < 1e-3);
  // TIR([-1000, 300, 420, 680]) = 16.34056%
  assert.ok(Math.abs((evCash[cellKey(1, 1)].value as number) - 0.1634056) < 1e-4);
});

test('Referências circulares e comparação com célula vazia', () => {
  const wb = makeWb({
    [cellKey(0, 0)]: '=B1+1',
    [cellKey(0, 1)]: '=A1+1',
    [cellKey(1, 0)]: '', // vazia
    [cellKey(1, 1)]: '=SE(A2=0;"Vazia=0";"Diferente")',
    [cellKey(1, 2)]: '=SE(A2="";"Vazia=Texto";"Diferente")',
  });
  const ev = evaluateWorkbook(wb).s1;
  assert.equal(ev[cellKey(0, 0)].error, '#CIRC!');
  assert.equal(ev[cellKey(0, 1)].error, '#CIRC!');
  assert.equal(ev[cellKey(1, 1)].value, 'Vazia=0');
  assert.equal(ev[cellKey(1, 2)].value, 'Vazia=Texto');
});

test('Regressão: template Controle de Estoque calcula sem erros', () => {
  const wb = createInventoryWorkbook();
  const ev = evaluateWorkbook(wb);
  for (const sheet of wb.sheets) {
    for (const [k, cellEv] of Object.entries(ev[sheet.id])) {
      assert.equal(cellEv.error, undefined, `Erro inesperado em ${sheet.name} (${k}): ${cellEv.error}`);
    }
  }
});

test('Cadeia profunda de 20.000 células dependentes calcula sem estourar a pilha', () => {
  const cells: Record<string, string> = {};
  // Inserção em ordem reversa garante que a avaliação natural dependa do pré-passo iterativo
  for (let row = 19999; row >= 1; row--) {
    cells[cellKey(row, 0)] = `=A${row}+1`;
  }
  cells[cellKey(0, 0)] = '1';

  const wb = makeWb(cells);
  const ev = evaluateWorkbook(wb).s1;
  assert.equal(ev[cellKey(0, 0)].value, 1);
  assert.equal(ev[cellKey(19999, 0)].value, 20000);
  assert.equal(ev[cellKey(19999, 0)].error, undefined);
});
