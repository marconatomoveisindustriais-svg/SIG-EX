import 'dotenv/config';
import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import {
  type Content,
  type FunctionDeclaration,
  GoogleGenAI,
  type Part,
  ThinkingLevel,
  Type,
} from '@google/genai';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT) || 3000;
const GEMINI_MODEL = process.env.GEMINI_MODEL || 'gemini-4-hydrogen';

const RATE_LIMIT_WINDOW_MS = 60_000;
const RATE_LIMIT_MAX_REQUESTS = 20;
const rateLimitStore = new Map<string, { count: number; windowStart: number }>();

function checkAiRateLimit(ip: string, now = Date.now()): boolean {
  for (const [key, entry] of rateLimitStore.entries()) {
    if (now - entry.windowStart >= RATE_LIMIT_WINDOW_MS) {
      rateLimitStore.delete(key);
    }
  }
  const current = rateLimitStore.get(ip);
  if (!current || now - current.windowStart >= RATE_LIMIT_WINDOW_MS) {
    rateLimitStore.set(ip, { count: 1, windowStart: now });
    return true;
  }
  if (current.count >= RATE_LIMIT_MAX_REQUESTS) {
    return false;
  }
  current.count += 1;
  return true;
}

interface AgentHistoryItem {
  role: 'user' | 'assistant';
  text: string;
}

interface SheetContextPayload {
  workbookTitle: string;
  activeSheetName: string;
  activeCell: string;
  selection: string;
  tableMarkdown: string;
  otherSheetsSummary: string;
}

type AgentChartAction = {
  title: string;
  chartType: string;
  labelRange: string;
  dataRange: string;
};

type AgentConditionalAction = {
  range: string;
  ruleType: string;
  value: string;
  preset: string;
};

type AgentCellPatchAction = {
  cell: string;
  value: string;
  bold?: boolean;
  numberFormat?: string;
  backgroundColor?: string;
  textColor?: string;
};

type AgentCreateSheetAction = {
  name: string;
  cells: AgentCellPatchAction[];
  chart?: AgentChartAction;
};

interface CollectedActions {
  setCells: AgentCellPatchAction[];
  createCharts: AgentChartAction[];
  conditionalRules: AgentConditionalAction[];
  sortColumn?: {
    column: string;
    direction: 'asc' | 'desc';
  };
  createSheets: AgentCreateSheetAction[];
  selectRange?: string;
}

const setCellsTool: FunctionDeclaration = {
  name: 'set_cells',
  description:
    'Escreve valores, cabeçalhos, fórmulas (iniciadas com =) e estilos em células da planilha ativa.',
  parameters: {
    type: Type.OBJECT,
    properties: {
      cells: {
        type: Type.ARRAY,
        description: 'Lista de células a preencher ou atualizar.',
        items: {
          type: Type.OBJECT,
          properties: {
            cell: { type: Type.STRING, description: 'Endereço A1 da célula, ex: M1, M2, E16.' },
            value: {
              type: Type.STRING,
              description: 'Texto, número ou fórmula iniciada com = (use ; como separador).',
            },
            bold: { type: Type.BOOLEAN, description: 'Se true, aplica negrito.' },
            numberFormat: {
              type: Type.STRING,
              description: 'Formato: general, number, currency, percent, date ou text.',
            },
            backgroundColor: {
              type: Type.STRING,
              description: 'Cor de fundo hex opcional, ex: #E0F2FE para cabeçalho.',
            },
            textColor: {
              type: Type.STRING,
              description: 'Cor de texto hex opcional, ex: #0C4A6E.',
            },
          },
          required: ['cell', 'value'],
        },
      },
    },
    required: ['cells'],
  },
};

const createChartTool: FunctionDeclaration = {
  name: 'create_chart',
  description: 'Cria um gráfico flutuante interativo na planilha ativa a partir de intervalos A1.',
  parameters: {
    type: Type.OBJECT,
    properties: {
      title: { type: Type.STRING, description: 'Título claro do gráfico.' },
      chartType: {
        type: Type.STRING,
        description: 'Tipo do gráfico: column, line, area ou pie.',
      },
      labelRange: {
        type: Type.STRING,
        description: 'Intervalo A1 dos rótulos/categorias, ex: B2:B15 ou A2:A7.',
      },
      dataRange: {
        type: Type.STRING,
        description: 'Intervalo A1 dos valores numéricos, ex: J2:J15 ou D2:D7.',
      },
    },
    required: ['title', 'chartType', 'labelRange', 'dataRange'],
  },
};

const addConditionalRuleTool: FunctionDeclaration = {
  name: 'add_conditional_rule',
  description: 'Aplica formatação condicional a um intervalo A1 para destacar valores.',
  parameters: {
    type: Type.OBJECT,
    properties: {
      range: { type: Type.STRING, description: 'Intervalo A1 alvo, ex: M2:M15.' },
      ruleType: {
        type: Type.STRING,
        description: 'Condição: greaterThan, lessThan, equal, contains ou duplicate.',
      },
      value: { type: Type.STRING, description: 'Valor ou texto de comparação.' },
      preset: {
        type: Type.STRING,
        description: 'Cor de destaque: sky (azul), mint (verde), amber (amarelo), rose (vermelho).',
      },
    },
    required: ['range', 'ruleType', 'value', 'preset'],
  },
};

const sortColumnTool: FunctionDeclaration = {
  name: 'sort_column',
  description: 'Classifica as linhas da tabela ativa com base em uma coluna.',
  parameters: {
    type: Type.OBJECT,
    properties: {
      column: { type: Type.STRING, description: 'Letra da coluna, ex: E ou J.' },
      direction: { type: Type.STRING, description: 'asc (crescente) ou desc (decrescente).' },
    },
    required: ['column', 'direction'],
  },
};

const createSheetTool: FunctionDeclaration = {
  name: 'create_sheet',
  description:
    'Cria uma nova aba/planilha com dados, fórmulas (inclusive referenciando outras abas) e gráfico opcional.',
  parameters: {
    type: Type.OBJECT,
    properties: {
      name: { type: Type.STRING, description: 'Nome da nova aba.' },
      cells: {
        type: Type.ARRAY,
        items: {
          type: Type.OBJECT,
          properties: {
            cell: { type: Type.STRING },
            value: { type: Type.STRING },
            bold: { type: Type.BOOLEAN },
            numberFormat: { type: Type.STRING },
            backgroundColor: { type: Type.STRING },
            textColor: { type: Type.STRING },
          },
          required: ['cell', 'value'],
        },
      },
      chart: {
        type: Type.OBJECT,
        properties: {
          title: { type: Type.STRING },
          chartType: { type: Type.STRING },
          labelRange: { type: Type.STRING },
          dataRange: { type: Type.STRING },
        },
        required: ['title', 'chartType', 'labelRange', 'dataRange'],
      },
    },
    required: ['name', 'cells'],
  },
};

const selectRangeTool: FunctionDeclaration = {
  name: 'select_range',
  description: 'Seleciona e foca um intervalo A1 na planilha ativa para o usuário visualizar.',
  parameters: {
    type: Type.OBJECT,
    properties: {
      range: { type: Type.STRING, description: 'Intervalo A1, ex: M1:M16.' },
    },
    required: ['range'],
  },
};

const ALL_TOOLS = [
  {
    functionDeclarations: [
      setCellsTool,
      createChartTool,
      addConditionalRuleTool,
      sortColumnTool,
      createSheetTool,
      selectRangeTool,
    ],
  },
];

function getGeminiClient() {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error(
      'GEMINI_API_KEY não configurada no servidor. Verifique o painel Settings > Secrets.'
    );
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

async function createServer() {
  const app = express();
  app.use(express.json({ limit: '2mb' }));

  app.post('/api/ai-agent', async (req, res) => {
    try {
      const clientIp = req.ip || req.socket.remoteAddress || 'unknown';
      if (!checkAiRateLimit(clientIp)) {
        res.status(429).json({ error: 'Muitas solicitações. Aguarde um instante.' });
        return;
      }

      if (!process.env.GEMINI_API_KEY) {
        res.status(503).json({ error: 'O Agente IA não está configurado no servidor.' });
        return;
      }

      if (!req.body || typeof req.body !== 'object' || Array.isArray(req.body)) {
        res.status(400).json({ error: 'Corpo da requisição inválido.' });
        return;
      }

      const { message, history = [], sheetContext } = req.body as {
        message?: unknown;
        history?: unknown;
        sheetContext?: unknown;
      };

      if (typeof message !== 'string' || message.trim().length === 0) {
        res.status(400).json({ error: 'Mensagem inválida.' });
        return;
      }
      if (message.length > 16000) {
        res.status(400).json({ error: 'Mensagem excede o tamanho máximo permitido.' });
        return;
      }

      if (!sheetContext || typeof sheetContext !== 'object' || Array.isArray(sheetContext)) {
        res.status(400).json({ error: 'Contexto da planilha inválido.' });
        return;
      }

      if (history !== undefined && !Array.isArray(history)) {
        res.status(400).json({ error: 'Histórico inválido.' });
        return;
      }

      const rawContext = sheetContext as Partial<SheetContextPayload>;
      const safeContext: SheetContextPayload = {
        workbookTitle: String(rawContext.workbookTitle ?? 'Planilha.xlsx').slice(0, 200),
        activeSheetName: String(rawContext.activeSheetName ?? 'Plan1').slice(0, 100),
        activeCell: String(rawContext.activeCell ?? 'A1').slice(0, 32),
        selection: String(rawContext.selection ?? 'A1').slice(0, 64),
        tableMarkdown: String(rawContext.tableMarkdown ?? ''),
        otherSheetsSummary: String(rawContext.otherSheetsSummary ?? ''),
      };

      const safeHistory: AgentHistoryItem[] = Array.isArray(history)
        ? history
            .filter(
              (item): item is AgentHistoryItem =>
                Boolean(item) &&
                typeof item === 'object' &&
                (item as AgentHistoryItem).text !== undefined &&
                typeof (item as AgentHistoryItem).text === 'string' &&
                ((item as AgentHistoryItem).role === 'user' ||
                  (item as AgentHistoryItem).role === 'assistant')
            )
            .slice(-8)
        : [];

      const ai = getGeminiClient();

      const systemInstruction = `Você é o Agente Gemini especialista em planilhas e controle de estoque do Logistica.Excel (compatível com Excel PT-BR).
Você interage com o usuário, analisa dados reais da planilha e EXECUTA ações reais chamando suas ferramentas (set_cells, create_chart, add_conditional_rule, sort_column, create_sheet, select_range).

REGRAS CRÍTICAS:
1. NUNCA diga que criou fórmulas, colunas, gráficos ou formatações sem realmente chamar a ferramenta correspondente! Se o usuário pediu gráfico, CHAME create_chart. Se pediu fórmula/coluna, CHAME set_cells.
2. Sempre que chamar ferramentas, escreva também um texto de resposta claro para o usuário na mesma resposta explicando o que foi analisado e feito.
3. Fórmulas do Logistica.Excel:
   - Sempre comece com '='.
   - Use funções em Português: SOMA, MÉDIA, CONT.NÚM, CONT.VALORES, CONT.SE, SOMASE, SOMASES, MÁXIMO, MÍNIMO, SE, SEERRO, E, OU, PROCV, PROCX, ÍNDICE, CORRESP, ARRED, CONCAT, HOJE.
   - Separe argumentos com ponto e vírgula ';'. Ex: =SE(E2<=G2;G2*2-E2;0) ou =SOMASE(C2:C15;A2;J2:J15).
   - Para números decimais literais dentro de fórmulas, use ponto '.'. Ex: 1.15.
   - Para referenciar outra aba com espaço no nome, use aspas simples: 'Estoque Atual'!A2:D15.
4. Ao criar uma nova coluna calculada (ex: coluna M):
   - Coloque o cabeçalho na linha 1 (M1) com bold: true, backgroundColor: "#E0F2FE", textColor: "#0C4A6E".
   - Preencha todas as linhas de dados (M2..M15, etc.) com a fórmula correspondente e adicione o total na linha de totais se existir.
5. Para perguntas apenas analíticas, responda diretamente com os números reais calculados a partir dos dados da tabela, de forma clara, objetiva e amigável em português.`;

      const contextBlock = `Arquivo: ${safeContext.workbookTitle}
Aba ativa: "${safeContext.activeSheetName}" | Célula ativa: ${safeContext.activeCell} | Seleção atual: ${safeContext.selection}

DADOS DA ABA ATIVA (${safeContext.activeSheetName}):
${safeContext.tableMarkdown || '(Planilha vazia)'}

${safeContext.otherSheetsSummary ? `OUTRAS ABAS DO ARQUIVO:\n${safeContext.otherSheetsSummary}` : ''}`;

      const contents: Content[] = [];
      for (const h of safeHistory) {
        contents.push({
          role: h.role === 'user' ? 'user' : 'model',
          parts: [{ text: h.text }],
        });
      }
      contents.push({
        role: 'user',
        parts: [{ text: `${contextBlock}\n\nSolicitação do usuário:\n${message}` }],
      });

      const collected: CollectedActions = {
        setCells: [],
        createCharts: [],
        conditionalRules: [],
        createSheets: [],
      };
      let finalReply = '';
      const executedDescriptions: string[] = [];

      // Single fast turn (does a 2nd turn if Gemini emitted function calls with zero text)
      for (let round = 0; round < 2; round++) {
        const response = await ai.models.generateContent({
          model: GEMINI_MODEL,
          contents,
          config: {
            systemInstruction,
            tools: ALL_TOOLS,
            thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
          },
        });

        const calls = response.functionCalls;
        const candidateContent = response.candidates?.[0]?.content;
        const textOut = (response.text || '').trim();
        if (textOut) {
          finalReply = finalReply ? `${finalReply}\n${textOut}` : textOut;
        }

        if (!calls || calls.length === 0) {
          break;
        }

        if (candidateContent) {
          contents.push(candidateContent);
        }

        const fnResponseParts: Part[] = [];
        for (const call of calls) {
          const args = (call.args || {}) as Record<string, unknown>;
          let execResult = 'OK';

          if (call.name === 'set_cells' && Array.isArray(args.cells)) {
            const list = args.cells as AgentCellPatchAction[];
            collected.setCells.push(...list);
            execResult = `${list.length} célula(s) atualizada(s) na planilha.`;
          } else if (call.name === 'create_chart') {
            const chartAction: AgentChartAction = {
              title: String(args.title || 'Gráfico'),
              chartType: String(args.chartType || 'column'),
              labelRange: String(args.labelRange || ''),
              dataRange: String(args.dataRange || ''),
            };
            collected.createCharts.push(chartAction);
            execResult = `Gráfico "${chartAction.title}" criado (${chartAction.labelRange} vs ${chartAction.dataRange}).`;
          } else if (call.name === 'add_conditional_rule') {
            const ruleAction: AgentConditionalAction = {
              range: String(args.range || ''),
              ruleType: String(args.ruleType || 'greaterThan'),
              value: String(args.value || ''),
              preset: String(args.preset || 'sky'),
            };
            collected.conditionalRules.push(ruleAction);
            execResult = `Formatação condicional aplicada em ${ruleAction.range}.`;
          } else if (call.name === 'sort_column') {
            collected.sortColumn = {
              column: String(args.column || 'A'),
              direction: args.direction === 'desc' ? 'desc' : 'asc',
            };
            execResult = `Coluna ${collected.sortColumn.column} classificada (${collected.sortColumn.direction}).`;
          } else if (call.name === 'create_sheet') {
            const sheetAction: AgentCreateSheetAction = {
              name: String(args.name || 'Resumo IA'),
              cells: Array.isArray(args.cells) ? (args.cells as AgentCellPatchAction[]) : [],
              chart: args.chart as AgentChartAction | undefined,
            };
            collected.createSheets.push(sheetAction);
            execResult = `Nova aba "${sheetAction.name}" criada com ${sheetAction.cells.length} células.`;
          } else if (call.name === 'select_range') {
            collected.selectRange = String(args.range || '');
            execResult = `Intervalo ${collected.selectRange} selecionado.`;
          }

          executedDescriptions.push(execResult);
          fnResponseParts.push({
            functionResponse: {
              id: call.id,
              name: call.name,
              response: { result: execResult },
            },
          });
        }

        // If Gemini already gave a natural text explanation alongside the tool calls, return immediately!
        if (finalReply) {
          break;
        }

        contents.push({
          role: 'user',
          parts: fnResponseParts,
        });
      }

      if (!finalReply) {
        finalReply =
          executedDescriptions.length > 0
            ? `Pronto! Executei na sua planilha:\n${executedDescriptions.map((d) => `• ${d}`).join('\n')}`
            : 'Pronto! As alterações solicitadas foram aplicadas na sua planilha.';
      }

      res.json({
        reply: finalReply,
        setCells: collected.setCells.length > 0 ? collected.setCells : undefined,
        createCharts: collected.createCharts.length > 0 ? collected.createCharts : undefined,
        conditionalRules:
          collected.conditionalRules.length > 0 ? collected.conditionalRules : undefined,
        sortColumn: collected.sortColumn,
        createSheets: collected.createSheets.length > 0 ? collected.createSheets : undefined,
        selectRange: collected.selectRange,
      });
    } catch (err: unknown) {
      console.error('AI Agent Error:', err);
      res.status(500).json({ error: 'Erro interno ao consultar o Agente Gemini.' });
    }
  });

  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Logistica.Excel server listening on http://0.0.0.0:${PORT}`);
  });
}

createServer();
