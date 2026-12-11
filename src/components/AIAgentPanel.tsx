import React, { useEffect, useRef, useState } from 'react';
import {
  BarChart3,
  Bot,
  FunctionSquare,
  Loader2,
  PackageSearch,
  RotateCcw,
  Send,
  Trash2,
  TrendingUp,
  Undo2,
  X,
} from 'lucide-react';
import { ChartType, NumberFormatType } from '../types/spreadsheet';

export interface AICellPatch {
  cell: string;
  value: string;
  bold?: boolean;
  numberFormat?: NumberFormatType;
  backgroundColor?: string;
  textColor?: string;
}

export interface AIChartSpec {
  title: string;
  chartType: ChartType;
  labelRange: string;
  dataRange: string;
}

export interface AIConditionalSpec {
  range: string;
  ruleType: 'greaterThan' | 'lessThan' | 'equal' | 'contains' | 'duplicate';
  value: string;
  preset: 'sky' | 'mint' | 'amber' | 'rose';
}

export interface AICreateSheetSpec {
  name: string;
  cells: AICellPatch[];
  chart?: AIChartSpec;
}

export interface AIAgentResponse {
  reply: string;
  setCells?: AICellPatch[];
  createChart?: AIChartSpec;
  addConditionalRule?: AIConditionalSpec;
  sortColumn?: { column: string; direction: 'asc' | 'desc' };
  createSheet?: AICreateSheetSpec;
  selectRange?: string;
}

export interface ChatMessage {
  id: string;
  role: 'user' | 'assistant';
  text: string;
  appliedSummary?: string[];
  error?: boolean;
  retryPrompt?: string;
}

interface AIAgentPanelProps {
  activeSheetName: string;
  activeCellAddr: string;
  selectionAddr: string;
  onClose: () => void;
  onUndoLast: () => void;
  canUndo: boolean;
  buildSheetContext: () => unknown;
  onApplyAgentActions: (resp: AIAgentResponse) => string[];
}

const QUICK_PROMPTS = [
  {
    label: 'Analisar dados',
    prompt: 'Analise os dados desta planilha, calcule os totais principais e destaque pontos de atenção.',
    icon: <PackageSearch className="h-3.5 w-3.5 text-sky-600" />,
  },
  {
    label: 'Criar fórmula',
    prompt: 'Crie uma nova coluna calculada útil ao lado dos dados usando fórmulas em português e preencha todas as linhas.',
    icon: <FunctionSquare className="h-3.5 w-3.5 text-sky-600" />,
  },
  {
    label: 'Gerar gráfico',
    prompt: 'Crie um gráfico de colunas comparando os principais valores desta planilha.',
    icon: <BarChart3 className="h-3.5 w-3.5 text-sky-600" />,
  },
  {
    label: 'Sugerir reposição',
    prompt: 'Crie uma coluna "Qtd. Sugerida Compra" com fórmula SE para repor itens abaixo do ponto de pedido e aplique formatação condicional.',
    icon: <TrendingUp className="h-3.5 w-3.5 text-sky-600" />,
  },
];

const WELCOME_MSG: ChatMessage = {
  id: 'welcome',
  role: 'assistant',
  text: 'Olá! Sou o Agente Gemini do Logistica.Excel. Posso analisar sua planilha, escrever fórmulas em português, ordenar dados, criar novas abas e inserir gráficos. O que deseja fazer?',
};

function renderFormattedText(text: string): React.ReactNode {
  const lines = text.split('\n');
  return lines.map((line, lineIdx) => {
    const parts = line.split(/(\*\*[^*]+\*\*|`[^`]+`)/g);
    return (
      <React.Fragment key={lineIdx}>
        {parts.map((part, pIdx) => {
          if (part.startsWith('**') && part.endsWith('**')) {
            return (
              <strong key={pIdx} className="font-semibold text-slate-900">
                {part.slice(2, -2)}
              </strong>
            );
          }
          if (part.startsWith('`') && part.endsWith('`')) {
            return (
              <code
                key={pIdx}
                className="font-mono-grid rounded bg-sky-100/80 px-1 py-0.5 text-[11px] text-sky-900"
              >
                {part.slice(1, -1)}
              </code>
            );
          }
          return <React.Fragment key={pIdx}>{part}</React.Fragment>;
        })}
        {lineIdx < lines.length - 1 && <br />}
      </React.Fragment>
    );
  });
}

export const AIAgentPanel: React.FC<AIAgentPanelProps> = ({
  activeSheetName,
  activeCellAddr,
  selectionAddr,
  onClose,
  onUndoLast,
  canUndo,
  buildSheetContext,
  onApplyAgentActions,
}) => {
  const [messages, setMessages] = useState<ChatMessage[]>([WELCOME_MSG]);
  const [input, setInput] = useState('');
  const [loading, setLoading] = useState(false);
  const bottomRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    bottomRef.current?.scrollIntoView({ behavior: 'smooth' });
  }, [messages, loading]);

  const sendMessage = async (promptText: string) => {
    const trimmed = promptText.trim();
    if (!trimmed || loading) return;

    const userMsg: ChatMessage = {
      id: `u-${Date.now()}`,
      role: 'user',
      text: trimmed,
    };

    setMessages((prev) => [...prev, userMsg]);
    setInput('');
    setLoading(true);

    try {
      const sheetContext = buildSheetContext();
      const historyPayload = messages
        .filter((m) => !m.error && m.id !== 'welcome')
        .map((m) => ({ role: m.role, text: m.text }));

      const res = await fetch('/api/ai-agent', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          message: trimmed,
          history: historyPayload,
          sheetContext,
        }),
      });

      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || 'Falha ao processar solicitação no Gemini.');
      }

      const agentResp = data as AIAgentResponse;
      const appliedSummary = onApplyAgentActions(agentResp);

      setMessages((prev) => [
        ...prev,
        {
          id: `a-${Date.now()}`,
          role: 'assistant',
          text: agentResp.reply || 'Concluído.',
          appliedSummary,
        },
      ]);
    } catch (err: unknown) {
      const errMsg = err instanceof Error ? err.message : 'Erro de comunicação com o Gemini.';
      setMessages((prev) => [
        ...prev,
        {
          id: `e-${Date.now()}`,
          role: 'assistant',
          text: errMsg,
          error: true,
          retryPrompt: trimmed,
        },
      ]);
    } finally {
      setLoading(false);
    }
  };

  return (
    <aside className="no-print flex h-full w-96 shrink-0 flex-col border-l border-sky-200 bg-white shadow-xl">
      {/* Header */}
      <div className="flex items-center justify-between border-b border-sky-100 bg-[#F0F7FF] px-4 py-3">
        <div className="flex items-center gap-2.5 min-w-0">
          <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-sky-600 text-white">
            <Bot className="h-4 w-4" strokeWidth={1.75} />
          </div>
          <div className="min-w-0">
            <h2 className="truncate text-xs font-bold text-sky-950">Agente Gemini</h2>
            <p className="truncate text-[11px] text-slate-500">
              {activeSheetName} · {selectionAddr || activeCellAddr}
            </p>
          </div>
        </div>

        <div className="flex items-center gap-0.5">
          {canUndo && (
            <button
              type="button"
              onClick={onUndoLast}
              title="Desfazer última ação"
              className="rounded-md p-1.5 text-slate-500 transition-colors hover:bg-sky-100 hover:text-sky-800"
            >
              <Undo2 className="h-3.5 w-3.5" />
            </button>
          )}
          <button
            type="button"
            onClick={() => setMessages([WELCOME_MSG])}
            title="Limpar conversa"
            className="rounded-md p-1.5 text-slate-500 transition-colors hover:bg-sky-100 hover:text-sky-800"
          >
            <Trash2 className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            onClick={onClose}
            title="Fechar Agente Gemini"
            className="rounded-md p-1.5 text-slate-500 transition-colors hover:bg-sky-100 hover:text-slate-800"
          >
            <X className="h-4 w-4" />
          </button>
        </div>
      </div>

      {/* Quick Prompts */}
      <div className="border-b border-slate-100 bg-slate-50/70 px-3 py-2.5">
        <p className="mb-1.5 text-[10px] font-semibold text-slate-500">Ações rápidas</p>
        <div className="grid grid-cols-2 gap-1.5">
          {QUICK_PROMPTS.map((qp) => (
            <button
              key={qp.label}
              type="button"
              disabled={loading}
              onClick={() => sendMessage(qp.prompt)}
              className="flex items-center gap-1.5 rounded-lg border border-sky-200/80 bg-white px-2.5 py-1.5 text-left text-[11px] font-medium text-slate-700 transition-colors hover:border-sky-400 hover:bg-sky-50 hover:text-sky-900 disabled:opacity-50"
            >
              <span className="shrink-0">{qp.icon}</span>
              <span className="truncate">{qp.label}</span>
            </button>
          ))}
        </div>
      </div>

      {/* Chat Thread */}
      <div className="sheet-scroll flex-1 space-y-3 overflow-y-auto p-4">
        {messages.map((msg) => (
          <div
            key={msg.id}
            className={`flex flex-col ${msg.role === 'user' ? 'items-end' : 'items-start'}`}
          >
            <div
              className={`max-w-[92%] rounded-xl px-3.5 py-2.5 text-xs leading-relaxed ${
                msg.role === 'user'
                  ? 'bg-sky-600 text-white'
                  : msg.error
                  ? 'border border-rose-200 bg-rose-50 text-rose-800'
                  : 'border border-sky-100 bg-[#F4F9FF] text-slate-800'
              }`}
            >
              <div>{msg.role === 'user' ? msg.text : renderFormattedText(msg.text)}</div>

              {msg.error && msg.retryPrompt && (
                <button
                  type="button"
                  onClick={() => sendMessage(msg.retryPrompt!)}
                  className="mt-2 inline-flex items-center gap-1 rounded-md bg-rose-100 px-2 py-1 text-[11px] font-semibold text-rose-800 hover:bg-rose-200"
                >
                  <RotateCcw className="h-3 w-3" /> Tentar novamente
                </button>
              )}

              {msg.appliedSummary && msg.appliedSummary.length > 0 && (
                <div className="mt-2.5 border-t border-sky-200/70 pt-2">
                  <p className="mb-1 text-[10px] font-semibold text-sky-800">
                    Executado na planilha:
                  </p>
                  <ul className="space-y-0.5 text-[11px] text-sky-900">
                    {msg.appliedSummary.map((item, idx) => (
                      <li key={idx}>• {item}</li>
                    ))}
                  </ul>
                </div>
              )}
            </div>
          </div>
        ))}

        {loading && (
          <div className="flex items-start">
            <div className="flex items-center gap-2 rounded-xl border border-sky-100 bg-[#F4F9FF] px-3.5 py-2.5 text-xs text-sky-800">
              <Loader2 className="h-3.5 w-3.5 animate-spin text-sky-600" />
              <span>Gemini analisando e executando...</span>
            </div>
          </div>
        )}
        <div ref={bottomRef} />
      </div>

      {/* Input Bar */}
      <form
        onSubmit={(e) => {
          e.preventDefault();
          sendMessage(input);
        }}
        className="border-t border-sky-100 bg-white p-3"
      >
        <div className="flex items-center gap-2 rounded-xl border border-sky-200 bg-[#F8FBFF] px-3 py-1.5 focus-within:border-sky-400 focus-within:bg-white">
          <input
            type="text"
            value={input}
            onChange={(e) => setInput(e.target.value)}
            placeholder="Converse com o Gemini sobre sua planilha..."
            disabled={loading}
            className="flex-1 bg-transparent py-1 text-xs text-slate-800 outline-none placeholder:text-slate-400"
          />
          <button
            type="submit"
            disabled={!input.trim() || loading}
            title="Enviar"
            className="flex h-7 w-7 shrink-0 items-center justify-center rounded-lg bg-sky-600 text-white transition-colors hover:bg-sky-700 disabled:bg-slate-200 disabled:text-slate-400"
          >
            <Send className="h-3.5 w-3.5" />
          </button>
        </div>
      </form>
    </aside>
  );
};
