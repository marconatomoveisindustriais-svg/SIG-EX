# Logistica.Excel

Planilha inteligente estilo Excel construída com React 19, TypeScript, Vite, Express e integração com Gemini no servidor.

## Principais Recursos

- **Motor de Fórmulas Bilíngue (PT-BR / EN)**: suporte a funções matemáticas, lógicas, estatísticas, texto, data/hora, pesquisa/referência (`PROCV`, `PROCX`, `ÍNDICE`, `CORRESP`) e financeiras (`VP`, `PGTO`, `VF`, `TAXA`, `NPER`, `VPL`, `TIR`).
- **Importação e Exportação XLSX / CSV**: leitura e gravação OpenXML (`.xlsx`) com estilos, mesclagens, validação de dados, formatação condicional e proteção contra fórmulas maliciosas na exportação CSV.
- **Tabela Dinâmica e Gráficos Flutuantes**: criação interativa de gráficos (colunas, barras, linha, área, pizza, rosca) e tabelas dinâmicas atualizáveis.
- **Agente IA no Servidor**: assistente capaz de preencher células, aplicar formatação condicional, criar gráficos, ordenar colunas e criar novas abas com validação estrita e respeito a abas protegidas.
- **Persistência Local Híbrida**: IndexedDB (`ecxell_workbook_db`) com histórico de versões, backup/restauração JSON e espelhamento automático para planilhas de até 2 MB.

## Configuração do Ambiente

1. Instale as dependências:
   ```bash
   npm install
   ```
2. Crie um arquivo `.env` na raiz do projeto (baseado em `.env.example`):
   ```env
   PORT=3000
   GEMINI_API_KEY=sua_chave_aqui
   GEMINI_MODEL=gemini-4-hydrogen
   # Em hospedagem atrás de proxy reverso (ex.: Cloud Run), habilite:
   TRUST_PROXY=1
   ```
   > **Segurança**: `GEMINI_API_KEY` é usada exclusivamente pelo servidor Express (`server.ts`) e nunca é enviada ao navegador. Por padrão o `trust proxy` fica desativado para evitar spoofing de `X-Forwarded-For`; em hospedagem com proxy reverso, defina `TRUST_PROXY=1` para que o rate limit do `/api/ai-agent` isole cada usuário corretamente.

## Scripts Disponíveis

- `npm run dev` — inicia o servidor Express + Vite em modo de desenvolvimento na porta `3000`.
- `npm run build` — gera os arquivos de produção em `dist/`.
- `npm start` — inicia o servidor Express em modo de produção (`NODE_ENV=production tsx server.ts`).
- `npm run lint` — executa a verificação de tipos TypeScript (`tsc --noEmit`).
- `npm test` — executa toda a suíte de testes unitários com `node:test` (`tsx --test tests/*.test.ts`).
