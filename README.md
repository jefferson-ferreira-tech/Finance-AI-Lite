&lt;div align=&quot;center&quot;&gt;

&lt;img src=&quot;https://img.shields.io/badge/Google%20Apps%20Script-V8-4285F4?style=for-the-badge&amp;logo=google&amp;logoColor=white&quot;/&gt;
&lt;img src=&quot;https://img.shields.io/badge/Google%20Sheets-Database%20%26%20BI-0F9D58?style=for-the-badge&amp;logo=googlesheets&amp;logoColor=white&quot;/&gt;
&lt;img src=&quot;https://img.shields.io/badge/Gemini%20API-3.5%20Flash%20Lite-8E75B2?style=for-the-badge&amp;logo=googlegemini&amp;logoColor=white&quot;/&gt;
&lt;img src=&quot;https://img.shields.io/badge/Telegram%20Bot-Webhook-26A5E4?style=for-the-badge&amp;logo=telegram&amp;logoColor=white&quot;/&gt;
&lt;img src=&quot;https://img.shields.io/badge/Version-1.2.7-6A1B9A?style=for-the-badge&quot;/&gt;

<br/><br/>

# Finance AI Lite

**Assistente financeiro pessoal inteligente com IA conversacional e motor determinístico no Google Sheets**

*Interpret. Calculate. Act.*

&lt;/div&gt;

---

🧠 O Problema

No controle financeiro pessoal tradicional, manter planilhas atualizadas esbarra em atritos diários:

| Problema | Impacto |
|---|---|
| Lançamento manual em várias colunas | Abandono rápido do controle financeiro |
| Cálculo complexo de fechamento de fatura e parcelas | Falta de visibilidade sobre o limite comprometido |
| Esquecimento de assinaturas e recorrências | Gastos invisíveis e estouro de orçamento |
| Alucinações de LLMs em cálculos matemáticos | Risco de corrupção de saldos e relatórios imprecisos |

Planilhas manuais exigem disciplina excessiva, enquanto assistentes puramente baseados em IA não são confiáveis para matemática contábil.

---

🚀 A Solução

O **Finance AI Lite** combina o melhor dos dois mundos sob uma regra arquitetural estrita: **a IA interpreta a linguagem natural e extrai dados estruturados; o motor determinístico em Google Apps Script valida, calcula e persiste todas as movimentações**.

- Registro de despesas, receitas, transferências e estornos em linguagem natural (via Web App, Sidebar ou **Bot do Telegram**)
- Captura multimodal no Telegram com suporte a **texto, áudio e fotos de comprovantes**
- Controle preciso de cartões de crédito, fechamento de faturas e parcelamentos em centavos
- Automação de assinaturas e recorrências mensais com gatilhos diários
- Painel executivo dinâmico (`Dashboard v2`) com filtros interativos e gráficos nativos
- Motor de insights determinísticos que detecta anomalias e prioriza ações financeiras

Tudo armazenado diretamente na sua própria planilha Google, com total privacidade e controle.

---

⚙️ Como Funciona

```text
Chat (Sidebar / Web App / Telegram Bot) -> Roteamento (Intent) -> Extração JSON (Gemini) -> Motor Determinístico -> Google Sheets -> Dashboard v2
```

### Arquitetura em Duas Etapas (`v1.2.2+`)

Para eliminar truncamentos por limite de tokens (`MAX_TOKENS`) e reduzir a latência, o pipeline de interpretação foi dividido:

1. **Roteamento de Operação (`rotearOperacaoFinanceiraV122_`):** Classifica a intenção da mensagem via regras determinísticas rápidas ou chamada leve ao Gemini.
2. **Extração com Schema Focado (`construirSchemaPorOperacaoV122_`):** Monta dinamicamente um `responseSchema` JSON contendo apenas os campos necessários para aquela operação específica.

---

🔍 Funcionalidades

🤖 Bot do Telegram (`TelegramBot.js` / `doPost`)
- Integração direta por webhook (`doPost`) conectada à mesma engine do painel web (`processarMensagemWeb`)
- Suporte a texto, mensagens de voz (transcrição via Gemini) e fotos de comprovantes (extração automática de lançamento)
- Botões inline de confirmação (`Confirmar` / `Cancelar`) via `callback_query`, preservando o contexto de sessão por `telegram-<chat_id>`
- Formatação em HTML (`<b>`) para valores e destaques, com *fallback* automático para texto puro
- Trava de acesso por `TELEGRAM_CHAT_ID` e idempotência persistente (`LockService` + `PropertiesService`) contra *retries* (`302 Found` / *timeouts*)

💳 Motor de Cartões & Parcelamentos
- Cálculo automático da competência da fatura baseado em `diaFechamento` e `diaVencimento`
- Divisão exata de compras parceladas em centavos (`dividirValorEmParcelas_`), vinculadas por `grupoParcelamento`
- Dedução automática do limite total comprometido e controle de limite disponível
- Pagamento de fatura (total ou parcial), adiantamento (`AdiantamentoFatura`), reembolso e pagamento avulso (`v1.2.6`)

💸 Movimentações & Autocategorização
- Despesas à vista (`Dinheiro`, `Pix`, `Debito`), receitas, transferências entre contas e estornos
- Autocategorização determinística via tabela `RegrasCategorias` (com sistema de prioridades) e fallback por palavras-chave

🔄 Assinaturas & Recorrências
- Cadastro, alteração, cancelamento e simulação de economia de assinaturas (`Assinaturas`)
- Sincronização automática com `Recorrencias` e processamento diário via gatilho de tempo (`executarGatilhoDiarioRecorrencias`)

📊 Dashboard v2 & Planejamento
- Painel executivo na aba `Dashboard` com filtros dinâmicos (`Competencia`, `Conta`, `Cartao`, `Categoria`)
- KPIs, comparativos mês contra mês (MoM), drill-down das últimas 12 transações e 4 gráficos nativos (`EmbeddedCharts`)
- Gestão de tetos por categoria (`Orcamentos`), objetivos vinculados a reservas (`Metas`) e central de notificações (`Alertas`)

🛡️ Concorrência & Segurança Transacional
- Prevenção de duplicidade por `requestId` via `CacheService` (Web) e `PropertiesService` (`TG_RECENT_UPDATES` no Telegram)
- Controle de acesso simultâneo com `LockService`
- Gerenciamento de sessão (`sessionId`) para perguntas complementares e confirmação explícita (`CONFIRMAR` / `CANCELAR`)

---

💬 Exemplos de Uso no Chat

```text
> Gastei 85,50 no almoço hoje no pix
✅ Despesa registrada: R$ 85,50 em Alimentação (Pix - Conta Padrão).

> Comprei um monitor de 1800 reais em 6x no cartão Itaú
✅ Compra parcelada registrada: 6x de R$ 300,00 no cartão Itaú (Faturas 2026-11 a 2027-04).

> Assinei Netflix por 44,90 no cartão Nubank todo dia 15
✅ Assinatura Netflix cadastrada (R$ 44,90/mês) e sincronizada com Recorrências.

> Analise minha saúde financeira deste mês
📊 Diagnóstico concluído: 3 prioridades identificadas (Estresse de orçamento em Alimentação e anomalia de ritmo diário).
```

---

🧠 Diagnóstico Inteligente (`gerarInsightsDeterministicos_`)

Sem depender de palpites da IA, o motor estatístico analisa o histórico da planilha e gera insights acionáveis:

- **Anomalia de gastos:** detecta categorias com desvio significativo acima da média histórica
- **Ritmo diário (Burn Rate):** compara a velocidade de gasto atual com o mês anterior
- **Estresse de orçamento:** alerta preventivamente quando o consumo se aproxima ou ultrapassa o teto definido
- **Priorização por urgência:** ranqueia automaticamente as **Top 3 prioridades financeiras** do período

---

🏗️ Estrutura de Dados (14 Abas)

O banco de dados relacional é provisionado automaticamente na planilha conforme a constante `ABAS` do `Código.js`:

```text
Google Sheets (Finance AI Lite)
|-- Dashboard          # Painel executivo v2, filtros, KPIs, drill-down e gráficos
|-- Transacoes         # Livro-razão de entradas, saídas, parcelas e metadados
|-- Contas             # Contas correntes, carteiras e reservas
|-- Cartoes            # Limites, dias de fechamento e vencimento
|-- Faturas            # Consolidação mensal por cartão, valor pago e saldo aberto
|-- Assinaturas        # Serviços recorrentes ativos, ciclo e dia de cobrança
|-- Recorrencias       # Regras de lançamentos automáticos sincronizados
|-- Orcamentos         # Tetos de gastos mensais por categoria
|-- Metas              # Objetivos financeiros e reservas vinculadas
|-- Alertas            # Central de alertas ativos e resolvidos
|-- RegrasCategorias   # Dicionário de palavras-chave e prioridades
|-- Config             # Parâmetros globais, modelo ativo e flags do sistema
|-- Logs               # Auditoria de chamadas Gemini, tokens, latência e erros
`-- SchemaMeta         # Controle de versão do schema e migrações
```

---

🚀 Como Configurar e Executar

**Pré-requisitos:** Conta Google (Sheets / Apps Script), chave da **Gemini API** (Google AI Studio) e, opcionalmente, um bot criado no `@BotFather` (Telegram).

### 1. Instalação no Apps Script

1. Crie uma nova planilha no **Google Sheets**.
2. Acesse **Extensões > Apps Script** e adicione os arquivos `Código.js`, `WebApp.gs`, `TelegramBot.js` e os arquivos HTML da interface (`Sidebar.html`, `Index.html`, `Scripts.html`, `Styles.html`).
3. No menu lateral do Apps Script, vá em **Configurações do projeto > Propriedades do script** e adicione:
   - `GEMINI_API_KEY`: `sua_chave_da_api_gemini`
   - `TELEGRAM_TOKEN`: *(opcional)* token do bot obtido com o `@BotFather`
   - `TELEGRAM_CHAT_ID`: *(opcional)* seu ID numérico de chat no Telegram

### 2. Inicialização da Planilha

1. Execute a função de inicialização/reparo de estrutura no editor do Apps Script para criar as 14 abas, formatar o `Dashboard` v2 e registrar o gatilho diário (`executarGatilhoDiarioRecorrencias`).
2. Recarregue a planilha e utilize o menu personalizado **`Finance AI`** para abrir o chat lateral (`Sidebar`), atualizar o painel ou sincronizar saldos.
3. *(Opcional)* Para acesso via navegador ou celular, publique como App da Web em **Implantar > Nova implantação > App da Web** (`doGet`).

### 3. Integração com Bot do Telegram *(Opcional)*

1. Crie o bot no `@BotFather` (`/newbot`) e obtenha seu `chat_id` (ex.: via `@userinfobot`), salvando ambos nas Propriedades do Script.
2. Implante o projeto como **App da Web** com **Executar como: `Eu`** e **Quem tem acesso: `Qualquer pessoa`** (`ANYONE_ANONYMOUS` no `appsscript.json`).
3. Registre o webhook apontando para a URL `/exec` da implantação:
   ```text
   https://api.telegram.org/bot<TELEGRAM_TOKEN>/setWebhook?url=<WEB_APP_URL>&drop_pending_updates=true
   ```

---

⚠️ Limitações

- Sujeito às cotas de execução diária do Google Apps Script e rate limits da Gemini API
- Não realiza integração automática via Open Finance / APIs bancárias (lançamentos via chat, Telegram ou recorrências)
- O desempenho de leitura pode variar em planilhas com dezenas de milhares de transações históricas

---

🗺️ Roadmap

| Versao | Foco | Status |
|---|---|---|
| v1.0 | Motor transacional básico, contas, cartões e integração Gemini | ✅ Concluido |
| v1.1 | Gestão de assinaturas, recorrências automáticas e orçamentos | ✅ Concluido |
| v1.2.2 | Roteamento em duas etapas e schemas dinâmicos anti-truncamento | ✅ Concluido |
| v1.2.6 | Dashboard v2, motor de insights determinísticos e pagamento avulso | ✅ Concluido |
| v1.2.7 | Bot do Telegram via webhook (`doPost`) com texto, áudio, foto e confirmação inline | ✅ Concluido |
| v1.3 | Importação assistida de extratos/faturas (CSV/OFX) | 💡 Futuro |

---

## 🎯 Objetivo do Projeto

Projeto desenvolvido para demonstrar:

- Arquitetura híbrida segura combinando LLMs (Extração Estruturada) + Código Determinístico (Regras Contábeis)
- Engenharia de prompts e schemas dinâmicos para modelos leves (`gemini-3.5-flash-lite`)
- Integração omnichannel (Web App + Bot do Telegram com captura multimodal)
- Controle de concorrência, idempotência e estado de conversação em ambiente serverless (Apps Script)
- Modelagem relacional e Business Intelligence nativo no Google Sheets

---

## 👨‍💻 Desenvolvido por **Jefferson Ferreira**.

[LinkedIn](https://www.google.com/search?q=https%3A%2F%2Fwww.linkedin.com%2Fin%2Fjefferson-ferreira-tech%2F)
[](https://github.com/jeffersonferreira-ti)

---

&lt;div align=&quot;center&quot;&gt;
&lt;sub&gt;Finance AI Lite - 2026&lt;/sub&gt;
&lt;/div&gt;
