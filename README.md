&lt;div align=&quot;center&quot;&gt;



&lt;img src=&quot;https://img.shields.io/badge/Google%20Apps%20Script-V8-4285F4?style=for-the-badge&amp;logo=google&amp;logoColor=white&quot;/&gt;

&lt;img src=&quot;https://img.shields.io/badge/Google%20Sheets-Database%20%26%20BI-0F9D58?style=for-the-badge&amp;logo=googlesheets&amp;logoColor=white&quot;/&gt;

&lt;img src=&quot;https://img.shields.io/badge/Gemini%20API-3.5%20Flash%20Lite-8E75B2?style=for-the-badge&amp;logo=googlegemini&amp;logoColor=white&quot;/&gt;

&lt;img src=&quot;https://img.shields.io/badge/Telegram%20Bot-Webhook-26A5E4?style=for-the-badge&amp;logo=telegram&amp;logoColor=white&quot;/&gt;

&lt;img src=&quot;https://img.shields.io/badge/Version-1.2.9-6A1B9A?style=for-the-badge&quot;/&gt;



<br/><br/>



# Finance AI Lite



**Assistente financeiro pessoal inteligente com IA conversacional e motor determinístico no Google Sheets**



*Interpret. Calculate. Act.*



&lt;/div&gt;



---



## 🧠 O Problema



No controle financeiro pessoal tradicional, manter planilhas atualizadas esbarra em atritos diários:



| Problema | Impacto |

|---|---|

| Lançamento manual em várias colunas | Abandono rápido do controle financeiro |

| Cálculo complexo de fechamento de fatura e parcelas | Falta de visibilidade sobre o limite comprometido |

| Esquecimento de assinaturas e recorrências | Gastos invisíveis e estouro de orçamento |

| Alucinações de LLMs em cálculos matemáticos | Risco de corrupção de saldos e relatórios imprecisos |



Planilhas manuais exigem disciplina excessiva, enquanto assistentes puramente baseados em IA não são confiáveis para matemática contábil.



---



## 🚀 A Solução



O **Finance AI Lite** combina o melhor dos dois mundos sob uma regra arquitetural estrita: **a IA interpreta a linguagem natural e extrai dados estruturados; o motor determinístico em Google Apps Script valida, calcula e persiste todas as movimentações**.



- Registro de despesas, receitas, transferências e estornos em linguagem natural (via Web App, Sidebar ou **Bot do Telegram**)

- Captura multimodal no Telegram com suporte a **texto, áudio e fotos de comprovantes**

- Gestão, aprendizado e reclassificação de categorias e regras diretamente pelo chat/Telegram (`v1.2.7`)

- Alertas proativos automáticos no Telegram com deduplicação de 24h (`v1.2.8`)

- Controle preciso de cartões de crédito, fechamento de faturas e parcelamentos em centavos

- Automação de assinaturas e recorrências mensais com gatilhos diários

- Painel executivo dinâmico (`Dashboard v2`) com filtros interativos e gráficos nativos

- Motor de insights determinísticos que detecta anomalias e prioriza ações financeiras

- Arquitetura modular por domínio (`00_` a `70_`) com cache de contexto em memória (`v1.2.9`)



Tudo armazenado diretamente na sua própria planilha Google, com total privacidade e controle.



---



## ⚙️ Como Funciona



```text

Chat (Sidebar / Web App / Telegram Bot) -> Roteamento Determinístico / Intent -> Extração JSON (Gemini) -> Motor Determinístico -> Google Sheets -> Dashboard v2

```



### Arquitetura em Duas Etapas (`v1.2.2+`)



Para eliminar truncamentos por limite de tokens (`MAX_TOKENS`) e reduzir a latência, o pipeline de interpretação foi dividido:



1. **Roteamento de Operação (`rotearOperacaoFinanceiraV122_` + atalhos determinísticos):** Comandos de contas, categorias, regras e alertas são resolvidos localmente sem custo de token; demais intenções seguem para classificação leve.

2. **Extração com Schema Focado (`construirSchemaPorOperacaoV122_`):** Monta dinamicamente um `responseSchema` JSON contendo apenas os campos necessários para aquela operação específica.



---



## 🔍 Funcionalidades



### 🤖 Bot do Telegram (`70_TelegramBot.js` / `doPost` + `60_Categorias_Telegram_V129.js`)

- Integração direta por webhook (`doPost`) conectada à mesma engine do painel web (`processarMensagemWeb`)

- Suporte a texto, mensagens de voz (transcrição via Gemini) e fotos de comprovantes (extração automática de lançamento)

- Botões inline de confirmação (`Confirmar` / `Cancelar`) via `callback_query`, preservando o contexto de sessão por `telegram-<chat_id>`

- **Alertas proativos automáticos (`v1.2.8`):** integrados ao gatilho de 6h da Central de Alertas (`executarSincronizacaoAlertasAutomaticaV44`), enviando avisos de prioridade `Alta` e `Media` com controle anti-spam de 24h (`FINANCE_AI_TELEGRAM_SENT_ALERTS_V128`), além de disparo manual pelo menu (**Telegram: enviar alertas agora**) e comandos no chat (`"enviar alertas no telegram"`, `"alertas ativos"`)

- Formatação em HTML (`<b>`) para valores, listas verticais e destaques, com *fallback* automático para texto puro

- Trava de acesso por `TELEGRAM_CHAT_ID` (com `.trim()` e logs de diagnóstico) e idempotência persistente (`LockService` + `PropertiesService`) contra *retries* (`302 Found` / *timeouts*)



### 💳 Motor de Cartões & Parcelamentos

- Cálculo automático da competência da fatura baseado em `diaFechamento` e `diaVencimento`

- Divisão exata de compras parceladas em centavos (`dividirValorEmParcelas_`), vinculadas por `grupoParcelamento`

- Dedução automática do limite total comprometido e controle de limite disponível

- Pagamento de fatura (total ou parcial), adiantamento (`AdiantamentoFatura`), reembolso e pagamento avulso (`v1.2.6`)



### 💸 Movimentações, Autocategorização & Aprendizado (`v1.2.7`)

- Despesas à vista (`Dinheiro`, `Pix`, `Debito`), receitas, transferências entre contas e estornos

- **Pipeline determinístico em 5 níveis:** `Categoria explícita > RegrasCategorias > Assinaturas ativas > Palavras-chave de Categorias > Sugestão do Gemini`, com validação estrita por `Tipo` (`Receita`, `Despesa`, `Transferencia`)

- **Proteção contra falsos positivos:** correspondência por fronteira alfanumérica (`correspondeTermoCategoriaV127_`) e normalização de separadores decimais (evitando que `'99'` case com `'19,99'` ou `'bar'` com `'barbearia'`)

- **Taxonomia ampliada:** inclusão de `Mercado`, `Restaurantes e delivery`, `Vestuario e cuidados`, `Pets`, `Presentes e doacoes`, `Viagens`, `Investimentos e reserva`, `Rendimentos` e `Vendas`

- **Gestão e aprendizado pelo chat/Telegram:** comandos para listar em formato de lista (`"listar categoria"` / `"listar regras"`), criar/desativar categorias e regras (`"cria regra assai -> Mercado"`, `"criar categoria Despesa Academia"`), sugestão automática de regra após `EditarTransacao` (`"fixar regra"`) e reclassificação em lote de `Outros` (`"simular reclassificacao"` / `"reclassificar outros agora"`)



### 🔄 Assinaturas & Recorrências

- Cadastro, alteração, cancelamento e simulação de economia de assinaturas (`Assinaturas`)

- Sincronização automática com `Recorrencias` e processamento diário via gatilho de tempo (`executarGatilhoDiarioRecorrencias`)



### 📊 Dashboard v2 & Planejamento

- Painel executivo na aba `Dashboard` com filtros dinâmicos (`Competencia`, `Conta`, `Cartao`, `Categoria`)

- KPIs, comparativos mês contra mês (MoM), drill-down das últimas 12 transações e 4 gráficos nativos (`EmbeddedCharts`)

- Gestão de tetos por categoria (`Orcamentos`), objetivos vinculados a reservas (`Metas`) e central de notificações (`Alertas`)



### ⚡ Performance, Concorrência & Modularização (`v1.2.9`)

- **Cache de contexto em memória (`FINANCE_AI_CONTEXT_CACHE_`):** `getFinanceContext_()` evita releituras repetidas de `Contas`, `Cartoes`, `Categorias` e `RegrasCategorias` durante a mesma execução, com invalidação automática em qualquer escrita (`invalidarFinanceContextCache_()`)

- **Projeto modularizado por domínio:** código dividido em módulos independentes (`00_Config_WebApp.js` até `70_TelegramBot.js`) mantendo compatibilidade total com `clasp push`

- Prevenção de duplicidade por `requestId` via `CacheService` (Web) e `PropertiesService` (`TG_RECENT_UPDATES` no Telegram)

- Controle de acesso simultâneo com `LockService` e gerenciamento de sessão (`sessionId`) para confirmação explícita (`CONFIRMAR` / `CANCELAR`)



---



## 💬 Exemplos de Uso no Chat



```text

> Gastei 85,50 no almoço hoje no pix

✅ Despesa registrada: R$ 85,50 em Restaurantes e delivery (Pix - Conta Padrão).



> Comprei um monitor de 1800 reais em 6x no cartão Itaú

✅ Compra parcelada registrada: 6x de R$ 300,00 no cartão Itaú (Faturas 2026-11 a 2027-04).



> Assinei Netflix por 44,90 no cartão Nubank todo dia 15

✅ Assinatura Netflix cadastrada (R$ 44,90/mês) e sincronizada com Recorrências.



> listar categoria

📋 Lista vertical organizada por Despesas, Receitas e Transferências.



> cria regra assai -> Mercado

✅ Regra criada: "assai" -> Mercado (prioridade 100).



> Analise minha saúde financeira deste mês

📊 Diagnóstico concluído: 3 prioridades identificadas (Estresse de orçamento em Mercado e anomalia de ritmo diário).

```



---



## 🧠 Diagnóstico Inteligente (`gerarInsightsDeterministicos_`)



Sem depender de palpites da IA, o motor estatístico analisa o histórico da planilha e gera insights acionáveis:



- **Anomalia de gastos:** detecta categorias com desvio significativo acima da média histórica

- **Ritmo diário (Burn Rate):** compara a velocidade de gasto atual com o mês anterior

- **Estresse de orçamento:** alerta preventivamente quando o consumo se aproxima ou ultrapassa o teto definido

- **Priorização por urgência:** ranqueia automaticamente as **Top 3 prioridades financeiras** do período



---



## 🏗️ Estrutura do Projeto & Planilha



### Módulos Google Apps Script (`v1.2.9`)



```text

Finance-AI-Lite/

|-- 00_Config_WebApp.js              # Constantes, versão, menu, cache e API Web App

|-- 10_PlanilhaSetup.js              # Provisionamento de abas, categorias e regras iniciais

|-- 20_Dashboard_Analises.js         # Dashboard v2, gráficos nativos e análises

|-- 30_Gemini_Roteamento.js          # Roteamento em duas etapas e schemas JSON

|-- 40_MotorFinanceiro_Contexto.js   # Motor contábil, cartões, categorias, edição e metas

|-- 50_Alertas_Automacoes.js         # Central de alertas, relatórios e gatilhos automáticos

|-- 60_Categorias_Telegram_V129.js   # Gestão no chat, alertas proativos Telegram e testes

|-- 70_TelegramBot.js                # Webhook doPost, multimodal (áudio/foto) e callback inline

|-- WebApp.gs                        # Endpoints web

`-- Sidebar.html / Index.html / Scripts.html / Styles.html

```



### Estrutura de Dados na Planilha



```text

Google Sheets (Finance AI Lite)

|-- Dashboard          # Painel executivo v2, filtros, KPIs, drill-down e gráficos

|-- Transacoes         # Livro-razão de entradas, saídas, parcelas, favorecido e metadados

|-- Contas             # Contas correntes, carteiras e reservas

|-- Cartoes            # Limites, dias de fechamento e vencimento

|-- Faturas            # Consolidação mensal por cartão, valor pago e saldo aberto

|-- Assinaturas        # Serviços recorrentes ativos, ciclo e dia de cobrança

|-- Recorrencias       # Regras de lançamentos automáticos sincronizados

|-- Orcamentos         # Tetos de gastos mensais por categoria

|-- Metas              # Objetivos financeiros e reservas vinculadas

|-- Alertas            # Central de alertas ativos e resolvidos (com envio ao Telegram)

|-- Categorias         # Cadastro por Tipo, status Ativa e Palavras-chave

|-- RegrasCategorias   # Dicionário de termos com prioridade explícita

|-- Config             # Parâmetros globais, modelo ativo e flags do sistema

`-- Auditoria / Logs   # Rastreabilidade de operações, desfazer e chamadas Gemini

```



---



## 🚀 Como Configurar e Executar



**Pré-requisitos:** Conta Google (Sheets / Apps Script), chave da **Gemini API** (Google AI Studio) e, opcionalmente, um bot criado no `@BotFather` (Telegram) e `clasp` para deploy local.



### 1. Instalação no Apps Script



1. Crie uma nova planilha no **Google Sheets**.

2. Acesse **Extensões > Apps Script** (ou use `clasp push`) e envie os módulos `00_Config_WebApp.js` até `70_TelegramBot.js`, além de `WebApp.gs` e dos arquivos HTML (`Sidebar.html`, `Index.html`, `Scripts.html`, `Styles.html`).

3. No menu lateral do Apps Script, vá em **Configurações do projeto > Propriedades do script** e adicione:

   - `GEMINI_API_KEY`: `sua_chave_da_api_gemini`

   - `TELEGRAM_TOKEN`: *(opcional)* token do bot obtido com o `@BotFather`

   - `TELEGRAM_CHAT_ID`: *(opcional)* seu ID numérico de chat no Telegram



### 2. Inicialização, Migração e Testes



1. Para planilhas novas, execute a inicialização no menu **Finance AI > Configurar planilha**. Para atualizar planilhas existentes, execute **Finance AI > Instalar melhorias v1.2.7** (`instalarMelhoriasV127`) e **Finance AI > Automacoes: instalar/atualizar**.

2. No editor do Apps Script, rode `testarMelhoriasV129()` (em `60_Categorias_Telegram_V129`) para validar toda a suíte determinística (`26` testes).

3. Recarregue a planilha e utilize o menu **`Finance AI`** para abrir o chat lateral (`Sidebar`), atualizar o painel ou disparar **Telegram: enviar alertas agora**.



### 3. Integração com Bot do Telegram *(Opcional)*



1. Crie o bot no `@BotFather` (`/newbot`) e obtenha seu `chat_id` (ex.: via `@userinfobot`), salvando ambos nas Propriedades do Script.

2. Implante o projeto como **App da Web** com **Executar como: `Eu`** e **Quem tem acesso: `Qualquer pessoa`** (`ANYONE_ANONYMOUS` no `appsscript.json`). Ao atualizar o código via `clasp push`, publique uma **Nova versão** em **Implantar > Gerenciar implantações** para manter a mesma URL `/exec`.

3. Registre o webhook apontando para a URL `/exec` da implantação:

   ```text

   https://api.telegram.org/bot<TELEGRAM_TOKEN>/setWebhook?url=<WEB_APP_URL>&drop_pending_updates=true

   ```



---



## ⚠️ Limitações



- Sujeito às cotas de execução diária do Google Apps Script e rate limits da Gemini API

- Não realiza integração automática via Open Finance / APIs bancárias (lançamentos via chat, Telegram ou recorrências)

- O desempenho de leitura pode variar em planilhas com dezenas de milhares de transações históricas



---



## 🗺️ Roadmap



| Versao | Foco | Status |

|---|---|---|

| v1.0 | Motor transacional básico, contas, cartões e integração Gemini | ✅ Concluido |

| v1.1 | Gestão de assinaturas, recorrências automáticas e orçamentos | ✅ Concluido |

| v1.2.2 | Roteamento em duas etapas e schemas dinâmicos anti-truncamento | ✅ Concluido |

| v1.2.6 | Dashboard v2, motor de insights determinísticos e pagamento avulso | ✅ Concluido |

| v1.2.7 | Bot do Telegram multimodal, novas categorias e gestão/aprendizado pelo chat | ✅ Concluido |

| v1.2.8 | Alertas proativos automáticos no Telegram com deduplicação de 24h | ✅ Concluido |

| v1.2.9 | Cache de contexto em memória (`getFinanceContext_`) e modularização por domínio | ✅ Concluido |

| v1.3 | Importação assistida de extratos/faturas (CSV/OFX) | 💡 Futuro |



---



## 🎯 Objetivo do Projeto



Projeto desenvolvido para demonstrar:



- Arquitetura híbrida segura combinando LLMs (Extração Estruturada) + Código Determinístico (Regras Contábeis)

- Engenharia de prompts e schemas dinâmicos para modelos leves (`gemini-3.5-flash-lite`)

- Integração omnichannel (Web App + Bot do Telegram com captura multimodal e alertas proativos)

- Controle de concorrência, idempotência, cache de execução e estado de conversação em ambiente serverless (Apps Script)

- Modelagem relacional e Business Intelligence nativo no Google Sheets



---



## 👨‍💻 Desenvolvido por **Jefferson Ferreira**



[LinkedIn](https://www.google.com/search?q=https%3A%2F%2Fwww.linkedin.com%2Fin%2Fjefferson-ferreira-tech%2F) | [GitHub](https://www.google.com/search?q=https%3A%2F%2Fgithub.com%2Fjefferson-ferreira-tech)



---



&lt;div align=&quot;center&quot;&gt;

&lt;sub&gt;Finance AI Lite - 2026&lt;/sub&gt;

&lt;/div&gt;

