# meu-projeto-dados

Workflows para engenharia de dados, Python, SQL e automação Office usando **Microsoft 365 Copilot Chat** (calibrado para janelas reais de 200K–272K tokens com seletor livre de modelos: Claude Opus 5.5, Sonnet 5.5 e GPT-6.2 Sol) e proteção 100% somente-leitura das fontes corporativas (`I:\` / DW).

---

## 1. Meu Setup Principal — Copilot Chat Principal + `ponte.py` ([`copilot_trabalho/`](./copilot_trabalho/))

*(Não usa Agente fixo para manter o seletor de modelos livre. O `ponte.py novo` já cola o Prompt Inicial + Senha-Canário + Contexto + Código automaticamente na 1ª mensagem de cada chat!)*

1. **[`01_PASSO_A_PASSO_DIRETO.md`](./copilot_trabalho/01_PASSO_A_PASSO_DIRETO.md)** — **Manual de Operação Rápido (Receita de Bolo):**
   Onde criar a pasta fixa no `C:\`, o que colocar lá dentro (apenas o `ponte.py`), como filtrar só as 2–3 tabelas necessárias do seu dicionário do DW (`dw` + `# === FONTES_PROJETO ===`) e artigos de leis de 500 páginas (`lei`), o loop automático (`watch`) e como trocar de chat quando a Senha-Canário/Hodômetro avisar.
2. **[`02_COMO_FUNCIONA_O_WORKFLOW.md`](./copilot_trabalho/02_COMO_FUNCIONA_O_WORKFLOW.md)** — **Explicação Completa e Limites Reais do M365 Copilot:**
   Números reais da licença corporativa (200K no Claude Sonnet/Opus 5.5, 272K no GPT-6.2 Sol e resumo automático da Microsoft em ~80%), como funcionam a Senha-Canário, o Hodômetro de 150K tokens, o orçamento de 35K na troca de chat, a memória automática `# === ESTADO ===` e o Guardião Runtime anti-escrita no `I:\`.
3. **[`03_PROMPT_INICIAL_CHAT.md`](./copilot_trabalho/03_PROMPT_INICIAL_CHAT.md)** — **Referência do Prompt Inicial:**
   Já vai embutido automaticamente dentro do `ponte.py novo` (você não precisa abrir nem copiar manualmente).
4. **[`ponte.py`](./copilot_trabalho/ponte.py)** — **O Executor Automático Local (Zero `pip install`):**
   O único arquivo que você coloca na pasta de cada projeto em `C:\Users\...\Projetos\nome-projeto\`.

---

## 2. Kit para Sessão ao Lado da Chefe / Iniciantes Sem Python ([`copilot_trabalho/kit_chefe_sem_python/`](./copilot_trabalho/kit_chefe_sem_python/))

Guia completo para sentar ao lado de quem não tem Python/Spyder (**ela mesma fazendo todos os cliques** numa pasta fixa de trabalho, usando a entrevista `/grill` adaptada):
1. **[`01_PASSO_A_PASSO_SESSAO_CHEFE.md`](./copilot_trabalho/kit_chefe_sem_python/01_PASSO_A_PASSO_SESSAO_CHEFE.md)** — Roteiro passo a passo da sessão (criação da pasta fixa `entrada/` e `saida/`, `Win + H`, `Opus 5.5` na entrevista `/grill` e construção em Power Query, Mini-App `.html` offline ou Auditoria Documental).
2. **[`02_PROMPT_GRILL_INICIANTE.md`](./copilot_trabalho/kit_chefe_sem_python/02_PROMPT_GRILL_INICIANTE.md)** — Prompt inicial com sua skill `/grill` (Matt Pocock adaptada) traduzida para linguagem de negócios e Excel PT-BR.
3. **[`03_CARTAS_NA_MANGA_CHEFE.md`](./copilot_trabalho/kit_chefe_sem_python/03_CARTAS_NA_MANGA_CHEFE.md)** — Prompts diretos para Power Query, Mini-App `.html` offline e Auditoria de Documentos.

---

## 3. Workflow Legado (IAs Públicas / Sigilo Zero-Dados) ([`_ai_context/`](./_ai_context/) + [`bundle.py`](./bundle.py))
Mantido para uso em IAs externas não homologadas onde nenhum dado interno pode aparecer no chat.
