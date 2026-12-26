# meu-projeto-dados

Workflows completos de engenharia de dados, Python, SQL e automação Microsoft Office para **Microsoft 365 Copilot Chat** corporativo — calibrados para as janelas reais de **200.000 tokens** (Claude Sonnet 5.5 / Opus 5.5) a **272.000 tokens** (GPT-6.2 Sol) com seletor livre de modelos no Chat Principal e blindagem **100% somente-leitura** das origens corporativas (`I:\` / Data Warehouse).

---

## 1. Meu Setup Principal — Copilot Chat Principal + `ponte.py` ([`copilot_trabalho/`](./copilot_trabalho/))

*(Usa o **Chat Principal** sem Agente fixo para manter o seletor de modelos sempre livre. O comando `python ponte.py novo` já monta a Mensagem 1 completa no seu `Ctrl+V`: Prompt Inicial + Tabela-Canário `T01..T40` + Memória Integral + Código até 55.000 tokens!)*

1. **[`01_PASSO_A_PASSO_DIRETO.md`](./copilot_trabalho/01_PASSO_A_PASSO_DIRETO.md)** — **Manual Operacional Passo a Passo (Direto ao Ponto):**
   Onde criar a pasta fixa no `C:\`, o único arquivo que vai dentro (`ponte.py`), como as subpastas automáticas (`entrada/` + `caminhos_rede.txt`, `fontes_regras/`, `dicionario_dw/`, `saida/`) eliminam ter que selecionar arquivos ou digitar caminhos, como filtrar só as tabelas do DW realmente usadas pelo projeto (sem carregar as ~100 tabelas restantes), extrair leis de 500 páginas sem cortar frases, rodar o loop automático (`watch`) e trocar de chat em 10s (`novo`).
2. **[`02_COMO_FUNCIONA_O_WORKFLOW.md`](./copilot_trabalho/02_COMO_FUNCIONA_O_WORKFLOW.md)** — **Explicação Completa da Arquitetura e Limites do M365 Copilot:**
   Detalhes da licença corporativa (~R$ 190/mês, 200K–272K tokens e compactação silenciosa da Microsoft em ~80%), a **Tabela-Canário Anti-Eco (`T01..T40`)**, o Hodômetro de 160K tokens, a persistência integral `# === CONHECIMENTO_PROJETO ===` + funil seletivo `# === FONTES_PROJETO ===`, a validação automática dupla (`tests_auto.py` + `run.py`) para divisões de módulos `.py` e o Guardião Runtime anti-escrita no `I:\`.
3. **[`03_PROMPT_INICIAL_CHAT.md`](./copilot_trabalho/03_PROMPT_INICIAL_CHAT.md)** — **Referência Transparente do Prompt Inicial (8 Diretrizes):**
   Já vai embutido automaticamente dentro do `ponte.py novo` (você não precisa copiar manualmente).
4. **[`ponte.py`](./copilot_trabalho/ponte.py)** — **A Ponte Local Automática (100% Biblioteca Padrão Python, Zero `pip install`):**
   O único arquivo que você copia para a pasta de cada projeto novo no `C:\`.

---

## 2. Kit Completo para Sessão ao Lado da Chefe / Iniciantes Sem Python ([`copilot_trabalho/kit_chefe_sem_python/`](./copilot_trabalho/kit_chefe_sem_python/))

Roteiro completo para abrir no navegador ao sentar ao lado da sua chefe (**ela mesma fazendo todos os cliques no computador dela**, criando uma **pasta fixa** `entrada\` e `saida\` assumida por todas as soluções, e usando sua adaptação da entrevista **`/grill` de Matt Pocock**):

1. **[`01_PASSO_A_PASSO_SESSAO_CHEFE.md`](./copilot_trabalho/kit_chefe_sem_python/01_PASSO_A_PASSO_SESSAO_CHEFE.md)** — Guia completo da sessão: os 4 erros invisíveis de iniciantes, criação da pasta fixa, ditado por voz (`Win + H`), entrevista `/grill` no **Opus 5.5**, escolha das 4 rotas sem Python (Power Query 1-Clique, Mini-Aplicativo `.html` offline no Edge, Auditoria Documental Rastreável ou VBA Seguro) e checklist anti-travamento ao vivo.
2. **[`02_PROMPT_GRILL_INICIANTE.md`](./copilot_trabalho/kit_chefe_sem_python/02_PROMPT_GRILL_INICIANTE.md)** — Prompt inicial pronto para copiar e colar, unindo árvore de decisões por fronteira (`/grill`), modelagem de domínio (glossário vivo e cenários concretos), pasta fixa obrigatória e regras Excel/CSV padrão Brasil (`pt-BR`).
3. **[`03_CARTAS_NA_MANGA_CHEFE.md`](./copilot_trabalho/kit_chefe_sem_python/03_CARTAS_NA_MANGA_CHEFE.md)** — 4 prompts diretos de construção (Power Query `M`, Mini-App `.html` 100% offline com BOM UTF-8 + `;`, Auditoria anti-alucinação e VBA seguro com trava de Rascunhos no Outlook).

---

## 3. Workflow Legado (IAs Públicas / Sigilo Zero-Dados) ([`_ai_context/`](./_ai_context/) + [`bundle.py`](./bundle.py))

Mantido para uso fora do ambiente corporativo homologado, onde nenhum dado interno pode transitar pelo chat.
