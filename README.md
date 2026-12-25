# meu-projeto-dados

Workflows para engenharia de dados, Python, SQL e BI usando IA via chat web corporativo (otimizado para janelas de contexto curtas e proteção 100% somente-leitura das fontes de rede).

---

## 1. Meu Setup Principal — Microsoft 365 Copilot + Python Local ([`copilot_trabalho/`](./copilot_trabalho/))

Comece por aqui (arquivos numerados na ordem de leitura e uso):

1. **[`01_PASSO_A_PASSO_DIRETO.md`](./copilot_trabalho/01_PASSO_A_PASSO_DIRETO.md)** — **Manual de Operação Rápido (Receita de Bolo):**
   Onde criar a pasta no `C:\`, o que colocar lá dentro (só o `ponte.py`), como configurar o Agente 1 única vez, como extrair só metadados de Excels gigantes (`raiox`) e só artigos relevantes de Leis de 500 páginas (`lei`), o que fazer a cada mensagem e como trocar de chat em 4 segundos (`novo`).
2. **[`02_COMO_FUNCIONA_O_WORKFLOW.md`](./copilot_trabalho/02_COMO_FUNCIONA_O_WORKFLOW.md)** — **Explicação Completa do Workflow:**
   Por que o contexto do Copilot estourava e como funcionam as 5 automações (memória automática `# === ESTADO ===`, catálogo permanente `CATALOGO_FONTES.md`, divisão automática de arquivos `.py` acima de 250 linhas, orçamento de 4.500 tokens na troca de chat e Guardião Runtime anti-escrita no `I:\`).
3. **[`03_PROMPT_AGENTE_COPILOT.md`](./copilot_trabalho/03_PROMPT_AGENTE_COPILOT.md)** — **Prompt Único do Agente Copilot:**
   Para copiar e colar **1 única vez** nas *Instruções* do seu Agente Customizado no Copilot (não precisa colocar na pasta do projeto nem repetir nas mensagens).
4. **[`ponte.py`](./copilot_trabalho/ponte.py)** — **O Executor Automático Local (Zero `pip install`):**
   O único arquivo que você copia para dentro da pasta de cada projeto novo em `C:\Users\...\Projetos\nome-projeto\`.

### Bônus: Kit para Gestores / Iniciantes Sem Python ([`copilot_trabalho/kit_chefe_sem_python/`](./copilot_trabalho/kit_chefe_sem_python/))
Para ajudar colegas/gestores que têm apenas Windows + Excel/Office PT-BR + Navegador Edge + Copilot (sem Python/Spyder):
- [`PROMPT_AGENTE_CHEFE.md`](./copilot_trabalho/kit_chefe_sem_python/PROMPT_AGENTE_CHEFE.md) | [`ROTEIRO_SESSAO_AO_LADO_DA_CHEFE.md`](./copilot_trabalho/kit_chefe_sem_python/ROTEIRO_SESSAO_AO_LADO_DA_CHEFE.md) | [`PROMPTS_CARTAS_NA_MANGA.md`](./copilot_trabalho/kit_chefe_sem_python/PROMPTS_CARTAS_NA_MANGA.md)

---

## 2. Workflow Legado (IAs Públicas / Sigilo Zero-Dados) ([`_ai_context/`](./_ai_context/) + [`bundle.py`](./bundle.py))
Mantido apenas para uso em IAs externas não homologadas onde nenhum dado ou amostra real pode aparecer no chat.
