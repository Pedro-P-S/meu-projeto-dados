# meu-projeto-dados

Repositório com workflows para engenharia de dados, automação Office e resolução de problemas de negócio assistida por IA via chat web:

## 1. Workflow Corporativo Homologado — Microsoft 365 Copilot + Spyder ([`copilot_trabalho/`](./copilot_trabalho/))
Feito para o ambiente do trabalho (Copilot Chat com Sonnet 5.5, Opus 5.5, GPT 6.2 / Sol, onde dados internos do negócio são permitidos, mantendo **proteção read-only absoluta** das fontes e ocultação de senhas):
- [`copilot_trabalho/ponte.py`](./copilot_trabalho/ponte.py): executor local zero-dependências ("Claude Code caseiro") para Spyder (`F5`) e PowerShell (`watch`), com Guardião Runtime anti-escrita no `I:\`, histórico com `undo` e geração de `PACOTE_CONTEXTO.docx` / `DIAGNOSTICO_DADOS.xlsx`.
- [`copilot_trabalho/PROMPT_AGENTE_COPILOT.md`](./copilot_trabalho/PROMPT_AGENTE_COPILOT.md): System Prompt enxuto para o Agente Customizado de Engenharia de Dados.
- [`copilot_trabalho/GUIA_WORKFLOW_COPILOT.md`](./copilot_trabalho/GUIA_WORKFLOW_COPILOT.md): guia prático de uso e escolha de modelos.

### Kit para Gestores / Iniciantes Sem Python ([`copilot_trabalho/kit_chefe_sem_python/`](./copilot_trabalho/kit_chefe_sem_python/))
Feito para quem trabalha apenas com Windows corporativo + Excel/Word/Outlook + Navegador Edge + Copilot Chat (sem Python/Spyder):
- [`PROMPT_AGENTE_CHEFE.md`](./copilot_trabalho/kit_chefe_sem_python/PROMPT_AGENTE_CHEFE.md): Agente Copilot que entrevista em linguagem simples, usa padrão Excel PT-BR (`;`) e entrega passo a passo de cliques.
- [`ROTEIRO_SESSAO_AO_LADO_DA_CHEFE.md`](./copilot_trabalho/kit_chefe_sem_python/ROTEIRO_SESSAO_AO_LADO_DA_CHEFE.md): roteiro de 30–45 min e árvore de decisão (Power Query, Mini-App `.html` offline, Auditoria Documental e VBA seguro).
- [`PROMPTS_CARTAS_NA_MANGA.md`](./copilot_trabalho/kit_chefe_sem_python/PROMPTS_CARTAS_NA_MANGA.md): 4 prompts prontos para copiar e colar ao vivo.

## 2. Workflow Público / Sigilo Zero-Dados ([`_ai_context/`](./_ai_context/) + [`bundle.py`](./bundle.py))
Feito para IAs externas não homologadas onde nenhum valor real dos dados pode aparecer no chat:
- Documento mestre de contexto, regras `REGRA ZERO` (`OK/FALHOU` sem valores), skills sob demanda e empacotador [`bundle.py`](./bundle.py).
