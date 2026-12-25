# meu-projeto-dados

Repositório com dois workflows complementares para engenharia de dados, Python, SQL e BI assistida por IA via chat web:

## 1. Workflow Corporativo Homologado — Microsoft 365 Copilot + Spyder ([`copilot_trabalho/`](./copilot_trabalho/))
Feito para o ambiente do trabalho (Copilot Chat com Sonnet 5.5, Opus 5.5, GPT 6.2 / Sol, onde dados internos do negócio são permitidos, mantendo **proteção read-only absoluta** das fontes e ocultação de senhas):
- [`copilot_trabalho/ponte.py`](./copilot_trabalho/ponte.py): executor local zero-dependências ("Claude Code caseiro") para Spyder (`F5`) e PowerShell (`watch`). Lê entregas da IA do `Ctrl+C` (`# === ARQUIVO:` e `# === PATCH:`), salva histórico automático com `undo`, valida sintaxe e travas read-only, executa o script, empacota todo o projeto em `_ponte/PACOTE_CONTEXTO.docx` + `_ponte/DIAGNOSTICO_DADOS.xlsx` (compatíveis com Copilot e OneDrive) e devolve o resultado pronto no `Ctrl+V`.
- [`copilot_trabalho/PROMPT_AGENTE_COPILOT.md`](./copilot_trabalho/PROMPT_AGENTE_COPILOT.md): System Prompt enxuto para configurar um Agente Customizado no Copilot sem poluição de tokens.
- [`copilot_trabalho/GUIA_WORKFLOW_COPILOT.md`](./copilot_trabalho/GUIA_WORKFLOW_COPILOT.md): passo a passo de uso, escolha entre Sonnet 5.5 / Opus 5.5 / GPT 6.2 e regra de reset limpo com `.docx`.

## 2. Workflow Público / Sigilo Zero-Dados ([`_ai_context/`](./_ai_context/) + [`bundle.py`](./bundle.py))
Feito para IAs externas não homologadas onde nenhum valor real dos dados pode aparecer no chat:
- Documento mestre de contexto, regras `REGRA ZERO` (`OK/FALHOU` sem valores), skills sob demanda e empacotador [`bundle.py`](./bundle.py).
