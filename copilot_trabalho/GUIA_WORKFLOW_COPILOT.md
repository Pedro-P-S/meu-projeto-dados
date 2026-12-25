# Guia Definitivo — Workflow Copilot Corporativo + `ponte.py`

Este guia resolve os gargalos do Microsoft 365 Copilot Chat (perda de histórico, bloqueio de `.py`/`.txt` no OneDrive, falha ao tentar salvar arquivos na nuvem e excesso de copia-e-cola manual no Spyder).

---

## 1. Setup Único no Trabalho (2 minutos)

1. **Crie um Agente Customizado no Copilot:**
   - Nome sugerido: `Engenheiro de Dados Python`
   - Cole nas **Instruções** todo o bloco de [`PROMPT_AGENTE_COPILOT.md`](./PROMPT_AGENTE_COPILOT.md).
2. **O que conectar na pasta do OneDrive do Agente (e o que NÃO conectar):**
   - **SIM (Estáticos):** documentos de regras de negócio que quase não mudam (`Regras_Contabeis.docx`, `De_Para_Contas.xlsx`). O OneDrive do Copilot usa busca fragmentada (RAG) e demora alguns minutos para reindexar.
   - **NÃO (Código Vivo):** nunca tente guardar código em evolução no OneDrive nem peça para a IA salvar arquivos lá. Para código vivo, use o `_ponte/PACOTE_CONTEXTO.docx` anexado direto pelo **botão de clipe (upload do PC)** ao abrir um chat novo.
3. **Coloque o [`ponte.py`](./ponte.py) dentro da pasta local do seu projeto** no PC do trabalho (zero `pip install` — funciona direto no Python padrão / Anaconda / Spyder).

---

## 2. Qual Modelo Escolher no Seletor do Copilot?

| Modelo | Quando usar | Quando EVITAR |
|---|---|---|
| **Sonnet 5.5** *(Padrão — 80% do tempo)* | Escrever e alterar código Python/SQL, gerar `# === PATCH: ===` rápidos, tratar erros de execução e ajustar planilhas/pandas. Segue formatos rígidos melhor e corta menos respostas. | — |
| **Opus 5.5** *(Arquiteto / Bug Difícil)* | Desenhar arquitetura do zero, destrinchar regra contábil/financeira complexa ou diagnosticar bug que falhou 2 vezes no Sonnet. | Mudanças simples em arquivos grandes (ele escreve demais e bate no teto de saída do Copilot) ou tentar acionar conectores do OneDrive. |
| **GPT 6.2 / GPT 6.2 Sol** | Consultar documentos corporativos do M365/OneDrive, fórmulas Excel/DAX rápidas ou quando os modelos Claude estiverem lentos/limitados. | Refatorações longas em múltiplos scripts Python. |

---

## 3. Os 2 Modos de Trabalhar no Dia a Dia

### Opção A — Modo "Zero Janela" no PowerShell (`watch`) *(Mais rápido)*
Deixe um terminal PowerShell aberto na pasta do projeto rodando:
```powershell
python ponte.py watch
```
Agora você **nem sai do navegador**:
1. No Copilot Chat, clique no botão **Copiar** da resposta/código da IA.
2. Você ouvirá **1 bip** (detectou código novo, fez backup em `_ponte/historico/`, validou segurança/sintaxe e rodou o script) seguido de **2 bips** (terminou, atualizou `_ponte/PACOTE_CONTEXTO.docx` e pôs o resultado no seu `Ctrl+V`).
3. Na caixa de mensagem do Copilot, aperte **`Ctrl+V` + Enter**.

### Opção B — Modo Spyder (`F5`)
Abra `ponte.py` numa aba do Spyder:
1. No Copilot Chat, clique em **Copiar** na resposta da IA.
2. No Spyder, aperte **F5** na aba do `ponte.py`.
3. Volte no Copilot Chat e dê **`Ctrl+V` + Enter**.

---

## 4. Regra de Ouro Contra o "Esquecimento" do Copilot (Reset Limpo a cada ~10 mensagens)

Interfaces de chat corporativas truncam ou resumem mensagens antigas silenciosamente. Quando notar que o chat passou de ~10–12 rodadas (ou no início do dia seguinte):

1. **Não peça para a IA "resumir o contexto".** O seu `ponte.py` **já manteve tudo salvo e atualizado** a cada execução!
2. Abra um **Chat Novo** no seu Agente do Copilot.
3. Clique no **clipe (Anexar do computador)** e selecione:
   - `_ponte/PACOTE_CONTEXTO.docx` *(contém o mapa de funções com linhas, o `CONTEXTO_PROJETO.md`, o último log de execução e 100% do código-fonte real atualizado!)*.
4. Escreva em 1 linha a próxima tarefa. A IA começa com contexto limpo, zero poluição e 100% do código exato.

---

## 5. Comandos Extras da Ponte (Quando Precisar)

No terminal (`python ponte.py`) ou via linha de comando:

- **Raio-X Read-Only de Dados (`.csv` ou `.xlsx`):**
  ```powershell
  python ponte.py raiox "I:\pasta_rede\lancamentos_dia.csv"
  ```
  Lê estritamente em modo somente-leitura, oculta eventuais colunas de senha/token, coloca o schema + amostras reais no seu `Ctrl+V` e gera `_ponte/DIAGNOSTICO_DADOS.xlsx` caso queira anexar no Copilot.

- **Mandar só 1 função específica de um arquivo gigante (> 1.000 linhas):**
  ```powershell
  python ponte.py trecho conciliar_movimento
  ```
  Extrai via AST apenas a função `conciliar_movimento` (ou intervalo `conciliacao.py:L900-L960`) e coloca direto no `Ctrl+V` em 0,1s, para a IA devolver um `# === PATCH: ===` cirúrgico sem precisar ler 2.500 linhas toda hora.

- **Desfazer última mudança da IA (`Undo`):**
  ```powershell
  python ponte.py undo
  ```
  Restaura instantaneamente a versão anterior salva em `_ponte/historico/` (ou ajuste `"MODO_F5": "undo"` no Spyder e aperte F5).
