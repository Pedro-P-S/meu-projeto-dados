# 02 — Como Funciona o Workflow (Limites Reais do M365 Copilot e Arquitetura)

Este documento explica os números reais da sua licença corporativa do Microsoft 365 Copilot, por que o chat resumia e perdia coisas antes, e como cada engrenagem do [`ponte.py`](./ponte.py) resolve isso automaticamente.

---

## 1. A Realidade Técnica da Licença Microsoft 365 Copilot (~R$ 180–190/mês)

Com base na documentação oficial da Microsoft (Microsoft 365 Copilot add-on corporativo, US$ 30/usuário/mês ≈ R$ 180–190/mês):

1. **Janelas de Contexto Reais por Modelo no Seletor:**
   - **Claude Sonnet 5.5 e Claude Opus 5.5:** até **200.000 tokens** por chamada *(Sonnet incluído em uso amplo / fair use; Opus incluído com limite de cota diária/semanal — outro ótimo motivo para usar Opus no planejamento/bugs difíceis e Sonnet na implementação contínua)*.
   - **GPT-6.2 Sol / GPT-6.1 Sol:** até **272.000 tokens** na faixa padrão *(daí veio a estimativa de ~280K que o modelo citou)*.
   - **GPT Chat padrão:** **128.000 tokens**.
   - **Privacidade corporativa:** com Anthropic habilitada como subprocessadora da Microsoft, aplicam-se os termos de *Enterprise Data Protection* da Microsoft (seus dados não treinam modelos).
2. **Por que o modelo inventa números quando você pergunta "quanto contexto falta"?**
   - Nenhum modelo vê o próprio contador de tokens. Quem conta os tokens é a camada externa da Microsoft (`Microsoft.Agents.AI.Compaction`). Quando você pergunta no chat, o modelo apenas chuta um número ou diz que não sabe.
3. **O verdadeiro vilão — Compactação Silenciosa em ~80% da Janela:**
   - Quando a conversa acumula cerca de **80% da janela (~150.000 a 200.000 tokens)**, o orquestrador do Copilot passa as mensagens antigas (incluindo a sua Mensagem 1!) por um resumidor automático (`IChatReducer`) para liberar espaço.
   - Esse resumidor genérico guarda só "a ideia geral" e **joga fora nomes exatos de colunas, artigos de lei, decisões finas e códigos antigos**. Era nesse exato momento que o modelo "ficava burro de repente" e pedia códigos que já tinham sido feitos.
4. **Por que NÃO usar Agente Customizado:**
   - Agentes declarativos fixam um modelo primário e tiram o seletor livre (`Opus 5.5` vs `Sonnet 5.5` vs `GPT-6.2 Sol`). Usando o **Chat Principal** com o `ponte.py novo` colando o prompt automaticamente na Mensagem 1, você tem o melhor dos dois mundos: zero digitação repetida e liberdade total para escolher o modelo a cada chat.

---

## 2. Como as 6 Engrenagens Automáticas do `ponte.py` Resolvem Tudo

### 1) Detector Objetivo de Resumo: Senha-Canário + Hodômetro de 150.000 Tokens
Como a IA não sabe quando vai ser resumida, invertemos a lógica:
- **`CANARIO_SESSAO`:** a cada `python ponte.py novo`, a ponte gera uma senha aleatória (ex.: `HOK-472`) na Mensagem 1. A IA é obrigada a devolver `CANARIO: HOK-472` dentro do bloco `# === ESTADO ===` em toda resposta (e proibida de chutar). Assim que o Copilot compacta a Mensagem 1, o código literal some da vista da IA e o `ponte.py` detecta na hora, tocando **3 bips** e avisando para você rodar `python ponte.py novo`.
- **Hodômetro Local:** o `ponte.py` soma localmente os tokens reais enviados e recebidos na sessão atual (`~48.000 / 150.000 tokens seguros`) e te avisa preventivamente aos 85%, antes mesmo do resumo acontecer.

### 2) Orçamento Generoso na Troca de Chat (`35.000 tokens`, sobrando `> 115.000` livres!)
Antes, 4.500 tokens cortava código útil demais. Calibrado para a janela real de **200K–272K tokens**:
- `ORCAMENTO_TOKENS_CHAT_NOVO = 35_000` (~140.000 caracteres): carrega o Prompt Inicial + todo o `CONTEXTO_PROJETO.md` + as 2–3 tabelas/leis filtradas do `CATALOGO_FONTES.md` + **até ~3.500 linhas de código Python completo sem cortar nada importante**, deixando ainda mais de **115.000 a 220.000 tokens livres** para uma conversa longa de dezenas de rodadas!
- E se um dia o projeto passar de 3.500 linhas, o Mapa AST mostra 100% das funções de todos os arquivos e prioriza na íntegra os módulos ativos.

### 3) Funil do Data Warehouse e Leis (`dw` / `lei` → `# === FONTES_PROJETO ===` → `CATALOGO_FONTES.md`)
Você tem centenas de tabelas no DW e leis de 500 páginas, mas cada projeto só usa **2 ou 3 tabelas** e ** meia página de lei**:
- Você pode filtrar localmente com `python ponte.py dw` / `python ponte.py lei` (ou mostrar os metadados na Conversa 1, onde há 200K tokens de sobra).
- A Regra 3 do prompt faz a IA emitir `# === FONTES_PROJETO ===` contendo **somente o esquema das 2–3 tabelas e regras realmente usadas pelo projeto**.
- O `ponte.py` intercepta esse bloco, limpa rascunhos exploratórios e grava apenas essas 2–3 tabelas em `CATALOGO_FONTES.md`. Nas conversas seguintes, **zero poluição de tabelas inúteis**.

### 4) Atualização Automática de Memória a Cada Mensagem (`# === ESTADO ===`)
Toda resposta traz `# === ESTADO ===` no fim. Ao clicar em *Copiar* na resposta do Copilot, o `ponte.py` atualiza `CONTEXTO_PROJETO.md` no disco sozinho (substituindo `Etapa Atual` e `Próximo Passo` e acumulando regras e rotas descartadas sem duplicar). Você nunca edita documento de contexto na mão, e se precisar trocar de chat a qualquer segundo, nada se perde.

### 5) Pasta Fixa Assumida por Tudo + Modularização Testada Sozinha (`run.py`)
- O `ponte.py` cria automaticamente `entrada/`, `fontes_regras/`, `saida/` e `_cache_entrada/` na pasta local do projeto (`C:\`), e o prompt proíbe janelas manuais de seleção de arquivo (`filedialog`).
- Todo projeto usa `run.py` como ponto único de entrada com **autotestes rápidos embutidos**. Módulos crescem naturalmente até ~450 linhas; se a IA dividir um arquivo grande em dois módulos, o `ponte.py` executa o `run.py` imediatamente e valida automaticamente se todos os imports e cálculos continuam passando, sem exigir revisão manual sua.

### 6) Blindagem Tripla do `I:\` e do Seu Código
- **Guardião Runtime (`sitecustomize.py`):** bloqueia dentro do interpretador Python qualquer escrita, exclusão ou movimentação fora da pasta do projeto no `C:\` (risco zero para o `I:\`).
- **Snapshot local para Access (`.accdb`):** cópia binária pura para `_cache_entrada/` antes do `pyodbc`, evitando travas `.laccdb` na rede.
- **Cofre `_ponte/historico/` + `undo`:** backup automático antes de toda mudança e bloqueio prévio de código truncado ou com erro de sintaxe.
