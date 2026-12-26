# 02 — Como Funciona o Workflow (Licença Real M365 Copilot e Arquitetura do `ponte.py`)

Este guia explica tecnicamente os limites reais da sua licença corporativa do Microsoft 365 Copilot, por que os problemas antigos aconteciam (compactação silenciosa, perda de regras de lei, poluição de DW e atrito na troca de chat) e como cada mecanismo do [`ponte.py`](./ponte.py) resolve isso sem exigir esforço manual seu.

---

## 1. A Realidade Técnica da Licença Microsoft 365 Copilot (~R$ 180–190/mês)

A licença corporativa de ~R$ 190/mês é o add-on empresarial **Microsoft 365 Copilot** (US$ 30/usuário/mês, distinto do *Copilot Pro* doméstico de ~R$ 109/mês). Na infraestrutura oficial M365 / Copilot Studio com modelos Anthropic e OpenAI habilitados:

1. **Janelas de Contexto Reais por Modelo no Seletor:**
   - **Claude Sonnet 5.5 e Claude Opus 5.5:** até **200.000 tokens** por chamada *(Sonnet opera em regime amplo de fair use; Opus possui teto de cota diária/semanal — razão prática para usar Opus em entrevistas `/grill`, interpretação de leis complexas e bugs difíceis, e Sonnet na escrita/refatoração contínua de código)*.
   - **GPT-6.2 Sol / GPT-6.1 Sol:** até **272.000 tokens** na faixa padrão *(o que explica o número ~280K citado numa das suas conversas)*.
   - **GPT Chat padrão (`Auto`):** **128.000 tokens**.
   - **Proteção Corporativa de Dados:** sob os termos corporativos da Microsoft (*Enterprise Data Protection* com Anthropic homologada como subprocessadora), os prompts e dados internos enviados no tenant da empresa **não são usados para treinar modelos**.
2. **Por que a IA mente ou diz que não sabe quando você pergunta "quantos tokens restam"?**
   - Nenhum LLM recebe o próprio medidor de tokens do servidor. Quem mede a janela é a camada externa da Microsoft (`Microsoft.Agents.AI.Compaction`). Quando perguntado, um modelo recém-aberto admite que não tem acesso, enquanto numa conversa longa pós-resumo ele chuta um número plausível (alucinação).
3. **Por que você sentia que o contexto era minúsculo — A Compactação Silenciosa em ~80%:**
   - Quando a soma do histórico chega perto de **~80% da janela (~160.000 tokens)** — o que acontece em poucas mensagens se você colar um dicionário inteiro do DW ou páginas brutas de lei — o orquestrador da Microsoft roda um resumidor automático em segundo plano (`CompactionStrategy` / `IChatReducer`) que **substitui as mensagens antigas (incluindo a sua Mensagem 1!) por um resumo genérico**.
   - Esse resumo genérico apaga detalhes cirúrgicos: artigos e exceções da lei, nomes literais de colunas, sinais contábeis e códigos anteriores. O modelo parece "emburecer de repente" porque literalmente perdeu a visão das mensagens originais.
4. **Por que o Chat Principal vence os Agentes Customizados e o OneDrive:**
   - **Agentes** travam um único modelo e escondem o seletor `Opus 5.5 / Sonnet 5.5 / GPT-6.2 Sol`. Com `python ponte.py novo` injetando o prompt inicial em 1 segundo no seu `Ctrl+V`, você mantém o seletor 100% livre no Chat Principal sem trabalho repetitivo.
   - **OneDrive no Copilot** só indexa `.docx`/`.xlsx` via busca semântica fatiada (RAG, que corta linhas e ignora `.py`/`.txt`), e a geração de arquivos para download no chat trunca códigos grandes. Por isso toda leitura pesada e gravação de arquivos ocorre localmente no seu `C:\` via `ponte.py`.

---

## 2. As 7 Engrenagens Automáticas do `ponte.py`

### Engrenagem 1 — Tabela-Canário Anti-Eco por Turno (`T01..T40`) + Hodômetro de 160K
Um único código fixo repetido em toda resposta teria uma falha: mesmo depois de a Mensagem 1 ser compactada, a IA ainda conseguiria copiar o código olhando para a própria resposta imediatamente anterior (`turno N-1`).
- **Como o `ponte.py` blinda isso:** ao rodar `python ponte.py novo`, ele gera na Mensagem 1 uma **`TABELA_CANARIO_M1` com 40 chaves distintas** (`T01=K9P4 | T02=M3W8 | ... | T40=R7L2`).
- Na resposta 1 a IA precisa devolver `T01`; na resposta 2 o `RETORNO_PONTE` desafia `T02`; na resposta 3 desafia `T03` — e o prompt proíbe copiar a tabela inteira. A única forma de acertar `T08` no turno 8 é **enxergando literalmente a Mensagem 1 intacta**!
- No exato turno em que o Copilot compacta a Mensagem 1, a tabela some da vista da IA: ela reporta `COMPACTADO` (ou erra a chave) e o `ponte.py` toca **3 bips graves** alertando na hora para você trocar de chat.
- Em paralelo, o **Hodômetro Local** soma os bytes/tokens reais trafegados na conversa (`~52.000 / 160.000 tokens seguros`) e emite aviso preventivo aos 85%.

### Engrenagem 2 — Calibragem Sem Compressão Destrutiva (`55.000 Tokens` na Troca de Chat)
Como sua janela real é de **200.000 a 272.000 tokens**, comprimir o pacote inicial para 4.500 tokens seria desperdício e causaria perda de contexto importante:
- `ORCAMENTO_TOKENS_CHAT_NOVO = 55_000` (~220.000 caracteres): carrega o Prompt Inicial + todo o `CONTEXTO_PROJETO.md` + todas as regras/leis integrais e as tabelas selecionadas do projeto em `CATALOGO_FONTES.md` + **até ~5.500 linhas de código Python completo**, ainda deixando **105.000 a 215.000 tokens livres** para dezenas de rodadas!
- Se o projeto crescer além de ~5.500 linhas de código, entram em ação o **Mapa AST Completo** (assinaturas de 100% dos módulos/funções) + o código integral dos módulos ativos (`run.py`, `tests_auto.py` e últimos editados), podendo puxar qualquer função antiga sob demanda com `python ponte.py trecho`.

### Engrenagem 3 — Persistência Integral de Leis e Descobertas (`lei` sem cortes + `# === CONHECIMENTO_PROJETO ===`)
Você apontou um problema crítico: achar 1 página importante dentro de uma lei de 500 páginas no meio do chat e depois perder as exceções quando o chat resumia. Agora há duas camadas:
1. **Extração local sem truncar frases (`python ponte.py lei "termos"`):** varre automaticamente todos os PDFs/DOCX/HTML/TXT em `fontes_regras/` e extrai os blocos relevantes trazendo **`±2` parágrafos completos ao redor de cada ocorrência (até 220 linhas, sem cortar caracteres no meio da frase)**.
2. **Gravação permanente por tópico (`# === CONHECIMENTO_PROJETO: <slug> ===`):** sempre que a IA descobre ou fecha com você uma interpretação de lei, fórmula de cálculo, regra contábil ou exceção, a Regra 3B obriga a IA a emitir esse bloco **na íntegra (multilinha, com todas as fórmulas e casos de borda)**. O `ponte.py` grava (ou atualiza, se o mesmo `<slug>` evoluir) esse conhecimento permanentemente dentro de `CATALOGO_FONTES.md` — ele nunca mais se perde em trocas de chat!

### Engrenagem 4 — Funil Seletivo do Data Warehouse (`dw` → `# === FONTES_PROJETO ===`)
Para o seu metadado geral do Data Warehouse (~100+ tabelas, das quais cada projeto usa apenas um subconjunto):
- `python ponte.py dw "termos"` filtra localmente o arquivo em `dicionario_dw/` (ou `DICIONARIO_DW_PADRAO`), ou `python ponte.py dw` lista o índice completo das ~100+ tabelas para escolher quais abrir.
- Assim que as tabelas do projeto são identificadas, a Regra 3A faz a IA emitir `# === FONTES_PROJETO ===` (ou `# === FONTES_PROJETO: <nome_tabela> ===` para acrescentar novas tabelas depois) contendo **somente o esquema completo das tabelas realmente utilizadas pelo projeto — quantas forem necessárias (sem teto fixo de 4!)**, deixando de fora apenas as dezenas de tabelas sem relação com o trabalho.
- O `ponte.py` substitui a seção de tabelas do `CATALOGO_FONTES.md` por essa seleção limpa e remove rascunhos exploratórios, mantendo todos os próximos chats enxutos e focados.

### Engrenagem 5 — Memória Viva Automática a Cada Mensagem (`# === ESTADO ===`)
Você nunca precisa pedir *"atualize o documento de contexto"* nem copiar e colar nada em arquivo de memória: toda resposta termina com `# === ESTADO ===`, e o `ponte.py watch` atualiza `CONTEXTO_PROJETO.md` sozinho em segundo plano (`Objetivo`, `Etapa Atual`, `Próximo Passo`, `Decisões` e `Rotas Descartadas` deduplicadas).

### Engrenagem 6 — Pasta Fixa Auto-Descoberta + Divisão Modular Testada Sozinha (`tests_auto.py` + `run.py`)
- **Zero seleção manual de arquivos:** `ponte.py` cria e varre sozinho `entrada/` (incluindo `entrada/caminhos_rede.txt` para fontes fixas no `I:\`), `fontes_regras/`, `dicionario_dw/`, `_cache_entrada/` e `saida/`. Todo código Python gerado assume `BASE_DIR = Path(__file__).resolve().parent` sem `filedialog`.
- **Modularização equilibrada (~400–500 linhas) com teste zero-interação:** para evitar tanto um monolito gigante quanto dezenas de micro-arquivos frágeis, `TETO_LINHAS_ARQUIVO_PY = 450` orienta a divisão natural por responsabilidade (`run.py`, `io_dados.py`, `regras.py`, `relatorio.py`, `tests_auto.py`).
- **Execução dupla automática:** a cada resposta copiada no `watch`, o `ponte.py` executa **`tests_auto.py` primeiro** (validando instantaneamente imports, contratos entre módulos divididos, sinais e fórmulas com dados sintéticos) e **`run.py` em seguida**, devolvendo os dois resultados prontos no `=== RETORNO_PONTE ===`.

### Engrenagem 7 — Blindagem Tripla de Segurança para o `I:\` e Seus Códigos
1. **Guardião Runtime (`_ponte/guardiao_runtime/sitecustomize.py`):** injetado via `PYTHONPATH` em toda execução, intercepta `builtins.open`, `os.*` e `shutil.*` dentro do Python e **bloqueia na hora qualquer tentativa de escrita, remoção ou renomeação fora da pasta local do projeto no `C:\`**. Mesmo que a IA errasse um caminho, o `I:\` é fisicamente intocável.
2. **Bloqueio estático + Snapshot binário para Access:** barra SQL destrutivo (`INSERT/UPDATE/DELETE/DROP/...`) antes de salvar o `.py`, orienta cópia binária pura (`rb`) de `.accdb`/`.mdb` para `_cache_entrada/` antes de abrir com `pyodbc` (`ReadOnly=1`, zero trava `.laccdb` na rede) e mascara senhas automaticamente.
3. **Validação `ast.parse` + Cofre `_ponte/historico/` (`undo`):** rejeita código truncado ou com erro de sintaxe antes de tocar nos seus arquivos e guarda snapshot completo a cada rodada.
