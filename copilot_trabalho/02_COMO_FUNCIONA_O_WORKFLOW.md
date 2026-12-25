# 02 — Como Funciona o Workflow (Explicação da Arquitetura)

Este documento explica **por que** o workflow foi desenhado assim para contornar a janela de contexto pequena do Microsoft 365 Copilot corporativo sem perder a inteligência dos modelos (Sonnet 5.5, Opus 5.5 e GPT 6.2).

---

## 1. O Problema Raiz: Por Que o Copilot Se Perdia Tanto?

Em ferramentas como o Claude Code ou chats com 1 milhão de tokens, a IA lê todos os arquivos sob demanda. No **Copilot Chat corporativo**, há três gargalos severos:
1. **Janela efetiva curta por conversa:** quando você anexa um Excel inteiro, uma lei grande ou um script único de 2.500 linhas, 80% a 100% da memória útil estoura já na 1ª ou 2ª mensagem.
2. **Troca de chat manual era destrutiva:** como o contexto estourava rápido, você precisava abrir outro chat — mas lá a IA não sabia quais decisões tinham sido tomadas, não tinha os códigos anteriores e pedia os arquivos grandes tudo de novo (entrando num ciclo sem fim).
3. **Atualizar documento de contexto "na mão" falha:** pedir para a IA resumir o contexto no fim da conversa depende de ela ainda lembrar da conversa (justamente quando ela já esqueceu!) e te obrigava a copiar e colar texto toda hora.

---

## 2. Como as 5 Engrenagens Automáticas Resolvem Isso

```
[Fontes Gigantes no PC / I:\]                  [Copilot Chat (Agente c/ Prompt Fixo)]
  ├── Excel 50 MB  ──(ponte.py raiox)──┐                 │            ▲
  └── Lei 500 págs ──(ponte.py lei)────┤                 │ Resposta:  │ Ctrl+V enxuto:
                                       ▼                 │ ARQUIVO /  │ RETORNO_PONTE ou
                            CATALOGO_FONTES.md           │ PATCH +    │ PACOTE_CONTINUIDADE
                            (~300-800 tokens!)           │ ESTADO     │ (<= 4.500 tokens!)
                                       │                 ▼            │
                                       └──────► [ ponte.py (no C:\) ] ┘
                                                  ├── Atualiza CONTEXTO_PROJETO.md sozinho
                                                  ├── Faz backup em _ponte/historico/ (undo)
                                                  ├── Roda run.py c/ Guardião Read-Only (I:\ blindado)
                                                  └── Cobra divisão se algum .py passar de 250 linhas
```

### Engrenagem 1 — Destilação Permanente de Fontes Grandes (`CATALOGO_FONTES.md`)
Em vez de jogar megabytes no chat:
- **`ponte.py raiox`** lê suas planilhas/CSVs localmente (somente leitura) e extrai apenas o esqueleto que a IA realmente precisa para programar: nome das abas, nome exato das colunas, tipo de dado, `%` de nulos e 2 exemplos curtos (ocultando senhas). Uma planilha de 100.000 linhas vira **15 linhas de texto (~200 tokens)**.
- **`ponte.py lei`** varre localmente PDFs, DOCXs, HTMLs ou TXTs de 500 páginas, pontua os parágrafos pela concentração das suas palavras-chave (ignorando acentos) e recorta **apenas os 3 a 5 artigos relevantes (~400 tokens)**.
- Ambos ficam gravados em `CATALOGO_FONTES.md` na pasta do projeto. Quando você troca de chat, esse catálogo enxuto já vai junto automaticamente — **você nunca mais reimporta nem o Excel nem a Lei**.

### Engrenagem 2 — Memória Viva Sem Copiar e Colar (`# === ESTADO ===` → `CONTEXTO_PROJETO.md`)
O prompt do Agente ([`03_PROMPT_AGENTE_COPILOT.md`](./03_PROMPT_AGENTE_COPILOT.md)) obriga a IA a terminar toda resposta com 3 a 6 linhas curtas (`# === ESTADO ===` com `ETAPA_ATUAL`, `PROXIMO_PASSO`, `NOVA_REGRA`, `ROTA_DESCARTADA`).
- Quando você copia a resposta da IA, o `ponte.py` intercepta esse bloco, atualiza `Etapa Atual` e `Próximo Passo` no lugar (sem acumular lixo histórico) e adiciona regras novas sem duplicar em `CONTEXTO_PROJETO.md`.
- Resultado: `CONTEXTO_PROJETO.md` está **sempre atualizado na última mensagem**, nunca passa de ~70 linhas e você nunca precisa abrir esse arquivo.

### Engrenagem 3 — Modularização Automática em 250 Linhas (`run.py` + módulos)
Um arquivo de 2.500 linhas consome ~42.000 tokens. Dez módulos de 200 linhas consomem ~2.500 tokens cada — e você só precisa carregar no chat o módulo que está sendo editado agora!
- **Dupla trava automática:**
  1. O prompt instrui a IA a criar sempre um `run.py` como ponto único de entrada e dividir responsabilidades em módulos ≤ 250 linhas (`io_fontes.py`, `regras.py`, `saida_excel.py`, `autoteste.py`).
  2. Se qualquer `.py` passar de **250 linhas**, o próprio `ponte.py` injeta automaticamente `ALERTA_MODULARIZACAO_OBRIGATORIA` dentro do `=== RETORNO_PONTE ===`, obrigando a IA a fatiar o arquivo na rodada seguinte sem você precisar pedir.
  3. Mesmo quando a IA edita apenas um módulo auxiliar (ex.: `regras.py`), o `ponte.py` sabe que deve executar o `run.py` para testar o projeto de ponta a ponta.

### Engrenagem 4 — Orçamento Estrito na Troca de Chat (`ponte.py novo` <= 4.500 tokens)
Quando você roda `python ponte.py novo` para abrir um chat limpo, ele **não** despeja cegamente todos os arquivos se o projeto estiver grande:
1. Inclui sempre `CONTEXTO_PROJETO.md` + `CATALOGO_FONTES.md` + último resultado de execução;
2. Inclui o **Mapa AST** de todos os `.py` (nomes das funções e linhas — custa quase nada em tokens e impede a IA de esquecer que um módulo existe);
3. Preenche o restante do orçamento de **4.500 tokens** com o **código completo apenas dos arquivos mais relevantes no momento** (1º arquivo que deu erro no último traceback, 2º últimos arquivos editados, 3º `run.py`).
4. Módulos antigos que já estão prontos e estáveis ficam resumidos pelo Mapa AST. Se a IA precisar mexer num deles, ela te pede `python ponte.py trecho nome_modulo.py` e recebe na hora.

### Engrenagem 5 — Segurança Tripla (Código e Dados Corporativos)
1. **Guardião Runtime (`sitecustomize.py`):** bloqueia dentro do interpretador Python qualquer tentativa de escrita, exclusão ou renomeação fora da pasta local do projeto no `C:\` (proteção matemática para o `I:\`).
2. **Pré-validação antes de gravar:** se o Copilot cortar uma resposta na metade ou gerar erro de sintaxe Python, o `ponte.py` recusa sobrescrever seu arquivo bom e já devolve o erro no `Ctrl+V` para a IA corrigir.
3. **Cofre de histórico (`_ponte/historico/`):** toda gravação guarda backup com data/hora. `python ponte.py undo` desfaz na hora.

---

## 3. Qual Modelo Escolher no Seletor do Copilot

- **Sonnet 5.5 (Seu modelo principal — ~80% das mensagens):** mais rápido, econômico em texto, segue `# === ARQUIVO:`, `# === PATCH:` e `# === ESTADO ===` com precisão cirúrgica e raramente estoura o limite de resposta.
- **Opus 5.5 (Planejamento inicial e bugs difíceis):** ótimo na 1ª mensagem de um projeto novo (ou após `ponte.py lei` numa regra contábil/jurídica complexa) para desenhar a lógica antes de codar, ou quando o Sonnet errar 2 vezes seguidas o mesmo cálculo.
- **GPT 6.2 / Sol:** útil para tirar dúvidas rápidas sobre documentos do Office ou fórmulas DAX/Excel fora do projeto Python.
