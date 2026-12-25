# Roteiro Prático — Sentando ao Lado da Chefe (30 a 45 min)

Você prometeu para ela: *"Escolha um problema que você acha impossível resolver com IA e vamos resolver juntos."*
Este roteiro foi desenhado para dois objetivos ao mesmo tempo: **resolver o problema real dela na hora** e **deixar uma solução que ela consiga usar sozinha amanhã** (sem depender de Python nem de você).

---

## 1. Por que iniciantes acham que "IA não resolve problemas reais"?

Quase sempre por **4 erros invisíveis** que você vai corrigir nos primeiros 3 minutos:
1. **Pedem tudo numa frase vaga de 1 linha** → a IA chuta o contexto e devolve resposta genérica.
2. **Puxam arquivos grandes pelo OneDrive** → o Copilot fatia o arquivo (RAG) e perde metade dos dados. *(Solução: usar o **botão de clipe / upload local**, ou mandar só cabeçalho + 10 linhas quando a planilha for gigante).*
3. **Tentam fazer a IA processar 100 mil linhas dentro do chat** → qualquer chat estoura ou inventa número. *(Segredo que impressiona qualquer gestor: **"A IA não calcula as 100 mil linhas no chat; ela vê 10 linhas e constrói o motor dentro do seu Excel/Navegador para calcular as 100 mil linhas em 2 segundos com 100% de exatidão."**)*
4. **Recebem fórmula de Excel em inglês com vírgula (`=XLOOKUP(A1,B:B,C:C)`)** → dá `#NOME?` no Excel em português e a pessoa desiste achando que a IA errou.

---

## 2. Os Primeiros 5 Minutos ao Lado Dela (Efeito "Uau" Imediato)

1. **Crie o Agente dela em 1 minuto:** cole o prompt de [`PROMPT_AGENTE_CHEFE.md`](./PROMPT_AGENTE_CHEFE.md). Ele já obriga a IA a entrevistar em português simples, usar Excel PT-BR (`;`) e explicar cada clique.
2. **Ensine 2 atalhos nativos do Windows que mudam a vida de quem não gosta de digitar prompt:**
   - **`Win + H` (Ditado por voz do Windows):** clique na caixa do Copilot, aperte `Win + H` e peça para ela **contar o problema falando naturalmente por 40 segundos**, como se estivesse explicando para um analista novo.
   - **`Win + Shift + S` → `Ctrl+V` no chat (Print direto):** em vez de descrever uma planilha confusa ou mensagem de erro do sistema, recorte um pedaço da tela e dê `Ctrl+V` direto no Copilot.
3. **Escolha o modelo certo na frente dela:**
   - Comece no **Opus 5.5** para a **entrevista e desenho da solução** (ele entende nuances de negócio muito melhor).
   - Se a solução escolhida envolver código longo (um Mini-App `.html` ou Power Query grande), mude para **Sonnet 5.5** na hora de gerar o bloco final para ser rápido e não cortar na metade.

---

## 3. Árvore de Decisão: Qual Carta Tirar da Manga (Sem Python!)

Assim que ela contar o problema, encaixe-o em um destes **4 cenários**:

| O problema que ela trouxe | Melhor Ferramenta no PC dela | Como ela usa sozinha depois |
|---|---|---|
| **Cenário A — Planilhas repetitivas / Cruzamento / Limpeza**<br>*"Todo mês/dia baixo 3 relatórios bagunçados do sistema ou do `I:\` e levo horas cruzando e limpando no Excel."* | **Power Query no Excel**<br>*(Aba Dados → Consulta em Branco → Editor Avançado)* | Ela só salva o arquivo novo na pasta do mês e clica em **Dados → Atualizar Tudo** (1 clique, zero macro bloqueada, 100% somente-leitura no `I:\`). |
| **Cenário B — Ferramenta / Validador / Simulador que não existe**<br>*"Queria uma tela onde minha equipe colasse dados / comparasse duas listas / simulasse regras e já saísse mastigado."* | **Mini-App Visual em 1 Arquivo `.html`**<br>*(Salvo pelo Bloco de Notas na Área de Trabalho → abre no Edge)* | Ela dá duplo clique no ícone `.html` na Área de Trabalho, cola do Excel (`Ctrl+V`), vê tudo colorido com filtros e clica em **Baixar para Excel**. |
| **Cenário C — Documentos / Normativos / Auditoria / Parecer**<br>*"Tenho este contrato/normativo/relatório enorme e preciso achar todos os riscos, diferenças ou montar um plano executivo."* | **Opus 5.5 + Upload pelo Clipe (em 2 etapas)**<br>*(Etapa 1: extrair tabela com páginas; Etapa 2: cruzar/avaliar)* | Ela anexa os `.docx`/`.xlsx` pelo clipe no Agente e recebe tabelas prontas para colar no Word/PowerPoint sem alucinação. |
| **Cenário D — Gerar dezenas de arquivos / PDFs / E-mails por área**<br>*"Preciso quebrar esta planilha em 15 PDFs ou cobrar 20 áreas por e-mail com os números de cada uma."* | **Macro VBA Segura no Excel**<br>*(Alt + F11 → Módulo → Botão na planilha)* | Ela clica num botão grande na planilha; o Excel salva os PDFs numa pasta local ou abre os e-mails em **Rascunhos do Outlook** para ela revisar e clicar Enviar. |

---

## 4. Checklist Anti-Falha ao Vivo (Para Não Passar Vergonha na Frente Dela)

1. **Planilha grande (> 5.000 linhas):** **NÃO anexe a planilha inteira no chat!** Abra no Excel, selecione o cabeçalho + 10 linhas representativas (ou tire um print `Win + Shift + S`), cole no chat e diga onde o arquivo real fica (ex.: `I:\Relatorios\Base.xlsx`). Deixe o **Power Query** ou o **`.html` local** ler o arquivo grande direto na máquina dela.
2. **Armadilha do Bloco de Notas (`.html.txt`):** se forem criar o Mini-App `.html` (Cenário B), na janela *Salvar como* do Bloco de Notas, escolha **Tipo: Todos os arquivos (`*.*`)** e digite o nome **entre aspas**: `"Validador.html"`. Se não puser aspas, o Windows salva como `Validador.html.txt` e abre texto em vez do aplicativo no navegador!
3. **TI bloqueia Macros VBA (`.xlsm`):** se o antivírus/política da empresa bloquear VBA, **não perca tempo tentando destravar** — pivote imediatamente para **Power Query** (salva em `.xlsx` normal, nunca é bloqueado!) ou **Mini-App `.html` no navegador Edge** (também roda 100% local sem bloqueio de macro!).
4. **Caminhos do `I:\` no Power Query:** o Power Query (`Excel.Workbook(File.Contents("I:\..."), null, true)` ou `Csv.Document(File.Contents("I:\..."))`) é **nativamente somente-leitura** — risco zero de alterar ou corromper a planilha original na rede.

---

## 5. Como Fechar a Sessão com Chave de Ouro (Últimos 3 Minutos)

Antes de levantar da cadeira:
1. Peça para **ela mesma** fazer a última ação com o mouse (clicar em *Atualizar Tudo* no Excel, ou abrir o `.html` e colar uma tabela, ou fazer uma pergunta nova usando `Win + H` no Agente dela). Quando a pessoa executa com a própria mão, ela perde o medo.
2. Deixe salvos nos Favoritos / Bloco de Notas dela os prompts curtos de [`PROMPTS_CARTAS_NA_MANGA.md`](./PROMPTS_CARTAS_NA_MANGA.md).
