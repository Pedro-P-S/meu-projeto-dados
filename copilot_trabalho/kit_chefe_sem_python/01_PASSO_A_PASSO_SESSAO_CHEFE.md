# 01 — Guia Completo da Sessão ao Lado da Chefe (Sem Python, Ela no Comando)

> **Regra de Ouro da Sessão:** **ELA fica no teclado e no mouse 100% do tempo.** Você senta ao lado apenas como navegador. Quando ela mesma cria a pasta fixa, dita o problema por voz, responde `"sim"` na entrevista `/grill` e vê a ferramenta rodando na máquina dela em minutos, acontece o estalo real de autonomia.

---

## 1. Por Que Iniciantes Acham que "IA Não Resolve Meu Problema" (Seu Diagnóstico em 1 Minuto)

Quase sempre que um gestor tenta usar o Copilot sozinho e acha que "não funciona", ele caiu em um destes **4 erros invisíveis** (que este roteiro elimina):

1. **Deixou o seletor de modelo no `Auto` (ou entrou num Agente engessado):** o modelo padrão tenta adivinhar tudo rápido demais. No **Chat Principal**, vocês vão selecionar manualmente **Claude → Opus 5.5** para a entrevista e arquitetura (e **Sonnet 5.5** quando quiserem gerar um arquivo `.html` ou Power Query grande com rapidez).
2. **Pediu a solução em 1 frase vaga, sem entrevista:** quando alguém pede *"cruza essas planilhas e monta o controle"*, existem 10 regras de negócio implícitas na cabeça da pessoa; a IA chuta e erra metade. Aqui usamos a sua adaptação da skill **`/grill` (Matt Pocock)** para o **Opus 5.5** entrevistar sua chefe antes de construir qualquer coisa.
3. **Pediu para o chat calcular 50.000 linhas lá dentro da conversa:** chat de IA não é calculadora de planilha gigante — se jogar 50 mil linhas no chat, ele estoura limite, trunca ou erra soma. **O segredo que parece mágica para iniciantes:** mostrar para a IA apenas o **cabeçalho + 5 a 10 linhas** (ou um print) e pedir para a IA **construir o motor exato que roda no computador dela** (no Power Query do Excel ou num Mini-Aplicativo visual `.html` no navegador Edge), processando 100.000 linhas localmente com precisão matemática de 100%!
4. **Buscou arquivos soltos pelo `/` do OneDrive:** a busca do OneDrive fatia planilhas e documentos em pedaços desconexos. Aqui usamos **pasta local fixa** ou anexo direto pelo **botão de clipe** (apenas para documentos curtos/amostras).

---

## 2. Passo 0 — Criar a Pasta Fixa do Projeto (2 Minutos, Antes de Abrir o Copilot)

Para que ela **nunca precise ficar procurando e selecionando arquivos toda vez que for rodar** a ferramenta no mês que vem:

1. Peça para **ela criar uma pasta fixa** dedicada a esse trabalho no disco local `C:\` (ex.: `C:\Projetos_IA\nome-do-problema\`).
   - *Regra de segurança:* **nunca** criar essa pasta misturada dentro da pasta oficial de produção no `I:\`. Se os arquivos originais moram no `I:\`, eles continuarão lá **100% intocados (somente-leitura)**, ou ela colocará cópias na pasta local.
2. Dentro dessa pasta do projeto, peça para ela criar **2 subpastas** com estes nomes exatos:
   - `entrada` *(onde ficam as planilhas/arquivos locais de entrada do mês — se a leitura for direto de uma pasta fixa do `I:\`, essa pasta `entrada` fica pronta para arquivos auxiliares)*
   - `saida` *(onde todos os relatórios, CSVs limpos ou PDFs gerados serão salvos)*
3. Peça para ela clicar na barra de endereço do Windows Explorer dentro da pasta do projeto e copiar o caminho (`Ctrl+C`, ex.: `C:\Projetos_IA\conciliacao-mensal`).
   - Vocês vão colar esse caminho na Mensagem 1 do Copilot: **todo código Power Query, `.html` ou VBA gerado já vai nascer assumindo automaticamente essa pasta fixa!**

---

## 3. Passo 1 — Abrir o Chat Principal e Explicar Falando (`Win + H`) (3 Minutos)

1. Peça para ela abrir o **Microsoft 365 Copilot Chat** principal no navegador (**não** abra nem crie Agente, para o seletor de modelos continuar visível no topo).
2. No seletor de modelos no canto superior (`Auto`), peça para ela escolher **Claude → Opus 5.5**.
3. Abra o arquivo [`02_PROMPT_GRILL_INICIANTE.md`](./02_PROMPT_GRILL_INICIANTE.md) aqui no GitHub, peça para ela clicar no ícone de **Copiar** do bloco do prompt e colar (`Ctrl+V`) na caixa de mensagem do Copilot *(ainda sem apertar Enter)*.
4. Nas duas últimas linhas do prompt colado:
   - Em `MINHA PASTA FIXA DO PROJETO:`, ela cola o caminho da pasta criada no Passo 0 (e, se houver uma pasta fixa do `I:\` de onde os dados originais serão lidos em modo somente-leitura, informa junto).
   - Em `MEU PROBLEMA / DESAFIO:`, mostre o atalho **`Win + H`** (ditado por voz nativo do Windows). Peça para ela **falar naturalmente por 45 a 90 segundos**, como se estivesse explicando a tarefa para um analista novo:
     - *O que ela recebe hoje (quais arquivos, telas ou documentos);*
     - *O que dá trabalho braçal, demora horas ou parece impossível automatizar;*
     - *O que ela gostaria de ter pronto no final.*
5. **Se já houver arquivo de exemplo na hora:**
   - Se for um documento Word/PDF curto ou planilha pequena (< 500 linhas): ela pode anexar pelo **botão de clipe**.
   - Se for **planilha grande (> 5.000 linhas)** ou sistema interno: **NÃO suba o arquivo inteiro no chat!** Peça para ela copiar apenas o **cabeçalho + 10 linhas** do Excel e colar no texto, ou tirar um print da tela com **`Win + Shift + S`** e colar (`Ctrl+V`).
6. Ela aperta **Enter**.

---

## 4. Passo 2 — A Entrevista `/grill` em Linguagem de Negócio (5 a 10 Minutos)

Como foi a sua apresentação da skill *Grilling* (Matt Pocock adaptada ao chat-only) que gerou essa sessão, o prompt [`02_PROMPT_GRILL_INICIANTE.md`](./02_PROMPT_GRILL_INICIANTE.md) coloca o **Opus 5.5** exatamente nesse método (árvore de decisões por fronteira + modelagem de domínio), traduzido para zero jargão técnico:

1. **O Opus não sai despejando solução genérica:** ele resume em 2 linhas o que entendeu e faz apenas **2 a 4 perguntas da fronteira atual** neste formato:
   - `❓ Q1 - <Título curto da decisão>: <Explicação simples + caso de borda concreto>`
   - `➡️ Recomendação: <Sugestão prática pensada para que responder "sim" aceite>`
2. **Afiação de termos ambíguos com exemplos reais:** se ela falar *"data"*, *"saldo"* ou *"duplicado"*, o Opus desafia com um exemplo concreto (*"Se o contrato 123 aparecer duas vezes no mês com valores diferentes, somamos os dois ou vale apenas a última data?"*) e monta um **Glossário curto do projeto** para não sobrar ambiguidade.
3. **Como ela responde:** peça para ela responder do jeito mais curto possível (`"sim"`, ou `"1 sim, 2 não — usa a data de liquidação, 3 sim"` — pode usar `Win + H` de novo!).
4. **Fechamento da entrevista:** quando não restar nenhuma ponta solta, o Opus entrega o **Consolidado do Entendimento** (Regras confirmadas + Glossário + Escolha da Melhor Rota Sem Python abaixo) e **para esperando o `"pode construir"` dela**.

---

## 5. Passo 3 — Escolher a Rota e Rodar na Máquina Dela (15 a 20 Minutos)

Confira com ela se a rota recomendada pelo Opus é a melhor para o problema e peça para ela responder **`"pode construir"`** *(dica: se for gerar um Mini-App `.html` longo de 400+ linhas e quiserem geração bem rápida sem risco de limite do Opus, vocês também podem abrir um chat novo no **Sonnet 5.5** colando o Consolidado + a Carta correspondente de [`03_CARTAS_NA_MANGA_CHEFE.md`](./03_CARTAS_NA_MANGA_CHEFE.md))*:

| Tipo de Problema da Chefe | Melhor Rota Sem Python | O Que ELA Faz na Máquina Dela (Guiada pelos 5 Cliques da IA) |
|---|---|---|
| **Limpar, padronizar, juntar ou conciliar planilhas** (da pasta `entrada\` ou do `I:\`) todo mês/semana | **Rota A — Robô "1 Clique Atualizar Tudo" no Excel (Power Query `M` + Fórmulas PT-BR)** | 1. Abre um Excel em branco e salva na pasta fixa do projeto (`Painel_Automatico.xlsx`).<br>2. Clica em **Dados → Obter Dados → De Outras Fontes → Consulta em Branco → Editor Avançado**.<br>3. Apaga as 4 linhas padrão, cola o código `M` da IA (que já aponta direto para `PASTA_PROJETO\entrada\` ou `I:\...` em modo 100% somente-leitura!) e clica em **Concluído → Fechar e Carregar**.<br>4. **Mágica para os próximos meses:** ela só joga o arquivo novo na pasta `entrada\` (ou deixa no `I:\`), abre a planilha e clica em **Dados → Atualizar Tudo**! |
| **Validador visual, simulador de regras, comparador lado a lado, triagem ou calculadora interativa** | **Rota B — Mini-Aplicativo Visual Offline em 1 Arquivo `.html`** *(abre no navegador Edge, zero instalação!)* | 1. Abre o **Bloco de Notas** do Windows e cola o código HTML completo da IA.<br>2. Clica em **Arquivo → Salvar como**, navega até a pasta fixa do projeto, muda *Tipo* para **Todos os arquivos (`*.*`)** e digita o nome **entre aspas**: `"Ferramenta.html"`.<br>3. Dá duplo clique em `Ferramenta.html` → abre uma tela bonita no **Microsoft Edge**!<br>4. Ela testa no botão *"Carregar Exemplo"*, depois copia os dados reais do Excel (`Ctrl+C`), cola no aplicativo (`Ctrl+V`) e clica em **Baixar Resultado para Excel (`.csv`)** salvando em `saida\`. |
| **Cruzar normativos, contratos, políticas, relatórios longos ou montar parecer executivo sem alucinar** | **Rota C — Auditoria Documental Rastreável no Chat (`Opus 5.5`)** | 1. Anexa os `.docx` / `.xlsx` / `.pdf` relevantes direto pelo **botão de clipe** do chat.<br>2. O Opus devolve: bullets executivos, **Matriz Comparativa citando Cláusula/Seção/Aba/Linha literal** (escrevendo *"Não consta no documento"* onde for omisso, zero invenção!) e lista de perguntas para cobrar das áreas.<br>3. Ela copia a tabela pronta com 1 clique para o Word ou Excel na pasta `saida\`. |
| **Quebrar 1 planilha em 30 PDFs separados na pasta `saida\` ou preparar 30 e-mails personalizados** | **Rota D — Botão VBA Seguro no Excel** | 1. No Excel, aperta **`Alt + F11`** → menu **Inserir → Módulo** → cola a macro gerada.<br>2. A macro já salva todos os PDFs direto na subpasta fixa `saida\` ou abre os e-mails apenas em **Rascunhos do Outlook** (com trava `.Display` / `.Save`, **proibido `.Send` automático** para ela revisar antes de enviar!). |

---

## 6. Passo 4 — Checklist Anti-Travamento Ao Vivo (Para Você Brilhar ao Lado Dela)

Se qualquer um destes detalhes acontecer durante o teste na máquina dela, você já tem a saída imediata:

- **Armadilha do Bloco de Notas salvando `Ferramenta.html.txt`:** lembre-a de mudar *Tipo* para **Todos os arquivos (`*.*`)** e colocar o nome **entre aspas duplas**: `"Ferramenta.html"`.
- **A TI bloqueou macros `.xlsm` (VBA) no Excel dela:** não perca nem 1 minuto tentando desbloquear política de segurança! Diga no chat: *"Macros VBA estão bloqueadas pela TI; converta essa solução para Power Query (Rota A) ou para um Mini-Aplicativo `.html` offline (Rota B)"*. Ambos rodam livres em 100% dos PCs corporativos com Office e Edge.
- **Acentos quebrados (`Ã§`, `Ã£`) ou tudo numa coluna só ao abrir `.csv` no Excel BR:** o prompt [`02_PROMPT_GRILL_INICIANTE.md`](./02_PROMPT_GRILL_INICIANTE.md) e a [`03_CARTAS_NA_MANGA_CHEFE.md`](./03_CARTAS_NA_MANGA_CHEFE.md) já exigem **UTF-8 com BOM (`\uFEFF`) + separador ponto-e-vírgula (`;`)**. Se algum download vier com vírgula, é só pedir: *"Ajuste a exportação CSV para incluir BOM UTF-8 (`\uFEFF`) e separador `;` para Excel PT-BR"*.
- **Fórmula do Excel deu erro de sintaxe:** peça na hora: *"Meu Excel está em Português do Brasil: reescreva a fórmula trocando vírgulas por ponto-e-vírgula (`;`) e usando os nomes de funções em PT-BR (`PROCX`, `SEERRO`, `SOMASES`, `FILTRO`)"*.
- **Deu qualquer janela de erro no Excel, Power Query ou Edge:** **não pegue o mouse dela!** Ensine o reflexo que vai destravá-la para sempre quando você não estiver por perto:
  1. Ela aperta **`Win + Shift + S`** e seleciona o pedaço da tela com o erro;
  2. Vai no Copilot, aperta **`Ctrl+V` + Enter**;
  3. A IA lê a imagem do erro em português e entrega a correção exata.

---

## 7. Passo 5 — Fechamento de Ouro (Últimos 2 Minutos da Sessão)

Quando a solução funcionar na tela dela, peça para ela mandar esta última mensagem no chat:

```text
Funcionou perfeitamente! Gere agora um mini-manual de 8 linhas ("Como usar no próximo mês") para eu salvar num arquivo LEIAME.txt dentro da minha pasta fixa do projeto, explicando onde coloco os arquivos novos, onde clico para atualizar e onde sai o resultado.
```

Ela salva esse `LEIAME.txt` dentro da pasta fixa que ela mesma criou. Pronto: ela sai da sessão com um problema real resolvido pela própria mão e com uma ferramenta reaproveitável todo mês.
