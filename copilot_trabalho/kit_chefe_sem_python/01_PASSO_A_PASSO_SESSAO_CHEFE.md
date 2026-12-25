# 01 — Passo a Passo da Sessão com a Chefe (Ela no Teclado, Você ao Lado)

> **Princípio nº 1 desta sessão:** **ELA faz todos os cliques e digita/fala tudo no computador dela.** Você não toca no mouse — só guia ao lado. Quando ela mesma cria a pasta, fala com a IA e vê a ferramenta funcionando na mão dela, ela ganha autonomia real.

---

## Antes de Abrir o Copilot: A Pasta Fixa do Projeto (2 minutos)

Para que ela **nunca precise ficar procurando e selecionando arquivos toda vez que for rodar** a solução:

1. Peça para **ela criar uma pasta fixa** para esse problema (de preferência no `C:\`, ex.: `C:\Projetos_IA\nome-do-problema\`, ou numa subpasta exclusiva dela se precisar ficar na rede, **nunca misturada na pasta das planilhas originais de produção**).
2. Dentro dessa pasta do projeto, peça para ela criar **2 subpastas**:
   - `entrada` *(onde ela coloca cópias/arquivos do mês que vão ser lidos, ou de onde o Power Query vai buscar num caminho fixo)*
   - `saida` *(onde relatórios/resultados finais serão salvos)*
3. Peça para ela clicar na barra de endereço dessa pasta no Windows Explorer e **copiar o caminho** (ex.: `C:\Projetos_IA\fechamento-mensal`). Vocês vão colar esse caminho fixo na 1ª mensagem pro Copilot, assim **toda solução gerada já nasce apontando automaticamente para essa pasta!**

---

## Passo 1 — Abrir o Chat Principal com Seletor de Modelos (Sem Agente!)

1. Peça para ela abrir o **Microsoft 365 Copilot Chat** principal (não crie Agente, para vocês poderem escolher o modelo livremente no topo!).
2. No seletor de modelo lá em cima (`Auto`), peça para ela escolher **Claude → Opus 5.5** *(o melhor entrevistador para a etapa `/grill`)*.
3. Abra [`02_PROMPT_GRILL_INICIANTE.md`](./02_PROMPT_GRILL_INICIANTE.md) aqui no GitHub, peça para ela copiar o bloco e colar no chat.
4. No final do prompt colado:
   - Ela cola o **caminho da pasta fixa** que criou;
   - Ela aperta **`Win + H`** (ditado por voz do Windows) e **explica o problema falando naturalmente por 40–60 segundos** (e, se tiver planilha/documento pequeno ou print `Win + Shift + S`, cola junto — se for planilha grande de >5.000 linhas, cola só o cabeçalho + 10 linhas!).

---

## Passo 2 — A Entrevista `/grill` Adaptada para Negócios (5 a 10 minutos)

Como foi justamente a sua apresentação da skill *Grilling* (Matt Pocock adaptada ao chat-only) que despertou o interesse dela, o prompt [`02_PROMPT_GRILL_INICIANTE.md`](./02_PROMPT_GRILL_INICIANTE.md) coloca o **Opus 5.5** exatamente nesse modo, porém sem jargão de TI:

- O Opus **não chuta solução na 1ª mensagem**: ele mapeia a árvore de decisões e faz uma rodada curta no formato que você já conhece:
  - `❓ Q1 - <título simples>: ...`
  - `➡️ Recomendação: ... (responda "sim" para aceitar)`
- Ele desafia termos ambíguos com exemplos concretos do dia a dia (*"Quando a planilha A tem duas linhas para o mesmo contrato, somamos ou pegamos a mais recente?"*).
- Peça para **ela mesma responder** (`sim`, ou `1 sim, 2 faz de outro jeito` — pode usar `Win + H` de novo!).
- No fim da entrevista, o Opus entrega o **Resumo Fechado + A Melhor Rota Sem Python** e espera o `"pode construir"` dela.

---

## Passo 3 — Construir e Rodar na Máquina Dela (15 a 20 minutos)

Assim que ela responder `"pode construir"` (se for código longo de Power Query ou `.html`, pode continuar no Opus 5.5 ou trocar para **Sonnet 5.5** se quiser geração mais rápida sem risco de cortar):

| Se a rota escolhida foi... | O que ELA faz na máquina dela (guiada pelos 5 passos que a IA entrega) |
|---|---|
| **Rota A — Excel "1 Botão Atualizar" (Power Query)**<br>*(Limpar, juntar ou cruzar planilhas do `I:\` ou da pasta `entrada/`)* | 1. Abre um Excel novo e salva na pasta fixa do projeto.<br>2. Clica em **Dados → Obter Dados → De Outras Fontes → Consulta em Branco → Editor Avançado**.<br>3. Cola o código que a IA gerou (já apontando para a pasta fixa dela e 100% somente-leitura!).<br>4. Da próxima vez em diante, ela só abre esse Excel e clica em **Dados → Atualizar Tudo**! |
| **Rota B — Mini-Aplicativo Visual `.html` Offline**<br>*(Validador, simulador, comparador visual que abre no navegador Edge)* | 1. Abre o **Bloco de Notas**, cola o código da IA.<br>2. Clica em **Arquivo → Salvar como**, vai na pasta fixa do projeto, muda *Tipo* para **Todos os arquivos (`*.*`)** e salva com aspas: `"Ferramenta.html"`.<br>3. Dá duplo clique no arquivo → abre no **Edge**, cola tabelas direto do Excel com `Ctrl+V` e baixa o resultado pronto para a pasta `saida/`! |
| **Rota C — Auditoria de Documentos / Normativos / Parecer**<br>*(Cruzar `.docx` / `.xlsx` complexos sem alucinar)* | 1. Anexa os arquivos pelo **botão de clipe** (nunca buscando solto pelo OneDrive).<br>2. Recebe a matriz rastreável (citando cláusula/aba/linha exata) e copia direto para um Word/Excel na pasta `saida/`. |
| **Rota D — Botão VBA Seguro no Excel**<br>*(Quebrar planilha em vários PDFs na pasta `saida/` ou abrir Rascunhos no Outlook)* | 1. Aperta `Alt + F11` no Excel → *Inserir → Módulo* → cola o código (que já salva tudo automático na pasta fixa `saida/` ou em *Rascunhos* do Outlook para revisão, sem enviar nada sozinho!). |

---

## Passo 4 — Se Der Qualquer Erro ao Testar na Hora

Não tente consertar você mesmo no teclado dela! Mostre como **ela** resolve com a IA em 10 segundos:
1. Ela aperta **`Win + Shift + S`**, seleciona a mensagem de erro na tela do Excel/Edge;
2. Vai no chat do Copilot, aperta **`Ctrl+V` + Enter**;
3. A IA lê o print do erro e entrega o ajuste exato.

*(Se precisarem de prompts específicos para colar no meio da construção, abra [`03_CARTAS_NA_MANGA_CHEFE.md`](./03_CARTAS_NA_MANGA_CHEFE.md).)*
