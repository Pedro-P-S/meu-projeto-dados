# 03 — Cartas na Manga para a Fase de Construção (Sem Python)

Estes 4 prompts ficam prontos caso vocês queiram abrir um chat limpo (por exemplo no **Claude Sonnet 5.5** para gerar código longo bem rápido, ou no **Opus 5.5** para auditoria documental) logo após fechar o **Consolidado do Grill**, ou caso a TI bloqueie uma rota e vocês queiram virar a chave em 10 segundos. Todos já obrigam o uso da **pasta fixa** criada por ela.

---

## Carta A — Robô "1 Clique Atualizar Tudo" no Excel via Power Query (Use com **Sonnet 5.5** ou **Opus 5.5**)

```markdown
Construa a consulta completa e definitiva em **Power Query (linguagem M)** para o meu **Excel em Português do Brasil**.

Regras técnicas obrigatórias:
1. **Pasta fixa automática (zero seleção manual):** defina `PASTA_PROJETO` logo na 1ª linha do `let` com o caminho abaixo, lendo os arquivos de `entrada\` (ou do caminho fixo do `I:\` informado) de forma **100% somente-leitura**, para que nos próximos meses eu só precise clicar em **Dados → Atualizar Tudo**.
2. **Padrão Brasileiro (`"pt-BR"`):** trate explicitamente datas `DD/MM/AAAA`, números com vírgula decimal (`1.234,56`), textos com zeros à esquerda (CPF/CNPJ/contratos como `type text`), espaços extras (`Text.Trim`) e linhas totalmente vazias.
3. **Código completo sem omissões:** entregue o bloco `let ... in ...` inteiro pronto para copiar e colar.
4. **Guia de 5 cliques em português:** abaixo do código, mostre exatamente onde clico no Excel PT-BR (*Dados → Obter Dados → De Outras Fontes → Consulta em Branco → Editor Avançado*) e como salvo a planilha na minha pasta fixa do projeto.

PASTA_PROJETO: [COLE O CAMINHO DA PASTA FIXA]
COLUNAS DE ENTRADA E REGRAS FECHADAS:
[COLE AQUI O CONSOLIDADO DO GRILL + CABEÇALHO E 5 LINHAS DE EXEMPLO]
```

---

## Carta B — Mini-Aplicativo Visual Offline em 1 Arquivo `.html` (Use com **Sonnet 5.5**)

```markdown
Construa a ferramenta visual completa em **1 ÚNICO arquivo `.html` 100% offline** para eu salvar na minha pasta fixa do projeto e abrir com duplo clique no navegador **Microsoft Edge**.

Requisitos técnicos invioláveis:
1. **100% Offline / Zero CDNs externos:** coloque todo HTML, CSS moderno e JavaScript puro embutidos no mesmo arquivo. **PROIBIDO** importar qualquer link externo (`https://...`), para nunca ser bloqueado pelo firewall corporativo.
2. **Entrada prática para quem usa Excel:**
   - Área para **colar tabelas copiadas direto do Excel (`Ctrl+V`, separadas por Tab)** e botão para selecionar arquivo `.csv`/`.txt` da minha subpasta `entrada\`.
   - Reconheça automaticamente números no formato brasileiro (`1.234,56` e `-1.234,56`) e datas `DD/MM/AAAA`.
   - Inclua um botão **"Carregar Dados de Exemplo"** que preenche um caso fictício realista em 1 clique para validarmos na hora.
3. **Painel executivo claro:** cards de resumo no topo (totais, batidos, divergentes), busca rápida, filtro por status e tabela destacando divergências/alertas por cor clara e legível.
4. **Exportação perfeita para o Excel BR:** botão **"Baixar Resultado para Excel (.csv)"** gravando obrigatoriamente **BOM UTF-8 (`\uFEFF`) + separador ponto-e-vírgula (`;`)** e números formatados com vírgula decimal, orientando salvar na subpasta `saida\`.
5. **Guia de salvamento à prova de erro:** no final, dê os 4 passos exatos para eu salvar pelo **Bloco de Notas** dentro da minha pasta fixa mudando *Tipo* para **Todos os arquivos (`*.*`)** e digitando `"Ferramenta.html"` entre aspas.

PASTA_PROJETO: [COLE O CAMINHO DA PASTA FIXA]
REGRAS E COLUNAS DO APLICATIVO:
[COLE AQUI O CONSOLIDADO DO GRILL]
```

---

## Carta C — Auditoria Rastreável de Documentos / Normativos / Contratos (Use com **Opus 5.5**)

```markdown
Analise com rigor de auditoria os documentos que anexei pelo botão de clipe desta mensagem.

Regras invioláveis anti-alucinação:
1. **Fidelidade estrita ao texto anexado:** use exclusivamente o que está escrito nos arquivos anexados. Para qualquer item que não esteja explícito, escreva literalmente **"Não consta no documento"** (proibido supor ou completar com conhecimento externo).
2. **Rastreabilidade total:** em toda afirmação ou linha da tabela, informe `(Nome do Arquivo | Cláusula/Artigo/Seção ou Aba/Linha)` e cite entre aspas o trecho curto decisivo.
3. **Estrutura da entrega (pronta para eu copiar para Word/Excel na minha pasta `saida\`):**
   - **Bloco 1 — Resumo Executivo:** os 5 pontos mais críticos para tomada de decisão;
   - **Bloco 2 — Matriz Completa Rastreável:** tabela estruturada pronta para colar no Excel/Word;
   - **Bloco 3 — Lacunas, Contradições e Riscos:** lista objetiva de pontos ambíguos ou omissos já redigidos como perguntas prontas para enviarmos à área responsável.

FOCO DA AUDITORIA / PERGUNTAS QUE PRECISO RESPONDER:
[DESCREVA AQUI]
```

---

## Carta D — Macro VBA Segura para Gerar PDFs em `saida\` ou Rascunhos no Outlook (Use com **Sonnet 5.5**)

```markdown
Construa uma Macro VBA limpa, comentada em português e 100% segura para o meu Excel corporativo.

Travas obrigatórias de segurança:
1. **Pasta fixa automática:** use a constante `PASTA_PROJETO` no topo apontando para minha pasta fixa abaixo, lendo apenas em modo leitura e gravando todos os PDFs/arquivos gerados exclusivamente dentro de `PASTA_PROJETO & "\saida\"` (criando a pasta se não existir e sem nunca sobrescrever arquivos de `entrada\` ou do `I:\`).
2. **Trava de Outlook (se houver e-mail):** use exclusivamente `.Display` ou `.Save` para deixar os e-mails prontos na pasta **Rascunhos** para minha conferência humana (**ESTRITAMENTE PROIBIDO usar `.Send`**).
3. **Tratamento de erros amigável:** inclua `On Error GoTo TrataErro` exibindo `MsgBox` clara em português indicando a linha/arquivo se algo falhar, e mensagem final informando quantos itens foram gerados em `saida\`.
4. **Guia em 5 passos:** explique exatamente onde aperto `Alt + F11`, *Inserir → Módulo*, como salvo como `.xlsm` na pasta fixa e como rodo no botão *Macros (`Alt + F8`)*. *(Observação: se a TI bloquear macros `.xlsm`, avise como alternativa imediata usar Power Query ou `.html` offline).*

PASTA_PROJETO: [COLE O CAMINHO DA PASTA FIXA]
O QUE A MACRO DEVE GERAR:
[COLE AQUI O CONSOLIDADO DO GRILL]
```
