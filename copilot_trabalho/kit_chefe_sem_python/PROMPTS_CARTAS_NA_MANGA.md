# 4 Prompts "Cartas na Manga" (Zero Python — Prontos para Copiar e Colar)

Use estes prompts durante a sessão ao lado dela (e deixe-os salvos para ela usar depois).

---

## Carta 1 — O Destravador Universal (Use no Minuto 1 com **Opus 5.5**)
*Ideal para começar qualquer problema que ela trouxer, mesmo se ela explicar de forma confusa ou ditando por voz (`Win + H`).*

```markdown
Quero resolver um problema real do meu trabalho, mas NÃO tenho Python instalado e não programo. Tenho apenas Windows corporativo, Excel (em Português do Brasil), Word, Outlook e navegador Microsoft Edge. Meus arquivos originais não podem correr nenhum risco de serem alterados ou apagados.

Ainda NÃO tente entregar a solução final agora. Primeiro atue como um consultor sênior:
1. Resuma em 2 linhas simples o que você entendeu do meu problema.
2. Me faça no máximo 3 perguntas diretas (sem jargão de TI), já dizendo qual opção você recomenda em cada uma.
3. Me diga qual é o jeito mais simples e seguro de resolver isso no meu computador para que eu consiga usar sozinha depois (por exemplo: direto aqui no chat, consulta automática "Atualizar Tudo" no Power Query do Excel, fórmulas em PT-BR com `;`, ou um Mini-Aplicativo visual em 1 arquivo `.html` que abre no meu navegador Edge).

Meu problema é o seguinte:
[PEÇA PARA ELA DIGITAR OU DITAR COM WIN+H AQUI + ANEXE PRINT OU AMOSTRA PELO CLIPE]
```

---

## Carta 2 — Gerador de Robô "1 Clique" no Excel via Power Query (Use com **Sonnet 5.5**)
*Use quando o problema dela for juntar, limpar, padronizar ou cruzar planilhas/CSVs repetidamente sem risco de corromper originais no `I:\` e sem precisar de Macro VBA.*

```markdown
Crie uma automação completa em **Power Query (linguagem M)** para o meu **Excel em Português do Brasil** para resolver o cruzamento/limpeza abaixo.

Regras obrigatórias para funcionar de primeira na minha máquina:
1. **100% Somente-Leitura:** apenas leia os arquivos de origem (`File.Contents`), sem nunca alterar as origens.
2. **Fácil de ajustar o caminho:** coloque os caminhos dos arquivos/pastas logo nas primeiras linhas do código `let`, com nomes claros, para eu trocar fácil se mudar de pasta.
3. **Padrão Brasileiro (`"pt-BR"`):** converta datas (`DD/MM/AAAA`) e números com vírgula decimal (`1.234,56`) explicitamente usando cultura `"pt-BR"`, aplicando `Text.Trim` e limpando linhas em branco ou cabeçalhos repetidos.
4. **Entrega à prova de erro:** me dê o código completo pronto para colar no **Editor Avançado** do Power Query e, logo abaixo, um passo a passo de **no máximo 5 cliques exatos** com os nomes dos botões do Excel em Português (começando em *Aba Dados → Obter Dados → De Outras Fontes → Consulta em Branco*), explicando como depois eu só clico em **Atualizar Tudo**.

Amostra das colunas/linhas das minhas planilhas e regra do que preciso cruzar/calcular:
[COLE AQUI O CABEÇALHO + 5 A 10 LINHAS DE EXEMPLO OU UM PRINT DA TELA]
```

---

## Carta 3 — Mini-Aplicativo Visual Offline em 1 Arquivo `.html` (Use com **Sonnet 5.5**)
*A carta mais impressionante da sessão! Cria em 30 segundos uma ferramenta visual com cara de sistema moderno que roda no navegador Edge com duplo clique, sem instalar nada, sem internet e aceitando `Ctrl+C` / `Ctrl+V` direto do Excel.*

```markdown
Construa uma ferramenta visual interativa completa em **1 ÚNICO arquivo `.html`** para eu salvar na minha Área de Trabalho e abrir no navegador Microsoft Edge.

Requisitos técnicos obrigatórios (ambiente corporativo com firewall):
1. **100% Offline e Autocontido:** coloque todo o HTML, CSS e JavaScript puro dentro deste único arquivo. **PROIBIDO** usar links externos/CDNs da internet (`https://...`), pois o firewall da empresa bloqueia.
2. **Entrada super fácil para quem usa Excel:** crie áreas claras onde eu possa **colar tabelas direto do Excel (`Ctrl+V`, separado por Tab)** — além de botão opcional para carregar `.csv` — detectando cabeçalhos automaticamente e aceitando números brasileiros (`1.234,56` e `-1.234,56`) e datas `DD/MM/AAAA`.
3. **Visual limpo e executivo:** mostre cards de resumo no topo (totais, batidos, divergentes), filtros rápidos, busca instantânea e tabela com destaque visual claro (verde = OK, vermelho/amarelo = divergência ou alerta). Inclua um botão **"Carregar Exemplo de Teste"** para podermos testar a tela em 1 clique.
4. **Exportação perfeita para Excel Brasil:** inclua botão **"Baixar Resultado para Excel (.csv)"** gravando obrigatoriamente com **BOM UTF-8 (`\uFEFF`) e separador ponto-e-vírgula (`;`)**, para abrir com duplo clique no Excel em português sem quebrar acentos e já em colunas.
5. No final, explique em 4 passos simples como salvo no Bloco de Notas usando `"NomeDaFerramenta.html"` entre aspas (Tipo: *Todos os arquivos*) e abro no Edge.

O que esta ferramenta precisa fazer / validar / comparar:
[DESCREVA A REGRA DE NEGÓCIO OU O QUE ELA QUER VALIDAR/COMPARAR]
```

---

## Carta 4 — Auditoria de Documentos, Normativos, Contratos ou Relatórios (Use com **Opus 5.5**)
*Use quando o desafio dela for analisar `.docx` ou `.xlsx` complexos anexados pelo botão de clipe (comparar versões, achar furos contra uma norma, resumir riscos para diretoria).*

```markdown
Analise com rigor técnico os arquivos que anexei pelo clipe, seguindo estas regras estritas contra erros:

1. **Zero Invenção (Fidelidade Absoluta):** use exclusivamente o que está escrito nos arquivos anexados. Se algum item, prazo, valor ou regra não aparecer explicitamente no texto, escreva **"Não consta no documento"** — nunca presuma nem complete de cabeça.
2. **Rastreabilidade:** para cada ponto levantado, cite entre parênteses **qual arquivo + seção/cláusula/aba/linha** comprova aquela informação, além de um trecho curto literal entre aspas.
3. **Formato Executivo Pronto para Uso:**
   - **Bloco 1 — Resumo Direto (5 bullets):** os pontos mais críticos que exigem minha decisão ou atenção imediata.
   - **Bloco 2 — Tabela Comparativa / Matriz de Análise:** colunas claras (Item / O que diz o Documento / Risco ou Divergência / Fonte Exata / Ação Recomendada), pronta para eu copiar e colar no Excel ou Word.
   - **Bloco 3 — Pontos Omissos ou Ambíguos:** perguntas que eu devo devolver para a área responsável antes de aprovar.

O meu objetivo específico com estes documentos é:
[DIGA O QUE ELA QUER DESCOBRIR, COMPARAR OU AUDITAR]
```
