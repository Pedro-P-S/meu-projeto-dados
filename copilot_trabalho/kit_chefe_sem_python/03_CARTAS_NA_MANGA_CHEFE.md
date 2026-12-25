# 03 — Cartas na Manga para a Fase de Construção (Sem Python)

Prompts prontos caso vocês queiram ir direto para uma ferramenta específica após a entrevista `/grill`. Todos assumem a **pasta fixa** criada por ela para nunca precisar selecionar arquivos manualmente a cada uso.

---

## Carta A — Robô "1 Clique Atualizar Tudo" no Excel via Power Query (Use com **Sonnet 5.5**)

```markdown
Construa a consulta completa em **Power Query (linguagem M)** para o meu **Excel em Português do Brasil**.

Regras obrigatórias:
1. **Pasta fixa automática:** assuma a minha pasta fixa de projeto abaixo (`PASTA_PROJETO` definida logo na 1ª linha do `let`), lendo os arquivos da subpasta `entrada\` (ou do caminho de rede fixo informado) de forma **100% somente-leitura**, sem eu precisar selecionar arquivos toda vez.
2. **Padrão Brasileiro (`"pt-BR"`):** trate datas (`DD/MM/AAAA`), números com vírgula (`1.234,56`), espaços extras (`Text.Trim`) e linhas em branco.
3. **Guia para eu mesma colar:** entregue o bloco pronto para o **Editor Avançado** e abaixo os **5 cliques exatos** no Excel em português (*Dados → Obter Dados → De Outras Fontes → Consulta em Branco → Editor Avançado*), mostrando como depois eu só clico em **Atualizar Tudo**.

PASTA_PROJETO: [CAMINHO DA PASTA FIXA]
COLUNAS E REGRA DEFINIDA: [RESUMO OU CABEÇALHO + 5 LINHAS]
```

---

## Carta B — Mini-Aplicativo Visual Offline em 1 Arquivo `.html` (Use com **Sonnet 5.5**)

```markdown
Construa a ferramenta visual completa em **1 ÚNICO arquivo `.html` 100% offline** para eu salvar na minha pasta fixa do projeto e abrir com duplo clique no navegador Microsoft Edge.

Requisitos técnicos obrigatórios:
1. **Zero links externos/CDNs (`https://...`):** coloque todo HTML, CSS e JS puro no mesmo arquivo para não ser bloqueado pelo firewall da empresa.
2. **Cola direto do Excel (`Ctrl+V`):** aceite colar tabelas copiadas direto do Excel (separadas por Tab) ou carregar `.csv` da minha pasta `entrada\`, reconhecendo números brasileiros (`1.234,56`) e datas `DD/MM/AAAA`. Inclua botão **"Carregar Exemplo"** para testarmos em 1 clique.
3. **Painel claro:** cards de resumo no topo, busca, filtros e tabela destacando divergências/alertas por cor.
4. **Exportação perfeita para Excel BR:** botão de download `.csv` gravando obrigatoriamente com **BOM UTF-8 (`\uFEFF`) e separador `;`** (sugerindo salvar na subpasta `saida\`).
5. No final, dê os 4 passos exatos para eu salvar pelo Bloco de Notas na minha pasta fixa usando `"Ferramenta.html"` entre aspas (*Tipo: Todos os arquivos*).

REGRA DO APLICATIVO: [O QUE VALIDAR / COMPARAR / SIMULAR]
```

---

## Carta C — Auditoria Rastreável de Documentos / Normativos (Use com **Opus 5.5**)

```markdown
Analise com rigor os arquivos que anexei pelo botão de clipe:
1. **Zero Alucinação:** use apenas o que está escrito nos anexos. Se algo não constar explicitamente, escreva **"Não consta no documento"**.
2. **Citação exata:** em cada item, informe entre parênteses `(Arquivo + Cláusula/Seção/Aba/Linha)` e cite o trecho curto entre aspas.
3. Entregue: (1) **5 bullets críticos de decisão**, (2) **Tabela Comparativa pronta para copiar para o Excel/Word** na minha pasta `saida\`, e (3) **Lista de pontos omissos/ambíguos** para questionar a área responsável.

OBJETIVO DA ANÁLISE: [DESCREVA AQUI]
```
