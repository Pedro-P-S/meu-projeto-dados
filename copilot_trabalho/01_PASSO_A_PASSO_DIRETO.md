# 01 — Passo a Passo Direto (Manual de Operação Rápido)

Este é o guia operacional direto ("onde criar cada pasta, o que colocar lá dentro, o que digitar e quando trocar de chat") para trabalhar no **Chat Principal do Microsoft 365 Copilot** (com seletor livre entre **Claude Opus 5.5**, **Claude Sonnet 5.5** e **GPT-6.2 Sol**) + **Python local**.

---

## Respostas Diretas para Todas as Suas Dúvidas do Dia a Dia

- **Vou usar Agente no Copilot?**
  **NÃO.** Use sempre o **Chat Principal do Copilot**, porque Agentes travam o modelo e escondem o seletor. No Chat Principal você escolhe livremente **Opus 5.5** (entrevista `/grill`, arquitetura, leis difíceis), **Sonnet 5.5** (implementação rápida e refatoração) ou **GPT-6.2 Sol** (segunda opinião).
- **Onde eu crio a pasta do projeto? No `C:\`, no `I:\` ou no OneDrive?**
  Sempre no **disco local `C:\`** (ex.: `C:\Users\SEU_USUARIO\Projetos\nome-do-projeto\`). **Nunca** crie o projeto dentro do `I:\` nem sincronizado no OneDrive (e nunca peça para o Copilot gravar arquivos no OneDrive).
- **O que eu preciso colocar dentro da pasta do projeto ao começar?**
  **Apenas 1 arquivo:** o [`ponte.py`](./ponte.py). Você **não** precisa copiar arquivos `.md` de prompt para lá, porque o prompt completo já está embutido dentro do `ponte.py`.
- **Preciso ficar selecionando arquivo ou digitando caminho toda vez que rodar algo?**
  **NÃO.** Na 1ª execução o `ponte.py` cria automaticamente a estrutura fixa do projeto (`entrada/`, `entrada/caminhos_rede.txt`, `fontes_regras/`, `dicionario_dw/`, `saida/`, `_cache_entrada/`). Tanto os comandos do `ponte.py` (`raiox`, `lei`, `dw`) quanto todos os scripts Python gerados pela IA **assumem automaticamente essa pasta fixa** (janelas `filedialog` são proibidas no prompt!).
- **Tenho que colar algum prompt em toda mensagem (Mensagem 2, 3, 4...)?**
  **NÃO.** Só na **Mensagem 1** de cada chat (que o comando `python ponte.py novo` já monta inteira no seu `Ctrl+V`). Da Mensagem 2 em diante, você só conversa normal ou cola o `=== RETORNO_PONTE ===`.
- **Como eu sei a hora exata de trocar de chat se a IA não vê os próprios tokens?**
  O `ponte.py` monitora por fora com **duas travas automáticas reais**:
  1. **Tabela-Canário Anti-Eco (`T01..T40`):** na Mensagem 1 vão 40 códigos diferentes (`T01`, `T02`, `T03`...). A cada rodada o `ponte.py` cobra o próximo código inédito (assim a IA é obrigada a ler literalmente a Mensagem 1 e não consegue trapacear copiando da resposta anterior!). No segundo em que o Copilot resume a Mensagem 1 por baixo dos panos, a IA perde o código e o `ponte.py` dispara **3 bips graves + alerta vermelho** mandando trocar de chat.
  2. **Hodômetro Local de 160.000 Tokens:** soma localmente tudo o que entrou e saiu do chat atual e avisa preventivamente aos 85% (~136K tokens), antes do gatilho de ~80% da janela de 200K–272K tokens.

---

## Estrutura Automática da Pasta Fixa do Projeto

Ao rodar o `ponte.py` pela primeira vez em `C:\Users\SEU_USUARIO\Projetos\meu-projeto\`, ele cria sozinho:

```text
C:\Users\SEU_USUARIO\Projetos\meu-projeto\
├── ponte.py                     <-- Único arquivo que você coloca ao criar o projeto!
├── entrada\
│   ├── (planilhas/CSVs locais)  <-- Jogue arquivos locais de entrada aqui...
│   └── caminhos_rede.txt        <-- ...OU cole aqui (1 por linha) os caminhos fixos do I:\!
├── fontes_regras\               <-- Jogue aqui PDFs/DOCX/TXT de leis e manuais (mesmo de 500 páginas)
├── dicionario_dw\               <-- Jogue aqui seu Excel/CSV de metadados gerais do Data Warehouse
├── saida\                       <-- Onde os relatórios finais gerados pelo Python aparecem
├── _cache_entrada\              <-- Cópias binárias locais automáticas p/ ler Access/Excel do I:\ sem trava
├── CONTEXTO_PROJETO.md          <-- Memória viva atualizada SOZINHA a cada resposta da IA
├── CATALOGO_FONTES.md           <-- Guarda SÓ as tabelas usadas no projeto + regras/leis INTEGRAIS
├── run.py                       <-- Ponto único de execução criado pela IA (sem pedir caminhos!)
└── tests_auto.py                <-- Suíte automática (< 3s) criada pela IA e rodada sozinha pela ponte!
```

> **Dica para dicionário único do DW:** se você tem 1 arquivo gigante de metadados do DW (~100+ tabelas) que serve para *todos* os seus projetos, não precisa nem copiar para cada pasta: basta colocar o caminho dele uma vez em `DICIONARIO_DW_PADRAO` no topo do seu `ponte.py` base (ou jogar na subpasta `dicionario_dw/`).

---

## Passo 1 — Começando um Projeto Novo (2 Minutos)

1. Crie a pasta local `C:\Users\SEU_USUARIO\Projetos\nome-do-projeto\` e coloque o [`ponte.py`](./ponte.py) dentro.
2. Abra o **PowerShell** nessa pasta (clique na barra de endereço da pasta no Windows Explorer, digite `powershell` e aperte Enter).
3. *(Se usar arquivos do `I:\`)* Rode `python ponte.py novo` uma vez para ele criar as subpastas e anote os caminhos fixos do `I:\` (1 por linha) dentro de `entrada\caminhos_rede.txt` — ou jogue seus arquivos em `entrada\`, `fontes_regras\` e `dicionario_dw\`.
4. *(Se usar senha de banco Oracle/DW)* Guarde a senha só na memória desta janela do PowerShell para não redigitar a cada rodada (o `ponte.py` mascara qualquer senha automaticamente antes de ir pro `Ctrl+V`):
   ```powershell
   $s = Read-Host "Senha" -AsSecureString; $env:CONCILIACAO_SENHA = [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($s))
   ```
5. Gere a Mensagem 1 completa direto para a sua área de transferência:
   ```powershell
   python ponte.py novo
   ```
6. Abra o **Chat Principal do Copilot**, selecione **Claude → Opus 5.5** no topo, aperte **`Ctrl+V`**, escreva em 2–5 linhas o objetivo do projeto lá no final e dê **Enter**.

---

## Passo 2 — Alimentando DW (~100+ Tabelas), Planilhas Grandes e Leis de 500 Páginas (Sem Digitar Caminhos!)

Como tudo está nas subpastas fixas do projeto, você **não precisa passar caminhos de arquivo** e faz isso **apenas 1 vez no projeto**:

### A) Seu Metadado Geral do Data Warehouse (~100+ Tabelas → Guardar Só as Usadas no Projeto, Sem Teto Fixo!)
- No PowerShell, filtre pelas palavras do assunto (ele acha sozinho o arquivo dentro de `dicionario_dw/`):
  ```powershell
  python ponte.py dw "emprestimo, parcela, liquidacao"
  ```
  *(Se quiser ver primeiro a lista enxuta de todas as ~100+ tabelas disponíveis, rode apenas `python ponte.py dw`).*
- Dê **`Ctrl+V`** no chat.
- **O pulo do gato automático:** mesmo que você mostre dezenas de tabelas candidatas na Conversa 1 (onde sobram 200K tokens), a Regra 3A obriga a IA a devolver um bloco `# === FONTES_PROJETO ===` contendo **somente as tabelas e colunas realmente usadas pelo projeto (quantas forem necessárias — 2, 6, 10..., sem limite fixo!)**, ou `# === FONTES_PROJETO: nome_tabela ===` se precisar acrescentar mais tabelas depois. O `ponte.py` salva apenas as tabelas do projeto em `CATALOGO_FONTES.md` e descarta o restante das ~100 tabelas — **nas conversas seguintes, zero poluição!**

### B) Planilhas Excel / CSVs Grandes (`entrada/` ou `entrada/caminhos_rede.txt`)
- Rode sem precisar passar caminho:
  ```powershell
  python ponte.py raiox
  ```
- Ele varre em modo **100% somente-leitura** tudo o que estiver em `entrada/` e listado em `entrada/caminhos_rede.txt`, extrai abas, tipos, `% nulos`, `min/max`, cardinalidade e 5 linhas reais de amostra, copia pro `Ctrl+V` e grava em `CATALOGO_FONTES.md`. Dê **`Ctrl+V`** no chat.

### C) Leis, Resoluções e Normativos de até 500 Páginas (`fontes_regras/`)
- Jogue o `.pdf`, `.docx`, `.html` ou `.txt` da lei em `fontes_regras/` e rode só com os termos que procura:
  ```powershell
  python ponte.py lei "atraso, 90 dias, congelamento, POS"
  ```
- Ele lê as 500 páginas localmente e recorta **parágrafos completos ao redor dos artigos encontrados (`±2` parágrafos inteiros, até 220 linhas, sem cortar nenhuma frase ou exceção no meio!)** direto para o seu `Ctrl+V`.
- E assim que a IA interpretar a regra/fórmula com você no chat, ela emite `# === CONHECIMENTO_PROJETO: nome_da_regra ===` com a **regra e exceções na íntegra**, que o `ponte.py` grava permanentemente em `CATALOGO_FONTES.md` para nunca mais se perder em nenhum resumo ou troca de chat!

---

## Passo 3 — O Loop Automático de Desenvolvimento e Teste (`watch`)

Deixe ligado no PowerShell:
```powershell
python ponte.py watch
```
*(Se preferir pelo Spyder, basta deixar `ponte.py` aberto e apertar `F5`).*

O seu trabalho em cada rodada resume-se a **2 cliques**:
1. Quando a IA terminar de responder no Copilot, clique no ícone **Copiar** da resposta dela.
2. Em 1 a 3 segundos você ouve **1 bip agudo** (recebeu) e depois **2 bips rápidos** (terminou):
   - O `ponte.py` conferiu o código inédito da **Tabela-Canário (`T01`, `T02`...)**;
   - Fez backup completo em `_ponte/historico/`;
   - Aplicou os blocos `# === ARQUIVO:` / `# === PATCH:` (validando sintaxe antes de gravar);
   - Gravou sozinho `# === ESTADO ===`, `# === FONTES_PROJETO ===` e `# === CONHECIMENTO_PROJETO ===` no disco;
   - Rodou **automaticamente** `tests_auto.py` (testando contratos, fórmulas e divisões de módulos `.py` com zero interação sua!) e em seguida `run.py` (sob o Guardião Runtime que bloqueia escrita fora da pasta do projeto);
   - Já colocou o `=== RETORNO_PONTE ===` (com o próximo desafio `Txx` + hodômetro + saída dos testes e da execução) no seu `Ctrl+V`!
3. Volte na janela do Copilot e aperte **`Ctrl+V` + Enter**.

*(Se alguma mudança da IA quebrar algo e você quiser voltar exatamente como estava na rodada anterior em 1 segundo: rode `python ponte.py undo`).*

---

## Passo 4 — Trocando de Chat Sem Perder Absolutamento Nada (`novo`)

Quando você deve trocar de chat?
- Se ouvir **3 bips graves** (`🔴 ALERTA: O COPILOT COMPACTOU / RESUMIU A CONVERSA!`);
- Se o Hodômetro no terminal avisar **`🟠 ATENÇÃO PREVENTIVA`** (> 85% dos 160.000 tokens seguros);
- Ou sempre que quiser alternar de **Opus 5.5** (planejamento) para **Sonnet 5.5** (codificação rápida) ou retomar o projeto no dia seguinte.

**O que fazer (leva 10 segundos):**
1. No PowerShell, aperte `Ctrl+C` para pausar o `watch` e rode:
   ```powershell
   python ponte.py novo
   python ponte.py watch
   ```
2. No navegador, clique em **Novo Chat** no Copilot Principal e **escolha o modelo no seletor do topo**.
3. Aperte **`Ctrl+V`** (ele cola até **55.000 tokens** estruturados: Prompt Inicial + nova Tabela-Canário `T01..T40` + `CONTEXTO_PROJETO.md` atualizado + só as tabelas selecionadas do projeto + todas as leis/regras integrais salvas em `CONHECIMENTO_PROJETO` + seu código Python completo atualizado!), escreva 1 linha (`"Continue do próximo passo"`) e dê **Enter**.

Sobram mais de **105.000 a 215.000 tokens limpos** no chat novo, sem nunca reimportar planilha gigante, DW inteiro ou PDF de 500 páginas.
