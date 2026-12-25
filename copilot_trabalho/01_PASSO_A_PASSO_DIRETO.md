# 01 — Passo a Passo Direto (Manual de Operação Rápido)

Este é o manual direto ("faça isso, não faça aquilo") para o seu setup com **Microsoft 365 Copilot Chat Principal (com seletor livre de modelos: Sonnet 5.5, Opus 5.5, GPT-6.2 Sol) + Python local**.

---

## Respostas Rápidas para Suas Dúvidas

- **Vou usar Agente no Copilot?**
  **NÃO.** Você vai usar sempre o **Chat Principal do Copilot**, porque só lá o seletor de modelos (`Opus 5.5`, `Sonnet 5.5`, `GPT-6.2 Sol`) fica livre para você escolher.
- **Preciso ficar copiando e colando arquivo de prompt ao abrir um chat?**
  **NÃO.** O comando `python ponte.py novo` **já monta a Mensagem 1 inteira no seu `Ctrl+V`** (com o Prompt Inicial + a Senha-Canário + o Contexto atualizado + só as 2–3 tabelas filtradas do projeto + o código atualizado).
- **Preciso mandar algum prompt nas mensagens seguintes (Mensagem 2, 3, 4...)?**
  **NÃO.** A partir da Mensagem 2 você só conversa normal ou cola o `=== RETORNO_PONTE ===`.
- **Onde crio a pasta do projeto? No `C:\`, no `I:\` ou no OneDrive?**
  Sempre no **disco local `C:\`** (ex.: `C:\Users\SEU_USUARIO\Projetos\nome-do-projeto\`). **Nunca** no `I:\` nem no OneDrive.
- **O que eu coloco dentro da pasta do projeto ao começar?**
  **Só 1 arquivo:** o [`ponte.py`](./ponte.py). Na primeira execução ele cria sozinho as subpastas fixas `entrada/`, `fontes_regras/`, `saida/`, `_cache_entrada/` e `_ponte/`, e **todo código Python gerado pela IA já assume essa pasta fixa** (sem nunca abrir janela pedindo para você selecionar arquivo toda vez!).
- **Como saber quando o Copilot resumiu/compactou a conversa para eu trocar de chat?**
  A IA não sabe contar os próprios tokens (ela inventa se você perguntar). Por isso, o `ponte.py` usa **duas travas automáticas reais**:
  1. **Senha-Canário (`CANARIO_SESSAO`):** vai na Mensagem 1 e a IA é obrigada a devolvê-la em toda resposta. No instante em que o Copilot resume a conversa por baixo dos panos, o código some da Mensagem 1 e o `ponte.py` dispara **3 bips + alerta vermelho** avisando para trocar de chat!
  2. **Hodômetro Real no Terminal:** mostra a cada rodada quanto já foi gasto dos **150.000 tokens seguros** (antes do gatilho de ~80% dos 200.000–272.000 tokens do M365 Copilot).

---

## Passo 1 — Começando um Projeto Novo do Zero

1. Crie uma pasta vazia em `C:\Users\SEU_USUARIO\Projetos\nome-do-projeto\` e copie apenas o [`ponte.py`](./ponte.py) para dentro dela.
2. Abra o **PowerShell** nessa pasta (clique na barra de endereço da pasta no Explorer, digite `powershell` e dê Enter).
3. *(Opcional)* Se o projeto usa arquivos de regras/leis ou o seu dicionário geral do Data Warehouse, você pode jogá-los dentro da subpasta `fontes_regras/` (ou passar o caminho deles).
4. Se o projeto usa senha de banco (ex.: Oracle), defina só na memória desta sessão do PowerShell para não precisar redigitar a cada rodada:
   ```powershell
   $s = Read-Host "Senha" -AsSecureString; $env:CONCILIACAO_SENHA = [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($s))
   ```
5. Prepare a Mensagem 1 no seu `Ctrl+V`:
   ```powershell
   python ponte.py novo
   ```
6. Abra o **Copilot Chat Principal** no navegador, **escolha o modelo no topo** (use **Opus 5.5** para entrevistar/desenhar o início ou **Sonnet 5.5** para já codar), dê **`Ctrl+V`**, escreva o objetivo do projeto na última linha e aperte **Enter**.

---

## Passo 2 — Passando Metadados do DW, Planilhas ou Leis de 500 Páginas (Só 1 Vez!)

Para não poluir os próximos chats com centenas de tabelas do Data Warehouse ou 500 páginas de lei:

- **Seu Dicionário Gigante do Data Warehouse (centenas de tabelas → guardar só as 2 ou 3 usadas):**
  - *Opção A (filtrar localmente por palavra-chave):*
    ```powershell
    python ponte.py dw "C:\caminho\dicionario_dw.xlsx" "emprestimo, parcela, raoc"
    ```
    Cole (`Ctrl+V`) no chat.
  - *Opção B (anexar/colar na Conversa 1):* como a Conversa 1 tem 200K+ tokens livres, você pode mostrar o metadado na Conversa 1; a Regra 3 do prompt obriga a IA a emitir `# === FONTES_PROJETO ===` contendo **apenas as 2 ou 3 tabelas e colunas realmente usadas**. O `ponte.py` grava só essas 2–3 tabelas em `CATALOGO_FONTES.md`, e nas próximas conversas **nunca mais entra o resto do DW**!
- **Planilha Excel / CSV grande no `I:\` ou `entrada/`:**
  ```powershell
  python ponte.py raiox "I:\pasta\planilha.xlsx"
  ```
  Extrai só cabeçalhos/tipos/2 exemplos (100% read-only) pro `Ctrl+V` e salva em `CATALOGO_FONTES.md`.
- **Lei / Resolução / Manual de 500 páginas (`.pdf`, `.docx`, `.html`, `.txt`):**
  ```powershell
  python ponte.py lei "Resolucao_4966.pdf" "atraso, 90 dias, RAOC"
  ```
  *(Se o arquivo estiver em `fontes_regras/`, basta o nome!)* Recorta só os artigos relevantes (~50 linhas) pro `Ctrl+V` e salva em `CATALOGO_FONTES.md`.

---

## Passo 3 — O Loop Automático Durante a Conversa

Deixe rodando no PowerShell:
```powershell
python ponte.py watch
```
*(Ou use `F5` na aba do `ponte.py` no Spyder).*

A cada resposta da IA no Copilot:
1. Clique no botão **Copiar** da resposta da IA.
2. Em ~2 segundos você ouve **1 bip** e depois **2 bips**: o `ponte.py` salvou backup, aplicou os arquivos/patches, atualizou `CONTEXTO_PROJETO.md` sozinho, conferiu a Senha-Canário, rodou `run.py` (com autotestes e bloqueio anti-escrita no `I:\`) e colocou o resultado no seu `Ctrl+V`.
3. No Copilot, dê **`Ctrl+V` + Enter**.

---

## Passo 4 — Trocando de Chat (Quando o Canário/Hodômetro Avisar ou no Dia Seguinte)

Tocou **3 bips graves** (`🔴 ALERTA: O COPILOT COMPACTOU`), o hodômetro passou de ~85% (`~127.000 tokens`), ou você quer trocar entre **Opus 5.5** e **Sonnet 5.5** num chat limpo?

1. No PowerShell, aperte `Ctrl+C` para pausar o `watch` (vai pro menu) ou rode:
   ```powershell
   python ponte.py novo
   python ponte.py watch
   ```
2. No navegador, clique em **Novo Chat** no Copilot Principal e **selecione o modelo desejado no topo**.
3. Dê **`Ctrl+V`** (ele já cola o Prompt Inicial + novo Canário + `CONTEXTO_PROJETO.md` + só as 2–3 tabelas/leis do `CATALOGO_FONTES.md` + até ~35.000 tokens do seu código atualizado!), escreva 1 linha e dê **Enter**.

Zero perda, zero reimportar DW ou lei de 500 páginas, e sobram mais de **115.000 a 220.000 tokens livres** para trabalhar!
