# 01 — Passo a Passo Direto (Manual de Operação Rápido)

Este é o guia **direto ao ponto** ("faça isso, não faça aquilo") para trabalhar todos os dias sem atrito.

---

## Respostas Rápidas para Suas Dúvidas Principais

- **Onde crio a pasta do projeto? No `C:\`, no `I:\` ou no OneDrive?**
  Sempre no **disco local `C:\`** (ex.: `C:\Users\SEU_USUARIO\Projetos\conciliacao-carteira\`). **NUNCA** crie no `I:\` nem no OneDrive.
- **O que eu coloco dentro da pasta do projeto quando começo?**
  **Apenas 1 arquivo:** o [`ponte.py`](./ponte.py). Mais nada. Todo o resto (`run.py`, módulos `.py`, `CONTEXTO_PROJETO.md`, `CATALOGO_FONTES.md`, `_ponte/`) é criado sozinho pelo `ponte.py`.
- **Preciso colocar arquivos de prompt dentro da pasta do projeto?**
  **NÃO.** O prompt fica salvo **uma única vez** lá dentro do Agente que você cria no navegador do Copilot.
- **Preciso colar algum prompt em toda mensagem?**
  **NÃO.** Dentro do Agente, você fala normalmente (ex.: *"adicione validação de nulos na coluna X"* ou apenas cola o `=== RETORNO_PONTE ===`).
- **Preciso pedir para a IA atualizar o documento de contexto?**
  **NÃO.** Toda resposta da IA já vem com um rodapé `# === ESTADO ===` e o `ponte.py` atualiza `CONTEXTO_PROJETO.md` **automaticamente** a cada mensagem sem você tocar no arquivo.

---

## Parte A — Configuração Única (Você só faz 1 vez na vida)

1. Abra o **Microsoft 365 Copilot** no navegador do trabalho.
2. Crie um **Novo Agente** (ex.: `Engenheiro Python Dados`).
3. Abra o arquivo [`03_PROMPT_AGENTE_COPILOT.md`](./03_PROMPT_AGENTE_COPILOT.md), copie o bloco de instruções e cole no campo **Instruções (Instructions)** do Agente. Salve.
   *(Não precisa vincular pasta do OneDrive ao Agente.)*

---

## Parte B — Começando um Projeto Novo do Zero

### Passo 1: Criar a pasta local no `C:\`
1. Crie uma pasta vazia em `C:\Users\SEU_USUARIO\Projetos\nome-do-projeto\`.
2. Copie apenas o arquivo [`ponte.py`](./ponte.py) para dentro dessa pasta.
3. Abra o **PowerShell** nessa pasta (no Explorer do Windows, clique na barra de endereço da pasta, digite `powershell` e dê Enter).

### Passo 2: Cadastrar fontes grandes ANTES de abrir o chat (Opcional, quando tiver Excel ou Lei)
*Nunca suba planilhas inteiras nem PDFs/DOCXs de 500 páginas no chat do Copilot!*

- **Se o projeto vai ler Excel ou CSV (no `I:\` ou `C:\`):**
  ```powershell
  python ponte.py raiox "I:\Caminho\Planilha_Grande.xlsx"
  ```
  *(Pode passar também o caminho de uma pasta inteira! Ele lê só cabeçalhos/tipos/2 exemplos em modo 100% read-only e grava um resumo minúsculo em `CATALOGO_FONTES.md`.)*

- **Se o projeto depende de uma Lei, Resolução ou Manual grande (`.pdf`, `.docx`, `.html`, `.txt` de 500 páginas):**
  ```powershell
  python ponte.py lei "C:\Caminho\Resolucao_500_paginas.pdf" "atraso, 90 dias, RAOC"
  ```
  *(Ele garimpa localmente só a página/artigos que falam desses termos e grava ~40 linhas em `CATALOGO_FONTES.md`.)*

### Passo 3: Ligar o modo automático e abrir o 1º Chat
1. Se o projeto usa senha de banco (ex.: Oracle), guarde-a só na memória desta janela do PowerShell (opcional):
   ```powershell
   $s = Read-Host "Senha" -AsSecureString; $env:CONCILIACAO_SENHA = [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($s))
   ```
2. Gere o pacote inicial pro seu `Ctrl+V` e já ligue a escuta automática:
   ```powershell
   python ponte.py novo
   python ponte.py watch
   ```
3. Vá no navegador, abra o seu **Agente no Copilot** (selecione **Opus 5.5** para planejar o início ou **Sonnet 5.5** para já codar), dê **`Ctrl+V`** e escreva embaixo o que você quer construir.

---

## Parte C — Como Trabalhar Mensagem a Mensagem (O Loop Diário)

Com o `python ponte.py watch` rodando no PowerShell (ou apertando `F5` no `ponte.py` aberto no Spyder):

1. **A IA respondeu com código?** Clique no botão **Copiar** da resposta do Copilot.
2. **Aguarde ~2 segundos** (você ouvirá **1 bip** ao detectar e **2 bips** ao terminar — ou aperte **F5** no Spyder se não estiver usando o `watch`).
   *Sozinho, o `ponte.py` fez backup da versão anterior, aplicou os arquivos/patches, atualizou `CONTEXTO_PROJETO.md`, rodou `run.py` com bloqueio anti-escrita no `I:\`, verificou se algum `.py` passou de 250 linhas e colocou o resultado no seu `Ctrl+V`.*
3. **Na caixa de mensagem do Copilot:** aperte **`Ctrl+V` + Enter** (ou escreva junto alguma observação sua).

Só isso. Zero abrir arquivo para colar código, zero editar documento de contexto.

---

## Parte D — O Que Fazer ao Trocar de Chat (ou no Dia Seguinte)

Sentiu que o Copilot ficou lento, repetitivo ou passou de ~8–10 mensagens? **Não peça resumo para a IA no chat velho!** Tudo já está salvo no seu disco.

1. No terminal do `ponte.py` (se estiver no `watch`, aperte `Ctrl+C` uma vez para ir ao menu ou rode):
   ```powershell
   python ponte.py novo
   ```
   *(Isso monta um pacote cirúrgico de **no máximo ~4.500 tokens** contendo: `CONTEXTO_PROJETO.md` + `CATALOGO_FONTES.md` com seus Excels e Leis + Mapa de todos os `.py` + código dos módulos ativos + último resultado, já copiado direto para o seu `Ctrl+V`!)*
2. Volte para o modo automático: `python ponte.py watch`.
3. No navegador, clique em **Novo Chat** dentro do seu Agente do Copilot.
4. Dê **`Ctrl+V`** (ou, se preferir anexar arquivo, clique no **clipe** e anexe `_ponte/CHAT_NOVO_ENXUTO.docx`), escreva 1 frase do que quer fazer agora e dê **Enter**.

Pronto: troca de chat concluída em **4 segundos**, sem reimportar nenhum Excel nem Lei e gastando mínimo contexto!

---

## Cola Rápida de Comandos Extras (Se Precisar)

| Situação | Comando no PowerShell |
|---|---|
| A IA quebrou algo e quero voltar à versão anterior | `python ponte.py undo` |
| A IA pediu para ver uma função/módulo que ficou fora do foco | `python ponte.py trecho nome_arquivo_ou_funcao` |
| Entrou uma planilha nova no meio do projeto | `python ponte.py raiox "I:\nova_planilha.xlsx"` *(e dê `Ctrl+V` no chat)* |
| Preciso consultar outro artigo de uma lei grande no meio do projeto | `python ponte.py lei "C:\lei.pdf" "Art. 15, provisao"` *(e dê `Ctrl+V` no chat)* |
