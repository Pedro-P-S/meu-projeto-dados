# -*- coding: utf-8 -*-
"""
ponte.py — Ponte Local ("Claude Code Caseiro") para Microsoft 365 Copilot Chat + Spyder
=======================================================================================
Calibrado para a licença corporativa Microsoft 365 Copilot (janela de 200.000 tokens no
Claude Sonnet 5.5 / Opus 5.5 e 272.000 tokens no GPT-6.2 Sol, usando o Chat Principal
com seletor livre de modelos — sem precisar de Agente fixo).

PASTA FIXA AUTO-DESCOBERTA (zero seleção manual de arquivos a cada comando!):
  entrada/                 -> planilhas/CSVs locais + `caminhos_rede.txt` (caminhos fixos do I:\\)
  fontes_regras/           -> leis, resoluções, manuais (.pdf, .docx, .html, .txt)
  dicionario_dw/           -> seu arquivo geral de metadados do Data Warehouse
  saida/                   -> relatórios finais gerados pelos scripts Python
  _cache_entrada/          -> cópias locais binárias read-only (proteção total de Access/Excel do I:\\)

COMANDOS RÁPIDOS (assumem automaticamente as pastas acima!):
- `python ponte.py`                   -> Menu interativo completo
- `python ponte.py novo`              -> Monta Mensagem 1 completa (Prompt + Tabela-Canário
                                         T01..T40 + Memória Integral + Código até 55K tokens) no Ctrl+V!
- `python ponte.py watch`             -> Modo Automático: escuta Ctrl+C, aplica código/memória,
                                         valida Tabela-Canário, roda `tests_auto.py` + `run.py`
                                         e devolve resultado no Ctrl+V!
- `python ponte.py raiox`             -> Varre automaticamente `entrada/` e `caminhos_rede.txt`
- `python ponte.py lei "termos"`      -> Garimpa artigos INTEIROS (sem cortar frases!) em `fontes_regras/`
- `python ponte.py dw "termos"`       -> Filtra tabelas/colunas em `dicionario_dw/` (ou sem termos = índice)
- `python ponte.py trecho modulo_fn`  -> Copia função ou arquivo específico pro Ctrl+V
- `python ponte.py undo`              -> Desfaz última alteração (restaura snapshot de `_ponte/historico/`)
- `python ponte.py autoteste`         -> Roda suíte completa de verificação interna da ponte
"""

from __future__ import annotations

import ast
import csv
import ctypes
import datetime as dt
import hashlib
import html
import json
import os
import random
import re
import shutil
import string
import subprocess
import sys
import tempfile
import time
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
import zlib
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as xml_escape

# ==============================================================================
# CONFIGURAÇÃO RÁPIDA (Assumida automaticamente na pasta deste projeto)
# ==============================================================================
BASE_DIR = Path(__file__).resolve().parent if "__file__" in globals() else Path.cwd()

CONFIG = {
    # Pasta fixa deste projeto no seu disco local (ex.: C:\Users\voce\Projetos\meu_proj)
    "PROJETO_DIR": BASE_DIR,

    # Caminho opcional de um dicionário geral do DW compartilhado entre vários projetos
    # (se vazio, procura automaticamente dentro de `./dicionario_dw/` do projeto)
    "DICIONARIO_DW_PADRAO": r"",

    # Script principal a rodar. Deixe "" para rodar automaticamente `tests_auto.py` + `run.py`!
    "SCRIPT_PRINCIPAL": "",

    # Argumentos opcionais passados ao script principal
    "ARGS_EXECUCAO": [],

    # Ação do botão F5 no Spyder quando o ponte.py é executado sem argumentos CLI:
    # "auto" | "novo" | "rodar" | "dw" | "raiox" | "lei" | "undo"
    "MODO_F5": "auto",
    "ARQUIVO_ALVO": r"",
    "TERMOS_BUSCA": "",

    # Janela real M365 Copilot: 200.000 (Claude Sonnet/Opus 5.5) a 272.000 (GPT-6.2 Sol).
    # O Copilot resume mensagens antigas perto de ~80%, então 160.000 é a margem segura.
    "LIMITE_SEGURO_CONVERSA_TOKENS": 160_000,

    # Orçamento para a Mensagem 1 de um Chat Novo: 55.000 tokens (~220.000 caracteres).
    # Carrega todo o código atualizado + regras e leis integrais sem compressão destrutiva,
    # deixando ainda ~105.000 a 215.000 tokens livres para trabalhar na conversa!
    "ORCAMENTO_TOKENS_CHAT_NOVO": 55_000,

    # Limiar equilibrado para sugerir divisão natural de arquivos Python (~450 linhas)
    "TETO_LINHAS_ARQUIVO_PY": 450,

    # Timeout máximo (segundos) por execução
    "TIMEOUT_SEGUNDOS": 180,

    # Limite de linhas de console enviadas no retorno rápido a cada rodada
    "MAX_LINHAS_RETORNO": 70,

    # Travas corporativas invioláveis
    "BLOQUEAR_SQL_ESCRITA": True,
    "BLOQUEAR_ESCRITA_REDE": True,

    "ARQUIVOS_FOCO": [],
    "PASTA_ESPELHO_ONEDRIVE": r"",
}

PROMPT_SISTEMA_EMBUTIDO = """Você é meu Arquiteto e Engenheiro Sênior de Dados, Python, SQL e BI.
AMBIENTE E CAPACIDADE:
- Rodo Python localmente no Windows (`C:\\`) dentro da **pasta fixa deste projeto** usando `ponte.py` (que lê sua resposta via Ctrl+C, faz backup, aplica arquivos/patches, grava memória permanente no disco, roda `tests_auto.py` + `run.py` com Guardião Runtime anti-escrita externa e devolve `=== RETORNO_PONTE ===`).
- Este Microsoft 365 Copilot é corporativo e homologado (janela de 200K–272K tokens): você PODE ver dados internos, esquemas do Data Warehouse, amostras reais, estatísticas e valores divergentes (exceto senhas/credenciais).

Siga rigorosamente estas 8 diretrizes:

### 1. DETECTOR INVIOLÁVEL DE COMPACTAÇÃO (TABELA-CANÁRIO POR TURNO `T01..T40`)
- Nesta Mensagem 1 há uma linha `TABELA_CANARIO_M1:` com 40 chaves únicas (`T01=... | T02=... | ... | T40=...`).
- Em cada mensagem, o `RETORNO_PONTE` dirá qual chave responder (ex.: `DESAFIO_CANARIO_M1: T04`; na 1ª resposta desta conversa responda `T01`).
- **Consulte literalmente a Mensagem 1 e informe em `# === ESTADO ===` apenas `CANARIO_M1: Txx=<CODIGO>`** (e na 1ª linha da resposta `🟢 CANÁRIO Txx: <CODIGO>`). **NUNCA copie a tabela inteira nas respostas**, para não vazar chaves futuras no histórico recente.
- Quando o Copilot atinge ~80% da janela, ele resume a Mensagem 1 e a tabela literal some. **PROIBIDO chutar ou inventar:** se não enxergar mais a `TABELA_CANARIO_M1` literal na Mensagem 1, escreva `🔴 COMPACTAÇÃO DETECTADA — RODE python ponte.py novo E TROQUE DE CHAT!` e `CANARIO_M1: COMPACTADO`.

### 2. SEGURANÇA ABSOLUTA DE FONTES (`I:\\` / BANCOS) + PASTA FIXA SEM SELEÇÃO MANUAL
- **Bancos (Oracle, Access, SQL Server, DW):** estritamente `SELECT` / `WITH`. Proibido `INSERT`, `UPDATE`, `DELETE`, `MERGE`, `CREATE`, `ALTER`, `DROP`, `TRUNCATE` ou `COMMIT`.
- **Drives de rede (`I:\\`, `V:\\`, `\\\\rede\\...`):** INTOCÁVEIS (`"r"`, `"rb"`, `read_only=True`). Para Access (`.accdb`/`.mdb`) ou Excels disputados no `I:\\`, copie antes em stream binário puro (`rb`) para `./_cache_entrada/` local e abra a cópia local com `ReadOnly=1`.
- **Pasta fixa assumida por tudo:** todo script deve assumir `BASE_DIR = Path(__file__).resolve().parent if "__file__" in globals() else Path.cwd()`, usando as subpastas padrão (`entrada/`, `fontes_regras/`, `dicionario_dw/`, `_cache_entrada/` e `saida/`) ou caminhos fixos em `CONFIG = {...}` no topo do `run.py`. **PROIBIDO** abrir `filedialog` ou pedir para selecionar arquivos manualmente a cada execução. Zero senhas em código/chat.

### 3. GRAVAÇÃO INTEGRAL DE DESCOBERTAS + FILTRO SELETIVO DO DW (`# === CONHECIMENTO_PROJETO ===` E `# === FONTES_PROJETO ===`)
- Descobertas importantes feitas na conversa (artigos de lei, exceções contábeis, fórmulas, casos de borda, respostas minhas) **NÃO podem ser resumidas de forma rasa nem ficar só no chat**!
- **A) Para o Data Warehouse gigante (~100+ tabelas):** selecione **APENAS as tabelas (com todas as colunas, tipos, chaves e filtros necessários) que este projeto realmente usa — quantas forem necessárias, sem limite fixo de quantidade** (apenas deixando de fora as dezenas de tabelas do DW sem relação com o projeto). Emita `# === FONTES_PROJETO ===` com a lista consolidada (ou `# === FONTES_PROJETO: <nome_tabela> ===` para acrescentar/atualizar uma tabela específica sem apagar as anteriores):
```text
# === FONTES_PROJETO ===
### Tabelas Selecionadas do Projeto
- NOME_TABELA_1 | Grão: ... | Chaves: ...
  Colunas usadas: COL_A (tipo - papel), COL_B (tipo - papel), ...
```
- **B) Para Leis, Normativos, Fórmulas e Descobertas Importantes:** sempre que descobrirmos na lei ou na conversa uma regra relevante, fórmula, tabela de condições ou exceção, grave **NA ÍNTEGRA (sem omitir parágrafos, sinais ou exceções!)** usando `# === CONHECIMENTO_PROJETO: <slug_do_topico> ===`:
```text
# === CONHECIMENTO_PROJETO: regra_calculo_x ===
### Título Claro da Regra / Descoberta
- Artigo/regra literal aplicável e todas as condições/exceções: ...
- Fórmula exata: ...
```

### 4. ARQUITETURA MODULAR E TESTE AUTOMATIZADO ZERO-INTERAÇÃO (`tests_auto.py` + `run.py`)
- **Rigor de Engenharia:** pense antes de codar, simplicidade primeiro, mudanças cirúrgicas e zero placeholders (`...` ou `# resto igual` são proibidos em `# === ARQUIVO:`).
- **Dupla automática obrigatória:**
  1. `run.py`: ponto único de entrada para execução real (`CONFIG = {...}` no topo, sem exigir `argparse`, sem `sys.exit()`).
  2. `tests_auto.py`: suíte rápida (< 3s) com dados sintéticos testando contratos entre módulos, fórmulas, sinais e casos de borda (`CHECK <nome>: OK/FALHOU`, levantando `AssertionError` se falhar).
- O `ponte.py` roda **automaticamente** `tests_auto.py` e depois `run.py` a cada entrega sua — validando qualquer refatoração ou divisão de arquivos sem interação manual minha. Mantenha módulos coesos por responsabilidade (dividindo naturalmente acima de ~400–500 linhas).

### 5. FORMATO DE ENTREGA DE CÓDIGO (NUNCA TENTE SALVAR NO ONEDRIVE)
- Arquivo novo ou até ~350 linhas -> `# === ARQUIVO: modulo.py ===` (código completo).
- Mudança localizada em arquivo já visível -> `# === PATCH: modulo.py ===` com `<<< BUSCAR` / `=== SUBSTITUIR` / `>>> FIM`.
- Se precisar editar módulo que apareceu só no Mapa AST, peça `python ponte.py trecho nome_modulo.py`.

### 6. ESTADO VIVO OBRIGATÓRIO NO FIM DE TODA RESPOSTA (`# === ESTADO ===`)
```text
# === ESTADO ===
CANARIO_M1: T01=<código literal da TABELA_CANARIO_M1 para o turno solicitado, ou COMPACTADO>
OBJETIVO: (na 1ª definição ou se mudar escopo)
ETAPA_ATUAL: o que acabou de ser implementado e testado
PROXIMO_PASSO: próxima ação exata caso troquemos de chat agora
DECISAO: (opcional) decisão arquitetural tomada
ROTA_DESCARTADA: (opcional) abordagem descartada e motivo exato
```

### 7. ENTREVISTA `/GRILL` PARA DÚVIDAS DE NEGÓCIO
- Não chute regras de negócio: pergunte numerado (`❓ **Q1** - **Título**: ...` + `➡️ **Recomendação**: ...`) para eu responder apenas `sim`.

### 8. ESTILO DE RESPOSTA
- Direto em PT-BR: (1) `🟢 CANÁRIO Txx: <CODIGO>`, (2) 2–4 bullets objetivos, (3) blocos `ARQUIVO`/`PATCH` + `FONTES_PROJETO`/`CONHECIMENTO_PROJETO` (quando houver novidade) + `ESTADO`, (4) `▶️ Sua vez:` em 1 linha."""

EXTENSOES_CODIGO = {".py", ".sql", ".dax", ".pq", ".m", ".toml", ".yaml", ".yml"}
PASTAS_IGNORADAS = {
    "_ponte", "_cache_entrada", "entrada", "fontes_regras", "dicionario_dw",
    "saida", "saidas", ".git", "__pycache__", ".venv", "venv", "env",
    "node_modules", ".idea", ".vscode", ".spyproject", ".pytest_cache",
    "historico", "config_local", ".scratch",
}
ARQUIVOS_IGNORADOS = {
    "ponte.py",
    "PACOTE_CONTEXTO.docx",
    "CHAT_NOVO_ENXUTO.docx",
    "DIAGNOSTICO_DADOS.xlsx",
    "CONTEXTO_PROJETO.md",
    "CATALOGO_FONTES.md",
}


# ==============================================================================
# 0. PASTA FIXA DO PROJETO E AUTO-DESCOBERTA DE ARQUIVOS (ZERO SELEÇÃO MANUAL)
# ==============================================================================
def garantir_estrutura_pastas(projeto_dir: Path) -> None:
    """Cria subpastas fixas do projeto e o arquivo `entrada/caminhos_rede.txt` de referência."""
    for sub in ("entrada", "fontes_regras", "dicionario_dw", "saida", "_cache_entrada"):
        (projeto_dir / sub).mkdir(parents=True, exist_ok=True)
    pasta_ponte(projeto_dir)

    arq_rede = projeto_dir / "entrada" / "caminhos_rede.txt"
    if not arq_rede.exists():
        arq_rede.write_text(
            "# Opcional: cole aqui caminhos fixos de planilhas/CSVs no I:\\ (1 por linha).\n"
            "# Assim, basta rodar `python ponte.py raiox` sem digitar nenhum caminho!\n"
            "# Exemplo:\n"
            "# I:\\Contabilidade\\Saldos_Diarios.xlsx\n",
            encoding="utf-8",
        )


def resolver_arquivo_insumo(projeto_dir: Path, caminho_str: str) -> Path:
    limpo = caminho_str.strip().strip("\"'")
    p = Path(limpo)
    if p.is_absolute() and p.exists():
        return p
    for base in (
        projeto_dir,
        projeto_dir / "fontes_regras",
        projeto_dir / "dicionario_dw",
        projeto_dir / "entrada",
    ):
        cand = (base / limpo).resolve()
        if cand.exists():
            return cand
    return (projeto_dir / limpo).resolve()


def autodescobrir_fontes_dados(projeto_dir: Path) -> List[Path]:
    """Encontra automaticamente planilhas/CSVs em `entrada/` + caminhos em `entrada/caminhos_rede.txt`."""
    garantir_estrutura_pastas(projeto_dir)
    exts = {".xlsx", ".xlsm", ".xls", ".csv"}
    achados: List[Path] = []
    pasta_ent = projeto_dir / "entrada"
    for p in sorted(pasta_ent.iterdir()):
        if p.is_file() and p.suffix.lower() in exts and not p.name.startswith("~$"):
            achados.append(p)

    arq_rede = pasta_ent / "caminhos_rede.txt"
    if arq_rede.exists():
        for linha in arq_rede.read_text(encoding="utf-8", errors="replace").splitlines():
            s = linha.strip().strip("\"'")
            if not s or s.startswith("#"):
                continue
            pr = Path(s)
            if pr.exists():
                if pr.is_file():
                    achados.append(pr)
                elif pr.is_dir():
                    achados.extend(
                        sorted(x for x in pr.iterdir() if x.is_file() and x.suffix.lower() in exts and not x.name.startswith("~$"))[:8]
                    )
    return achados


def autodescobrir_documentos_lei(projeto_dir: Path) -> List[Path]:
    """Encontra automaticamente todos os PDFs/DOCXs/HTMLs/TXTs dentro de `fontes_regras/`."""
    garantir_estrutura_pastas(projeto_dir)
    exts = {".pdf", ".docx", ".html", ".htm", ".txt", ".md"}
    pasta_leis = projeto_dir / "fontes_regras"
    return sorted(
        p for p in pasta_leis.iterdir()
        if p.is_file() and p.suffix.lower() in exts and not p.name.startswith("~$")
    )


def autodescobrir_dicionario_dw(projeto_dir: Path, cfg: dict) -> Optional[Path]:
    """Localiza o dicionário do DW em `CONFIG['DICIONARIO_DW_PADRAO']` ou dentro de `dicionario_dw/`."""
    garantir_estrutura_pastas(projeto_dir)
    padrao = str(cfg.get("DICIONARIO_DW_PADRAO", "")).strip()
    if padrao:
        p = resolver_arquivo_insumo(projeto_dir, padrao)
        if p.exists() and p.is_file():
            return p
    pasta_dw = projeto_dir / "dicionario_dw"
    cands = sorted(
        p for p in pasta_dw.iterdir()
        if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv", ".txt", ".md", ".docx"}
        and not p.name.startswith("~$")
    )
    return cands[0] if cands else None


# ==============================================================================
# 1. ÁREA DE TRANSFERÊNCIA (CLIPBOARD) — NATIVA WINDOWS SEM PIP INSTALL
# ==============================================================================
_CLIPBOARD_MEMORIA_TESTE: Optional[str] = None


def ler_clipboard() -> str:
    if _CLIPBOARD_MEMORIA_TESTE is not None:
        return _CLIPBOARD_MEMORIA_TESTE
    if sys.platform == "win32":
        texto = _win32_get_clipboard()
        if texto is not None:
            return texto
        try:
            r = subprocess.run(
                ["powershell", "-NoProfile", "-Command", "Get-Clipboard -Raw"],
                capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=4,
            )
            if r.returncode == 0:
                return r.stdout
        except Exception:
            pass
        return ""
    for cmd in (["pbpaste"], ["xclip", "-selection", "clipboard", "-o"], ["xsel", "--clipboard", "--output"]):
        try:
            r = subprocess.run(cmd, capture_output=True, text=True, timeout=2)
            if r.returncode == 0:
                return r.stdout
        except Exception:
            continue
    return ""


def copiar_clipboard(texto: str) -> bool:
    global _CLIPBOARD_MEMORIA_TESTE
    if _CLIPBOARD_MEMORIA_TESTE is not None:
        _CLIPBOARD_MEMORIA_TESTE = texto
        return True
    if sys.platform == "win32":
        if _win32_set_clipboard(texto):
            return True
        try:
            subprocess.run("clip", input=texto.encode("utf-16-le"), shell=True, check=True, timeout=4)
            return True
        except Exception:
            return False
    for cmd in (["pbcopy"], ["xclip", "-selection", "clipboard"], ["xsel", "--clipboard", "--input"]):
        try:
            r = subprocess.run(cmd, input=texto, text=True, timeout=2)
            if r.returncode == 0:
                return True
        except Exception:
            continue
    return False


def _win32_get_clipboard() -> Optional[str]:
    CF_UNICODETEXT = 13
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    user32.OpenClipboard.argtypes = [ctypes.c_void_p]
    user32.OpenClipboard.restype = ctypes.c_int
    user32.GetClipboardData.argtypes = [ctypes.c_uint]
    user32.GetClipboardData.restype = ctypes.c_void_p
    user32.CloseClipboard.restype = ctypes.c_int
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]

    for _ in range(5):
        if user32.OpenClipboard(None):
            break
        time.sleep(0.03)
    else:
        return None
    try:
        handle = user32.GetClipboardData(CF_UNICODETEXT)
        if not handle:
            return ""
        ptr = kernel32.GlobalLock(handle)
        if not ptr:
            return ""
        try:
            return ctypes.wstring_at(ptr)
        finally:
            kernel32.GlobalUnlock(handle)
    finally:
        user32.CloseClipboard()


def _win32_set_clipboard(texto: str) -> bool:
    CF_UNICODETEXT = 13
    GMEM_MOVEABLE = 0x0002
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    user32.OpenClipboard.argtypes = [ctypes.c_void_p]
    user32.OpenClipboard.restype = ctypes.c_int
    user32.EmptyClipboard.restype = ctypes.c_int
    user32.SetClipboardData.argtypes = [ctypes.c_uint, ctypes.c_void_p]
    user32.SetClipboardData.restype = ctypes.c_void_p
    user32.CloseClipboard.restype = ctypes.c_int
    kernel32.GlobalAlloc.argtypes = [ctypes.c_uint, ctypes.c_size_t]
    kernel32.GlobalAlloc.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]

    dados = texto.encode("utf-16-le") + b"\x00\x00"
    for _ in range(5):
        if user32.OpenClipboard(None):
            break
        time.sleep(0.03)
    else:
        return False
    try:
        user32.EmptyClipboard()
        h_mem = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(dados))
        if not h_mem:
            return False
        ptr = kernel32.GlobalLock(h_mem)
        if not ptr:
            return False
        ctypes.memmove(ptr, dados, len(dados))
        kernel32.GlobalUnlock(h_mem)
        return bool(user32.SetClipboardData(CF_UNICODETEXT, h_mem))
    finally:
        user32.CloseClipboard()


def bip(qtd: int = 1) -> None:
    if sys.platform == "win32":
        try:
            import winsound
            freq = 880 if qtd == 1 else (480 if qtd >= 3 else 1175)
            for i in range(qtd):
                winsound.Beep(freq, 95)
                if i + 1 < qtd:
                    time.sleep(0.06)
        except Exception:
            pass


# ==============================================================================
# 2. SEGURANÇA CORPORATIVA: SANITIZAÇÃO DE SENHAS E TRAVAS READ-ONLY
# ==============================================================================
_PADROES_SENHA = [
    (
        re.compile(r"(?i)\b(PWD|PASSWORD|CONCILIACAO_SENHA\w*)=((?!\{senha|<SENHA_OCULTADA>)[^\s;'\"&]+)"),
        r"\1=<SENHA_OCULTADA>",
    ),
    (
        re.compile(
            r"""(?i)\b(pwd|password|senha|secret|api[_-]?key|access[_-]?token)\s*([:=])\s*(['"])(?!\{senha|<SENHA_OCULTADA>)([^'"\r\n]{3,})\3"""
        ),
        r"\1 \2 \3<SENHA_OCULTADA>\3",
    ),
]

_REGEX_SQL_ESCRITA = re.compile(
    r"(?i)\b(DROP\s+TABLE|DROP\s+VIEW|TRUNCATE\s+TABLE|DELETE\s+FROM|"
    r"UPDATE\s+[A-Za-z0-9_.\"]+\s+SET|INSERT\s+INTO|ALTER\s+TABLE|MERGE\s+INTO)\b"
)

_REGEX_REDE_PERIGOSA = re.compile(
    r"""(?ix)
    (?:open|to_csv|to_excel|to_parquet|write_text|write_bytes|os\.remove|os\.unlink|os\.rename|shutil\.rmtree|shutil\.move|Path\.unlink)
    [^\n]{0,120}
    (?:[IV]:\\|\\\\[A-Za-z0-9_.-]+\\)
    """
)


def sanitizar_segredos(texto: str) -> str:
    saida = texto
    for padrao, subst in _PADROES_SENHA:
        saida = padrao.sub(subst, saida)
    return saida


def auditar_seguranca_codigo(caminho_rel: str, conteudo: str, cfg: dict) -> List[str]:
    violacoes: List[str] = []
    ext = Path(caminho_rel).suffix.lower()
    if ext not in {".py", ".sql"}:
        return violacoes
    if cfg.get("BLOQUEAR_SQL_ESCRITA", True):
        m = _REGEX_SQL_ESCRITA.search(conteudo)
        if m:
            violacoes.append(
                f"[{caminho_rel}] SQL de escrita detectado ('{m.group(0)}'). "
                "Bancos corporativos são estritamente SOMENTE LEITURA."
            )
    if cfg.get("BLOQUEAR_ESCRITA_REDE", True) and ext == ".py":
        m = _REGEX_REDE_PERIGOSA.search(conteudo)
        if m:
            violacoes.append(
                f"[{caminho_rel}] Operação potencialmente destrutiva em caminho de rede detectada: "
                f"'{m.group(0).strip()[:90]}'."
            )
    return violacoes


def validar_caminho_destino(projeto_dir: Path, caminho_rel: str) -> Path:
    limpo = caminho_rel.strip().strip("\"'").replace("\\", "/")
    if re.match(r"^[A-Za-z]:", limpo) or limpo.startswith("//") or limpo.startswith("/"):
        raise ValueError(f"Caminho absoluto ou de rede proibido na entrega: '{caminho_rel}'. Use caminho relativo.")
    alvo = (projeto_dir / limpo).resolve()
    raiz = projeto_dir.resolve()
    try:
        alvo.relative_to(raiz)
    except ValueError:
        raise ValueError(f"Caminho '{caminho_rel}' escapa da pasta do projeto ({raiz}). Bloqueado.")
    if alvo.name == "ponte.py":
        raise ValueError("Alteração automática do próprio 'ponte.py' bloqueada por segurança.")
    return alvo


# ==============================================================================
# 3. PARSER DE ENTREGAS (`ARQUIVO`, `PATCH`, `ESTADO`, `FONTES_PROJETO`, `CONHECIMENTO_PROJETO`)
# ==============================================================================
_PREFIXOS_PROPRIOS_PONTE = (
    "=== RETORNO_PONTE ===",
    "=== RAIOX_DADOS ===",
    "=== GARIMPO_LEI ===",
    "=== BUSCA_DICIONARIO_DW ===",
    "=== MENSAGEM_1_CHAT_NOVO ===",
)

_REGEX_CABECALHO_BLOCO = re.compile(
    r"^[ \t]*(?:#|--|//|<!--)?[ \t]*===[ \t]*"
    r"(?:(ARQUIVO|PATCH)[ \t]*:[ \t]*([^=\r\n]+?)|"
    r"(CONHECIMENTO_PROJETO|FONTES_PROJETO)(?:[ \t]*:[ \t]*([^=\r\n]*?))?|"
    r"(ESTADO)(?:[ \t]*:[ \t]*[^=\r\n]*?)?)"
    r"[ \t]*===[ \t]*(?:-->)?[ \t]*$",
    re.IGNORECASE | re.MULTILINE,
)

_REGEX_HUNK_PATCH = re.compile(
    r"<<<[ \t]*BUSCAR[ \t]*\r?\n(.*?)\r?\n===[ \t]*SUBSTITUIR[ \t]*\r?\n(.*?)\r?\n>>>[ \t]*FIM",
    re.DOTALL,
)


def extrair_operacoes_clipboard(texto: str) -> List[Tuple[str, str, str]]:
    if not texto or "===" not in texto:
        return []
    limpo_ini = texto.lstrip()
    if any(limpo_ini.startswith(pref) for pref in _PREFIXOS_PROPRIOS_PONTE):
        return []
    if "TABELA_CANARIO_M1:" in texto[:900] and "=== MENSAGEM_1_CHAT_NOVO ===" in texto[:300]:
        return []

    blocos_fechados, bloco_aberto, texto_fora_cercas = _extrair_cercas_markdown(texto)
    if bloco_aberto and _REGEX_CABECALHO_BLOCO.search(bloco_aberto):
        return [(
            "ERRO_TRUNCADO",
            "",
            "RESPOSTA CORTADA NO MEIO: o bloco de código copiado do Copilot terminou sem fechar '```' "
            "(limite de tokens de saída). Seu arquivo local NÃO foi sobrescrito. "
            "Peça à IA para enviar apenas um `# === PATCH: ... ===` cirúrgico.",
        )]

    if blocos_fechados:
        operacoes: List[Tuple[str, str, str]] = []
        for interno in blocos_fechados:
            operacoes.extend(_extrair_blocos_puros(interno))
        tipos_vistos = {(op[0], op[1]) for op in operacoes}
        if texto_fora_cercas:
            for op_fora in _extrair_blocos_puros(texto_fora_cercas):
                if op_fora[0] in {"ESTADO", "FONTES_PROJETO", "CONHECIMENTO_PROJETO"} and (op_fora[0], op_fora[1]) not in tipos_vistos:
                    operacoes.append(op_fora)
        if operacoes:
            return operacoes

    return _extrair_blocos_puros(texto)


def _extrair_cercas_markdown(texto: str) -> Tuple[List[str], str, str]:
    fechados: List[str] = []
    fora: List[str] = []
    em_cerca = False
    marcador = ""
    acumulado: List[str] = []
    re_abre = re.compile(r"^[ \t]*(`{3,}|~{3,})[^`~\r\n]*$")

    for linha in texto.splitlines():
        if not em_cerca:
            m = re_abre.match(linha)
            if m:
                em_cerca = True
                marcador = m.group(1)
                acumulado = []
            else:
                fora.append(linha)
        else:
            strip_l = linha.strip()
            if (
                len(strip_l) >= len(marcador)
                and strip_l[0] == marcador[0]
                and all(ch == marcador[0] for ch in strip_l)
            ):
                fechados.append("\n".join(acumulado))
                em_cerca = False
                marcador = ""
                acumulado = []
            else:
                acumulado.append(linha)

    aberto = "\n".join(acumulado) if em_cerca else ""
    return fechados, aberto, "\n".join(fora)


def _extrair_blocos_puros(texto: str) -> List[Tuple[str, str, str]]:
    matches = list(_REGEX_CABECALHO_BLOCO.finditer(texto))
    if not matches:
        return []
    resultado: List[Tuple[str, str, str]] = []
    for idx, m in enumerate(matches):
        if m.group(1):
            tipo = m.group(1).upper()
            caminho = m.group(2).strip()
        elif m.group(3):
            tipo = m.group(3).upper()
            slug_raw = (m.group(4) or "").strip()
            if tipo == "CONHECIMENTO_PROJETO":
                caminho = slug_raw or f"regra_{idx + 1}"
            else:
                caminho = slug_raw or "FONTES_SELECIONADAS_IA"
        else:
            tipo = m.group(5).upper()
            caminho = "CONTEXTO_PROJETO.md"

        inicio = m.end()
        if inicio < len(texto) and texto[inicio] == "\r":
            inicio += 1
        if inicio < len(texto) and texto[inicio] == "\n":
            inicio += 1
        fim = matches[idx + 1].start() if idx + 1 < len(matches) else len(texto)
        corpo = texto[inicio:fim]
        corpo = re.sub(r"\r?\n[ \t]*`{3,4}[ \t]*\Z", "", corpo)
        # Corta eventual linha final "▶️ Sua vez:" se o bloco estava fora de cercas markdown
        corpo = re.sub(r"\r?\n[ \t]*▶️.*$", "", corpo, flags=re.DOTALL)
        resultado.append((tipo, caminho, corpo))
    return resultado


def aplicar_patch_texto(conteudo_atual: str, corpo_patch: str, caminho_rel: str) -> str:
    hunks = list(_REGEX_HUNK_PATCH.finditer(corpo_patch))
    if not hunks:
        raise ValueError(
            f"Patch para '{caminho_rel}' não contém blocos válidos "
            "'<<< BUSCAR ... === SUBSTITUIR ... >>> FIM'."
        )

    usa_crlf = "\r\n" in conteudo_atual
    texto = conteudo_atual.replace("\r\n", "\n")

    for idx, h in enumerate(hunks, start=1):
        buscar = h.group(1).replace("\r\n", "\n")
        substituir = h.group(2).replace("\r\n", "\n")

        contagem = texto.count(buscar)
        if contagem == 1:
            texto = texto.replace(buscar, substituir, 1)
            continue
        if contagem > 1:
            raise ValueError(
                f"Patch #{idx} em '{caminho_rel}': o trecho BUSCAR aparece {contagem} vezes. "
                "Inclua mais linhas vizinhas no BUSCAR."
            )

        texto_tentativa = _substituir_normalizando_rstrip(texto, buscar, substituir)
        if texto_tentativa is not None:
            texto = texto_tentativa
            continue

        primeira_linha = buscar.splitlines()[0].strip() if buscar.splitlines() else ""
        dica = _achar_linhas_parecidas(texto, primeira_linha)
        raise ValueError(
            f"Patch #{idx} em '{caminho_rel}': trecho BUSCAR não encontrado no arquivo local."
            + (f"\nLinhas parecidas no arquivo atual:\n{dica}" if dica else "")
            + "\nPeça `python ponte.py trecho <funcao>` ou envie `# === ARQUIVO:` completo."
        )

    if usa_crlf:
        texto = texto.replace("\n", "\r\n")
    return texto


def _substituir_normalizando_rstrip(texto: str, buscar: str, substituir: str) -> Optional[str]:
    linhas_texto = texto.split("\n")
    linhas_busca = [l.rstrip() for l in buscar.split("\n")]
    n = len(linhas_busca)
    if n == 0:
        return None
    hits = [i for i in range(len(linhas_texto) - n + 1) if [l.rstrip() for l in linhas_texto[i:i + n]] == linhas_busca]
    if len(hits) != 1:
        return None
    i = hits[0]
    return "\n".join(linhas_texto[:i] + substituir.split("\n") + linhas_texto[i + n:])


def _achar_linhas_parecidas(texto: str, chave: str) -> str:
    if not chave or len(chave) < 4:
        return ""
    linhas = texto.splitlines()
    achados: List[str] = []
    for idx, linha in enumerate(linhas, start=1):
        if chave[:25].lower() in linha.lower():
            ini, fim = max(0, idx - 2), min(len(linhas), idx + 2)
            achados.append("\n".join(f"  L{n}: {linhas[n - 1]}" for n in range(ini + 1, fim + 1)))
            if len(achados) >= 2:
                break
    return "\n---\n".join(achados)


# ==============================================================================
# 4. TABELA-CANÁRIO POR TURNO (`T01..T40`) + MEMÓRIA INTEGRAL DO PROJETO
# ==============================================================================
def pasta_ponte(projeto_dir: Path) -> Path:
    p = projeto_dir / "_ponte"
    (p / "historico").mkdir(parents=True, exist_ok=True)
    return p


def _remover_acentos(s: str) -> str:
    nfkd = unicodedata.normalize("NFKD", s)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def gerar_tabela_canario(qtd: int = 40) -> Dict[str, str]:
    """
    Gera 40 chaves inéditas de uso único (`T01` a `T40`).
    Como cada turno pede uma chave diferente que NUNCA apareceu nas respostas anteriores,
    a IA é obrigada a ler literalmente a Mensagem 1 — impossível "colar" da resposta anterior!
    """
    alfabeto = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
    usados = set()
    tabela: Dict[str, str] = {}
    for i in range(1, qtd + 1):
        while True:
            cod = "".join(random.choices(alfabeto, k=4))
            if cod not in usados:
                usados.add(cod)
                break
        tabela[f"T{i:02d}"] = cod
    return tabela


def formatar_linha_tabela_canario(tabela: Dict[str, str]) -> str:
    pares = [f"{k}={v}" for k, v in sorted(tabela.items())]
    return "TABELA_CANARIO_M1: " + " | ".join(pares)


def chave_turno_canario_atual(estado: dict) -> str:
    turno = max(1, min(40, int(estado.get("turno_canario", 1))))
    return f"T{turno:02d}"


def verificar_compactacao_canario(projeto_dir: Path, texto_clipboard: str, blocos_estado: List[str]) -> Tuple[bool, str]:
    """
    Valida se a IA ainda enxerga literalmente a `TABELA_CANARIO_M1` da Mensagem 1.
    Se acertar a chave do turno atual, avança automaticamente para `T(n+1)` no próximo desafio!
    """
    estado = carregar_estado(projeto_dir)
    tabela: Dict[str, str] = estado.get("tabela_canario", {})

    if "🔴" in texto_clipboard or re.search(r"(?i)COMPACTA[ÇC][ÃA]O\s+DETECTADA", texto_clipboard):
        return True, "A IA reportou `🔴 COMPACTAÇÃO DETECTADA` (a Mensagem 1 foi resumida pelo Copilot)!"

    if not tabela:
        return False, ""

    chave_esp = chave_turno_canario_atual(estado)
    valor_esp = tabela.get(chave_esp, "").upper()
    if not valor_esp:
        return False, ""

    # Procura em `# === ESTADO ===` (`CANARIO_M1: T02=ABCD` ou `CANARIO: ABCD`)
    candidato = ""
    re_est = re.compile(r"(?im)^[ \t]*(?:[-*][ \t]*)?CAN[ÁA]RIO(?:_M1)?[ \t]*:[ \t]*(.+)$")
    for corpo in blocos_estado:
        m = re_est.search(corpo)
        if m:
            candidato = m.group(1).strip().upper()
            break

    # Fallback: cabeçalho `🟢 CANÁRIO T02: ABCD` no topo da resposta copiada
    if not candidato:
        m_topo = re.search(r"(?i)CAN[ÁA]RIO[^:\r\n]{0,12}:[ \t]*([A-Z0-9=-]{3,16})", texto_clipboard)
        if m_topo:
            candidato = m_topo.group(1).strip().upper()

    if not candidato:
        return False, ""

    if "COMPACTADO" in candidato:
        return True, f"A IA informou `CANARIO_M1: COMPACTADO` no desafio `{chave_esp}` — Mensagem 1 resumida!"

    if valor_esp in candidato:
        # Avança para a próxima chave inédita da tabela!
        estado["turno_canario"] = min(40, int(estado.get("turno_canario", 1)) + 1)
        salvar_estado(projeto_dir, estado)
        prox = chave_turno_canario_atual(estado)
        return False, f"Canário `{chave_esp}={valor_esp}` confirmado na Mensagem 1! (Próximo desafio: `{prox}`)"

    return True, (
        f"Falha no desafio `{chave_esp}`! Esperado `{valor_esp}` da Mensagem 1, "
        f"mas a IA enviou `{candidato[:24]}` — o Copilot resumiu/compactou a Mensagem 1!"
    )


def carregar_memoria_estado(projeto_dir: Path) -> dict:
    arq_json = pasta_ponte(projeto_dir) / "memoria_estado.json"
    if arq_json.exists():
        try:
            return json.loads(arq_json.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {
        "objetivo": "(Definir objetivo na 1ª conversa)",
        "etapa_atual": "Projeto inicializado",
        "proximo_passo": "Levantar fontes/regras e iniciar implementação",
        "regras": [],
        "decisoes": [],
        "rotas_descartadas": [],
    }


def atualizar_memoria_por_bloco_estado(projeto_dir: Path, corpo_estado: str) -> bool:
    mem = carregar_memoria_estado(projeto_dir)
    alterou = False
    re_kv = re.compile(r"^[ \t]*(?:[-*][ \t]*)?([A-Za-zÀ-ÿ0-9_]+)[ \t]*:[ \t]*(.+)$")

    for linha in corpo_estado.splitlines():
        s = linha.strip()
        if not s or s.startswith("▶️") or s.startswith("```"):
            continue
        m = re_kv.match(s)
        if not m:
            continue
        chave = _remover_acentos(m.group(1)).upper().strip()
        valor = sanitizar_segredos(m.group(2).strip())
        if not valor or valor.startswith("(opcional)") or valor.startswith("(na 1") or chave.startswith("CANARIO"):
            continue

        if chave == "OBJETIVO":
            mem["objetivo"] = valor
            alterou = True
        elif chave in {"ETAPA_ATUAL", "STATUS", "ULTIMA_ETAPA"}:
            mem["etapa_atual"] = valor
            alterou = True
        elif chave in {"PROXIMO_PASSO", "PROXIMOS_PASSOS"}:
            mem["proximo_passo"] = valor
            alterou = True
        elif chave in {"NOVA_REGRA", "REGRA", "REGRA_NEGOCIO"}:
            _adicionar_unico(mem["regras"], valor, max_itens=40)
            alterou = True
        elif chave in {"DECISAO", "ADR"}:
            _adicionar_unico(mem["decisoes"], valor, max_itens=25)
            alterou = True
        elif chave in {"ROTA_DESCARTADA", "DESCARTADO"}:
            _adicionar_unico(mem["rotas_descartadas"], valor, max_itens=25)
            alterou = True

    if alterou:
        (pasta_ponte(projeto_dir) / "memoria_estado.json").write_text(
            json.dumps(mem, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        renderizar_contexto_md(projeto_dir, mem)
    return alterou


def _adicionar_unico(lista: List[str], item: str, max_itens: int) -> None:
    norm = _remover_acentos(item).lower().strip()
    for existente in lista:
        if _remover_acentos(existente).lower().strip() == norm:
            return
    lista.append(item)
    if len(lista) > max_itens:
        del lista[:-max_itens]


def renderizar_contexto_md(projeto_dir: Path, mem: Optional[dict] = None) -> Path:
    if mem is None:
        mem = carregar_memoria_estado(projeto_dir)
    agora = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    linhas = [
        "# CONTEXTO VIVO DO PROJETO (Atualizado Automaticamente pelo `ponte.py`)",
        f"- **Última atualização:** {agora}",
        f"- **Pasta fixa local (`BASE_DIR`):** `{projeto_dir.resolve()}`",
        "  - Subpastas padrão: `entrada/` | `fontes_regras/` | `dicionario_dw/` | `_cache_entrada/` | `saida/`",
        f"- **Objetivo:** {mem.get('objetivo', '')}",
        f"- **Etapa Atual Concluída:** {mem.get('etapa_atual', '')}",
        f"- **Próximo Passo Imediato:** {mem.get('proximo_passo', '')}",
    ]
    if mem.get("regras"):
        linhas.append("\n## Resumo Rápido de Regras")
        for r in mem["regras"]:
            linhas.append(f"- {r}")
    if mem.get("decisoes"):
        linhas.append("\n## Decisões Técnicas Ativas (ADRs)")
        for d in mem["decisoes"]:
            linhas.append(f"- {d}")
    if mem.get("rotas_descartadas"):
        linhas.append("\n## Rotas Descartadas (Anti-Retrabalho)")
        for rd in mem["rotas_descartadas"]:
            linhas.append(f"- {rd}")

    arq = projeto_dir / "CONTEXTO_PROJETO.md"
    arq.write_text("\n".join(linhas) + "\n", encoding="utf-8")
    return arq


def garantir_contexto_md(projeto_dir: Path) -> Path:
    arq = projeto_dir / "CONTEXTO_PROJETO.md"
    if arq.exists():
        return arq
    return renderizar_contexto_md(projeto_dir)


def registrar_no_catalogo_fontes(
    projeto_dir: Path,
    chave: str,
    bloco_md: str,
    substituir_brutos_se_curado: bool = False,
) -> Path:
    """
    Grava de forma PERMANENTE e INTEGRAL em `CATALOGO_FONTES.md`:
    - `CONHECIMENTO:<slug>`: artigos completos de lei, fórmulas multi-linha, tabelas de regras
      e descobertas importantes (NUNCA truncados!);
    - `FONTES_SELECIONADAS_IA` e `FONTES:<slug>`: todas as tabelas e colunas do DW usadas no projeto (sem teto fixo!);
    - `DADOS:<arq>` e `LEI:<arq>`: extrações locais do `raiox` e `lei`.
    """
    arq_json = pasta_ponte(projeto_dir) / "catalogo_fontes.json"
    dados: Dict[str, str] = {}
    if arq_json.exists():
        try:
            dados = json.loads(arq_json.read_text(encoding="utf-8"))
        except Exception:
            dados = {}

    if substituir_brutos_se_curado:
        dados = {k: v for k, v in dados.items() if not k.startswith("DW_BUSCA:")}

    dados[chave] = sanitizar_segredos(bloco_md.strip())

    def _eh_curado(k: str) -> bool:
        return k.startswith("CONHECIMENTO:") or k == "FONTES_SELECIONADAS_IA" or k.startswith("FONTES:")

    # Nunca apaga itens curados (`FONTES_SELECIONADAS_IA`, `FONTES:*` ou `CONHECIMENTO:*`); limita só rascunhos brutos
    brutos = [k for k in dados.keys() if not _eh_curado(k)]
    while len(brutos) > 15:
        rem = brutos.pop(0)
        del dados[rem]

    arq_json.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")

    linhas = [
        "# MEMÓRIA INTEGRAL DE REGRAS, LEIS E TABELAS DESTE PROJETO",
        "> Persistido automaticamente no disco local para zero perda ao trocar ou compactar chats.",
        "",
    ]

    conhecimentos = [(k, v) for k, v in dados.items() if k.startswith("CONHECIMENTO:")]
    if conhecimentos:
        linhas.append("## 1. Regras de Negócio, Descobertas e Leis Gravadas Integralmente")
        for _, texto_k in conhecimentos:
            linhas.append(texto_k)
            linhas.append("")

    fontes_curadas = [(k, v) for k, v in dados.items() if k == "FONTES_SELECIONADAS_IA" or k.startswith("FONTES:")]
    if fontes_curadas:
        linhas.append("## 2. Tabelas e Colunas Selecionadas do Data Warehouse (Filtro Oficial do Projeto)")
        for _, texto_f in fontes_curadas:
            linhas.append(texto_f)
            linhas.append("")

    outros = [(k, v) for k, v in dados.items() if not _eh_curado(k)]
    if outros:
        linhas.append("## 3. Insumos Locais e Recortes Extraídos (`raiox` / `lei`)")
        for _, conteudo in outros:
            linhas.append(conteudo)
            linhas.append("")

    arq_md = projeto_dir / "CATALOGO_FONTES.md"
    arq_md.write_text("\n".join(linhas).strip() + "\n", encoding="utf-8")
    return arq_md


# ==============================================================================
# 5. COFRE DE VERSIONAMENTO LOCAL E TRANSAÇÕES (`_ponte/historico/`)
# ==============================================================================
def carregar_estado(projeto_dir: Path) -> dict:
    arq = pasta_ponte(projeto_dir) / "estado.json"
    if arq.exists():
        try:
            return json.loads(arq.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {
        "ultimo_hash_clipboard": "",
        "ultimo_script_py": "",
        "ultimos_editados": [],
        "tabela_canario": {},
        "turno_canario": 1,
        "tokens_sessao_acumulados": 0,
        "transacoes": [],
    }


def salvar_estado(projeto_dir: Path, estado: dict) -> None:
    arq = pasta_ponte(projeto_dir) / "estado.json"
    arq.write_text(json.dumps(estado, ensure_ascii=False, indent=2), encoding="utf-8")


def aplicar_operacoes_com_backup(
    projeto_dir: Path,
    operacoes: List[Tuple[str, str, str]],
    cfg: dict,
    texto_bruto_clip: str = "",
) -> Tuple[bool, List[str], str, bool, str]:
    plano_gravacao: List[Tuple[Path, str, str, bool]] = []
    blocos_estado: List[str] = []
    blocos_fontes: List[Tuple[str, str]] = []
    blocos_conhecimento: List[Tuple[str, str]] = []
    cache_conteudo: Dict[Path, str] = {}

    for tipo, caminho_rel, corpo in operacoes:
        if tipo == "ERRO_TRUNCADO":
            return False, [], corpo, False, ""
        if tipo == "ESTADO":
            blocos_estado.append(corpo)
            continue
        if tipo == "FONTES_PROJETO":
            if caminho_rel == "FONTES_SELECIONADAS_IA" or not caminho_rel.strip():
                chave_f = "FONTES_SELECIONADAS_IA"
            else:
                slug_f = re.sub(r"[^a-zA-Z0-9_-]+", "_", _remover_acentos(caminho_rel).lower()).strip("_")
                chave_f = f"FONTES:{slug_f}" if slug_f else "FONTES_SELECIONADAS_IA"
            blocos_fontes.append((chave_f, corpo))
            continue
        if tipo == "CONHECIMENTO_PROJETO":
            slug_limpo = re.sub(r"[^a-zA-Z0-9_-]+", "_", _remover_acentos(caminho_rel).lower()).strip("_") or "regra"
            blocos_conhecimento.append((slug_limpo, corpo))
            continue

        try:
            alvo = validar_caminho_destino(projeto_dir, caminho_rel)
        except ValueError as e:
            return False, [], f"BLOQUEIO DE CAMINHO: {e}", False, ""

        rel_norm = alvo.relative_to(projeto_dir.resolve()).as_posix()
        existia = alvo.exists() or (alvo in cache_conteudo)

        if tipo == "ARQUIVO":
            novo = corpo
            if novo and not novo.endswith("\n"):
                novo += "\n"
        elif tipo == "PATCH":
            if not existia:
                return False, [], (
                    f"FALHA_PATCH: arquivo '{rel_norm}' ainda não existe localmente. "
                    "Envie `# === ARQUIVO: ... ===` completo."
                ), False, ""
            base_atual = cache_conteudo[alvo] if alvo in cache_conteudo else alvo.read_text(encoding="utf-8", errors="replace")
            try:
                novo = aplicar_patch_texto(base_atual, corpo, rel_norm)
            except ValueError as e:
                return False, [], str(e), False, ""
        else:
            return False, [], f"Tipo de bloco desconhecido: {tipo}", False, ""

        violacoes = auditar_seguranca_codigo(rel_norm, novo, cfg)
        if violacoes:
            return False, [], "TRAVA DE SEGURANÇA ACIONADA:\n- " + "\n- ".join(violacoes), False, ""

        if rel_norm.endswith(".py"):
            try:
                compile(novo, rel_norm, "exec")
            except SyntaxError as e:
                ln = e.lineno or 1
                linhas_n = novo.splitlines()
                ini, fim = max(1, ln - 4), min(len(linhas_n), ln + 4)
                ctx = "\n".join(
                    f"{'>>>' if i == ln else '   '} {i:4d} | {linhas_n[i - 1]}"
                    for i in range(ini, fim + 1)
                )
                return False, [], (
                    f"ERRO_SINTAXE_PYTHON em '{rel_norm}' (linha {ln}: {e.msg}). "
                    "O arquivo local NÃO foi sobrescrito:\n"
                    f"{ctx}"
                ), False, ""

        cache_conteudo[alvo] = novo
        plano_gravacao.append((alvo, rel_norm, novo, alvo.exists()))

    compactou, msg_canario = verificar_compactacao_canario(projeto_dir, texto_bruto_clip, blocos_estado)

    finais: Dict[Path, Tuple[str, str, bool]] = {}
    for alvo, rel_norm, novo, existia_disco in plano_gravacao:
        existia_orig = finais[alvo][2] if alvo in finais else existia_disco
        finais[alvo] = (rel_norm, novo, existia_orig)

    aplicados_rel: List[str] = []
    ts = dt.datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:19]

    if finais:
        dir_snap = pasta_ponte(projeto_dir) / "historico" / ts
        dir_snap.mkdir(parents=True, exist_ok=True)
        registro_arquivos = []

        for alvo, (rel_norm, novo, existia_disco) in finais.items():
            nome_bkp = rel_norm.replace("/", "__")
            if existia_disco:
                shutil.copy2(alvo, dir_snap / nome_bkp)
            registro_arquivos.append({
                "arquivo": rel_norm,
                "existia": existia_disco,
                "backup": nome_bkp if existia_disco else None,
            })
            alvo.parent.mkdir(parents=True, exist_ok=True)
            alvo.write_text(novo, encoding="utf-8")
            aplicados_rel.append(rel_norm)

        estado = carregar_estado(projeto_dir)
        estado.setdefault("transacoes", []).append({
            "id": ts,
            "data_hora": dt.datetime.now().isoformat(timespec="seconds"),
            "arquivos": registro_arquivos,
        })
        estado["transacoes"] = estado["transacoes"][-50:]
        py_aplicados = [r for r in aplicados_rel if r.endswith(".py") and Path(r).name != "ponte.py"]
        if py_aplicados:
            estado["ultimo_script_py"] = py_aplicados[-1]
            atuais_ed = [x for x in estado.get("ultimos_editados", []) if x not in py_aplicados]
            estado["ultimos_editados"] = (py_aplicados + atuais_ed)[:12]
        salvar_estado(projeto_dir, estado)

    estado_atualizado = False
    for corpo_est in blocos_estado:
        if atualizar_memoria_por_bloco_estado(projeto_dir, corpo_est):
            estado_atualizado = True

    fontes_atualizadas = False
    for chave_f, corpo_f in blocos_fontes:
        if corpo_f.strip():
            registrar_no_catalogo_fontes(
                projeto_dir, chave_f, corpo_f.strip(), substituir_brutos_se_curado=True
            )
            fontes_atualizadas = True

    topicos_gravados: List[str] = []
    for slug, corpo_k in blocos_conhecimento:
        if corpo_k.strip():
            registrar_no_catalogo_fontes(projeto_dir, f"CONHECIMENTO:{slug}", corpo_k.strip())
            topicos_gravados.append(slug)

    partes_msg = []
    if aplicados_rel:
        partes_msg.append(f"Aplicados {len(aplicados_rel)} arq(s) [{ts}]: {', '.join(aplicados_rel)}")
    if estado_atualizado:
        partes_msg.append("CONTEXTO_PROJETO.md atualizado")
    if fontes_atualizadas:
        partes_msg.append("Tabelas do projeto gravadas em CATALOGO_FONTES.md")
    if topicos_gravados:
        partes_msg.append(f"Conhecimento integral gravado: {', '.join(topicos_gravados)}")
    return True, aplicados_rel, (" | ".join(partes_msg) or "Estado verificado"), compactou, msg_canario


def desfazer_ultima_transacao(projeto_dir: Path) -> str:
    estado = carregar_estado(projeto_dir)
    transacoes = estado.get("transacoes", [])
    if not transacoes:
        return "Nenhuma alteração anterior registrada no histórico para desfazer."

    ultima = transacoes.pop()
    dir_snap = pasta_ponte(projeto_dir) / "historico" / ultima["id"]
    restaurados: List[str] = []

    for item in ultima.get("arquivos", []):
        alvo = (projeto_dir / item["arquivo"]).resolve()
        if item.get("existia") and item.get("backup"):
            arq_bkp = dir_snap / item["backup"]
            if arq_bkp.exists():
                alvo.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(arq_bkp, alvo)
                restaurados.append(f"{item['arquivo']} (restaurado)")
        else:
            if alvo.exists():
                alvo.unlink()
                restaurados.append(f"{item['arquivo']} (arquivo novo removido)")

    salvar_estado(projeto_dir, estado)
    return f"UNDO concluído (snapshot {ultima['id']}): " + ", ".join(restaurados)


# ==============================================================================
# 6. PIPELINE DE EXECUÇÃO DUPLA (`tests_auto.py` -> `run.py`) + GUARDIÃO RUNTIME
# ==============================================================================
_REGEX_TRACE_FILE = re.compile(r'File "([^"]+)", line (\d+)')


def escolher_script_alvo(projeto_dir: Path, cfg: dict) -> Optional[Path]:
    configurado = str(cfg.get("SCRIPT_PRINCIPAL", "")).strip()
    if configurado:
        p = (projeto_dir / configurado).resolve()
        return p if p.exists() else None

    for padrao_entrada in ("run.py", "main.py"):
        p_ent = (projeto_dir / padrao_entrada).resolve()
        if p_ent.exists():
            return p_ent

    estado = carregar_estado(projeto_dir)
    ult = estado.get("ultimo_script_py", "")
    candidatos = [
        p for p in sorted(projeto_dir.glob("*.py"))
        if p.name not in ARQUIVOS_IGNORADOS and p.name != "tests_auto.py" and not p.name.startswith("_")
    ]
    com_main = [p for p in candidatos if "__main__" in p.read_text(encoding="utf-8", errors="replace")]
    if ult and (projeto_dir / ult).exists() and Path(ult).name != "tests_auto.py":
        p_ult = (projeto_dir / ult).resolve()
        if p_ult in com_main or not com_main:
            return p_ult
    if com_main:
        return com_main[0]
    if candidatos:
        return candidatos[-1]
    return (projeto_dir / "tests_auto.py").resolve() if (projeto_dir / "tests_auto.py").exists() else None


def executar_pipeline_projeto(projeto_dir: Path, cfg: dict) -> Optional[dict]:
    """
    Testa automaticamente refatorações e divisões de arquivos sem interação do usuário:
    1. Se `tests_auto.py` existir (e SCRIPT_PRINCIPAL não estiver fixado em outro arquivo),
       roda `tests_auto.py` PRIMEIRO. Se falhar, aborta na hora e reporta o erro!
    2. Em seguida, roda o script principal (`run.py` / `main.py`).
    """
    arq_tests = (projeto_dir / "tests_auto.py").resolve()
    alvo = escolher_script_alvo(projeto_dir, cfg)
    script_fixo = str(cfg.get("SCRIPT_PRINCIPAL", "")).strip()

    res_tests = None
    if arq_tests.exists() and not script_fixo and (alvo is None or alvo.resolve() != arq_tests):
        print("[AUTOTESTE] Rodando tests_auto.py ...")
        res_tests = executar_script(projeto_dir, arq_tests, cfg, usar_args=False)
        print(f"[AUTOTESTE] {res_tests['status']} em {res_tests['duracao_s']}s")
        if res_tests["status"] != "PASS":
            res_tests["resumo_autoteste"] = f"FALHOU ({res_tests['duracao_s']}s)"
            return res_tests

    if alvo and alvo.exists():
        print(f"[RODANDO] {alvo.name} ...")
        res_main = executar_script(projeto_dir, alvo, cfg, usar_args=True)
        print(f"[STATUS] {res_main['status']} em {res_main['duracao_s']}s")
        if res_tests is not None:
            res_main["resumo_autoteste"] = f"PASS ({res_tests['duracao_s']}s)"
            if res_tests["stdout"].strip():
                res_main["stdout"] = (
                    "[tests_auto.py]\n" + res_tests["stdout"].strip() + "\n\n[" + alvo.name + "]\n" + res_main["stdout"]
                ).strip()
        return res_main

    return res_tests


_CODIGO_GUARDIAO_SITECUSTOMIZE = '''# -*- coding: utf-8 -*-
"""Guardião Runtime injetado automaticamente pelo ponte.py.
Bloqueia no nível do interpretador Python qualquer escrita, exclusão ou renomeação
fora da pasta local do projeto (proteção 100% de I:\\ e pastas externas).
"""
import builtins
import io
import os
import shutil
from pathlib import Path

_PROJ_RAW = os.environ.get("PONTE_PROJETO_DIR", "")
if _PROJ_RAW:
    _RAIZES_PERMITIDAS = [Path(_PROJ_RAW).resolve()]
    try:
        _home = Path.home().resolve()
        for _sub in (".ipython", ".matplotlib", ".cache"):
            _RAIZES_PERMITIDAS.append((_home / _sub).resolve())
    except Exception:
        pass

    _DISPOSITIVOS_LIVRES = {"nul", "con", "prn", "aux", "/dev/null", "/dev/stdout", "/dev/stderr"}

    def _checar_destino_escrita(caminho, operacao: str) -> None:
        if isinstance(caminho, int):
            return
        try:
            s = os.fsdecode(caminho)
        except Exception:
            return
        if not s or s.strip().lower() in _DISPOSITIVOS_LIVRES:
            return
        if s.startswith("\\\\\\\\") or s.startswith("//"):
            raise PermissionError(f"[GUARDIAO PONTE] {operacao} BLOQUEADO em caminho de rede UNC: {s}")
        alvo = Path(s).resolve()
        for raiz in _RAIZES_PERMITIDAS:
            try:
                alvo.relative_to(raiz)
                return
            except ValueError:
                continue
        raise PermissionError(
            f"[GUARDIAO PONTE] {operacao} BLOQUEADO fora da pasta do projeto: {alvo}. "
            f"Drives de rede (I:\\\\, V:\\\\) e pastas externas são 100% SOMENTE LEITURA!"
        )

    _orig_open = builtins.open
    _orig_os_open = os.open
    _orig_remove = os.remove
    _orig_unlink = os.unlink
    _orig_rmdir = os.rmdir
    _orig_rename = os.rename
    _orig_replace = os.replace
    _orig_rmtree = shutil.rmtree
    _orig_move = shutil.move

    def _open_protegido(file, mode="r", *args, **kwargs):
        if any(flag in str(mode) for flag in ("w", "a", "x", "+")):
            _checar_destino_escrita(file, f"open(mode={mode!r})")
        return _orig_open(file, mode, *args, **kwargs)

    _FLAGS_ESCRITA_OS = (
        os.O_WRONLY | os.O_RDWR | os.O_CREAT | os.O_TRUNC | getattr(os, "O_APPEND", 0)
    )

    def _os_open_protegido(path, flags, *args, **kwargs):
        if flags & _FLAGS_ESCRITA_OS:
            _checar_destino_escrita(path, "os.open(escrita)")
        return _orig_os_open(path, flags, *args, **kwargs)

    def _remove_protegido(path, *args, **kwargs):
        _checar_destino_escrita(path, "os.remove")
        return _orig_remove(path, *args, **kwargs)

    def _unlink_protegido(path, *args, **kwargs):
        _checar_destino_escrita(path, "os.unlink")
        return _orig_unlink(path, *args, **kwargs)

    def _rmdir_protegido(path, *args, **kwargs):
        _checar_destino_escrita(path, "os.rmdir")
        return _orig_rmdir(path, *args, **kwargs)

    def _rename_protegido(src, dst, *args, **kwargs):
        _checar_destino_escrita(src, "os.rename(origem)")
        _checar_destino_escrita(dst, "os.rename(destino)")
        return _orig_rename(src, dst, *args, **kwargs)

    def _replace_protegido(src, dst, *args, **kwargs):
        _checar_destino_escrita(src, "os.replace(origem)")
        _checar_destino_escrita(dst, "os.replace(destino)")
        return _orig_replace(src, dst, *args, **kwargs)

    def _rmtree_protegido(path, *args, **kwargs):
        _checar_destino_escrita(path, "shutil.rmtree")
        return _orig_rmtree(path, *args, **kwargs)

    def _move_protegido(src, dst, *args, **kwargs):
        _checar_destino_escrita(src, "shutil.move(origem)")
        _checar_destino_escrita(dst, "shutil.move(destino)")
        return _orig_move(src, dst, *args, **kwargs)

    builtins.open = _open_protegido
    io.open = _open_protegido
    os.open = _os_open_protegido
    os.remove = _remove_protegido
    os.unlink = _unlink_protegido
    os.rmdir = _rmdir_protegido
    os.rename = _rename_protegido
    os.replace = _replace_protegido
    shutil.rmtree = _rmtree_protegido
    shutil.move = _move_protegido
'''


def _preparar_guardiao_runtime(projeto_dir: Path) -> Path:
    dir_g = pasta_ponte(projeto_dir) / "guardiao_runtime"
    dir_g.mkdir(parents=True, exist_ok=True)
    arq_sc = dir_g / "sitecustomize.py"
    if not arq_sc.exists() or arq_sc.read_text(encoding="utf-8") != _CODIGO_GUARDIAO_SITECUSTOMIZE:
        arq_sc.write_text(_CODIGO_GUARDIAO_SITECUSTOMIZE, encoding="utf-8")
    return dir_g


def _alertar_se_projeto_na_rede(projeto_dir: Path) -> None:
    s = str(projeto_dir.resolve())
    if s.startswith("\\\\") or re.match(r"^[IVZ]:\\", s, re.IGNORECASE):
        print(
            f"\n[ALERTA CRÍTICO] Sua pasta de projeto ({s}) está num drive de rede!\n"
            "Crie seus projetos sempre no disco local (ex.: C:\\Users\\voce\\Projetos\\...)!\n"
        )


def executar_script(projeto_dir: Path, script_alvo: Path, cfg: dict, usar_args: bool = True) -> dict:
    _alertar_se_projeto_na_rede(projeto_dir)
    garantir_estrutura_pastas(projeto_dir)
    args = [str(a) for a in cfg.get("ARGS_EXECUCAO", [])] if usar_args else []
    timeout = int(cfg.get("TIMEOUT_SEGUNDOS", 180))
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONDONTWRITEBYTECODE"] = "1"

    dir_tmp_local = pasta_ponte(projeto_dir) / "tmp_exec"
    dir_tmp_local.mkdir(parents=True, exist_ok=True)
    env["TEMP"] = str(dir_tmp_local)
    env["TMP"] = str(dir_tmp_local)
    env["TMPDIR"] = str(dir_tmp_local)

    if cfg.get("BLOQUEAR_ESCRITA_REDE", True):
        dir_guardiao = _preparar_guardiao_runtime(projeto_dir)
        env["PONTE_PROJETO_DIR"] = str(projeto_dir.resolve())
        py_path_atual = env.get("PYTHONPATH", "")
        env["PYTHONPATH"] = f"{dir_guardiao}{os.pathsep}{py_path_atual}" if py_path_atual else str(dir_guardiao)

    t0 = time.perf_counter()
    try:
        proc = subprocess.run(
            [sys.executable, str(script_alvo), *args],
            cwd=str(projeto_dir),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            env=env,
        )
        duracao = time.perf_counter() - t0
        status = "PASS" if proc.returncode == 0 else "FAIL"
        stdout = sanitizar_segredos(proc.stdout or "")
        stderr = sanitizar_segredos(proc.stderr or "")
    except subprocess.TimeoutExpired as e:
        duracao = time.perf_counter() - t0
        status = "TIMEOUT"
        stdout = sanitizar_segredos((e.stdout or "") if isinstance(e.stdout, str) else "")
        stderr = f"Execução excedeu o limite de {timeout}s."
        proc = None

    trecho_codigo_erro, arq_erro_rel = "", ""
    if status != "PASS" and stderr:
        trecho_codigo_erro, arq_erro_rel = _extrair_trecho_local_do_erro(projeto_dir, stderr)

    est = carregar_estado(projeto_dir)
    est["ultimo_arquivo_erro"] = arq_erro_rel if status != "PASS" else ""
    salvar_estado(projeto_dir, est)

    return {
        "status": status,
        "script": script_alvo.relative_to(projeto_dir.resolve()).as_posix(),
        "returncode": 0 if status == "PASS" else (proc.returncode if proc else -1),
        "duracao_s": round(duracao, 2),
        "stdout": stdout,
        "stderr": stderr,
        "trecho_erro": trecho_codigo_erro,
        "arquivo_erro": arq_erro_rel,
        "data_hora": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def _extrair_trecho_local_do_erro(projeto_dir: Path, stderr: str) -> Tuple[str, str]:
    raiz = projeto_dir.resolve()
    frames = list(_REGEX_TRACE_FILE.finditer(stderr))
    for m in reversed(frames):
        arq_str, linha_str = m.group(1), m.group(2)
        try:
            arq = Path(arq_str).resolve()
            rel = arq.relative_to(raiz).as_posix()
            if rel.startswith("_ponte/"):
                continue
            num_linha = int(linha_str)
            if not arq.exists():
                continue
            linhas = arq.read_text(encoding="utf-8", errors="replace").splitlines()
            ini, fim = max(1, num_linha - 5), min(len(linhas), num_linha + 5)
            bloco = [f"Trecho atual em `{rel}` ao redor da linha {num_linha}:"]
            for ln in range(ini, fim + 1):
                seta = ">>>" if ln == num_linha else "   "
                bloco.append(f"{seta} {ln:4d} | {linhas[ln - 1]}")
            return "\n".join(bloco), rel
        except Exception:
            continue
    return "", ""


def formatar_retorno_ponte(
    projeto_dir: Path,
    acao_aplicada: str,
    resultado_exec: Optional[dict],
    cfg: dict,
    erro_aplicacao: str = "",
) -> str:
    max_linhas = int(cfg.get("MAX_LINHAS_RETORNO", 70))
    teto_py = int(cfg.get("TETO_LINHAS_ARQUIVO_PY", 450))
    estado = carregar_estado(projeto_dir)
    linhas_out = ["=== RETORNO_PONTE ==="]

    if estado.get("tabela_canario"):
        prox_ch = chave_turno_canario_atual(estado)
        linhas_out.append(
            f"DESAFIO_CANARIO_M1: {prox_ch} "
            f"(consulte literalmente TABELA_CANARIO_M1 na Mensagem 1 e responda CANARIO_M1: {prox_ch}=<CODIGO>; nunca chute)"
        )

    if erro_aplicacao:
        linhas_out.append("STATUS: ERRO_APLICACAO")
        linhas_out.append(f"DETALHE: {sanitizar_segredos(erro_aplicacao)}")
    elif resultado_exec is None:
        linhas_out.append("STATUS: MEMORIA_OU_ARQUIVO_ATUALIZADO")
        linhas_out.append(f"ACAO: {acao_aplicada}")
    else:
        info_auto = f" | tests_auto.py: {resultado_exec['resumo_autoteste']}" if resultado_exec.get("resumo_autoteste") else ""
        linhas_out.append(
            f"STATUS: {resultado_exec['status']} "
            f"(script: {resultado_exec['script']} | {resultado_exec['duracao_s']}s{info_auto})"
        )
        if acao_aplicada:
            linhas_out.append(f"APLICADO: {acao_aplicada}")

        stdout = resultado_exec["stdout"].strip()
        if stdout:
            l_std = stdout.splitlines()
            if len(l_std) > max_linhas:
                meio = max_linhas // 2
                l_std = (
                    l_std[:meio]
                    + [f"... [{len(stdout.splitlines()) - max_linhas} linhas omitidas] ..."]
                    + l_std[-meio:]
                )
            linhas_out.append("SAIDA_CONSOLE:")
            linhas_out.extend(l_std)
        else:
            linhas_out.append("SAIDA_CONSOLE: (vazia)")

        if resultado_exec["status"] != "PASS":
            stderr = resultado_exec["stderr"].strip()
            if stderr:
                l_err = stderr.splitlines()
                if len(l_err) > 28:
                    l_err = ["... (início do traceback omitido) ..."] + l_err[-28:]
                linhas_out.append("ERRO_TRACEBACK:")
                linhas_out.extend(l_err)
            if resultado_exec.get("trecho_erro"):
                linhas_out.append("CODIGO_NA_LINHA_DO_ERRO:")
                linhas_out.append(resultado_exec["trecho_erro"])

    arqs = listar_arquivos_projeto(projeto_dir, cfg)
    inchados: List[str] = []
    if arqs:
        itens_inv = []
        for p in arqs[:18]:
            rel = p.relative_to(projeto_dir.resolve()).as_posix()
            n_lin = _contar_linhas(p)
            itens_inv.append(f"{rel} ({n_lin}L)")
            if p.suffix.lower() == ".py" and n_lin > teto_py:
                inchados.append(f"{rel} ({n_lin}L > limiar {teto_py}L)")
        linhas_out.append(f"ARQUIVOS_PROJETO: {', '.join(itens_inv)}")

    if inchados:
        linhas_out.append(
            f"SUGESTAO_MODULARIZACAO_AUTOMATICA: {', '.join(inchados)}. "
            "Quando oportuno, divida por responsabilidade e valide automaticamente com `tests_auto.py` + `run.py`."
        )

    linhas_out.append("=== FIM_RETORNO_PONTE ===")
    texto_final = sanitizar_segredos("\n".join(linhas_out) + "\n")
    (pasta_ponte(projeto_dir) / "ultimo_retorno.txt").write_text(texto_final, encoding="utf-8")
    return texto_final


# ==============================================================================
# 7. MENSAGEM 1 COMPLETA PARA CHAT NOVO (TABELA-CANÁRIO + 55K TOKENS SEM PERDA!)
# ==============================================================================
def listar_arquivos_projeto(projeto_dir: Path, cfg: dict) -> List[Path]:
    raiz = projeto_dir.resolve()
    foco = [f.strip().replace("\\", "/") for f in cfg.get("ARQUIVOS_FOCO", []) if str(f).strip()]
    if foco:
        return [(raiz / rel).resolve() for rel in foco if (raiz / rel).exists() and (raiz / rel).is_file()]

    encontrados: List[Path] = []
    for p in sorted(raiz.rglob("*")):
        if not p.is_file():
            continue
        rel_parts = p.relative_to(raiz).parts
        if any(parte in PASTAS_IGNORADAS or parte.startswith(".historico") for parte in rel_parts[:-1]):
            continue
        if p.name in ARQUIVOS_IGNORADOS or p.name.startswith("~$"):
            continue
        if p.suffix.lower() in EXTENSOES_CODIGO:
            if p.stat().st_size <= 650_000:
                encontrados.append(p)
    return encontrados


def mapear_simbolos_python(conteudo: str) -> List[Tuple[str, int, int]]:
    try:
        arvore = ast.parse(conteudo)
    except SyntaxError:
        return []
    simbolos: List[Tuple[str, int, int]] = []
    for node in arvore.body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            args = [a.arg for a in node.args.args]
            fim = getattr(node, "end_lineno", node.lineno) or node.lineno
            doc = ast.get_docstring(node) or ""
            resumo_doc = f" — {doc.splitlines()[0][:65]}" if doc else ""
            simbolos.append((f"def {node.name}({', '.join(args)}){resumo_doc}", node.lineno, fim))
        elif isinstance(node, ast.ClassDef):
            fim = getattr(node, "end_lineno", node.lineno) or node.lineno
            simbolos.append((f"class {node.name}", node.lineno, fim))
    return simbolos


def extrair_trecho_codigo(projeto_dir: Path, consulta: str, cfg: dict) -> str:
    termo = consulta.strip()
    raiz = projeto_dir.resolve()

    cand_arq = (raiz / termo).resolve()
    if cand_arq.exists() and cand_arq.is_file():
        rel = cand_arq.relative_to(raiz).as_posix()
        corpo = sanitizar_segredos(cand_arq.read_text(encoding="utf-8", errors="replace"))
        return f"# Arquivo completo `{rel}`:\n```python\n# === ARQUIVO: {rel} ===\n{corpo}\n```\n"

    arqs = [p for p in listar_arquivos_projeto(projeto_dir, cfg) if p.suffix.lower() == ".py"]
    m_linhas = re.match(r"^(?:([^:\s]+):)?L?(\d+)\s*-\s*L?(\d+)$", termo, re.IGNORECASE)
    if m_linhas:
        nome_arq, ini_s, fim_s = m_linhas.group(1), m_linhas.group(2), m_linhas.group(3)
        alvo = (raiz / nome_arq).resolve() if nome_arq else escolher_script_alvo(projeto_dir, cfg)
        if not alvo or not alvo.exists():
            raise FileNotFoundError(f"Arquivo não encontrado: {nome_arq or '(principal)'}")
        linhas = sanitizar_segredos(alvo.read_text(encoding="utf-8", errors="replace")).splitlines()
        ini, fim = max(1, int(ini_s)), min(len(linhas), int(fim_s))
        rel = alvo.relative_to(raiz).as_posix()
        return f"# Trecho de `{rel}` (L{ini}-L{fim}):\n```python\n" + "\n".join(linhas[ini - 1:fim]) + "\n```\n"

    achados: List[str] = []
    for p in arqs:
        texto_cru = p.read_text(encoding="utf-8", errors="replace")
        try:
            arvore = ast.parse(texto_cru)
        except SyntaxError:
            continue
        linhas = texto_cru.splitlines()
        rel = p.relative_to(raiz).as_posix()
        for node in ast.walk(arvore):
            if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
                if node.name.lower() == termo.lower() or termo.lower() in node.name.lower():
                    ini = node.lineno
                    fim = getattr(node, "end_lineno", ini) or ini
                    if getattr(node, "decorator_list", None):
                        ini = min(ini, *(d.lineno for d in node.decorator_list))
                    corpo = sanitizar_segredos("\n".join(linhas[ini - 1:fim]))
                    achados.append(f"# Trecho exato de `{rel}` — `{node.name}` (L{ini}-L{fim}):\n```python\n{corpo}\n```")
    if not achados:
        raise ValueError(f"Nenhum arquivo, função ou classe '{termo}' encontrado no projeto.")
    return "\n\n".join(achados[:4]) + "\n"


def montar_pacote_chat_novo(
    projeto_dir: Path,
    cfg: dict,
    nova_tabela_canario: Optional[Dict[str, str]] = None,
) -> Tuple[str, Path, dict]:
    raiz = projeto_dir.resolve()
    garantir_estrutura_pastas(raiz)
    orcamento_tokens = int(cfg.get("ORCAMENTO_TOKENS_CHAT_NOVO", 55_000))
    orcamento_chars = orcamento_tokens * 4

    estado = carregar_estado(raiz)
    tabela_can = nova_tabela_canario or estado.get("tabela_canario") or gerar_tabela_canario(40)
    linha_canario = formatar_linha_tabela_canario(tabela_can)

    arq_ctx = garantir_contexto_md(raiz)
    arq_cat = raiz / "CATALOGO_FONTES.md"
    arq_ret = pasta_ponte(raiz) / "ultimo_retorno.txt"
    arqs_codigo = listar_arquivos_projeto(raiz, cfg)

    secoes_md: List[str] = [
        "=== MENSAGEM_1_CHAT_NOVO ===",
        linha_canario,
        "DESAFIO_CANARIO_M1: T01",
        "<INSTRUCOES_SISTEMA>",
        PROMPT_SISTEMA_EMBUTIDO.strip(),
        "</INSTRUCOES_SISTEMA>",
    ]

    blocos_docx: List[Tuple[str, str]] = [
        ("Heading1", f"PACOTE COMPLETO DE CONTINUIDADE — {raiz.name}"),
        ("Code", linha_canario),
    ]

    txt_ctx = sanitizar_segredos(arq_ctx.read_text(encoding="utf-8", errors="replace").strip())
    secoes_md.append(f"\n<CONTEXTO_PROJETO>\n{txt_ctx}\n</CONTEXTO_PROJETO>")
    blocos_docx.append(("Heading2", "1. Estado Vivo (CONTEXTO_PROJETO.md)"))
    for l in txt_ctx.splitlines():
        blocos_docx.append(("Normal", l))

    if arq_cat.exists():
        txt_cat = sanitizar_segredos(arq_cat.read_text(encoding="utf-8", errors="replace").strip())
        if txt_cat:
            secoes_md.append(f"\n<MEMORIA_REGRAS_LEIS_E_TABELAS>\n{txt_cat}\n</MEMORIA_REGRAS_LEIS_E_TABELAS>")
            blocos_docx.append(("Heading2", "2. Memória Integral de Regras, Leis e Tabelas do Projeto"))
            for l in txt_cat.splitlines():
                blocos_docx.append(("Code", l))

    if arq_ret.exists():
        txt_ret = sanitizar_segredos(arq_ret.read_text(encoding="utf-8", errors="replace").strip())
        if txt_ret:
            secoes_md.append(f"\n<ULTIMA_EXECUCAO>\n{txt_ret}\n</ULTIMA_EXECUCAO>")
            blocos_docx.append(("Heading2", "3. Última Execução Local"))
            for l in txt_ret.splitlines():
                blocos_docx.append(("Code", l))

    mapa_linhas = ["## Mapa Completo de Módulos e Funções"]
    blocos_docx.append(("Heading2", "4. Mapa Completo de Módulos e Funções"))
    conteudos_por_rel: Dict[str, str] = {}
    for p in arqs_codigo:
        rel = p.relative_to(raiz).as_posix()
        c = sanitizar_segredos(p.read_text(encoding="utf-8", errors="replace"))
        conteudos_por_rel[rel] = c
        item_cab = f"- `{rel}` ({len(c.splitlines())} linhas)"
        mapa_linhas.append(item_cab)
        blocos_docx.append(("Code", item_cab))
        if p.suffix.lower() == ".py":
            simbs = mapear_simbolos_python(c)
            publicos = [s for s in simbs if not s[0].startswith("def _")]
            exibidos = (publicos if len(simbs) > 20 and publicos else simbs)[:20]
            for ass, li, lf in exibidos:
                sub = f"    L{li}-L{lf}: {ass}"
                mapa_linhas.append(sub)
                blocos_docx.append(("Code", sub))
            if len(simbs) > len(exibidos):
                extra = f"    ... (+{len(simbs) - len(exibidos)} funções internas; use `ponte.py trecho {rel}`)"
                mapa_linhas.append(extra)
                blocos_docx.append(("Code", extra))
    if not arqs_codigo:
        mapa_linhas.append("- (Projeto novo: nenhum arquivo `.py` criado ainda)")
    secoes_md.append("\n" + "\n".join(mapa_linhas))

    chars_usados = sum(len(s) for s in secoes_md)
    ordem_prioridade = _ordenar_arquivos_por_relevancia(arqs_codigo, raiz, estado)

    incluidos_integrais: List[str] = []
    omitidos_estaveis: List[str] = []
    secoes_codigo: List[str] = []
    blocos_docx.append(("Heading2", "5. Versão Mais Atualizada de Cada Módulo do Código"))

    for p in ordem_prioridade:
        rel = p.relative_to(raiz).as_posix()
        c = conteudos_por_rel[rel]
        custo = len(c) + 120
        if (chars_usados + custo <= orcamento_chars) or (not incluidos_integrais and custo <= orcamento_chars * 1.5):
            incluidos_integrais.append(rel)
            chars_usados += custo
            secoes_codigo.append(f"### `{rel}`\n```python\n# === ARQUIVO: {rel} ===\n{c.rstrip()}\n```")
            blocos_docx.append(("Heading2", f"ARQUIVO: {rel}"))
            blocos_docx.append(("Code", f"# === ARQUIVO: {rel} ==="))
            for l in c.splitlines():
                blocos_docx.append(("Code", l))
        else:
            omitidos_estaveis.append(rel)

    if secoes_codigo:
        secoes_md.append("\n<CODIGO_ATUAL_DO_PROJETO>\n" + "\n\n".join(secoes_codigo) + "\n</CODIGO_ATUAL_DO_PROJETO>")
    if omitidos_estaveis:
        aviso_om = (
            "\n> Módulos adicionais estáveis no disco (ver contratos no Mapa acima; peça `python ponte.py trecho <arquivo>` para editar): "
            + ", ".join(f"`{x}`" for x in omitidos_estaveis)
        )
        secoes_md.append(aviso_om)
        blocos_docx.append(("Normal", aviso_om.strip()))

    secoes_md.append(
        "\n=== FIM_PACOTE_INICIAL ===\n"
        "Responda `🟢 CANÁRIO T01: <código>` na 1ª linha e execute o pedido abaixo (ou o `Próximo Passo Imediato`):\n"
    )
    texto_pacote = "\n".join(secoes_md)

    arq_enxuto_docx = pasta_ponte(raiz) / "CHAT_NOVO_ENXUTO.docx"
    _gravar_openxml_docx(arq_enxuto_docx, blocos_docx)
    _espelhar_onedrive_se_configurado(arq_enxuto_docx, cfg)

    stats = {
        "tabela_canario": tabela_can,
        "caminho_enxuto_docx": str(arq_enxuto_docx),
        "arquivos_totais": len(arqs_codigo),
        "arquivos_integrais": len(incluidos_integrais),
        "arquivos_resumidos_ast": len(omitidos_estaveis),
        "tokens_estimados": max(1, len(texto_pacote) // 4),
    }
    return texto_pacote, arq_enxuto_docx, stats


def _ordenar_arquivos_por_relevancia(arqs: List[Path], raiz: Path, estado: dict) -> List[Path]:
    arq_erro = estado.get("ultimo_arquivo_erro", "")
    ult_editados = estado.get("ultimos_editados", [])

    def chave_ord(p: Path) -> Tuple[int, float]:
        rel = p.relative_to(raiz).as_posix()
        if rel == arq_erro:
            pri = 0
        elif rel in ult_editados:
            pri = 1 + ult_editados.index(rel)
        elif p.name in {"run.py", "main.py", "tests_auto.py"}:
            pri = 20
        else:
            pri = 50
        mtime = p.stat().st_mtime if p.exists() else 0.0
        return (pri, -mtime)

    return sorted(arqs, key=chave_ord)


def gerar_pacote_docx(projeto_dir: Path, cfg: dict) -> Tuple[Path, dict]:
    _, arq_enxuto, st_enxuto = montar_pacote_chat_novo(projeto_dir, cfg)
    raiz = projeto_dir.resolve()
    arq_ctx = garantir_contexto_md(raiz)
    arqs_codigo = listar_arquivos_projeto(raiz, cfg)
    blocos_full: List[Tuple[str, str]] = [("Heading1", f"BACKUP COMPLETO — {raiz.name}")]
    for l in sanitizar_segredos(arq_ctx.read_text(encoding="utf-8", errors="replace")).splitlines():
        blocos_full.append(("Normal", l))
    if (raiz / "CATALOGO_FONTES.md").exists():
        for l in sanitizar_segredos((raiz / "CATALOGO_FONTES.md").read_text(encoding="utf-8", errors="replace")).splitlines():
            blocos_full.append(("Code", l))
    total_chars = 0
    for p in arqs_codigo:
        rel = p.relative_to(raiz).as_posix()
        c = sanitizar_segredos(p.read_text(encoding="utf-8", errors="replace"))
        total_chars += len(c)
        blocos_full.append(("Heading2", f"ARQUIVO: {rel}"))
        blocos_full.append(("Code", f"# === ARQUIVO: {rel} ==="))
        for l in c.splitlines():
            blocos_full.append(("Code", l))

    destino_full = pasta_ponte(raiz) / "PACOTE_CONTEXTO.docx"
    _gravar_openxml_docx(destino_full, blocos_full)
    espelhado = _espelhar_onedrive_se_configurado(destino_full, cfg)
    return arq_enxuto, {
        "caminho": str(arq_enxuto),
        "caminho_backup_completo": str(destino_full),
        "arquivos_incluidos": st_enxuto["arquivos_totais"],
        "arquivos_integrais_enxuto": st_enxuto["arquivos_integrais"],
        "tokens_estimados": st_enxuto["tokens_estimados"],
        "tokens_backup_completo": max(1, total_chars // 4),
        "espelhado_em": espelhado,
    }


_REGEX_XML_INVALIDO = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _limpar_xml(texto: str) -> str:
    return xml_escape(_REGEX_XML_INVALIDO.sub("", texto))


def _gravar_openxml_docx(caminho_saida: Path, blocos: List[Tuple[str, str]]) -> None:
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        "</Types>"
    )
    rels_raiz = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="word/document.xml"/>'
        "</Relationships>"
    )
    word_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
        "</Relationships>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="21"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading1">'
        '<w:name w:val="heading 1"/><w:pPr><w:spacing w:before="240" w:after="120"/></w:pPr>'
        '<w:rPr><w:b/><w:color w:val="1F4E79"/><w:sz w:val="32"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading2">'
        '<w:name w:val="heading 2"/><w:pPr><w:spacing w:before="200" w:after="80"/></w:pPr>'
        '<w:rPr><w:b/><w:color w:val="2E75B6"/><w:sz w:val="26"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Code">'
        '<w:name w:val="Code"/><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/><w:sz w:val="18"/></w:rPr></w:style>'
        "</w:styles>"
    )
    paragrafos_xml = [
        f'<w:p><w:pPr><w:pStyle w:val="{estilo}"/></w:pPr>'
        f'<w:r><w:t xml:space="preserve">{_limpar_xml(linha)}</w:t></w:r></w:p>'
        for estilo, linha in blocos
    ]
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body>" + "".join(paragrafos_xml) + "<w:sectPr/></w:body></w:document>"
    )
    caminho_saida.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(caminho_saida, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels_raiz)
        zf.writestr("word/_rels/document.xml.rels", word_rels)
        zf.writestr("word/styles.xml", styles_xml)
        zf.writestr("word/document.xml", document_xml)


def _espelhar_onedrive_se_configurado(arquivo_gerado: Path, cfg: dict) -> str:
    destino_cfg = str(cfg.get("PASTA_ESPELHO_ONEDRIVE", "")).strip()
    if not destino_cfg:
        return ""
    pasta_dest = Path(destino_cfg)
    pasta_dest.mkdir(parents=True, exist_ok=True)
    alvo = pasta_dest / arquivo_gerado.name
    shutil.copy2(arquivo_gerado, alvo)
    return str(alvo)


# ==============================================================================
# 8. AUTO-DESCOBERTA E EXTRAÇÃO DE DW (`dw`), DADOS (`raiox`) E LEIS (`lei` SEM CORTE!)
# ==============================================================================
def buscar_no_dicionario_dw(
    projeto_dir: Path,
    caminho_dw: str,
    termos_str: str,
    cfg: dict,
    max_linhas: int = 500,
) -> str:
    """
    - Se `caminho_dw` estiver vazio, descobre automaticamente em `dicionario_dw/`!
    - Se `termos_str` estiver vazio, lista o ÍNDICE de todas as tabelas disponíveis no dicionário!
    - Se `termos_str` for informado, extrai todas as colunas das tabelas correspondentes.
    """
    fonte = resolver_arquivo_insumo(projeto_dir, caminho_dw) if caminho_dw.strip() else autodescobrir_dicionario_dw(projeto_dir, cfg)
    if not fonte or not fonte.exists():
        raise FileNotFoundError(
            "Nenhum arquivo de metadados do DW encontrado. Coloque o arquivo na subpasta "
            "`dicionario_dw/` do projeto (ou configure DICIONARIO_DW_PADRAO)."
        )

    termos = [_remover_acentos(t).lower().strip() for t in re.split(r"[,;]+|\s+", termos_str) if len(t.strip()) >= 2]
    ext = fonte.suffix.lower()
    linhas_resultado: List[str] = [
        "=== BUSCA_DICIONARIO_DW ===",
        f"FONTE_DW: {fonte.name} | MODO: {'FILTRO (' + ', '.join(termos) + ')' if termos else 'ÍNDICE GERAL DE TABELAS'}",
        "Instrução para a IA: escolha APENAS as tabelas e colunas realmente necessárias para este projeto "
        "(quantas o projeto precisar, sem limite fixo, deixando de fora o restante não usado do DW) "
        "e grave-as completas em `# === FONTES_PROJETO ===` (ou `# === FONTES_PROJETO: <nome_tabela> ===` para acrescentar mais depois)!",
        "",
    ]

    if ext in {".xlsx", ".xlsm", ".xls"}:
        import pandas as pd  # type: ignore
        xl = pd.ExcelFile(fonte)
        for aba in xl.sheet_names[:16]:
            df = pd.read_excel(fonte, sheet_name=aba)
            linhas_resultado.extend(_processar_tabela_dw(df.astype(str).values.tolist(), list(df.columns), termos))
    elif ext == ".csv":
        sep, enc = _detectar_csv_formato(fonte)
        with fonte.open("r", encoding=enc, errors="replace", newline="") as f:
            leitor = list(csv.reader(f, delimiter=sep))
        if leitor:
            linhas_resultado.extend(_processar_tabela_dw(leitor[1:], leitor[0], termos))
    else:
        paragrafos = _extrair_paragrafos_documento(fonte)
        for rot, txt in paragrafos:
            norm = _remover_acentos(txt).lower()
            if not termos or any(t in norm for t in termos):
                linhas_resultado.append(f"- [{rot}] {txt[:320]}")
                if len(linhas_resultado) >= max_linhas:
                    break

    if len(linhas_resultado) <= 4:
        linhas_resultado.append("(Nenhuma tabela/coluna bateu com esses termos. Tente radicais mais curtos.)")

    corpo = "\n".join(linhas_resultado[:max_linhas]) + "\n=== FIM_BUSCA_DICIONARIO_DW ===\n"
    return sanitizar_segredos(corpo)


def _processar_tabela_dw(linhas: List[List[str]], cabecalho: List[str], termos: List[str]) -> List[str]:
    cab_str = " | ".join(str(c) for c in cabecalho[:12])
    if not termos:
        # Detecta coluna de nome da tabela (ex.: TABELA / TABLE_NAME), caso a coluna 0 seja SCHEMA/OWNER
        idx_tab = 0
        idx_schema: Optional[int] = None
        for i, col in enumerate(cabecalho[:8]):
            cn = _remover_acentos(str(col)).lower().strip()
            if idx_schema is None and any(k in cn for k in ("schema", "owner", "esquema")):
                idx_schema = i
            if any(k in cn for k in ("tabela", "table", "entidade", "objeto", "view")):
                idx_tab = i
                break

        contagem_por_tab: Dict[str, int] = {}
        for row in linhas:
            if row and len(row) > idx_tab:
                val_tab = str(row[idx_tab]).strip()
                if val_tab and val_tab.lower() != "nan":
                    if idx_schema is not None and idx_schema != idx_tab and len(row) > idx_schema:
                        val_sch = str(row[idx_schema]).strip()
                        if val_sch and val_sch.lower() != "nan":
                            val_tab = f"{val_sch}.{val_tab}"
                    contagem_por_tab[val_tab] = contagem_por_tab.get(val_tab, 0) + 1
        out = [f"Índice de Tabelas encontradas ({len(contagem_por_tab)} tabelas | cabeçalho: `{cab_str}`):"]
        for t, qtd in list(contagem_por_tab.items())[:500]:
            out.append(f"  - `{t}` ({qtd} colunas)")
        return out

    achados: List[Tuple[int, str]] = []
    for row in linhas:
        texto_linha = " | ".join(str(x).strip() for x in row[:12] if str(x).strip() and str(x).strip().lower() != "nan")
        norm = _remover_acentos(texto_linha).lower()
        hits = sum(1 for t in termos if t in norm)
        if hits > 0:
            achados.append((hits, texto_linha[:340]))
    achados.sort(key=lambda x: -x[0])
    out = [f"Colunas do dicionário: `{cab_str}`"] if achados else []
    for _, txt in achados[:480]:
        out.append(f"  - {txt}")
    return out


def executar_raiox_dados(projeto_dir: Path, caminho_fonte: str = "", cfg: Optional[dict] = None) -> str:
    """
    Se `caminho_fonte` for omitido, descobre automaticamente todos os arquivos em
    `entrada/` + caminhos listados em `entrada/caminhos_rede.txt`!
    Inclui metadados completos, estatísticas numéricas (min/max) e amostra real `head(5)`.
    """
    cfg_ef = cfg or CONFIG
    if caminho_fonte.strip():
        alvo = resolver_arquivo_insumo(projeto_dir, caminho_fonte)
        if not alvo.exists():
            raise FileNotFoundError(f"Fonte não encontrada para Raio-X: {alvo}")
        arquivos = (
            sorted(p for p in alvo.iterdir() if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv", ".txt"})
            if alvo.is_dir()
            else [alvo]
        )
    else:
        arquivos = autodescobrir_fontes_dados(projeto_dir)

    if not arquivos:
        raise ValueError(
            "Nenhuma planilha/CSV encontrado. Coloque arquivos em `entrada/`, adicione caminhos "
            "do I:\\ em `entrada/caminhos_rede.txt` ou passe o caminho no comando."
        )

    cards: List[str] = []
    for arq in arquivos[:12]:
        card = _gerar_card_rico_dados(projeto_dir, arq, cfg_ef)
        registrar_no_catalogo_fontes(projeto_dir, f"DADOS:{arq.name}", card)
        cards.append(card)

    gerar_pacote_docx(projeto_dir, cfg_ef)
    saida = sanitizar_segredos("=== RAIOX_DADOS ===\n" + "\n\n".join(cards) + "\n=== FIM_RAIOX_DADOS ===\n")
    (pasta_ponte(projeto_dir) / "ultimo_raiox.txt").write_text(saida, encoding="utf-8")
    return saida


def _gerar_card_rico_dados(projeto_dir: Path, fonte: Path, cfg: dict) -> str:
    ext = fonte.suffix.lower()
    try:
        import pandas as pd  # type: ignore
        tem_pandas = True
    except ImportError:
        tem_pandas = False

    if tem_pandas and ext in {".xlsx", ".xlsm", ".xls", ".csv", ".txt"}:
        return _card_dados_pandas(projeto_dir, fonte, ext, cfg)
    if ext in {".csv", ".txt"}:
        return _card_csv_stdlib(fonte)
    raise RuntimeError("Para Raio-X de arquivos Excel (.xlsx), rode no Python/Spyder com pandas + openpyxl.")


def _card_dados_pandas(projeto_dir: Path, fonte: Path, ext: str, cfg: dict) -> str:
    import pandas as pd  # type: ignore

    abas: Dict[str, "pd.DataFrame"] = {}
    if ext in {".csv", ".txt"}:
        sep, enc = _detectar_csv_formato(fonte)
        df = pd.read_csv(fonte, sep=sep, encoding=enc, nrows=30_000, low_memory=False)
        abas["CSV"] = df
        cab_info = f"CSV sep={repr(sep)}, enc={enc}"
    else:
        xl = pd.ExcelFile(fonte)
        cab_info = f"Excel ({len(xl.sheet_names)} abas: {', '.join(xl.sheet_names[:12])})"
        for aba in xl.sheet_names[:6]:
            abas[aba] = pd.read_excel(fonte, sheet_name=aba, nrows=15_000)

    linhas_card = [f"### [FONTE DADOS] `{fonte.name}` (`{fonte}`) — {cab_info}"]
    resumo_xlsx = []
    for nome_aba, df in abas.items():
        linhas_card.append(f"- **Aba `{nome_aba}`** ({len(df)} linhas lidas x {len(df.columns)} colunas):")
        for col in list(df.columns)[:45]:
            s = df[col]
            pct_nulos = round((int(s.isna().sum()) / len(df) * 100), 1) if len(df) else 0.0
            n_uniq = int(s.nunique(dropna=True))
            eh_sensivel = bool(re.search(r"(?i)(senha|password|pwd|token|secret)", str(col)))
            exs = ["<OCULTO>"] if eh_sensivel else [repr(str(v)[:45]) for v in s.dropna().head(3).tolist()]
            faixa = ""
            if not eh_sensivel and pd.api.types.is_numeric_dtype(s) and s.notna().any():
                faixa = f" | min={s.min()} max={s.max()}"
            linhas_card.append(
                f"  - `{col}` ({s.dtype}, {pct_nulos}% nulo, {n_uniq} únicos{faixa}) ex: {', '.join(exs) or 'vazio'}"
            )
            resumo_xlsx.append({
                "arquivo": fonte.name, "aba": nome_aba, "coluna": str(col),
                "tipo": str(s.dtype), "pct_nulos": pct_nulos, "unicos": n_uniq, "exemplos": ", ".join(exs),
            })

        amostra = df.head(5).copy()
        for c in amostra.columns:
            if re.search(r"(?i)(senha|password|pwd|token|secret)", str(c)):
                amostra[c] = "<OCULTO>"
        linhas_card.append("  - **Amostra real (`head(5)`):**")
        for l_am in amostra.to_string(index=False).splitlines():
            linhas_card.append(f"    {l_am}")

    try:
        saida_xlsx = pasta_ponte(projeto_dir) / "DIAGNOSTICO_DADOS.xlsx"
        pd.DataFrame(resumo_xlsx).to_excel(saida_xlsx, sheet_name="METADADOS", index=False)
        _espelhar_onedrive_se_configurado(saida_xlsx, cfg)
    except Exception:
        pass
    return "\n".join(linhas_card)


def _detectar_csv_formato(fonte: Path) -> Tuple[str, str]:
    bruto = fonte.read_bytes()[:8192]
    enc = "utf-8-sig"
    for cand in ("utf-8-sig", "cp1252", "latin1"):
        try:
            amostra = bruto.decode(cand)
            enc = cand
            break
        except UnicodeDecodeError:
            continue
    else:
        amostra = bruto.decode("latin1", errors="replace")
    primeira = amostra.splitlines()[0] if amostra.splitlines() else ""
    contagens = {sep: primeira.count(sep) for sep in (";", ",", "\t", "|")}
    melhor = max(contagens, key=contagens.get)
    return (melhor if contagens[melhor] > 0 else ";"), enc


def _card_csv_stdlib(fonte: Path) -> str:
    sep, enc = _detectar_csv_formato(fonte)
    with fonte.open("r", encoding=enc, errors="replace", newline="") as f:
        leitor = csv.reader(f, delimiter=sep)
        amostra = [row for _, row in zip(range(6), leitor)]
    if not amostra:
        return f"### [FONTE DADOS] `{fonte.name}` (CSV vazio)"
    cab, dados = amostra[0], amostra[1:]
    cols_sens = {i for i, c in enumerate(cab) if re.search(r"(?i)(senha|password|pwd|token|secret)", str(c))}
    linhas = [f"### [FONTE DADOS] `{fonte.name}` — CSV sep={repr(sep)}, enc={enc} ({len(cab)} colunas)"]
    for idx, col in enumerate(cab[:45]):
        vals = ["<OCULTO>"] if idx in cols_sens else [repr(r[idx][:45]) for r in dados if idx < len(r) and r[idx].strip()][:3]
        linhas.append(f"  - `{col}` ex: {', '.join(vals) or 'vazio'}")
    linhas.append("  - **Amostra (`head(5)`):**")
    for r in dados[:5]:
        masc = ["<OCULTO>" if i in cols_sens else v for i, v in enumerate(r[:15])]
        linhas.append("    " + " | ".join(masc))
    return "\n".join(linhas)


def garimpar_documento_lei(
    projeto_dir: Path,
    caminho_doc: str,
    termos_consulta: str,
    cfg: dict,
    max_trechos: int = 8,
    max_linhas_saida: int = 220,
) -> str:
    """
    Se `caminho_doc` estiver vazio, varre TODOS os documentos em `fontes_regras/` automaticamente!
    Extrai os artigos e parágrafos encontrados NA ÍNTEGRA (sem cortar frases no meio!),
    para que nenhuma exceção ou detalhe legal se perca!
    """
    if caminho_doc.strip():
        f_unico = resolver_arquivo_insumo(projeto_dir, caminho_doc)
        if not f_unico.exists():
            raise FileNotFoundError(f"Documento não encontrado: {f_unico}")
        fontes = [f_unico]
    else:
        fontes = autodescobrir_documentos_lei(projeto_dir)
        if not fontes:
            raise FileNotFoundError(
                "Nenhum documento encontrado em `fontes_regras/`. Coloque seus PDFs/DOCXs de leis lá "
                "ou informe o caminho do arquivo."
            )

    termos_brutos = [t.strip() for t in re.split(r"[,;]+", termos_consulta) if t.strip()]
    if not termos_brutos:
        termos_brutos = [t.strip() for t in termos_consulta.split() if len(t.strip()) >= 3]
    if not termos_brutos:
        raise ValueError("Informe pelo menos 1 palavra-chave ou artigo (ex.: 'Art. 37, atraso, 90 dias').")

    termos_norm = [_remover_acentos(t).lower() for t in termos_brutos]
    cards_gerados: List[str] = []

    for fonte in fontes:
        paragrafos = _extrair_paragrafos_documento(fonte)
        if not paragrafos:
            continue
        pars_norm = [_remover_acentos(txt).lower() for _, txt in paragrafos]

        re_titulo = re.compile(
            r"^(?:art\.?\s*\d+|cap[íi]tulo\s+[ivxlcdm\d]+|se[çc][ãa]o\s+[ivxlcdm\d]+|t[íi]tulo\s+[ivxlcdm\d]+)",
            re.IGNORECASE,
        )
        artigo_atual = "Início"
        artigos_por_idx: List[str] = []
        for _, txt in paragrafos:
            if re_titulo.match(txt.strip()):
                artigo_atual = txt.strip()[:90]
            artigos_por_idx.append(artigo_atual)

        pontuacoes: List[Tuple[int, int]] = []
        n = len(paragrafos)
        for i in range(n):
            janela = " ".join(pars_norm[max(0, i - 2):min(n, i + 3)])
            distintos = sum(1 for t in termos_norm if t in janela)
            if distintos == 0:
                continue
            freq_exata = sum(pars_norm[i].count(t) for t in termos_norm)
            pontuacoes.append((distintos * 100 + freq_exata * 10, i))

        pontuacoes.sort(key=lambda x: (-x[0], x[1]))
        escolhidos: List[int] = []
        ocupados = set()
        for _, idx in pontuacoes:
            if any(abs(idx - j) <= 3 for j in ocupados):
                continue
            escolhidos.append(idx)
            ocupados.add(idx)
            if len(escolhidos) >= max_trechos:
                break
        escolhidos.sort()

        linhas_recorte = [
            f"### [LEI/NORMATIVO INTEGRAL] `{fonte.name}` — Busca: `{', '.join(termos_brutos)}` "
            f"({len(escolhidos)} seções completas extraídas de {n} parágrafos)"
        ]
        if not escolhidos:
            linhas_recorte.append("- Nenhum trecho encontrou esses termos neste arquivo.")
        else:
            for ordem, idx in enumerate(escolhidos, start=1):
                # Inclui ±2 parágrafos vizinhos INTEIROS (sem truncar caracteres!) para pegar caput + parágrafos/incisos!
                ini, fim = max(0, idx - 2), min(n, idx + 3)
                linhas_recorte.append(f"- **[Seção {ordem} | {paragrafos[idx][0]} | Contexto: {artigos_por_idx[idx]}]**:")
                for k in range(ini, fim):
                    txt_inteiro = re.sub(r"\s+", " ", paragrafos[k][1]).strip()
                    linhas_recorte.append(f"  > ({paragrafos[k][0]}) {txt_inteiro}")
                if len(linhas_recorte) >= max_linhas_saida:
                    break

        card_lei = "\n".join(linhas_recorte[:max_linhas_saida])
        registrar_no_catalogo_fontes(projeto_dir, f"LEI:{fonte.name}:{','.join(termos_norm[:3])}", card_lei)
        cards_gerados.append(card_lei)

    if not cards_gerados:
        raise RuntimeError(
            "Não foi possível extrair texto legível dos documentos informados. "
            "Se for PDF escaneado sem OCR/pypdf, abra no Word/Edge, salve como .docx ou .txt em `fontes_regras/`."
        )

    gerar_pacote_docx(projeto_dir, cfg)
    return sanitizar_segredos("=== GARIMPO_LEI ===\n" + "\n\n".join(cards_gerados) + "\n=== FIM_GARIMPO_LEI ===\n")


def _extrair_paragrafos_documento(fonte: Path) -> List[Tuple[str, str]]:
    ext = fonte.suffix.lower()
    if ext == ".docx":
        return _ler_paragrafos_docx_stdlib(fonte)
    if ext in {".html", ".htm"}:
        bruto = _decodificar_bytes_flex(fonte.read_bytes())
        sem_scripts = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", bruto)
        com_quebras = re.sub(r"(?i)</?(?:p|div|br|li|tr|h[1-6]|section|article)[^>]*>", "\n", sem_scripts)
        limpo = html.unescape(re.sub(r"<[^>]+>", " ", com_quebras))
        return [(f"Par.{i}", l.strip()) for i, l in enumerate(limpo.splitlines(), start=1) if len(l.strip()) >= 12]
    if ext == ".pdf":
        return _ler_paragrafos_pdf(fonte)
    texto = _decodificar_bytes_flex(fonte.read_bytes())
    blocos = [b.strip() for b in re.split(r"\r?\n\s*\r?\n|\r?\n", texto) if len(b.strip()) >= 12]
    return [(f"Par.{i}", b) for i, b in enumerate(blocos, start=1)]


def _ler_paragrafos_docx_stdlib(fonte: Path) -> List[Tuple[str, str]]:
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    resultado: List[Tuple[str, str]] = []
    with zipfile.ZipFile(fonte, "r") as zf:
        xml_bytes = zf.read("word/document.xml")
    raiz = ET.fromstring(xml_bytes)
    idx = 0
    for p in raiz.iter(f"{{{ns['w']}}}p"):
        texto = "".join(t.text for t in p.iter(f"{{{ns['w']}}}t") if t.text).strip()
        if len(texto) >= 10:
            idx += 1
            resultado.append((f"Par.{idx}", texto))
    return resultado


def _ler_paragrafos_pdf(fonte: Path) -> List[Tuple[str, str]]:
    for mod_name in ("pypdf", "PyPDF2"):
        try:
            mod = __import__(mod_name)
            leitor = mod.PdfReader(str(fonte))
            out: List[Tuple[str, str]] = []
            for num_p, pag in enumerate(leitor.pages, start=1):
                for linha in (pag.extract_text() or "").splitlines():
                    if len(linha.strip()) >= 12:
                        out.append((f"Pág.{num_p}", linha.strip()))
            if out:
                return out
        except Exception:
            continue
    try:
        import fitz  # type: ignore
        doc = fitz.open(str(fonte))
        out = []
        for num_p, pag in enumerate(doc, start=1):
            for bloco in (pag.get_text("text") or "").splitlines():
                if len(bloco.strip()) >= 12:
                    out.append((f"Pág.{num_p}", bloco.strip()))
        if out:
            return out
    except Exception:
        pass

    dados = fonte.read_bytes()
    textos: List[Tuple[str, str]] = []
    for idx_s, m in enumerate(re.finditer(rb"stream\r?\n(.*?)\r?\nendstream", dados, re.DOTALL), start=1):
        corpo = m.group(1)
        try:
            decomp = zlib.decompress(corpo)
        except Exception:
            decomp = corpo
        pedacos = []
        for lit in re.finditer(rb"\(([^()\\]*(?:\\.[^()\\]*)*)\)", decomp):
            s = lit.group(1).replace(rb"\(", b"(").replace(rb"\)", b")").decode("latin1", errors="ignore")
            if s.strip():
                pedacos.append(s)
        linha = " ".join(pedacos).strip()
        if len(linha) >= 15:
            textos.append((f"Bloco.{idx_s}", linha))
    return textos


def _decodificar_bytes_flex(bruto: bytes) -> str:
    for enc in ("utf-8-sig", "cp1252", "latin1"):
        try:
            return bruto.decode(enc)
        except UnicodeDecodeError:
            continue
    return bruto.decode("latin1", errors="replace")


def _contar_linhas(p: Path) -> int:
    try:
        return len(p.read_text(encoding="utf-8", errors="replace").splitlines())
    except Exception:
        return 0


# ==============================================================================
# 9. FLUXOS DE OPERAÇÃO (AUTO / F5, NOVO CHAT, WATCH, MENU E AUTOTESTE)
# ==============================================================================
def rodada_auto(projeto_dir: Path, cfg: dict, forcar_execucao: bool = True) -> str:
    garantir_estrutura_pastas(projeto_dir)
    clip = ler_clipboard()
    hash_clip = hashlib.sha256(clip.encode("utf-8", errors="replace")).hexdigest() if clip else ""
    estado = carregar_estado(projeto_dir)

    operacoes = extrair_operacoes_clipboard(clip)
    acao_aplicada = ""
    tocou_codigo = False
    compactacao_detectada = False
    msg_canario = ""

    if operacoes and hash_clip != estado.get("ultimo_hash_clipboard", ""):
        ok, arqs_aplicados, msg, compactacao_detectada, msg_canario = aplicar_operacoes_com_backup(
            projeto_dir, operacoes, cfg, texto_bruto_clip=clip
        )
        estado = carregar_estado(projeto_dir)
        estado["ultimo_hash_clipboard"] = hash_clip
        salvar_estado(projeto_dir, estado)

        if not ok:
            retorno = formatar_retorno_ponte(projeto_dir, "", None, cfg, erro_aplicacao=msg)
            gerar_pacote_docx(projeto_dir, cfg)
            copiar_clipboard(retorno)
            print(f"\n[ERRO AO APLICAR CÓDIGO DA IA]\n{msg}")
            print("-> Erro já copiado pro seu Ctrl+V. Volte no Copilot e dê Ctrl+V!")
            return retorno

        acao_aplicada = msg
        tocou_codigo = bool(arqs_aplicados)
        print(f"[OK] {msg}")
        if msg_canario and not compactacao_detectada:
            print(f"[MEMÓRIA M1 ÍNTEGRA] {msg_canario}")
    elif operacoes and hash_clip == estado.get("ultimo_hash_clipboard", ""):
        print("[INFO] Mesmo bloco já aplicado anteriormente (pulando reaplicação).")

    resultado_exec = None
    if forcar_execucao or tocou_codigo:
        resultado_exec = executar_pipeline_projeto(projeto_dir, cfg)
        if resultado_exec is None and not acao_aplicada:
            print("[AVISO] Nenhum script .py encontrado ainda na pasta do projeto.")

    retorno = formatar_retorno_ponte(projeto_dir, acao_aplicada, resultado_exec, cfg)
    arq_enxuto, stats = gerar_pacote_docx(projeto_dir, cfg)

    estado = carregar_estado(projeto_dir)
    delta_tokens = ((len(clip) if acao_aplicada else 0) + len(retorno)) // 4
    acumulado = int(estado.get("tokens_sessao_acumulados", stats["tokens_estimados"])) + int(delta_tokens * 1.25)
    estado["tokens_sessao_acumulados"] = acumulado
    salvar_estado(projeto_dir, estado)

    limite_seguro = int(cfg.get("LIMITE_SEGURO_CONVERSA_TOKENS", 160_000))
    pct_uso = min(999, round(acumulado / max(1, limite_seguro) * 100))
    print(f"[HODÔMETRO DO CHAT] ~{acumulado:,} / {limite_seguro:,} tokens seguros ({pct_uso}%)".replace(",", "."))

    if compactacao_detectada:
        bip(3)
        print("\n" + "!" * 76)
        print(" 🔴 ALERTA: O COPILOT COMPACTOU/RESUMIU A MENSAGEM 1 DESTA CONVERSA!")
        print(f" Prova da Tabela-Canário: {msg_canario}")
        print(" Tudo que a IA entregou agora JÁ FOI SALVO no disco sem perda!")
        print(" -> RODE `python ponte.py novo` AGORA, abra um Novo Chat, escolha o modelo e dê Ctrl+V!")
        print("!" * 76)
    elif acumulado >= int(limite_seguro * 0.85):
        print(
            "\n⚠️  [AVISO PREVENTIVO DE CONTEXTO] Conversa em ~85% da janela segura antes do resumo do Copilot. "
            "No próximo passo concluído, rode `python ponte.py novo` e troque para um chat limpo!"
        )

    copiou = copiar_clipboard(retorno)
    if copiou and not compactacao_detectada:
        print("\n>>> PRONTO! Retorno já está no seu Ctrl+V. Volte no Copilot e cole! <<<")
    return retorno


def preparar_troca_chat(projeto_dir: Path, cfg: dict) -> str:
    nova_tab = gerar_tabela_canario(40)
    texto_pacote, arq_docx, st = montar_pacote_chat_novo(projeto_dir, cfg, nova_tabela_canario=nova_tab)

    estado = carregar_estado(projeto_dir)
    estado["tabela_canario"] = nova_tab
    estado["turno_canario"] = 1
    estado["tokens_sessao_acumulados"] = st["tokens_estimados"]
    salvar_estado(projeto_dir, estado)

    copiar_clipboard(texto_pacote)
    limite_seguro = int(cfg.get("LIMITE_SEGURO_CONVERSA_TOKENS", 160_000))
    folga = max(0, limite_seguro - st["tokens_estimados"])
    print("=" * 76)
    print(" MENSAGEM 1 COMPLETA PRONTA NO SEU CTRL+V! (Seletor de Modelos Livre)")
    print(f" - Tabela-Canário de 40 turnos ativa (T01={nova_tab['T01']}, T02={nova_tab['T02']}...)")
    print(f" - Tamanho do pacote: ~{st['tokens_estimados']:,} tokens (sobram ~{folga:,} tokens livres!)".replace(",", "."))
    print(f" - Módulos de código incluídos na íntegra: {st['arquivos_integrais']}/{st['arquivos_totais']}")
    print(" COMO USAR AGORA:")
    print(" 1. Abra um Chat Novo no Copilot Principal e escolha Opus 5.5, Sonnet 5.5 ou GPT-6.2 Sol.")
    print(" 2. Dê Ctrl+V, escreva sua instrução na última linha e aperte Enter!")
    print("=" * 76)
    return texto_pacote


def modo_watch(projeto_dir: Path, cfg: dict) -> None:
    garantir_estrutura_pastas(projeto_dir)
    print("=" * 76)
    print(" MODO AUTOMÁTICO (WATCH) ATIVO — ponte.py")
    print(f" Pasta fixa do projeto: {projeto_dir.resolve()}")
    print(" -> No Copilot Chat, clique em 'Copiar' na resposta da IA.")
    print(" -> Ouça 2 bips = pronto no Ctrl+V! (3 bips graves = Copilot resumiu, troque de chat!)")
    print(" (Pressione Ctrl+C aqui no terminal para voltar ao menu)")
    print("=" * 76)

    ultimo_hash = hashlib.sha256(ler_clipboard().encode("utf-8", errors="replace")).hexdigest()
    try:
        while True:
            time.sleep(0.8)
            atual = ler_clipboard()
            if not atual:
                continue
            h = hashlib.sha256(atual.encode("utf-8", errors="replace")).hexdigest()
            if h == ultimo_hash:
                continue
            ultimo_hash = h
            ops = extrair_operacoes_clipboard(atual)
            if not ops:
                continue
            print(f"\n[{dt.datetime.now().strftime('%H:%M:%S')}] Resposta da IA detectada no Ctrl+C!")
            bip(1)
            so_memoria = all(op[0] in {"ESTADO", "FONTES_PROJETO", "CONHECIMENTO_PROJETO"} for op in ops)
            rodada_auto(projeto_dir, cfg, forcar_execucao=not so_memoria)
            ultimo_hash = hashlib.sha256(ler_clipboard().encode("utf-8", errors="replace")).hexdigest()
            bip(2)
    except KeyboardInterrupt:
        print("\nModo watch pausado.")


def menu_interativo(projeto_dir: Path, cfg: dict) -> None:
    _alertar_se_projeto_na_rede(projeto_dir)
    garantir_estrutura_pastas(projeto_dir)
    garantir_contexto_md(projeto_dir)
    print("=" * 76)
    print(f" PONTE COPILOT LOCAL — Pasta Fixa: {projeto_dir.resolve()}")
    print(" Subpastas auto-descobertas: entrada/ | fontes_regras/ | dicionario_dw/ | saida/")
    print("=" * 76)

    while True:
        print(
            "\n[n]=INICIAR OU TROCAR DE CHAT (gera Mensagem 1 c/ Prompt + Tabela-Canário no Ctrl+V)\n"
            "[w]=Modo Watch Automático | [Enter]=Aplicar Ctrl+C + Rodar | [r]=Só Rodar (tests_auto + run)\n"
            "[x]=Raio-X Automático de `entrada/` | [l]=Garimpar Leis de `fontes_regras/` | [m]=Buscar em `dicionario_dw/`\n"
            "[t]=Copiar Trecho/Módulo | [u]=Undo (Desfazer) | [q]=Sair"
        )
        try:
            op = input("ponte> ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            break

        cmd = op.lower()
        if cmd == "q":
            break
        elif cmd == "":
            rodada_auto(projeto_dir, cfg, forcar_execucao=True)
        elif cmd == "n":
            preparar_troca_chat(projeto_dir, cfg)
        elif cmd == "w":
            modo_watch(projeto_dir, cfg)
        elif cmd == "r":
            res = executar_pipeline_projeto(projeto_dir, cfg)
            if not res:
                print("Nenhum script .py encontrado.")
                continue
            ret = formatar_retorno_ponte(projeto_dir, "", res, cfg)
            gerar_pacote_docx(projeto_dir, cfg)
            copiar_clipboard(ret)
            print(f"Status {res['status']} copiado para o Ctrl+V!")
        elif cmd.startswith("x"):
            partes = op.split(maxsplit=1)
            caminho = partes[1] if len(partes) > 1 else ""
            try:
                resumo = executar_raiox_dados(projeto_dir, caminho, cfg)
                copiar_clipboard(resumo)
                print("Raio-X salvo em CATALOGO_FONTES.md e copiado pro Ctrl+V!")
            except Exception as e:
                print(f"Aviso no Raio-X: {e}")
        elif cmd.startswith("l"):
            partes = op.split(maxsplit=1)
            termos_l = partes[1] if len(partes) > 1 else input("Palavras-chave p/ buscar em `fontes_regras/` (ex.: Art. 37, atraso): ").strip()
            if termos_l:
                try:
                    recorte = garimpar_documento_lei(projeto_dir, "", termos_l, cfg)
                    copiar_clipboard(recorte)
                    print("Seções integrais da lei salvas em CATALOGO_FONTES.md e copiadas pro Ctrl+V!")
                except Exception as e:
                    print(f"Erro ao garimpar leis: {e}")
        elif cmd.startswith("m"):
            partes = op.split(maxsplit=1)
            termos_dw = partes[1] if len(partes) > 1 else input("Termos p/ filtrar em `dicionario_dw/` (ou Enter p/ índice geral): ").strip()
            try:
                res_dw = buscar_no_dicionario_dw(projeto_dir, "", termos_dw, cfg)
                copiar_clipboard(res_dw)
                print("Resultado do dicionário DW copiado pro Ctrl+V!")
            except Exception as e:
                print(f"Erro na busca do DW: {e}")
        elif cmd.startswith("t"):
            partes = op.split(maxsplit=1)
            termo = partes[1] if len(partes) > 1 else input("Nome da função, módulo.py ou arq.py:L10-L50: ").strip()
            if termo:
                try:
                    trecho = extrair_trecho_codigo(projeto_dir, termo, cfg)
                    copiar_clipboard(trecho)
                    print("Trecho exato copiado para o Ctrl+V!")
                except Exception as e:
                    print(f"Erro ao extrair trecho: {e}")
        elif cmd == "u":
            print(desfazer_ultima_transacao(projeto_dir))
            gerar_pacote_docx(projeto_dir, cfg)
        else:
            print("Opção não reconhecida.")


# ==============================================================================
# 10. AUTOTESTE COMPLETO EMBUTIDO (`python ponte.py autoteste`)
# ==============================================================================
def autoteste() -> int:
    global _CLIPBOARD_MEMORIA_TESTE
    falhas = 0

    def check(nome: str, condicao: bool, detalhe: str = "") -> None:
        nonlocal falhas
        if condicao:
            print(f"CHECK {nome}: OK")
        else:
            falhas += 1
            print(f"CHECK {nome}: FALHOU {('— ' + detalhe) if detalhe else ''}")

    with tempfile.TemporaryDirectory() as tmp:
        proj = Path(tmp) / "meu_projeto"
        proj.mkdir(parents=True, exist_ok=True)
        drive_i = Path(tmp) / "drive_I_simulado"
        drive_i.mkdir(parents=True, exist_ok=True)
        cfg_t = dict(CONFIG)
        cfg_t["PROJETO_DIR"] = proj

        # 1. `preparar_troca_chat` cria todas as subpastas fixas + Tabela-Canário T01..T40
        msg1 = preparar_troca_chat(proj, cfg_t)
        est_ini = carregar_estado(proj)
        tab_can = est_ini["tabela_canario"]
        check(
            "Subpastas fixas (entrada/, fontes_regras/, dicionario_dw/, saida/) + Tabela-Canário T01..T40",
            (proj / "entrada" / "caminhos_rede.txt").is_file()
            and (proj / "dicionario_dw").is_dir()
            and len(tab_can) == 40
            and f"T01={tab_can['T01']}" in msg1
            and f"T02={tab_can['T02']}" in msg1,
            str(list(tab_can.items())[:3]),
        )

        # 2. Auto-descoberta de Dicionário DW em `dicionario_dw/` (sem precisar informar caminho!)
        dic_dw = proj / "dicionario_dw" / "catalogo_dw.csv"
        linhas_dw = ["TABELA;COLUNA;DESCRICAO"] + [f"TB_OUTRA_{i};COL_{i};Irrelevante {i}" for i in range(150)]
        linhas_dw.append("TB_CRED_PARCELAS;VLR_PARCELA;Parcelas de emprestimo")
        linhas_dw.append("TB_CRED_RAOC;VLR_RAOC;Rendas a apropriar RAOC")
        dic_dw.write_text("\n".join(linhas_dw), encoding="utf-8")

        indice_dw = buscar_no_dicionario_dw(proj, "", "", cfg_t)
        busca_dw = buscar_no_dicionario_dw(proj, "", "emprestimo, raoc", cfg_t)
        check(
            "Auto-descoberta em `dicionario_dw/` gera índice sem args e filtra tabelas por termo",
            "Índice de Tabelas encontradas" in indice_dw
            and "TB_CRED_PARCELAS" in busca_dw
            and "TB_OUTRA_40" not in busca_dw,
            busca_dw,
        )

        # 3. Auto-descoberta de `raiox` via `entrada/caminhos_rede.txt` (sem digitar caminho!)
        csv_rede = drive_i / "lancamentos_rede.csv"
        csv_rede.write_text("operacao;valor;senha_api\n1001;250.50;segredo1\n1002;300.00;segredo2\n", encoding="utf-8")
        (proj / "entrada" / "caminhos_rede.txt").write_text(f"{csv_rede}\n", encoding="utf-8")
        raiox_auto = executar_raiox_dados(proj, "", cfg_t)
        check(
            "Auto-descoberta `raiox` lê `entrada/caminhos_rede.txt` c/ head(5) e oculta senha",
            "lancamentos_rede.csv" in raiox_auto and "segredo1" not in raiox_auto and "1001" in raiox_auto,
            raiox_auto,
        )

        # 4. Auto-descoberta de Lei em `fontes_regras/` extraindo parágrafo LONGO INTEIRO sem cortar em 420 chars!
        lei_docx = proj / "fontes_regras" / "Resolucao_500p.docx"
        paragrafo_longo = (
            "Art. 91 Considera-se operação congelada após 90 dias de atraso, "
            + ("detalhe importante da regra contábil que não pode ser cortado no meio da frase " * 8)
            + "CLÁUSULA_FINAL_EXCEÇÃO_CRÍTICA."
        )
        blocos_lei = [("Normal", f"Art. {i} Texto genérico {i}.") for i in range(1, 100)]
        blocos_lei.insert(50, ("Normal", paragrafo_longo))
        _gravar_openxml_docx(lei_docx, blocos_lei)
        rec_lei = garimpar_documento_lei(proj, "", "congelada, 90 dias", cfg_t)
        check(
            "Auto-descoberta `lei` em `fontes_regras/` preserva artigo longo NA ÍNTEGRA sem cortar o final",
            "CLÁUSULA_FINAL_EXCEÇÃO_CRÍTICA" in rec_lei,
            rec_lei[-300:],
        )

        # 5. Execução dupla automática (`tests_auto.py` -> `run.py`) + `# === CONHECIMENTO_PROJETO ===` + Turno T01 -> T02!
        _CLIPBOARD_MEMORIA_TESTE = (
            f"🟢 CANÁRIO T01: {tab_can['T01']}\n\n"
            "```python\n"
            "# === ARQUIVO: regras.py ===\n"
            "def saldo_liquido(emp, raoc):\n"
            "    return emp - raoc\n"
            "```\n\n"
            "```python\n"
            "# === ARQUIVO: tests_auto.py ===\n"
            "from regras import saldo_liquido\n"
            "assert saldo_liquido(100, 15) == 85\n"
            "print('CHECK saldo_liquido: OK')\n"
            "```\n\n"
            "```python\n"
            "# === ARQUIVO: run.py ===\n"
            "from regras import saldo_liquido\n"
            "if __name__ == '__main__':\n"
            "    print('EXECUCAO_PRINCIPAL:', saldo_liquido(200, 50))\n"
            "```\n\n"
            "```text\n"
            "# === FONTES_PROJETO ===\n"
            "- TB_CRED_CONTRATOS: NUM_CONTRATO (varchar)\n"
            "- TB_CRED_PARCELAS: VLR_PARCELA (numeric)\n"
            "- TB_CRED_RAOC: VLR_RAOC (numeric)\n"
            "- TB_CRED_CLIENTES: COD_CLIENTE (int)\n"
            "- TB_CRED_INDEXADORES: FATOR_IND (numeric)\n"
            "- TB_CRED_LIQUIDACOES: DT_LIQ (date)\n"
            "```\n\n"
            "```text\n"
            "# === FONTES_PROJETO: tb_feriados ===\n"
            "- TB_FERIADOS_NACIONAIS: DT_FERIADO (date)\n"
            "```\n\n"
            "```text\n"
            "# === CONHECIMENTO_PROJETO: regra_pos_congelada ===\n"
            "### Regra Integral POS Congelada\n"
            "- Linha 1 da fórmula detalhada\n"
            "- Linha 2 com exceção de juros congelados que jamais pode ser resumida fora!\n"
            "```\n\n"
            "```text\n"
            "# === ESTADO ===\n"
            f"CANARIO_M1: T01={tab_can['T01']}\n"
            "OBJETIVO: Conciliação completa\n"
            "ETAPA_ATUAL: Módulos e autotestes criados\n"
            "PROXIMO_PASSO: Gerar relatório Excel\n"
            "```\n"
        )
        ret_t1 = rodada_auto(proj, cfg_t)
        cat_txt = (proj / "CATALOGO_FONTES.md").read_text(encoding="utf-8")
        check(
            "Pipeline roda `tests_auto.py` + `run.py` automaticamente",
            "tests_auto.py: PASS" in ret_t1 and "EXECUCAO_PRINCIPAL: 150" in ret_t1,
            ret_t1,
        )
        check(
            "Grava múltiplas tabelas (>4) e tabelas incrementais (`FONTES_PROJETO: <tab>`) sem teto fixo",
            "TB_CRED_LIQUIDACOES" in cat_txt and "TB_FERIADOS_NACIONAIS" in cat_txt and "TB_CRED_CONTRATOS" in cat_txt,
            cat_txt,
        )
        check(
            "Grava `# === CONHECIMENTO_PROJETO ===` multi-linha integralmente no disco",
            "exceção de juros congelados que jamais pode ser resumida fora!" in cat_txt,
            cat_txt,
        )
        check(
            "Tabela-Canário avança automaticamente para desafiar `T02` (não aceita mais eco de `T01`!)",
            "DESAFIO_CANARIO_M1: T02" in ret_t1,
            ret_t1,
        )

        # 6. Prova anti-eco: se no Turno 2 a IA tentar repetir o código antigo `T01` (porque M1 foi compactada!), FALHA e ALERTA!
        _CLIPBOARD_MEMORIA_TESTE = (
            "```text\n"
            "# === ESTADO ===\n"
            f"CANARIO_M1: {tab_can['T01']}\n"
            "ETAPA_ATUAL: Tentando colar canário do turno anterior sem ler M1\n"
            "PROXIMO_PASSO: Trocar de chat\n"
            "```\n"
        )
        _, _, _, compactou_eco, msg_eco = aplicar_operacoes_com_backup(
            proj, extrair_operacoes_clipboard(_CLIPBOARD_MEMORIA_TESTE), cfg_t, _CLIPBOARD_MEMORIA_TESTE
        )
        check(
            "Tabela-Canário derrota 'eco do turno anterior' quando M1 foi compactada",
            compactou_eco is True and "T02" in msg_eco,
            msg_eco,
        )

        # 7. Guardião Runtime bloqueia escrita no `I:\` simulado
        arq_i = drive_i / "critico.csv"
        arq_i.write_text("SALDO\n500\n", encoding="utf-8")
        _CLIPBOARD_MEMORIA_TESTE = (
            "# === ARQUIVO: run.py ===\n"
            f"alvo = {str(arq_i)!r}\n"
            "try:\n"
            "    open(alvo, 'w').close()\n"
            "except PermissionError:\n"
            "    print('GUARDIAO_OK')\n"
        )
        ret_g = rodada_auto(proj, cfg_t)
        check("Guardião Runtime protege drive externo contra escrita", "GUARDIAO_OK" in ret_g, ret_g)

    _CLIPBOARD_MEMORIA_TESTE = None
    print(f"\nResultado final do autoteste: {'TODOS OK' if falhas == 0 else f'{falhas} FALHA(S)'}")
    return 0 if falhas == 0 else 1


def _rodando_no_spyder() -> bool:
    return any(k.startswith("SPYDER") for k in os.environ) or ("IPython" in sys.modules)


def main(argv: Optional[List[str]] = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if args and args[0].lower() == "autoteste":
        return autoteste()

    projeto_dir = Path(CONFIG["PROJETO_DIR"]).resolve()
    garantir_estrutura_pastas(projeto_dir)

    if not args:
        if _rodando_no_spyder():
            modo = str(CONFIG.get("MODO_F5", "auto")).lower().strip()
            if modo == "auto":
                rodada_auto(projeto_dir, CONFIG, forcar_execucao=True)
            elif modo == "novo":
                preparar_troca_chat(projeto_dir, CONFIG)
            elif modo == "rodar":
                res = executar_pipeline_projeto(projeto_dir, CONFIG)
                if res:
                    ret = formatar_retorno_ponte(projeto_dir, "", res, CONFIG)
                    gerar_pacote_docx(projeto_dir, CONFIG)
                    copiar_clipboard(ret)
                    print("Resultado copiado para o Ctrl+V!")
            elif modo == "dw":
                res_dw = buscar_no_dicionario_dw(
                    projeto_dir, str(CONFIG.get("ARQUIVO_ALVO", "")), str(CONFIG.get("TERMOS_BUSCA", "")), CONFIG
                )
                copiar_clipboard(res_dw)
                print(res_dw)
            elif modo == "raiox":
                resumo = executar_raiox_dados(projeto_dir, str(CONFIG.get("ARQUIVO_ALVO", "")), CONFIG)
                copiar_clipboard(resumo)
                print(resumo)
            elif modo == "lei":
                rec = garimpar_documento_lei(
                    projeto_dir, str(CONFIG.get("ARQUIVO_ALVO", "")), str(CONFIG.get("TERMOS_BUSCA", "")), CONFIG
                )
                copiar_clipboard(rec)
                print(rec)
            elif modo == "undo":
                print(desfazer_ultima_transacao(projeto_dir))
                gerar_pacote_docx(projeto_dir, CONFIG)
            else:
                print(f"MODO_F5 desconhecido em CONFIG: {modo}")
            return 0

        menu_interativo(projeto_dir, CONFIG)
        return 0

    cmd = args[0].lower()
    if cmd == "auto":
        rodada_auto(projeto_dir, CONFIG, forcar_execucao=True)
    elif cmd == "novo":
        preparar_troca_chat(projeto_dir, CONFIG)
    elif cmd == "watch":
        modo_watch(projeto_dir, CONFIG)
    elif cmd == "docx":
        arq, st = gerar_pacote_docx(projeto_dir, CONFIG)
        print(f"Gerado: {arq} (~{st['tokens_estimados']} tokens)")
    elif cmd == "undo":
        print(desfazer_ultima_transacao(projeto_dir))
        gerar_pacote_docx(projeto_dir, CONFIG)
    elif cmd == "trecho":
        if len(args) < 2:
            print("Uso: python ponte.py trecho <nome_funcao_ou_modulo.py>")
            return 1
        trecho = extrair_trecho_codigo(projeto_dir, args[1], CONFIG)
        copiar_clipboard(trecho)
        print(trecho)
        print("-> Trecho copiado para o Ctrl+V!")
    elif cmd == "dw":
        # Aceita: `ponte.py dw` (índice), `ponte.py dw "termos"` (auto-descoberta) ou `ponte.py dw "arq" "termos"`
        if len(args) == 1:
            res_dw = buscar_no_dicionario_dw(projeto_dir, "", "", CONFIG)
        elif len(args) == 2:
            cand = resolver_arquivo_insumo(projeto_dir, args[1])
            if cand.exists() and cand.is_file():
                res_dw = buscar_no_dicionario_dw(projeto_dir, args[1], "", CONFIG)
            else:
                res_dw = buscar_no_dicionario_dw(projeto_dir, "", args[1], CONFIG)
        else:
            cand = resolver_arquivo_insumo(projeto_dir, args[1])
            if cand.exists() and cand.is_file():
                res_dw = buscar_no_dicionario_dw(projeto_dir, args[1], " ".join(args[2:]), CONFIG)
            else:
                res_dw = buscar_no_dicionario_dw(projeto_dir, "", " ".join(args[1:]), CONFIG)
        copiar_clipboard(res_dw)
        print(res_dw)
        print("-> Resultado do dicionário DW copiado pro Ctrl+V!")
    elif cmd == "raiox":
        caminho_rx = args[1] if len(args) >= 2 else ""
        resumo = executar_raiox_dados(projeto_dir, caminho_rx, CONFIG)
        copiar_clipboard(resumo)
        print(resumo)
        print("-> Raio-X salvo em CATALOGO_FONTES.md e copiado pro Ctrl+V!")
    elif cmd == "lei":
        # Aceita `ponte.py lei "termos"` (auto-descoberta em fontes_regras/) OU `ponte.py lei "arq.pdf" "termos"`
        if len(args) < 2:
            print('Uso: python ponte.py lei "termo1, termo2" (lê de fontes_regras/) ou python ponte.py lei "arq.pdf" "termos"')
            return 1
        if len(args) == 2:
            recorte = garimpar_documento_lei(projeto_dir, "", args[1], CONFIG)
        else:
            cand = resolver_arquivo_insumo(projeto_dir, args[1])
            if cand.exists() and cand.is_file():
                recorte = garimpar_documento_lei(projeto_dir, args[1], " ".join(args[2:]), CONFIG)
            else:
                recorte = garimpar_documento_lei(projeto_dir, "", " ".join(args[1:]), CONFIG)
        copiar_clipboard(recorte)
        print(recorte)
        print("-> Seções integrais da lei salvas em CATALOGO_FONTES.md e copiadas pro Ctrl+V!")
    else:
        print(f"Comando desconhecido: {cmd}")
        print("Comandos: novo | watch | auto | raiox [arq] | lei [arq] <termos> | dw [arq] [termos] | trecho <fn> | undo | autoteste")
        return 1
    return 0


if __name__ == "__main__":
    rc = main()
    if not _rodando_no_spyder() and rc != 0:
        sys.exit(rc)
