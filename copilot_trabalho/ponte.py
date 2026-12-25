# -*- coding: utf-8 -*-
"""
ponte.py — Ponte Local ("Claude Code Caseiro") para Microsoft 365 Copilot Chat + Spyder
=======================================================================================
Calibrado para a licença Microsoft 365 Copilot corporativa (janela real de 200.000 tokens
no Claude Sonnet 5.5 / Opus 5.5 e 272.000 tokens no GPT-6.2 Sol, usando Chat Principal
com seletor livre de modelos — sem precisar de Agente fixo!).

COMANDOS PRINCIPAIS (PowerShell / CMD na pasta do projeto):
- `python ponte.py`                         -> Abre menu interativo completo
- `python ponte.py novo`                    -> Inicia 1º Chat OU Troca de Chat! Já injeta
                                               Prompt Inicial + Senha-Canário + Contexto +
                                               Tabelas filtradas do DW + Código no Ctrl+V!
- `python ponte.py watch`                   -> Modo Automático: escuta seu Ctrl+C, aplica
                                               código + ESTADO + FONTES_PROJETO, checa o
                                               Canário de compactação, roda `run.py` e
                                               devolve o retorno no Ctrl+V!
- `python ponte.py dw "dic_dw.xlsx" "termo"`-> Filtra localmente só as tabelas candidatas
                                               do seu dicionário gigante do Data Warehouse
- `python ponte.py raiox "planilha.xlsx"`   -> Extrai metadados compactos de Excel/CSV
- `python ponte.py lei "lei.pdf" "termos"`  -> Garimpa só os artigos relevantes de leis de 500p
- `python ponte.py trecho nome_funcao`      -> Copia só 1 função ou módulo específico pro Ctrl+V
- `python ponte.py undo`                    -> Desfaz a última alteração (restaura backup)
- `python ponte.py autoteste`               -> Roda suíte completa de testes da ponte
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

    # Caminho opcional do seu arquivo geral de metadados do Data Warehouse (para não digitar sempre no `dw`)
    "DICIONARIO_DW_PADRAO": r"",

    # Script principal a rodar. Deixe "" para priorizar automaticamente `run.py` / `main.py`!
    "SCRIPT_PRINCIPAL": "",

    # Argumentos opcionais passados ao script principal (ex.: ["autoteste"] ou [])
    "ARGS_EXECUCAO": [],

    # O que o F5 no Spyder faz quando você roda o ponte.py sem argumentos:
    # "auto"  = aplica resposta da IA do Ctrl+C + roda script + checa Canário + devolve retorno no Ctrl+V
    # "novo"  = monta Mensagem 1 completa (Prompt + Canário + Contexto + Código) no Ctrl+V para Chat Novo!
    # "rodar" = só roda o script atual e copia retorno pro Ctrl+V
    # "dw"    = filtra TERMOS_BUSCA no DICIONARIO_DW_PADRAO e copia tabelas achadas pro Ctrl+V
    # "raiox" = extrai metadados compactos de ARQUIVO_ALVO
    # "lei"   = garimpa TERMOS_BUSCA dentro de ARQUIVO_ALVO (500 págs -> ~50 linhas)
    # "undo"  = desfaz a última alteração aplicada pela IA
    "MODO_F5": "auto",

    # Usados apenas se acionar "dw", "raiox" ou "lei" pelo F5 do Spyder
    "ARQUIVO_ALVO": r"",
    "TERMOS_BUSCA": "",

    # Janela real M365 Copilot: 200.000 tokens (Claude Sonnet/Opus 5.5) a 272.000 (GPT-6.2 Sol).
    # O Copilot compacta/resume por volta de ~80%, então 150.000 é o teto seguro sem perda!
    "LIMITE_SEGURO_CONVERSA_TOKENS": 150_000,

    # Orçamento generoso para a Mensagem 1 de um Chat Novo (~35.000 tokens = ~3.500 linhas de código
    # + contexto + tabelas filtradas, deixando >115.000 tokens livres para dezenas de mensagens!)
    "ORCAMENTO_TOKENS_CHAT_NOVO": 35_000,

    # Limiar natural para sugerir divisão de módulos Python (testado automaticamente via run.py)
    "TETO_LINHAS_ARQUIVO_PY": 450,

    # Timeout máximo (segundos) ao rodar seu script Python
    "TIMEOUT_SEGUNDOS": 180,

    # Limite de linhas de console enviadas no retorno rápido a cada mensagem
    "MAX_LINHAS_RETORNO": 60,

    # Travas corporativas invioláveis (SQL somente SELECT e Guardião Runtime anti-escrita fora da pasta)
    "BLOQUEAR_SQL_ESCRITA": True,
    "BLOQUEAR_ESCRITA_REDE": True,

    # Lista opcional para forçar foco apenas em certos arquivos (vazio [] = automático inteligente)
    "ARQUIVOS_FOCO": [],

    # Pasta opcional para espelhar os .docx/.xlsx gerados
    "PASTA_ESPELHO_ONEDRIVE": r"",
}

PROMPT_SISTEMA_EMBUTIDO = """Você é meu Engenheiro Sênior de Dados, Python, SQL e BI.
AMBIENTE: Rodo Python localmente no Windows (`C:\\`) na pasta fixa deste projeto usando `ponte.py` (que lê sua resposta via Ctrl+C, faz backup, aplica código/patches, atualiza a memória no disco, roda `run.py` com Guardião Runtime anti-escrita externa e devolve `=== RETORNO_PONTE ===`). Dados internos, schemas do DW e amostras reais são permitidos neste Copilot corporativo homologado (exceto senhas).

Siga rigorosamente estas 8 regras:

1. DETECTOR DE COMPACTAÇÃO (SENHA-CANÁRIO):
   - Nesta Mensagem 1 há um código `CANARIO_SESSAO: <CODIGO>`.
   - Comece TODA resposta com `🟢 CANÁRIO: <CODIGO EXATO>` (e repita `CANARIO: <CODIGO>` dentro de `# === ESTADO ===`).
   - Você não vê o medidor de tokens do Copilot. Quando o Copilot atinge ~80% da janela, ele resume a Mensagem 1 e o código some. É PROIBIDO adivinhar: se não enxergar mais o código literal na Mensagem 1, escreva `🔴 COMPACTAÇÃO DETECTADA — RODE python ponte.py novo E TROQUE DE CHAT!` e `CANARIO: COMPACTADO`.

2. SEGURANÇA INVIOLÁVEL + PASTA FIXA DO PROJETO:
   - Bancos (Oracle/Access/DW): estritamente `SELECT` / `WITH` (zero `INSERT/UPDATE/DELETE/DROP/ALTER/COMMIT`).
   - Rede (`I:\\`, `V:\\`, `\\\\rede\\...`): INTOCÁVEL (`"r"`, `"rb"`, `read_only=True`). Para Access (`.accdb`/`.mdb`) ou Excels disputados no `I:\\`, copie antes em stream binário (`rb`) para `./_cache_entrada/` local e leia a cópia local com `ReadOnly=1`.
   - Assuma SEMPRE a pasta fixa do projeto (`BASE_DIR = Path(__file__).resolve().parent if "__file__" in globals() else Path.cwd()`), lendo insumos locais de `BASE_DIR / "entrada"` (ou caminhos de `CONFIG`) e gravando saídas em `BASE_DIR / "saida"`. Nunca abra janelas pedindo para selecionar arquivos manualmente. Zero senhas em código/chat.

3. FILTRO DO DATA WAREHOUSE E LEIS (`# === FONTES_PROJETO ===`):
   - Quando receber metadados amplos do DW, `RAIOX_DADOS` ou trechos de lei, filtre SOMENTE as 2 a 4 tabelas (e apenas as colunas usadas) + regras/artigos aplicáveis a este projeto e emita `# === FONTES_PROJETO ===` para o `ponte.py` gravar como catálogo limpo permanente para os próximos chats:
```text
# === FONTES_PROJETO ===
### Tabelas e Colunas Selecionadas
- TABELA_X (chave: ... | grão: ...): COL_1 (tipo), COL_2 (tipo)
### Regras / Leis Aplicáveis
- [Artigo/Norma]: regra exata que impacta o cálculo
```

4. MODULARIDADE COM AUTOTESTE AUTOMÁTICO (`run.py`, <= ~450 linhas por módulo):
   - Ponto único de entrada: `run.py` (com `CONFIG = {...}` no topo, sem `argparse` obrigatório, sem `sys.exit()`).
   - Inclua verificações/autotestes rápidos rodados pelo `run.py` para validar imports e regras sem eu revisar código. Mantenha módulos coesos (<= ~450 linhas: `run.py`, `io_dados.py`, `regras.py`, `relatorio.py`).

5. FORMATO DE CÓDIGO (NUNCA TENTE SALVAR NO ONEDRIVE):
   - Arquivo novo ou até ~300 linhas -> `# === ARQUIVO: modulo.py ===` (código completo, zero `...`).
   - Mudança localizada em arquivo já visível -> `# === PATCH: modulo.py ===` com `<<< BUSCAR` / `=== SUBSTITUIR` / `>>> FIM`.

6. MEMÓRIA AUTOMÁTICA OBRIGATÓRIA NO FIM DE TODA RESPOSTA (`# === ESTADO ===`):
```text
# === ESTADO ===
CANARIO: <código CANARIO_SESSAO literal da Mensagem 1 ou COMPACTADO>
OBJETIVO: (na 1ª definição ou se mudar escopo)
ETAPA_ATUAL: o que foi entregue/testado agora
PROXIMO_PASSO: próxima ação exata se trocarmos de chat agora
NOVA_REGRA: (opcional) regra de negócio confirmada
DECISAO: (opcional) decisão técnica tomada
ROTA_DESCARTADA: (opcional) abordagem descartada e motivo
```

7. DÚVIDAS DE NEGÓCIO (`/grill`): pergunte numerado (`❓ Q1`) já com `➡️ Recomendação` para eu responder só `sim`.
8. ESTILO: direto em PT-BR: (1) `🟢 CANÁRIO`, (2) 2-3 bullets, (3) blocos `ARQUIVO`/`PATCH` + `FONTES_PROJETO` (se aplicável) + `ESTADO`, (4) `▶️ Sua vez:` em 1 linha."""

EXTENSOES_CODIGO = {".py", ".sql", ".dax", ".pq", ".m", ".toml", ".yaml", ".yml"}
PASTAS_IGNORADAS = {
    "_ponte", "_cache_entrada", "entrada", "fontes_regras", "saida", "saidas",
    ".git", "__pycache__", ".venv", "venv", "env",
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
# 0. ESTRUTURA AUTOMÁTICA DA PASTA FIXA DO PROJETO
# ==============================================================================
def garantir_estrutura_pastas(projeto_dir: Path) -> None:
    """Cria automaticamente as subpastas padrão assumidas pelos scripts do projeto."""
    for sub in ("entrada", "fontes_regras", "saida", "_cache_entrada"):
        (projeto_dir / sub).mkdir(parents=True, exist_ok=True)
    pasta_ponte(projeto_dir)


def resolver_arquivo_insumo(projeto_dir: Path, caminho_str: str) -> Path:
    """Procura o arquivo no caminho informado, na raiz do projeto, em `fontes_regras/` ou em `entrada/`."""
    limpo = caminho_str.strip().strip("\"'")
    p = Path(limpo)
    if p.is_absolute() and p.exists():
        return p
    for base in (projeto_dir, projeto_dir / "fontes_regras", projeto_dir / "entrada"):
        cand = (base / limpo).resolve()
        if cand.exists():
            return cand
    return (projeto_dir / limpo).resolve()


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
            freq = 880 if qtd == 1 else (520 if qtd >= 3 else 1175)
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
# 3. PARSER DE ENTREGAS (`ARQUIVO`, `PATCH`, `ESTADO` E `FONTES_PROJETO`)
# ==============================================================================
_PREFIXOS_PROPRIOS_PONTE = (
    "=== RETORNO_PONTE ===",
    "=== RAIOX_DADOS ===",
    "=== GARIMPO_LEI ===",
    "=== BUSCA_DICIONARIO_DW ===",
    "=== MENSAGEM_1_CHAT_NOVO ===",
    "=== PACOTE_CONTINUIDADE_PROJETO ===",
)

_REGEX_CABECALHO_BLOCO = re.compile(
    r"^[ \t]*(?:#|--|//|<!--)?[ \t]*===[ \t]*"
    r"(?:(ARQUIVO|PATCH)[ \t]*:[ \t]*([^=\r\n]+?)|(ESTADO|FONTES_PROJETO)(?:[ \t]*:[ \t]*[^=\r\n]*?)?)"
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
    # Também ignora se o clipboard contém o próprio prompt inicial gerado pelo `ponte.py novo`
    if "CANARIO_SESSAO:" in texto[:600] and "=== MENSAGEM_1_CHAT_NOVO ===" in texto[:300]:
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
        tipos_vistos = {op[0] for op in operacoes}
        if texto_fora_cercas:
            for op_fora in _extrair_blocos_puros(texto_fora_cercas):
                if op_fora[0] in {"ESTADO", "FONTES_PROJETO"} and op_fora[0] not in tipos_vistos:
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
        if m.group(3):
            tipo = m.group(3).upper()
            caminho = "CONTEXTO_PROJETO.md" if tipo == "ESTADO" else "CATALOGO_FONTES.md"
        else:
            tipo = m.group(1).upper()
            caminho = m.group(2).strip()

        inicio = m.end()
        if inicio < len(texto) and texto[inicio] == "\r":
            inicio += 1
        if inicio < len(texto) and texto[inicio] == "\n":
            inicio += 1
        fim = matches[idx + 1].start() if idx + 1 < len(matches) else len(texto)
        corpo = texto[inicio:fim]
        corpo = re.sub(r"\r?\n[ \t]*`{3,4}[ \t]*\Z", "", corpo)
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
# 4. MEMÓRIA AUTOMÁTICA + DETECTOR DE COMPACTAÇÃO (SENHA-CANÁRIO + HODÔMETRO)
# ==============================================================================
def pasta_ponte(projeto_dir: Path) -> Path:
    p = projeto_dir / "_ponte"
    (p / "historico").mkdir(parents=True, exist_ok=True)
    return p


def _remover_acentos(s: str) -> str:
    nfkd = unicodedata.normalize("NFKD", s)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def gerar_novo_canario() -> str:
    letras = "".join(random.choices(string.ascii_uppercase, k=3))
    nums = "".join(random.choices(string.digits, k=3))
    return f"{letras}-{nums}"


def verificar_compactacao_canario(projeto_dir: Path, texto_clipboard: str, blocos_estado: List[str]) -> Tuple[bool, str]:
    """
    Detecta de forma objetiva (sem depender da IA adivinhar tokens!) se o Copilot
    rodou resumo/compactação na conversa e apagou a Mensagem 1 do histórico.
    Retorna: (compactacao_detectada, mensagem_diagnostico)
    """
    estado = carregar_estado(projeto_dir)
    esperado = str(estado.get("canario_sessao", "")).strip().upper()

    # 1. Alerta explícito emitido pela própria IA
    if "🔴" in texto_clipboard or re.search(r"(?i)COMPACTA[ÇC][ÃA]O\s+DETECTADA", texto_clipboard):
        return True, "A IA reportou `🔴 COMPACTAÇÃO DETECTADA` (a Mensagem 1 foi resumida pelo Copilot)!"

    if not esperado:
        return False, ""

    # 2. Verifica campo CANARIO dentro de `# === ESTADO ===`
    re_can_est = re.compile(r"(?im)^[ \t]*(?:[-*][ \t]*)?CAN[ÁA]RIO[ \t]*:[ \t]*(.+)$")
    for corpo in blocos_estado:
        m = re_can_est.search(corpo)
        if m:
            informado = m.group(1).strip().upper()
            if esperado in informado:
                return False, f"Canário `{esperado}` intacto (histórico do Copilot 100% íntegro)"
            return True, (
                f"Canário divergente! Esperado `{esperado}`, mas a IA enviou `{informado[:25]}` "
                "— o Copilot compactou/resumiu o início da conversa!"
            )

    # 3. Verifica cabeçalho `🟢 CANÁRIO: XXX-999` caso o usuário tenha copiado a resposta inteira
    m_topo = re.search(r"(?i)CAN[ÁA]RIO[ \t]*:[ \t]*([A-Z0-9-]{5,12})", texto_clipboard)
    if m_topo:
        informado = m_topo.group(1).strip().upper()
        if informado == esperado:
            return False, f"Canário `{esperado}` intacto"
        return True, f"Canário divergente (`{informado}` != `{esperado}`) — histórico resumido pelo Copilot!"

    return False, ""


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
        "proximo_passo": "Descrever escopo/fontes para iniciar implementação",
        "regras": [],
        "decisoes": [],
        "rotas_descartadas": [],
    }


def atualizar_memoria_por_bloco_estado(projeto_dir: Path, corpo_estado: str) -> bool:
    mem = carregar_memoria_estado(projeto_dir)
    alterou = False
    re_kv = re.compile(r"^[ \t]*(?:[-*][ \t]*)?([A-Za-zÀ-ÿ_]+)[ \t]*:[ \t]*(.+)$")

    for linha in corpo_estado.splitlines():
        s = linha.strip()
        if not s or s.startswith("▶️") or s.startswith("```"):
            continue
        m = re_kv.match(s)
        if not m:
            continue
        chave = _remover_acentos(m.group(1)).upper().strip()
        valor = sanitizar_segredos(m.group(2).strip())
        if not valor or valor.startswith("(opcional)") or valor.startswith("(na 1") or chave == "CANARIO":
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
            _adicionar_unico(mem["regras"], valor, max_itens=30)
            alterou = True
        elif chave in {"DECISAO", "ADR"}:
            _adicionar_unico(mem["decisoes"], valor, max_itens=20)
            alterou = True
        elif chave in {"ROTA_DESCARTADA", "DESCARTADO"}:
            _adicionar_unico(mem["rotas_descartadas"], valor, max_itens=20)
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
        f"- **Pasta fixa local (`BASE_DIR`):** `{projeto_dir.resolve()}` (`entrada/`, `fontes_regras/`, `saida/`, `_cache_entrada/`)",
        f"- **Objetivo:** {mem.get('objetivo', '')}",
        f"- **Etapa Atual Concluída:** {mem.get('etapa_atual', '')}",
        f"- **Próximo Passo Imediato:** {mem.get('proximo_passo', '')}",
    ]
    if mem.get("regras"):
        linhas.append("\n## Regras de Negócio Confirmadas")
        for r in mem["regras"]:
            linhas.append(f"- {r}")
    if mem.get("decisoes"):
        linhas.append("\n## Decisões Técnicas Ativas")
        for d in mem["decisoes"]:
            linhas.append(f"- {d}")
    if mem.get("rotas_descartadas"):
        linhas.append("\n## Rotas Descartadas (Não Repetir)")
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
    Mantém `CATALOGO_FONTES.md` apenas com as tabelas e regras relevantes do projeto!
    Quando a IA envia `# === FONTES_PROJETO ===` (selecionando só as 2-3 tabelas usadas do DW),
    esse resumo curado assume o topo e remove rascunhos exploratórios desnecessários.
    """
    arq_json = pasta_ponte(projeto_dir) / "catalogo_fontes.json"
    dados: Dict[str, str] = {}
    if arq_json.exists():
        try:
            dados = json.loads(arq_json.read_text(encoding="utf-8"))
        except Exception:
            dados = {}

    if substituir_brutos_se_curado:
        # Remove dumps exploratórios anteriores de DW bruto, preservando apenas o extrato curado + leis/raiox específicos
        dados = {k: v for k, v in dados.items() if not k.startswith("DW_BUSCA:")}

    dados[chave] = sanitizar_segredos(bloco_md.strip())
    while len(dados) > 15:
        primeira = next(k for k in dados.keys() if k != "FONTES_SELECIONADAS_IA")
        del dados[primeira]

    arq_json.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")

    linhas = [
        "# CATÁLOGO FILTRADO DE TABELAS E REGRAS DESTE PROJETO",
        "> Contém apenas as tabelas, colunas e artigos de lei usados por este projeto (sem poluir o contexto com o restante do DW).",
        "",
    ]
    # Se houver curadoria da IA, exibe primeiro
    if "FONTES_SELECIONADAS_IA" in dados:
        linhas.append("## Fontes e Tabelas Oficiais Selecionadas para o Projeto")
        linhas.append(dados["FONTES_SELECIONADAS_IA"])
        linhas.append("")
    for k, conteudo in dados.items():
        if k == "FONTES_SELECIONADAS_IA":
            continue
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
        "canario_sessao": "",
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
    """
    Retorna: (sucesso, arquivos_aplicados, msg_resumo, compactacao_detectada, msg_canario)
    """
    plano_gravacao: List[Tuple[Path, str, str, bool]] = []
    blocos_estado: List[str] = []
    blocos_fontes: List[str] = []
    cache_conteudo: Dict[Path, str] = {}

    for tipo, caminho_rel, corpo in operacoes:
        if tipo == "ERRO_TRUNCADO":
            return False, [], corpo, False, ""
        if tipo == "ESTADO":
            blocos_estado.append(corpo)
            continue
        if tipo == "FONTES_PROJETO":
            blocos_fontes.append(corpo)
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
            estado["ultimos_editados"] = (py_aplicados + atuais_ed)[:10]
        salvar_estado(projeto_dir, estado)

    estado_atualizado = False
    for corpo_est in blocos_estado:
        if atualizar_memoria_por_bloco_estado(projeto_dir, corpo_est):
            estado_atualizado = True

    fontes_atualizadas = False
    for corpo_f in blocos_fontes:
        if corpo_f.strip():
            registrar_no_catalogo_fontes(
                projeto_dir, "FONTES_SELECIONADAS_IA", corpo_f.strip(), substituir_brutos_se_curado=True
            )
            fontes_atualizadas = True

    partes_msg = []
    if aplicados_rel:
        partes_msg.append(f"Aplicados {len(aplicados_rel)} arq(s) [{ts}]: {', '.join(aplicados_rel)}")
    if estado_atualizado:
        partes_msg.append("CONTEXTO_PROJETO.md atualizado")
    if fontes_atualizadas:
        partes_msg.append("CATALOGO_FONTES.md filtrado (só tabelas do projeto)")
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
# 6. EXECUÇÃO ISOLADA + GUARDIÃO RUNTIME + MODULARIZAÇÃO (~450 LINHAS)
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
        if p.name not in ARQUIVOS_IGNORADOS and not p.name.startswith("_")
    ]
    com_main = [p for p in candidatos if "__main__" in p.read_text(encoding="utf-8", errors="replace")]
    if ult and (projeto_dir / ult).exists():
        p_ult = (projeto_dir / ult).resolve()
        if p_ult in com_main or not com_main:
            return p_ult
    if com_main:
        return com_main[0]
    return candidatos[-1] if candidatos else None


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


def executar_script(projeto_dir: Path, script_alvo: Path, cfg: dict) -> dict:
    _alertar_se_projeto_na_rede(projeto_dir)
    garantir_estrutura_pastas(projeto_dir)
    args = [str(a) for a in cfg.get("ARGS_EXECUCAO", [])]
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
    max_linhas = int(cfg.get("MAX_LINHAS_RETORNO", 60))
    teto_py = int(cfg.get("TETO_LINHAS_ARQUIVO_PY", 450))
    linhas_out = ["=== RETORNO_PONTE ==="]

    if erro_aplicacao:
        linhas_out.append("STATUS: ERRO_APLICACAO")
        linhas_out.append(f"DETALHE: {sanitizar_segredos(erro_aplicacao)}")
    elif resultado_exec is None:
        linhas_out.append("STATUS: MEMORIA_OU_ARQUIVO_ATUALIZADO")
        linhas_out.append(f"ACAO: {acao_aplicada}")
    else:
        linhas_out.append(
            f"STATUS: {resultado_exec['status']} "
            f"(script: {resultado_exec['script']} | {resultado_exec['duracao_s']}s)"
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
        for p in arqs[:16]:
            rel = p.relative_to(projeto_dir.resolve()).as_posix()
            n_lin = _contar_linhas(p)
            itens_inv.append(f"{rel} ({n_lin}L)")
            if p.suffix.lower() == ".py" and n_lin > teto_py:
                inchados.append(f"{rel} ({n_lin}L > limiar {teto_py}L)")
        linhas_out.append(f"ARQUIVOS_PROJETO: {', '.join(itens_inv)}")

    if inchados:
        linhas_out.append(
            f"SUGESTAO_MODULARIZACAO_AUTOMATICA: {', '.join(inchados)}. "
            "Quando oportuno, divida por responsabilidade mantendo `run.py` e autotestes passando."
        )

    linhas_out.append("=== FIM_RETORNO_PONTE ===")
    texto_final = sanitizar_segredos("\n".join(linhas_out) + "\n")
    (pasta_ponte(projeto_dir) / "ultimo_retorno.txt").write_text(texto_final, encoding="utf-8")
    return texto_final


# ==============================================================================
# 7. MENSAGEM 1 COMPLETA PARA CHAT NOVO (COM PROMPT EMBUTIDO + CANÁRIO + 35K TOKENS)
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
            resumo_doc = f" — {doc.splitlines()[0][:55]}" if doc else ""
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
    novo_canario: Optional[str] = None,
) -> Tuple[str, Path, dict]:
    """
    Gera a Mensagem 1 COMPLETA para colar no Chat Principal do Copilot (sem precisar de Agente!):
    Inclui: Prompt do Sistema + CANARIO_SESSAO + CONTEXTO_PROJETO.md + CATALOGO_FONTES.md (só as
    2-3 tabelas filtradas do projeto + artigos de lei) + Mapa AST + Código até ~35.000 tokens!
    """
    raiz = projeto_dir.resolve()
    garantir_estrutura_pastas(raiz)
    orcamento_tokens = int(cfg.get("ORCAMENTO_TOKENS_CHAT_NOVO", 35_000))
    orcamento_chars = orcamento_tokens * 4

    estado = carregar_estado(raiz)
    canario = novo_canario or estado.get("canario_sessao") or gerar_novo_canario()

    arq_ctx = garantir_contexto_md(raiz)
    arq_cat = raiz / "CATALOGO_FONTES.md"
    arq_ret = pasta_ponte(raiz) / "ultimo_retorno.txt"
    arqs_codigo = listar_arquivos_projeto(raiz, cfg)

    secoes_md: List[str] = [
        "=== MENSAGEM_1_CHAT_NOVO ===",
        f"CANARIO_SESSAO: {canario}",
        "<INSTRUCOES_SISTEMA>",
        PROMPT_SISTEMA_EMBUTIDO.strip(),
        "</INSTRUCOES_SISTEMA>",
    ]

    blocos_docx: List[Tuple[str, str]] = [
        ("Heading1", f"PACOTE DE CONTINUIDADE DO PROJETO — {raiz.name}"),
        ("Code", f"CANARIO_SESSAO: {canario}"),
    ]

    # 1. Contexto vivo
    txt_ctx = sanitizar_segredos(arq_ctx.read_text(encoding="utf-8", errors="replace").strip())
    secoes_md.append(f"\n<CONTEXTO_PROJETO>\n{txt_ctx}\n</CONTEXTO_PROJETO>")
    blocos_docx.append(("Heading2", "1. Estado Vivo (CONTEXTO_PROJETO.md)"))
    for l in txt_ctx.splitlines():
        blocos_docx.append(("Normal", l))

    # 2. Catálogo filtrado (só as 2-3 tabelas do DW e leis usadas neste projeto!)
    if arq_cat.exists():
        txt_cat = sanitizar_segredos(arq_cat.read_text(encoding="utf-8", errors="replace").strip())
        if txt_cat:
            secoes_md.append(f"\n<FONTES_E_TABELAS_DO_PROJETO>\n{txt_cat}\n</FONTES_E_TABELAS_DO_PROJETO>")
            blocos_docx.append(("Heading2", "2. Tabelas e Regras Selecionadas deste Projeto"))
            for l in txt_cat.splitlines():
                blocos_docx.append(("Code", l))

    # 3. Última execução
    if arq_ret.exists():
        txt_ret = sanitizar_segredos(arq_ret.read_text(encoding="utf-8", errors="replace").strip())
        if txt_ret:
            secoes_md.append(f"\n<ULTIMA_EXECUCAO>\n{txt_ret}\n</ULTIMA_EXECUCAO>")
            blocos_docx.append(("Heading2", "3. Última Execução Local"))
            for l in txt_ret.splitlines():
                blocos_docx.append(("Code", l))

    # 4. Mapa AST de todos os módulos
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
            exibidos = (publicos if len(simbs) > 16 and publicos else simbs)[:16]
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

    # 5. Código integral dentro do orçamento generoso de 35.000 tokens
    chars_usados = sum(len(s) for s in secoes_md)
    ordem_prioridade = _ordenar_arquivos_por_relevancia(arqs_codigo, raiz, estado)

    incluidos_integrais: List[str] = []
    omitidos_estaveis: List[str] = []
    secoes_codigo: List[str] = []
    blocos_docx.append(("Heading2", "5. Código-Fonte Atualizado"))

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
            "\n> Módulos estáveis adicionais (ver contratos no Mapa acima; peça `python ponte.py trecho <arquivo>` se precisar editar): "
            + ", ".join(f"`{x}`" for x in omitidos_estaveis)
        )
        secoes_md.append(aviso_om)
        blocos_docx.append(("Normal", aviso_om.strip()))

    secoes_md.append(
        "\n=== FIM_PACOTE_INICIAL ===\n"
        "Confirme o `🟢 CANÁRIO` na 1ª linha e execute a tarefa abaixo (ou o `Próximo Passo Imediato` do contexto):\n"
    )
    texto_pacote = "\n".join(secoes_md)

    arq_enxuto_docx = pasta_ponte(raiz) / "CHAT_NOVO_ENXUTO.docx"
    _gravar_openxml_docx(arq_enxuto_docx, blocos_docx)
    _espelhar_onedrive_se_configurado(arq_enxuto_docx, cfg)

    stats = {
        "canario": canario,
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
        elif p.name in {"run.py", "main.py"}:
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
# 8. FILTRO DE DICIONÁRIO DO DATA WAREHOUSE (`dw`), `raiox` E `lei`
# ==============================================================================
def buscar_no_dicionario_dw(
    projeto_dir: Path,
    caminho_dw: str,
    termos_str: str,
    cfg: dict,
    max_linhas: int = 95,
) -> str:
    """
    Pesquisa localmente num dicionário gigante de metadados do Data Warehouse (.xlsx, .csv,
    .txt ou .md com centenas de tabelas) e retorna APENAS as tabelas/colunas candidatas
    que batem com os termos, para a IA escolher as 2 ou 3 tabelas do projeto e gravar
    via `# === FONTES_PROJETO ===` sem poluir os próximos chats!
    """
    caminho_efetivo = caminho_dw.strip() or str(cfg.get("DICIONARIO_DW_PADRAO", "")).strip()
    if not caminho_efetivo:
        raise ValueError("Informe o caminho do arquivo de metadados do DW (ou configure DICIONARIO_DW_PADRAO).")
    fonte = resolver_arquivo_insumo(projeto_dir, caminho_efetivo)
    if not fonte.exists():
        raise FileNotFoundError(f"Arquivo de metadados do DW não encontrado: {fonte}")

    termos = [_remover_acentos(t).lower().strip() for t in re.split(r"[,;]+|\s+", termos_str) if len(t.strip()) >= 2]
    if not termos:
        raise ValueError("Informe pelo menos 1 termo para filtrar tabelas do DW (ex.: 'emprestimo, parcela, raoc').")

    ext = fonte.suffix.lower()
    linhas_resultado: List[str] = [
        "=== BUSCA_DICIONARIO_DW ===",
        f"FONTE_DW: {fonte.name} | FILTRO: {', '.join(termos)}",
        "Instrução para a IA: escolha APENAS as 2 a 4 tabelas e colunas necessárias para este projeto "
        "e registre-as num bloco `# === FONTES_PROJETO ===` para fixar no catálogo limpo!",
        "",
    ]

    if ext in {".xlsx", ".xlsm", ".xls"}:
        import pandas as pd  # type: ignore
        xl = pd.ExcelFile(fonte)
        for aba in xl.sheet_names[:8]:
            df = pd.read_excel(fonte, sheet_name=aba)
            linhas_resultado.extend(_filtrar_linhas_tabela_dw(df.astype(str).values.tolist(), list(df.columns), termos))
    elif ext == ".csv":
        sep, enc = _detectar_csv_formato(fonte)
        with fonte.open("r", encoding=enc, errors="replace", newline="") as f:
            leitor = list(csv.reader(f, delimiter=sep))
        if leitor:
            linhas_resultado.extend(_filtrar_linhas_tabela_dw(leitor[1:], leitor[0], termos))
    else:
        paragrafos = _extrair_paragrafos_documento(fonte)
        for rot, txt in paragrafos:
            norm = _remover_acentos(txt).lower()
            if any(t in norm for t in termos):
                linhas_resultado.append(f"- [{rot}] {txt[:240]}")
                if len(linhas_resultado) >= max_linhas:
                    break

    if len(linhas_resultado) <= 4:
        linhas_resultado.append("(Nenhuma tabela/coluna bateu com esses termos. Tente radicais mais curtos.)")

    corpo = "\n".join(linhas_resultado[:max_linhas]) + "\n=== FIM_BUSCA_DICIONARIO_DW ===\n"
    return sanitizar_segredos(corpo)


def _filtrar_linhas_tabela_dw(linhas: List[List[str]], cabecalho: List[str], termos: List[str]) -> List[str]:
    # Agrupa resultados por possível coluna de Nome da Tabela (1ª ou 2ª coluna) caso exista
    achados: List[Tuple[int, str]] = []
    cab_str = " | ".join(str(c) for c in cabecalho[:10])
    for row in linhas:
        texto_linha = " | ".join(str(x).strip() for x in row[:10] if str(x).strip() and str(x).strip().lower() != "nan")
        norm = _remover_acentos(texto_linha).lower()
        hits = sum(1 for t in termos if t in norm)
        if hits > 0:
            achados.append((hits, texto_linha[:220]))
    achados.sort(key=lambda x: -x[0])
    out = [f"Colunas do dicionário: `{cab_str}`"] if achados else []
    for _, txt in achados[:85]:
        out.append(f"  - {txt}")
    return out


def executar_raiox_dados(projeto_dir: Path, caminho_fonte: str, cfg: dict) -> str:
    alvo = resolver_arquivo_insumo(projeto_dir, caminho_fonte)
    if not alvo.exists():
        raise FileNotFoundError(f"Fonte não encontrada para Raio-X: {alvo}")

    arquivos = (
        sorted(p for p in alvo.iterdir() if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv", ".txt"})
        if alvo.is_dir()
        else [alvo]
    )
    if not arquivos:
        raise ValueError(f"Nenhum arquivo Excel/CSV encontrado em: {alvo}")

    cards: List[str] = []
    for arq in arquivos[:10]:
        card = _gerar_card_compacto_dados(projeto_dir, arq, cfg)
        registrar_no_catalogo_fontes(projeto_dir, f"DADOS:{arq.name}", card)
        cards.append(card)

    gerar_pacote_docx(projeto_dir, cfg)
    saida = sanitizar_segredos("=== RAIOX_DADOS ===\n" + "\n\n".join(cards) + "\n=== FIM_RAIOX_DADOS ===\n")
    (pasta_ponte(projeto_dir) / "ultimo_raiox.txt").write_text(saida, encoding="utf-8")
    return saida


def _gerar_card_compacto_dados(projeto_dir: Path, fonte: Path, cfg: dict) -> str:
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
        df = pd.read_csv(fonte, sep=sep, encoding=enc, nrows=20_000, low_memory=False)
        abas["CSV"] = df
        cab_info = f"CSV sep={repr(sep)}, enc={enc}"
    else:
        xl = pd.ExcelFile(fonte)
        cab_info = f"Excel ({len(xl.sheet_names)} abas: {', '.join(xl.sheet_names[:10])})"
        for aba in xl.sheet_names[:6]:
            abas[aba] = pd.read_excel(fonte, sheet_name=aba, nrows=10_000)

    linhas_card = [f"### [FONTE DADOS] `{fonte.name}` — {cab_info}"]
    resumo_xlsx = []
    for nome_aba, df in abas.items():
        linhas_card.append(f"- **Aba `{nome_aba}`** ({len(df)} linhas lidas x {len(df.columns)} cols):")
        for col in list(df.columns)[:35]:
            s = df[col]
            pct_nulos = round((int(s.isna().sum()) / len(df) * 100), 1) if len(df) else 0.0
            eh_sensivel = bool(re.search(r"(?i)(senha|password|pwd|token|secret)", str(col)))
            exs = ["<OCULTO>"] if eh_sensivel else [repr(str(v)[:28]) for v in s.dropna().head(2).tolist()]
            linhas_card.append(f"  - `{col}` ({s.dtype}, {pct_nulos}% nulo) ex: {', '.join(exs) or 'vazio'}")
            resumo_xlsx.append({
                "arquivo": fonte.name, "aba": nome_aba, "coluna": str(col),
                "tipo": str(s.dtype), "pct_nulos": pct_nulos, "exemplos": ", ".join(exs),
            })
        if len(df.columns) > 35:
            linhas_card.append(f"  - ... (+{len(df.columns) - 35} colunas em DIAGNOSTICO_DADOS.xlsx)")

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
        amostra = [row for _, row in zip(range(4), leitor)]
    if not amostra:
        return f"### [FONTE DADOS] `{fonte.name}` (CSV vazio)"
    cab, dados = amostra[0], amostra[1:]
    linhas = [f"### [FONTE DADOS] `{fonte.name}` — CSV sep={repr(sep)}, enc={enc} ({len(cab)} colunas)"]
    for idx, col in enumerate(cab[:35]):
        eh_sensivel = bool(re.search(r"(?i)(senha|password|pwd|token|secret)", str(col)))
        vals = ["<OCULTO>"] if eh_sensivel else [repr(r[idx][:28]) for r in dados if idx < len(r) and r[idx].strip()][:2]
        linhas.append(f"  - `{col}` ex: {', '.join(vals) or 'vazio'}")
    return "\n".join(linhas)


def garimpar_documento_lei(
    projeto_dir: Path,
    caminho_doc: str,
    termos_consulta: str,
    cfg: dict,
    max_trechos: int = 6,
    max_linhas_saida: int = 75,
) -> str:
    fonte = resolver_arquivo_insumo(projeto_dir, caminho_doc)
    if not fonte.exists():
        raise FileNotFoundError(f"Documento não encontrado: {fonte}")

    termos_brutos = [t.strip() for t in re.split(r"[,;]+", termos_consulta) if t.strip()]
    if not termos_brutos:
        termos_brutos = [t.strip() for t in termos_consulta.split() if len(t.strip()) >= 3]
    if not termos_brutos:
        raise ValueError("Informe pelo menos 1 palavra-chave ou artigo.")

    paragrafos = _extrair_paragrafos_documento(fonte)
    if not paragrafos:
        raise RuntimeError(
            f"Não foi possível extrair texto legível de '{fonte.name}'. "
            "Se for PDF escaneado sem pypdf, salve como .docx/.txt no Word/Edge e rode novamente."
        )

    termos_norm = [_remover_acentos(t).lower() for t in termos_brutos]
    pars_norm = [_remover_acentos(txt).lower() for _, txt in paragrafos]

    re_titulo = re.compile(r"^(?:art\.?\s*\d+|cap[íi]tulo\s+[ivxlcdm\d]+|se[çc][ãa]o\s+[ivxlcdm\d]+|t[íi]tulo\s+[ivxlcdm\d]+)", re.IGNORECASE)
    artigo_atual = "Início"
    artigos_por_idx: List[str] = []
    for _, txt in paragrafos:
        if re_titulo.match(txt.strip()):
            artigo_atual = txt.strip()[:70]
        artigos_por_idx.append(artigo_atual)

    pontuacoes: List[Tuple[int, int]] = []
    n = len(paragrafos)
    for i in range(n):
        janela = " ".join(pars_norm[max(0, i - 1):min(n, i + 2)])
        distintos = sum(1 for t in termos_norm if t in janela)
        if distintos == 0:
            continue
        freq_exata = sum(pars_norm[i].count(t) for t in termos_norm)
        pontuacoes.append((distintos * 100 + freq_exata * 10, i))

    pontuacoes.sort(key=lambda x: (-x[0], x[1]))
    escolhidos: List[int] = []
    ocupados = set()
    for _, idx in pontuacoes:
        if any(abs(idx - j) <= 2 for j in ocupados):
            continue
        escolhidos.append(idx)
        ocupados.add(idx)
        if len(escolhidos) >= max_trechos:
            break
    escolhidos.sort()

    linhas_recorte = [
        f"### [LEI/REGRA] `{fonte.name}` — Recorte para `{', '.join(termos_brutos)}` "
        f"({len(escolhidos)} trechos relevantes de {n} parágrafos)"
    ]
    if not escolhidos:
        linhas_recorte.append("- Nenhum trecho encontrou os termos pesquisados.")
    else:
        for ordem, idx in enumerate(escolhidos, start=1):
            ini, fim = max(0, idx - 1), min(n, idx + 2)
            linhas_recorte.append(f"- **[Trecho {ordem} | {paragrafos[idx][0]} | Ref: {artigos_por_idx[idx]}]**:")
            for k in range(ini, fim):
                txt_p = re.sub(r"\s+", " ", paragrafos[k][1]).strip()
                linhas_recorte.append(f"  > {txt_p[:420]}")
            if len(linhas_recorte) >= max_linhas_saida:
                break

    card_lei = "\n".join(linhas_recorte[:max_linhas_saida])
    registrar_no_catalogo_fontes(projeto_dir, f"LEI:{fonte.name}:{','.join(termos_norm[:3])}", card_lei)
    gerar_pacote_docx(projeto_dir, cfg)
    return sanitizar_segredos(f"=== GARIMPO_LEI ===\n{card_lei}\n=== FIM_GARIMPO_LEI ===\n")


def _extrair_paragrafos_documento(fonte: Path) -> List[Tuple[str, str]]:
    ext = fonte.suffix.lower()
    if ext == ".docx":
        return _ler_paragrafos_docx_stdlib(fonte)
    if ext in {".html", ".htm"}:
        bruto = _decodificar_bytes_flex(fonte.read_bytes())
        sem_scripts = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", bruto)
        com_quebras = re.sub(r"(?i)</?(?:p|div|br|li|tr|h[1-6]|section|article)[^>]*>", "\n", sem_scripts)
        limpo = html.unescape(re.sub(r"<[^>]+>", " ", com_quebras))
        return [(f"Par.{i}", l.strip()) for i, l in enumerate(limpo.splitlines(), start=1) if len(l.strip()) >= 15]
    if ext == ".pdf":
        return _ler_paragrafos_pdf(fonte)
    texto = _decodificar_bytes_flex(fonte.read_bytes())
    blocos = [b.strip() for b in re.split(r"\r?\n\s*\r?\n|\r?\n", texto) if len(b.strip()) >= 15]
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
                    if len(linha.strip()) >= 15:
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
                if len(bloco.strip()) >= 15:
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
        if len(linha) >= 20:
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
            print(f"[MEMÓRIA DO CHAT] {msg_canario}")
    elif operacoes and hash_clip == estado.get("ultimo_hash_clipboard", ""):
        print("[INFO] Mesmo bloco já aplicado anteriormente (pulando reaplicação).")

    resultado_exec = None
    if forcar_execucao or tocou_codigo:
        alvo = escolher_script_alvo(projeto_dir, cfg)
        if alvo and alvo.exists():
            print(f"[RODANDO] {alvo.name} ...")
            resultado_exec = executar_script(projeto_dir, alvo, cfg)
            print(f"[STATUS] {resultado_exec['status']} em {resultado_exec['duracao_s']}s")
        elif not acao_aplicada:
            print("[AVISO] Nenhum script .py encontrado ainda na pasta do projeto.")

    retorno = formatar_retorno_ponte(projeto_dir, acao_aplicada, resultado_exec, cfg)
    arq_enxuto, stats = gerar_pacote_docx(projeto_dir, cfg)

    # Atualiza hodômetro real de tokens da sessão atual
    estado = carregar_estado(projeto_dir)
    delta_tokens = ((len(clip) if acao_aplicada else 0) + len(retorno)) // 4
    acumulado = int(estado.get("tokens_sessao_acumulados", stats["tokens_estimados"])) + int(delta_tokens * 1.25)
    estado["tokens_sessao_acumulados"] = acumulado
    salvar_estado(projeto_dir, estado)

    limite_seguro = int(cfg.get("LIMITE_SEGURO_CONVERSA_TOKENS", 150_000))
    pct_uso = min(999, round(acumulado / max(1, limite_seguro) * 100))
    print(f"[HODÔMETRO DO CHAT] ~{acumulado:,} / {limite_seguro:,} tokens seguros ({pct_uso}%)".replace(",", "."))

    if compactacao_detectada:
        bip(3)
        print("\n" + "!" * 74)
        print(" 🔴 ALERTA: O COPILOT COMPACTOU/RESUMIU O INÍCIO DESTA CONVERSA!")
        print(f" Motivo: {msg_canario}")
        print(" Seu código e CONTEXTO_PROJETO.md desta rodada JÁ ESTÃO SALVOS no disco!")
        print(" -> RODE `python ponte.py novo` AGORA, abra um Novo Chat, escolha o modelo e dê Ctrl+V!")
        print("!" * 74)
    elif acumulado >= int(limite_seguro * 0.85):
        print(
            "\n⚠️  [AVISO PREVENTIVO DE CONTEXTO] Esta conversa já consumiu ~85% da margem antes do "
            "resumo automático do Copilot. Num bom ponto de parada, rode `python ponte.py novo` e troque de chat!"
        )

    copiou = copiar_clipboard(retorno)
    if copiou and not compactacao_detectada:
        print("\n>>> PRONTO! Retorno já está no seu Ctrl+V. Volte no Copilot e cole! <<<")
    return retorno


def preparar_troca_chat(projeto_dir: Path, cfg: dict) -> str:
    """
    Gera a Mensagem 1 COMPLETA (com System Prompt + novo Canário + Contexto + Tabelas filtradas
    do DW + Código até 35.000 tokens), zera o hodômetro da conversa e copia direto pro Ctrl+V!
    """
    novo_can = gerar_novo_canario()
    texto_pacote, arq_docx, st = montar_pacote_chat_novo(projeto_dir, cfg, novo_canario=novo_can)

    estado = carregar_estado(projeto_dir)
    estado["canario_sessao"] = novo_can
    estado["tokens_sessao_acumulados"] = st["tokens_estimados"]
    salvar_estado(projeto_dir, estado)

    copiar_clipboard(texto_pacote)
    limite_seguro = int(cfg.get("LIMITE_SEGURO_CONVERSA_TOKENS", 150_000))
    folga = max(0, limite_seguro - st["tokens_estimados"])
    print("=" * 74)
    print(" MENSAGEM 1 PARA CHAT NOVO PRONTA NO SEU CTRL+V! (Sem precisar de Agente)")
    print(f" - Senha-Canário desta conversa: {novo_can} (monitorada automaticamente!)")
    print(f" - Tamanho inicial: ~{st['tokens_estimados']:,} tokens (sobram ~{folga:,} tokens livres p/ conversar!)".replace(",", "."))
    print(f" - Código incluído na íntegra: {st['arquivos_integrais']}/{st['arquivos_totais']} módulos")
    print(" COMO USAR AGORA:")
    print(" 1. Abra um Chat Novo no Copilot Principal e escolha o modelo (Opus 5.5 / Sonnet 5.5 / Sol).")
    print(" 2. Dê Ctrl+V, escreva sua tarefa na última linha e aperte Enter!")
    print("=" * 74)
    return texto_pacote


def modo_watch(projeto_dir: Path, cfg: dict) -> None:
    garantir_estrutura_pastas(projeto_dir)
    print("=" * 74)
    print(" MODO AUTOMÁTICO (WATCH) ATIVO — ponte.py")
    print(f" Pasta fixa do projeto: {projeto_dir.resolve()}")
    print(" -> No Copilot Chat, clique em 'Copiar' na resposta da IA.")
    print(" -> Ouça os 2 bips e dê Ctrl+V no Copilot! (3 bips graves = hora de trocar de chat!)")
    print(" (Pressione Ctrl+C aqui no terminal para voltar ao menu)")
    print("=" * 74)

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
            so_memoria = all(op[0] in {"ESTADO", "FONTES_PROJETO"} for op in ops)
            rodada_auto(projeto_dir, cfg, forcar_execucao=not so_memoria)
            ultimo_hash = hashlib.sha256(ler_clipboard().encode("utf-8", errors="replace")).hexdigest()
            bip(2)
    except KeyboardInterrupt:
        print("\nModo watch pausado.")


def menu_interativo(projeto_dir: Path, cfg: dict) -> None:
    _alertar_se_projeto_na_rede(projeto_dir)
    garantir_estrutura_pastas(projeto_dir)
    garantir_contexto_md(projeto_dir)
    print("=" * 74)
    print(f" PONTE COPILOT LOCAL — Pasta Fixa: {projeto_dir.resolve()}")
    print(" Subpastas prontas: entrada/ | fontes_regras/ | saida/ | _cache_entrada/")
    print("=" * 74)

    while True:
        print(
            "\n[n]=INICIAR OU TROCAR DE CHAT (gera Mensagem 1 completa c/ Prompt + Canário no Ctrl+V)\n"
            "[w]=Modo Watch Automático | [Enter]=Aplicar Ctrl+C + Rodar uma vez | [r]=Só Rodar\n"
            "[m]=Filtrar Tabelas do Dicionário DW | [x]=Raio-X Excel/CSV | [l]=Garimpar Lei 500p\n"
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
            alvo = escolher_script_alvo(projeto_dir, cfg)
            if not alvo:
                print("Nenhum script .py encontrado.")
                continue
            res = executar_script(projeto_dir, alvo, cfg)
            ret = formatar_retorno_ponte(projeto_dir, "", res, cfg)
            gerar_pacote_docx(projeto_dir, cfg)
            copiar_clipboard(ret)
            print(f"Status {res['status']} copiado para o Ctrl+V!")
        elif cmd.startswith("m"):
            arq_dw = str(cfg.get("DICIONARIO_DW_PADRAO", "")).strip() or input(
                "Arquivo do dicionário do DW (.xlsx/.csv/.txt — pode estar em fontes_regras/): "
            ).strip()
            termos_dw = input("Palavras-chave das tabelas que procura (ex.: emprestimo, parcela, raoc): ").strip()
            if arq_dw and termos_dw:
                try:
                    res_dw = buscar_no_dicionario_dw(projeto_dir, arq_dw, termos_dw, cfg)
                    copiar_clipboard(res_dw)
                    print("Tabelas candidatas do DW copiadas pro Ctrl+V! Cole no chat para a IA fixar só as 2-3 usadas.")
                except Exception as e:
                    print(f"Erro na busca do DW: {e}")
        elif cmd.startswith("x"):
            partes = op.split(maxsplit=1)
            caminho = partes[1] if len(partes) > 1 else input("Arquivo Excel/CSV ou pasta (somente leitura): ").strip()
            if caminho:
                try:
                    resumo = executar_raiox_dados(projeto_dir, caminho, cfg)
                    copiar_clipboard(resumo)
                    print("Metadados salvos em CATALOGO_FONTES.md e copiados pro Ctrl+V!")
                except Exception as e:
                    print(f"Erro no Raio-X: {e}")
        elif cmd.startswith("l"):
            arq_l = input("Arquivo da Lei/Normativo (nome em fontes_regras/ ou caminho completo): ").strip()
            termos_l = input("Palavras-chave (ex.: Art. 37, atraso, 90 dias): ").strip()
            if arq_l and termos_l:
                try:
                    recorte = garimpar_documento_lei(projeto_dir, arq_l, termos_l, cfg)
                    copiar_clipboard(recorte)
                    print("Trechos da lei salvos em CATALOGO_FONTES.md e copiados pro Ctrl+V!")
                except Exception as e:
                    print(f"Erro ao garimpar documento: {e}")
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

        # 1. `preparar_troca_chat` (`ponte.py novo`) gera Mensagem 1 c/ Prompt + Canário + subpastas fixas
        msg1 = preparar_troca_chat(proj, cfg_t)
        canario_gerado = carregar_estado(proj)["canario_sessao"]
        check(
            "Estrutura fixa (entrada/, fontes_regras/, saida/) + Mensagem 1 c/ Prompt e Canário",
            (proj / "entrada").is_dir()
            and (proj / "fontes_regras").is_dir()
            and (proj / "saida").is_dir()
            and f"CANARIO_SESSAO: {canario_gerado}" in msg1
            and "<INSTRUCOES_SISTEMA>" in msg1,
            canario_gerado,
        )

        # 2. Filtro de DW gigante (`dw`) + seleção pela IA (`# === FONTES_PROJETO ===`) guarda só as 2 tabelas usadas!
        dic_dw = proj / "fontes_regras" / "dicionario_dw_500_tabelas.csv"
        linhas_dw = ["TABELA;COLUNA;DESCRICAO"] + [f"TB_LIXO_{i};COL_{i};Tabela irrelevante {i}" for i in range(200)]
        linhas_dw.append("TB_CRED_PARCELAS;VLR_PARCELA;Parcelas em aberto de emprestimo")
        linhas_dw.append("TB_CRED_RAOC;VLR_RAOC;Rendas a apropriar RAOC")
        dic_dw.write_text("\n".join(linhas_dw), encoding="utf-8")

        busca_dw = buscar_no_dicionario_dw(proj, "dicionario_dw_500_tabelas.csv", "emprestimo, raoc", cfg_t)
        check(
            "Busca local `dw` filtra só as 2 tabelas relevantes no meio de 200 tabelas",
            "TB_CRED_PARCELAS" in busca_dw and "TB_CRED_RAOC" in busca_dw and "TB_LIXO_50" not in busca_dw,
            busca_dw,
        )

        # 3. Resposta da IA com módulos + `# === FONTES_PROJETO ===` + `# === ESTADO ===` + Canário válido
        _CLIPBOARD_MEMORIA_TESTE = (
            f"🟢 CANÁRIO: {canario_gerado}\n\n"
            "```python\n"
            "# === ARQUIVO: regras.py ===\n"
            "def calcular_liquido(emp, raoc):\n"
            "    return emp - raoc\n"
            "```\n\n"
            "```python\n"
            "# === ARQUIVO: run.py ===\n"
            "from regras import calcular_liquido\n"
            "if __name__ == '__main__':\n"
            "    assert calcular_liquido(100, 15) == 85\n"
            "    print('AUTOTESTE_PROJETO: OK')\n"
            "```\n\n"
            "```text\n"
            "# === FONTES_PROJETO ===\n"
            "- TB_CRED_PARCELAS: VLR_PARCELA (numeric)\n"
            "- TB_CRED_RAOC: VLR_RAOC (numeric)\n"
            "```\n\n"
            "```text\n"
            "# === ESTADO ===\n"
            f"CANARIO: {canario_gerado}\n"
            "OBJETIVO: Conciliar Empréstimo vs RAOC\n"
            "ETAPA_ATUAL: Cálculo líquido e autoteste criados\n"
            "PROXIMO_PASSO: Gerar Excel na pasta saida/\n"
            "```\n"
        )
        ret_ok = rodada_auto(proj, cfg_t)
        cat_filtrado = (proj / "CATALOGO_FONTES.md").read_text(encoding="utf-8")
        check(
            "Executa `run.py` + salva só as 2 tabelas em CATALOGO_FONTES.md + valida Canário",
            "AUTOTESTE_PROJETO: OK" in ret_ok
            and "TB_CRED_PARCELAS" in cat_filtrado
            and "TB_LIXO_" not in cat_filtrado,
            cat_filtrado,
        )

        # 4. Detecção automática quando o Copilot resume a conversa e a IA perde/erra o Canário!
        _CLIPBOARD_MEMORIA_TESTE = (
            "```text\n"
            "# === ESTADO ===\n"
            "CANARIO: COMPACTADO\n"
            "ETAPA_ATUAL: Tentativa após resumo do Copilot\n"
            "PROXIMO_PASSO: Abrir novo chat\n"
            "```\n"
        )
        _, _, _, compactou, msg_can = aplicar_operacoes_com_backup(
            proj, extrair_operacoes_clipboard(_CLIPBOARD_MEMORIA_TESTE), cfg_t, _CLIPBOARD_MEMORIA_TESTE
        )
        check("Detector Canário flagra resumo/compactação do Copilot na hora", compactou is True, msg_can)

        # 5. Garimpador de Lei em `fontes_regras/` sem precisar digitar caminho completo
        lei_docx = proj / "fontes_regras" / "Lei_500p.docx"
        blocos_lei = [("Normal", f"Art. {i} Regra administrativa {i}.") for i in range(1, 150)]
        blocos_lei.insert(90, ("Normal", "Art. 91 Operação congelada após 90 dias de atraso suspende apropriação."))
        _gravar_openxml_docx(lei_docx, blocos_lei)
        rec_lei = garimpar_documento_lei(proj, "Lei_500p.docx", "congelada, 90 dias", cfg_t)
        check("Garimpador `lei` acha arquivo direto em `fontes_regras/` e extrai Art. 91", "Art. 91" in rec_lei, rec_lei)

        # 6. Guardião Runtime bloqueia escrita no drive `I:\` simulado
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
        check("Guardião Runtime bloqueia escrita fora da pasta fixa", "GUARDIAO_OK" in ret_g, ret_g)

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
                alvo = escolher_script_alvo(projeto_dir, CONFIG)
                if alvo:
                    res = executar_script(projeto_dir, alvo, CONFIG)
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
        if len(args) < 2:
            print('Uso: python ponte.py dw "dicionario_dw.xlsx" "emprestimo, parcela, raoc"')
            return 1
        if len(args) == 2 and str(CONFIG.get("DICIONARIO_DW_PADRAO", "")).strip():
            res_dw = buscar_no_dicionario_dw(projeto_dir, "", args[1], CONFIG)
        elif len(args) >= 3:
            res_dw = buscar_no_dicionario_dw(projeto_dir, args[1], " ".join(args[2:]), CONFIG)
        else:
            print('Uso: python ponte.py dw "dicionario_dw.xlsx" "termo1, termo2"')
            return 1
        copiar_clipboard(res_dw)
        print(res_dw)
        print("-> Tabelas candidatas do DW copiadas pro Ctrl+V!")
    elif cmd == "raiox":
        if len(args) < 2:
            print('Uso: python ponte.py raiox "planilha_ou_pasta"')
            return 1
        resumo = executar_raiox_dados(projeto_dir, args[1], CONFIG)
        copiar_clipboard(resumo)
        print(resumo)
        print("-> Metadados salvos em CATALOGO_FONTES.md e copiados pro Ctrl+V!")
    elif cmd == "lei":
        if len(args) < 3:
            print('Uso: python ponte.py lei "lei.pdf_ou_docx" "termo1, termo2"')
            return 1
        recorte = garimpar_documento_lei(projeto_dir, args[1], " ".join(args[2:]), CONFIG)
        copiar_clipboard(recorte)
        print(recorte)
        print("-> Recorte salvo em CATALOGO_FONTES.md e copiado pro Ctrl+V!")
    else:
        print(f"Comando desconhecido: {cmd}")
        print("Comandos: novo | watch | auto | dw <arq> <termos> | raiox <arq> | lei <arq> <termos> | trecho <fn> | undo | autoteste")
        return 1
    return 0


if __name__ == "__main__":
    rc = main()
    if not _rodando_no_spyder() and rc != 0:
        sys.exit(rc)
