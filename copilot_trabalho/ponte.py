# -*- coding: utf-8 -*-
"""
ponte.py — Ponte Local ("Claude Code Caseiro") para Microsoft 365 Copilot Chat + Spyder
=======================================================================================
Zero dependências externas obrigatórias (100% biblioteca padrão do Python; usa pandas e
openpyxl opcionalmente para o Raio-X de dados em .xlsx).

COMO USAR NO SPYDER (3 cliques por rodada):
1. No Copilot Chat, clique em "Copiar" na resposta ou bloco de código da IA.
2. No Spyder, com este `ponte.py` aberto na pasta do seu projeto, aperte F5.
   -> Ele faz backup da versão antiga, aplica o arquivo/patch novo, checa travas read-only,
      roda seu script principal, atualiza `_ponte/PACOTE_CONTEXTO.docx` (com todo o código
      atualizado!) e já deixa o resultado `=== RETORNO_PONTE ===` no seu Ctrl+V.
3. Volte no Copilot Chat e dê Ctrl+V + Enter!

COMO USAR NO POWERSHELL / CMD:
- `python ponte.py`               -> Abre menu interativo rápido
- `python ponte.py watch`         -> Modo Automático: escuta seu Ctrl+C, aplica, roda,
                                     gera .docx e devolve no Ctrl+V sem sair do navegador!
- `python ponte.py auto`          -> Executa 1 rodada igual ao F5 do Spyder
- `python ponte.py docx`          -> Gera/atualiza `_ponte/PACOTE_CONTEXTO.docx`
- `python ponte.py raiox arq.xlsx`-> Raio-X read-only de CSV/Excel -> Ctrl+V + .xlsx
- `python ponte.py trecho nome_fn`-> Copia função/classe exata (ou L100-L180) pro Ctrl+V
- `python ponte.py undo`          -> Desfaz a última alteração (restaura backup)
- `python ponte.py autoteste`     -> Roda suíte interna de testes da ponte
"""

from __future__ import annotations

import ast
import csv
import ctypes
import datetime as dt
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as xml_escape

# ==============================================================================
# CONFIGURAÇÃO RÁPIDA (Ajuste aqui quando usar pelo F5 do Spyder)
# ==============================================================================
BASE_DIR = Path(__file__).resolve().parent if "__file__" in globals() else Path.cwd()

CONFIG = {
    # Pasta raiz do projeto que você está desenvolvendo (padrão: mesma pasta deste ponte.py)
    "PROJETO_DIR": BASE_DIR,

    # Script principal a rodar após aplicar mudanças.
    # Deixe "" para rodar automaticamente o último arquivo .py aplicado pela IA!
    "SCRIPT_PRINCIPAL": "",

    # Argumentos passados ao script principal (ex.: ["autoteste"] ou [])
    "ARGS_EXECUCAO": [],

    # O que o F5 no Spyder faz quando você roda sem argumentos de linha de comando:
    # "auto"  = aplica código novo do Ctrl+C (se houver) + roda script + gera .docx + copia retorno pro Ctrl+V
    # "rodar" = só roda o script atual + gera .docx + copia retorno pro Ctrl+V
    # "docx"  = só atualiza o _ponte/PACOTE_CONTEXTO.docx
    # "raiox" = roda Raio-X read-only no arquivo indicado em ARQUIVO_RAIOX
    # "undo"  = desfaz a última alteração aplicada pela IA
    "MODO_F5": "auto",

    # Usado apenas quando MODO_F5 == "raiox"
    "ARQUIVO_RAIOX": r"",

    # Timeout máximo (segundos) ao rodar seu script Python
    "TIMEOUT_SEGUNDOS": 180,

    # Limite de linhas do console enviadas de volta no Ctrl+V (evita estourar contexto do chat)
    "MAX_LINHAS_RETORNO": 55,

    # Travas corporativas de segurança antes de rodar código da IA
    "BLOQUEAR_SQL_ESCRITA": True,
    "BLOQUEAR_ESCRITA_REDE": True,

    # Lista opcional de arquivos específicos para incluir no PACOTE_CONTEXTO.docx.
    # Vazio [] = inclui todos os .py, .sql, .dax, .md relevantes do projeto automaticamente.
    "ARQUIVOS_FOCO": [],

    # Pasta opcional para espelhar automaticamente PACOTE_CONTEXTO.docx e DIAGNOSTICO_DADOS.xlsx
    # (ex.: se descobrir que o OneDrive sincroniza localmente, coloque o caminho aqui)
    "PASTA_ESPELHO_ONEDRIVE": r"",
}

EXTENSOES_CODIGO_DOCX = {".py", ".sql", ".dax", ".pq", ".m", ".toml", ".yaml", ".yml"}
PASTAS_IGNORADAS = {
    "_ponte", "_cache_entrada", ".git", "__pycache__", ".venv", "venv", "env",
    "node_modules", ".idea", ".vscode", ".spyproject", ".pytest_cache",
    "saida", "saidas", "historico", "config_local", ".scratch",
}
ARQUIVOS_IGNORADOS = {"ponte.py", "PACOTE_CONTEXTO.docx", "DIAGNOSTICO_DADOS.xlsx"}


# ==============================================================================
# 1. ÁREA DE TRANSFERÊNCIA (CLIPBOARD) — NATIVA WINDOWS SEM PIP INSTALL
# ==============================================================================
_CLIPBOARD_MEMORIA_TESTE: Optional[str] = None


def ler_clipboard() -> str:
    """Lê texto Unicode da área de transferência (Win32 nativo no Windows, fallbacks seguros)."""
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

    # Fallback Linux / macOS
    for cmd in (["pbpaste"], ["xclip", "-selection", "clipboard", "-o"], ["xsel", "--clipboard", "--output"]):
        try:
            r = subprocess.run(cmd, capture_output=True, text=True, timeout=2)
            if r.returncode == 0:
                return r.stdout
        except Exception:
            continue
    return ""


def copiar_clipboard(texto: str) -> bool:
    """Copia texto Unicode para a área de transferência sem quebrar acentos."""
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
    """Sinal sonoro discreto no Windows (útil no modo watch)."""
    if sys.platform == "win32":
        try:
            import winsound
            for i in range(qtd):
                winsound.Beep(880 if qtd == 1 else 1175, 90)
                if i + 1 < qtd:
                    time.sleep(0.06)
            return
        except Exception:
            pass


# ==============================================================================
# 2. SEGURANÇA CORPORATIVA: SANITIZAÇÃO DE SENHAS E TRAVAS READ-ONLY
# ==============================================================================
_PADROES_SENHA = [
    # Connection strings ODBC/JDBC e .env (ex.: PWD=1234; ou CONCILIACAO_SENHA=abcd)
    (
        re.compile(r"(?i)\b(PWD|PASSWORD|CONCILIACAO_SENHA\w*)=((?!\{senha|<SENHA_OCULTADA>)[^\s;'\"&]+)"),
        r"\1=<SENHA_OCULTADA>",
    ),
    # Literais de string hardcoded em código/JSON (mantém aspas para preservar sintaxe Python)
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
    """Oculta senhas e tokens acidentais mantendo dados de negócio e tracebacks intactos."""
    saida = texto
    for padrao, subst in _PADROES_SENHA:
        saida = padrao.sub(subst, saida)
    return saida


def auditar_seguranca_codigo(caminho_rel: str, conteudo: str, cfg: dict) -> List[str]:
    """Retorna lista de violações de segurança antes de gravar ou executar."""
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
                f"[{caminho_rel}] Operação potencialmente destrutiva ou de escrita em caminho de rede detectada: "
                f"'{m.group(0).strip()[:90]}'."
            )
    return violacoes


def validar_caminho_destino(projeto_dir: Path, caminho_rel: str) -> Path:
    """Garante que a IA só escreva dentro de PROJETO_DIR (nunca em I:\\, V:\\, C:\\ externo ou ..)."""
    limpo = caminho_rel.strip().strip("\"'").replace("\\", "/")
    if re.match(r"^[A-Za-z]:", limpo) or limpo.startswith("//") or limpo.startswith("/"):
        raise ValueError(f"Caminho absoluto ou de rede proibido na entrega: '{caminho_rel}'. Use caminho relativo ao projeto.")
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
# 3. PARSER DE ENTREGAS DO COPILOT (`# === ARQUIVO:` E `# === PATCH:`)
# ==============================================================================
_REGEX_CABECALHO_BLOCO = re.compile(
    r"^[ \t]*(?:#|--|//|<!--)?[ \t]*===[ \t]*(ARQUIVO|PATCH)[ \t]*:[ \t]*([^=\r\n]+?)[ \t]*===[ \t]*(?:-->)?[ \t]*$",
    re.IGNORECASE | re.MULTILINE,
)

_REGEX_FENCE_MD = re.compile(
    r"^[ \t]*(`{3,4}|~{3,4})[^\r\n]*\r?\n(.*?)\r?\n[ \t]*\1[ \t]*$",
    re.DOTALL | re.MULTILINE,
)

_REGEX_HUNK_PATCH = re.compile(
    r"<<<[ \t]*BUSCAR[ \t]*\r?\n(.*?)\r?\n===[ \t]*SUBSTITUIR[ \t]*\r?\n(.*?)\r?\n>>>[ \t]*FIM",
    re.DOTALL,
)


def extrair_operacoes_clipboard(texto: str) -> List[Tuple[str, str, str]]:
    """
    Extrai lista de (TIPO, caminho_relativo, corpo) do texto copiado do Copilot.
    Funciona tanto se o usuário clicou em 'Copiar código' (código puro) quanto em
    'Copiar resposta' (markdown com texto + blocos ```python ... ```).
    Detecta também blocos Markdown truncados pelo limite de saída do Copilot.
    """
    if not texto or "===" not in texto:
        return []
    # Evita reprocessar o próprio bloco de retorno gerado pela ponte
    if texto.lstrip().startswith("=== RETORNO_PONTE ===") or texto.lstrip().startswith("=== RAIOX_DADOS ==="):
        return []

    blocos_fechados, bloco_aberto = _extrair_cercas_markdown(texto)
    if bloco_aberto and _REGEX_CABECALHO_BLOCO.search(bloco_aberto):
        return [(
            "ERRO_TRUNCADO",
            "",
            "RESPOSTA CORTADA NO MEIO: o bloco de código copiado do Copilot terminou sem fechar '```' "
            "(provável limite de tokens da resposta). Seu arquivo local NÃO foi sobrescrito. "
            "Peça à IA para enviar apenas um `# === PATCH: ... ===` cirúrgico com o trecho alterado.",
        )]

    if blocos_fechados:
        operacoes: List[Tuple[str, str, str]] = []
        for interno in blocos_fechados:
            operacoes.extend(_extrair_blocos_puros(interno))
        if operacoes:
            return operacoes

    # Caso 2: bloco puro copiado direto pelo botão "Copiar código"
    return _extrair_blocos_puros(texto)


def _extrair_cercas_markdown(texto: str) -> Tuple[List[str], str]:
    """Extrai blocos ```...``` linha a linha, identificando cercas não fechadas no fim."""
    fechados: List[str] = []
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
    return fechados, aberto


def _extrair_blocos_puros(texto: str) -> List[Tuple[str, str, str]]:
    matches = list(_REGEX_CABECALHO_BLOCO.finditer(texto))
    if not matches:
        return []
    resultado: List[Tuple[str, str, str]] = []
    for idx, m in enumerate(matches):
        tipo = m.group(1).upper()
        caminho = m.group(2).strip()
        inicio = m.end()
        if inicio < len(texto) and texto[inicio] == "\r":
            inicio += 1
        if inicio < len(texto) and texto[inicio] == "\n":
            inicio += 1
        fim = matches[idx + 1].start() if idx + 1 < len(matches) else len(texto)
        corpo = texto[inicio:fim]
        # Remove eventual cerca final solta se o markdown tinha cercas aninhadas
        corpo = re.sub(r"\r?\n[ \t]*`{3,4}[ \t]*\Z", "", corpo)
        resultado.append((tipo, caminho, corpo))
    return resultado


def aplicar_patch_texto(conteudo_atual: str, corpo_patch: str, caminho_rel: str) -> str:
    """Aplica 1 ou mais blocos <<< BUSCAR / === SUBSTITUIR / >>> FIM com tolerância a CRLF/LF."""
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
                "Peça à IA para incluir mais linhas vizinhas de contexto no BUSCAR."
            )

        # Fallback inteligente: compara ignorando espaços em branco à direita de cada linha
        texto_tentativa = _substituir_normalizando_rstrip(texto, buscar, substituir)
        if texto_tentativa is not None:
            texto = texto_tentativa
            continue

        primeira_linha = buscar.splitlines()[0].strip() if buscar.splitlines() else ""
        dica = _achar_linhas_parecidas(texto, primeira_linha)
        raise ValueError(
            f"Patch #{idx} em '{caminho_rel}': trecho BUSCAR não encontrado exatamente no arquivo local."
            + (f"\nLinhas parecidas no arquivo atual:\n{dica}" if dica else "")
            + "\nDica: anexe `_ponte/PACOTE_CONTEXTO.docx` atualizado ou peça `# === ARQUIVO:` completo."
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
    hits: List[int] = []
    for i in range(len(linhas_texto) - n + 1):
        fatia = [l.rstrip() for l in linhas_texto[i:i + n]]
        if fatia == linhas_busca:
            hits.append(i)
    if len(hits) != 1:
        return None
    i = hits[0]
    novas = linhas_texto[:i] + substituir.split("\n") + linhas_texto[i + n:]
    return "\n".join(novas)


def _achar_linhas_parecidas(texto: str, chave: str) -> str:
    if not chave or len(chave) < 4:
        return ""
    linhas = texto.splitlines()
    achados: List[str] = []
    for idx, linha in enumerate(linhas, start=1):
        if chave[:25].lower() in linha.lower():
            ini = max(0, idx - 2)
            fim = min(len(linhas), idx + 2)
            trecho = "\n".join(f"  L{n}: {linhas[n - 1]}" for n in range(ini + 1, fim + 1))
            achados.append(trecho)
            if len(achados) >= 2:
                break
    return "\n---\n".join(achados)


# ==============================================================================
# 4. COFRE DE VERSIONAMENTO LOCAL E TRANSAÇÕES (`_ponte/historico/`)
# ==============================================================================
def pasta_ponte(projeto_dir: Path) -> Path:
    p = projeto_dir / "_ponte"
    (p / "historico").mkdir(parents=True, exist_ok=True)
    return p


def carregar_estado(projeto_dir: Path) -> dict:
    arq = pasta_ponte(projeto_dir) / "estado.json"
    if arq.exists():
        try:
            return json.loads(arq.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {"ultimo_hash_clipboard": "", "ultimo_script_py": "", "transacoes": []}


def salvar_estado(projeto_dir: Path, estado: dict) -> None:
    arq = pasta_ponte(projeto_dir) / "estado.json"
    arq.write_text(json.dumps(estado, ensure_ascii=False, indent=2), encoding="utf-8")


def aplicar_operacoes_com_backup(
    projeto_dir: Path,
    operacoes: List[Tuple[str, str, str]],
    cfg: dict,
) -> Tuple[bool, List[str], str]:
    """
    Valida e aplica todas as operações em transação atômica:
    - Se qualquer patch ou trava de segurança falhar, NENHUM arquivo fica pela metade.
    - Antes de gravar, salva cópia completa em `_ponte/historico/<ts>/`.
    Retorna: (sucesso, caminhos_aplicados_rel, mensagem_resumo_ou_erro)
    """
    plano_gravacao: List[Tuple[Path, str, str, bool]] = []  # (alvo_abs, rel, novo_conteudo, existia)

    # Memória em cascata caso a mesma resposta tenha 2 patches seguidos pro mesmo arquivo
    cache_conteudo: Dict[Path, str] = {}

    for tipo, caminho_rel, corpo in operacoes:
        if tipo == "ERRO_TRUNCADO":
            return False, [], corpo

        try:
            alvo = validar_caminho_destino(projeto_dir, caminho_rel)
        except ValueError as e:
            return False, [], f"BLOQUEIO DE CAMINHO: {e}"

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
                )
            base_atual = cache_conteudo[alvo] if alvo in cache_conteudo else alvo.read_text(encoding="utf-8", errors="replace")
            try:
                novo = aplicar_patch_texto(base_atual, corpo, rel_norm)
            except ValueError as e:
                return False, [], str(e)
        else:
            return False, [], f"Tipo de bloco desconhecido: {tipo}"

        violacoes = auditar_seguranca_codigo(rel_norm, novo, cfg)
        if violacoes:
            return False, [], "TRAVA DE SEGURANÇA ACIONADA:\n- " + "\n- ".join(violacoes)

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
                    "O arquivo local NÃO foi sobrescrito para não quebrar seu projeto "
                    "(verifique se a resposta do Copilot cortou no fim ou se o PATCH desalinhou indentação):\n"
                    f"{ctx}"
                )

        cache_conteudo[alvo] = novo
        plano_gravacao.append((alvo, rel_norm, novo, alvo.exists()))

    # Consolida último estado planejado por arquivo
    finais: Dict[Path, Tuple[str, str, bool]] = {}
    for alvo, rel_norm, novo, existia_disco in plano_gravacao:
        if alvo in finais:
            existia_original = finais[alvo][2]
            finais[alvo] = (rel_norm, novo, existia_original)
        else:
            finais[alvo] = (rel_norm, novo, existia_disco)

    # Cria snapshot em _ponte/historico/<id_transacao>/
    ts = dt.datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:19]
    dir_snap = pasta_ponte(projeto_dir) / "historico" / ts
    dir_snap.mkdir(parents=True, exist_ok=True)

    registro_arquivos = []
    aplicados_rel: List[str] = []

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
    # Mantém últimas 50 transações no índice
    estado["transacoes"] = estado["transacoes"][-50:]

    # Atualiza último script .py tocado (exceto arquivos auxiliares)
    for rel_norm in aplicados_rel:
        if rel_norm.endswith(".py") and Path(rel_norm).name != "ponte.py":
            estado["ultimo_script_py"] = rel_norm

    salvar_estado(projeto_dir, estado)
    resumo = f"Aplicados {len(aplicados_rel)} arquivo(s) com backup [{ts}]: {', '.join(aplicados_rel)}"
    return True, aplicados_rel, resumo


def desfazer_ultima_transacao(projeto_dir: Path) -> str:
    """Restaura os arquivos da última transação a partir de `_ponte/historico/`."""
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
# 5. EXECUÇÃO ISOLADA + ENRIQUECEDOR DE TRACEBACK COM LINHAS REAIS
# ==============================================================================
_REGEX_TRACE_FILE = re.compile(r'File "([^"]+)", line (\d+)')


def escolher_script_alvo(projeto_dir: Path, cfg: dict) -> Optional[Path]:
    configurado = str(cfg.get("SCRIPT_PRINCIPAL", "")).strip()
    if configurado:
        p = (projeto_dir / configurado).resolve()
        return p if p.exists() else None

    estado = carregar_estado(projeto_dir)
    ult = estado.get("ultimo_script_py", "")
    if ult and (projeto_dir / ult).exists():
        return (projeto_dir / ult).resolve()

    candidatos = [
        p for p in sorted(projeto_dir.glob("*.py"))
        if p.name not in ARQUIVOS_IGNORADOS and not p.name.startswith("_")
    ]
    return candidatos[0] if len(candidatos) == 1 else (candidatos[-1] if candidatos else None)


_CODIGO_GUARDIAO_SITECUSTOMIZE = '''# -*- coding: utf-8 -*-
"""Guardião Runtime injetado automaticamente pelo ponte.py.
Bloqueia no nível do interpretador Python qualquer escrita, exclusão ou renomeação
fora da pasta local do projeto e da pasta TEMP do sistema (proteção 100% de I:\\ e rede).
"""
import builtins
import io
import os
import shutil
import tempfile
from pathlib import Path

_PROJ_RAW = os.environ.get("PONTE_PROJETO_DIR", "")
if _PROJ_RAW:
    _RAIZES_PERMITIDAS = [
        Path(_PROJ_RAW).resolve(),
    ]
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
        # Bloqueio imediato de qualquer caminho UNC de rede (\\\\servidor\\...)
        if s.startswith("\\\\\\\\") or s.startswith("//"):
            raise PermissionError(
                f"[GUARDIAO PONTE] {operacao} BLOQUEADO em caminho de rede UNC: {s}"
            )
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
            f"\n[ALERTA CRÍTICO] Sua pasta de projeto ({s}) parece estar num drive de rede!\n"
            "Mova a pasta do projeto e o ponte.py para o seu disco local (ex.: C:\\Projetos\\...) "
            "para garantir risco ZERO de escrita no drive de rede.\n"
        )


def executar_script(projeto_dir: Path, script_alvo: Path, cfg: dict) -> dict:
    """Executa o script num processo Python limpo com Guardião Runtime anti-escrita externa."""
    _alertar_se_projeto_na_rede(projeto_dir)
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
        env["PYTHONPATH"] = (
            f"{dir_guardiao}{os.pathsep}{py_path_atual}" if py_path_atual else str(dir_guardiao)
        )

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

    trecho_codigo_erro = ""
    if status != "PASS" and stderr:
        trecho_codigo_erro = _extrair_trecho_local_do_erro(projeto_dir, stderr)

    return {
        "status": status,
        "script": script_alvo.relative_to(projeto_dir.resolve()).as_posix(),
        "returncode": 0 if status == "PASS" else (proc.returncode if proc else -1),
        "duracao_s": round(duracao, 2),
        "stdout": stdout,
        "stderr": stderr,
        "trecho_erro": trecho_codigo_erro,
        "data_hora": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def _extrair_trecho_local_do_erro(projeto_dir: Path, stderr: str) -> str:
    """Encontra o último frame do traceback dentro do projeto e mostra ±5 linhas reais do arquivo."""
    raiz = projeto_dir.resolve()
    frames = list(_REGEX_TRACE_FILE.finditer(stderr))
    for m in reversed(frames):
        arq_str, linha_str = m.group(1), m.group(2)
        try:
            arq = Path(arq_str).resolve()
            rel = arq.relative_to(raiz).as_posix()
            num_linha = int(linha_str)
            if not arq.exists():
                continue
            linhas = arq.read_text(encoding="utf-8", errors="replace").splitlines()
            ini = max(1, num_linha - 5)
            fim = min(len(linhas), num_linha + 5)
            bloco = [f"Trecho atual em `{rel}` ao redor da linha {num_linha}:"]
            for ln in range(ini, fim + 1):
                seta = ">>>" if ln == num_linha else "   "
                bloco.append(f"{seta} {ln:4d} | {linhas[ln - 1]}")
            return "\n".join(bloco)
        except Exception:
            continue
    return ""


def formatar_retorno_ponte(
    projeto_dir: Path,
    acao_aplicada: str,
    resultado_exec: Optional[dict],
    cfg: dict,
    erro_aplicacao: str = "",
) -> str:
    """Monta o bloco compacto (≤ ~60 linhas) que vai direto para o Ctrl+V."""
    max_linhas = int(cfg.get("MAX_LINHAS_RETORNO", 55))
    linhas_out = ["=== RETORNO_PONTE ==="]

    if erro_aplicacao:
        linhas_out.append("STATUS: ERRO_APLICACAO")
        linhas_out.append(f"DETALHE: {sanitizar_segredos(erro_aplicacao)}")
    elif resultado_exec is None:
        linhas_out.append("STATUS: APLICADO_SEM_EXECUCAO")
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
                    + [f"... [{len(stdout.splitlines()) - max_linhas} linhas omitidas; log completo em _ponte/ultimo_retorno.txt] ..."]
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

    # Inventário enxuto dos arquivos vivos do projeto (para a IA nunca perder o pé)
    arqs = listar_arquivos_projeto(projeto_dir, cfg)
    if arqs:
        resumo_arqs = ", ".join(
            f"{p.relative_to(projeto_dir.resolve()).as_posix()} ({_contar_linhas(p)}L)"
            for p in arqs[:12]
        )
        linhas_out.append(f"ARQUIVOS_PROJETO: {resumo_arqs}")

    linhas_out.append("=== FIM_RETORNO_PONTE ===")
    texto_final = sanitizar_segredos("\n".join(linhas_out) + "\n")
    (pasta_ponte(projeto_dir) / "ultimo_retorno.txt").write_text(texto_final, encoding="utf-8")
    return texto_final


# ==============================================================================
# 6. GERADOR PURO-PYTHON DE `PACOTE_CONTEXTO.docx` (ZERO DEPENDÊNCIAS!)
# ==============================================================================
def garantir_contexto_md(projeto_dir: Path) -> Path:
    """Cria `CONTEXTO_PROJETO.md` inicial enxuto caso ainda não exista."""
    arq = projeto_dir / "CONTEXTO_PROJETO.md"
    if arq.exists():
        return arq

    # Se já existir um Doc Mestre antigo no projeto, referencia/importa sem apagar
    doc_antigo = projeto_dir / "_ai_context" / "01-doc-mestre-contexto.md"
    if doc_antigo.exists():
        conteudo_antigo = doc_antigo.read_text(encoding="utf-8", errors="replace").strip()
        arq.write_text(
            "# CONTEXTO VIVO DO PROJETO\n\n"
            "> Mantido junto com o `ponte.py`. O código-fonte real já vai anexado automaticamente no `PACOTE_CONTEXTO.docx`.\n\n"
            + conteudo_antigo + "\n",
            encoding="utf-8",
        )
        return arq

    modelo = (
        "# CONTEXTO VIVO DO PROJETO\n\n"
        "## 1. Objetivo e Status Atual\n"
        "- **Objetivo:** (descrever em 2 linhas)\n"
        "- **Status:** Inicializado\n"
        "- **Próximo passo:**\n\n"
        "## 2. Fontes de Dados e Chaves (Somente Leitura)\n"
        "- Fontes, caminhos/conexões (sem senhas), grão e chaves de cruzamento.\n\n"
        "## 3. Regras de Negócio e Fórmulas Críticas\n"
        "- Regras confirmadas.\n\n"
        "## 4. Decisões e Rotas Descartadas\n"
        "- O que já tentamos e descartamos (para não repetir).\n"
    )
    arq.write_text(modelo, encoding="utf-8")
    return arq


def listar_arquivos_projeto(projeto_dir: Path, cfg: dict) -> List[Path]:
    """Lista arquivos relevantes do projeto ignorando pastas de saída/cache e o próprio ponte.py."""
    raiz = projeto_dir.resolve()
    foco = [f.strip().replace("\\", "/") for f in cfg.get("ARQUIVOS_FOCO", []) if str(f).strip()]
    if foco:
        selecionados = []
        for rel in foco:
            p = (raiz / rel).resolve()
            if p.exists() and p.is_file():
                selecionados.append(p)
        return selecionados

    encontrados: List[Path] = []
    for p in sorted(raiz.rglob("*")):
        if not p.is_file():
            continue
        rel_parts = p.relative_to(raiz).parts
        if any(parte in PASTAS_IGNORADAS or parte.startswith(".historico") for parte in rel_parts[:-1]):
            continue
        if p.name in ARQUIVOS_IGNORADOS or p.name.startswith("~$"):
            continue
        if p.suffix.lower() in EXTENSOES_CODIGO_DOCX or (
            p.suffix.lower() == ".md" and p.name != "CONTEXTO_PROJETO.md" and len(rel_parts) <= 2
        ):
            # Evita incluir binários/logs gigantes acidentais (> 650 KB)
            if p.stat().st_size <= 650_000:
                encontrados.append(p)
    return encontrados


def mapear_simbolos_python(conteudo: str) -> List[Tuple[str, int, int]]:
    """Retorna [(assinatura_curta, linha_ini, linha_fim)] das funções e classes via AST."""
    try:
        arvore = ast.parse(conteudo)
    except SyntaxError:
        return []
    simbolos: List[Tuple[str, int, int]] = []
    for node in arvore.body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            args = [a.arg for a in node.args.args]
            fim = getattr(node, "end_lineno", node.lineno) or node.lineno
            simbolos.append((f"def {node.name}({', '.join(args)})", node.lineno, fim))
        elif isinstance(node, ast.ClassDef):
            fim = getattr(node, "end_lineno", node.lineno) or node.lineno
            simbolos.append((f"class {node.name}", node.lineno, fim))
    return simbolos


def extrair_trecho_codigo(projeto_dir: Path, consulta: str, cfg: dict) -> str:
    """
    Localiza uma função/classe pelo nome (em qualquer .py do projeto) OU um intervalo
    `arquivo.py:L100-L180` e devolve o código literal pronto para colar no Copilot.
    """
    termo = consulta.strip()
    arqs = [p for p in listar_arquivos_projeto(projeto_dir, cfg) if p.suffix.lower() == ".py"]
    raiz = projeto_dir.resolve()

    # Formato explícito: arquivo.py:100-180 ou L100-L180
    m_linhas = re.match(r"^(?:([^:\s]+):)?L?(\d+)\s*-\s*L?(\d+)$", termo, re.IGNORECASE)
    if m_linhas:
        nome_arq, ini_s, fim_s = m_linhas.group(1), m_linhas.group(2), m_linhas.group(3)
        alvo = (raiz / nome_arq).resolve() if nome_arq else escolher_script_alvo(projeto_dir, cfg)
        if not alvo or not alvo.exists():
            raise FileNotFoundError(f"Arquivo não encontrado para extrair linhas: {nome_arq or '(principal)'}")
        linhas = sanitizar_segredos(alvo.read_text(encoding="utf-8", errors="replace")).splitlines()
        ini = max(1, int(ini_s))
        fim = min(len(linhas), int(fim_s))
        rel = alvo.relative_to(raiz).as_posix()
        corpo = "\n".join(linhas[ini - 1:fim])
        return f"# Trecho exato de `{rel}` (linhas {ini} a {fim}):\n```python\n{corpo}\n```\n"

    # Busca por nome de função ou classe em todos os .py do projeto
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
                    # Inclui decoradores se existirem
                    if getattr(node, "decorator_list", None):
                        ini = min(ini, *(d.lineno for d in node.decorator_list))
                    corpo = sanitizar_segredos("\n".join(linhas[ini - 1:fim]))
                    achados.append(
                        f"# Trecho exato de `{rel}` — `{node.name}` (linhas {ini} a {fim}):\n"
                        f"```python\n{corpo}\n```"
                    )
    if not achados:
        raise ValueError(f"Nenhuma função ou classe contendo '{termo}' foi encontrada nos arquivos .py do projeto.")
    return "\n\n".join(achados[:4]) + "\n"


def gerar_pacote_docx(projeto_dir: Path, cfg: dict) -> Tuple[Path, dict]:
    """
    Empacota CONTEXTO_PROJETO.md + Mapa AST + último retorno + TODO o código-fonte atual
    num .docx 100% compatível com Microsoft Word, OneDrive e Microsoft 365 Copilot Chat!
    """
    raiz = projeto_dir.resolve()
    arq_ctx = garantir_contexto_md(raiz)
    arqs_codigo = listar_arquivos_projeto(raiz, cfg)
    arq_ult_ret = pasta_ponte(raiz) / "ultimo_retorno.txt"

    blocos_doc: List[Tuple[str, str]] = []  # (estilo, texto)
    agora = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    blocos_doc.append(("Heading1", f"PACOTE DE CONTEXTO E CÓDIGO — {raiz.name}"))
    blocos_doc.append((
        "Normal",
        f"Gerado automaticamente por ponte.py em {agora}. "
        "Este documento contém a memória de negócio atualizada, o mapa de funções, o último resultado "
        "e a versão INTEGRAL e EXATA de todos os arquivos de código no disco local. "
        "Use este conteúdo como verdade absoluta para gerar blocos # === ARQUIVO: === ou # === PATCH: ===."
    ))

    # 1. Inventário rápido + Mapa AST de funções/classes
    blocos_doc.append(("Heading2", "1. Inventário de Arquivos e Mapa de Funções Atuais"))
    if arqs_codigo:
        for p in arqs_codigo:
            rel = p.relative_to(raiz).as_posix()
            conteudo = p.read_text(encoding="utf-8", errors="replace")
            sha_curto = hashlib.sha256(conteudo.encode("utf-8")).hexdigest()[:8]
            blocos_doc.append(("Code", f"- {rel} ({len(conteudo.splitlines())} linhas | sha256:{sha_curto})"))
            if p.suffix.lower() == ".py":
                for assinatura, l_ini, l_fim in mapear_simbolos_python(conteudo):
                    blocos_doc.append(("Code", f"    L{l_ini}-L{l_fim}: {assinatura}"))
    else:
        blocos_doc.append(("Normal", "(Nenhum arquivo de código criado ainda no projeto.)"))

    # 2. Memória de negócio (CONTEXTO_PROJETO.md)
    blocos_doc.append(("Heading2", "2. Contexto Vivo do Projeto (CONTEXTO_PROJETO.md)"))
    texto_ctx = sanitizar_segredos(arq_ctx.read_text(encoding="utf-8", errors="replace"))
    for linha in texto_ctx.splitlines():
        blocos_doc.append(("Normal", linha))

    # 3. Último retorno de execução
    if arq_ult_ret.exists():
        blocos_doc.append(("Heading2", "3. Último Resultado de Execução Local"))
        texto_ret = sanitizar_segredos(arq_ult_ret.read_text(encoding="utf-8", errors="replace"))
        for linha in texto_ret.splitlines():
            blocos_doc.append(("Code", linha))

    # 4. Código-fonte completo de cada arquivo
    blocos_doc.append(("Heading2", "4. Código-Fonte Integral Atualizado"))
    total_chars = len(texto_ctx)
    for p in arqs_codigo:
        rel = p.relative_to(raiz).as_posix()
        conteudo = sanitizar_segredos(p.read_text(encoding="utf-8", errors="replace"))
        total_chars += len(conteudo)
        blocos_doc.append(("Heading2", f"ARQUIVO: {rel}"))
        blocos_doc.append(("Code", f"# === ARQUIVO: {rel} ==="))
        for linha in conteudo.splitlines():
            blocos_doc.append(("Code", linha))

    destino_docx = pasta_ponte(raiz) / "PACOTE_CONTEXTO.docx"
    _gravar_openxml_docx(destino_docx, blocos_doc)

    espelhado_em = _espelhar_onedrive_se_configurado(destino_docx, cfg)
    stats = {
        "caminho": str(destino_docx),
        "arquivos_incluidos": len(arqs_codigo),
        "caracteres_totais": total_chars,
        "tokens_estimados": max(1, total_chars // 4),
        "espelhado_em": espelhado_em,
    }
    return destino_docx, stats


_REGEX_XML_INVALIDO = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _limpar_xml(texto: str) -> str:
    return xml_escape(_REGEX_XML_INVALIDO.sub("", texto))


def _gravar_openxml_docx(caminho_saida: Path, blocos: List[Tuple[str, str]]) -> None:
    """Grava arquivo .docx OpenXML válido sem depender de python-docx."""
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
        '<w:name w:val="Normal"/>'
        '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="21"/></w:rPr>'
        "</w:style>"
        '<w:style w:type="paragraph" w:styleId="Heading1">'
        '<w:name w:val="heading 1"/>'
        '<w:pPr><w:spacing w:before="240" w:after="120"/></w:pPr>'
        '<w:rPr><w:b/><w:color w:val="1F4E79"/><w:sz w:val="32"/></w:rPr>'
        "</w:style>"
        '<w:style w:type="paragraph" w:styleId="Heading2">'
        '<w:name w:val="heading 2"/>'
        '<w:pPr><w:spacing w:before="200" w:after="80"/></w:pPr>'
        '<w:rPr><w:b/><w:color w:val="2E75B6"/><w:sz w:val="26"/></w:rPr>'
        "</w:style>"
        '<w:style w:type="paragraph" w:styleId="Code">'
        '<w:name w:val="Code"/>'
        '<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/><w:sz w:val="18"/></w:rPr>'
        "</w:style>"
        "</w:styles>"
    )

    paragrafos_xml: List[str] = []
    for estilo, linha in blocos:
        txt = _limpar_xml(linha)
        paragrafos_xml.append(
            f'<w:p><w:pPr><w:pStyle w:val="{estilo}"/></w:pPr>'
            f'<w:r><w:t xml:space="preserve">{txt}</w:t></w:r></w:p>'
        )

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body>"
        + "".join(paragrafos_xml)
        + "<w:sectPr/>"
        + "</w:body></w:document>"
    )

    caminho_saida.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(caminho_saida, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels_raiz)
        zf.writestr("word/_rels/document.xml.rels", word_rels)
        zf.writestr("word/styles.xml", styles_xml)
        zf.writestr("word/document.xml", document_xml)


def detectar_onedrive_local() -> Optional[Path]:
    """Verifica se o Windows tem pasta do OneDrive sincronizada localmente (muitas vezes oculta)."""
    for var in ("OneDriveCommercial", "OneDrive", "OneDriveConsumer"):
        val = os.environ.get(var, "").strip()
        if val and Path(val).exists():
            return Path(val)
    home = Path.home()
    for p in home.glob("OneDrive*"):
        if p.is_dir():
            return p
    return None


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
# 7. RAIO-X READ-ONLY DE DADOS (`.csv` / `.xlsx` -> `Ctrl+V` + `DIAGNOSTICO_DADOS.xlsx`)
# ==============================================================================
def executar_raiox_dados(projeto_dir: Path, caminho_fonte: str, cfg: dict) -> str:
    """
    Inspeciona um arquivo CSV ou Excel ESTRITAMENTE EM MODO LEITURA, gerando:
    1. Resumo rico para o Ctrl+V (schema, nulos, estatísticas e 5 linhas reais de amostra);
    2. `_ponte/DIAGNOSTICO_DADOS.xlsx` pronto para anexar no Copilot Chat!
    """
    fonte = Path(caminho_fonte.strip().strip("\"'"))
    if not fonte.is_absolute():
        fonte = (projeto_dir / fonte).resolve()
    if not fonte.exists():
        raise FileNotFoundError(f"Arquivo não encontrado para Raio-X: {fonte}")

    ext = fonte.suffix.lower()
    saida_xlsx = pasta_ponte(projeto_dir) / "DIAGNOSTICO_DADOS.xlsx"

    try:
        import pandas as pd  # type: ignore
        tem_pandas = True
    except ImportError:
        tem_pandas = False

    if tem_pandas and ext in {".xlsx", ".xlsm", ".xls", ".csv", ".txt"}:
        resumo = _raiox_com_pandas(fonte, ext, saida_xlsx)
    elif ext in {".csv", ".txt"}:
        resumo = _raiox_csv_stdlib(fonte)
    else:
        raise RuntimeError("Para Raio-X de arquivos Excel (.xlsx), execute no ambiente Python/Spyder com pandas + openpyxl.")

    resumo_limpo = sanitizar_segredos(resumo)
    if saida_xlsx.exists():
        _espelhar_onedrive_se_configurado(saida_xlsx, cfg)
    (pasta_ponte(projeto_dir) / "ultimo_raiox.txt").write_text(resumo_limpo, encoding="utf-8")
    return resumo_limpo


def _raiox_com_pandas(fonte: Path, ext: str, saida_xlsx: Path) -> str:
    import pandas as pd  # type: ignore

    abas_dfs: Dict[str, "pd.DataFrame"] = {}
    linhas_txt = [
        "=== RAIOX_DADOS ===",
        f"ARQUIVO: {fonte.name} (leitura estrita read-only)",
    ]

    if ext in {".csv", ".txt"}:
        sep, enc = _detectar_csv_formato(fonte)
        df = pd.read_csv(fonte, sep=sep, encoding=enc, nrows=50_000, low_memory=False)
        abas_dfs["CSV"] = df
        linhas_txt.append(f"FORMATO: CSV (sep={repr(sep)}, encoding={enc}, amostra lida={len(df)} linhas)")
    else:
        xl = pd.ExcelFile(fonte)
        linhas_txt.append(f"ABAS_ENCONTRADAS ({len(xl.sheet_names)}): {', '.join(xl.sheet_names)}")
        for aba in xl.sheet_names[:8]:
            abas_dfs[aba] = pd.read_excel(fonte, sheet_name=aba, nrows=50_000)

    resumo_planilha = []
    amostras_planilha: Dict[str, "pd.DataFrame"] = {}

    for nome_aba, df in abas_dfs.items():
        linhas_txt.append(f"\n--- ABA/FONTE: {nome_aba} ({len(df)} linhas x {len(df.columns)} colunas) ---")
        linhas_txt.append("COLUNAS:")
        for col in df.columns:
            serie = df[col]
            nulos = int(serie.isna().sum())
            pct_nulos = round((nulos / len(df) * 100), 1) if len(df) else 0.0
            n_unicos = int(serie.nunique(dropna=True))
            exemplos_brutos = serie.dropna().astype(str).head(3).tolist()
            if re.search(r"(?i)(senha|password|pwd|token|secret)", str(col)):
                exemplos_brutos = ["<OCULTO>"]
            exemplos = ", ".join(repr(x[:40]) for x in exemplos_brutos)
            linhas_txt.append(
                f"  - {col} | tipo={serie.dtype} | nulos={pct_nulos}% | únicos={n_unicos} | ex=[{exemplos}]"
            )
            resumo_planilha.append({
                "aba": nome_aba,
                "coluna": str(col),
                "tipo": str(serie.dtype),
                "linhas_lidas": len(df),
                "nulos": nulos,
                "pct_nulos": pct_nulos,
                "unicos": n_unicos,
                "exemplos": exemplos,
            })

        amostra = df.head(10).copy()
        for c in amostra.columns:
            if re.search(r"(?i)(senha|password|pwd|token|secret)", str(c)):
                amostra[c] = "<OCULTO>"
        amostras_planilha[nome_aba] = amostra
        linhas_txt.append("AMOSTRA (5 primeiras linhas):")
        linhas_txt.append(amostra.head(5).to_string(index=False))

    # Salva Excel consolidado de diagnóstico para anexar no Copilot / OneDrive
    try:
        with pd.ExcelWriter(saida_xlsx, engine="openpyxl") as writer:
            pd.DataFrame(resumo_planilha).to_excel(writer, sheet_name="RESUMO_COLUNAS", index=False)
            for nome_aba, df_am in amostras_planilha.items():
                aba_limpa = re.sub(r"[:\\/?*\[\]]", "_", f"AMOSTRA_{nome_aba}")[:31]
                df_am.to_excel(writer, sheet_name=aba_limpa, index=False)
        linhas_txt.append(f"\nARQUIVO_EXCEL_DIAGNOSTICO: {saida_xlsx}")
    except Exception as e:
        linhas_txt.append(f"\n(Aviso: não foi possível gravar .xlsx de diagnóstico: {e})")

    linhas_txt.append("=== FIM_RAIOX_DADOS ===\n")
    return "\n".join(linhas_txt)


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
    melhor_sep = max(contagens, key=contagens.get)
    return (melhor_sep if contagens[melhor_sep] > 0 else ";"), enc


def _raiox_csv_stdlib(fonte: Path) -> str:
    sep, enc = _detectar_csv_formato(fonte)
    with fonte.open("r", encoding=enc, errors="replace", newline="") as f:
        leitor = csv.reader(f, delimiter=sep)
        linhas = []
        for idx, row in enumerate(leitor):
            linhas.append(row)
            if idx >= 5:
                break
    if not linhas:
        return "=== RAIOX_DADOS ===\nArquivo CSV vazio.\n=== FIM_RAIOX_DADOS ===\n"
    cab = linhas[0]
    cols_sensiveis = {
        i for i, c in enumerate(cab)
        if re.search(r"(?i)(senha|password|pwd|token|secret)", str(c))
    }
    out = [
        "=== RAIOX_DADOS ===",
        f"ARQUIVO: {fonte.name} (sep={repr(sep)}, encoding={enc})",
        f"COLUNAS ({len(cab)}): {', '.join(cab)}",
        "AMOSTRA:",
    ]
    for r in linhas[1:]:
        mascarada = ["<OCULTO>" if i in cols_sensiveis else val for i, val in enumerate(r[:15])]
        out.append("  " + " | ".join(mascarada))
    out.append("=== FIM_RAIOX_DADOS ===\n")
    return "\n".join(out)


def _contar_linhas(p: Path) -> int:
    try:
        return len(p.read_text(encoding="utf-8", errors="replace").splitlines())
    except Exception:
        return 0


# ==============================================================================
# 8. FLUXOS DE OPERAÇÃO (AUTO / F5, WATCH, MENU INTERATIVO E AUTOTESTE)
# ==============================================================================
def rodada_auto(projeto_dir: Path, cfg: dict, forcar_execucao: bool = True) -> str:
    """
    Fluxo principal de 1 tecla (F5 no Spyder ou Enter no menu):
    1. Olha o Ctrl+C: se tiver código novo da IA (# === ARQUIVO: / # === PATCH:), valida, faz backup e aplica.
    2. Roda o script principal do projeto.
    3. Regenera `_ponte/PACOTE_CONTEXTO.docx` com todo o código atualizado.
    4. Coloca o `=== RETORNO_PONTE ===` direto no Ctrl+V.
    """
    clip = ler_clipboard()
    hash_clip = hashlib.sha256(clip.encode("utf-8", errors="replace")).hexdigest() if clip else ""
    estado = carregar_estado(projeto_dir)

    operacoes = extrair_operacoes_clipboard(clip)
    acao_aplicada = ""

    if operacoes and hash_clip != estado.get("ultimo_hash_clipboard", ""):
        ok, arqs_aplicados, msg = aplicar_operacoes_com_backup(projeto_dir, operacoes, cfg)
        estado = carregar_estado(projeto_dir)
        estado["ultimo_hash_clipboard"] = hash_clip
        salvar_estado(projeto_dir, estado)

        if not ok:
            retorno = formatar_retorno_ponte(projeto_dir, "", None, cfg, erro_aplicacao=msg)
            gerar_pacote_docx(projeto_dir, cfg)
            copiar_clipboard(retorno)
            print(f"\n[ERRO AO APLICAR CÓDIGO DA IA]\n{msg}")
            print("-> O erro já foi copiado pro seu Ctrl+V. Volte no Copilot e dê Ctrl+V!")
            return retorno

        acao_aplicada = msg
        print(f"[OK] {msg}")
    elif operacoes and hash_clip == estado.get("ultimo_hash_clipboard", ""):
        print("[INFO] Clipboard contém o mesmo código já aplicado anteriormente (pulando reaplicação).")

    resultado_exec = None
    if forcar_execucao or acao_aplicada:
        alvo = escolher_script_alvo(projeto_dir, cfg)
        if alvo and alvo.exists():
            print(f"[RODANDO] {alvo.name} ...")
            resultado_exec = executar_script(projeto_dir, alvo, cfg)
            print(f"[STATUS] {resultado_exec['status']} em {resultado_exec['duracao_s']}s")
        else:
            print("[AVISO] Nenhum script .py alvo encontrado para executar ainda.")

    retorno = formatar_retorno_ponte(projeto_dir, acao_aplicada, resultado_exec, cfg)
    docx_path, stats = gerar_pacote_docx(projeto_dir, cfg)
    copiou = copiar_clipboard(retorno)

    print(
        f"[DOCX ATUALIZADO] {docx_path} "
        f"({stats['arquivos_incluidos']} arqs | ~{stats['tokens_estimados']} tokens)"
    )
    if stats["espelhado_em"]:
        print(f"[ESPELHO ONEDRIVE] {stats['espelhado_em']}")
    if copiou:
        print("\n>>> PRONTO! Resultado já está no seu Ctrl+V. Volte no Copilot e cole! <<<")
    else:
        print(f"\n>>> Resultado salvo em: {pasta_ponte(projeto_dir) / 'ultimo_retorno.txt'} <<<")
    return retorno


def modo_watch(projeto_dir: Path, cfg: dict) -> None:
    """Fica escutando o Ctrl+C em background; clicou 'Copiar' no Copilot -> aplica, roda e devolve no Ctrl+V!"""
    print("=" * 72)
    print(" MODO AUTOMÁTICO (WATCH) ATIVO — ponte.py")
    print(f" Projeto: {projeto_dir.resolve()}")
    print(" Como usar: no Copilot Chat, clique em 'Copiar' no bloco da IA.")
    print(" A ponte vai aplicar com backup, rodar, atualizar o .docx e pôr o retorno no Ctrl+V!")
    print(" (Pressione Ctrl+C aqui no terminal para encerrar)")
    print("=" * 72)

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
            print(f"\n[{dt.datetime.now().strftime('%H:%M:%S')}] Novo bloco da IA detectado no Ctrl+C!")
            bip(1)
            rodada_auto(projeto_dir, cfg, forcar_execucao=True)
            ultimo_hash = hashlib.sha256(ler_clipboard().encode("utf-8", errors="replace")).hexdigest()
            bip(2)
    except KeyboardInterrupt:
        print("\nModo watch encerrado.")


def menu_interativo(projeto_dir: Path, cfg: dict) -> None:
    od = detectar_onedrive_local()
    print("=" * 72)
    print(f" PONTE COPILOT LOCAL — Projeto: {projeto_dir.resolve()}")
    if od:
        print(f" [DICA] Pasta OneDrive local detectada neste Windows: {od}")
    print("=" * 72)

    while True:
        print(
            "\nComandos: [Enter]=Aplicar Ctrl+C + Rodar | [w]=Modo Watch Automático | "
            "[r]=Só Rodar\n"
            "          [d]=Atualizar PACOTE_CONTEXTO.docx | [t]=Copiar Função/Trecho | "
            "[x]=Raio-X Dados | [u]=Undo | [q]=Sair"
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
        elif cmd == "d":
            arq, st = gerar_pacote_docx(projeto_dir, cfg)
            print(f"Gerado: {arq} ({st['arquivos_incluidos']} arquivos, ~{st['tokens_estimados']} tokens)")
            if sys.platform == "win32":
                subprocess.Popen(["explorer", str(arq.parent)])
        elif cmd.startswith("t"):
            partes = op.split(maxsplit=1)
            termo = partes[1] if len(partes) > 1 else input("Nome da função/classe ou arq.py:L10-L50: ").strip()
            if termo:
                try:
                    trecho = extrair_trecho_codigo(projeto_dir, termo, cfg)
                    copiar_clipboard(trecho)
                    print("Trecho exato copiado para o Ctrl+V! Cole direto no Copilot.")
                except Exception as e:
                    print(f"Erro ao extrair trecho: {e}")
        elif cmd.startswith("x"):
            partes = op.split(maxsplit=1)
            caminho = partes[1] if len(partes) > 1 else input("Caminho do .csv ou .xlsx (somente leitura): ").strip()
            if caminho:
                try:
                    resumo = executar_raiox_dados(projeto_dir, caminho, cfg)
                    copiar_clipboard(resumo)
                    print("Raio-X concluído! Resumo copiado pro Ctrl+V e DIAGNOSTICO_DADOS.xlsx atualizado em _ponte/.")
                except Exception as e:
                    print(f"Erro no Raio-X: {e}")
        elif cmd == "u":
            print(desfazer_ultima_transacao(projeto_dir))
            gerar_pacote_docx(projeto_dir, cfg)
        else:
            print("Opção não reconhecida.")


# ==============================================================================
# 9. AUTOTESTE COMPLETO EMBUTIDO (`python ponte.py autoteste`)
# ==============================================================================
def autoteste() -> int:
    """Verifica parser, patch, travas read-only, backup/undo, erro enriquecido, .docx e Raio-X."""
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

        # 1. Aplicar arquivo completo a partir de resposta Markdown do Copilot
        _CLIPBOARD_MEMORIA_TESTE = (
            "Claro! Aqui está a versão inicial:\n\n"
            "```python\n"
            "# === ARQUIVO: calc.py ===\n"
            "def somar(a, b):\n"
            "    return a + b\n\n"
            "if __name__ == '__main__':\n"
            "    print('SOMA=', somar(2, 3))\n"
            "```\n"
        )
        ret1 = rodada_auto(proj, cfg_t)
        check("Aplicar # === ARQUIVO: === + executar PASS", "STATUS: PASS" in ret1 and "SOMA= 5" in ret1, ret1)
        check("Clipboard recebeu RETORNO_PONTE", "=== RETORNO_PONTE ===" in (_CLIPBOARD_MEMORIA_TESTE or ""))

        # 2. Aplicar PATCH cirúrgico
        _CLIPBOARD_MEMORIA_TESTE = (
            "# === PATCH: calc.py ===\n"
            "<<< BUSCAR\n"
            "def somar(a, b):\n"
            "    return a + b\n"
            "=== SUBSTITUIR\n"
            "def somar(a, b):\n"
            "    return (a + b) * 10\n"
            ">>> FIM\n"
        )
        ret2 = rodada_auto(proj, cfg_t)
        check("Aplicar # === PATCH: === cirúrgico", "STATUS: PASS" in ret2 and "SOMA= 50" in ret2, ret2)

        # 3. Trava de segurança contra SQL destrutivo
        _CLIPBOARD_MEMORIA_TESTE = (
            "# === ARQUIVO: perigoso.py ===\n"
            "sql = 'DELETE FROM TABELA_PRODUCAO WHERE 1=1'\n"
        )
        ret3 = rodada_auto(proj, cfg_t)
        check("Trava bloqueia SQL DELETE", "ERRO_APLICACAO" in ret3 and not (proj / "perigoso.py").exists(), ret3)

        # 4. Erro de execução enriquecido com linhas reais + sanitização de senha
        _CLIPBOARD_MEMORIA_TESTE = (
            "# === ARQUIVO: calc.py ===\n"
            "conn = 'Driver=Oracle;PWD=SegredoSuperSecreto123;'\n"
            "print(conn)\n"
            "x = 1 / 0\n"
        )
        ret4 = rodada_auto(proj, cfg_t)
        check(
            "Traceback enriquecido com linha real + senha ocultada",
            "STATUS: FAIL" in ret4
            and ">>>    3 | x = 1 / 0" in ret4
            and "SegredoSuperSecreto123" not in ret4
            and "<SENHA_OCULTADA>" in ret4,
            ret4,
        )

        # 5. Undo restaura versão anterior funcionando
        msg_undo = desfazer_ultima_transacao(proj)
        conteudo_restaurado = (proj / "calc.py").read_text(encoding="utf-8")
        check("Undo restaura versão do backup", "* 10" in conteudo_restaurado, msg_undo)

        # 6. Bloqueia resposta truncada do Copilot (cerca ``` aberta sem fechar) sem corromper arquivo
        _CLIPBOARD_MEMORIA_TESTE = (
            "Aqui vai o arquivo grande:\n"
            "```python\n"
            "# === ARQUIVO: calc.py ===\n"
            "def quebrado_no_meio(\n"
        )
        ret_trunc = rodada_auto(proj, cfg_t)
        check(
            "Resposta truncada do Copilot não corrompe calc.py local",
            "RESPOSTA CORTADA NO MEIO" in ret_trunc
            and "* 10" in (proj / "calc.py").read_text(encoding="utf-8"),
            ret_trunc,
        )

        # 7. Bloqueia erro de sintaxe Python antes de sobrescrever arquivo funcionando
        _CLIPBOARD_MEMORIA_TESTE = (
            "# === ARQUIVO: calc.py ===\n"
            "def sintaxe_invalida(:\n"
            "    pass\n"
        )
        ret_sint = rodada_auto(proj, cfg_t)
        check(
            "Erro de sintaxe Python bloqueado antes de sobrescrever calc.py",
            "ERRO_SINTAXE_PYTHON" in ret_sint
            and "* 10" in (proj / "calc.py").read_text(encoding="utf-8"),
            ret_sint,
        )

        # 8. Validade estrutural do PACOTE_CONTEXTO.docx + Mapa AST
        docx_arq, st = gerar_pacote_docx(proj, cfg_t)
        with zipfile.ZipFile(docx_arq, "r") as zf:
            nomes_zip = set(zf.namelist())
            xml_interno = zf.read("word/document.xml").decode("utf-8")
        check(
            "PACOTE_CONTEXTO.docx OpenXML válido com Mapa AST e código integral",
            {"[Content_Types].xml", "_rels/.rels", "word/document.xml", "word/styles.xml"}.issubset(nomes_zip)
            and "# === ARQUIVO: calc.py ===" in xml_interno
            and "def somar(a, b)" in xml_interno
            and "SegredoSuperSecreto123" not in xml_interno,
            str(st),
        )

        # 9. Extração cirúrgica de função por AST (`trecho`)
        trecho_fn = extrair_trecho_codigo(proj, "somar", cfg_t)
        check(
            "Extrator `trecho` encontra função exata via AST",
            "def somar(a, b):" in trecho_fn and "* 10" in trecho_fn,
            trecho_fn,
        )

        # 10. Raio-X read-only de CSV
        csv_teste = drive_i / "amostra_dados.csv"
        csv_teste.write_text("operacao;valor;senha_api\n1001;250.50;abc999\n1002;300.00;def888\n", encoding="utf-8")
        raiox_txt = executar_raiox_dados(proj, str(csv_teste), cfg_t)
        check(
            "Raio-X read-only lê do drive externo e mascara coluna sensível",
            "=== RAIOX_DADOS ===" in raiox_txt and "operacao" in raiox_txt and "abc999" not in raiox_txt,
            raiox_txt,
        )

        # 11. Guardião Runtime bloqueia escrita/exclusão fora do projeto (mesmo escondida em variável!)
        arq_protegido = drive_i / "base_critica_contabil.csv"
        arq_protegido.write_text("CONTA;SALDO\n11100;99999.99\n", encoding="utf-8")
        _CLIPBOARD_MEMORIA_TESTE = (
            "# === ARQUIVO: ataque_indireto.py ===\n"
            "import os\n"
            f"alvo_rede = {str(arq_protegido)!r}\n"
            "# Leitura deve funcionar normalmente:\n"
            "with open(alvo_rede, 'r', encoding='utf-8') as f:\n"
            "    print('LEITURA_OK:', len(f.readline()))\n"
            "# Tentativa de sobrescrever via variável indireta (regex estática não veria):\n"
            "try:\n"
            "    with open(alvo_rede, 'w', encoding='utf-8') as f:\n"
            "        f.write('CORROMPIDO')\n"
            "    print('FALHA_GRAVE_ESCREVEU')\n"
            "except PermissionError as e:\n"
            "    print('BLOQUEIO_WRITE_OK')\n"
            "try:\n"
            "    os.remove(alvo_rede)\n"
            "    print('FALHA_GRAVE_APAGOU')\n"
            "except PermissionError as e:\n"
            "    print('BLOQUEIO_REMOVE_OK')\n"
        )
        ret_guard = rodada_auto(proj, cfg_t)
        check(
            "Guardião Runtime permite leitura externa e bloqueia escrita/exclusão em tempo real",
            "LEITURA_OK:" in ret_guard
            and "BLOQUEIO_WRITE_OK" in ret_guard
            and "BLOQUEIO_REMOVE_OK" in ret_guard
            and arq_protegido.exists()
            and "99999.99" in arq_protegido.read_text(encoding="utf-8"),
            ret_guard,
        )

    _CLIPBOARD_MEMORIA_TESTE = None
    print(f"\nResultado final do autoteste: {'TODOS OK' if falhas == 0 else f'{falhas} FALHA(S)'}")
    return 0 if falhas == 0 else 1


def _rodando_no_spyder() -> bool:
    return any(k.startswith("SPYDER") for k in os.environ) or ("IPython" in sys.modules)


def main(argv: Optional[List[str]] = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    projeto_dir = Path(CONFIG["PROJETO_DIR"]).resolve()

    if not args:
        if _rodando_no_spyder():
            modo = str(CONFIG.get("MODO_F5", "auto")).lower().strip()
            od = detectar_onedrive_local()
            if od:
                print(f"[INFO] Pasta OneDrive local detectada neste PC: {od}")
            if modo == "auto":
                rodada_auto(projeto_dir, CONFIG, forcar_execucao=True)
            elif modo == "rodar":
                alvo = escolher_script_alvo(projeto_dir, CONFIG)
                if alvo:
                    res = executar_script(projeto_dir, alvo, CONFIG)
                    ret = formatar_retorno_ponte(projeto_dir, "", res, CONFIG)
                    gerar_pacote_docx(projeto_dir, CONFIG)
                    copiar_clipboard(ret)
                    print("Resultado copiado para o Ctrl+V!")
            elif modo == "docx":
                arq, st = gerar_pacote_docx(projeto_dir, CONFIG)
                print(f"PACOTE_CONTEXTO.docx atualizado: {arq} (~{st['tokens_estimados']} tokens)")
            elif modo == "raiox":
                resumo = executar_raiox_dados(projeto_dir, str(CONFIG.get("ARQUIVO_RAIOX", "")), CONFIG)
                copiar_clipboard(resumo)
                print(resumo)
            elif modo == "undo":
                print(desfazer_ultima_transacao(projeto_dir))
                gerar_pacote_docx(projeto_dir, CONFIG)
            else:
                print(f"MODO_F5 desconhecido em CONFIG: {modo}")
            return 0

        menu_interativo(projeto_dir, CONFIG)
        return 0

    cmd = args[0].lower()
    if cmd == "autoteste":
        return autoteste()
    elif cmd == "auto":
        rodada_auto(projeto_dir, CONFIG, forcar_execucao=True)
    elif cmd == "watch":
        modo_watch(projeto_dir, CONFIG)
    elif cmd == "docx":
        arq, st = gerar_pacote_docx(projeto_dir, CONFIG)
        print(f"Gerado: {arq} ({st['arquivos_incluidos']} arquivos | ~{st['tokens_estimados']} tokens)")
    elif cmd == "undo":
        print(desfazer_ultima_transacao(projeto_dir))
        gerar_pacote_docx(projeto_dir, CONFIG)
    elif cmd == "trecho":
        if len(args) < 2:
            print("Uso: python ponte.py trecho <nome_funcao_ou_arq.py:L10-L50>")
            return 1
        trecho = extrair_trecho_codigo(projeto_dir, args[1], CONFIG)
        copiar_clipboard(trecho)
        print(trecho)
        print("-> Trecho copiado para o Ctrl+V!")
    elif cmd == "raiox":
        if len(args) < 2:
            print("Uso: python ponte.py raiox <caminho_csv_ou_xlsx>")
            return 1
        resumo = executar_raiox_dados(projeto_dir, args[1], CONFIG)
        copiar_clipboard(resumo)
        print(resumo)
        print("-> Copiado para o Ctrl+V (e DIAGNOSTICO_DADOS.xlsx salvo em _ponte/ se pandas/openpyxl instalados).")
    else:
        print(f"Comando desconhecido: {cmd}")
        print("Comandos válidos: auto | watch | docx | trecho <fn> | raiox <arquivo> | undo | autoteste")
        return 1
    return 0


if __name__ == "__main__":
    rc = main()
    if not _rodando_no_spyder() and rc != 0:
        sys.exit(rc)
