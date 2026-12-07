# ======================== INÍCIO DA PARTE 1 DE 3 ========================
from __future__ import annotations

import ast
import base64
import colorsys
from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager, suppress
import ctypes
from dataclasses import dataclass
from datetime import datetime
from functools import lru_cache
import hashlib
import hmac
import importlib.util
import inspect
import json
import math
import multiprocessing
import os
import re
import runpy
import secrets
import shutil
import sqlite3
import ssl
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import traceback
import unicodedata
import urllib.error
import urllib.parse
import urllib.request

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except ImportError:
    DND_FILES = None
    TkinterDnD = None
    HAS_DND = False


# ==============================================================================
# CONFIGURAÇÕES, PASTAS, GITHUB, DIMENSÕES 1:1 E TEMAS VISUAIS
# ==============================================================================

def obter_pasta_modulos() -> str:
    """Retorna o caminho da pasta MODULOS dentro da pasta Documentos do usuário."""
    if sys.platform.startswith("win"):
        with suppress(Exception):
            buf = ctypes.create_unicode_buffer(1024)
            # CSIDL_PERSONAL (0x0005) obtém a pasta Documentos real do Windows (mesmo redirecionada/OneDrive)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 0x0005, None, 0, buf) == 0 and buf.value:
                return os.path.join(buf.value, "MODULOS")
    return os.path.join(os.path.expanduser("~"), "Documents", "MODULOS")


APP_VERSAO = "6.3"
PASTA_MODULOS = obter_pasta_modulos()
ARQUIVO_CONFIG = os.path.join(PASTA_MODULOS, "_central_config.json")
ARQUIVO_DB_LOCAL = os.path.join(PASTA_MODULOS, "_central_usuarios_cache.db")
ARQUIVO_SESSAO_USUARIO = os.path.join(PASTA_MODULOS, "_usuario_ativo.json")

# Caminhos padronizados dentro do repositório GitHub
GITHUB_BRANCH_PADRAO = "main"
GITHUB_MANIFESTO_CAMINHO = "manifesto.json"
GITHUB_PASTA_MODULOS = "modulos"
GITHUB_PASTA_CENTRAL = "central"
GITHUB_DB_USUARIOS = "banco/_central_usuarios.db"
GITHUB_TIMEOUT_SEG = 12
INTERVALO_VERIFICACAO_REDE_MS = 60000  # 60 segundos

# Compatibilidade opcional com banco SQLite em pasta de rede local
REDE_DB_NOME = "_central_usuarios.db"

# Dimensões travadas dos quadrados 1:1 com cantos quadrados (TILE_RADIUS = 0)
TILE_SIZE = 192
TILE_GAP = 14
TILE_RADIUS = 0
MAX_COLS_GRADE = 12
SIDEBAR_WIDTH = 228
TABBAR_HEIGHT = 42
CACHE_AST_VERSAO = 1

TEMAS = {
    "escuro": {
        "bg_app": "#1B1F27",
        "bg_tabbar": "#14171E",
        "bg_tab_inactive": "#1C212B",
        "bg_tab_hover": "#252C39",
        "bg_tab_active": "#2B3445",
        "tab_border": "#2A3140",
        "tab_border_active": "#475569",
        "tab_text": "#94A3B8",
        "tab_text_active": "#FFFFFF",
        "bg_sidebar": "#222731",
        "bg_sidebar_hover": "#2C3342",
        "bg_sidebar_active": "#354055",
        "bg_sidebar_pill": "#2D3546",
        "bg_sidebar_pill_active": "#2563EB",
        "sidebar_text": "#CBD5E1",
        "sidebar_text_active": "#FFFFFF",
        "sidebar_muted": "#7C879C",
        "sidebar_divider": "#2F3646",
        "bg_surface": "#222731",
        "bg_card_hover": "#2A3140",
        "bg_subtle": "#29303D",
        "bg_subtle_hover": "#353E4F",
        "bg_input": "#262C38",
        "bg_footer": "#161920",
        "border": "#2F3646",
        "border_strong": "#3E4759",
        "text_primary": "#F8FAFC",
        "text_secondary": "#CBD5E1",
        "text_muted": "#8B97AD",
        "text_placeholder": "#7C879C",
        "accent": "#2563EB",
        "accent_hover": "#1D4ED8",
        "import_btn": "#22C55E",
        "import_btn_hover": "#16A34A",
        "star_active": "#FBBF24",
        "star_inactive": "#94A3B8",
        "danger": "#DC2626",
        "danger_bg": "#450A0A",
        "danger_fg": "#FCA5A5",
        "success": "#22C55E",
        "success_bg": "#052E16",
        "success_fg": "#86EFAC",
        "running": "#38BDF8",
        "running_bg": "#0C4A6E",
        "running_fg": "#BAE6FD",
        "info": "#0EA5E9",
        "info_bg": "#082F49",
        "info_fg": "#7DD3FC",
        "warn_bg": "#451A03",
        "warn_fg": "#FDE68A",
        "warn_border": "#D97706",
        "badge_mix": 0.72,
        "scroll_thumb": "#3B4457",
        "scroll_arrow": "#94A3B8",
        "add_card_bg": "#232833",
        "add_card_hover": "#2B3240",
        "add_card_dash": "#4B5568",
    },
    "claro": {
        "bg_app": "#F1F4F9",
        "bg_tabbar": "#E2E8F0",
        "bg_tab_inactive": "#EAEFF5",
        "bg_tab_hover": "#DCE4EE",
        "bg_tab_active": "#FFFFFF",
        "tab_border": "#CBD5E1",
        "tab_border_active": "#94A3B8",
        "tab_text": "#475569",
        "tab_text_active": "#0F172A",
        "bg_sidebar": "#1E2430",
        "bg_sidebar_hover": "#2B3344",
        "bg_sidebar_active": "#2563EB",
        "bg_sidebar_pill": "#2D3546",
        "bg_sidebar_pill_active": "#1D4ED8",
        "sidebar_text": "#CBD5E1",
        "sidebar_text_active": "#FFFFFF",
        "sidebar_muted": "#8B97AD",
        "sidebar_divider": "#2F3748",
        "bg_surface": "#FFFFFF",
        "bg_card_hover": "#F8FAFC",
        "bg_subtle": "#E9EEF5",
        "bg_subtle_hover": "#DCE4EE",
        "bg_input": "#FFFFFF",
        "bg_footer": "#E5EBF3",
        "border": "#DCE3EE",
        "border_strong": "#CBD5E1",
        "text_primary": "#0F172A",
        "text_secondary": "#475569",
        "text_muted": "#64748B",
        "text_placeholder": "#94A3B8",
        "accent": "#2563EB",
        "accent_hover": "#1D4ED8",
        "import_btn": "#16A34A",
        "import_btn_hover": "#15803D",
        "star_active": "#F59E0B",
        "star_inactive": "#CBD5E1",
        "danger": "#DC2626",
        "danger_bg": "#FEE2E2",
        "danger_fg": "#991B1B",
        "success": "#16A34A",
        "success_bg": "#DCFCE7",
        "success_fg": "#166534",
        "running": "#0284C7",
        "running_bg": "#DBEAFE",
        "running_fg": "#1D4ED8",
        "info": "#0284C7",
        "info_bg": "#E0F2FE",
        "info_fg": "#075985",
        "warn_bg": "#FEF3C7",
        "warn_fg": "#92400E",
        "warn_border": "#F59E0B",
        "badge_mix": 0.88,
        "scroll_thumb": "#CBD5E1",
        "scroll_arrow": "#475569",
        "add_card_bg": "#E9EEF5",
        "add_card_hover": "#DFE7F1",
        "add_card_dash": "#94A3B8",
    },
}

CORES_PADRAO = (
    "#1D74D8",  # Azul vibrante
    "#28A745",  # Verde esmeralda
    "#0FA3B1",  # Turquesa/Ciano
    "#4B56C0",  # Índigo
    "#C85A17",  # Terracota
    "#7C3AED",  # Violeta
)

RE_DND_FILES = re.compile(r"\{([^}]+)\}|([^\s]+)")
RE_HEX_COR = re.compile(r"^#[0-9a-fA-F]{6}$")
RE_NOME_INTERNO = re.compile(r"[^a-zA-Z0-9_]")
RE_SENHA_4_DIGITOS = re.compile(r"^\d{4}$")

REGRAS_ICONES = (
    (("cap", "ligante", "asfalto"), "🛢️"),
    (("extra", "cp", "ensaio"), "🧪"),
    (("kit", "pasta", "organiza"), "🗂️"),
    (("pdf", "relat", "nota"), "📄"),
    (("whatsapp", "monitor", "balan", "caminh"), "🚛"),
    (("planilha", "excel", "xlsx", "vazio"), "📊"),
)

ORDENACOES = (
    ("ordem", "Ordem"),
    ("az", "A–Z"),
    ("recentes", "Recentes"),
)
ORDENACOES_MAPA = dict(ORDENACOES)
ORDENACOES_CHAVES = tuple(k for k, _ in ORDENACOES)

TITULOS_SECAO = {
    "todos": "Todas as Ferramentas",
    "favoritos": "Favoritos",
    "abertos": "Em Execução",
    "integrados": "Integradas",
    "externos": "Janela Separada",
    "erros": "Com Erro",
}

TEMPLATE_NOVO_MODULO = '''import os
import tkinter as tk
from tkinter import ttk, messagebox

# Metadados lidos automaticamente pela Central
MODULO_INFO = {
    "nome": "Nova Ferramenta",
    "descricao": "Descreva em poucas palavras o que este módulo faz.",
    "cor": "#1D74D8",
    "icone": "🛠️",
    "ordem": 99,
}


def iniciar(root, voltar_menu_callback=None):
    """Ponto de entrada chamado pela Central para abrir dentro da mesma janela."""
    root.title(MODULO_INFO["nome"])
    root.geometry("820x540")
    root.configure(bg="#F1F5F9")

    usuario_ativo = os.environ.get("CENTRAL_USUARIO_NOME", "").strip() or "Visitante (não logado)"

    header = tk.Frame(root, bg="#0F172A", height=42)
    header.pack(fill="x")

    if voltar_menu_callback:
        tk.Button(
            header,
            text="← Menu Principal",
            bg="#1E293B",
            fg="#FFFFFF",
            font=("Segoe UI", 8, "bold"),
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=voltar_menu_callback,
        ).pack(side="left", padx=8, pady=6)

    tk.Label(
        header,
        text=MODULO_INFO["nome"].upper(),
        bg="#0F172A",
        fg="#FFFFFF",
        font=("Segoe UI", 11, "bold"),
        pady=8,
    ).pack()

    corpo = ttk.Frame(root, padding=20)
    corpo.pack(fill="both", expand=True)

    ttk.Label(
        corpo,
        text=f"Módulo carregado dinamicamente! Usuário: {usuario_ativo}",
        font=("Segoe UI", 11, "bold"),
    ).pack(pady=20)

    ttk.Button(
        corpo,
        text="Testar Ação",
        command=lambda: messagebox.showinfo("OK", f"Executado por: {usuario_ativo}"),
    ).pack()


if __name__ == "__main__":
    janela = tk.Tk()
    iniciar(janela)
    janela.mainloop()
'''


# ==============================================================================
# MODELO DE DADOS, SESSÃO DO USUÁRIO, CONFIGURAÇÃO E UTILITÁRIOS VISUAIS
# ==============================================================================

@dataclass(slots=True)
class ModuloInfo:
    caminho: str
    arquivo: str
    nome: str
    nome_norm: str
    descricao: str
    cor: str
    icone: str
    ordem: float
    integrado: bool
    erro_sintaxe: str | None
    busca_norm: str


@dataclass(slots=True)
class UsuarioInfo:
    id: int
    nome_completo: str
    cargo: str  # "comum" | "adm"
    ativo: bool = True
    criado_em: str = ""

    @property
    def eh_adm(self) -> bool:
        return self.cargo.lower() == "adm" and self.ativo


@dataclass(slots=True)
class AbaModulo:
    tab_id: str
    modulo: ModuloInfo
    host: ModuloTabHost
    nome_interno: str
    cwd: str
    titulo: str


@dataclass(slots=True)
class ModuloCatalogoItem:
    arquivo: str
    nome: str
    descricao: str
    icone: str
    cor: str
    sha256: str
    tamanho: int
    atualizado_em: str
    publicado_por: str
    status: str  # "disponivel" | "atualizacao" | "atualizado"


@dataclass(slots=True)
class ResumoAtualizacaoRede:
    conectado: bool
    mensagem: str
    central_disponivel: bool = False
    central_versao_rede: str = ""
    central_arquivo_rede: str = ""
    central_notas: str = ""
    catalogo: list[ModuloCatalogoItem] | None = None
    manifesto_atualizado_em: str = ""
    publicado_por: str = ""
    db_usuarios_sha256: str = ""

    @property
    def modulos_novos(self) -> list[ModuloCatalogoItem]:
        return [m for m in (self.catalogo or ()) if m.status == "disponivel"]

    @property
    def modulos_atualizados(self) -> list[ModuloCatalogoItem]:
        return [m for m in (self.catalogo or ()) if m.status == "atualizacao"]

    @property
    def total_novos(self) -> int:
        return len(self.modulos_novos)

    @property
    def total_atualizacoes(self) -> int:
        return len(self.modulos_atualizados)

    @property
    def total_modulos_pendentes(self) -> int:
        return self.total_novos + self.total_atualizacoes

    @property
    def tem_novidades(self) -> bool:
        return self.central_disponivel or self.total_atualizacoes > 0 or self.total_novos > 0


_CONFIG_LOCK = threading.Lock()
_CACHE_LOCK = threading.Lock()
_CONFIG_MEMORIA: dict | None = None
_CACHE_MODULOS: dict[str, tuple[int, int, ModuloInfo]] = {}
_CACHE_DISCO_CARREGADO = False


def publicar_sessao_usuario_ambiente(usuario: UsuarioInfo | None):
    """
    Expõe o usuário logado via variáveis de ambiente e arquivo JSON leve
    para que todos os módulos (integrados ou externos) gravem o nome completo
    nos registros de documentos.
    """
    if usuario is not None:
        os.environ["CENTRAL_USUARIO_ID"] = str(usuario.id)
        os.environ["CENTRAL_USUARIO_NOME"] = usuario.nome_completo
        os.environ["CENTRAL_USUARIO_CARGO"] = usuario.cargo
        dados = {
            "id": usuario.id,
            "nome_completo": usuario.nome_completo,
            "cargo": usuario.cargo,
            "atualizado_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
    else:
        os.environ["CENTRAL_USUARIO_ID"] = ""
        os.environ["CENTRAL_USUARIO_NOME"] = ""
        os.environ["CENTRAL_USUARIO_CARGO"] = "visitante"
        dados = {
            "id": None,
            "nome_completo": "",
            "cargo": "visitante",
            "atualizado_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

    with suppress(Exception):
        os.makedirs(PASTA_MODULOS, exist_ok=True)
        tmp_path = f"{ARQUIVO_SESSAO_USUARIO}.{os.getpid()}.tmp"
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, separators=(",", ":"))
        os.replace(tmp_path, ARQUIVO_SESSAO_USUARIO)


def obter_usuario_logado_central() -> dict:
    """Utilitário público que módulos podem chamar ou consultar."""
    return {
        "id": os.environ.get("CENTRAL_USUARIO_ID", ""),
        "nome_completo": os.environ.get("CENTRAL_USUARIO_NOME", ""),
        "cargo": os.environ.get("CENTRAL_USUARIO_CARGO", "visitante"),
    }


def _clonar_config(cfg: dict) -> dict:
    return {
        "tema": cfg["tema"],
        "escuro_nos_modulos": cfg["escuro_nos_modulos"],
        "modo_visualizacao": cfg["modo_visualizacao"],
        "ordenacao": cfg["ordenacao"],
        "favoritos": list(cfg["favoritos"]),
        "recentes": list(cfg["recentes"]),
        "github_repo": cfg.get("github_repo", ""),
        "github_branch": cfg.get("github_branch", GITHUB_BRANCH_PADRAO),
        "github_token": cfg.get("github_token", ""),
        "pasta_rede": cfg.get("pasta_rede", ""),
        "ultimo_usuario": cfg.get("ultimo_usuario", ""),
        "cache_ast_v": cfg.get("cache_ast_v", CACHE_AST_VERSAO),
        "cache_ast": cfg.get("cache_ast", {}),
    }


def carregar_config_central(forcar_disco: bool = False) -> dict:
    """Carrega preferências persistidas com cache em memória para evitar I/O repetido."""
    global _CONFIG_MEMORIA
    with _CONFIG_LOCK:
        if _CONFIG_MEMORIA is not None and not forcar_disco:
            return _clonar_config(_CONFIG_MEMORIA)

        padrao = {
            "tema": "escuro",
            "escuro_nos_modulos": True,
            "modo_visualizacao": "grade",
            "ordenacao": "ordem",
            "favoritos": [],
            "recentes": [],
            "github_repo": "",
            "github_branch": GITHUB_BRANCH_PADRAO,
            "github_token": "",
            "pasta_rede": "",
            "ultimo_usuario": "",
            "cache_ast_v": CACHE_AST_VERSAO,
            "cache_ast": {},
        }
        if os.path.isfile(ARQUIVO_CONFIG):
            with suppress(Exception):
                with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                    dados = json.load(f)
                if isinstance(dados, dict):
                    if dados.get("tema") in TEMAS:
                        padrao["tema"] = dados["tema"]
                    if isinstance(dados.get("escuro_nos_modulos"), bool):
                        padrao["escuro_nos_modulos"] = dados["escuro_nos_modulos"]
                    if dados.get("modo_visualizacao") in ("grade", "lista"):
                        padrao["modo_visualizacao"] = dados["modo_visualizacao"]
                    if dados.get("ordenacao") in ORDENACOES_MAPA:
                        padrao["ordenacao"] = dados["ordenacao"]
                    if isinstance(dados.get("favoritos"), list):
                        padrao["favoritos"] = [str(x) for x in dados["favoritos"] if isinstance(x, str)]
                    if isinstance(dados.get("recentes"), list):
                        padrao["recentes"] = [str(x) for x in dados["recentes"] if isinstance(x, str)][:30]
                    if isinstance(dados.get("github_repo"), str):
                        padrao["github_repo"] = dados["github_repo"].strip()
                    if isinstance(dados.get("github_branch"), str) and dados["github_branch"].strip():
                        padrao["github_branch"] = dados["github_branch"].strip()
                    if isinstance(dados.get("github_token"), str):
                        padrao["github_token"] = dados["github_token"].strip()
                    if isinstance(dados.get("pasta_rede"), str):
                        padrao["pasta_rede"] = dados["pasta_rede"].strip()
                    if isinstance(dados.get("ultimo_usuario"), str):
                        padrao["ultimo_usuario"] = dados["ultimo_usuario"].strip()
                    if dados.get("cache_ast_v") == CACHE_AST_VERSAO and isinstance(dados.get("cache_ast"), dict):
                        padrao["cache_ast"] = dados["cache_ast"]
        _CONFIG_MEMORIA = padrao
        return _clonar_config(padrao)


def salvar_config_central(cfg: dict, preservar_cache_ast: bool = True):
    """Persiste preferências com escrita atômica e JSON compacto."""
    global _CONFIG_MEMORIA
    with _CONFIG_LOCK, suppress(Exception):
        os.makedirs(PASTA_MODULOS, exist_ok=True)
        dados = dict(cfg)
        if preservar_cache_ast and "cache_ast" not in dados:
            dados["cache_ast_v"] = CACHE_AST_VERSAO
            dados["cache_ast"] = _exportar_cache_ast_dict()
        _CONFIG_MEMORIA = {
            "tema": dados.get("tema", "escuro"),
            "escuro_nos_modulos": bool(dados.get("escuro_nos_modulos", True)),
            "modo_visualizacao": dados.get("modo_visualizacao", "grade"),
            "ordenacao": dados.get("ordenacao", "ordem"),
            "favoritos": list(dados.get("favoritos", ())),
            "recentes": list(dados.get("recentes", ()))[:30],
            "github_repo": str(dados.get("github_repo", "")).strip(),
            "github_branch": str(dados.get("github_branch", GITHUB_BRANCH_PADRAO)).strip() or GITHUB_BRANCH_PADRAO,
            "github_token": str(dados.get("github_token", "")).strip(),
            "pasta_rede": str(dados.get("pasta_rede", "")).strip(),
            "ultimo_usuario": str(dados.get("ultimo_usuario", "")).strip(),
            "cache_ast_v": dados.get("cache_ast_v", CACHE_AST_VERSAO),
            "cache_ast": dados.get("cache_ast", {}),
        }
        tmp_path = f"{ARQUIVO_CONFIG}.{os.getpid()}.tmp"
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(_CONFIG_MEMORIA, f, ensure_ascii=False, separators=(",", ":"))
        os.replace(tmp_path, ARQUIVO_CONFIG)


def _exportar_cache_ast_dict() -> dict:
    with _CACHE_LOCK:
        return {
            info.arquivo: [
                mtime_ns,
                tamanho,
                info.nome,
                info.descricao,
                info.cor,
                info.icone,
                info.ordem,
                info.integrado,
                info.erro_sintaxe,
            ]
            for mtime_ns, tamanho, info in _CACHE_MODULOS.values()
        }


def _hidratar_cache_ast_do_disco(cache_ast: dict | None = None):
    global _CACHE_DISCO_CARREGADO
    if _CACHE_DISCO_CARREGADO:
        return
    _CACHE_DISCO_CARREGADO = True
    dados_cache = cache_ast if isinstance(cache_ast, dict) else carregar_config_central().get("cache_ast", {})
    if not isinstance(dados_cache, dict):
        return
    with _CACHE_LOCK:
        for arquivo, item in dados_cache.items():
            if not isinstance(arquivo, str) or not isinstance(item, list) or len(item) != 9:
                continue
            mtime_ns, tamanho, nome, descricao, cor, icone, ordem, integrado, erro_sintaxe = item
            if not isinstance(mtime_ns, int) or not isinstance(tamanho, int):
                continue
            caminho = os.path.join(PASTA_MODULOS, arquivo)
            if caminho in _CACHE_MODULOS:
                continue
            nome_s = str(nome)
            desc_s = str(descricao)
            _CACHE_MODULOS[caminho] = (
                mtime_ns,
                tamanho,
                ModuloInfo(
                    caminho=caminho,
                    arquivo=arquivo,
                    nome=nome_s,
                    nome_norm=normalizar_texto(nome_s),
                    descricao=desc_s,
                    cor=str(cor),
                    icone=str(icone),
                    ordem=float(ordem) if isinstance(ordem, (int, float)) else 999.0,
                    integrado=bool(integrado),
                    erro_sintaxe=str(erro_sintaxe) if erro_sintaxe is not None else None,
                    busca_norm=normalizar_texto(f"{nome_s} {desc_s} {arquivo}"),
                ),
            )


def invalidar_cache_modulo(caminho: str | None = None):
    global _CACHE_DISCO_CARREGADO
    with _CACHE_LOCK:
        if caminho is None:
            _CACHE_MODULOS.clear()
            _CACHE_DISCO_CARREGADO = False
        else:
            _CACHE_MODULOS.pop(caminho, None)


@lru_cache(maxsize=512)
def normalizar_texto(texto: str) -> str:
    if texto.isascii():
        return texto.lower()
    decomp = unicodedata.normalize("NFKD", texto)
    return "".join(ch for ch in decomp if not unicodedata.combining(ch)).lower()


def normalizar_nome_usuario(nome: str) -> str:
    limpo = " ".join(nome.strip().split())
    return normalizar_texto(limpo)


def normalizar_repo_github(texto: str) -> str:
    """Aceita 'usuario/repo' ou URL completa 'https://github.com/usuario/repo'."""
    s = (texto or "").strip().rstrip("/")
    if not s:
        return ""
    s = re.sub(r"^https?://(www\.)?github\.com/", "", s, flags=re.IGNORECASE)
    if s.lower().endswith(".git"):
        s = s[:-4]
    partes = [p for p in s.split("/") if p]
    if len(partes) >= 2:
        return f"{partes[0]}/{partes[1]}"
    return s


def calcular_sha256_arquivo(caminho: str) -> str:
    h = hashlib.sha256()
    with open(caminho, "rb") as f:
        while True:
            bloco = f.read(65536)
            if not bloco:
                break
            h.update(bloco)
    return h.hexdigest()


def calcular_sha256_bytes(dados: bytes) -> str:
    return hashlib.sha256(dados).hexdigest()


def comparar_versoes(v1: str, v2: str) -> int:
    """Retorna 1 se v1 > v2, -1 se v1 < v2, 0 se iguais."""
    def _partes(v: str) -> tuple[int, ...]:
        nums = [int(x) for x in re.findall(r"\d+", str(v or ""))]
        return tuple(nums) if nums else (0,)

    p1, p2 = _partes(v1), _partes(v2)
    tam = max(len(p1), len(p2))
    p1 = p1 + (0,) * (tam - len(p1))
    p2 = p2 + (0,) * (tam - len(p2))
    return (p1 > p2) - (p1 < p2)


def truncar_texto(texto: str, limite: int) -> str:
    limpo = " ".join(texto.split())
    if len(limpo) <= limite:
        return limpo
    return f"{limpo[: max(1, limite - 1)].rstrip()}…"


def validar_cor_hex(cor: object, fallback: str) -> str:
    if isinstance(cor, str):
        cor = cor.strip()
        if RE_HEX_COR.match(cor):
            return cor.upper()
    return fallback


@lru_cache(maxsize=256)
def misturar_cor(hex_cor: str, hex_alvo: str, fator: float) -> str:
    """Mistura hex_cor em direção a hex_alvo (fator entre 0.0 e 1.0)."""
    c1 = int(hex_cor[1:3], 16), int(hex_cor[3:5], 16), int(hex_cor[5:7], 16)
    c2 = int(hex_alvo[1:3], 16), int(hex_alvo[3:5], 16), int(hex_alvo[5:7], 16)
    r = round(c1[0] + (c2[0] - c1[0]) * fator)
    g = round(c1[1] + (c2[1] - c1[1]) * fator)
    b = round(c1[2] + (c2[2] - c1[2]) * fator)
    return f"#{r:02X}{g:02X}{b:02X}"


def _hex_para_rgb(hex_cor: str) -> tuple[int, int, int]:
    return int(hex_cor[1:3], 16), int(hex_cor[3:5], 16), int(hex_cor[5:7], 16)


def _misturar_rgb(c1: tuple[int, int, int], c2: tuple[int, int, int], t: float) -> bytes:
    return bytes((
        max(0, min(255, round(c1[0] + (c2[0] - c1[0]) * t))),
        max(0, min(255, round(c1[1] + (c2[1] - c1[1]) * t))),
        max(0, min(255, round(c1[2] + (c2[2] - c1[2]) * t))),
    ))


@lru_cache(maxsize=128)
def gerar_ppm_card_gradiente(
    largura: int,
    altura: int,
    raio: int,
    cor_topo: str,
    cor_base: str,
    cor_borda: str,
    bg_externo: str,
    esp_borda: int = 1,
) -> bytes:
    """Gera em memória uma imagem PPM P6 de um card 1:1 com gradiente vertical suave."""
    c_top = _hex_para_rgb(cor_topo)
    c_bot = _hex_para_rgb(cor_base)
    c_brd = _hex_para_rgb(cor_borda)
    c_ext = _hex_para_rgb(bg_externo)

    b_brd = bytes(c_brd)
    linhas: list[bytes] = []
    denom_y = max(1, altura - 1)

    if raio <= 0:
        miolo_w = max(0, largura - 2 * esp_borda)
        for y in range(altura):
            if y < esp_borda or y >= altura - esp_borda:
                linhas.append(b_brd * largura)
            else:
                t_y = y / denom_y
                b_lin = bytes((
                    round(c_top[0] + (c_bot[0] - c_top[0]) * t_y),
                    round(c_top[1] + (c_bot[1] - c_top[1]) * t_y),
                    round(c_top[2] + (c_bot[2] - c_top[2]) * t_y),
                ))
                linhas.append(b_brd * esp_borda + b_lin * miolo_w + b_brd * esp_borda)
        header = f"P6\n{largura} {altura}\n255\n".encode("ascii")
        return header + b"".join(linhas)

    r = max(2, min(raio, largura // 2 - 2, altura // 2 - 2))
    r_in = max(0.0, r - esp_borda)
    miolo_w = max(0, largura - 2 * r)

    for y in range(altura):
        t_y = y / denom_y
        c_lin = (
            round(c_top[0] + (c_bot[0] - c_top[0]) * t_y),
            round(c_top[1] + (c_bot[1] - c_top[1]) * t_y),
            round(c_top[2] + (c_bot[2] - c_top[2]) * t_y),
        )
        b_lin = bytes(c_lin)

        if r <= y < altura - r:
            linhas.append(b_brd * esp_borda + b_lin * (largura - 2 * esp_borda) + b_brd * esp_borda)
        else:
            cy = (r - 0.5) if y < r else (altura - r - 0.5)
            dy = cy - y
            esq = bytearray()
            for x in range(r):
                dx = (r - 0.5) - x
                dist = math.hypot(dx, dy)
                if dist >= r:
                    esq.extend(c_ext)
                elif dist >= r - 1.0:
                    esq.extend(_misturar_rgb(c_brd, c_ext, dist - (r - 1.0)))
                elif dist >= r_in:
                    esq.extend(c_brd)
                elif dist >= r_in - 1.0:
                    esq.extend(_misturar_rgb(c_lin, c_brd, dist - (r_in - 1.0)))
                else:
                    esq.extend(c_lin)

            dir_arr = bytearray()
            for x in range(r - 1, -1, -1):
                idx = x * 3
                dir_arr.extend(esq[idx: idx + 3])

            if y < esp_borda or y >= altura - esp_borda:
                meio = b_brd * miolo_w
            else:
                meio = b_lin * miolo_w
            linhas.append(bytes(esq) + meio + bytes(dir_arr))

    header = f"P6\n{largura} {altura}\n255\n".encode("ascii")
    return header + b"".join(linhas)


def desenhar_retangulo_arredondado(
    canvas: tk.Canvas,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    raio: float = 10,
    **kwargs,
) -> int:
    """Desenha um retângulo quadrado (raio <= 0) ou com cantos arredondados em um tk.Canvas."""
    if raio <= 0:
        return canvas.create_rectangle(x1, y1, x2, y2, **kwargs)
    r = max(1.0, min(raio, (x2 - x1) / 2.0, (y2 - y1) / 2.0))
    pontos = (
        x1 + r, y1,
        x1 + r, y1,
        x2 - r, y1,
        x2 - r, y1,
        x2, y1,
        x2, y1 + r,
        x2, y1 + r,
        x2, y2 - r,
        x2, y2 - r,
        x2, y2,
        x2 - r, y2,
        x2 - r, y2,
        x1 + r, y2,
        x1 + r, y2,
        x1, y2,
        x1, y2 - r,
        x1, y2 - r,
        x1, y1 + r,
        x1, y1 + r,
        x1, y1,
    )
    return canvas.create_polygon(pontos, smooth=True, splinesteps=18, **kwargs)


def configurar_dpi_windows():
    if sys.platform.startswith("win"):
        with suppress(Exception):
            ctypes.windll.shcore.SetProcessDpiAwareness(1)


@lru_cache(maxsize=1)
def eh_administrador() -> bool:
    if not sys.platform.startswith("win"):
        return False
    with suppress(Exception):
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    return False


def reiniciar_como_administrador() -> bool:
    if not sys.platform.startswith("win"):
        return False
    try:
        args = sys.argv[1:] if getattr(sys, "frozen", False) else sys.argv
        params = subprocess.list2cmdline(args)
        ret = ctypes.windll.shell32.ShellExecuteW(None, "runas", sys.executable, params, None, 1)
        return ret > 32
    except Exception:
        return False


def _ler_codigo_fonte(caminho: str) -> str:
    try:
        with open(caminho, "rb") as f:
            bruto = f.read()
    except OSError:
        return ""
    if not bruto:
        return ""
    for enc in ("utf-8-sig", "latin-1"):
        try:
            return bruto.decode(enc)
        except UnicodeDecodeError:
            continue
    return ""


def _sugerir_icone(nome: str, descricao: str, tem_erro: bool = False) -> str:
    if tem_erro:
        return "⚠️"
    texto = normalizar_texto(f"{nome} {descricao}")
    for palavras, icone in REGRAS_ICONES:
        if any(p in texto for p in palavras):
            return icone
    return "⚙️"


def inspecionar_modulo(caminho: str, indice_cor: int = 0) -> ModuloInfo:
    nome_arq = os.path.basename(caminho)
    nome_base = os.path.splitext(nome_arq)[0]
    cor_padrao = CORES_PADRAO[indice_cor % len(CORES_PADRAO)]

    nome = nome_base.replace("_", " ").title()
    descricao = "Script Python independente (abre em janela separada)."
    descricao_custom = False
    cor = cor_padrao
    icone: str | None = None
    ordem: float = 999.0
    integrado = False
    erro_sintaxe: str | None = None

    codigo = _ler_codigo_fonte(caminho)
    if not codigo.strip():
        erro_sintaxe = "Arquivo vazio."
        icone = "⚠️"
    else:
        try:
            arvore = ast.parse(codigo, filename=nome_arq)
        except SyntaxError as e:
            erro_sintaxe = f"Erro de sintaxe na linha {e.lineno}: {e.msg}"
            icone = "⚠️"
        else:
            for node in arvore.body:
                if isinstance(node, ast.Assign):
                    for target in node.targets:
                        if isinstance(target, ast.Name) and target.id == "MODULO_INFO":
                            with suppress(Exception):
                                meta = ast.literal_eval(node.value)
                                if isinstance(meta, dict):
                                    if meta.get("nome"):
                                        nome = str(meta["nome"]).strip() or nome
                                    if meta.get("descricao"):
                                        descricao = str(meta["descricao"]).strip() or descricao
                                        descricao_custom = True
                                    if meta.get("cor"):
                                        cor = validar_cor_hex(meta["cor"], cor_padrao)
                                    if meta.get("icone"):
                                        icone = str(meta["icone"]).strip() or None
                                    if isinstance(meta.get("ordem"), (int, float)):
                                        ordem = float(meta["ordem"])
                elif isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) and node.name == "iniciar":
                    integrado = True
                    if not descricao_custom:
                        descricao = "Módulo integrado (abre nesta mesma janela)."

    if not icone:
        icone = _sugerir_icone(nome, descricao, tem_erro=bool(erro_sintaxe))

    return ModuloInfo(
        caminho=caminho,
        arquivo=nome_arq,
        nome=nome,
        nome_norm=normalizar_texto(nome),
        descricao=descricao,
        cor=cor,
        icone=icone,
        ordem=ordem,
        integrado=integrado,
        erro_sintaxe=erro_sintaxe,
        busca_norm=normalizar_texto(f"{nome} {descricao} {nome_arq}"),
    )


def listar_modulos_disponiveis() -> tuple[list[ModuloInfo], bool]:
    if not os.path.isdir(PASTA_MODULOS):
        try:
            os.makedirs(PASTA_MODULOS, exist_ok=True)
        except PermissionError:
            invalidar_cache_modulo()
            return [], True

    if PASTA_MODULOS not in sys.path:
        sys.path.insert(0, PASTA_MODULOS)

    _hidratar_cache_ast_do_disco()

    try:
        with os.scandir(PASTA_MODULOS) as it:
            entradas = [
                entry
                for entry in it
                if entry.is_file()
                and entry.name.lower().endswith(".py")
                and not entry.name.startswith("_")
            ]
    except PermissionError:
        return [], True

    entradas.sort(key=lambda e: e.name.lower())

    modulos: list[ModuloInfo] = []
    caminhos_ativos: set[str] = set()
    pendentes: list[tuple[int, str, int, int]] = []

    with _CACHE_LOCK:
        for idx, entry in enumerate(entradas):
            caminho = entry.path
            caminhos_ativos.add(caminho)
            try:
                st = entry.stat()
                mtime_ns, tamanho = st.st_mtime_ns, st.st_size
            except OSError:
                continue

            cached = _CACHE_MODULOS.get(caminho)
            if cached and cached[0] == mtime_ns and cached[1] == tamanho:
                modulos.append(cached[2])
            else:
                pendentes.append((idx, caminho, mtime_ns, tamanho))

    cache_alterado = False
    if pendentes:
        cache_alterado = True
        if len(pendentes) >= 4:
            max_workers = min(len(pendentes), max(2, os.cpu_count() or 4))
            with ThreadPoolExecutor(max_workers=max_workers) as pool:
                resultados = list(pool.map(lambda item: inspecionar_modulo(item[1], item[0]), pendentes))
        else:
            resultados = [inspecionar_modulo(caminho, idx) for idx, caminho, _, _ in pendentes]

        with _CACHE_LOCK:
            for (_, caminho, mtime_ns, tamanho), info in zip(pendentes, resultados):
                _CACHE_MODULOS[caminho] = (mtime_ns, tamanho, info)
                modulos.append(info)

    with _CACHE_LOCK:
        obsoletos = [c for c in _CACHE_MODULOS if c not in caminhos_ativos]
        for caminho_antigo in obsoletos:
            _CACHE_MODULOS.pop(caminho_antigo, None)
        if obsoletos:
            cache_alterado = True

    if cache_alterado:
        cfg_atual = carregar_config_central()
        cfg_atual["cache_ast_v"] = CACHE_AST_VERSAO
        cfg_atual["cache_ast"] = _exportar_cache_ast_dict()
        salvar_config_central(cfg_atual, preservar_cache_ast=False)

    modulos.sort(key=lambda m: (m.ordem, m.nome_norm))
    return modulos, False


def criar_janela_raiz():
    configurar_dpi_windows()
    if HAS_DND and TkinterDnD is not None:
        with suppress(Exception):
            return TkinterDnD.Tk()
    return tk.Tk()


def aplicar_barra_titulo_escura_windows(janela: tk.Misc, ativar: bool = True):
    if not sys.platform.startswith("win"):
        return
    with suppress(Exception):
        if not janela.winfo_exists():
            return
        janela.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(janela.winfo_id()) or janela.winfo_id()
        valor = ctypes.c_int(1 if ativar else 0)
        for attr in (20, 19):
            if ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, attr, ctypes.byref(valor), ctypes.sizeof(valor)
            ) == 0:
                break


def _carregar_modulo_dinamico(caminho_abs: str, nome_interno: str):
    sys.modules.pop(nome_interno, None)
    spec = importlib.util.spec_from_file_location(nome_interno, caminho_abs)
    if spec is None or spec.loader is None:
        raise ImportError(f"Não foi possível carregar '{os.path.basename(caminho_abs)}'.")
    modulo = importlib.util.module_from_spec(spec)
    sys.modules[nome_interno] = modulo
    spec.loader.exec_module(modulo)
    return modulo


def _invocar_iniciar_modulo(modulo, root: tk.Misc, callback=None):
    sig = inspect.signature(modulo.iniciar)
    params = list(sig.parameters.values())
    if any(p.kind == inspect.Parameter.VAR_POSITIONAL for p in params) or len(params) >= 2:
        modulo.iniciar(root, callback)
    else:
        modulo.iniciar(root)


# ==============================================================================
# MOTOR DE MODO ESCURO AUTOMÁTICO PARA MÓDULOS TKINTER / TTK
# ==============================================================================

_CORES_NOMEADAS_RGB = {
    "white": (255, 255, 255),
    "black": (0, 0, 0),
    "red": (255, 0, 0),
    "green": (0, 128, 0),
    "blue": (0, 0, 255),
    "navy": (0, 0, 128),
    "darkblue": (0, 0, 139),
    "darkgreen": (0, 100, 0),
    "darkred": (139, 0, 0),
    "yellow": (255, 255, 0),
    "orange": (255, 165, 0),
    "darkorange": (255, 140, 0),
    "gold": (255, 215, 0),
    "purple": (128, 0, 128),
    "indigo": (75, 0, 130),
    "violet": (238, 130, 238),
    "magenta": (255, 0, 255),
    "pink": (255, 192, 203),
    "brown": (165, 42, 42),
    "maroon": (128, 0, 0),
    "olive": (128, 128, 0),
    "teal": (0, 128, 128),
    "cyan": (0, 255, 255),
    "aqua": (0, 255, 255),
    "lime": (0, 255, 0),
    "dodgerblue": (30, 144, 255),
    "royalblue": (65, 105, 225),
    "steelblue": (70, 130, 180),
    "deepskyblue": (0, 191, 255),
    "skyblue": (135, 206, 235),
    "forestgreen": (34, 139, 34),
    "seagreen": (46, 139, 87),
    "mediumseagreen": (60, 179, 113),
    "limegreen": (50, 205, 50),
    "crimson": (220, 20, 60),
    "firebrick": (178, 34, 34),
    "tomato": (255, 99, 71),
    "coral": (255, 127, 80),
    "salmon": (250, 128, 114),
    "chocolate": (210, 105, 30),
    "sienna": (160, 82, 45),
    "slategray": (112, 128, 144),
    "slategrey": (112, 128, 144),
    "darkslategray": (47, 79, 79),
    "darkslategrey": (47, 79, 79),
    "lightslategray": (119, 136, 153),
    "lightsteelblue": (176, 196, 222),
    "lightyellow": (255, 255, 224),
    "lightblue": (173, 216, 230),
    "lightgreen": (144, 238, 144),
    "lightcyan": (224, 255, 255),
    "palegreen": (152, 251, 152),
    "aliceblue": (240, 248, 255),
    "lavender": (230, 230, 250),
    "gray": (128, 128, 128),
    "grey": (128, 128, 128),
    "lightgray": (211, 211, 211),
    "lightgrey": (211, 211, 211),
    "darkgray": (169, 169, 169),
    "darkgrey": (169, 169, 169),
    "dimgray": (105, 105, 105),
    "dimgrey": (105, 105, 105),
    "silver": (192, 192, 192),
    "whitesmoke": (245, 245, 245),
    "gainsboro": (220, 220, 220),
    "snow": (255, 250, 250),
    "ivory": (255, 255, 240),
    "beige": (245, 245, 220),
    "linen": (250, 240, 230),
    "ghostwhite": (248, 248, 255),
    "mintcream": (245, 255, 250),
    "honeydew": (240, 255, 240),
    "mistyrose": (255, 228, 225),
    "cornsilk": (255, 248, 220),
    "floralwhite": (255, 250, 240),
    "seashell": (255, 245, 238),
    "azure": (240, 255, 255),
    "systembuttonface": (240, 240, 240),
    "systemwindow": (255, 255, 255),
    "systemwindowtext": (0, 0, 0),
    "systembuttontext": (0, 0, 0),
    "systemhighlight": (0, 120, 215),
    "systemhighlighttext": (255, 255, 255),
}

_WCAG_LUT = tuple(
    (i / 255.0) / 12.92 if (i / 255.0) <= 0.03928 else (((i / 255.0) + 0.055) / 1.055) ** 2.4
    for i in range(256)
)

_TK_COR_CACHE: dict[str, tuple[int, int, int]] = {}
_TK_ROOT_ATIVO: tk.Misc | None = None


def _parse_cor_rgb(cor: str) -> tuple[int, int, int] | None:
    if not isinstance(cor, str):
        return None
    cached = _TK_COR_CACHE.get(cor)
    if cached is not None:
        return cached
    s = cor.strip()
    if not s:
        return None
    if s[0] == "#":
        h = s[1:]
        n = len(h)
        if n == 3:
            h = f"{h[0]}{h[0]}{h[1]}{h[1]}{h[2]}{h[2]}"
        elif n == 12:
            h = h[0:2] + h[4:6] + h[8:10]
        if len(h) == 6:
            with suppress(ValueError):
                res = (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
                if len(_TK_COR_CACHE) < 1024:
                    _TK_COR_CACHE[cor] = res
                return res
        return None
    low = s.lower()
    rgb = _CORES_NOMEADAS_RGB.get(low)
    if rgb is not None:
        return rgb
    if low.startswith(("gray", "grey")) and low[4:].isdigit():
        v = round(max(0, min(100, int(low[4:]))) * 255 / 100)
        res = (v, v, v)
        if len(_TK_COR_CACHE) < 1024:
            _TK_COR_CACHE[cor] = res
        return res
    root_ref = _TK_ROOT_ATIVO
    if root_ref is not None:
        with suppress(Exception):
            if root_ref.winfo_exists():
                r16, g16, b16 = root_ref.winfo_rgb(s)
                res = (r16 >> 8, g16 >> 8, b16 >> 8)
                if len(_TK_COR_CACHE) < 1024:
                    _TK_COR_CACHE[cor] = res
                return res
    return None


def _hls_para_hex(h: float, l: float, s: float) -> str:
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return f"#{max(0, min(255, round(r * 255))):02X}{max(0, min(255, round(g * 255))):02X}{max(0, min(255, round(b * 255))):02X}"


def _luminancia_wcag(rgb: tuple[int, int, int]) -> float:
    return 0.2126 * _WCAG_LUT[rgb[0]] + 0.7152 * _WCAG_LUT[rgb[1]] + 0.0722 * _WCAG_LUT[rgb[2]]


def _razao_contraste(rgb1: tuple[int, int, int], rgb2: tuple[int, int, int]) -> float:
    l1, l2 = _luminancia_wcag(rgb1), _luminancia_wcag(rgb2)
    hi, lo = (l1, l2) if l1 >= l2 else (l2, l1)
    return (hi + 0.05) / (lo + 0.05)


@lru_cache(maxsize=1024)
def converter_cor_para_escuro(cor: str, papel: str = "bg", widget_tipo: str = "") -> str:
    rgb = _parse_cor_rgb(cor)
    if rgb is None:
        return cor

    r, g, b = rgb
    h, l, s = colorsys.rgb_to_hls(r / 255.0, g / 255.0, b / 255.0)
    lum = (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0
    chroma = (max(r, g, b) - min(r, g, b)) / 255.0
    eh_neutro = chroma < 0.06 or (chroma < 0.13 and s < 0.55) or s < 0.22

    if papel == "fg":
        if lum >= 0.56 or l >= 0.62:
            return cor
        if eh_neutro:
            if lum <= 0.18:
                return "#F1F5F9"
            if lum <= 0.36:
                return "#CBD5E1"
            return "#94A3B8"
        novo_l = 0.74 if lum < 0.25 else 0.70
        return _hls_para_hex(h, novo_l, min(0.85, max(0.55, s)))

    if papel == "border":
        if lum < 0.32:
            return cor
        if eh_neutro:
            return "#334155" if lum < 0.87 else "#243247"
        return _hls_para_hex(h, 0.36, min(0.65, s))

    if papel == "field":
        if lum < 0.32:
            return cor
        if eh_neutro:
            return "#0F172A" if lum >= 0.92 else "#1B263B"
        return _hls_para_hex(h, 0.19, min(0.55, s))

    if lum < 0.32 or (not eh_neutro and lum < 0.50):
        return cor

    if eh_neutro:
        if widget_tipo == "button":
            if lum >= 0.94:
                return "#1E293B"
            if lum >= 0.85:
                return "#2B394F"
            return "#334155"
        if lum >= 0.985:
            return "#172236"
        if lum >= 0.965:
            return "#1D2A40"
        if lum >= 0.925:
            return "#0B1120"
        if lum >= 0.855:
            return "#111A2C"
        return "#253349"

    if widget_tipo == "button" and s >= 0.65 and 0.45 <= l <= 0.62:
        alvo_l = 0.27 if lum >= 0.70 else 0.34
        return _hls_para_hex(h, alvo_l, min(0.75, s * 0.9))

    novo_l = max(0.16, min(0.28, 0.16 + (0.98 - min(0.98, lum)) * 0.45))
    return _hls_para_hex(h, novo_l, min(0.58, max(0.38, s * 0.72)))


@lru_cache(maxsize=512)
def _garantir_contraste_par(bg_cor: str, fg_cor: str) -> str:
    rgb_bg = _parse_cor_rgb(bg_cor)
    rgb_fg = _parse_cor_rgb(fg_cor)
    if rgb_bg is None or rgb_fg is None or _razao_contraste(rgb_bg, rgb_fg) >= 4.5:
        return fg_cor

    if _luminancia_wcag(rgb_bg) < 0.35:
        if rgb_fg == (255, 255, 255):
            return fg_cor
        r, g, b = rgb_fg
        h, _l, s = colorsys.rgb_to_hls(r / 255.0, g / 255.0, b / 255.0)
        if s >= 0.25:
            for cand_l in (0.78, 0.84, 0.90):
                cand = _hls_para_hex(h, cand_l, min(0.85, s))
                rgb_cand = _parse_cor_rgb(cand)
                if rgb_cand and _razao_contraste(rgb_bg, rgb_cand) >= 4.5:
                    return cand
        return "#F8FAFC"
    return "#0F172A"


def _dict_tem_chave(d: dict | None, chaves: frozenset[str]) -> bool:
    if not d:
        return False
    for k in d:
        if k in chaves or (isinstance(k, str) and not k.islower() and k.lower() in chaves):
            return True
    return False


class ModoEscuroUniversal:
    """Aplica modo escuro automaticamente a módulos Tkinter/ttk abertos pela Central."""

    _ativo = False
    _em_aplicacao_interna = False
    _originais: dict[str, object] = {}
    _tema_ttk_anterior: str | None = None
    _auto_styles_criados: set[str] = set()
    _prefixos_ignorados: set[str] = set()
    _prefixos_ignorados_pares: tuple[tuple[str, str], ...] = ()

    _MAPA_TIPO_WIDGET = {
        "entry": "field",
        "text": "field",
        "listbox": "field",
        "spinbox": "field",
        "ttk::entry": "field",
        "ttk::combobox": "field",
        "ttk::spinbox": "field",
        "ttk::treeview": "field",
        "button": "button",
        "checkbutton": "button",
        "radiobutton": "button",
        "menubutton": "button",
        "ttk::button": "button",
    }
    _WIDGETS_HERDAM_BG = frozenset({
        "label", "frame", "labelframe", "checkbutton", "radiobutton", "scale", "message", "canvas",
    })
    _TTK_HERDAM_BG = {
        "ttk::label": "TLabel",
        "ttk::frame": "TFrame",
        "ttk::checkbutton": "TCheckbutton",
        "ttk::radiobutton": "TRadiobutton",
        "ttk::labelframe": "TLabelframe",
    }
    _WIDGETS_SELECTCOLOR = frozenset({"checkbutton", "radiobutton"})
    _WIDGETS_CURSOR = frozenset({"entry", "text", "spinbox"})
    _TEMAS_NATIVOS_CLAROS = frozenset({"vista", "xpnative", "winnative", "aqua"})

    _WIDGET_KEY_PAPEL = {
        "bg": "bg",
        "background": "bg",
        "activebackground": "bg",
        "troughcolor": "bg",
        "disabledbackground": "field",
        "readonlybackground": "field",
        "selectbackground": "bg",
        "inactiveselectbackground": "bg",
        "fg": "fg",
        "foreground": "fg",
        "activeforeground": "fg",
        "disabledforeground": "fg",
        "selectforeground": "fg",
        "insertbackground": "fg",
        "highlightbackground": "border",
        "highlightcolor": "border",
        "selectcolor": "field",
    }
    _WIDGET_COLOR_KEYS = frozenset(_WIDGET_KEY_PAPEL)
    _CANVAS_COLOR_KEYS = frozenset({"fill", "activefill", "disabledfill", "outline", "activeoutline", "disabledoutline"})

    _STYLE_KEY_PAPEL = {
        "fieldbackground": "field",
        "background": "bg",
        "troughcolor": "bg",
        "foreground": "fg",
        "insertcolor": "fg",
        "arrowcolor": "fg",
        "bordercolor": "border",
        "lightcolor": "border",
        "darkcolor": "border",
    }
    _STYLE_MAP_KEYS = frozenset({"background", "fieldbackground", "foreground", "troughcolor", "bordercolor", "arrowcolor"})

    _OPTION_DB_ESCURO = (
        ("*Background", "#1B1F27", "widgetDefault"),
        ("*Foreground", "#F1F5F9", "widgetDefault"),
        ("*insertBackground", "#F1F5F9", "widgetDefault"),
        ("*selectBackground", "#2563EB", "widgetDefault"),
        ("*selectForeground", "#FFFFFF", "widgetDefault"),
        ("*activeBackground", "#29303D", "widgetDefault"),
        ("*activeForeground", "#F8FAFC", "widgetDefault"),
        ("*highlightBackground", "#3E4759", "widgetDefault"),
        ("*highlightColor", "#3B82F6", "widgetDefault"),
        ("*Entry.background", "#14171E", "widgetDefault"),
        ("*Entry.foreground", "#F1F5F9", "widgetDefault"),
        ("*Entry.disabledBackground", "#222731", "widgetDefault"),
        ("*Entry.readonlyBackground", "#222731", "widgetDefault"),
        ("*Entry.disabledForeground", "#94A3B8", "widgetDefault"),
        ("*Text.background", "#14171E", "widgetDefault"),
        ("*Text.foreground", "#F1F5F9", "widgetDefault"),
        ("*Listbox.background", "#14171E", "widgetDefault"),
        ("*Listbox.foreground", "#F1F5F9", "widgetDefault"),
        ("*Spinbox.background", "#14171E", "widgetDefault"),
        ("*Spinbox.foreground", "#F1F5F9", "widgetDefault"),
        ("*Spinbox.disabledBackground", "#222731", "widgetDefault"),
        ("*Spinbox.readonlyBackground", "#222731", "widgetDefault"),
        ("*Spinbox.disabledForeground", "#94A3B8", "widgetDefault"),
        ("*Button.background", "#29303D", "widgetDefault"),
        ("*Button.foreground", "#F1F5F9", "widgetDefault"),
        ("*Menu.background", "#222731", "widgetDefault"),
        ("*Menu.foreground", "#F1F5F9", "widgetDefault"),
        ("*Menu.activeBackground", "#2563EB", "widgetDefault"),
        ("*Menu.activeForeground", "#FFFFFF", "widgetDefault"),
        ("*Checkbutton.selectColor", "#14171E", "widgetDefault"),
        ("*Radiobutton.selectColor", "#14171E", "widgetDefault"),
        ("*TCombobox*Listbox.background", "#14171E", "interactive"),
        ("*TCombobox*Listbox.foreground", "#F1F5F9", "interactive"),
        ("*TCombobox*Listbox.selectBackground", "#2563EB", "interactive"),
        ("*TCombobox*Listbox.selectForeground", "#FFFFFF", "interactive"),
    )

    _TTK_CLARO_CFG = (
        (".", {"background": "#F1F5F9", "foreground": "#0F172A", "fieldbackground": "#FFFFFF", "bordercolor": "#CBD5E1", "troughcolor": "#E2E8F0", "insertcolor": "#0F172A", "selectbackground": "#2563EB", "selectforeground": "#FFFFFF"}),
        ("TFrame", {"background": "#F1F5F9"}),
        ("TLabelframe", {"background": "#F1F5F9", "bordercolor": "#CBD5E1"}),
        ("TLabelframe.Label", {"background": "#F1F5F9", "foreground": "#0F172A"}),
        ("TLabel", {"background": "#F1F5F9", "foreground": "#0F172A"}),
        ("TButton", {"background": "#E2E8F0", "foreground": "#0F172A", "bordercolor": "#CBD5E1"}),
        ("TCheckbutton", {"background": "#F1F5F9", "foreground": "#0F172A", "indicatorcolor": "#FFFFFF"}),
        ("TRadiobutton", {"background": "#F1F5F9", "foreground": "#0F172A", "indicatorcolor": "#FFFFFF"}),
        ("TEntry", {"fieldbackground": "#FFFFFF", "foreground": "#0F172A", "insertcolor": "#0F172A", "bordercolor": "#CBD5E1", "lightcolor": "#CBD5E1", "darkcolor": "#CBD5E1"}),
        ("TSpinbox", {"fieldbackground": "#FFFFFF", "foreground": "#0F172A", "arrowcolor": "#475569", "background": "#E2E8F0", "bordercolor": "#CBD5E1"}),
        ("TCombobox", {"fieldbackground": "#FFFFFF", "foreground": "#0F172A", "background": "#E2E8F0", "arrowcolor": "#475569", "bordercolor": "#CBD5E1", "selectbackground": "#2563EB", "selectforeground": "#FFFFFF"}),
        ("TNotebook", {"background": "#F1F5F9", "bordercolor": "#CBD5E1"}),
        ("TNotebook.Tab", {"background": "#E2E8F0", "foreground": "#475569", "bordercolor": "#CBD5E1"}),
        ("Treeview", {"background": "#FFFFFF", "fieldbackground": "#FFFFFF", "foreground": "#0F172A", "bordercolor": "#CBD5E1"}),
        ("Treeview.Heading", {"background": "#F1F5F9", "foreground": "#0F172A", "bordercolor": "#CBD5E1"}),
        ("Vertical.TScrollbar", {"background": "#CBD5E1", "troughcolor": "#F1F5F9", "bordercolor": "#F1F5F9", "arrowcolor": "#475569", "lightcolor": "#CBD5E1", "darkcolor": "#CBD5E1"}),
        ("Horizontal.TScrollbar", {"background": "#CBD5E1", "troughcolor": "#F1F5F9", "bordercolor": "#F1F5F9", "arrowcolor": "#475569", "lightcolor": "#CBD5E1", "darkcolor": "#CBD5E1"}),
        ("TProgressbar", {"background": "#2563EB", "troughcolor": "#E2E8F0", "bordercolor": "#CBD5E1"}),
        ("TSeparator", {"background": "#CBD5E1"}),
        ("TScale", {"background": "#F1F5F9", "troughcolor": "#E2E8F0"}),
    )
    _TTK_CLARO_MAP = (
        ("TButton", {"background": [("active", "#CBD5E1"), ("pressed", "#94A3B8"), ("disabled", "#F1F5F9")], "foreground": [("disabled", "#94A3B8")]}),
        ("TCheckbutton", {"background": [("active", "#E2E8F0")], "indicatorcolor": [("selected", "#2563EB")]}),
        ("TRadiobutton", {"background": [("active", "#E2E8F0")], "indicatorcolor": [("selected", "#2563EB")]}),
        ("TEntry", {"fieldbackground": [("disabled", "#F1F5F9"), ("readonly", "#F8FAFC")], "foreground": [("disabled", "#94A3B8")]}),
        ("TCombobox", {"fieldbackground": [("readonly", "#FFFFFF"), ("disabled", "#F1F5F9")], "foreground": [("readonly", "#0F172A"), ("disabled", "#94A3B8")], "background": [("active", "#CBD5E1")], "selectbackground": [("readonly", "#2563EB")], "selectforeground": [("readonly", "#FFFFFF")]}),
        ("TNotebook.Tab", {"background": [("selected", "#FFFFFF"), ("active", "#CBD5E1")], "foreground": [("selected", "#1E3A8A"), ("active", "#0F172A")]}),
        ("Treeview", {"background": [("selected", "#DBEAFE")], "foreground": [("selected", "#1E3A8A")]}),
        ("Treeview.Heading", {"background": [("active", "#E2E8F0")]}),
    )
    _TTK_ESCURO_CFG = (
        (".", {"background": "#1B1F27", "foreground": "#F1F5F9", "fieldbackground": "#14171E", "bordercolor": "#3E4759", "troughcolor": "#14171E", "insertcolor": "#F1F5F9", "selectbackground": "#2563EB", "selectforeground": "#FFFFFF"}),
        ("TFrame", {"background": "#1B1F27"}),
        ("TLabelframe", {"background": "#1B1F27", "bordercolor": "#3E4759"}),
        ("TLabelframe.Label", {"background": "#1B1F27", "foreground": "#93C5FD"}),
        ("TLabel", {"background": "#1B1F27", "foreground": "#F1F5F9"}),
        ("TButton", {"background": "#29303D", "foreground": "#F1F5F9", "bordercolor": "#3E4759", "focuscolor": "#3B82F6"}),
        ("TCheckbutton", {"background": "#1B1F27", "foreground": "#F1F5F9", "indicatorcolor": "#14171E"}),
        ("TRadiobutton", {"background": "#1B1F27", "foreground": "#F1F5F9", "indicatorcolor": "#14171E"}),
        ("TEntry", {"fieldbackground": "#14171E", "foreground": "#F1F5F9", "insertcolor": "#F1F5F9", "bordercolor": "#3E4759", "lightcolor": "#3E4759", "darkcolor": "#3E4759"}),
        ("TSpinbox", {"fieldbackground": "#14171E", "foreground": "#F1F5F9", "arrowcolor": "#CBD5E1", "background": "#29303D", "bordercolor": "#3E4759"}),
        ("TCombobox", {"fieldbackground": "#14171E", "foreground": "#F1F5F9", "background": "#29303D", "arrowcolor": "#CBD5E1", "bordercolor": "#3E4759", "selectbackground": "#2563EB", "selectforeground": "#FFFFFF"}),
        ("TNotebook", {"background": "#1B1F27", "bordercolor": "#2F3646"}),
        ("TNotebook.Tab", {"background": "#14171E", "foreground": "#94A3B8", "bordercolor": "#2F3646"}),
        ("Treeview", {"background": "#14171E", "fieldbackground": "#14171E", "foreground": "#F1F5F9", "bordercolor": "#3E4759"}),
        ("Treeview.Heading", {"background": "#29303D", "foreground": "#E2E8F0", "bordercolor": "#3E4759"}),
        ("Vertical.TScrollbar", {"background": "#3B4457", "troughcolor": "#1B1F27", "bordercolor": "#1B1F27", "arrowcolor": "#94A3B8", "lightcolor": "#3B4457", "darkcolor": "#3B4457"}),
        ("Horizontal.TScrollbar", {"background": "#3B4457", "troughcolor": "#1B1F27", "bordercolor": "#1B1F27", "arrowcolor": "#94A3B8", "lightcolor": "#3B4457", "darkcolor": "#3B4457"}),
        ("TProgressbar", {"background": "#3B82F6", "troughcolor": "#29303D", "bordercolor": "#3E4759"}),
        ("TSeparator", {"background": "#2F3646"}),
        ("TScale", {"background": "#1B1F27", "troughcolor": "#29303D"}),
    )
    _TTK_ESCURO_MAP = (
        ("TButton", {"background": [("active", "#353E4F"), ("pressed", "#14171E"), ("disabled", "#222731")], "foreground": [("disabled", "#64748B")]}),
        ("TCheckbutton", {"background": [("active", "#222731")], "indicatorcolor": [("selected", "#2563EB")]}),
        ("TRadiobutton", {"background": [("active", "#222731")], "indicatorcolor": [("selected", "#2563EB")]}),
        ("TEntry", {"fieldbackground": [("disabled", "#222731"), ("readonly", "#222731")], "foreground": [("disabled", "#64748B")]}),
        ("TCombobox", {"fieldbackground": [("readonly", "#14171E"), ("disabled", "#222731")], "foreground": [("readonly", "#F1F5F9"), ("disabled", "#64748B")], "background": [("active", "#353E4F")], "selectbackground": [("readonly", "#14171E")], "selectforeground": [("readonly", "#F1F5F9")]}),
        ("TNotebook.Tab", {"background": [("selected", "#222731"), ("active", "#29303D")], "foreground": [("selected", "#60A5FA"), ("active", "#F8FAFC")]}),
        ("Treeview", {"background": [("selected", "#1E3A8A")], "foreground": [("selected", "#FFFFFF")]}),
        ("Treeview.Heading", {"background": [("active", "#353E4F")]}),
    )

    @classmethod
    @contextmanager
    def pausado(cls):
        anterior = cls._em_aplicacao_interna
        cls._em_aplicacao_interna = True
        try:
            yield
        finally:
            cls._em_aplicacao_interna = anterior

    @classmethod
    def _reconstruir_pares_prefixos(cls):
        cls._prefixos_ignorados_pares = tuple((p, f"{p}.") for p in cls._prefixos_ignorados)

    @classmethod
    def registrar_prefixo_ignorado(cls, widget: tk.Misc | None):
        if widget is None:
            return
        w = getattr(widget, "_w", None)
        if isinstance(w, str) and w and w != "." and w not in cls._prefixos_ignorados:
            cls._prefixos_ignorados.add(w)
            cls._reconstruir_pares_prefixos()

    @classmethod
    def remover_prefixo_ignorado(cls, widget: tk.Misc | None):
        if widget is None:
            return
        w = getattr(widget, "_w", None)
        if isinstance(w, str) and w in cls._prefixos_ignorados:
            cls._prefixos_ignorados.discard(w)
            cls._reconstruir_pares_prefixos()

    @classmethod
    def limpar_prefixos_ignorados(cls):
        cls._prefixos_ignorados.clear()
        cls._prefixos_ignorados_pares = ()

    @classmethod
    def _eh_ignorado(cls, obj: object) -> bool:
        pares = cls._prefixos_ignorados_pares
        if not pares or obj is None:
            return False
        w = getattr(obj, "_w", None)
        if not isinstance(w, str) or not w:
            return False
        for pref, pref_ponto in pares:
            if w == pref or w.startswith(pref_ponto):
                return True
        return False

    @classmethod
    def ativar(cls, root: tk.Misc | None = None, preservar_raiz: bool = False):
        global _TK_ROOT_ATIVO
        if root is not None:
            _TK_ROOT_ATIVO = root
        cls._auto_styles_criados.clear()
        if not cls._ativo:
            cls._instalar_hooks()
            cls._ativo = True
        if root is not None:
            cls.preparar_janela_raiz(root, preservar_bg=preservar_raiz)

    @classmethod
    def desativar(cls, root: tk.Misc | None = None):
        global _TK_ROOT_ATIVO
        estava_ativo = cls._ativo
        cls._auto_styles_criados.clear()
        if cls._ativo:
            cls._remover_hooks()
            cls._ativo = False
        if root is not None:
            with suppress(Exception):
                if root.winfo_exists():
                    root.option_clear()
                    if estava_ativo:
                        cls._restaurar_tema_ttk_claro(root)
            if _TK_ROOT_ATIVO is root:
                _TK_ROOT_ATIVO = None

    @classmethod
    def _restaurar_tema_ttk_claro(cls, root: tk.Misc):
        with suppress(Exception):
            style = ttk.Style(root)
            temas = style.theme_names()
            if cls._tema_ttk_anterior and cls._tema_ttk_anterior in temas:
                style.theme_use(cls._tema_ttk_anterior)
            if "clam" in temas:
                atual = style.theme_use()
                style.theme_use("clam")
                for st_nome, opts in cls._TTK_CLARO_CFG:
                    style.configure(st_nome, **opts)
                for st_nome, opts in cls._TTK_CLARO_MAP:
                    style.map(st_nome, **opts)
                if atual != "clam" and atual in temas:
                    style.theme_use(atual)
            cls._tema_ttk_anterior = None

    @classmethod
    def preparar_janela_raiz(cls, root: tk.Misc, preservar_bg: bool = False):
        global _TK_ROOT_ATIVO
        _TK_ROOT_ATIVO = root
        cls._em_aplicacao_interna = True
        try:
            if not preservar_bg:
                with suppress(Exception):
                    root.configure(bg="#1B1F27")
            for chave, valor, prio in cls._OPTION_DB_ESCURO:
                with suppress(Exception):
                    root.option_add(chave, valor, prio)
            with suppress(Exception):
                cls._aplicar_tema_ttk_escuro(ttk.Style(root))
            with suppress(Exception):
                root.after(15, lambda r=root: aplicar_barra_titulo_escura_windows(r, True))
        finally:
            cls._em_aplicacao_interna = False

    @classmethod
    def _aplicar_tema_ttk_escuro(cls, style: ttk.Style):
        orig_theme_use = cls._originais.get("theme_use", ttk.Style.theme_use)
        orig_configure = cls._originais.get("style_configure", ttk.Style.configure)
        orig_map = cls._originais.get("style_map", ttk.Style.map)

        with suppress(Exception):
            tema_atual = orig_theme_use(style)
            if cls._tema_ttk_anterior is None:
                cls._tema_ttk_anterior = tema_atual
            temas_disp = style.theme_names()
            if "clam" in temas_disp and (tema_atual in cls._TEMAS_NATIVOS_CLAROS or tema_atual == "default"):
                orig_theme_use(style, "clam")

        with suppress(Exception):
            for st_nome, opts in cls._TTK_ESCURO_CFG:
                orig_configure(style, st_nome, **opts)
            for st_nome, opts in cls._TTK_ESCURO_MAP:
                orig_map(style, st_nome, **opts)

    @classmethod
    def _classificar_style(cls, style_name: str) -> tuple[bool, str]:
        st_low = (style_name or "").lower()
        eh_heading = "heading" in st_low
        eh_campo = not eh_heading and any(k in st_low for k in ("entry", "combobox", "treeview", "spinbox"))
        eh_botao = eh_heading or ("button" in st_low and "check" not in st_low and "radio" not in st_low)
        return eh_campo, ("button" if eh_botao else "")

    @classmethod
    def _eh_frame_divisor(cls, d: dict, widget_name: str) -> bool:
        if widget_name != "frame":
            return False
        h = d.get("height")
        if isinstance(h, int) and 0 < h <= 2:
            return True
        w = d.get("width")
        return isinstance(w, int) and 0 < w <= 2

    @classmethod
    def _aplicar_guarda_contraste_dict(cls, d: dict, bg_fallback: str | None = None) -> dict:
        bg_key = "bg" if "bg" in d else ("background" if "background" in d else None)
        fg_key = "fg" if "fg" in d else ("foreground" if "foreground" in d else None)
        bg_ref = d[bg_key] if (bg_key and isinstance(d[bg_key], str) and d[bg_key]) else bg_fallback
        if bg_ref and fg_key and isinstance(d[fg_key], str) and d[fg_key]:
            fg_ok = _garantir_contraste_par(bg_ref, d[fg_key])
            if fg_ok != d[fg_key]:
                d = dict(d)
                d[fg_key] = fg_ok
        abg = d.get("activebackground")
        afg = d.get("activeforeground")
        if isinstance(abg, str) and isinstance(afg, str):
            afg_ok = _garantir_contraste_par(abg, afg)
            if afg_ok != afg:
                d = dict(d)
                d["activeforeground"] = afg_ok
        return d

    @classmethod
    def _remapear_dicionario_widget(
        cls,
        d: dict,
        widget_name: str,
        forcar_papel_bg: str | None = None,
        bg_fallback: str | None = None,
    ) -> dict:
        if not d:
            return d
        wn_low = widget_name.lower() if widget_name else ""
        w_tipo = cls._MAPA_TIPO_WIDGET.get(wn_low, "")
        eh_divisor: bool | None = None
        mapa_chaves = cls._WIDGET_KEY_PAPEL
        novo: dict | None = None

        for chave, val in d.items():
            if not isinstance(val, str) or not val:
                continue
            papel = mapa_chaves.get(chave)
            if papel is None:
                if not isinstance(chave, str) or chave.islower():
                    continue
                papel = mapa_chaves.get(chave.lower())
                if papel is None:
                    continue
            if papel == "bg":
                if forcar_papel_bg:
                    papel = forcar_papel_bg
                else:
                    if eh_divisor is None:
                        eh_divisor = cls._eh_frame_divisor(d, wn_low)
                    if eh_divisor:
                        papel = "border"
                    elif w_tipo == "field":
                        papel = "field"
            conv = converter_cor_para_escuro(val, papel, w_tipo)
            if conv != val:
                if novo is None:
                    novo = dict(d)
                novo[chave] = conv

        resultado = novo if novo is not None else d
        return cls._aplicar_guarda_contraste_dict(resultado, bg_fallback=bg_fallback)

    @classmethod
    def _remapear_dicionario_canvas_item(cls, d: dict, item_type: str) -> dict:
        if not d:
            return d
        papel_fill = "fg" if (item_type or "").lower() in ("text", "line") else "bg"
        novo: dict | None = None
        for chave, val in d.items():
            if not isinstance(val, str) or not val:
                continue
            k = chave if chave.islower() else chave.lower()
            if k in ("fill", "activefill", "disabledfill"):
                conv = converter_cor_para_escuro(val, papel_fill)
            elif k in ("outline", "activeoutline", "disabledoutline"):
                conv = converter_cor_para_escuro(val, "border")
            else:
                continue
            if conv != val:
                if novo is None:
                    novo = dict(d)
                novo[chave] = conv
        return novo if novo is not None else d

    @classmethod
    def _obter_bg_pai(cls, master) -> str | None:
        if master is None:
            return None
        wname = str(getattr(master, "widgetName", "") or "").lower()
        bg_pai: str | None = None
        with suppress(Exception):
            if wname.startswith("ttk::"):
                style_name = master.cget("style") or master.winfo_class()
                bg_pai = ttk.Style(master).lookup(style_name, "background")
            else:
                bg_pai = master.cget("bg")
        if isinstance(bg_pai, str) and bg_pai:
            rgb = _parse_cor_rgb(bg_pai)
            if rgb is not None:
                lum = (0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]) / 255.0
                if lum < 0.35:
                    return bg_pai
        return None

    @classmethod
    def _obter_ou_criar_estilo_ttk_herdado(cls, master, base_class: str, bg_cor: str) -> str | None:
        rgb = _parse_cor_rgb(bg_cor)
        if rgb is None:
            return None
        hex_limpo = f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"
        if hex_limpo == "1B1F27":
            return None
        bg_hex = f"#{hex_limpo}"
        nome_estilo = f"AutoDark_{hex_limpo}.{base_class}"
        if nome_estilo in cls._auto_styles_criados:
            return nome_estilo

        orig_configure = cls._originais.get("style_configure", ttk.Style.configure)
        orig_map = cls._originais.get("style_map", ttk.Style.map)
        cls._em_aplicacao_interna = True
        try:
            st = ttk.Style(master)
            orig_configure(st, nome_estilo, background=bg_hex)
            if base_class == "TLabelframe":
                orig_configure(st, f"{nome_estilo}.Label", background=bg_hex, foreground="#93C5FD")
            elif base_class in ("TCheckbutton", "TRadiobutton"):
                hover_bg = misturar_cor(bg_hex, "#FFFFFF", 0.06)
                orig_map(st, nome_estilo, background=[("active", hover_bg)])
            cls._auto_styles_criados.add(nome_estilo)
            return nome_estilo
        except Exception:
            return None
        finally:
            cls._em_aplicacao_interna = False

    @classmethod
    def _remapear_kwargs_style(cls, style_name: str, kw: dict) -> dict:
        eh_campo, w_tipo = cls._classificar_style(style_name)
        mapa_chaves = cls._STYLE_KEY_PAPEL
        novo: dict | None = None

        for chave, val in kw.items():
            if not isinstance(val, str) or not val:
                continue
            papel = mapa_chaves.get(chave)
            if papel is None:
                if not isinstance(chave, str) or chave.islower():
                    continue
                papel = mapa_chaves.get(chave.lower())
                if papel is None:
                    continue
            if papel == "bg" and eh_campo:
                papel = "field"
            conv = converter_cor_para_escuro(val, papel, w_tipo)
            if conv != val:
                if novo is None:
                    novo = dict(kw)
                novo[chave] = conv
        resultado = novo if novo is not None else kw
        return cls._aplicar_guarda_contraste_dict(resultado)

    @classmethod
    def _remapear_map_style(cls, style_name: str, kw: dict) -> dict:
        eh_campo, w_tipo = cls._classificar_style(style_name)
        mapa_chaves = cls._STYLE_KEY_PAPEL
        novo: dict | None = None

        for chave, lista in kw.items():
            k = chave if chave.islower() else chave.lower()
            if k not in cls._STYLE_MAP_KEYS or not isinstance(lista, (list, tuple)):
                continue
            papel = mapa_chaves[k]
            if papel == "bg" and eh_campo:
                papel = "field"

            mudou_lista = False
            nova_lista = []
            for item in lista:
                if isinstance(item, (list, tuple)) and len(item) >= 2 and isinstance(item[-1], str):
                    cor_orig = item[-1]
                    cor_conv = converter_cor_para_escuro(cor_orig, papel, w_tipo)
                    if cor_conv != cor_orig:
                        mudou_lista = True
                        nova_lista.append((*item[:-1], cor_conv))
                    else:
                        nova_lista.append(item)
                else:
                    nova_lista.append(item)
            if mudou_lista:
                if novo is None:
                    novo = dict(kw)
                novo[chave] = nova_lista
        return novo if novo is not None else kw

    @classmethod
    def _instalar_hooks(cls):
        orig_tk_init = tk.Tk.__init__
        orig_bw_init = tk.BaseWidget.__init__
        orig_misc_cfg = tk.Misc._configure
        orig_canvas_create = tk.Canvas._create
        orig_menu_add = tk.Menu.add
        orig_tv_tag_cfg = ttk.Treeview.tag_configure
        orig_style_cfg = ttk.Style.configure
        orig_style_map = ttk.Style.map
        orig_theme_use = ttk.Style.theme_use

        cls._originais = {
            "tk_init": orig_tk_init,
            "bw_init": orig_bw_init,
            "misc_cfg": orig_misc_cfg,
            "canvas_create": orig_canvas_create,
            "menu_add": orig_menu_add,
            "tv_tag_cfg": orig_tv_tag_cfg,
            "style_configure": orig_style_cfg,
            "style_map": orig_style_map,
            "theme_use": orig_theme_use,
        }

        color_keys = cls._WIDGET_COLOR_KEYS
        canvas_keys = cls._CANVAS_COLOR_KEYS

        def _tk_init_escuro(self, *args, **kwargs):
            orig_tk_init(self, *args, **kwargs)
            if cls._ativo and not cls._em_aplicacao_interna:
                cls.preparar_janela_raiz(self)

        def _bw_init_escuro(self, master, widgetName, cnf={}, kw={}, extra=()):
            wn_low = str(widgetName or "").lower()
            eh_ttk = wn_low.startswith("ttk::")
            ignorar = cls._eh_ignorado(master)
            if cls._ativo and not cls._em_aplicacao_interna and not ignorar:
                with suppress(Exception):
                    cnf_dict = isinstance(cnf, dict) and bool(cnf)
                    kw_dict = isinstance(kw, dict) and bool(kw)
                    tem_cor_cnf = cnf_dict and _dict_tem_chave(cnf, color_keys)
                    tem_cor_kw = kw_dict and _dict_tem_chave(kw, color_keys)

                    tem_bg = (
                        (cnf_dict and ("bg" in cnf or "background" in cnf))
                        or (kw_dict and ("bg" in kw or "background" in kw))
                    )
                    precisa_bg_pai = (
                        tem_cor_cnf
                        or tem_cor_kw
                        or (not eh_ttk and not tem_bg and wn_low in cls._WIDGETS_HERDAM_BG)
                        or (eh_ttk and not tem_bg and wn_low in cls._TTK_HERDAM_BG)
                    )
                    bg_pai = cls._obter_bg_pai(master) if precisa_bg_pai else None

                    if tem_cor_cnf or tem_cor_kw:
                        bg_fallback = bg_pai or ("#14171E" if cls._MAPA_TIPO_WIDGET.get(wn_low) == "field" else "#1B1F27")
                        if tem_cor_cnf:
                            cnf = cls._remapear_dicionario_widget(cnf, wn_low, bg_fallback=bg_fallback)
                        if tem_cor_kw:
                            bg_em_cnf = (cnf.get("bg") or cnf.get("background")) if cnf_dict else None
                            kw = cls._remapear_dicionario_widget(kw, wn_low, bg_fallback=bg_em_cnf or bg_fallback)

                    if not eh_ttk:
                        if not tem_bg and wn_low in cls._WIDGETS_HERDAM_BG and bg_pai:
                            kw = dict(kw) if kw else {}
                            kw["bg"] = bg_pai

                        if wn_low in cls._WIDGETS_SELECTCOLOR:
                            if not ((cnf_dict and "selectcolor" in cnf) or (kw_dict and "selectcolor" in kw)):
                                kw = dict(kw) if kw else {}
                                kw["selectcolor"] = "#14171E"

                        if wn_low in cls._WIDGETS_CURSOR:
                            if not ((cnf_dict and "insertbackground" in cnf) or (kw_dict and "insertbackground" in kw)):
                                kw = dict(kw) if kw else {}
                                kw["insertbackground"] = "#F1F5F9"
                    else:
                        base_ttk = cls._TTK_HERDAM_BG.get(wn_low)
                        if base_ttk and not tem_bg and bg_pai and master is not None:
                            tem_style = (cnf_dict and "style" in cnf) or (kw_dict and "style" in kw)
                            if not tem_style:
                                auto_st = cls._obter_ou_criar_estilo_ttk_herdado(master, base_ttk, bg_pai)
                                if auto_st:
                                    kw = dict(kw) if kw else {}
                                    kw["style"] = auto_st

            orig_bw_init(self, master, widgetName, cnf, kw, extra)
            if cls._ativo and not cls._em_aplicacao_interna and not ignorar and wn_low == "toplevel":
                with suppress(Exception):
                    self.after(15, lambda w=self: aplicar_barra_titulo_escura_windows(w, True))

        def _misc_cfg_escuro(self, cmd, cnf, kw):
            if cls._ativo and not cls._em_aplicacao_interna and (kw or isinstance(cnf, dict)):
                cnf_dict = isinstance(cnf, dict) and bool(cnf)
                if isinstance(cmd, tuple) and cmd:
                    sub = str(cmd[0]).lower()
                    if sub == "itemconfigure" and len(cmd) >= 2:
                        if (_dict_tem_chave(kw, canvas_keys) or (cnf_dict and _dict_tem_chave(cnf, canvas_keys))) and not cls._eh_ignorado(self):
                            with suppress(Exception):
                                item_type = ""
                                with suppress(Exception):
                                    item_type = self.type(cmd[1])
                                if cnf_dict:
                                    cnf = cls._remapear_dicionario_canvas_item(cnf, item_type)
                                if kw:
                                    kw = cls._remapear_dicionario_canvas_item(kw, item_type)
                        return orig_misc_cfg(self, cmd, cnf, kw)

                    if sub == "tag":
                        if (_dict_tem_chave(kw, color_keys) or (cnf_dict and _dict_tem_chave(cnf, color_keys))) and not cls._eh_ignorado(self):
                            with suppress(Exception):
                                bg_texto = None
                                with suppress(Exception):
                                    bg_texto = self.cget("bg")
                                if cnf_dict:
                                    cnf = cls._remapear_dicionario_widget(cnf, "tag", forcar_papel_bg="bg", bg_fallback=bg_texto)
                                if kw:
                                    kw = cls._remapear_dicionario_widget(kw, "tag", forcar_papel_bg="bg", bg_fallback=bg_texto)
                        return orig_misc_cfg(self, cmd, cnf, kw)

                if (_dict_tem_chave(kw, color_keys) or (cnf_dict and _dict_tem_chave(cnf, color_keys))) and not cls._eh_ignorado(self):
                    with suppress(Exception):
                        wname = str(getattr(self, "widgetName", "") or "").lower()
                        eh_ttk = wname.startswith("ttk::")
                        bg_atual: str | None = None
                        if not eh_ttk:
                            with suppress(Exception):
                                bg_atual = self.cget("bg")
                        if cnf_dict:
                            cnf = cls._remapear_dicionario_widget(cnf, wname, bg_fallback=bg_atual)
                        if kw:
                            bg_cnf = (cnf.get("bg") or cnf.get("background")) if cnf_dict else None
                            kw = cls._remapear_dicionario_widget(kw, wname, bg_fallback=bg_cnf or bg_atual)

                        if not eh_ttk:
                            novo_bg = (kw.get("bg") or kw.get("background")) if isinstance(kw, dict) else None
                            if not novo_bg and cnf_dict:
                                novo_bg = cnf.get("bg") or cnf.get("background")
                            tem_fg_novo = (
                                (isinstance(kw, dict) and ("fg" in kw or "foreground" in kw))
                                or (cnf_dict and ("fg" in cnf or "foreground" in cnf))
                            )
                            if isinstance(novo_bg, str) and novo_bg and not tem_fg_novo:
                                with suppress(Exception):
                                    fg_atual = self.cget("fg")
                                    if isinstance(fg_atual, str) and fg_atual:
                                        fg_ok = _garantir_contraste_par(novo_bg, fg_atual)
                                        if fg_ok != fg_atual:
                                            kw = dict(kw) if kw else {}
                                            kw["fg"] = fg_ok
            return orig_misc_cfg(self, cmd, cnf, kw)

        def _canvas_create_escuro(self, itemType, args, kw):
            if cls._ativo and not cls._em_aplicacao_interna and not cls._eh_ignorado(self):
                with suppress(Exception):
                    if kw and _dict_tem_chave(kw, canvas_keys):
                        kw = cls._remapear_dicionario_canvas_item(kw, itemType)
                    if args and isinstance(args[-1], dict) and _dict_tem_chave(args[-1], canvas_keys):
                        args = (*args[:-1], cls._remapear_dicionario_canvas_item(args[-1], itemType))
            return orig_canvas_create(self, itemType, args, kw)

        def _menu_add_escuro(self, itemType, cnf={}, **kw):
            if cls._ativo and not cls._em_aplicacao_interna and not cls._eh_ignorado(self):
                with suppress(Exception):
                    if isinstance(cnf, dict) and _dict_tem_chave(cnf, color_keys):
                        cnf = cls._remapear_dicionario_widget(cnf, "menu", bg_fallback="#222731")
                    if kw and _dict_tem_chave(kw, color_keys):
                        kw = cls._remapear_dicionario_widget(kw, "menu", bg_fallback="#222731")
            return orig_menu_add(self, itemType, cnf, **kw)

        def _tv_tag_cfg_escuro(self, tagname, option=None, **kw):
            if cls._ativo and not cls._em_aplicacao_interna and option is None and kw and _dict_tem_chave(kw, color_keys) and not cls._eh_ignorado(self):
                with suppress(Exception):
                    kw = cls._remapear_dicionario_widget(kw, "treeview_tag", forcar_papel_bg="bg", bg_fallback="#14171E")
            return orig_tv_tag_cfg(self, tagname, option=option, **kw)

        def _style_cfg_escuro(self, style, query_opt=None, **kw):
            if cls._ativo and not cls._em_aplicacao_interna and query_opt is None and kw:
                if not str(style or "").startswith("Central."):
                    with suppress(Exception):
                        kw = cls._remapear_kwargs_style(style, kw)
            return orig_style_cfg(self, style, query_opt=query_opt, **kw)

        def _style_map_escuro(self, style, query_opt=None, **kw):
            if cls._ativo and not cls._em_aplicacao_interna and query_opt is None and kw:
                if not str(style or "").startswith("Central."):
                    with suppress(Exception):
                        kw = cls._remapear_map_style(style, kw)
            return orig_style_map(self, style, query_opt=query_opt, **kw)

        def _theme_use_escuro(self, themename=None):
            if themename is None or not cls._ativo or cls._em_aplicacao_interna:
                return orig_theme_use(self, themename)
            alvo = "clam" if (str(themename).lower() in cls._TEMAS_NATIVOS_CLAROS and "clam" in self.theme_names()) else themename
            res = orig_theme_use(self, alvo)
            cls._em_aplicacao_interna = True
            try:
                cls._aplicar_tema_ttk_escuro(self)
                cls._auto_styles_criados.clear()
            finally:
                cls._em_aplicacao_interna = False
            return res

        tk.Tk.__init__ = _tk_init_escuro
        tk.BaseWidget.__init__ = _bw_init_escuro
        tk.Misc._configure = _misc_cfg_escuro
        tk.Canvas._create = _canvas_create_escuro
        tk.Menu.add = _menu_add_escuro
        ttk.Treeview.tag_configure = _tv_tag_cfg_escuro
        ttk.Style.configure = _style_cfg_escuro
        ttk.Style.map = _style_map_escuro
        ttk.Style.theme_use = _theme_use_escuro

    @classmethod
    def _remover_hooks(cls):
        if not cls._originais:
            return
        tk.Tk.__init__ = cls._originais["tk_init"]
        tk.BaseWidget.__init__ = cls._originais["bw_init"]
        tk.Misc._configure = cls._originais["misc_cfg"]
        tk.Canvas._create = cls._originais["canvas_create"]
        tk.Menu.add = cls._originais["menu_add"]
        ttk.Treeview.tag_configure = cls._originais["tv_tag_cfg"]
        ttk.Style.configure = cls._originais["style_configure"]
        ttk.Style.map = cls._originais["style_map"]
        ttk.Style.theme_use = cls._originais["theme_use"]
        cls._originais.clear()


def executar_arquivo_em_processo_isolado(caminho: str):
    try:
        caminho_abs = os.path.abspath(caminho)
        pasta_mod = os.path.dirname(caminho_abs)
        if pasta_mod not in sys.path:
            sys.path.insert(0, pasta_mod)
        if PASTA_MODULOS not in sys.path:
            sys.path.insert(0, PASTA_MODULOS)
        os.chdir(pasta_mod)

        cfg_central = carregar_config_central()
        if cfg_central.get("tema") == "escuro" and cfg_central.get("escuro_nos_modulos", True):
            ModoEscuroUniversal.ativar()

        mod_info = inspecionar_modulo(caminho_abs)
        if mod_info.erro_sintaxe:
            raise SyntaxError(mod_info.erro_sintaxe)

        if mod_info.integrado:
            nome_interno = f"modulo_isolado_{os.path.splitext(mod_info.arquivo)[0]}"
            modulo = _carregar_modulo_dinamico(caminho_abs, nome_interno)
            root = criar_janela_raiz()
            _invocar_iniciar_modulo(modulo, root, None)
            root.mainloop()
        else:
            runpy.run_path(caminho_abs, run_name="__main__")
    except Exception:
        erro = traceback.format_exc()
        try:
            temp_root = tk.Tk()
            temp_root.withdraw()
            messagebox.showerror(f"Erro ao executar '{os.path.basename(caminho)}'", erro[:1200])
            temp_root.destroy()
        except Exception:
            print(erro)


# ==============================================================================
# GERENCIADOR ÚNICO DE TOOLTIP
# ==============================================================================

class TooltipManager:
    """Reutiliza um único balão informativo e limpa automaticamente widgets destruídos."""

    def __init__(self, root: tk.Misc, atraso_ms: int = 360):
        self.root = root
        self.atraso_ms = atraso_ms
        self._after_id = None
        self._tip: tk.Toplevel | None = None
        self._lbl: tk.Label | None = None
        self._widget_ativo: tk.Widget | None = None
        self._textos: dict[tk.Widget, str] = {}

    def registrar(self, widget: tk.Widget, texto: str):
        ja_registrado = widget in self._textos
        self._textos[widget] = texto
        if not ja_registrado:
            widget.bind("<Enter>", lambda _e, w=widget: self._agendar(w), add="+")
            widget.bind("<Leave>", self.ocultar, add="+")
            widget.bind("<ButtonPress>", self.ocultar, add="+")
            widget.bind("<Destroy>", lambda e, w=widget: self._ao_destruir(e, w), add="+")

    def _ao_destruir(self, event, widget: tk.Widget):
        if event.widget is widget:
            self._textos.pop(widget, None)
            if self._widget_ativo is widget:
                self.ocultar()

    def desregistrar(self, widget: tk.Widget):
        self._textos.pop(widget, None)
        if self._widget_ativo is widget:
            self.ocultar()

    def limpar_registros(self):
        self.ocultar()
        self._textos.clear()

    def _agendar(self, widget: tk.Widget):
        self._cancelar()
        self._widget_ativo = widget
        with suppress(Exception):
            self._after_id = self.root.after(self.atraso_ms, lambda: self._mostrar(widget))

    def _cancelar(self):
        if self._after_id is not None:
            with suppress(Exception):
                self.root.after_cancel(self._after_id)
            self._after_id = None

    def _mostrar(self, widget: tk.Widget):
        self._after_id = None
        texto = self._textos.get(widget)
        if not texto or not widget.winfo_exists():
            return
        try:
            x = widget.winfo_rootx() + 12
            y = widget.winfo_rooty() + widget.winfo_height() + 6
            if self._tip is None or not self._tip.winfo_exists():
                with ModoEscuroUniversal.pausado():
                    self._tip = tk.Toplevel(self.root)
                    ModoEscuroUniversal.registrar_prefixo_ignorado(self._tip)
                    self._tip.wm_overrideredirect(True)
                    self._tip.attributes("-topmost", True)
                    self._lbl = tk.Label(
                        self._tip,
                        bg="#0F172A",
                        fg="#F8FAFC",
                        font=("Segoe UI", 8),
                        padx=10,
                        pady=6,
                        wraplength=290,
                        justify="left",
                        relief="solid",
                        bd=1,
                        highlightthickness=0,
                    )
                    self._lbl.pack()
            if self._lbl is not None:
                with ModoEscuroUniversal.pausado():
                    self._lbl.config(text=texto)
            self._tip.wm_geometry(f"+{x}+{y}")
            self._tip.deiconify()
        except Exception:
            self.ocultar()

    def ocultar(self, _event=None):
        self._cancelar()
        self._widget_ativo = None
        if self._tip is not None:
            with suppress(Exception):
                if self._tip.winfo_exists():
                    self._tip.withdraw()


# ==============================================================================
# ISOLAMENTO DE SCROLL E BINDS GLOBAIS POR ABA + HOST DE MÓDULO
# ==============================================================================

class _GerenciadorBindsAbas:
    _instalado = False
    _root: tk.Tk | None = None
    _orig_bind_all = None
    _orig_unbind_all = None
    _hosts: dict[str, ModuloTabHost] = {}
    _hosts_prefixos: tuple[tuple[str, str, str], ...] = ()
    _escopos: dict[str, dict[str, list[tuple[str, object, bool]]]] = {}
    _seqs_registradas: set[str] = set()
    _seq_funcid = 0

    _EVENTOS_JANELA_PREFIXOS = (
        "<mousewheel>",
        "<shift-mousewheel>",
        "<control-mousewheel>",
        "<button-4>",
        "<button-5>",
        "<shift-button-4>",
        "<shift-button-5>",
        "<key",
        "<return>",
        "<kp_enter>",
        "<escape>",
        "<control-",
        "<alt-",
        "<f1>", "<f2>", "<f3>", "<f4>", "<f5>", "<f6>",
        "<f7>", "<f8>", "<f9>", "<f10>", "<f11>", "<f12>",
    )
    _WIDGETS_SCROLL_NATIVO = frozenset({
        "Text", "Listbox", "Treeview", "Spinbox", "TSpinbox",
        "TCombobox", "Scale", "TScale", "Scrollbar", "TScrollbar",
    })
    _SEQS_WHEEL = frozenset({"<MouseWheel>", "<Button-4>", "<Button-5>"})

    @classmethod
    def eh_evento_janela(cls, sequence: str | None) -> bool:
        if not isinstance(sequence, str):
            return False
        s = sequence.strip().lower()
        return any(s.startswith(p) for p in cls._EVENTOS_JANELA_PREFIXOS)

    @classmethod
    def instalar(cls, root: tk.Tk):
        cls._root = root
        if cls._instalado:
            return
        cls._orig_bind_all = tk.Misc.bind_all
        cls._orig_unbind_all = tk.Misc.unbind_all

        def _bind_all_isolado(widget, sequence=None, func=None, add=None):
            if sequence is None or func is None:
                return cls._orig_bind_all(widget, sequence)
            tab_id = cls._resolver_tab_id(widget)
            if tab_id is not None:
                return cls.registrar_bind_tab(tab_id, sequence, func, add=add, somente_filhos=False)
            escopo = "central" if widget is cls._root else "outros"
            return cls._registrar_em_escopo(escopo, sequence, func, add=add, somente_filhos=False)

        def _unbind_all_isolado(widget, sequence):
            tab_id = cls._resolver_tab_id(widget)
            if tab_id is not None:
                cls.remover_bind_tab(tab_id, sequence, funcid=None, somente_filhos=False)
                return None
            escopo = "central" if widget is cls._root else "outros"
            cls._remover_de_escopo(escopo, sequence, funcid=None, somente_filhos=False)
            return None

        tk.Misc.bind_all = _bind_all_isolado
        tk.Misc.unbind_all = _unbind_all_isolado
        cls._instalado = True

        for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            cls._garantir_dispatcher(seq)

    @classmethod
    def desinstalar(cls):
        if cls._instalado:
            tk.Misc.bind_all = cls._orig_bind_all
            tk.Misc.unbind_all = cls._orig_unbind_all
            cls._instalado = False
        cls._hosts.clear()
        cls._hosts_prefixos = ()
        cls._escopos.clear()
        cls._seqs_registradas.clear()
        cls._root = None

    @classmethod
    def bind_all_original(cls, widget: tk.Misc, sequence=None):
        fn = cls._orig_bind_all or tk.Misc.bind_all
        return fn(widget, sequence)

    @classmethod
    def _reconstruir_prefixos(cls):
        pares = []
        for tab_id, host in cls._hosts.items():
            w = getattr(host, "_w", "")
            if w:
                pares.append((w, f"{w}.", tab_id))
        cls._hosts_prefixos = tuple(pares)

    @classmethod
    def registrar_tab(cls, tab_id: str, host: ModuloTabHost):
        cls._hosts[tab_id] = host
        cls._reconstruir_prefixos()

    @classmethod
    def remover_tab(cls, tab_id: str):
        cls._hosts.pop(tab_id, None)
        cls._escopos.pop(tab_id, None)
        cls._reconstruir_prefixos()

    @classmethod
    def _resolver_tab_id(cls, widget: object) -> str | None:
        w = getattr(widget, "_w", None) if not isinstance(widget, str) else widget
        if not isinstance(w, str) or not w:
            return None
        for pref, pref_ponto, tab_id in cls._hosts_prefixos:
            if w == pref or w.startswith(pref_ponto):
                return tab_id
        return None

    @classmethod
    def _garantir_dispatcher(cls, sequence: str):
        if not cls._root or sequence in cls._seqs_registradas:
            return
        cls._seqs_registradas.add(sequence)
        orig = cls._orig_bind_all or tk.Misc.bind_all
        orig(cls._root, sequence, lambda e, s=sequence: cls._despachar(s, e), add="+")

    @classmethod
    def _registrar_em_escopo(cls, escopo: str, sequence: str, func, add=None, somente_filhos: bool = False) -> str:
        if func == "":
            if not add:
                cls._remover_de_escopo(escopo, sequence, funcid=None, somente_filhos=somente_filhos)
            return ""
        cls._garantir_dispatcher(sequence)
        cls._seq_funcid += 1
        funcid = f"tabbind_{cls._seq_funcid}"
        mapa = cls._escopos.setdefault(escopo, {})
        lista = mapa.setdefault(sequence, [])
        if not add:
            lista[:] = [item for item in lista if item[2] != somente_filhos]
        lista.append((funcid, func, somente_filhos))
        return funcid

    @classmethod
    def _remover_de_escopo(cls, escopo: str, sequence: str, funcid: str | None = None, somente_filhos: bool | None = None):
        mapa = cls._escopos.get(escopo)
        if not mapa or sequence not in mapa:
            return
        if funcid is not None:
            mapa[sequence] = [item for item in mapa[sequence] if item[0] != funcid]
        elif somente_filhos is not None:
            mapa[sequence] = [item for item in mapa[sequence] if item[2] != somente_filhos]
        else:
            mapa.pop(sequence, None)
            return
        if not mapa[sequence]:
            mapa.pop(sequence, None)

    @classmethod
    def registrar_bind_tab(cls, tab_id: str, sequence: str, func, add=None, somente_filhos: bool = False) -> str:
        return cls._registrar_em_escopo(tab_id, sequence, func, add=add, somente_filhos=somente_filhos)

    @classmethod
    def remover_bind_tab(cls, tab_id: str, sequence: str, funcid: str | None = None, somente_filhos: bool | None = None):
        cls._remover_de_escopo(tab_id, sequence, funcid=funcid, somente_filhos=somente_filhos)

    @classmethod
    def _executar_handler(cls, fn, event):
        try:
            if callable(fn):
                return fn(event)
            if isinstance(fn, str):
                if fn.strip() == "break":
                    return "break"
                if cls._root is not None:
                    return cls._root.tk.eval(fn)
        except Exception:
            if cls._root is not None:
                with suppress(Exception):
                    cls._root.report_callback_exception(*sys.exc_info())
        return None

    @classmethod
    def _fallback_scroll_canvas(cls, host: ModuloTabHost, event, sequence: str):
        w = getattr(event, "widget", None)
        if not isinstance(w, tk.Misc):
            return
        try:
            if not w.winfo_exists():
                return
            w_path = w._w
            host_path = host._w
            if w_path != host_path and not w_path.startswith(host_path + "."):
                return
            if w.bind(sequence):
                return
        except Exception:
            return

        atual: tk.Misc | None = w
        while atual is not None and atual is not host:
            if isinstance(atual, (tk.Toplevel, tk.Tk)):
                return
            with suppress(Exception):
                classe = atual.winfo_class()
                if classe in cls._WIDGETS_SCROLL_NATIVO:
                    return
                if isinstance(atual, tk.Canvas):
                    if atual.cget("yscrollcommand") or atual.cget("scrollregion"):
                        topo, base = atual.yview()
                        if not (topo <= 0.0 and base >= 1.0):
                            if sequence == "<Button-4>":
                                passos = -1
                            elif sequence == "<Button-5>":
                                passos = 1
                            else:
                                delta = getattr(event, "delta", 0) or 0
                                if not delta:
                                    return
                                if sys.platform == "darwin":
                                    passos = -1 if delta > 0 else 1
                                else:
                                    passos = int(-1 * (delta / 120)) or (-1 if delta > 0 else 1)
                            atual.yview_scroll(passos, "units")
                            return
            atual = getattr(atual, "master", None)

    @classmethod
    def _despachar(cls, sequence: str, event):
        w_obj = getattr(event, "widget", None)
        w_path = getattr(w_obj, "_w", None) if not isinstance(w_obj, str) else w_obj

        host_ativo: ModuloTabHost | None = None
        handler_aba_executado = False

        for tab_id, host in list(cls._hosts.items()):
            with suppress(Exception):
                if host.winfo_exists() and host.winfo_ismapped():
                    host_ativo = host
                    handlers = cls._escopos.get(tab_id, {}).get(sequence)
                    if handlers:
                        host_path = host._w
                        host_dot = host_path + "."
                        host_top = host.winfo_toplevel()
                        w_top = w_obj.winfo_toplevel() if isinstance(w_obj, tk.Misc) and w_obj.winfo_exists() else None
                        for _fid, fn, somente_filhos in list(handlers):
                            if somente_filhos:
                                if (
                                    not isinstance(w_path, str)
                                    or (w_path != host_path and not w_path.startswith(host_dot))
                                    or (w_top is not None and w_top is not host_top)
                                ):
                                    continue
                            handler_aba_executado = True
                            res = cls._executar_handler(fn, event)
                            if res == "break":
                                return "break"
                    break

        if host_ativo is not None and not handler_aba_executado and sequence in cls._SEQS_WHEEL:
            cls._fallback_scroll_canvas(host_ativo, event, sequence)

        for _fid, fn, _sf in list(cls._escopos.get("outros", {}).get(sequence, ())):
            res = cls._executar_handler(fn, event)
            if res == "break":
                return "break"

        for _fid, fn, _sf in list(cls._escopos.get("central", {}).get(sequence, ())):
            res = cls._executar_handler(fn, event)
            if res == "break":
                return "break"

        return None


class ModuloTabHost(tk.Frame):
    """Emula a interface de janela raiz (tk.Tk / Wm) para rodar módulos integrados em abas independentes."""

    def __init__(
        self,
        master: tk.Misc,
        root_real: tk.Tk,
        tab_id: str,
        titulo_inicial: str,
        on_close_request,
        on_title_change,
        on_menu_change,
        **kwargs,
    ):
        super().__init__(master, **kwargs)
        self._root_real = root_real
        self._tab_id = tab_id
        self._tab_title = titulo_inicial
        self._tab_geometry = ""
        self._tab_menu: tk.Menu | None = None
        self._delete_handler = None
        self._on_close_request = on_close_request
        self._on_title_change = on_title_change
        self._on_menu_change = on_menu_change
        self._fechando_pela_central = False
        self._em_solicitacao_fechamento = False
        self._minsize = (0, 0)
        self._maxsize = self._root_real.maxsize()
        self._resizable = (True, True)

    def configure(self, cnf=None, **kw):
        menu_definido = False
        novo_menu = None

        if isinstance(cnf, dict) and "menu" in cnf:
            cnf = dict(cnf)
            novo_menu = cnf.pop("menu")
            menu_definido = True
        if "menu" in kw:
            novo_menu = kw.pop("menu")
            menu_definido = True

        if menu_definido:
            self._tab_menu = novo_menu if isinstance(novo_menu, tk.Menu) else None
            if callable(self._on_menu_change):
                self._on_menu_change(self._tab_id, self._tab_menu)
            if not cnf and not kw:
                return None

        return super().configure(cnf, **kw)

    config = configure

    def cget(self, key: str):
        if key == "menu":
            return self._tab_menu or ""
        return super().cget(key)

    def title(self, string: str | None = None):
        if string is None:
            return self._tab_title
        self._tab_title = str(string)
        if callable(self._on_title_change):
            self._on_title_change(self._tab_id, self._tab_title)
        return ""

    wm_title = title

    def geometry(self, newGeometry: str | None = None):
        if newGeometry is None:
            with suppress(Exception):
                return self._root_real.geometry()
            return self._tab_geometry
        self._tab_geometry = str(newGeometry)
        return ""

    wm_geometry = geometry

    def minsize(self, width=None, height=None):
        if width is None and height is None:
            return self._minsize
        self._minsize = (int(width or 0), int(height or 0))
        return ""

    wm_minsize = minsize

    def maxsize(self, width=None, height=None):
        if width is None and height is None:
            return self._maxsize
        self._maxsize = (int(width or 0), int(height or 0))
        return ""

    wm_maxsize = maxsize

    def resizable(self, width=None, height=None):
        if width is None and height is None:
            return self._resizable
        self._resizable = (bool(width), bool(height))
        return ""

    wm_resizable = resizable

    def state(self, newstate: str | None = None):
        if newstate is None:
            with suppress(Exception):
                return self._root_real.state()
            return "normal"
        return ""

    wm_state = state

    def attributes(self, *args):
        if len(args) <= 1:
            with suppress(Exception):
                return self._root_real.attributes(*args)
        return ""

    wm_attributes = attributes

    def protocol(self, name: str | None = None, func=None):
        if name == "WM_DELETE_WINDOW":
            if func is None:
                return self._delete_handler
            self._delete_handler = func
        return ""

    wm_protocol = protocol

    def _noop_str(self, *args, **kwargs):
        return ""

    iconbitmap = wm_iconbitmap = _noop_str
    iconphoto = wm_iconphoto = _noop_str
    iconname = wm_iconname = _noop_str
    deiconify = wm_deiconify = _noop_str
    withdraw = wm_withdraw = _noop_str
    iconify = wm_iconify = _noop_str
    transient = wm_transient = _noop_str

    def overrideredirect(self, *args, **kwargs):
        return False

    wm_overrideredirect = overrideredirect

    def bind(self, sequence=None, func=None, add=None):
        if sequence is not None and _GerenciadorBindsAbas.eh_evento_janela(sequence):
            if func is None:
                return super().bind(sequence)
            return _GerenciadorBindsAbas.registrar_bind_tab(
                self._tab_id, sequence, func, add=add, somente_filhos=True
            )
        return super().bind(sequence, func, add)

    def unbind(self, sequence, funcid=None):
        if _GerenciadorBindsAbas.eh_evento_janela(sequence):
            _GerenciadorBindsAbas.remover_bind_tab(
                self._tab_id, sequence, funcid=funcid, somente_filhos=True
            )
        with suppress(Exception):
            super().unbind(sequence, funcid)

    def bind_all(self, sequence=None, func=None, add=None):
        if sequence is None or func is None:
            return _GerenciadorBindsAbas.bind_all_original(self, sequence)
        return _GerenciadorBindsAbas.registrar_bind_tab(
            self._tab_id, sequence, func, add=add, somente_filhos=False
        )

    def unbind_all(self, sequence):
        _GerenciadorBindsAbas.remover_bind_tab(
            self._tab_id, sequence, funcid=None, somente_filhos=False
        )
        return None

    def destroy(self):
        if self._fechando_pela_central:
            super().destroy()
        elif callable(self._on_close_request):
            self._on_close_request(self._tab_id)

    def quit(self):
        if callable(self._on_close_request):
            self._on_close_request(self._tab_id)
# ======================== FIM DA PARTE 1 DE 3 ========================
# ======================== INÍCIO DA PARTE 2 DE 3 ========================
# ==============================================================================
# CLIENTE GITHUB (APENAS BIBLIOTECA PADRÃO PYTHON - HTTPS + API REST)
# - Leitura (download de catálogo, módulos e Central): funciona sem token em
#   repositórios públicos, para qualquer usuário (logado ou não).
# - Escrita (publicar/atualizar/remover módulos e Central): usa o token do ADM.
# ==============================================================================

def _criar_contexto_ssl() -> ssl.SSLContext:
    try:
        return ssl.create_default_context()
    except Exception:
        return ssl._create_unverified_context()


class GitHubClient:
    """Comunicação leve com GitHub Contents API e Raw Content via urllib."""

    API_BASE = "https://api.github.com"
    RAW_BASE = "https://raw.githubusercontent.com"

    def __init__(self, obter_cfg_github_cb):
        self._obter_cfg = obter_cfg_github_cb
        self._ssl_ctx = _criar_contexto_ssl()

    def _cfg(self) -> tuple[str, str, str]:
        repo, branch, token = self._obter_cfg()
        return (
            normalizar_repo_github(repo),
            (branch or GITHUB_BRANCH_PADRAO).strip() or GITHUB_BRANCH_PADRAO,
            (token or "").strip(),
        )

    def _headers(self, com_token: bool = True, raw: bool = False) -> dict[str, str]:
        _, _, token = self._cfg()
        hdrs = {
            "User-Agent": f"CentralFerramentas/{APP_VERSAO}",
            "Accept": "application/vnd.github.raw+json" if raw else "application/vnd.github+json",
            "X-GitHub-Api-Version": "2022-11-28",
            "Cache-Control": "no-cache",
        }
        if com_token and token:
            hdrs["Authorization"] = f"Bearer {token}"
        return hdrs

    def _quote_path(self, caminho_repo: str) -> str:
        limpo = caminho_repo.strip("/")
        return "/".join(urllib.parse.quote(seg, safe="") for seg in limpo.split("/") if seg)

    def _request(
        self,
        url: str,
        method: str = "GET",
        data: bytes | None = None,
        headers: dict[str, str] | None = None,
        timeout: int = GITHUB_TIMEOUT_SEG,
    ) -> tuple[int, bytes]:
        req = urllib.request.Request(url, data=data, headers=headers or {}, method=method)
        try:
            with urllib.request.urlopen(req, timeout=timeout, context=self._ssl_ctx) as resp:
                return int(getattr(resp, "status", 200)), resp.read()
        except urllib.error.HTTPError as e:
            corpo = b""
            with suppress(Exception):
                corpo = e.read()
            return int(e.code), corpo

    def baixar_bytes_arquivo(self, caminho_repo: str) -> tuple[bool, bytes, str]:
        """
        Baixa um arquivo do repositório.
        Usa raw.githubusercontent.com com bust de cache (rápido e sem limite de API);
        se falhar (ex.: repositório privado com token), tenta via API Contents.
        """
        repo, branch, token = self._cfg()
        if not repo or "/" not in repo:
            return False, b"", "Repositório GitHub não configurado (use usuario/repositorio)."

        path_q = self._quote_path(caminho_repo)
        # Se houver token, a API raw funciona tanto em repos públicos quanto privados sem cache antigo
        if token:
            url_api = f"{self.API_BASE}/repos/{repo}/contents/{path_q}?ref={urllib.parse.quote(branch)}"
            try:
                status, dados = self._request(url_api, headers=self._headers(com_token=True, raw=True))
                if status == 200:
                    return True, dados, "OK"
                if status == 404:
                    return False, b"", "Arquivo não encontrado no GitHub (404)."
            except Exception:
                pass

        ts = int(time.time())
        url_raw = f"{self.RAW_BASE}/{repo}/{urllib.parse.quote(branch)}/{path_q}?t={ts}"
        try:
            status, dados = self._request(url_raw, headers={"User-Agent": f"CentralFerramentas/{APP_VERSAO}", "Cache-Control": "no-cache"})
            if status == 200:
                return True, dados, "OK"
            if status == 404:
                return False, b"", "Arquivo não encontrado no GitHub (404)."
            return False, b"", f"Erro HTTP {status} ao baixar '{caminho_repo}'."
        except Exception as e:
            return False, b"", f"Sem conexão com a internet/GitHub: {e}"

    def obter_sha_arquivo(self, caminho_repo: str) -> tuple[str | None, int, str]:
        repo, branch, _ = self._cfg()
        if not repo or "/" not in repo:
            return None, 0, "Repositório GitHub inválido."
        path_q = self._quote_path(caminho_repo)
        url = f"{self.API_BASE}/repos/{repo}/contents/{path_q}?ref={urllib.parse.quote(branch)}"
        try:
            status, dados = self._request(url, headers=self._headers(com_token=True, raw=False))
            if status == 200:
                obj = json.loads(dados.decode("utf-8", errors="replace"))
                return str(obj.get("sha") or ""), 200, "OK"
            if status == 404:
                return None, 404, "Não existe"
            return None, status, self._extrair_erro_api(dados, status)
        except Exception as e:
            return None, 0, f"Erro de conexão: {e}"

    def enviar_arquivo(self, caminho_repo: str, conteudo: bytes, mensagem_commit: str) -> tuple[bool, str]:
        repo, branch, token = self._cfg()
        if not repo or "/" not in repo:
            return False, "Configure o repositório GitHub (usuario/repositorio)."
        if not token:
            return False, "Configure o Token do GitHub no Painel ADM para publicar arquivos."

        sha_atual, status_sha, msg_sha = self.obter_sha_arquivo(caminho_repo)
        if status_sha not in (200, 404):
            return False, f"Falha ao consultar '{caminho_repo}' no GitHub: {msg_sha}"

        payload = {
            "message": mensagem_commit,
            "content": base64.b64encode(conteudo).decode("ascii"),
            "branch": branch,
        }
        if sha_atual:
            payload["sha"] = sha_atual

        path_q = self._quote_path(caminho_repo)
        url = f"{self.API_BASE}/repos/{repo}/contents/{path_q}"
        hdrs = self._headers(com_token=True, raw=False)
        hdrs["Content-Type"] = "application/json; charset=utf-8"

        try:
            status, dados = self._request(
                url,
                method="PUT",
                data=json.dumps(payload).encode("utf-8"),
                headers=hdrs,
                timeout=25,
            )
            if status in (200, 201):
                return True, "Enviado para o GitHub com sucesso."
            return False, self._extrair_erro_api(dados, status)
        except Exception as e:
            return False, f"Erro ao enviar para o GitHub: {e}"

    def remover_arquivo(self, caminho_repo: str, mensagem_commit: str) -> tuple[bool, str]:
        repo, branch, token = self._cfg()
        if not repo or not token:
            return False, "Repositório ou token do GitHub não configurado."

        sha_atual, status_sha, msg_sha = self.obter_sha_arquivo(caminho_repo)
        if status_sha == 404:
            return True, "Arquivo já não existia no GitHub."
        if not sha_atual:
            return False, f"Não foi possível localizar arquivo no GitHub: {msg_sha}"

        payload = {"message": mensagem_commit, "sha": sha_atual, "branch": branch}
        path_q = self._quote_path(caminho_repo)
        url = f"{self.API_BASE}/repos/{repo}/contents/{path_q}"
        hdrs = self._headers(com_token=True, raw=False)
        hdrs["Content-Type"] = "application/json; charset=utf-8"

        try:
            status, dados = self._request(
                url,
                method="DELETE",
                data=json.dumps(payload).encode("utf-8"),
                headers=hdrs,
                timeout=20,
            )
            if status in (200, 204):
                return True, "Removido do GitHub com sucesso."
            return False, self._extrair_erro_api(dados, status)
        except Exception as e:
            return False, f"Erro ao remover do GitHub: {e}"

    def listar_pasta(self, caminho_pasta: str) -> tuple[bool, list[dict], str]:
        repo, branch, _ = self._cfg()
        if not repo or "/" not in repo:
            return False, [], "Repositório GitHub não configurado."
        path_q = self._quote_path(caminho_pasta)
        url = f"{self.API_BASE}/repos/{repo}/contents/{path_q}?ref={urllib.parse.quote(branch)}"
        try:
            status, dados = self._request(url, headers=self._headers(com_token=True, raw=False))
            if status == 200:
                itens = json.loads(dados.decode("utf-8", errors="replace"))
                return True, itens if isinstance(itens, list) else [], "OK"
            if status == 404:
                return True, [], "Pasta ainda vazia"
            return False, [], self._extrair_erro_api(dados, status)
        except Exception as e:
            return False, [], f"Sem conexão com o GitHub: {e}"

    def testar_conexao(self) -> tuple[bool, str]:
        repo, branch, token = self._cfg()
        if not repo or "/" not in repo:
            return False, "Informe o repositório no formato usuario/repositorio."
        url = f"{self.API_BASE}/repos/{repo}"
        try:
            status, dados = self._request(url, headers=self._headers(com_token=True, raw=False))
            if status == 200:
                obj = json.loads(dados.decode("utf-8", errors="replace"))
                priv = "Privado" if obj.get("private") else "Público"
                perms = obj.get("permissions") if isinstance(obj.get("permissions"), dict) else {}
                pode_escrever = bool(perms.get("push")) if token else False
                modo_token = "com permissão de publicação (ADM)" if pode_escrever else (
                    "somente leitura" if not token else "token sem permissão de escrita em Contents"
                )
                return True, f"Conectado a '{repo}' ({priv}, branch '{branch}') — {modo_token}."
            return False, self._extrair_erro_api(dados, status)
        except Exception as e:
            return False, f"Falha ao conectar no GitHub: {e}"

    @staticmethod
    def _extrair_erro_api(dados: bytes, status: int) -> str:
        with suppress(Exception):
            obj = json.loads(dados.decode("utf-8", errors="replace"))
            msg = obj.get("message")
            if msg:
                return f"GitHub HTTP {status}: {msg}"
        return f"GitHub HTTP {status}"


# ==============================================================================
# BANCO DE DADOS DE USUÁRIOS (SQLITE + CACHE OFFLINE + SYNC GITHUB / REDE)
# - Senha simples numérica de 4 dígitos (PBKDF2-SHA256 + salt)
# - Novos usuários exigem código de permissão gerado pelo ADM e sempre são 'comum'
# - Cargo 'adm' só pode ser atribuído por outro ADM com acesso ao banco
# ==============================================================================

def _gerar_hash_pin(pin_4_digitos: str, salt_hex: str | None = None) -> tuple[str, str]:
    salt = salt_hex or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256",
        pin_4_digitos.encode("utf-8"),
        bytes.fromhex(salt),
        120_000,
    ).hex()
    return digest, salt


def _verificar_hash_pin(pin_4_digitos: str, hash_salvo: str, salt_hex: str) -> bool:
    try:
        calc, _ = _gerar_hash_pin(pin_4_digitos, salt_hex)
        return hmac.compare_digest(calc, hash_salvo)
    except Exception:
        return False


class GerenciadorUsuariosDB:
    """
    Gerencia usuários e códigos de permissão.
    - Se houver pasta de rede local configurada, usa o banco compartilhado da LAN + cache local.
    - Com GitHub configurado, o ADM publica o banco atualizado no GitHub e os demais
      computadores baixam automaticamente o banco mais recente para cache local (offline-first).
    """

    def __init__(self, obter_pasta_rede_cb, sync_github: SincronizadorGitHub | None = None):
        self._obter_pasta_rede = obter_pasta_rede_cb
        self._sync_github = sync_github
        self._lock = threading.Lock()
        self._ultimo_sync_cache = 0.0
        self._ultimo_sha_github = ""

    def vincular_sync_github(self, sync_github: SincronizadorGitHub):
        self._sync_github = sync_github

    def _caminho_db_rede(self) -> str | None:
        pasta_rede = (self._obter_pasta_rede() or "").strip()
        if not pasta_rede:
            return None
        return os.path.join(pasta_rede, REDE_DB_NOME)

    def rede_db_disponivel(self) -> bool:
        pasta_rede = (self._obter_pasta_rede() or "").strip()
        if not pasta_rede:
            return False
        try:
            return os.path.isdir(pasta_rede)
        except OSError:
            return False

    def obter_caminho_db_ativo(self, exigir_escrita: bool = False) -> tuple[str | None, bool]:
        pasta_rede = (self._obter_pasta_rede() or "").strip()
        if pasta_rede:
            if self.rede_db_disponivel():
                return os.path.join(pasta_rede, REDE_DB_NOME), True
            if exigir_escrita:
                return None, False
            if os.path.isfile(ARQUIVO_DB_LOCAL):
                return ARQUIVO_DB_LOCAL, False
            return None, False

        os.makedirs(PASTA_MODULOS, exist_ok=True)
        return ARQUIVO_DB_LOCAL, False

    def _conectar(self, caminho_db: str) -> sqlite3.Connection:
        pasta = os.path.dirname(caminho_db)
        if pasta:
            os.makedirs(pasta, exist_ok=True)
        conn = sqlite3.connect(caminho_db, timeout=8.0)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=DELETE;")
        conn.execute("PRAGMA busy_timeout=8000;")
        conn.execute("PRAGMA foreign_keys=ON;")
        return conn

    def garantir_schema(self, caminho_db: str) -> bool:
        with self._conectar(caminho_db) as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS usuarios (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    nome_completo TEXT NOT NULL,
                    nome_norm TEXT NOT NULL UNIQUE,
                    senha_hash TEXT NOT NULL,
                    senha_salt TEXT NOT NULL,
                    cargo TEXT NOT NULL DEFAULT 'comum' CHECK(cargo IN ('comum', 'adm')),
                    ativo INTEGER NOT NULL DEFAULT 1,
                    criado_em TEXT NOT NULL,
                    atualizado_em TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS codigos_permissao (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    codigo TEXT NOT NULL UNIQUE,
                    criado_por TEXT NOT NULL,
                    criado_em TEXT NOT NULL,
                    usado_por TEXT DEFAULT NULL,
                    usado_em TEXT DEFAULT NULL,
                    ativo INTEGER NOT NULL DEFAULT 1
                );
                """
            )
            row = conn.execute("SELECT COUNT(*) AS qtd FROM usuarios").fetchone()
            criou_padrao = False
            if row and int(row["qtd"]) == 0:
                agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                pin_hash, pin_salt = _gerar_hash_pin("0000")
                conn.execute(
                    """
                    INSERT INTO usuarios (nome_completo, nome_norm, senha_hash, senha_salt, cargo, ativo, criado_em, atualizado_em)
                    VALUES (?, ?, ?, ?, 'adm', 1, ?, ?)
                    """,
                    ("Administrador", normalizar_nome_usuario("Administrador"), pin_hash, pin_salt, agora, agora),
                )
                criou_padrao = True
            conn.commit()
            return criou_padrao

    def sincronizar_cache_local(self, forcar: bool = False):
        agora = time.monotonic()
        if not forcar and (agora - self._ultimo_sync_cache) < 20.0:
            return
        caminho_rede = self._caminho_db_rede()
        if not caminho_rede or not os.path.isfile(caminho_rede):
            return
        with suppress(Exception):
            os.makedirs(PASTA_MODULOS, exist_ok=True)
            tmp_dst = f"{ARQUIVO_DB_LOCAL}.{os.getpid()}.tmp"
            shutil.copy2(caminho_rede, tmp_dst)
            os.replace(tmp_dst, ARQUIVO_DB_LOCAL)
            self._ultimo_sync_cache = agora

    def sincronizar_com_github_baixar(self, sha_remoto: str = "") -> bool:
        """Baixa o banco de usuários publicado pelo ADM no GitHub para o cache local."""
        if self._sync_github is None or not self._sync_github.esta_configurado():
            return False
        if self.rede_db_disponivel():
            return False
        if sha_remoto and sha_remoto == self._ultimo_sha_github and os.path.isfile(ARQUIVO_DB_LOCAL):
            return False

        with self._lock:
            sha_local = calcular_sha256_arquivo(ARQUIVO_DB_LOCAL) if os.path.isfile(ARQUIVO_DB_LOCAL) else ""
            if sha_remoto and sha_local == sha_remoto:
                self._ultimo_sha_github = sha_remoto
                return False
            ok, _msg = self._sync_github.baixar_db_usuarios(ARQUIVO_DB_LOCAL)
            if ok and os.path.isfile(ARQUIVO_DB_LOCAL):
                self._ultimo_sha_github = sha_remoto or calcular_sha256_arquivo(ARQUIVO_DB_LOCAL)
                return True
            return False

    def _publicar_db_github_async(self, caminho_db: str, admin: UsuarioInfo | None):
        if self._sync_github is None or not self._sync_github.pode_publicar():
            return

        def _worker():
            with suppress(Exception):
                ok, _ = self._sync_github.publicar_db_usuarios(caminho_db, admin)
                if ok and os.path.isfile(caminho_db):
                    self._ultimo_sha_github = calcular_sha256_arquivo(caminho_db)

        threading.Thread(target=_worker, daemon=True).start()

    def preparar_banco_se_possivel(self) -> tuple[bool, str]:
        with self._lock:
            caminho_db, eh_rede = self.obter_caminho_db_ativo(exigir_escrita=False)
            if not caminho_db:
                return False, "Rede indisponível e nenhum cache local de usuários encontrado."
            try:
                if not eh_rede and not os.path.isfile(caminho_db) and self._sync_github and self._sync_github.esta_configurado():
                    self._sync_github.baixar_db_usuarios(caminho_db)
                if eh_rede or not (self._obter_pasta_rede() or "").strip():
                    self.garantir_schema(caminho_db)
                    if eh_rede:
                        self.sincronizar_cache_local(forcar=True)
                return True, caminho_db
            except Exception as e:
                return False, f"Falha ao preparar banco de usuários: {e}"

    def listar_nomes_usuarios_ativos(self) -> list[str]:
        with self._lock:
            caminho_db, eh_rede = self.obter_caminho_db_ativo(exigir_escrita=False)
            if not caminho_db or not os.path.isfile(caminho_db):
                return []
            try:
                if eh_rede or not (self._obter_pasta_rede() or "").strip():
                    self.garantir_schema(caminho_db)
                with self._conectar(caminho_db) as conn:
                    rows = conn.execute(
                        "SELECT nome_completo FROM usuarios WHERE ativo = 1 ORDER BY nome_completo COLLATE NOCASE"
                    ).fetchall()
                return [str(r["nome_completo"]) for r in rows]
            except Exception:
                return []

    def autenticar(self, nome_completo: str, senha_4d: str) -> tuple[UsuarioInfo | None, str]:
        nome_limpo = " ".join((nome_completo or "").strip().split())
        pin = (senha_4d or "").strip()
        if not nome_limpo:
            return None, "Informe o seu nome completo."
        if not RE_SENHA_4_DIGITOS.match(pin):
            return None, "A senha deve conter exatamente 4 dígitos numéricos."

        with self._lock:
            caminho_db, eh_rede = self.obter_caminho_db_ativo(exigir_escrita=False)
            if not caminho_db:
                return None, "Sem conexão com o banco de dados e sem cache offline disponível."
            try:
                if eh_rede or not (self._obter_pasta_rede() or "").strip():
                    self.garantir_schema(caminho_db)
                with self._conectar(caminho_db) as conn:
                    row = conn.execute(
                        "SELECT * FROM usuarios WHERE nome_norm = ?",
                        (normalizar_nome_usuario(nome_limpo),),
                    ).fetchone()
                if row is None:
                    return None, "Usuário não encontrado. Verifique o nome completo."
                if not int(row["ativo"]):
                    return None, "Este usuário está desativado. Procure um ADM."
                if not _verificar_hash_pin(pin, str(row["senha_hash"]), str(row["senha_salt"])):
                    return None, "Senha numérica incorreta."

                if eh_rede:
                    self.sincronizar_cache_local()

                usuario = UsuarioInfo(
                    id=int(row["id"]),
                    nome_completo=str(row["nome_completo"]),
                    cargo=str(row["cargo"]),
                    ativo=bool(row["ativo"]),
                    criado_em=str(row["criado_em"]),
                )
                origem = "rede" if eh_rede else ("local/GitHub" if self._sync_github and self._sync_github.esta_configurado() else "local")
                return usuario, f"Login realizado ({origem})."
            except Exception as e:
                return None, f"Erro ao autenticar: {e}"

    def cadastrar_usuario_comum(
        self,
        nome_completo: str,
        senha_4d: str,
        codigo_permissao: str,
    ) -> tuple[UsuarioInfo | None, str]:
        """Registra novo usuário usando código do ADM. Sempre entra como cargo 'comum'."""
        nome_limpo = " ".join((nome_completo or "").strip().split())
        pin = (senha_4d or "").strip()
        codigo = (codigo_permissao or "").strip().upper()

        if len(nome_limpo) < 3 or " " not in nome_limpo:
            return None, "Informe o seu nome completo (nome e sobrenome)."
        if not RE_SENHA_4_DIGITOS.match(pin):
            return None, "A senha deve conter exatamente 4 dígitos numéricos."
        if not codigo:
            return None, "Informe o código de permissão gerado pelo ADM."

        # Tenta atualizar banco do GitHub antes de validar o código de permissão
        self.sincronizar_com_github_baixar()

        with self._lock:
            caminho_db, eh_rede = self.obter_caminho_db_ativo(exigir_escrita=True)
            if not caminho_db:
                return None, "Sem acesso ao banco de dados configurado."
            try:
                self.garantir_schema(caminho_db)
                nome_norm = normalizar_nome_usuario(nome_limpo)
                agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                pin_hash, pin_salt = _gerar_hash_pin(pin)

                with self._conectar(caminho_db) as conn:
                    cod_row = conn.execute(
                        "SELECT * FROM codigos_permissao WHERE codigo = ?",
                        (codigo,),
                    ).fetchone()
                    if cod_row is None or not int(cod_row["ativo"]):
                        return None, "Código de permissão inválido, revogado ou ainda não sincronizado."
                    if cod_row["usado_por"]:
                        return None, "Este código de permissão já foi utilizado."

                    ja_existe = conn.execute(
                        "SELECT id FROM usuarios WHERE nome_norm = ?",
                        (nome_norm,),
                    ).fetchone()
                    if ja_existe is not None:
                        return None, "Já existe um usuário cadastrado com este nome completo."

                    cur = conn.execute(
                        """
                        INSERT INTO usuarios (nome_completo, nome_norm, senha_hash, senha_salt, cargo, ativo, criado_em, atualizado_em)
                        VALUES (?, ?, ?, ?, 'comum', 1, ?, ?)
                        """,
                        (nome_limpo, nome_norm, pin_hash, pin_salt, agora, agora),
                    )
                    novo_id = int(cur.lastrowid)
                    conn.execute(
                        """
                        UPDATE codigos_permissao
                           SET usado_por = ?, usado_em = ?, ativo = 0
                         WHERE id = ?
                        """,
                        (nome_limpo, agora, int(cod_row["id"])),
                    )
                    conn.commit()

                if eh_rede:
                    self.sincronizar_cache_local(forcar=True)
                self._publicar_db_github_async(caminho_db, None)

                return (
                    UsuarioInfo(
                        id=novo_id,
                        nome_completo=nome_limpo,
                        cargo="comum",
                        ativo=True,
                        criado_em=agora,
                    ),
                    "Usuário comum cadastrado com sucesso!",
                )
            except sqlite3.IntegrityError:
                return None, "Já existe um usuário com esse nome completo."
            except Exception as e:
                return None, f"Erro ao cadastrar usuário: {e}"

    def gerar_codigo_permissao(self, admin: UsuarioInfo | None) -> tuple[str | None, str]:
        if admin is None or not admin.eh_adm:
            return None, "Apenas usuários ADM podem gerar códigos de permissão."

        with self._lock:
            caminho_db, eh_rede = self.obter_caminho_db_ativo(exigir_escrita=True)
            if not caminho_db:
                return None, "Sem acesso de escrita ao banco de dados."
            try:
                self.garantir_schema(caminho_db)
                agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                alfabeto = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
                codigo = ""
                with self._conectar(caminho_db) as conn:
                    for _ in range(10):
                        bloco1 = "".join(secrets.choice(alfabeto) for _ in range(4))
                        bloco2 = "".join(secrets.choice(alfabeto) for _ in range(4))
                        cand = f"{bloco1}-{bloco2}"
                        existe = conn.execute("SELECT 1 FROM codigos_permissao WHERE codigo = ?", (cand,)).fetchone()
                        if not existe:
                            codigo = cand
                            break
                    if not codigo:
                        return None, "Não foi possível gerar um código único. Tente novamente."
                    conn.execute(
                        """
                        INSERT INTO codigos_permissao (codigo, criado_por, criado_em, ativo)
                        VALUES (?, ?, ?, 1)
                        """,
                        (codigo, admin.nome_completo, agora),
                    )
                    conn.commit()

                if eh_rede:
                    self.sincronizar_cache_local(forcar=True)
                self._publicar_db_github_async(caminho_db, admin)
                return codigo, "Código gerado e sincronizado."
            except Exception as e:
                return None, f"Erro ao gerar código: {e}"

    def listar_codigos_permissao(self) -> list[dict]:
        with self._lock:
            caminho_db, _ = self.obter_caminho_db_ativo(exigir_escrita=False)
            if not caminho_db or not os.path.isfile(caminho_db):
                return []
            try:
                with self._conectar(caminho_db) as conn:
                    rows = conn.execute(
                        "SELECT * FROM codigos_permissao ORDER BY id DESC LIMIT 100"
                    ).fetchall()
                return [dict(r) for r in rows]
            except Exception:
                return []

    def revogar_codigo_permissao(self, admin: UsuarioInfo | None, codigo_id: int) -> tuple[bool, str]:
        if admin is None or not admin.eh_adm:
            return False, "Permissão negada."
        with self._lock:
            caminho_db, eh_rede = self.obter_caminho_db_ativo(exigir_escrita=True)
            if not caminho_db:
                return False, "Sem acesso de escrita ao banco de dados."
            try:
                with self._conectar(caminho_db) as conn:
                    conn.execute(
                        "UPDATE codigos_permissao SET ativo = 0 WHERE id = ? AND usado_por IS NULL",
                        (int(codigo_id),),
                    )
                    conn.commit()
                if eh_rede:
                    self.sincronizar_cache_local(forcar=True)
                self._publicar_db_github_async(caminho_db, admin)
                return True, "Código revogado."
            except Exception as e:
                return False, f"Erro ao revogar código: {e}"

    def listar_usuarios(self) -> list[UsuarioInfo]:
        with self._lock:
            caminho_db, eh_rede = self.obter_caminho_db_ativo(exigir_escrita=False)
            if not caminho_db or not os.path.isfile(caminho_db):
                return []
            try:
                if eh_rede or not (self._obter_pasta_rede() or "").strip():
                    self.garantir_schema(caminho_db)
                with self._conectar(caminho_db) as conn:
                    rows = conn.execute(
                        "SELECT id, nome_completo, cargo, ativo, criado_em FROM usuarios ORDER BY cargo ASC, nome_completo COLLATE NOCASE"
                    ).fetchall()
                return [
                    UsuarioInfo(
                        id=int(r["id"]),
                        nome_completo=str(r["nome_completo"]),
                        cargo=str(r["cargo"]),
                        ativo=bool(r["ativo"]),
                        criado_em=str(r["criado_em"]),
                    )
                    for r in rows
                ]
            except Exception:
                return []

    def atualizar_usuario_por_adm(
        self,
        admin: UsuarioInfo | None,
        user_id: int,
        novo_nome: str,
        nova_senha_4d: str | None = None,
        ativo: bool = True,
        novo_cargo: str | None = None,
    ) -> tuple[bool, str]:
        if admin is None or not admin.eh_adm:
            return False, "Apenas usuários ADM podem modificar informações de usuários."

        nome_limpo = " ".join((novo_nome or "").strip().split())
        if len(nome_limpo) < 3:
            return False, "O nome completo deve ter ao menos 3 caracteres."

        pin_limpo = (nova_senha_4d or "").strip()
        if pin_limpo and not RE_SENHA_4_DIGITOS.match(pin_limpo):
            return False, "A nova senha deve conter exatamente 4 dígitos numéricos."

        if novo_cargo is not None and novo_cargo not in ("comum", "adm"):
            return False, "Cargo inválido."

        with self._lock:
            caminho_db, eh_rede = self.obter_caminho_db_ativo(exigir_escrita=True)
            if not caminho_db:
                return False, "Sem acesso direto de escrita ao banco de dados."
            try:
                self.garantir_schema(caminho_db)
                agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                nome_norm = normalizar_nome_usuario(nome_limpo)

                with self._conectar(caminho_db) as conn:
                    atual = conn.execute("SELECT * FROM usuarios WHERE id = ?", (int(user_id),)).fetchone()
                    if atual is None:
                        return False, "Usuário não encontrado."

                    conflito = conn.execute(
                        "SELECT id FROM usuarios WHERE nome_norm = ? AND id <> ?",
                        (nome_norm, int(user_id)),
                    ).fetchone()
                    if conflito is not None:
                        return False, "Já existe outro usuário cadastrado com este nome."

                    cargo_final = novo_cargo if novo_cargo is not None else str(atual["cargo"])

                    if str(atual["cargo"]) == "adm" and (cargo_final != "adm" or not ativo):
                        outros_adms = conn.execute(
                            "SELECT COUNT(*) AS qtd FROM usuarios WHERE cargo = 'adm' AND ativo = 1 AND id <> ?",
                            (int(user_id),),
                        ).fetchone()
                        if not outros_adms or int(outros_adms["qtd"]) == 0:
                            return False, "Não é possível remover ou desativar o único ADM ativo do banco de dados."

                    if pin_limpo:
                        pin_hash, pin_salt = _gerar_hash_pin(pin_limpo)
                        conn.execute(
                            """
                            UPDATE usuarios
                               SET nome_completo = ?, nome_norm = ?, senha_hash = ?, senha_salt = ?,
                                   cargo = ?, ativo = ?, atualizado_em = ?
                             WHERE id = ?
                            """,
                            (nome_limpo, nome_norm, pin_hash, pin_salt, cargo_final, 1 if ativo else 0, agora, int(user_id)),
                        )
                    else:
                        conn.execute(
                            """
                            UPDATE usuarios
                               SET nome_completo = ?, nome_norm = ?, cargo = ?, ativo = ?, atualizado_em = ?
                             WHERE id = ?
                            """,
                            (nome_limpo, nome_norm, cargo_final, 1 if ativo else 0, agora, int(user_id)),
                        )
                    conn.commit()

                if eh_rede:
                    self.sincronizar_cache_local(forcar=True)
                self._publicar_db_github_async(caminho_db, admin)
                return True, "Dados do usuário atualizados com sucesso."
            except Exception as e:
                return False, f"Erro ao atualizar usuário: {e}"


# ==============================================================================
# SINCRONIZADOR GITHUB (CATÁLOGO ONLINE + DOWNLOAD/ATUALIZAÇÃO INDIVIDUAL)
# ==============================================================================

class SincronizadorGitHub:
    """
    Gerencia o catálogo de módulos na internet usando apenas um repositório GitHub:
    - Todos (inclusive sem login e sem token) consultam o catálogo, baixam novos
      módulos individualmente e atualizam cada módulo de forma individual.
    - Apenas o ADM (com token configurado) publica, atualiza ou remove módulos
      e publica novas versões da Central no GitHub.
    - Sem internet, retorna modo offline silenciosamente e tudo local segue rodando.
    """

    def __init__(self, obter_cfg_github_cb):
        self._obter_cfg = obter_cfg_github_cb
        self.gh = GitHubClient(obter_cfg_github_cb)
        self._lock = threading.Lock()

    def _cfg(self) -> tuple[str, str, str]:
        repo, branch, token = self._obter_cfg()
        return (
            normalizar_repo_github(repo),
            (branch or GITHUB_BRANCH_PADRAO).strip() or GITHUB_BRANCH_PADRAO,
            (token or "").strip(),
        )

    def esta_configurado(self) -> bool:
        repo, _, _ = self._cfg()
        return bool(repo and "/" in repo)

    def pode_publicar(self) -> bool:
        repo, _, token = self._cfg()
        return bool(repo and "/" in repo and token)

    def testar_conexao(self) -> tuple[bool, str]:
        return self.gh.testar_conexao()

    def _manifesto_vazio(self) -> dict:
        return {
            "schema_versao": 2,
            "atualizado_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "publicado_por": "",
            "db_usuarios_sha256": "",
            "central": {
                "versao": APP_VERSAO,
                "arquivo": "",
                "sha256": "",
                "notas": "",
                "atualizado_em": "",
            },
            "modulos": {},
        }

    def ler_manifesto(self) -> tuple[bool, dict | None, str]:
        if not self.esta_configurado():
            return False, None, "Repositório GitHub não configurado (modo offline)."

        ok, dados_bytes, msg = self.gh.baixar_bytes_arquivo(GITHUB_MANIFESTO_CAMINHO)
        if ok:
            try:
                obj = json.loads(dados_bytes.decode("utf-8"))
                if isinstance(obj, dict):
                    return True, obj, "Conectado ao GitHub."
            except Exception as e:
                return False, None, f"Manifesto inválido no GitHub: {e}"

        # Se manifesto.json ainda não existir (404), tenta listar a pasta modulos/ diretamente
        if "404" in msg:
            ok_dir, itens, msg_dir = self.gh.listar_pasta(GITHUB_PASTA_MODULOS)
            if ok_dir:
                man = self._manifesto_vazio()
                for it in itens:
                    if isinstance(it, dict) and it.get("type") == "file":
                        nome_arq = str(it.get("name") or "")
                        if nome_arq.lower().endswith(".py") and not nome_arq.startswith("_"):
                            man["modulos"][nome_arq] = {
                                "arquivo": nome_arq,
                                "nome": os.path.splitext(nome_arq)[0].replace("_", " ").title(),
                                "descricao": "Módulo disponível no GitHub.",
                                "icone": "⚙️",
                                "cor": "#1D74D8",
                                "sha256": "",
                                "tamanho": int(it.get("size") or 0),
                                "atualizado_em": "",
                                "publicado_por": "GitHub",
                            }
                return True, man, "Conectado ao GitHub (sem manifesto ainda)."
            return False, None, msg_dir

        return False, None, msg

    def verificar_atualizacoes(self) -> ResumoAtualizacaoRede:
        if not self.esta_configurado():
            return ResumoAtualizacaoRede(
                conectado=False,
                mensagem="Repositório GitHub não configurado (modo offline).",
                catalogo=[],
            )

        ok, manifesto, msg = self.ler_manifesto()
        if not ok or manifesto is None:
            return ResumoAtualizacaoRede(
                conectado=False,
                mensagem=msg,
                catalogo=[],
            )

        # 1. Central
        central_meta = manifesto.get("central") if isinstance(manifesto.get("central"), dict) else {}
        versao_rede = str(central_meta.get("versao") or "").strip()
        arq_central = str(central_meta.get("arquivo") or "").strip()
        notas_central = str(central_meta.get("notas") or "").strip()
        central_disponivel = (
            bool(versao_rede)
            and bool(arq_central)
            and comparar_versoes(versao_rede, APP_VERSAO) > 0
        )

        # 2. Catálogo individual de módulos
        modulos_rede = manifesto.get("modulos") if isinstance(manifesto.get("modulos"), dict) else {}
        catalogo: list[ModuloCatalogoItem] = []

        for nome_arq, meta in modulos_rede.items():
            if not isinstance(nome_arq, str) or not nome_arq.lower().endswith(".py") or nome_arq.startswith("_"):
                continue
            m_dict = meta if isinstance(meta, dict) else {}
            sha_rede = str(m_dict.get("sha256") or "")
            caminho_local = os.path.join(PASTA_MODULOS, nome_arq)

            if not os.path.isfile(caminho_local):
                status = "disponivel"
            else:
                try:
                    sha_local = calcular_sha256_arquivo(caminho_local)
                except OSError:
                    sha_local = ""
                status = "atualizacao" if (sha_rede and sha_local != sha_rede) else "atualizado"

            catalogo.append(
                ModuloCatalogoItem(
                    arquivo=nome_arq,
                    nome=str(m_dict.get("nome") or os.path.splitext(nome_arq)[0].replace("_", " ").title()),
                    descricao=str(m_dict.get("descricao") or "Módulo Python disponível na internet."),
                    icone=str(m_dict.get("icone") or "⚙️"),
                    cor=validar_cor_hex(m_dict.get("cor"), "#1D74D8"),
                    sha256=sha_rede,
                    tamanho=int(m_dict.get("tamanho") or 0),
                    atualizado_em=str(m_dict.get("atualizado_em") or ""),
                    publicado_por=str(m_dict.get("publicado_por") or ""),
                    status=status,
                )
            )

        ordem_status = {"atualizacao": 0, "disponivel": 1, "atualizado": 2}
        catalogo.sort(key=lambda x: (ordem_status.get(x.status, 9), normalizar_texto(x.nome)))

        return ResumoAtualizacaoRede(
            conectado=True,
            mensagem="Conectado ao GitHub.",
            central_disponivel=central_disponivel,
            central_versao_rede=versao_rede,
            central_arquivo_rede=arq_central,
            central_notas=notas_central,
            catalogo=catalogo,
            manifesto_atualizado_em=str(manifesto.get("atualizado_em") or ""),
            publicado_por=str(manifesto.get("publicado_por") or ""),
            db_usuarios_sha256=str(manifesto.get("db_usuarios_sha256") or ""),
        )

    def baixar_modulo_individual(self, arquivo_ou_item: ModuloCatalogoItem | str) -> tuple[bool, str]:
        """Baixa ou atualiza um ÚNICO módulo diretamente do GitHub (livre para qualquer usuário)."""
        nome_arq = arquivo_ou_item.arquivo if isinstance(arquivo_ou_item, ModuloCatalogoItem) else str(arquivo_ou_item)
        nome_arq = os.path.basename(nome_arq)
        if not nome_arq.lower().endswith(".py") or nome_arq.startswith("_"):
            return False, "Nome de módulo inválido."

        caminho_repo = f"{GITHUB_PASTA_MODULOS}/{nome_arq}"
        ok, dados, msg = self.gh.baixar_bytes_arquivo(caminho_repo)
        if not ok:
            return False, f"Erro ao baixar '{nome_arq}': {msg}"

        try:
            os.makedirs(PASTA_MODULOS, exist_ok=True)
            destino = os.path.join(PASTA_MODULOS, nome_arq)
            ja_existia = os.path.isfile(destino)
            tmp_dst = f"{destino}.{os.getpid()}.tmp"
            with open(tmp_dst, "wb") as f:
                f.write(dados)
            os.replace(tmp_dst, destino)
            invalidar_cache_modulo(destino)
            acao = "atualizado" if ja_existia else "baixado"
            return True, f"Módulo '{nome_arq}' {acao} com sucesso!"
        except Exception as e:
            return False, f"Erro ao salvar '{nome_arq}': {e}"

    def baixar_varios_modulos(self, nomes_arquivos: list[str] | None = None) -> tuple[int, list[str], str]:
        resumo = self.verificar_atualizacoes()
        if not resumo.conectado:
            return 0, [], resumo.mensagem

        if nomes_arquivos is None:
            alvos = [m.arquivo for m in resumo.modulos_atualizados]
        else:
            alvos = list(nomes_arquivos)

        if not alvos:
            return 0, [], "Nenhum módulo pendente para atualizar."

        baixados: list[str] = []
        erros: list[str] = []
        for arq in alvos:
            ok, msg = self.baixar_modulo_individual(arq)
            if ok:
                baixados.append(arq)
            else:
                erros.append(msg)

        if erros:
            return len(baixados), baixados, f"Concluídos: {len(baixados)}. Falhas: {'; '.join(erros[:2])}"
        return len(baixados), baixados, f"{len(baixados)} módulo(s) atualizado(s) com sucesso!"

    def baixar_atualizacao_central(self) -> tuple[bool, str, str | None]:
        resumo = self.verificar_atualizacoes()
        if not resumo.conectado:
            return False, resumo.mensagem, None
        if not resumo.central_disponivel or not resumo.central_arquivo_rede:
            return False, "A Central já está na versão mais recente.", None

        caminho_repo = f"{GITHUB_PASTA_CENTRAL}/{resumo.central_arquivo_rede}"
        ok, dados, msg = self.gh.baixar_bytes_arquivo(caminho_repo)
        if not ok:
            return False, f"Falha ao baixar Central: {msg}", None

        try:
            eh_frozen = getattr(sys, "frozen", False)
            destino_atual = os.path.abspath(sys.executable if eh_frozen else __file__)
            pasta_atual = os.path.dirname(destino_atual)

            if not eh_frozen and resumo.central_arquivo_rede.lower().endswith(".py") and destino_atual.lower().endswith(".py"):
                backup = f"{destino_atual}.bak"
                with suppress(Exception):
                    shutil.copy2(destino_atual, backup)
                tmp_dst = f"{destino_atual}.{os.getpid()}.tmp"
                with open(tmp_dst, "wb") as f:
                    f.write(dados)
                os.replace(tmp_dst, destino_atual)
                return (
                    True,
                    f"Central atualizada para v{resumo.central_versao_rede}! Reinicie a Central para aplicar.",
                    destino_atual,
                )

            destino_novo = os.path.join(pasta_atual, resumo.central_arquivo_rede)
            if os.path.abspath(destino_novo) == destino_atual:
                base, ext = os.path.splitext(resumo.central_arquivo_rede)
                destino_novo = os.path.join(pasta_atual, f"{base}_v{resumo.central_versao_rede}{ext}")
            with open(destino_novo, "wb") as f:
                f.write(dados)
            return (
                True,
                f"Nova versão v{resumo.central_versao_rede} baixada em:\n{destino_novo}",
                destino_novo,
            )
        except Exception as e:
            return False, f"Erro ao gravar nova versão da Central: {e}", None

    def inicializar_repositorio(self, admin: UsuarioInfo | None) -> tuple[bool, str]:
        if admin is None or not admin.eh_adm:
            return False, "Apenas ADM pode inicializar o repositório GitHub."
        ok_man, man, _ = self.ler_manifesto()
        if ok_man and man is not None:
            # Garante que manifesto.json exista fisicamente no repositório
            sha, status, _ = self.gh.obter_sha_arquivo(GITHUB_MANIFESTO_CAMINHO)
            if status == 200 and sha:
                return True, "Repositório GitHub conectado e pronto!"
        man = man or self._manifesto_vazio()
        man["atualizado_em"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        man["publicado_por"] = admin.nome_completo
        conteudo = json.dumps(man, ensure_ascii=False, indent=2).encode("utf-8")
        return self.gh.enviar_arquivo(
            GITHUB_MANIFESTO_CAMINHO,
            conteudo,
            f"Inicializar manifesto da Central por {admin.nome_completo}",
        )

    def publicar_modulo_na_internet(self, caminho_local: str, admin: UsuarioInfo | None) -> tuple[bool, str]:
        """Publica ou atualiza um único módulo no GitHub (somente ADM)."""
        if admin is None or not admin.eh_adm:
            return False, "Apenas ADM pode publicar módulos na internet."
        if not os.path.isfile(caminho_local):
            return False, "Arquivo local do módulo não encontrado."
        if not self.pode_publicar():
            return False, "Configure o repositório e o Token do GitHub no Painel ADM."

        with self._lock:
            nome_arq = os.path.basename(caminho_local)
            try:
                with open(caminho_local, "rb") as f:
                    dados_mod = f.read()
            except OSError as e:
                return False, f"Erro ao ler arquivo local: {e}"

            ok_up, msg_up = self.gh.enviar_arquivo(
                f"{GITHUB_PASTA_MODULOS}/{nome_arq}",
                dados_mod,
                f"Publicar módulo {nome_arq} por {admin.nome_completo}",
            )
            if not ok_up:
                return False, f"Falha ao enviar '{nome_arq}': {msg_up}"

            ok_m, manifesto, _ = self.ler_manifesto()
            manifesto = manifesto if (ok_m and manifesto) else self._manifesto_vazio()
            if not isinstance(manifesto.get("modulos"), dict):
                manifesto["modulos"] = {}

            mod_info = inspecionar_modulo(caminho_local)
            agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            manifesto["modulos"][nome_arq] = {
                "arquivo": nome_arq,
                "nome": mod_info.nome,
                "descricao": mod_info.descricao,
                "icone": mod_info.icone,
                "cor": mod_info.cor,
                "sha256": calcular_sha256_bytes(dados_mod),
                "tamanho": len(dados_mod),
                "atualizado_em": agora,
                "publicado_por": admin.nome_completo,
            }
            manifesto["atualizado_em"] = agora
            manifesto["publicado_por"] = admin.nome_completo

            ok_man, msg_man = self.gh.enviar_arquivo(
                GITHUB_MANIFESTO_CAMINHO,
                json.dumps(manifesto, ensure_ascii=False, indent=2).encode("utf-8"),
                f"Atualizar manifesto ({nome_arq}) por {admin.nome_completo}",
            )
            if not ok_man:
                return False, f"Módulo enviado, mas erro ao atualizar manifesto: {msg_man}"
            return True, f"Módulo '{mod_info.nome}' publicado no GitHub!"

    def publicar_todos_modulos_na_internet(self, admin: UsuarioInfo | None) -> tuple[int, str]:
        """Publica no GitHub todos os módulos locais novos ou alterados (somente ADM)."""
        if admin is None or not admin.eh_adm:
            return 0, "Apenas ADM pode publicar módulos no GitHub."
        if not self.pode_publicar():
            return 0, "Configure o repositório e o Token do GitHub no Painel ADM."

        with self._lock:
            ok_m, manifesto, _ = self.ler_manifesto()
            manifesto = manifesto if (ok_m and manifesto) else self._manifesto_vazio()
            if not isinstance(manifesto.get("modulos"), dict):
                manifesto["modulos"] = {}

            publicados = 0
            erros: list[str] = []
            agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            try:
                with os.scandir(PASTA_MODULOS) as it:
                    entradas = [
                        e for e in it
                        if e.is_file() and e.name.lower().endswith(".py") and not e.name.startswith("_")
                    ]
            except OSError as e:
                return 0, f"Erro ao ler pasta local: {e}"

            for entry in entradas:
                try:
                    with open(entry.path, "rb") as f:
                        dados_mod = f.read()
                    sha_novo = calcular_sha256_bytes(dados_mod)
                    meta_ant = manifesto["modulos"].get(entry.name)
                    if isinstance(meta_ant, dict) and meta_ant.get("sha256") == sha_novo:
                        continue
                    ok_up, msg_up = self.gh.enviar_arquivo(
                        f"{GITHUB_PASTA_MODULOS}/{entry.name}",
                        dados_mod,
                        f"Publicar módulo {entry.name} por {admin.nome_completo}",
                    )
                    if ok_up:
                        mod_info = inspecionar_modulo(entry.path)
                        manifesto["modulos"][entry.name] = {
                            "arquivo": entry.name,
                            "nome": mod_info.nome,
                            "descricao": mod_info.descricao,
                            "icone": mod_info.icone,
                            "cor": mod_info.cor,
                            "sha256": sha_novo,
                            "tamanho": len(dados_mod),
                            "atualizado_em": agora,
                            "publicado_por": admin.nome_completo,
                        }
                        publicados += 1
                    else:
                        erros.append(f"{entry.name}: {msg_up}")
                except Exception as e:
                    erros.append(f"{entry.name}: {e}")

            if publicados > 0:
                manifesto["atualizado_em"] = agora
                manifesto["publicado_por"] = admin.nome_completo
                ok_man, msg_man = self.gh.enviar_arquivo(
                    GITHUB_MANIFESTO_CAMINHO,
                    json.dumps(manifesto, ensure_ascii=False, indent=2).encode("utf-8"),
                    f"Atualizar manifesto ({publicados} módulos) por {admin.nome_completo}",
                )
                if not ok_man:
                    return publicados, f"Enviados {publicados}, mas erro no manifesto: {msg_man}"

            if erros:
                return publicados, f"Publicados: {publicados}. Falhas: {'; '.join(erros[:2])}"
            if publicados == 0:
                return 0, "Todos os módulos locais já estavam sincronizados com o GitHub."
            return publicados, f"{publicados} módulo(s) publicado(s) no GitHub com sucesso!"

    def remover_modulo_da_internet(self, nome_arq: str, admin: UsuarioInfo | None) -> tuple[bool, str]:
        if admin is None or not admin.eh_adm:
            return False, "Apenas ADM pode remover módulos do GitHub."
        if not self.pode_publicar():
            return False, "Removido apenas localmente (GitHub/Token não configurado)."

        with self._lock:
            self.gh.remover_arquivo(
                f"{GITHUB_PASTA_MODULOS}/{nome_arq}",
                f"Remover módulo {nome_arq} por {admin.nome_completo}",
            )
            ok_m, manifesto, _ = self.ler_manifesto()
            if ok_m and manifesto and isinstance(manifesto.get("modulos"), dict):
                manifesto["modulos"].pop(nome_arq, None)
                manifesto["atualizado_em"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                manifesto["publicado_por"] = admin.nome_completo
                self.gh.enviar_arquivo(
                    GITHUB_MANIFESTO_CAMINHO,
                    json.dumps(manifesto, ensure_ascii=False, indent=2).encode("utf-8"),
                    f"Remover {nome_arq} do manifesto por {admin.nome_completo}",
                )
            return True, f"Módulo '{nome_arq}' removido também do GitHub."

    def publicar_central_na_internet(
        self,
        caminho_arquivo: str,
        nova_versao: str,
        notas: str,
        admin: UsuarioInfo | None,
    ) -> tuple[bool, str]:
        if admin is None or not admin.eh_adm:
            return False, "Apenas ADM pode publicar atualizações da Central."
        if not os.path.isfile(caminho_arquivo):
            return False, "Arquivo da Central não encontrado."
        versao_limpa = (nova_versao or "").strip()
        if not versao_limpa:
            return False, "Informe o número da nova versão (ex.: 6.4)."
        if not self.pode_publicar():
            return False, "Configure o repositório e o Token do GitHub no Painel ADM."

        with self._lock:
            try:
                with open(caminho_arquivo, "rb") as f:
                    dados = f.read()
            except OSError as e:
                return False, f"Erro ao ler arquivo da Central: {e}"

            nome_arq = os.path.basename(caminho_arquivo)
            ok_up, msg_up = self.gh.enviar_arquivo(
                f"{GITHUB_PASTA_CENTRAL}/{nome_arq}",
                dados,
                f"Publicar Central v{versao_limpa} por {admin.nome_completo}",
            )
            if not ok_up:
                return False, f"Falha ao enviar Central ao GitHub: {msg_up}"

            ok_m, manifesto, _ = self.ler_manifesto()
            manifesto = manifesto if (ok_m and manifesto) else self._manifesto_vazio()
            agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            manifesto["central"] = {
                "versao": versao_limpa,
                "arquivo": nome_arq,
                "sha256": calcular_sha256_bytes(dados),
                "notas": (notas or "").strip(),
                "atualizado_em": agora,
                "publicado_por": admin.nome_completo,
            }
            manifesto["atualizado_em"] = agora
            manifesto["publicado_por"] = admin.nome_completo

            ok_man, msg_man = self.gh.enviar_arquivo(
                GITHUB_MANIFESTO_CAMINHO,
                json.dumps(manifesto, ensure_ascii=False, indent=2).encode("utf-8"),
                f"Atualizar manifesto para Central v{versao_limpa}",
            )
            if not ok_man:
                return False, f"Central enviada, mas erro ao atualizar manifesto: {msg_man}"
            return True, f"Central v{versao_limpa} publicada no GitHub! Todos serão avisados."

    def baixar_db_usuarios(self, destino_local: str) -> tuple[bool, str]:
        ok, dados, msg = self.gh.baixar_bytes_arquivo(GITHUB_DB_USUARIOS)
        if not ok or not dados.startswith(b"SQLite format 3"):
            return False, msg
        try:
            os.makedirs(os.path.dirname(destino_local), exist_ok=True)
            tmp_dst = f"{destino_local}.{os.getpid()}.tmp"
            with open(tmp_dst, "wb") as f:
                f.write(dados)
            os.replace(tmp_dst, destino_local)
            return True, "Banco de usuários sincronizado do GitHub."
        except Exception as e:
            return False, f"Erro ao gravar cache do banco: {e}"

    def publicar_db_usuarios(self, caminho_local: str, admin: UsuarioInfo | None) -> tuple[bool, str]:
        if not self.pode_publicar() or not os.path.isfile(caminho_local):
            return False, "GitHub não configurado para publicação."
        with self._lock:
            try:
                with open(caminho_local, "rb") as f:
                    dados = f.read()
            except OSError as e:
                return False, str(e)
            autor = admin.nome_completo if admin else "Central"
            ok_up, msg_up = self.gh.enviar_arquivo(
                GITHUB_DB_USUARIOS,
                dados,
                f"Sincronizar banco de usuários por {autor}",
            )
            if not ok_up:
                return False, msg_up
            ok_m, manifesto, _ = self.ler_manifesto()
            if ok_m and manifesto:
                manifesto["db_usuarios_sha256"] = calcular_sha256_bytes(dados)
                self.gh.enviar_arquivo(
                    GITHUB_MANIFESTO_CAMINHO,
                    json.dumps(manifesto, ensure_ascii=False, indent=2).encode("utf-8"),
                    f"Atualizar hash do banco de usuários por {autor}",
                )
            return True, "Banco sincronizado no GitHub."


# ==============================================================================
# MODAIS DA CENTRAL: LOGIN, PAINEL ADM E CATÁLOGO ONLINE (DOWNLOAD INDIVIDUAL)
# ==============================================================================

class _DialogBase(tk.Toplevel):
    """Janela modal padronizada com o tema ativo da Central e isolada do hook de módulos."""

    def __init__(self, parent: tk.Misc, tema_nome: str, titulo: str, largura: int, altura: int):
        with ModoEscuroUniversal.pausado():
            super().__init__(parent)
            ModoEscuroUniversal.registrar_prefixo_ignorado(self)
            self._tema_nome = tema_nome
            self.t = TEMAS[tema_nome]
            self.title(titulo)
            self.configure(bg=self.t["bg_app"])
            self.transient(parent)
            self.grab_set()
            self.resizable(False, False)
            self.protocol("WM_DELETE_WINDOW", self._fechar)

            self.update_idletasks()
            try:
                px = parent.winfo_rootx() + (parent.winfo_width() - largura) // 2
                py = parent.winfo_rooty() + (parent.winfo_height() - altura) // 2
            except Exception:
                px, py = 120, 80
            self.geometry(f"{largura}x{altura}+{max(0, px)}+{max(0, py)}")
            self.after(15, lambda: aplicar_barra_titulo_escura_windows(self, self._tema_nome == "escuro"))

    def _fechar(self):
        ModoEscuroUniversal.remover_prefixo_ignorado(self)
        with suppress(Exception):
            self.grab_release()
        with suppress(Exception):
            self.destroy()

    def _vcmd_pin(self):
        def _validar(novo_valor: str) -> bool:
            return novo_valor == "" or (novo_valor.isdigit() and len(novo_valor) <= 4)
        return (self.register(_validar), "%P")

    def _criar_btn(self, parent, text, bg, fg, command, padx=12, pady=6, font=("Segoe UI", 8, "bold")):
        hover = misturar_cor(bg, "#000000", 0.14)
        btn = tk.Button(
            parent,
            text=text,
            bg=bg,
            fg=fg,
            activebackground=hover,
            activeforeground=fg,
            font=font,
            relief="flat",
            bd=0,
            padx=padx,
            pady=pady,
            cursor="hand2",
            command=command,
        )
        btn.bind("<Enter>", lambda _e, b=btn, c=hover: b.config(bg=c))
        btn.bind("<Leave>", lambda _e, b=btn, c=bg: b.config(bg=c))
        return btn


class DialogLoginCadastro(_DialogBase):
    """Modal de Login (Nome Completo + PIN 4 dígitos) e Cadastro com Código de Permissão."""

    def __init__(
        self,
        parent: tk.Misc,
        tema_nome: str,
        db: GerenciadorUsuariosDB,
        ultimo_usuario: str,
        on_login_sucesso,
        aba_inicial: str = "login",
    ):
        super().__init__(parent, tema_nome, "Conta de Usuário — Central Modular", 450, 425)
        self.db = db
        self.on_login_sucesso = on_login_sucesso

        with ModoEscuroUniversal.pausado():
            t = self.t
            topo = tk.Frame(self, bg=t["bg_sidebar"], padx=18, pady=14)
            topo.pack(fill="x")

            tk.Label(topo, text="👤  Identificação de Usuário", bg=t["bg_sidebar"], fg="#FFFFFF", font=("Segoe UI", 11, "bold"), anchor="w").pack(fill="x")
            tk.Label(
                topo,
                text="O uso da ferramenta é livre sem login. Entre para registrar seu nome nos documentos ou acessar funções ADM.",
                bg=t["bg_sidebar"], fg=t["sidebar_muted"], font=("Segoe UI", 8), anchor="w", wraplength=410, justify="left",
            ).pack(fill="x", pady=(3, 0))

            tabs = tk.Frame(self, bg=t["bg_app"], padx=18, pady=10)
            tabs.pack(fill="x")

            self.btn_tab_login = tk.Button(tabs, text="🔑  Entrar", font=("Segoe UI", 9, "bold"), relief="flat", bd=0, padx=14, pady=6, cursor="hand2", command=lambda: self._trocar_aba("login"))
            self.btn_tab_login.pack(side="left", padx=(0, 6))

            self.btn_tab_cadastro = tk.Button(tabs, text="➕  Novo Usuário", font=("Segoe UI", 9, "bold"), relief="flat", bd=0, padx=14, pady=6, cursor="hand2", command=lambda: self._trocar_aba("cadastro"))
            self.btn_tab_cadastro.pack(side="left")

            self.corpo = tk.Frame(self, bg=t["bg_app"], padx=18)
            self.corpo.pack(fill="both", expand=True)

            self.lbl_msg = tk.Label(self, text="", bg=t["bg_app"], fg=t["danger_fg"], font=("Segoe UI", 8, "bold"), wraplength=410, justify="left", padx=18)
            self.lbl_msg.pack(fill="x", pady=(0, 8))

            self._frame_login = self._montar_aba_login(ultimo_usuario)
            self._frame_cadastro = self._montar_aba_cadastro()
            self._trocar_aba(aba_inicial)

    def _montar_aba_login(self, ultimo_usuario: str) -> tk.Frame:
        t = self.t
        fr = tk.Frame(self.corpo, bg=t["bg_app"])

        tk.Label(fr, text="Nome completo", bg=t["bg_app"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x", pady=(4, 3))
        nomes = self.db.listar_nomes_usuarios_ativos()
        self.var_login_nome = tk.StringVar(value=ultimo_usuario or (nomes[0] if nomes else ""))
        ttk.Combobox(fr, textvariable=self.var_login_nome, values=nomes, font=("Segoe UI", 10)).pack(fill="x", ipady=4)

        tk.Label(fr, text="Senha numérica (4 dígitos)", bg=t["bg_app"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x", pady=(12, 3))
        self.var_login_pin = tk.StringVar()
        self.ent_login_pin = tk.Entry(
            fr, textvariable=self.var_login_pin, show="●", bg=t["bg_input"], fg=t["text_primary"],
            insertbackground=t["text_primary"], font=("Consolas", 13, "bold"), relief="solid", bd=1,
            highlightthickness=1, highlightbackground=t["border_strong"], validate="key", validatecommand=self._vcmd_pin(),
        )
        self.ent_login_pin.pack(fill="x", ipady=5)
        self.ent_login_pin.bind("<Return>", lambda _e: self._acao_entrar())

        tk.Label(
            fr,
            text="Primeiro acesso: use 'Administrador' e senha '0000' e altere imediatamente no Painel ADM.",
            bg=t["bg_app"], fg=t["text_muted"], font=("Segoe UI", 7), wraplength=400, justify="left", anchor="w",
        ).pack(fill="x", pady=(10, 14))

        rodape = tk.Frame(fr, bg=t["bg_app"])
        rodape.pack(fill="x", side="bottom", pady=(8, 6))
        self._criar_btn(rodape, "Continuar sem login", t["bg_subtle"], t["text_secondary"], self._fechar).pack(side="left")
        self._criar_btn(rodape, "Entrar", t["accent"], "#FFFFFF", self._acao_entrar, padx=18).pack(side="right")
        return fr

    def _montar_aba_cadastro(self) -> tk.Frame:
        t = self.t
        fr = tk.Frame(self.corpo, bg=t["bg_app"])

        tk.Label(fr, text="Seu nome completo", bg=t["bg_app"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x", pady=(2, 2))
        self.var_cad_nome = tk.StringVar()
        tk.Entry(fr, textvariable=self.var_cad_nome, bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], font=("Segoe UI", 9), relief="solid", bd=1).pack(fill="x", ipady=4)

        linha_pins = tk.Frame(fr, bg=t["bg_app"])
        linha_pins.pack(fill="x", pady=(8, 0))

        col1 = tk.Frame(linha_pins, bg=t["bg_app"])
        col1.pack(side="left", fill="x", expand=True, padx=(0, 6))
        tk.Label(col1, text="Senha (4 dígitos)", bg=t["bg_app"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x", pady=(0, 2))
        self.var_cad_pin1 = tk.StringVar()
        tk.Entry(col1, textvariable=self.var_cad_pin1, show="●", bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], font=("Consolas", 12, "bold"), relief="solid", bd=1, validate="key", validatecommand=self._vcmd_pin()).pack(fill="x", ipady=4)

        col2 = tk.Frame(linha_pins, bg=t["bg_app"])
        col2.pack(side="left", fill="x", expand=True, padx=(6, 0))
        tk.Label(col2, text="Confirmar senha", bg=t["bg_app"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x", pady=(0, 2))
        self.var_cad_pin2 = tk.StringVar()
        tk.Entry(col2, textvariable=self.var_cad_pin2, show="●", bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], font=("Consolas", 12, "bold"), relief="solid", bd=1, validate="key", validatecommand=self._vcmd_pin()).pack(fill="x", ipady=4)

        tk.Label(fr, text="Código de permissão (gerado pelo ADM)", bg=t["bg_app"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x", pady=(8, 2))
        self.var_cad_codigo = tk.StringVar()
        ent_cod = tk.Entry(fr, textvariable=self.var_cad_codigo, bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], font=("Consolas", 10, "bold"), relief="solid", bd=1)
        ent_cod.pack(fill="x", ipady=4)
        ent_cod.bind("<Return>", lambda _e: self._acao_cadastrar())

        tk.Label(
            fr,
            text="Novas contas são criadas como Usuário Comum. Cargo ADM só pode ser dado por outro ADM no banco de dados.",
            bg=t["bg_app"], fg=t["text_muted"], font=("Segoe UI", 7), wraplength=400, justify="left", anchor="w",
        ).pack(fill="x", pady=(8, 8))

        rodape = tk.Frame(fr, bg=t["bg_app"])
        rodape.pack(fill="x", side="bottom", pady=(4, 6))
        self._criar_btn(rodape, "Cancelar", t["bg_subtle"], t["text_secondary"], self._fechar).pack(side="left")
        self._criar_btn(rodape, "Criar Usuário Comum", t["import_btn"], "#FFFFFF", self._acao_cadastrar, padx=16).pack(side="right")
        return fr

    def _trocar_aba(self, aba: str):
        t = self.t
        self.lbl_msg.config(text="")
        self._frame_login.pack_forget()
        self._frame_cadastro.pack_forget()
        if aba == "login":
            self.btn_tab_login.config(bg=t["accent"], fg="#FFFFFF")
            self.btn_tab_cadastro.config(bg=t["bg_subtle"], fg=t["text_secondary"])
            self._frame_login.pack(fill="both", expand=True)
            self.ent_login_pin.focus_set()
        else:
            self.btn_tab_login.config(bg=t["bg_subtle"], fg=t["text_secondary"])
            self.btn_tab_cadastro.config(bg=t["accent"], fg="#FFFFFF")
            self._frame_cadastro.pack(fill="both", expand=True)

    def _acao_entrar(self):
        usuario, msg = self.db.autenticar(self.var_login_nome.get(), self.var_login_pin.get())
        if usuario is None:
            self.lbl_msg.config(text=msg, fg=self.t["danger_fg"])
            return
        self._fechar()
        if callable(self.on_login_sucesso):
            self.on_login_sucesso(usuario, msg)

    def _acao_cadastrar(self):
        p1, p2 = self.var_cad_pin1.get().strip(), self.var_cad_pin2.get().strip()
        if p1 != p2:
            self.lbl_msg.config(text="As duas senhas numéricas não coincidem.", fg=self.t["danger_fg"])
            return
        usuario, msg = self.db.cadastrar_usuario_comum(self.var_cad_nome.get(), p1, self.var_cad_codigo.get())
        if usuario is None:
            self.lbl_msg.config(text=msg, fg=self.t["danger_fg"])
            return
        messagebox.showinfo("Cadastro Concluído", f"Bem-vindo(a), {usuario.nome_completo}!\nVocê já está conectado como Usuário Comum.")
        self._fechar()
        if callable(self.on_login_sucesso):
            self.on_login_sucesso(usuario, msg)


class DialogPainelAdmin(_DialogBase):
    """Painel exclusivo para ADM: Usuários, Códigos de Permissão e GitHub/Publicações."""

    def __init__(
        self,
        parent: tk.Misc,
        tema_nome: str,
        admin: UsuarioInfo,
        db: GerenciadorUsuariosDB,
        sync: SincronizadorGitHub,
        obter_cfg_rede_cb,
        salvar_cfg_rede_cb,
        on_usuario_atualizado_cb,
        on_publicacao_rede_cb,
    ):
        super().__init__(parent, tema_nome, "Painel Administrativo — Central Modular", 780, 595)
        self.admin = admin
        self.db = db
        self.sync = sync
        self._obter_cfg_rede = obter_cfg_rede_cb
        self._salvar_cfg_rede = salvar_cfg_rede_cb
        self._on_usuario_atualizado = on_usuario_atualizado_cb
        self._on_publicacao_rede = on_publicacao_rede_cb

        self._usuarios_map: dict[int, UsuarioInfo] = {}
        self._usuario_sel_id: int | None = None

        with ModoEscuroUniversal.pausado():
            t = self.t
            topo = tk.Frame(self, bg=t["bg_sidebar"], padx=18, pady=12)
            topo.pack(fill="x")
            tk.Label(topo, text=f"🛡️  Painel ADM  •  {admin.nome_completo}", bg=t["bg_sidebar"], fg="#FFFFFF", font=("Segoe UI", 11, "bold"), anchor="w").pack(side="left")

            status_gh = "🟢 GitHub ADM pronto" if self.sync.pode_publicar() else (
                "🟡 GitHub (sem token)" if self.sync.esta_configurado() else "⚪ GitHub não configurado"
            )
            tk.Label(topo, text=status_gh, bg=t["bg_sidebar"], fg=t["sidebar_text"], font=("Segoe UI", 8, "bold")).pack(side="right")

            barra = tk.Frame(self, bg=t["bg_app"], padx=16, pady=10)
            barra.pack(fill="x")

            self._btns_aba = {}
            for chave, rotulo in (
                ("usuarios", "👥  Usuários"),
                ("codigos", "🎟️  Códigos de Permissão"),
                ("github", "🐙  GitHub e Publicações"),
            ):
                b = tk.Button(barra, text=rotulo, font=("Segoe UI", 9, "bold"), relief="flat", bd=0, padx=14, pady=6, cursor="hand2", command=lambda k=chave: self._mostrar_aba(k))
                b.pack(side="left", padx=(0, 6))
                self._btns_aba[chave] = b

            self._container = tk.Frame(self, bg=t["bg_app"], padx=16)
            self._container.pack(fill="both", expand=True)

            self._abas_frames = {
                "usuarios": self._montar_aba_usuarios(),
                "codigos": self._montar_aba_codigos(),
                "github": self._montar_aba_github(),
            }

            rodape = tk.Frame(self, bg=t["bg_footer"], padx=16, pady=8)
            rodape.pack(fill="x")
            self.lbl_status_adm = tk.Label(rodape, text="", bg=t["bg_footer"], fg=t["text_muted"], font=("Segoe UI", 8), anchor="w")
            self.lbl_status_adm.pack(side="left", fill="x", expand=True)
            self._criar_btn(rodape, "Fechar", t["bg_subtle"], t["text_primary"], self._fechar).pack(side="right")

            self._mostrar_aba("usuarios")

    def _mostrar_aba(self, chave: str):
        t = self.t
        for k, fr in self._abas_frames.items():
            fr.pack_forget()
            self._btns_aba[k].config(bg=t["accent"] if k == chave else t["bg_subtle"], fg="#FFFFFF" if k == chave else t["text_secondary"])
        self._abas_frames[chave].pack(fill="both", expand=True)
        if chave == "usuarios":
            self._carregar_lista_usuarios()
        elif chave == "codigos":
            self._carregar_lista_codigos()

    def _montar_aba_usuarios(self) -> tk.Frame:
        t = self.t
        fr = tk.Frame(self._container, bg=t["bg_app"])

        esq = tk.Frame(fr, bg=t["bg_app"])
        esq.pack(side="left", fill="both", expand=True, padx=(0, 12))

        cols = ("id", "nome", "cargo", "status")
        self.tv_users = ttk.Treeview(esq, columns=cols, show="headings", height=15)
        self.tv_users.heading("id", text="ID")
        self.tv_users.heading("nome", text="Nome Completo")
        self.tv_users.heading("cargo", text="Cargo")
        self.tv_users.heading("status", text="Status")
        self.tv_users.column("id", width=40, anchor="center")
        self.tv_users.column("nome", width=230, anchor="w")
        self.tv_users.column("cargo", width=75, anchor="center")
        self.tv_users.column("status", width=75, anchor="center")
        self.tv_users.pack(fill="both", expand=True)
        self.tv_users.bind("<<TreeviewSelect>>", self._ao_selecionar_usuario)

        dir_box = tk.Frame(fr, bg=t["bg_surface"], highlightthickness=1, highlightbackground=t["border_strong"], padx=14, pady=12, width=290)
        dir_box.pack(side="right", fill="y")
        dir_box.pack_propagate(False)

        tk.Label(dir_box, text="Editar Detalhes do Usuário", bg=t["bg_surface"], fg=t["text_primary"], font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x", pady=(0, 10))
        tk.Label(dir_box, text="Nome completo", bg=t["bg_surface"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")
        self.var_ed_nome = tk.StringVar()
        tk.Entry(dir_box, textvariable=self.var_ed_nome, bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], relief="solid", bd=1).pack(fill="x", ipady=4, pady=(2, 8))

        tk.Label(dir_box, text="Nova senha 4 dígitos (opcional)", bg=t["bg_surface"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")
        self.var_ed_pin = tk.StringVar()
        tk.Entry(dir_box, textvariable=self.var_ed_pin, show="●", bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], font=("Consolas", 11, "bold"), relief="solid", bd=1, validate="key", validatecommand=self._vcmd_pin()).pack(fill="x", ipady=4, pady=(2, 8))

        self.var_ed_ativo = tk.BooleanVar(value=True)
        tk.Checkbutton(dir_box, text="Usuário ativo", variable=self.var_ed_ativo, bg=t["bg_surface"], fg=t["text_primary"], selectcolor=t["bg_input"], activebackground=t["bg_surface"], activeforeground=t["text_primary"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x", pady=(2, 10))

        tk.Frame(dir_box, bg=t["border"], height=1).pack(fill="x", pady=(0, 10))
        tk.Label(dir_box, text="Cargo (acesso direto ao banco)", bg=t["bg_surface"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")
        self.var_ed_cargo = tk.StringVar(value="comum")
        ttk.Combobox(dir_box, textvariable=self.var_ed_cargo, values=("comum", "adm"), state="readonly").pack(fill="x", pady=(2, 6))

        caminho_db, _ = self.db.obter_caminho_db_ativo(exigir_escrita=True)
        tk.Label(dir_box, text=f"Banco SQLite:\n{caminho_db or 'Offline'}", bg=t["bg_surface"], fg=t["text_muted"], font=("Consolas", 7), wraplength=260, justify="left", anchor="w").pack(fill="x", pady=(4, 12))

        self._criar_btn(dir_box, "💾  Salvar Alterações", t["accent"], "#FFFFFF", self._salvar_edicao_usuario).pack(fill="x")
        return fr

    def _carregar_lista_usuarios(self):
        for item in self.tv_users.get_children():
            self.tv_users.delete(item)
        self._usuarios_map.clear()
        for u in self.db.listar_usuarios():
            self._usuarios_map[u.id] = u
            self.tv_users.insert("", "end", iid=str(u.id), values=(u.id, u.nome_completo, "ADM" if u.eh_adm else "Comum", "Ativo" if u.ativo else "Inativo"))

    def _ao_selecionar_usuario(self, _event=None):
        sel = self.tv_users.selection()
        if not sel:
            return
        uid = int(sel[0])
        u = self._usuarios_map.get(uid)
        if not u:
            return
        self._usuario_sel_id = uid
        self.var_ed_nome.set(u.nome_completo)
        self.var_ed_pin.set("")
        self.var_ed_ativo.set(u.ativo)
        self.var_ed_cargo.set(u.cargo)

    def _salvar_edicao_usuario(self):
        if self._usuario_sel_id is None:
            messagebox.showwarning("Seleção", "Selecione um usuário na lista à esquerda.")
            return
        u_atual = self._usuarios_map.get(self._usuario_sel_id)
        novo_cargo = self.var_ed_cargo.get().strip()
        if u_atual and novo_cargo != u_atual.cargo:
            if not messagebox.askyesno(
                "Alterar Cargo no Banco de Dados",
                f"Deseja alterar o cargo de '{u_atual.nome_completo}' para '{novo_cargo.upper()}'?",
                icon="warning",
            ):
                return

        ok, msg = self.db.atualizar_usuario_por_adm(
            self.admin, self._usuario_sel_id, self.var_ed_nome.get(),
            self.var_ed_pin.get().strip() or None, bool(self.var_ed_ativo.get()), novo_cargo=novo_cargo,
        )
        if not ok:
            messagebox.showerror("Erro", msg)
            return

        self.var_ed_pin.set("")
        self.lbl_status_adm.config(text=f"✓ {msg}", fg=self.t["success_fg"])
        self._carregar_lista_usuarios()
        if self._usuario_sel_id == self.admin.id:
            u_novo = self._usuarios_map.get(self.admin.id)
            if u_novo and callable(self._on_usuario_atualizado):
                self.admin = u_novo
                self._on_usuario_atualizado(u_novo)

    def _montar_aba_codigos(self) -> tk.Frame:
        t = self.t
        fr = tk.Frame(self._container, bg=t["bg_app"])

        topo_cod = tk.Frame(fr, bg=t["bg_surface"], highlightthickness=1, highlightbackground=t["border_strong"], padx=14, pady=12)
        topo_cod.pack(fill="x", pady=(0, 10))
        tk.Label(topo_cod, text="Novos usuários só podem criar conta usando um código de permissão único gerado abaixo:", bg=t["bg_surface"], fg=t["text_secondary"], font=("Segoe UI", 8), anchor="w").pack(fill="x", pady=(0, 8))

        linha_acao = tk.Frame(topo_cod, bg=t["bg_surface"])
        linha_acao.pack(fill="x")
        self._criar_btn(linha_acao, "🎟️  Gerar Novo Código", t["import_btn"], "#FFFFFF", self._gerar_novo_codigo).pack(side="left")
        self.var_ultimo_codigo = tk.StringVar(value="")
        tk.Entry(linha_acao, textvariable=self.var_ultimo_codigo, state="readonly", readonlybackground=t["bg_input"], fg=t["text_primary"], font=("Consolas", 11, "bold"), width=14, justify="center", relief="solid", bd=1).pack(side="left", padx=10, ipady=3)
        self._criar_btn(linha_acao, "📋 Copiar", t["bg_subtle"], t["text_primary"], self._copiar_codigo).pack(side="left")
        self._criar_btn(linha_acao, "✕ Revogar Selecionado", t["danger"], "#FFFFFF", self._revogar_codigo_sel).pack(side="right")

        cols = ("codigo", "criado_por", "criado_em", "status", "usado_por")
        self.tv_cods = ttk.Treeview(fr, columns=cols, show="headings", height=13)
        for col, tit, w, anc in (
            ("codigo", "Código", 110, "center"),
            ("criado_por", "Gerado por", 155, "w"),
            ("criado_em", "Data", 130, "center"),
            ("status", "Situação", 95, "center"),
            ("usado_por", "Usado por", 170, "w"),
        ):
            self.tv_cods.heading(col, text=tit)
            self.tv_cods.column(col, width=w, anchor=anc)
        self.tv_cods.pack(fill="both", expand=True)
        return fr

    def _carregar_lista_codigos(self):
        for item in self.tv_cods.get_children():
            self.tv_cods.delete(item)
        for c in self.db.listar_codigos_permissao():
            sit = "Utilizado" if c.get("usado_por") else ("Disponível" if c.get("ativo") else "Revogado")
            self.tv_cods.insert("", "end", iid=str(c["id"]), values=(c["codigo"], c["criado_por"], c["criado_em"], sit, c.get("usado_por") or "—"))

    def _gerar_novo_codigo(self):
        cod, msg = self.db.gerar_codigo_permissao(self.admin)
        if not cod:
            messagebox.showerror("Erro", msg)
            return
        self.var_ultimo_codigo.set(cod)
        with suppress(Exception):
            self.clipboard_clear()
            self.clipboard_append(cod)
        self.lbl_status_adm.config(text=f"✓ Código {cod} gerado e copiado!", fg=self.t["success_fg"])
        self._carregar_lista_codigos()

    def _copiar_codigo(self):
        cod = self.var_ultimo_codigo.get().strip()
        if not cod:
            sel = self.tv_cods.selection()
            if sel:
                cod = str(self.tv_cods.item(sel[0], "values")[0])
        if cod:
            with suppress(Exception):
                self.clipboard_clear()
                self.clipboard_append(cod)
            self.lbl_status_adm.config(text=f"📋 Código '{cod}' copiado.", fg=self.t["info_fg"])

    def _revogar_codigo_sel(self):
        sel = self.tv_cods.selection()
        if not sel:
            return
        ok, msg = self.db.revogar_codigo_permissao(self.admin, int(sel[0]))
        if not ok:
            messagebox.showerror("Erro", msg)
            return
        self.lbl_status_adm.config(text=f"✓ {msg}", fg=self.t["text_secondary"])
        self._carregar_lista_codigos()

    def _montar_aba_github(self) -> tk.Frame:
        t = self.t
        repo, branch, token, pasta_rede = self._obter_cfg_rede()
        fr = tk.Frame(self._container, bg=t["bg_app"])

        # Card 1: Repositório GitHub + Token
        c1 = tk.Frame(fr, bg=t["bg_surface"], highlightthickness=1, highlightbackground=t["border_strong"], padx=14, pady=11)
        c1.pack(fill="x", pady=(0, 8))
        tk.Label(c1, text="1. Repositório GitHub (Catálogo de Módulos na Internet)", bg=t["bg_surface"], fg=t["text_primary"], font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x", pady=(0, 6))

        l1 = tk.Frame(c1, bg=t["bg_surface"])
        l1.pack(fill="x", pady=(0, 6))
        tk.Label(l1, text="Repositório (usuario/repo):", bg=t["bg_surface"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold")).pack(side="left")
        self.var_gh_repo = tk.StringVar(value=repo)
        tk.Entry(l1, textvariable=self.var_gh_repo, bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], relief="solid", bd=1).pack(side="left", fill="x", expand=True, padx=(6, 10), ipady=3)
        tk.Label(l1, text="Branch:", bg=t["bg_surface"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold")).pack(side="left")
        self.var_gh_branch = tk.StringVar(value=branch or GITHUB_BRANCH_PADRAO)
        tk.Entry(l1, textvariable=self.var_gh_branch, width=10, bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], relief="solid", bd=1).pack(side="left", padx=(6, 0), ipady=3)

        l2 = tk.Frame(c1, bg=t["bg_surface"])
        l2.pack(fill="x", pady=(0, 8))
        tk.Label(l2, text="Token ADM (Fine-grained):", bg=t["bg_surface"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold")).pack(side="left")
        self.var_gh_token = tk.StringVar(value=token)
        tk.Entry(l2, textvariable=self.var_gh_token, show="●", bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], relief="solid", bd=1).pack(side="left", fill="x", expand=True, padx=(6, 0), ipady=3)

        l3 = tk.Frame(c1, bg=t["bg_surface"])
        l3.pack(fill="x")
        self._criar_btn(l3, "💾 Salvar e Inicializar", t["accent"], "#FFFFFF", self._salvar_github).pack(side="left", padx=(0, 6))
        self._criar_btn(l3, "🔍 Testar Conexão", t["bg_subtle"], t["text_primary"], self._testar_github).pack(side="left")

        # Card 2: Publicar Módulos no GitHub
        c2 = tk.Frame(fr, bg=t["bg_surface"], highlightthickness=1, highlightbackground=t["border_strong"], padx=14, pady=11)
        c2.pack(fill="x", pady=(0, 8))
        tk.Label(c2, text="2. Publicar Módulos no GitHub (Download Individual para Todos)", bg=t["bg_surface"], fg=t["text_primary"], font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
        tk.Label(c2, text="Módulos importados ou atualizados pelo ADM são enviados ao GitHub automaticamente. Use abaixo para sincronizar todos os módulos locais novos/alterados.", bg=t["bg_surface"], fg=t["text_muted"], font=("Segoe UI", 8), wraplength=700, justify="left", anchor="w").pack(fill="x", pady=(2, 8))
        l_pub = tk.Frame(c2, bg=t["bg_surface"])
        l_pub.pack(fill="x")
        self._criar_btn(l_pub, "☁️  Publicar Todos os Módulos Locais", t["import_btn"], "#FFFFFF", self._publicar_todos_modulos).pack(side="left", padx=(0, 8))
        self._criar_btn(l_pub, "🔄  Enviar Banco de Usuários ao GitHub", t["bg_subtle"], t["text_primary"], self._enviar_db_github).pack(side="left")

        # Card 3: Publicar nova versão da Central
        c3 = tk.Frame(fr, bg=t["bg_surface"], highlightthickness=1, highlightbackground=t["border_strong"], padx=14, pady=11)
        c3.pack(fill="x", pady=(0, 8))
        tk.Label(c3, text=f"3. Publicar Nova Versão da Central (atual: v{APP_VERSAO})", bg=t["bg_surface"], fg=t["text_primary"], font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x", pady=(0, 6))

        l_arq = tk.Frame(c3, bg=t["bg_surface"])
        l_arq.pack(fill="x", pady=(0, 6))
        self.var_central_arq = tk.StringVar(value=os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
        tk.Entry(l_arq, textvariable=self.var_central_arq, bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], relief="solid", bd=1).pack(side="left", fill="x", expand=True, ipady=3, padx=(0, 6))
        self._criar_btn(l_arq, "Selecionar .py / .exe", t["bg_subtle"], t["text_primary"], self._escolher_arq_central).pack(side="left")

        l_meta = tk.Frame(c3, bg=t["bg_surface"])
        l_meta.pack(fill="x", pady=(0, 8))
        tk.Label(l_meta, text="Versão:", bg=t["bg_surface"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold")).pack(side="left")
        self.var_central_ver = tk.StringVar(value=APP_VERSAO)
        tk.Entry(l_meta, textvariable=self.var_central_ver, width=9, bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], relief="solid", bd=1).pack(side="left", padx=(6, 10), ipady=3)
        tk.Label(l_meta, text="Notas:", bg=t["bg_surface"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold")).pack(side="left")
        self.var_central_notas = tk.StringVar(value="")
        tk.Entry(l_meta, textvariable=self.var_central_notas, bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], relief="solid", bd=1).pack(side="left", fill="x", expand=True, padx=(6, 0), ipady=3)

        self._criar_btn(c3, "🚀  Publicar Central no GitHub", t["accent"], "#FFFFFF", self._publicar_central).pack(anchor="w")

        # Opcional: Pasta LAN para banco SQLite compartilhado em rede interna
        c4 = tk.Frame(fr, bg=t["bg_surface"], highlightthickness=1, highlightbackground=t["border_strong"], padx=14, pady=8)
        c4.pack(fill="x")
        l_lan = tk.Frame(c4, bg=t["bg_surface"])
        l_lan.pack(fill="x")
        tk.Label(l_lan, text="Pasta LAN p/ Banco (opcional):", bg=t["bg_surface"], fg=t["text_muted"], font=("Segoe UI", 8, "bold")).pack(side="left")
        self.var_pasta_lan = tk.StringVar(value=pasta_rede)
        tk.Entry(l_lan, textvariable=self.var_pasta_lan, bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], relief="solid", bd=1).pack(side="left", fill="x", expand=True, padx=6, ipady=2)
        self._criar_btn(l_lan, "📁", t["bg_subtle"], t["text_primary"], self._escolher_pasta_lan, padx=8, pady=3).pack(side="left")
        return fr

    def _escolher_pasta_lan(self):
        p = filedialog.askdirectory(title="Pasta compartilhada opcional para banco SQLite")
        if p:
            self.var_pasta_lan.set(p)

    def _aplicar_campos_rede(self):
        repo = normalizar_repo_github(self.var_gh_repo.get())
        self.var_gh_repo.set(repo)
        branch = self.var_gh_branch.get().strip() or GITHUB_BRANCH_PADRAO
        token = self.var_gh_token.get().strip()
        pasta_lan = self.var_pasta_lan.get().strip()
        self._salvar_cfg_rede(repo, branch, token, pasta_lan)

    def _salvar_github(self):
        self._aplicar_campos_rede()
        self.lbl_status_adm.config(text="Conectando ao GitHub...", fg=self.t["info_fg"])
        self.update_idletasks()
        ok, msg = self.sync.inicializar_repositorio(self.admin)
        if not ok:
            messagebox.showerror("GitHub", msg)
            self.lbl_status_adm.config(text=f"⚠️ {msg}", fg=self.t["danger_fg"])
            return
        self.lbl_status_adm.config(text=f"✓ {msg}", fg=self.t["success_fg"])
        if callable(self._on_publicacao_rede):
            self._on_publicacao_rede()

    def _testar_github(self):
        self._aplicar_campos_rede()
        ok, msg = self.sync.testar_conexao()
        if ok:
            messagebox.showinfo("Conexão GitHub", msg)
            self.lbl_status_adm.config(text=f"✓ {msg}", fg=self.t["success_fg"])
        else:
            messagebox.showerror("Conexão GitHub", msg)
            self.lbl_status_adm.config(text=f"⚠️ {msg}", fg=self.t["danger_fg"])

    def _publicar_todos_modulos(self):
        self._aplicar_campos_rede()
        self.lbl_status_adm.config(text="Publicando módulos no GitHub...", fg=self.t["info_fg"])
        self.update_idletasks()

        def _worker():
            qtd, msg = self.sync.publicar_todos_modulos_na_internet(self.admin)

            def _fim():
                if not self.winfo_exists():
                    return
                if qtd > 0:
                    self.lbl_status_adm.config(text=f"✓ {msg}", fg=self.t["success_fg"])
                    messagebox.showinfo("GitHub", msg)
                    if callable(self._on_publicacao_rede):
                        self._on_publicacao_rede()
                else:
                    self.lbl_status_adm.config(text=msg, fg=self.t["text_secondary"])
                    messagebox.showinfo("GitHub", msg)

            with suppress(Exception):
                self.after(0, _fim)

        threading.Thread(target=_worker, daemon=True).start()

    def _enviar_db_github(self):
        self._aplicar_campos_rede()
        caminho_db, _ = self.db.obter_caminho_db_ativo(exigir_escrita=False)
        if not caminho_db or not os.path.isfile(caminho_db):
            messagebox.showwarning("Banco", "Arquivo de banco local não encontrado.")
            return
        ok, msg = self.sync.publicar_db_usuarios(caminho_db, self.admin)
        if ok:
            self.lbl_status_adm.config(text=f"✓ {msg}", fg=self.t["success_fg"])
        else:
            messagebox.showerror("Banco no GitHub", msg)

    def _escolher_arq_central(self):
        arq = filedialog.askopenfilename(title="Selecione o arquivo da Central (.py ou .exe)", filetypes=[("Central Modular", "*.py *.exe"), ("Todos", "*.*")])
        if arq:
            self.var_central_arq.set(arq)

    def _publicar_central(self):
        self._aplicar_campos_rede()
        self.lbl_status_adm.config(text="Publicando nova versão da Central...", fg=self.t["info_fg"])
        self.update_idletasks()
        ok, msg = self.sync.publicar_central_na_internet(
            self.var_central_arq.get().strip(),
            self.var_central_ver.get().strip(),
            self.var_central_notas.get().strip(),
            self.admin,
        )
        if not ok:
            messagebox.showerror("Publicar Central", msg)
            return
        messagebox.showinfo("Publicado", msg)
        self.lbl_status_adm.config(text=f"✓ {msg}", fg=self.t["success_fg"])
        if callable(self._on_publicacao_rede):
            self._on_publicacao_rede()


class DialogCatalogoGitHub(_DialogBase):
    """
    Catálogo Online de Módulos (GitHub) acessível a TODOS (inclusive sem login).
    Permite buscar módulos disponíveis na internet e fazer download ou atualização
    INDIVIDUAL de cada módulo com um clique.
    """

    def __init__(
        self,
        parent: tk.Misc,
        tema_nome: str,
        sync: SincronizadorGitHub,
        resumo_inicial: ResumoAtualizacaoRede | None,
        usuario: UsuarioInfo | None,
        obter_cfg_github_cb,
        salvar_repo_cb,
        on_modulos_atualizados_cb,
    ):
        super().__init__(parent, tema_nome, "Catálogo Online de Módulos (GitHub)", 740, 560)
        self.sync = sync
        self.usuario = usuario
        self._obter_cfg_github = obter_cfg_github_cb
        self._salvar_repo = salvar_repo_cb
        self._on_modulos_atualizados = on_modulos_atualizados_cb
        self._resumo = resumo_inicial
        self._filtro_status = "todos"  # todos | atualizacao | disponivel | atualizado
        self._baixando: set[str] = set()

        repo, branch, _ = self._obter_cfg_github()

        with ModoEscuroUniversal.pausado():
            t = self.t
            topo = tk.Frame(self, bg=t["bg_sidebar"], padx=18, pady=12)
            topo.pack(fill="x")
            tk.Label(topo, text="🐙  Catálogo e Atualizações Individuais (GitHub)", bg=t["bg_sidebar"], fg="#FFFFFF", font=("Segoe UI", 11, "bold"), anchor="w").pack(side="left")
            self._criar_btn(topo, "↻ Verificar Agora", t["bg_sidebar_hover"], "#FFFFFF", self._reverificar_async).pack(side="right")

            corpo = tk.Frame(self, bg=t["bg_app"], padx=18, pady=10)
            corpo.pack(fill="both", expand=True)

            # Linha do repositório (qualquer usuário conecta sem token)
            linha_repo = tk.Frame(corpo, bg=t["bg_app"])
            linha_repo.pack(fill="x", pady=(0, 8))
            tk.Label(linha_repo, text="Repositório GitHub:", bg=t["bg_app"], fg=t["text_secondary"], font=("Segoe UI", 8, "bold")).pack(side="left")
            self.var_repo = tk.StringVar(value=repo)
            tk.Entry(linha_repo, textvariable=self.var_repo, bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], relief="solid", bd=1).pack(side="left", fill="x", expand=True, padx=6, ipady=3)
            self.var_branch = tk.StringVar(value=branch or GITHUB_BRANCH_PADRAO)
            tk.Entry(linha_repo, textvariable=self.var_branch, width=9, bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], relief="solid", bd=1).pack(side="left", padx=(0, 6), ipady=3)
            self._criar_btn(linha_repo, "Conectar", t["accent"], "#FFFFFF", self._aplicar_repo, padx=10, pady=3).pack(side="left")

            self.lbl_estado = tk.Label(corpo, text="", bg=t["bg_app"], fg=t["text_primary"], font=("Segoe UI", 9, "bold"), anchor="w")
            self.lbl_estado.pack(fill="x", pady=(0, 8))

            # Card atualização da Central
            self.card_central = tk.Frame(corpo, bg=t["bg_surface"], highlightthickness=1, highlightbackground=t["border_strong"], padx=12, pady=8)
            self.card_central.pack(fill="x", pady=(0, 8))
            self.lbl_central_info = tk.Label(self.card_central, text="", bg=t["bg_surface"], fg=t["text_primary"], font=("Segoe UI", 8, "bold"), anchor="w", justify="left")
            self.lbl_central_info.pack(side="left", fill="x", expand=True)
            self.btn_atualizar_central = self._criar_btn(self.card_central, "⬇️ Atualizar Central", t["accent"], "#FFFFFF", self._baixar_central_async)

            # Filtros + busca do catálogo
            barra_f = tk.Frame(corpo, bg=t["bg_app"])
            barra_f.pack(fill="x", pady=(0, 8))

            self._btns_filtro = {}
            for k, rot in (
                ("todos", "Todos"),
                ("atualizacao", "Com Atualização"),
                ("disponivel", "Para Download"),
                ("atualizado", "Instalados"),
            ):
                b = tk.Button(barra_f, text=rot, font=("Segoe UI", 8, "bold"), relief="flat", bd=0, padx=9, pady=4, cursor="hand2", command=lambda key=k: self._definir_filtro(key))
                b.pack(side="left", padx=(0, 4))
                self._btns_filtro[k] = b

            self.var_busca = tk.StringVar()
            ent_b = tk.Entry(barra_f, textvariable=self.var_busca, bg=t["bg_input"], fg=t["text_primary"], insertbackground=t["text_primary"], font=("Segoe UI", 8), relief="solid", bd=1)
            ent_b.pack(side="right", fill="x", expand=True, padx=(10, 0), ipady=3)
            ent_b.bind("<KeyRelease>", lambda _e: self._renderizar_lista_modulos())

            # Área rolável com linha e botão INDIVIDUAL para cada módulo
            area_lista = tk.Frame(corpo, bg=t["bg_app"], highlightthickness=1, highlightbackground=t["border"])
            area_lista.pack(fill="both", expand=True)

            self.cv_lista = tk.Canvas(area_lista, bg=t["bg_app"], highlightthickness=0)
            sb = ttk.Scrollbar(area_lista, orient="vertical", command=self.cv_lista.yview, style="Central.Vertical.TScrollbar")
            self.fr_lista = tk.Frame(self.cv_lista, bg=t["bg_app"])
            self._cv_win = self.cv_lista.create_window((0, 0), window=self.fr_lista, anchor="nw")
            self.fr_lista.bind("<Configure>", lambda _e: self.cv_lista.configure(scrollregion=self.cv_lista.bbox("all")))
            self.cv_lista.bind("<Configure>", lambda e: self.cv_lista.itemconfig(self._cv_win, width=e.width))
            self.cv_lista.configure(yscrollcommand=sb.set)
            self.cv_lista.pack(side="left", fill="both", expand=True)
            sb.pack(side="right", fill="y")

            self.cv_lista.bind("<MouseWheel>", lambda e: self.cv_lista.yview_scroll(int(-1 * (e.delta / 120)), "units") if e.delta else None)

            # Rodapé
            rodape = tk.Frame(self, bg=t["bg_footer"], padx=18, pady=9)
            rodape.pack(fill="x")
            self.btn_atualizar_pendentes = self._criar_btn(rodape, "🔄  Atualizar Todos com Nova Versão", t["import_btn"], "#FFFFFF", self._atualizar_todos_pendentes_async)
            self.btn_atualizar_pendentes.pack(side="left")
            self.lbl_prog = tk.Label(rodape, text="", bg=t["bg_footer"], fg=t["info_fg"], font=("Segoe UI", 8, "bold"))
            self.lbl_prog.pack(side="left", padx=12)
            self._criar_btn(rodape, "Fechar", t["bg_subtle"], t["text_primary"], self._fechar).pack(side="right")

        self._atualizar_botoes_filtro()
        self._renderizar_resumo()
        if self._resumo is None:
            self._reverificar_async()

    def _definir_filtro(self, chave: str):
        self._filtro_status = chave
        self._atualizar_botoes_filtro()
        self._renderizar_lista_modulos()

    def _atualizar_botoes_filtro(self):
        t = self.t
        for k, b in self._btns_filtro.items():
            ativo = k == self._filtro_status
            b.config(bg=t["accent"] if ativo else t["bg_subtle"], fg="#FFFFFF" if ativo else t["text_secondary"])

    def _aplicar_repo(self):
        repo = normalizar_repo_github(self.var_repo.get())
        branch = self.var_branch.get().strip() or GITHUB_BRANCH_PADRAO
        self.var_repo.set(repo)
        self._salvar_repo(repo, branch)
        self._reverificar_async()

    def _reverificar_async(self):
        self.lbl_estado.config(text="⏳ Consultando catálogo no GitHub...", fg=self.t["info_fg"])

        def _worker():
            r = self.sync.verificar_atualizacoes()
            with suppress(Exception):
                self.after(0, lambda: self._ao_receber_resumo(r))

        threading.Thread(target=_worker, daemon=True).start()

    def _ao_receber_resumo(self, r: ResumoAtualizacaoRede):
        if not self.winfo_exists():
            return
        self._resumo = r
        self._renderizar_resumo()

    def _renderizar_resumo(self):
        t = self.t
        r = self._resumo
        if r is None:
            self.lbl_estado.config(text="Consultando GitHub...", fg=t["text_muted"])
            return

        if not r.conectado:
            self.lbl_estado.config(text=f"⚪ {r.mensagem}", fg=t["warn_fg"])
        else:
            total_cat = len(r.catalogo or ())
            self.lbl_estado.config(
                text=f"🟢 Conectado ao GitHub  •  {total_cat} módulo(s) no catálogo  •  {r.total_atualizacoes} atualização(ões)  •  {r.total_novos} disponível(is) para download",
                fg=t["success_fg"] if not r.tem_novidades else t["info_fg"],
            )

        if r.central_disponivel:
            notas = f" — {r.central_notas}" if r.central_notas else ""
            self.lbl_central_info.config(text=f"🚀 Nova versão da Central: v{r.central_versao_rede} (atual: v{APP_VERSAO}){notas}", fg=t["info_fg"])
            if not self.btn_atualizar_central.winfo_ismapped():
                self.btn_atualizar_central.pack(side="right", padx=(10, 0))
        else:
            self.lbl_central_info.config(text=f"Central de Ferramentas v{APP_VERSAO} — Atualizada.", fg=t["text_muted"])
            if self.btn_atualizar_central.winfo_ismapped():
                self.btn_atualizar_central.pack_forget()

        self.btn_atualizar_pendentes.config(state="normal" if r.total_atualizacoes > 0 else "disabled")
        self._renderizar_lista_modulos()

    def _renderizar_lista_modulos(self):
        with ModoEscuroUniversal.pausado():
            for w in self.fr_lista.winfo_children():
                w.destroy()

            t = self.t
            r = self._resumo
            if r is None or not r.conectado:
                tk.Label(
                    self.fr_lista,
                    text="Informe o repositório GitHub (ex.: seu-usuario/central-modulos) e clique em Conectar.",
                    bg=t["bg_app"], fg=t["text_muted"], font=("Segoe UI", 9), pady=40,
                ).pack(fill="x")
                return

            termo = normalizar_texto(self.var_busca.get().strip())
            itens = []
            for m in (r.catalogo or ()):
                if self._filtro_status != "todos" and m.status != self._filtro_status:
                    continue
                if termo and termo not in normalizar_texto(f"{m.nome} {m.descricao} {m.arquivo}"):
                    continue
                itens.append(m)

            if not itens:
                tk.Label(self.fr_lista, text="Nenhum módulo encontrado neste filtro.", bg=t["bg_app"], fg=t["text_muted"], font=("Segoe UI", 9), pady=36).pack(fill="x")
                return

            for mod in itens:
                self._criar_linha_catalogo(mod)

    def _criar_linha_catalogo(self, mod: ModuloCatalogoItem):
        t = self.t
        row = tk.Frame(self.fr_lista, bg=t["bg_surface"], highlightthickness=1, highlightbackground=t["border_strong"], padx=10, pady=8)
        row.pack(fill="x", padx=6, pady=4)

        faixa = tk.Frame(row, bg=mod.cor, width=4)
        faixa.pack(side="left", fill="y", padx=(0, 10))

        tk.Label(row, text=mod.icone, bg=t["bg_surface"], fg=t["text_primary"], font=("Segoe UI Emoji", 15)).pack(side="left", padx=(0, 10))

        info = tk.Frame(row, bg=t["bg_surface"])
        info.pack(side="left", fill="x", expand=True)

        topo_i = tk.Frame(info, bg=t["bg_surface"])
        topo_i.pack(fill="x")
        tk.Label(topo_i, text=mod.nome, bg=t["bg_surface"], fg=t["text_primary"], font=("Segoe UI", 9, "bold"), anchor="w").pack(side="left")

        if mod.status == "atualizacao":
            st_txt, st_bg, st_fg = "ATUALIZAÇÃO", t["warn_bg"], t["warn_fg"]
        elif mod.status == "disponivel":
            st_txt, st_bg, st_fg = "DISPONÍVEL", t["info_bg"], t["info_fg"]
        else:
            st_txt, st_bg, st_fg = "ATUALIZADO", t["success_bg"], t["success_fg"]

        tk.Label(topo_i, text=st_txt, bg=st_bg, fg=st_fg, font=("Segoe UI", 7, "bold"), padx=6, pady=1).pack(side="left", padx=(8, 0))

        det = f"{truncar_texto(mod.descricao, 62)}  •  {mod.arquivo}"
        if mod.atualizado_em:
            det += f"  •  {mod.atualizado_em}"
        tk.Label(info, text=det, bg=t["bg_surface"], fg=t["text_muted"], font=("Segoe UI", 7), anchor="w").pack(fill="x", pady=(2, 0))

        # Botão INDIVIDUAL de ação para este módulo
        em_andamento = mod.arquivo in self._baixando
        if em_andamento:
            btn = self._criar_btn(row, "⏳ Baixando...", t["bg_subtle"], t["text_muted"], lambda: None, padx=12, pady=5)
            btn.config(state="disabled")
        elif mod.status == "atualizacao":
            btn = self._criar_btn(row, "🔄 Atualizar", t["accent"], "#FFFFFF", lambda m=mod: self._baixar_individual_async(m), padx=12, pady=5)
        elif mod.status == "disponivel":
            btn = self._criar_btn(row, "⬇️ Baixar", t["import_btn"], "#FFFFFF", lambda m=mod: self._baixar_individual_async(m), padx=14, pady=5)
        else:
            btn = self._criar_btn(row, "↻ Reinstalar", t["bg_subtle"], t["text_secondary"], lambda m=mod: self._baixar_individual_async(m), padx=10, pady=5)
        btn.pack(side="right", padx=(10, 0))

    def _baixar_individual_async(self, mod: ModuloCatalogoItem):
        if mod.arquivo in self._baixando:
            return
        self._baixando.add(mod.arquivo)
        self.lbl_prog.config(text=f"Baixando {mod.nome}...")
        self._renderizar_lista_modulos()

        def _worker():
            ok, msg = self.sync.baixar_modulo_individual(mod)
            novo_resumo = self.sync.verificar_atualizacoes() if ok else self._resumo

            def _fim():
                self._baixando.discard(mod.arquivo)
                if not self.winfo_exists():
                    return
                self._resumo = novo_resumo
                self.lbl_prog.config(text=msg, fg=self.t["success_fg"] if ok else self.t["danger_fg"])
                self._renderizar_resumo()
                if ok and callable(self._on_modulos_atualizados):
                    self._on_modulos_atualizados()
                elif not ok:
                    messagebox.showerror("Download", msg)

            with suppress(Exception):
                self.after(0, _fim)

        threading.Thread(target=_worker, daemon=True).start()

    def _atualizar_todos_pendentes_async(self):
        self.btn_atualizar_pendentes.config(state="disabled")
        self.lbl_prog.config(text="Atualizando módulos pendentes...")

        def _worker():
            qtd, _arqs, msg = self.sync.baixar_varios_modulos(None)
            novo_resumo = self.sync.verificar_atualizacoes()

            def _fim():
                if not self.winfo_exists():
                    return
                self._resumo = novo_resumo
                self.lbl_prog.config(text=msg, fg=self.t["success_fg"] if qtd > 0 else self.t["text_secondary"])
                self._renderizar_resumo()
                if qtd > 0 and callable(self._on_modulos_atualizados):
                    self._on_modulos_atualizados()

            with suppress(Exception):
                self.after(0, _fim)

        threading.Thread(target=_worker, daemon=True).start()

    def _baixar_central_async(self):
        self.lbl_prog.config(text="Baixando nova versão da Central...")

        def _worker():
            ok, msg, caminho = self.sync.baixar_atualizacao_central()

            def _fim():
                if not self.winfo_exists():
                    return
                if not ok:
                    messagebox.showerror("Atualizar Central", msg)
                    self.lbl_prog.config(text="")
                    return
                if caminho and caminho.lower().endswith(".py") and not getattr(sys, "frozen", False):
                    if messagebox.askyesno("Central Atualizada", f"{msg}\n\nDeseja reiniciar a Central agora?"):
                        subprocess.Popen([sys.executable, caminho])
                        self.master.destroy()
                        return
                else:
                    messagebox.showinfo("Central Atualizada", msg)
                self._reverificar_async()

            with suppress(Exception):
                self.after(0, _fim)

        threading.Thread(target=_worker, daemon=True).start()
# ======================== FIM DA PARTE 2 DE 3 ========================
# ======================== INÍCIO DA PARTE 3 DE 3 ========================
# ==============================================================================
# INTERFACE DA CENTRAL MODULAR (v6.3 — GITHUB + ATUALIZAÇÃO INDIVIDUAL)
# - Uso livre sem login; modificação/publicação de módulos restrita a ADM
# - Catálogo online no GitHub com download e atualização INDIVIDUAL por módulo
# - Aviso de atualização direto no card do módulo + barra superior + banner
# - Funcionamento offline garantido quando não houver internet
# ==============================================================================

class CentralFerramentasApp:
    PLACEHOLDER_BUSCA = "Buscar ferramentas, scripts ou módulos (Ctrl + F)"

    def __init__(self, root: tk.Tk):
        self.root = root
        self._cwd_original = os.getcwd()
        self._orig_maxsize = self.root.maxsize()
        self._tooltip = TooltipManager(self.root)

        cfg = carregar_config_central()
        _hidratar_cache_ast_do_disco(cfg.get("cache_ast"))

        self._tema_nome: str = cfg["tema"]
        self._escuro_nos_modulos: bool = cfg["escuro_nos_modulos"]
        self._modo_visualizacao: str = cfg["modo_visualizacao"]  # grade | lista
        self._ordenacao: str = cfg["ordenacao"]                  # ordem | az | recentes
        self._favoritos: set[str] = set(cfg["favoritos"])
        self._recentes: list[str] = list(cfg["recentes"])
        self._github_repo: str = cfg.get("github_repo", "")
        self._github_branch: str = cfg.get("github_branch", GITHUB_BRANCH_PADRAO) or GITHUB_BRANCH_PADRAO
        self._github_token: str = cfg.get("github_token", "")
        self._pasta_rede: str = cfg.get("pasta_rede", "")
        self._ultimo_usuario: str = cfg.get("ultimo_usuario", "")

        # Sessão de usuário (None = visitante / uso livre sem login)
        self._usuario_ativo: UsuarioInfo | None = None
        publicar_sessao_usuario_ambiente(None)

        # Sincronizador GitHub e Banco de Usuários
        self._sync = SincronizadorGitHub(self._obter_cfg_github)
        self._db = GerenciadorUsuariosDB(self._obter_pasta_rede, sync_github=self._sync)
        self._resumo_rede: ResumoAtualizacaoRede | None = None
        self._modulos_com_update: dict[str, ModuloCatalogoItem] = {}
        self._verificando_rede = False
        self._rede_after_id = None
        self._assinatura_aviso_rede: tuple | None = None

        self.filtro_var = tk.StringVar(self.root)
        self.modulos: list[ModuloInfo] = []
        self._filtrados_visiveis: list[ModuloInfo] = []
        self._pasta_sem_permissao = False
        self._filtro_tipo = "todos"  # todos | favoritos | abertos | integrados | externos | erros

        self._cols_atual = 4
        self._resize_after_id = None
        self._busca_after_id = None
        self._status_after_id = None
        self._scroll_after_id = None
        self._config_save_after_id = None

        self._busca_placeholder_ativo = True
        self._menu_ativo = False
        self._voltando_menu = False
        self._primeira_exibicao = True
        self._scan_token = 0

        # Cache de imagens PhotoImage para os cards com gradiente
        self._card_img_cache: dict[tuple, tk.PhotoImage] = {}

        # Estado do sistema de abas
        self._abas: dict[str, AbaModulo] = {}
        self._ordem_abas: list[str] = []
        self._aba_ativa: str = "menu"
        self._seq_aba = 0
        self._tab_widgets: dict[str, dict[str, object]] = {}
        self._tabs_ordem_renderizada: list[str] = []

        # Containers persistentes (barra de abas SEMPRE fixa + pilha de conteúdo)
        self._barra_abas: tk.Frame | None = None
        self._tabs_canvas: tk.Canvas | None = None
        self._tabs_inner: tk.Frame | None = None
        self._tabs_canvas_win: int | None = None
        self._btn_tab_menu: dict[str, object] | None = None
        self._btn_abrir_modulo_topo: tk.Button | None = None
        self._btn_rede_topo: tk.Button | None = None
        self._btn_usuario_topo: tk.Button | None = None
        self._btn_scroll_tabs_esq: tk.Button | None = None
        self._btn_scroll_tabs_dir: tk.Button | None = None
        self._menu_rapido_popup: tk.Menu | None = None
        self._menu_aba_contexto: tk.Menu | None = None
        self._menu_usuario_popup: tk.Menu | None = None
        self._conteudo_stack: tk.Frame | None = None
        self._menu_container: tk.Frame | None = None

        # Referências de widgets do menu principal
        self._menu_contexto: tk.Menu | None = None
        self._dnd_alvo: tk.Widget | None = None
        self._cards_cache: dict[str, dict[str, object]] = {}
        self._nav_itens: dict[str, dict[str, object]] = {}
        self._ultimo_layout_grade: tuple | None = None
        self._ultimas_cols_config: tuple[bool, int, bool] | None = None
        self._card_adicionar: tk.Widget | None = None
        self._estado_vazio_frame: tk.Frame | None = None
        self._nav_container: tk.Frame | None = None

        self.btn_escuro_modulos: tk.Button | None = None
        self.lbl_secao_titulo: tk.Label | None = None
        self.lbl_secao_sub: tk.Label | None = None
        self.btn_ordenar: tk.Button | None = None
        self.btn_view_grade: tk.Button | None = None
        self.btn_view_lista: tk.Button | None = None
        self.search_box: tk.Frame | None = None
        self.entry_busca: tk.Entry | None = None
        self.btn_limpar_busca: tk.Button | None = None
        self.banner_permissao: tk.Frame | None = None
        self.banner_atualizacao: tk.Frame | None = None
        self.canvas: tk.Canvas | None = None
        self.grid_frame: tk.Frame | None = None
        self.lbl_status: tk.Label | None = None
        self.lbl_feedback: tk.Label | None = None

        self.root.protocol("WM_DELETE_WINDOW", self._ao_fechar_app)
        self._inicializar_estrutura_base()
        _GerenciadorBindsAbas.instalar(self.root)
        self._vincular_atalhos_globais()
        self.mostrar_menu_principal()

        # Prepara banco local/cache e inicia verificação periódica no GitHub
        threading.Thread(target=self._db.preparar_banco_se_possivel, daemon=True).start()
        self.root.after(700, lambda: self._verificar_rede_async(silencioso=True))
        self._agendar_verificacao_rede()

    @property
    def t(self) -> dict[str, str]:
        return TEMAS[self._tema_nome]

    def _caminhos_em_execucao(self) -> set[str]:
        return {aba.modulo.caminho for aba in self._abas.values()}

    def _eh_adm_logado(self) -> bool:
        return self._usuario_ativo is not None and self._usuario_ativo.eh_adm

    def _obter_pasta_rede(self) -> str:
        return self._pasta_rede

    def _obter_cfg_github(self) -> tuple[str, str, str]:
        return self._github_repo, self._github_branch, self._github_token

    def _obter_cfg_rede_completa(self) -> tuple[str, str, str, str]:
        return self._github_repo, self._github_branch, self._github_token, self._pasta_rede

    def _salvar_cfg_rede_completa(self, repo: str, branch: str, token: str, pasta_lan: str):
        self._github_repo = normalizar_repo_github(repo)
        self._github_branch = (branch or GITHUB_BRANCH_PADRAO).strip() or GITHUB_BRANCH_PADRAO
        self._github_token = (token or "").strip()
        self._pasta_rede = (pasta_lan or "").strip()
        self._salvar_preferencias(imediato=True)
        threading.Thread(target=self._db.preparar_banco_se_possivel, daemon=True).start()
        self._verificar_rede_async(silencioso=True)

    def _salvar_repo_publico(self, repo: str, branch: str):
        """Permite a qualquer computador conectar-se ao repositório público sem alterar o token."""
        self._github_repo = normalizar_repo_github(repo)
        self._github_branch = (branch or GITHUB_BRANCH_PADRAO).strip() or GITHUB_BRANCH_PADRAO
        self._salvar_preferencias(imediato=True)
        self._verificar_rede_async(silencioso=True)

    def _exigir_adm(self, acao: str) -> bool:
        if self._eh_adm_logado():
            return True
        resp = messagebox.askyesno(
            "Permissão Exclusiva de ADM",
            f"A ação '{acao}' só pode ser feita por um usuário com cargo ADM.\n\n"
            "O uso normal das ferramentas e o download/atualização do catálogo continuam livres sem login.\n"
            "Deseja fazer login como ADM agora?",
            icon="warning",
        )
        if resp:
            self.abrir_dialogo_login("login")
        return False

    # --------------------------------------------------------------------------
    # LOGIN, CONTA, PAINEL ADM, CATÁLOGO GITHUB E ATUALIZAÇÃO INDIVIDUAL
    # --------------------------------------------------------------------------
    def abrir_dialogo_login(self, aba_inicial: str = "login"):
        self._db.preparar_banco_se_possivel()
        DialogLoginCadastro(
            self.root,
            self._tema_nome,
            self._db,
            self._ultimo_usuario,
            on_login_sucesso=self._ao_efetuar_login,
            aba_inicial=aba_inicial,
        )

    def _ao_efetuar_login(self, usuario: UsuarioInfo, msg: str):
        self._usuario_ativo = usuario
        self._ultimo_usuario = usuario.nome_completo
        publicar_sessao_usuario_ambiente(usuario)
        self._salvar_preferencias(imediato=True)
        self.mostrar_menu_principal()
        papel = "ADM" if usuario.eh_adm else "Usuário Comum"
        self._mostrar_feedback(f"✓ Conectado como {usuario.nome_completo} ({papel}) • {msg}", duracao_ms=4500)

    def _ao_atualizar_usuario_ativo(self, usuario: UsuarioInfo):
        self._usuario_ativo = usuario
        self._ultimo_usuario = usuario.nome_completo
        publicar_sessao_usuario_ambiente(usuario)
        self._salvar_preferencias(imediato=True)
        self._construir_conteudo_barra_abas()
        self._renderizar_grade()

    def _fazer_logout(self):
        if self._usuario_ativo is None:
            return
        nome_ant = self._usuario_ativo.nome_completo
        self._usuario_ativo = None
        publicar_sessao_usuario_ambiente(None)
        self.mostrar_menu_principal()
        self._mostrar_feedback(
            f"Sessão de {nome_ant} encerrada (uso livre sem login ativo)",
            cor=self.t["text_secondary"],
            duracao_ms=3800,
        )

    def abrir_painel_admin(self):
        if not self._exigir_adm("acessar o Painel Administrativo"):
            return
        if self._usuario_ativo is None:
            return
        DialogPainelAdmin(
            self.root,
            self._tema_nome,
            self._usuario_ativo,
            self._db,
            self._sync,
            obter_cfg_rede_cb=self._obter_cfg_rede_completa,
            salvar_cfg_rede_cb=self._salvar_cfg_rede_completa,
            on_usuario_atualizado_cb=self._ao_atualizar_usuario_ativo,
            on_publicacao_rede_cb=lambda: self._verificar_rede_async(silencioso=True),
        )

    def abrir_catalogo_github(self):
        DialogCatalogoGitHub(
            self.root,
            self._tema_nome,
            self._sync,
            self._resumo_rede,
            self._usuario_ativo,
            obter_cfg_github_cb=self._obter_cfg_github,
            salvar_repo_cb=self._salvar_repo_publico,
            on_modulos_atualizados_cb=self._ao_baixar_modulos_github,
        )

    def _ao_baixar_modulos_github(self):
        invalidar_cache_modulo()
        self.recarregar_lista_async(mostrar_feedback=True)
        self._verificar_rede_async(silencioso=True)

    def atualizar_modulo_individual_github(self, mod: ModuloInfo):
        """Atualiza apenas este módulo específico diretamente do GitHub (livre para todos)."""
        self._mostrar_feedback(f"⏳ Atualizando '{mod.nome}' do GitHub...", cor=self.t["info_fg"], duracao_ms=8000)

        def _worker():
            ok, msg = self._sync.baixar_modulo_individual(mod.arquivo)

            def _fim():
                if not self.root.winfo_exists():
                    return
                if ok:
                    self._modulos_com_update.pop(mod.arquivo, None)
                    self._mostrar_feedback(f"✓ {msg}", cor=self.t["success_fg"], duracao_ms=4200)
                    self._ao_baixar_modulos_github()
                    # Se o módulo estiver aberto em alguma aba, avisa que pode recarregar
                    abas_abertas = [tid for tid, a in self._abas.items() if a.modulo.arquivo == mod.arquivo]
                    if abas_abertas:
                        if messagebox.askyesno(
                            "Módulo Atualizado",
                            f"'{mod.nome}' foi atualizado com sucesso!\nEle está aberto em uma aba. Deseja recarregar agora?",
                        ):
                            for tid in abas_abertas:
                                self.recarregar_aba(tid)
                else:
                    messagebox.showerror("Atualizar Módulo", msg)
                    self._mostrar_feedback(f"⚠️ {msg}", cor=self.t["danger_fg"], duracao_ms=4500)

            with suppress(Exception):
                self.root.after(0, _fim)

        threading.Thread(target=_worker, daemon=True).start()

    def _abrir_menu_usuario_topo(self):
        if self._btn_usuario_topo is None or not self._btn_usuario_topo.winfo_exists():
            return

        if self._usuario_ativo is None:
            self.abrir_dialogo_login("login")
            return

        self._destruir_menu_popup("_menu_usuario_popup")
        t = self.t
        with ModoEscuroUniversal.pausado():
            menu = tk.Menu(
                self.root,
                tearoff=0,
                bg=t["bg_surface"],
                fg=t["text_primary"],
                activebackground=t["accent"],
                activeforeground="#FFFFFF",
                font=("Segoe UI", 9),
            )
            ModoEscuroUniversal.registrar_prefixo_ignorado(menu)
            self._menu_usuario_popup = menu

            cargo_lbl = "Administrador (ADM)" if self._usuario_ativo.eh_adm else "Usuário Comum"
            menu.add_command(label=f"👤  {self._usuario_ativo.nome_completo}  [{cargo_lbl}]", state="disabled")
            menu.add_separator()
            if self._usuario_ativo.eh_adm:
                menu.add_command(label="🛡️  Painel ADM (Usuários, Códigos e GitHub)", command=self.abrir_painel_admin)
                menu.add_command(label="☁️  Atualizar / Publicar Módulos (ADM)", command=self.atualizar_modulos_manual_adm)
                menu.add_separator()
            menu.add_command(label="🐙  Catálogo Online e Atualizações", command=self.abrir_catalogo_github)
            menu.add_command(label="🔄  Trocar de Usuário", command=lambda: self.abrir_dialogo_login("login"))
            menu.add_command(label="➕  Cadastrar Novo Usuário (com código)", command=lambda: self.abrir_dialogo_login("cadastro"))
            menu.add_separator()
            menu.add_command(
                label="🚪  Sair da Conta (continuar sem login)",
                foreground=t["danger_fg"],
                activeforeground=t["danger_fg"],
                command=self._fazer_logout,
            )

        x = self._btn_usuario_topo.winfo_rootx()
        y = self._btn_usuario_topo.winfo_rooty() + self._btn_usuario_topo.winfo_height() + 2
        try:
            menu.tk_popup(x, y)
        finally:
            menu.grab_release()

    def _agendar_verificacao_rede(self):
        if self._rede_after_id is not None:
            with suppress(Exception):
                self.root.after_cancel(self._rede_after_id)
        self._rede_after_id = self.root.after(INTERVALO_VERIFICACAO_REDE_MS, self._ciclo_verificacao_rede)

    def _ciclo_verificacao_rede(self):
        self._rede_after_id = None
        if self.root.winfo_exists():
            self._verificar_rede_async(silencioso=True)
            self._agendar_verificacao_rede()

    def _verificar_rede_async(self, silencioso: bool = True):
        if self._verificando_rede:
            return
        self._verificando_rede = True

        def _worker():
            try:
                resumo = self._sync.verificar_atualizacoes()
                if resumo.conectado:
                    if resumo.db_usuarios_sha256:
                        self._db.sincronizar_com_github_baixar(resumo.db_usuarios_sha256)
                    self._db.sincronizar_cache_local()
            except Exception as e:
                resumo = ResumoAtualizacaoRede(conectado=False, mensagem=f"Offline: {e}", catalogo=[])
            with suppress(Exception):
                self.root.after(0, lambda: self._aplicar_resumo_rede(resumo, silencioso))

        threading.Thread(target=_worker, daemon=True).start()

    def _aplicar_resumo_rede(self, resumo: ResumoAtualizacaoRede, silencioso: bool):
        self._verificando_rede = False
        self._resumo_rede = resumo
        self._modulos_com_update = {m.arquivo: m for m in resumo.modulos_atualizados}

        self._atualizar_indicador_rede_topo()
        self._atualizar_banner_atualizacao()
        self._atualizar_badges_update_cards()

        if resumo.conectado and (resumo.central_disponivel or resumo.total_atualizacoes > 0):
            assinatura = (
                resumo.central_versao_rede if resumo.central_disponivel else "",
                tuple(f"{m.arquivo}:{m.sha256}" for m in resumo.modulos_atualizados),
            )
            if assinatura != self._assinatura_aviso_rede:
                self._assinatura_aviso_rede = assinatura
                partes = []
                if resumo.total_atualizacoes:
                    partes.append(f"{resumo.total_atualizacoes} módulo(s) com atualização")
                if resumo.central_disponivel:
                    partes.append(f"Central v{resumo.central_versao_rede}")
                self._mostrar_feedback(
                    f"🔔 Novidade no GitHub: {' e '.join(partes)}",
                    cor=self.t["info_fg"],
                    duracao_ms=6500,
                )
        elif not silencioso:
            cor = self.t["success_fg"] if resumo.conectado else self.t["warn_fg"]
            self._mostrar_feedback(resumo.mensagem, cor=cor, duracao_ms=3500)

    def _atualizar_indicador_rede_topo(self):
        btn = self._btn_rede_topo
        if btn is None or not btn.winfo_exists():
            return
        t = self.t
        r = self._resumo_rede

        if not self._github_repo:
            txt = "🐙 Catálogo"
            bg = t["bg_subtle"]
            fg = t["text_muted"]
            dica = "Repositório GitHub não configurado (modo offline)\nClique para conectar e baixar módulos"
        elif r is None:
            txt = "🐙 GitHub..."
            bg = t["bg_subtle"]
            fg = t["text_secondary"]
            dica = f"Consultando catálogo em {self._github_repo}..."
        elif not r.conectado:
            txt = "⚪ Offline"
            bg = t["bg_subtle"]
            fg = t["text_muted"]
            dica = f"{r.mensagem}\nA Central continua funcionando normalmente sem internet."
        elif r.total_atualizacoes > 0 or r.central_disponivel:
            qtd = r.total_atualizacoes + (1 if r.central_disponivel else 0)
            txt = f"🔔 Atualização ({qtd})"
            bg = t["accent"]
            fg = "#FFFFFF"
            dica = f"Há {qtd} atualização(ões) no GitHub! Clique para atualizar individualmente."
        elif r.total_novos > 0:
            txt = f"⬇️ Catálogo ({r.total_novos})"
            bg = t["info_bg"]
            fg = t["info_fg"]
            dica = f"{r.total_novos} módulo(s) disponível(is) para download no GitHub."
        else:
            txt = "🟢 Online"
            bg = t["success_bg"]
            fg = t["success_fg"]
            dica = f"Conectado a {self._github_repo}\nTodos os módulos instalados estão atualizados."

        hover = misturar_cor(bg, "#000000", 0.14)
        with ModoEscuroUniversal.pausado():
            btn._bg_normal = bg
            btn._bg_hover = hover
            btn.config(text=txt, bg=bg, fg=fg, activebackground=hover, activeforeground=fg)
            self._tooltip.registrar(btn, dica)

    def _atualizar_banner_atualizacao(self):
        banner = self.banner_atualizacao
        if banner is None or not banner.winfo_exists():
            return

        with ModoEscuroUniversal.pausado():
            for w in banner.winfo_children():
                w.destroy()

            r = self._resumo_rede
            if r is not None and r.conectado and (r.central_disponivel or r.total_atualizacoes > 0):
                t = self.t
                partes = []
                if r.total_atualizacoes > 0:
                    nomes = ", ".join(m.nome for m in r.modulos_atualizados[:3])
                    extra = f" (+{r.total_atualizacoes - 3})" if r.total_atualizacoes > 3 else ""
                    partes.append(f"{r.total_atualizacoes} módulo(s) com atualização: {nomes}{extra}")
                if r.central_disponivel:
                    partes.append(f"Central v{r.central_versao_rede}")

                tk.Label(
                    banner,
                    text=f"🔔 Atualização disponível no GitHub — {' • '.join(partes)}",
                    bg=t["info_bg"],
                    fg=t["info_fg"],
                    font=("Segoe UI", 8, "bold"),
                    anchor="w",
                ).pack(side="left", fill="x", expand=True)

                self._criar_botao_hover(
                    banner,
                    text="🐙 Escolher / Atualizar",
                    bg=t["accent"],
                    fg="#FFFFFF",
                    hover_bg=t["accent_hover"],
                    padx=10,
                    pady=4,
                    command=self.abrir_catalogo_github,
                ).pack(side="right", padx=(8, 0))

                if not banner.winfo_ismapped() and self.canvas is not None:
                    banner.pack(fill="x", padx=24, pady=(0, 8), before=self.canvas.master)
            elif banner.winfo_ismapped():
                banner.pack_forget()

    def _publicar_caminhos_no_github_async(self, caminhos: list[str], aviso_sem_config: bool = False):
        if not self._eh_adm_logado() or not caminhos:
            return
        if not self._sync.pode_publicar():
            if aviso_sem_config:
                self._mostrar_feedback(
                    "Salvo localmente. Configure Repositório e Token no Painel ADM para publicar no GitHub.",
                    cor=self.t["warn_fg"],
                    duracao_ms=5500,
                )
            return

        admin = self._usuario_ativo
        self._mostrar_feedback(f"☁️ Publicando {len(caminhos)} módulo(s) no GitHub...", cor=self.t["info_fg"], duracao_ms=10000)

        def _worker():
            ok_cnt = 0
            erros = []
            for cam in caminhos:
                ok, msg = self._sync.publicar_modulo_na_internet(cam, admin)
                if ok:
                    ok_cnt += 1
                else:
                    erros.append(msg)

            def _fim():
                if not self.root.winfo_exists():
                    return
                if ok_cnt:
                    self._mostrar_feedback(
                        f"☁️ {ok_cnt} módulo(s) publicado(s) no GitHub! Todos serão notificados.",
                        cor=self.t["success_fg"],
                        duracao_ms=5000,
                    )
                elif erros:
                    self._mostrar_feedback(f"⚠️ GitHub: {erros[0]}", cor=self.t["warn_fg"], duracao_ms=5200)
                self._verificar_rede_async(silencioso=True)

            with suppress(Exception):
                self.root.after(0, _fim)

        threading.Thread(target=_worker, daemon=True).start()

    def atualizar_modulos_manual_adm(self):
        """Atualização manual exclusiva ADM: escolhe .py para atualizar local + GitHub ou publica alterações locais."""
        if not self._exigir_adm("atualizar módulos manualmente"):
            return

        caminhos = filedialog.askopenfilenames(
            title="Atualizar Módulos (ADM) — Selecione os arquivos .py (ou Cancelar para sincronizar os locais com o GitHub)",
            filetypes=[("Arquivos Python", "*.py")],
        )
        if caminhos:
            self._importar_lista_arquivos(caminhos)
            return

        if not self._sync.pode_publicar():
            if messagebox.askyesno(
                "GitHub não configurado",
                "Configure o repositório e o Token no Painel ADM para publicar módulos na internet.\nDeseja abrir o Painel ADM agora?",
            ):
                self.abrir_painel_admin()
            return

        if messagebox.askyesno(
            "Publicar Módulos no GitHub (ADM)",
            f"Deseja verificar e publicar os módulos locais alterados de:\n{PASTA_MODULOS}\n\n"
            f"para o repositório GitHub:\n{self._github_repo}\n\n"
            "Cada módulo publicado ficará disponível individualmente para download e atualização.",
        ):
            self._mostrar_feedback("☁️ Publicando módulos alterados no GitHub...", cor=self.t["info_fg"], duracao_ms=15000)

            def _worker():
                qtd, msg = self._sync.publicar_todos_modulos_na_internet(self._usuario_ativo)

                def _fim():
                    if not self.root.winfo_exists():
                        return
                    self._mostrar_feedback(msg, cor=self.t["success_fg"] if qtd > 0 else self.t["text_secondary"], duracao_ms=5000)
                    self._verificar_rede_async(silencioso=True)

                with suppress(Exception):
                    self.root.after(0, _fim)

            threading.Thread(target=_worker, daemon=True).start()

    def publicar_modulo_especifico_github(self, mod: ModuloInfo):
        if not self._exigir_adm("publicar atualização de módulo no GitHub"):
            return
        self._publicar_caminhos_no_github_async([mod.caminho], aviso_sem_config=True)

    # --------------------------------------------------------------------------
    # UTILITÁRIOS INTERNOS, PREFERÊNCIAS E ESTRUTURA BASE
    # --------------------------------------------------------------------------
    def _obter_img_card_gradiente(
        self,
        cor_topo: str,
        cor_base: str,
        cor_borda: str,
        bg_externo: str,
        esp_borda: int = 1,
    ) -> tk.PhotoImage:
        chave = (TILE_SIZE, TILE_RADIUS, cor_topo, cor_base, cor_borda, bg_externo, esp_borda)
        img = self._card_img_cache.get(chave)
        if img is None:
            ppm = gerar_ppm_card_gradiente(
                TILE_SIZE,
                TILE_SIZE,
                TILE_RADIUS,
                cor_topo,
                cor_base,
                cor_borda,
                bg_externo,
                esp_borda=esp_borda,
            )
            img = tk.PhotoImage(data=ppm, format="PPM")
            self._card_img_cache[chave] = img
        return img

    def _destruir_menu_popup(self, attr_nome: str):
        menu = getattr(self, attr_nome, None)
        if menu is not None:
            ModoEscuroUniversal.remover_prefixo_ignorado(menu)
            with suppress(Exception):
                menu.destroy()
            setattr(self, attr_nome, None)

    def _montar_dict_preferencias(self) -> dict:
        return {
            "tema": self._tema_nome,
            "escuro_nos_modulos": self._escuro_nos_modulos,
            "modo_visualizacao": self._modo_visualizacao,
            "ordenacao": self._ordenacao,
            "favoritos": sorted(self._favoritos),
            "recentes": self._recentes[:30],
            "github_repo": self._github_repo,
            "github_branch": self._github_branch,
            "github_token": self._github_token,
            "pasta_rede": self._pasta_rede,
            "ultimo_usuario": self._ultimo_usuario,
        }

    def _salvar_preferencias(self, imediato: bool = False):
        if self._config_save_after_id is not None:
            with suppress(Exception):
                self.root.after_cancel(self._config_save_after_id)
            self._config_save_after_id = None

        if imediato:
            salvar_config_central(self._montar_dict_preferencias())
        else:
            with suppress(Exception):
                self._config_save_after_id = self.root.after(220, self._flush_preferencias_async)

    def _flush_preferencias_async(self):
        self._config_save_after_id = None
        dados = self._montar_dict_preferencias()
        threading.Thread(target=salvar_config_central, args=(dados,), daemon=True).start()

    def _registrar_uso_modulo(self, arquivo: str):
        with suppress(ValueError):
            self._recentes.remove(arquivo)
        self._recentes.insert(0, arquivo)
        del self._recentes[30:]
        self._salvar_preferencias(imediato=True)

    def _ao_fechar_app(self):
        if self._abas:
            qtd = len(self._abas)
            plural = "módulo aberto" if qtd == 1 else "módulos abertos"
            if not messagebox.askyesno(
                "Fechar Central de Ferramentas",
                f"Existem {qtd} {plural} em abas.\nDeseja encerrar todos e fechar a Central?",
                icon="warning",
            ):
                return

        if self._config_save_after_id is not None:
            self._salvar_preferencias(imediato=True)
        self._cancelar_timers()
        self._tooltip.limpar_registros()

        for tab_id in list(self._ordem_abas):
            aba = self._abas.pop(tab_id, None)
            if aba is not None:
                aba.host._fechando_pela_central = True
                with suppress(Exception):
                    if aba.host.winfo_exists():
                        aba.host.destroy()
                sys.modules.pop(aba.nome_interno, None)
        self._ordem_abas.clear()
        self._tab_widgets.clear()
        self._tabs_ordem_renderizada.clear()
        self._card_img_cache.clear()

        _GerenciadorBindsAbas.desinstalar()
        ModoEscuroUniversal.desativar(self.root)
        ModoEscuroUniversal.limpar_prefixos_ignorados()
        with suppress(Exception):
            self.root.destroy()

    def _configurar_estilo_ttk(self):
        t = self.t
        with ModoEscuroUniversal.pausado(), suppress(Exception):
            style = ttk.Style(self.root)
            if "clam" in style.theme_names() and not self._abas:
                style.theme_use("clam")
            style.configure(
                "Central.Vertical.TScrollbar",
                gripcount=0,
                background=t["scroll_thumb"],
                darkcolor=t["scroll_thumb"],
                lightcolor=t["scroll_thumb"],
                troughcolor=t["bg_app"],
                bordercolor=t["bg_app"],
                arrowcolor=t["scroll_arrow"],
            )

    def _cancelar_timers(self):
        for attr in (
            "_resize_after_id",
            "_busca_after_id",
            "_status_after_id",
            "_scroll_after_id",
            "_config_save_after_id",
            "_rede_after_id",
        ):
            timer_id = getattr(self, attr, None)
            if timer_id is not None:
                with suppress(Exception):
                    self.root.after_cancel(timer_id)
                setattr(self, attr, None)

    def _inicializar_estrutura_base(self):
        with ModoEscuroUniversal.pausado():
            t = self.t
            self._barra_abas = tk.Frame(self.root, bg=t["bg_tabbar"], height=TABBAR_HEIGHT, highlightthickness=0)
            self._barra_abas.pack(side="top", fill="x")
            self._barra_abas.pack_propagate(False)
            ModoEscuroUniversal.registrar_prefixo_ignorado(self._barra_abas)

            self._conteudo_stack = tk.Frame(self.root, bg=t["bg_app"])
            self._conteudo_stack.pack(fill="both", expand=True)

            self._construir_conteudo_barra_abas()

    def _vincular_atalhos_globais(self):
        self.root.bind_all("<MouseWheel>", self._ao_rolar_mouse, add="+")
        self.root.bind_all("<Button-4>", self._ao_rolar_mouse_linux, add="+")
        self.root.bind_all("<Button-5>", self._ao_rolar_mouse_linux, add="+")
        self.root.bind_all("<Control-f>", self._atalho_focar_busca, add="+")
        self.root.bind_all("<Control-F>", self._atalho_focar_busca, add="+")
        self.root.bind_all("<F5>", self._atalho_atualizar_menu, add="+")
        self.root.bind_all("<Escape>", self._atalho_escape, add="+")
        self.root.bind_all("<Control-Tab>", self._atalho_proxima_aba, add="+")
        self.root.bind_all("<Control-ISO_Left_Tab>", self._atalho_aba_anterior, add="+")
        self.root.bind_all("<Control-Shift-Tab>", self._atalho_aba_anterior, add="+")
        self.root.bind_all("<Control-w>", self._atalho_fechar_aba_ativa, add="+")
        self.root.bind_all("<Control-W>", self._atalho_fechar_aba_ativa, add="+")
        self.root.bind_all("<Control-t>", self._atalho_abrir_menu_rapido, add="+")
        self.root.bind_all("<Control-T>", self._atalho_abrir_menu_rapido, add="+")

    def _atalho_atualizar_menu(self, _event=None):
        if self._menu_ativo:
            self.recarregar_lista_async(mostrar_feedback=True)
            self._verificar_rede_async(silencioso=False)
            return "break"
        return None

    def _atalho_escape(self, _event=None):
        if self._menu_ativo:
            self._limpar_filtros()
        return None

    def _atalho_proxima_aba(self, _event=None):
        if not self._ordem_abas:
            return None
        sequencia = ["menu", *self._ordem_abas]
        idx = sequencia.index(self._aba_ativa) if self._aba_ativa in sequencia else 0
        self._selecionar_aba(sequencia[(idx + 1) % len(sequencia)])
        return "break"

    def _atalho_aba_anterior(self, _event=None):
        if not self._ordem_abas:
            return None
        sequencia = ["menu", *self._ordem_abas]
        idx = sequencia.index(self._aba_ativa) if self._aba_ativa in sequencia else 0
        self._selecionar_aba(sequencia[(idx - 1) % len(sequencia)])
        return "break"

    def _atalho_fechar_aba_ativa(self, _event=None):
        if self._aba_ativa != "menu" and self._aba_ativa in self._abas:
            self.fechar_aba(self._aba_ativa)
            return "break"
        return None

    def _atalho_abrir_menu_rapido(self, _event=None):
        if self._btn_abrir_modulo_topo is not None and self._btn_abrir_modulo_topo.winfo_exists():
            self._abrir_menu_rapido_modulos()
            return "break"
        return None

    # --------------------------------------------------------------------------
    # BARRA SUPERIOR DE ABAS FIXA + CATÁLOGO GITHUB + CONTA DE USUÁRIO
    # --------------------------------------------------------------------------
    def _construir_conteudo_barra_abas(self):
        if self._barra_abas is None or not self._barra_abas.winfo_exists():
            return

        t = self.t
        self._tab_widgets.clear()
        self._tabs_ordem_renderizada.clear()

        with ModoEscuroUniversal.pausado():
            for w in list(self._barra_abas.winfo_children()):
                with suppress(Exception):
                    w.destroy()

            self._barra_abas.config(bg=t["bg_tabbar"])

            linha_inferior = tk.Frame(self._barra_abas, bg=t["border"], height=1)
            linha_inferior.pack(side="bottom", fill="x")

            corpo_bar = tk.Frame(self._barra_abas, bg=t["bg_tabbar"])
            corpo_bar.pack(fill="both", expand=True, padx=10)

            menu_box = tk.Frame(
                corpo_bar,
                bg=t["bg_tab_active"],
                cursor="hand2",
                highlightthickness=1,
                highlightbackground=t["tab_border_active"],
            )
            menu_box.pack(side="left", fill="y", pady=(5, 0), padx=(0, 6))

            menu_inner = tk.Frame(menu_box, bg=t["bg_tab_active"], padx=11)
            menu_inner.pack(fill="both", expand=True)

            lbl_m_dot = tk.Label(menu_inner, text="●", bg=t["bg_tab_active"], fg=t["accent"], font=("Segoe UI", 7), cursor="hand2")
            lbl_m_dot.pack(side="left", padx=(0, 4))

            lbl_m_ico = tk.Label(menu_inner, text="☰", bg=t["bg_tab_active"], fg=t["tab_text_active"], font=("Segoe UI", 9, "bold"), cursor="hand2")
            lbl_m_ico.pack(side="left", padx=(0, 5))

            lbl_m_txt = tk.Label(menu_inner, text="Menu", bg=t["bg_tab_active"], fg=t["tab_text_active"], font=("Segoe UI", 8, "bold"), cursor="hand2")
            lbl_m_txt.pack(side="left")

            menu_bar_ativa = tk.Frame(menu_box, bg=t["accent"], height=3)
            menu_bar_ativa.pack(side="bottom", fill="x")

            self._btn_tab_menu = {
                "box": menu_box,
                "inner": menu_inner,
                "dot": lbl_m_dot,
                "ico": lbl_m_ico,
                "txt": lbl_m_txt,
                "bar": menu_bar_ativa,
                "widgets_bg": (menu_box, menu_inner, lbl_m_dot, lbl_m_ico, lbl_m_txt),
                "ativa": True,
                "bg_normal": t["bg_tab_active"],
                "bg_hover": t["bg_tab_hover"],
            }

            def _entrar_menu(_e):
                it = self._btn_tab_menu
                if it and not it["ativa"]:
                    for w_ in it["widgets_bg"]:
                        w_.config(bg=it["bg_hover"])

            def _sair_menu(_e):
                it = self._btn_tab_menu
                if not it or it["ativa"] or not it["box"].winfo_exists():
                    return
                x = it["box"].winfo_pointerx() - it["box"].winfo_rootx()
                y = it["box"].winfo_pointery() - it["box"].winfo_rooty()
                if not (0 <= x < it["box"].winfo_width() and 0 <= y < it["box"].winfo_height()):
                    for w_ in it["widgets_bg"]:
                        w_.config(bg=it["bg_normal"])

            for w_ in (menu_box, menu_inner, lbl_m_dot, lbl_m_ico, lbl_m_txt, menu_bar_ativa):
                w_.bind("<Enter>", _entrar_menu)
                w_.bind("<Leave>", _sair_menu)
                w_.bind("<Button-1>", lambda _e: self._selecionar_aba("menu"))
            self._tooltip.registrar(menu_box, "Tela inicial da Central (mantém todas as abas abertas)")

            acoes_dir = tk.Frame(corpo_bar, bg=t["bg_tabbar"])
            acoes_dir.pack(side="right", fill="y", pady=6)

            if self._usuario_ativo is None:
                usr_txt, usr_bg, usr_fg = "👤 Entrar", t["bg_subtle"], t["text_primary"]
                usr_dica = "Uso livre sem login • Clique para entrar ou criar usuário com código do ADM"
            elif self._usuario_ativo.eh_adm:
                usr_txt = f"🛡️ {truncar_texto(self._usuario_ativo.nome_completo, 18)} (ADM)"
                usr_bg, usr_fg = "#14532D", "#DCFCE7"
                usr_dica = f"Administrador conectado: {self._usuario_ativo.nome_completo}"
            else:
                usr_txt = f"👤 {truncar_texto(self._usuario_ativo.nome_completo, 18)}"
                usr_bg, usr_fg = t["info_bg"], t["info_fg"]
                usr_dica = f"Usuário comum: {self._usuario_ativo.nome_completo}\nSeu nome é registrado automaticamente nos documentos"

            self._btn_usuario_topo = self._criar_botao_hover(
                acoes_dir, text=usr_txt, bg=usr_bg, fg=usr_fg, font=("Segoe UI", 8, "bold"),
                padx=10, pady=3, command=self._abrir_menu_usuario_topo, tooltip=usr_dica,
            )
            self._btn_usuario_topo.pack(side="right", padx=(6, 0))

            self._btn_rede_topo = self._criar_botao_hover(
                acoes_dir, text="🐙 Catálogo", bg=t["bg_subtle"], fg=t["text_muted"], font=("Segoe UI", 8, "bold"),
                padx=9, pady=3, command=self.abrir_catalogo_github, tooltip="Catálogo online de módulos (GitHub)",
            )
            self._btn_rede_topo.pack(side="right", padx=(6, 0))
            self._atualizar_indicador_rede_topo()

            self._btn_abrir_modulo_topo = self._criar_botao_hover(
                acoes_dir, text="＋  Abrir Módulo", bg=t["bg_subtle"], fg=t["text_primary"], hover_bg=t["bg_subtle_hover"],
                font=("Segoe UI", 8, "bold"), padx=11, pady=3, command=self._abrir_menu_rapido_modulos,
                tooltip="Abrir ou alternar rapidamente para qualquer módulo (Ctrl+T)",
            )
            self._btn_abrir_modulo_topo.pack(side="right", padx=(6, 0))

            self._btn_scroll_tabs_dir = self._criar_botao_hover(
                acoes_dir, text="▸", bg=t["bg_tab_inactive"], fg=t["tab_text"], hover_bg=t["bg_tab_hover"],
                font=("Segoe UI", 8, "bold"), padx=6, pady=2, command=lambda: self._rolar_barra_abas(1),
                tooltip="Rolar abas para a direita",
            )
            self._btn_scroll_tabs_esq = self._criar_botao_hover(
                acoes_dir, text="◂", bg=t["bg_tab_inactive"], fg=t["tab_text"], hover_bg=t["bg_tab_hover"],
                font=("Segoe UI", 8, "bold"), padx=6, pady=2, command=lambda: self._rolar_barra_abas(-1),
                tooltip="Rolar abas para a esquerda",
            )

            self._tabs_canvas = tk.Canvas(corpo_bar, bg=t["bg_tabbar"], height=TABBAR_HEIGHT - 2, highlightthickness=0, bd=0)
            self._tabs_canvas.pack(side="left", fill="both", expand=True)

            self._tabs_inner = tk.Frame(self._tabs_canvas, bg=t["bg_tabbar"])
            self._tabs_canvas_win = self._tabs_canvas.create_window((0, 0), window=self._tabs_inner, anchor="nw", height=TABBAR_HEIGHT - 2)

            self._tabs_inner.bind("<Configure>", self._atualizar_scroll_barra_abas)
            self._tabs_canvas.bind("<Configure>", self._atualizar_scroll_barra_abas)
            self._tabs_canvas.bind("<MouseWheel>", self._ao_rolar_mouse_barra_abas)

        self._renderizar_barra_abas()

    def _atualizar_scroll_barra_abas(self, _event=None):
        if self._tabs_canvas is None or not self._tabs_canvas.winfo_exists():
            return
        if self._tabs_inner is None or not self._tabs_inner.winfo_exists():
            return
        bbox = self._tabs_canvas.bbox("all")
        if bbox:
            self._tabs_canvas.configure(scrollregion=bbox)
            precisa_scroll = self._tabs_canvas.winfo_width() > 20 and (bbox[2] - bbox[0]) > self._tabs_canvas.winfo_width() + 4
        else:
            precisa_scroll = False

        if self._btn_scroll_tabs_esq is not None and self._btn_scroll_tabs_dir is not None:
            if precisa_scroll:
                if not self._btn_scroll_tabs_dir.winfo_ismapped():
                    self._btn_scroll_tabs_dir.pack(side="right", padx=(2, 0))
                if not self._btn_scroll_tabs_esq.winfo_ismapped():
                    self._btn_scroll_tabs_esq.pack(side="right", padx=(4, 0))
            else:
                if self._btn_scroll_tabs_dir.winfo_ismapped():
                    self._btn_scroll_tabs_dir.pack_forget()
                if self._btn_scroll_tabs_esq.winfo_ismapped():
                    self._btn_scroll_tabs_esq.pack_forget()
                self._tabs_canvas.xview_moveto(0)

    def _rolar_barra_abas(self, direcao: int):
        if self._tabs_canvas is not None and self._tabs_canvas.winfo_exists():
            self._tabs_canvas.xview_scroll(direcao * 4, "units")

    def _ao_rolar_mouse_barra_abas(self, event):
        if self._tabs_canvas is not None and self._tabs_canvas.winfo_exists():
            passos = int(-1 * (event.delta / 120)) if event.delta else 0
            if passos:
                self._tabs_canvas.xview_scroll(passos * 2, "units")
        return "break"

    def _criar_widget_aba(self, tab_id: str, aba: AbaModulo) -> dict[str, object]:
        t = self.t
        eh_mac = sys.platform == "darwin"

        tab_box = tk.Frame(self._tabs_inner, bg=t["bg_tab_inactive"], cursor="hand2", highlightthickness=1, highlightbackground=t["tab_border"])
        linha = tk.Frame(tab_box, bg=t["bg_tab_inactive"], padx=10)
        linha.pack(fill="both", expand=True)

        lbl_dot = tk.Label(linha, text="●", bg=t["bg_tab_inactive"], fg=aba.modulo.cor, font=("Segoe UI", 7), cursor="hand2")
        lbl_dot.pack(side="left", padx=(0, 4))

        lbl_ico = tk.Label(linha, text=aba.modulo.icone, bg=t["bg_tab_inactive"], fg=t["tab_text"], font=("Segoe UI Emoji", 9), cursor="hand2")
        lbl_ico.pack(side="left", padx=(0, 5))

        lbl_tit = tk.Label(linha, text="", bg=t["bg_tab_inactive"], fg=t["tab_text"], font=("Segoe UI", 8, "normal"), cursor="hand2")
        lbl_tit.pack(side="left", padx=(0, 8))

        btn_fechar = tk.Label(linha, text="✕", bg=t["bg_tab_inactive"], fg=t["tab_text"], font=("Segoe UI", 8, "bold"), padx=3, pady=0, cursor="hand2")
        btn_fechar.pack(side="left")

        faixa_ativa = tk.Frame(tab_box, bg=t["bg_tab_inactive"], height=3)
        faixa_ativa.pack(side="bottom", fill="x")

        widgets_bg = (tab_box, linha, lbl_dot, lbl_ico, lbl_tit, btn_fechar)
        item: dict[str, object] = {
            "box": tab_box, "linha": linha, "dot": lbl_dot, "ico": lbl_ico, "tit": lbl_tit,
            "btn_fechar": btn_fechar, "faixa": faixa_ativa, "widgets_bg": widgets_bg,
            "ativa": False, "bg_normal": t["bg_tab_inactive"], "bg_hover": t["bg_tab_hover"],
            "fg_fechar": t["tab_text"], "titulo_exibido": "",
        }

        def _entrar_tab(_e, it=item):
            if not it["ativa"]:
                bg_h = it["bg_hover"]
                for w_ in it["widgets_bg"]:
                    w_.config(bg=bg_h)
                it["faixa"].config(bg=bg_h)

        def _sair_tab(_e, it=item):
            box: tk.Frame = it["box"]
            if it["ativa"] or not box.winfo_exists():
                return
            x = box.winfo_pointerx() - box.winfo_rootx()
            y = box.winfo_pointery() - box.winfo_rooty()
            if not (0 <= x < box.winfo_width() and 0 <= y < box.winfo_height()):
                bg_n = it["bg_normal"]
                for w_ in it["widgets_bg"]:
                    w_.config(bg=bg_n)
                it["faixa"].config(bg=bg_n)

        def _entrar_fechar(_e, b=btn_fechar):
            b.config(bg="#DC2626", fg="#FFFFFF")

        def _sair_fechar(_e, it=item, b=btn_fechar):
            b.config(bg=it["bg_normal"] if it["ativa"] else it["bg_hover"], fg=it["fg_fechar"])

        for w_ in (tab_box, linha, lbl_dot, lbl_ico, lbl_tit, faixa_ativa):
            w_.bind("<Enter>", _entrar_tab)
            w_.bind("<Leave>", _sair_tab)
            w_.bind("<Button-1>", lambda _e, tid=tab_id: self._selecionar_aba(tid))
            w_.bind("<Button-2>", lambda _e, tid=tab_id: self.fechar_aba(tid))
            w_.bind("<Button-3>", lambda e, tid=tab_id: self._abrir_menu_contexto_aba(tid, e.x_root, e.y_root))
            if eh_mac:
                w_.bind("<Control-Button-1>", lambda e, tid=tab_id: self._abrir_menu_contexto_aba(tid, e.x_root, e.y_root))

        btn_fechar.bind("<Enter>", _entrar_fechar)
        btn_fechar.bind("<Leave>", _sair_fechar)
        btn_fechar.bind("<Button-1>", lambda _e, tid=tab_id: self.fechar_aba(tid))
        btn_fechar.bind("<Button-3>", lambda e, tid=tab_id: self._abrir_menu_contexto_aba(tid, e.x_root, e.y_root))
        return item

    def _renderizar_barra_abas(self):
        if self._tabs_inner is None or not self._tabs_inner.winfo_exists():
            return

        t = self.t
        with ModoEscuroUniversal.pausado():
            if self._btn_tab_menu is not None and self._btn_tab_menu["box"].winfo_exists():
                it_m = self._btn_tab_menu
                menu_ativo = self._aba_ativa == "menu"
                bg_m = t["bg_tab_active"] if menu_ativo else t["bg_tab_inactive"]
                fg_m = t["tab_text_active"] if menu_ativo else t["tab_text"]
                brd_m = t["accent"] if menu_ativo else t["tab_border"]
                bar_m = t["accent"] if menu_ativo else bg_m

                it_m["ativa"] = menu_ativo
                it_m["bg_normal"] = bg_m
                it_m["bg_hover"] = t["bg_tab_hover"]
                it_m["box"].config(bg=bg_m, highlightbackground=brd_m)
                it_m["inner"].config(bg=bg_m)
                it_m["dot"].config(text="●" if menu_ativo else "○", bg=bg_m, fg=t["accent"] if menu_ativo else t["tab_text"])
                it_m["ico"].config(bg=bg_m, fg=fg_m)
                it_m["txt"].config(bg=bg_m, fg=fg_m, font=("Segoe UI", 8, "bold" if menu_ativo else "normal"))
                it_m["bar"].config(bg=bar_m)

            abas_ativas_set = set(self._ordem_abas)
            for tid in tuple(self._tab_widgets.keys()):
                if tid not in abas_ativas_set:
                    item_ant = self._tab_widgets.pop(tid)
                    with suppress(Exception):
                        if item_ant["box"].winfo_exists():
                            item_ant["box"].destroy()

            precisa_reordenar = self._tabs_ordem_renderizada != self._ordem_abas

            for tab_id in self._ordem_abas:
                aba = self._abas.get(tab_id)
                if aba is None:
                    continue

                item = self._tab_widgets.get(tab_id)
                if item is None or not item["box"].winfo_exists():
                    item = self._criar_widget_aba(tab_id, aba)
                    self._tab_widgets[tab_id] = item
                    precisa_reordenar = True

                ativa = self._aba_ativa == tab_id
                cor_mod = aba.modulo.cor
                bg_tab = t["bg_tab_active"] if ativa else t["bg_tab_inactive"]
                fg_tab = t["tab_text_active"] if ativa else t["tab_text"]
                brd_tab = cor_mod if ativa else t["tab_border"]
                faixa_cor = cor_mod if ativa else bg_tab

                item["ativa"] = ativa
                item["bg_normal"] = bg_tab
                item["bg_hover"] = t["bg_tab_hover"]
                item["fg_fechar"] = fg_tab

                item["box"].config(bg=bg_tab, highlightbackground=brd_tab)
                item["linha"].config(bg=bg_tab)
                item["dot"].config(text="●" if ativa else "○", bg=bg_tab, fg=cor_mod if ativa else t["tab_text"])
                item["ico"].config(bg=bg_tab, fg=fg_tab)
                item["tit"].config(text=truncar_texto(aba.titulo, 24), bg=bg_tab, fg=fg_tab, font=("Segoe UI", 8, "bold" if ativa else "normal"))
                item["btn_fechar"].config(bg=bg_tab, fg=fg_tab)
                item["faixa"].config(bg=faixa_cor)

                if item["titulo_exibido"] != aba.titulo:
                    item["titulo_exibido"] = aba.titulo
                    self._tooltip.registrar(item["tit"], f"{aba.titulo} ({aba.modulo.arquivo})")
                    self._tooltip.registrar(item["btn_fechar"], f"Fechar aba '{aba.titulo}' (Ctrl+W)")

            if precisa_reordenar:
                for tab_id in self._ordem_abas:
                    item = self._tab_widgets.get(tab_id)
                    if item is not None and item["box"].winfo_exists():
                        item["box"].pack_forget()
                for tab_id in self._ordem_abas:
                    item = self._tab_widgets.get(tab_id)
                    if item is not None and item["box"].winfo_exists():
                        item["box"].pack(side="left", fill="y", pady=(5, 0), padx=(0, 5))
                self._tabs_ordem_renderizada = list(self._ordem_abas)
                self.root.after_idle(self._atualizar_scroll_barra_abas)

    def _abrir_menu_rapido_modulos(self):
        if self._btn_abrir_modulo_topo is None or not self._btn_abrir_modulo_topo.winfo_exists():
            return

        self._destruir_menu_popup("_menu_rapido_popup")

        t = self.t
        with ModoEscuroUniversal.pausado():
            menu = tk.Menu(self.root, tearoff=0, bg=t["bg_surface"], fg=t["text_primary"], activebackground=t["accent"], activeforeground="#FFFFFF", font=("Segoe UI", 9))
            ModoEscuroUniversal.registrar_prefixo_ignorado(menu)
            self._menu_rapido_popup = menu

            caminhos_abertos = self._caminhos_em_execucao()
            modulos_integrados = [m for m in self.modulos if not m.erro_sintaxe and m.integrado]
            modulos_externos = [m for m in self.modulos if not m.erro_sintaxe and not m.integrado]

            favs = self._favoritos
            chave_ord = lambda m: (0 if m.arquivo in favs else 1, m.ordem, m.nome_norm)
            modulos_integrados.sort(key=chave_ord)
            modulos_externos.sort(key=chave_ord)

            if modulos_integrados:
                for m in modulos_integrados:
                    marca_aberto = "● " if m.caminho in caminhos_abertos else "   "
                    marca_fav = "★ " if m.arquivo in favs else ""
                    menu.add_command(label=f"{marca_aberto}{m.icone}  {marca_fav}{m.nome}", command=lambda mod=m: self.executar_modulo(mod))
            else:
                menu.add_command(label="Nenhum módulo integrado disponível", state="disabled")

            if modulos_integrados:
                sub_nova = tk.Menu(menu, tearoff=0, bg=t["bg_surface"], fg=t["text_primary"], activebackground=t["accent"], activeforeground="#FFFFFF", font=("Segoe UI", 9))
                for m in modulos_integrados:
                    sub_nova.add_command(label=f"{m.icone}  {m.nome}", command=lambda mod=m: self.executar_modulo(mod, forcar_nova_aba=True))
                menu.add_separator()
                menu.add_cascade(label="❐  Abrir nova aba (nova instância)", menu=sub_nova)

            if modulos_externos:
                sub_ext = tk.Menu(menu, tearoff=0, bg=t["bg_surface"], fg=t["text_primary"], activebackground=t["accent"], activeforeground="#FFFFFF", font=("Segoe UI", 9))
                for m in modulos_externos:
                    sub_ext.add_command(label=f"↗  {m.icone}  {m.nome}", command=lambda mod=m: self.executar_modulo_externo(mod))
                menu.add_cascade(label="🪟  Janela separada", menu=sub_ext)

            menu.add_separator()
            menu.add_command(label="☰  Ir para o Menu (manter abas)", command=lambda: self._selecionar_aba("menu"))
            menu.add_command(label="🐙  Catálogo Online (GitHub)", command=self.abrir_catalogo_github)
            menu.add_command(label="↻   Atualizar lista de módulos", command=lambda: self.recarregar_lista_async(mostrar_feedback=True))

        x = self._btn_abrir_modulo_topo.winfo_rootx()
        y = self._btn_abrir_modulo_topo.winfo_rooty() + self._btn_abrir_modulo_topo.winfo_height() + 2
        try:
            menu.tk_popup(x, y)
        finally:
            menu.grab_release()

    def _abrir_menu_contexto_aba(self, tab_id: str, x_root: int, y_root: int):
        aba = self._abas.get(tab_id)
        if aba is None:
            return

        self._destruir_menu_popup("_menu_aba_contexto")

        t = self.t
        with ModoEscuroUniversal.pausado():
            menu = tk.Menu(self.root, tearoff=0, bg=t["bg_surface"], fg=t["text_primary"], activebackground=t["bg_subtle_hover"], activeforeground=t["text_primary"], font=("Segoe UI", 9))
            ModoEscuroUniversal.registrar_prefixo_ignorado(menu)
            self._menu_aba_contexto = menu

            menu.add_command(label="↻  Recarregar módulo nesta aba", command=lambda tid=tab_id: self.recarregar_aba(tid))
            menu.add_command(label="❐  Abrir outra instância em nova aba", command=lambda m=aba.modulo: self.executar_modulo(m, forcar_nova_aba=True))
            menu.add_command(label="↗  Abrir em janela separada", command=lambda m=aba.modulo: self.executar_modulo_externo(m))
            menu.add_separator()
            menu.add_command(label="✕  Fechar esta aba", command=lambda tid=tab_id: self.fechar_aba(tid))
            if len(self._ordem_abas) > 1:
                menu.add_command(label="✕  Fechar outras abas", command=lambda tid=tab_id: self.fechar_outras_abas(tid))
            menu.add_command(label="✕  Fechar todas as abas", foreground=t["danger_fg"], activeforeground=t["danger_fg"], command=self.fechar_todas_abas)

        try:
            menu.tk_popup(x_root, y_root)
        finally:
            menu.grab_release()

    def _ao_mudar_titulo_aba(self, tab_id: str, novo_titulo: str):
        aba = self._abas.get(tab_id)
        if aba is None:
            return
        limpo = novo_titulo.strip() or aba.modulo.nome
        if limpo != aba.titulo:
            aba.titulo = limpo
            self._renderizar_barra_abas()
        if self._aba_ativa == tab_id:
            self.root.title(f"{aba.titulo} — Central Modular de Ferramentas")

    def _ao_mudar_menu_aba(self, tab_id: str, novo_menu: tk.Menu | None):
        if self._aba_ativa == tab_id:
            with suppress(Exception):
                self.root.config(menu=novo_menu or "")

    def _selecionar_aba(self, tab_id: str):
        if tab_id != "menu" and tab_id not in self._abas:
            tab_id = "menu"

        self._tooltip.ocultar()

        if self._menu_container is not None and self._menu_container.winfo_exists():
            if self._menu_container.winfo_ismapped() and tab_id != "menu":
                self._menu_container.pack_forget()

        for tid, aba in self._abas.items():
            if tid != tab_id and aba.host.winfo_exists() and aba.host.winfo_ismapped():
                aba.host.pack_forget()

        self._aba_ativa = tab_id

        if tab_id == "menu":
            self._menu_ativo = True
            if self._menu_container is not None and self._menu_container.winfo_exists():
                if not self._menu_container.winfo_ismapped():
                    self._menu_container.pack(fill="both", expand=True)
            sufixo_usr = f" — {self._usuario_ativo.nome_completo}" if self._usuario_ativo else ""
            self.root.title(f"Central Modular de Ferramentas v{APP_VERSAO}{sufixo_usr}")
            with suppress(Exception):
                self.root.config(menu="", cursor="")
            with suppress(Exception):
                if os.path.isdir(self._cwd_original):
                    os.chdir(self._cwd_original)
            self._atualizar_estado_aberto_cards()
            self._atualizar_badges_update_cards()
            self._atualizar_nav_sidebar()
            self._agendar_scrollregion()
        else:
            self._menu_ativo = False
            aba = self._abas[tab_id]
            with suppress(Exception):
                if os.path.isdir(aba.cwd):
                    os.chdir(aba.cwd)
            if aba.host.winfo_exists() and not aba.host.winfo_ismapped():
                aba.host.pack(fill="both", expand=True)
            with suppress(Exception):
                focado = self.root.focus_get()
                focado_w = getattr(focado, "_w", "")
                host_w = aba.host._w
                if focado is None or (focado_w != host_w and not focado_w.startswith(host_w + ".")):
                    aba.host.focus_set()
            self.root.title(f"{aba.titulo} — Central Modular de Ferramentas")
            with suppress(Exception):
                self.root.config(menu=aba.host._tab_menu or "", cursor="")

        self._renderizar_barra_abas()

    def fechar_aba(self, tab_id: str, forcar: bool = False):
        aba = self._abas.get(tab_id)
        if aba is None:
            return

        if not forcar and callable(aba.host._delete_handler) and not aba.host._em_solicitacao_fechamento:
            aba.host._em_solicitacao_fechamento = True
            try:
                aba.host._delete_handler()
            except Exception:
                pass
            finally:
                if tab_id in self._abas:
                    aba.host._em_solicitacao_fechamento = False
            if tab_id not in self._abas:
                return

        idx_atual = self._ordem_abas.index(tab_id) if tab_id in self._ordem_abas else 0
        self._abas.pop(tab_id, None)
        _GerenciadorBindsAbas.remover_tab(tab_id)
        with suppress(ValueError):
            self._ordem_abas.remove(tab_id)

        aba.host._fechando_pela_central = True
        with suppress(Exception):
            if aba.host.winfo_exists():
                aba.host.destroy()

        sys.modules.pop(aba.nome_interno, None)

        if not self._ordem_abas:
            ModoEscuroUniversal.desativar(self.root)
            self._configurar_estilo_ttk()
            self.root.after(15, lambda: aplicar_barra_titulo_escura_windows(self.root, self._tema_nome == "escuro"))

        self._atualizar_estado_aberto_cards()
        self._atualizar_nav_sidebar()
        if self._filtro_tipo == "abertos" and self._menu_ativo:
            self._renderizar_grade()

        if self._aba_ativa == tab_id:
            if self._ordem_abas:
                self._selecionar_aba(self._ordem_abas[min(idx_atual, len(self._ordem_abas) - 1)])
            else:
                self._selecionar_aba("menu")
        else:
            self._renderizar_barra_abas()

    def fechar_outras_abas(self, manter_tab_id: str):
        for tid in [t for t in list(self._ordem_abas) if t != manter_tab_id]:
            self.fechar_aba(tid, forcar=True)
        if manter_tab_id in self._abas:
            self._selecionar_aba(manter_tab_id)

    def fechar_todas_abas(self):
        for tid in list(self._ordem_abas):
            self.fechar_aba(tid, forcar=True)
        self._selecionar_aba("menu")

    def recarregar_aba(self, tab_id: str):
        aba = self._abas.get(tab_id)
        if aba is None:
            return
        mod = aba.modulo
        idx = self._ordem_abas.index(tab_id) if tab_id in self._ordem_abas else len(self._ordem_abas)
        self.fechar_aba(tab_id, forcar=True)
        novo_id = self.executar_modulo(mod, forcar_nova_aba=True)
        if novo_id and novo_id in self._ordem_abas:
            self._ordem_abas.remove(novo_id)
            self._ordem_abas.insert(min(idx, len(self._ordem_abas)), novo_id)
            self._renderizar_barra_abas()

    # --------------------------------------------------------------------------
    # RECONSTRUÇÃO DO MENU PRINCIPAL (PRESERVA ABAS ABERTAS)
    # --------------------------------------------------------------------------
    def _limpar_apenas_menu(self):
        if self._config_save_after_id is not None:
            self._salvar_preferencias(imediato=True)
        for attr in ("_resize_after_id", "_busca_after_id", "_status_after_id", "_scroll_after_id"):
            tid = getattr(self, attr, None)
            if tid is not None:
                with suppress(Exception):
                    self.root.after_cancel(tid)
                setattr(self, attr, None)
        self._tooltip.limpar_registros()

        if HAS_DND and self._dnd_alvo is not None:
            with suppress(Exception):
                if self._dnd_alvo.winfo_exists():
                    self._dnd_alvo.drop_target_unregister()
        self._dnd_alvo = None

        self._destruir_menu_popup("_menu_contexto")
        self._destruir_menu_popup("_menu_usuario_popup")

        if self._menu_container is not None:
            ModoEscuroUniversal.remover_prefixo_ignorado(self._menu_container)
            with suppress(Exception):
                if self._menu_container.winfo_exists():
                    self._menu_container.destroy()
            self._menu_container = None

        self._cards_cache.clear()
        self._card_img_cache.clear()
        self._nav_itens.clear()
        self._ultimo_layout_grade = None
        self._ultimas_cols_config = None
        self._card_adicionar = None
        self._estado_vazio_frame = None
        self._nav_container = None
        self.btn_escuro_modulos = None
        self.lbl_secao_titulo = None
        self.lbl_secao_sub = None
        self.btn_ordenar = None
        self.btn_view_grade = None
        self.btn_view_lista = None
        self.search_box = None
        self.entry_busca = None
        self.btn_limpar_busca = None
        self.banner_permissao = None
        self.banner_atualizacao = None
        self.canvas = None
        self.grid_frame = None
        self.lbl_status = None
        self.lbl_feedback = None

    def voltar_ao_menu(self):
        if self._voltando_menu:
            return
        self._voltando_menu = True
        with suppress(Exception):
            self.root.after(1, self._executar_retorno_menu)

    def _executar_retorno_menu(self):
        self._voltando_menu = False
        if self.root.winfo_exists():
            if self._menu_container is not None and self._menu_container.winfo_exists():
                self._selecionar_aba("menu")
            else:
                self.mostrar_menu_principal()

    def _centralizar_janela(self, largura: int, altura: int):
        self.root.update_idletasks()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = max(0, (sw - largura) // 2)
        y = max(0, (sh - altura) // 2 - 20)
        self.root.geometry(f"{largura}x{altura}+{x}+{y}")

    def _criar_botao_hover(
        self,
        parent,
        text: str,
        bg: str,
        fg: str,
        command,
        hover_bg: str | None = None,
        font=("Segoe UI", 8, "bold"),
        padx: int = 10,
        pady: int = 6,
        width: int | None = None,
        anchor: str = "center",
        tooltip: str | None = None,
    ) -> tk.Button:
        cor_hover = hover_bg or misturar_cor(bg, "#000000", 0.14)
        kwargs = {
            "text": text,
            "bg": bg,
            "fg": fg,
            "activebackground": cor_hover,
            "activeforeground": fg,
            "font": font,
            "relief": "flat",
            "bd": 0,
            "padx": padx,
            "pady": pady,
            "anchor": anchor,
            "cursor": "hand2",
            "command": command,
        }
        if width is not None:
            kwargs["width"] = width
        btn = tk.Button(parent, **kwargs)
        btn._bg_normal = bg
        btn._bg_hover = cor_hover
        btn.bind("<Enter>", lambda _e, b=btn: b.config(bg=b._bg_hover), add="+")
        btn.bind("<Leave>", lambda _e, b=btn: b.config(bg=b._bg_normal), add="+")
        if tooltip:
            self._tooltip.registrar(btn, tooltip)
        return btn

    def _tratar_erro_permissao(self, acao: str):
        msg = (
            f"O Windows bloqueou '{acao}' em:\n{PASTA_MODULOS}\n\n"
            "Deseja reiniciar a Central como Administrador agora?"
        )
        if sys.platform.startswith("win"):
            if messagebox.askyesno("Permissão de Administrador Necessária", msg, icon="warning"):
                self._reiniciar_admin_agora()
        else:
            messagebox.showerror("Sem Permissão", f"Não foi possível {acao} em:\n{PASTA_MODULOS}")

    def _reiniciar_admin_agora(self):
        if reiniciar_como_administrador():
            self._ao_fechar_app()

    # --------------------------------------------------------------------------
    # CONSTRUÇÃO DA TELA PRINCIPAL
    # --------------------------------------------------------------------------
    def mostrar_menu_principal(self):
        termo_preservado = "" if self._busca_placeholder_ativo else self.filtro_var.get()

        self._limpar_apenas_menu()
        self._configurar_estilo_ttk()

        t = self.t
        if self._primeira_exibicao:
            self._centralizar_janela(1200, 750)
            self._primeira_exibicao = False
        self.root.minsize(760, 540)

        with ModoEscuroUniversal.pausado():
            self.root.configure(bg=t["bg_app"])
            if self._conteudo_stack is not None and self._conteudo_stack.winfo_exists():
                self._conteudo_stack.configure(bg=t["bg_app"])

            self._menu_container = tk.Frame(self._conteudo_stack, bg=t["bg_app"])
            ModoEscuroUniversal.registrar_prefixo_ignorado(self._menu_container)

            self._construir_sidebar(self._menu_container)
            self._construir_workspace(self._menu_container, termo_preservado)
            self._vincular_dnd(self._menu_container)
            self._construir_conteudo_barra_abas()

        self.root.after(15, lambda: aplicar_barra_titulo_escura_windows(self.root, self._tema_nome == "escuro"))
        self._selecionar_aba("menu")

        if self.modulos:
            self._atualizar_banner_permissao()
            self._atualizar_banner_atualizacao()
            self._atualizar_nav_sidebar()
            self._renderizar_grade()
        else:
            self._atualizar_banner_atualizacao()
            self._atualizar_nav_sidebar()
            self._mostrar_feedback("Carregando módulos...", cor=t["text_muted"], duracao_ms=5000)

        self.recarregar_lista_async()

    def _construir_sidebar(self, shell: tk.Frame):
        t = self.t
        eh_adm = self._eh_adm_logado()
        sidebar = tk.Frame(shell, bg=t["bg_sidebar"], width=SIDEBAR_WIDTH)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        tk.Frame(shell, bg=t["border"], width=1).pack(side="left", fill="y")

        brand = tk.Frame(sidebar, bg=t["bg_sidebar"], padx=16, pady=16)
        brand.pack(fill="x")

        tk.Label(brand, text="⚙️", bg=t["bg_sidebar"], fg="#38BDF8", font=("Segoe UI Emoji", 14)).pack(side="left")
        tk.Label(brand, text="CENTRAL", bg=t["bg_sidebar"], fg="#FFFFFF", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(8, 0))

        icone_tema = "☀️" if self._tema_nome == "escuro" else "🌙"
        self._criar_botao_hover(
            brand, text=icone_tema, bg=t["bg_sidebar"], fg=t["sidebar_text"], hover_bg=t["bg_sidebar_hover"],
            font=("Segoe UI Emoji", 10), padx=6, pady=2, command=self._alternar_tema,
            tooltip="Alternar entre tema escuro e claro",
        ).pack(side="right")

        tk.Label(sidebar, text="BIBLIOTECA", bg=t["bg_sidebar"], fg=t["sidebar_muted"], font=("Segoe UI", 7, "bold"), anchor="w", padx=18).pack(fill="x", pady=(8, 6))

        self._nav_container = tk.Frame(sidebar, bg=t["bg_sidebar"], padx=10)
        self._nav_container.pack(fill="x")
        self._criar_itens_nav_sidebar()

        side_bottom = tk.Frame(sidebar, bg=t["bg_sidebar"], padx=14, pady=14)
        side_bottom.pack(side="bottom", fill="x")

        tk.Label(side_bottom, text="Ações (ADM)" if eh_adm else "Ações", bg=t["bg_sidebar"], fg=t["sidebar_muted"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x", pady=(0, 8))

        if eh_adm:
            self._criar_botao_hover(
                side_bottom, text="→   Importar .py (GitHub)", bg=t["import_btn"], fg="#FFFFFF", hover_bg=t["import_btn_hover"],
                font=("Segoe UI", 9, "bold"), padx=12, pady=7, anchor="w", command=self.importar_codigo_py,
                tooltip="Importar .py e publicar automaticamente no GitHub para todos",
            ).pack(fill="x", pady=(0, 5))

            for texto, cmd, dica in (
                ("☁️   Atualizar Módulos", self.atualizar_modulos_manual_adm, "Atualizar módulos manualmente e publicar no GitHub (somente ADM)"),
                ("🐙   Catálogo Online", self.abrir_catalogo_github, "Baixar ou atualizar módulos individuais do GitHub"),
                ("🛡️   Painel ADM", self.abrir_painel_admin, "Gerenciar usuários, gerar códigos de permissão e configurar GitHub"),
                ("＋   Novo Modelo", self.criar_arquivo_modelo, "Criar um novo módulo pronto para editar"),
                ("📂   Abrir Pasta", self.abrir_pasta_modulos, f"Abrir {PASTA_MODULOS}"),
                ("↻    Atualizar Lista", lambda: (self.recarregar_lista_async(True), self._verificar_rede_async(False)), "Recarregar módulos e verificar GitHub (F5)"),
            ):
                self._criar_botao_hover(
                    side_bottom, text=texto, bg=t["bg_sidebar_hover"], fg=t["sidebar_text"], hover_bg="#3A4458",
                    font=("Segoe UI", 8, "bold"), padx=12, pady=5, anchor="w", command=cmd, tooltip=dica,
                ).pack(fill="x", pady=2)
        else:
            self._criar_botao_hover(
                side_bottom, text="🐙   Catálogo / Baixar", bg=t["accent"], fg="#FFFFFF", hover_bg=t["accent_hover"],
                font=("Segoe UI", 8, "bold"), padx=12, pady=7, anchor="w", command=self.abrir_catalogo_github,
                tooltip="Baixar módulos disponíveis na internet e atualizar individualmente",
            ).pack(fill="x", pady=(0, 5))

            for texto, cmd, dica in (
                ("📂   Abrir Pasta", self.abrir_pasta_modulos, f"Abrir {PASTA_MODULOS}"),
                ("↻    Atualizar Lista", lambda: (self.recarregar_lista_async(True), self._verificar_rede_async(False)), "Recarregar módulos e verificar GitHub (F5)"),
                ("🔒   Entrar como ADM", lambda: self.abrir_dialogo_login("login"), "Faça login como ADM para importar, editar ou publicar módulos"),
            ):
                self._criar_botao_hover(
                    side_bottom, text=texto, bg=t["bg_sidebar_hover"], fg=t["sidebar_text"], hover_bg="#3A4458",
                    font=("Segoe UI", 8, "bold"), padx=12, pady=6, anchor="w", command=cmd, tooltip=dica,
                ).pack(fill="x", pady=2)

        if self._tema_nome == "escuro":
            tk.Frame(side_bottom, bg=t["sidebar_divider"], height=1).pack(fill="x", pady=(8, 7))
            self.btn_escuro_modulos = self._criar_botao_hover(
                side_bottom, text="", bg=t["bg_sidebar_hover"], fg=t["sidebar_text"], font=("Segoe UI", 7, "bold"),
                padx=10, pady=5, anchor="w", command=self._alternar_escuro_nos_modulos,
                tooltip="Aplica modo escuro automaticamente às ferramentas abertas pela Central",
            )
            self.btn_escuro_modulos.pack(fill="x", pady=(0, 6))
            self._atualizar_botao_escuro_modulos()

        lbl_pasta = tk.Label(side_bottom, text="📁 Documentos\\MODULOS", bg=t["bg_sidebar"], fg=t["sidebar_muted"], font=("Segoe UI", 7), anchor="w", cursor="hand2")
        lbl_pasta.pack(fill="x", pady=(2, 0))
        lbl_pasta.bind("<Button-1>", lambda _e: self.abrir_pasta_modulos())
        self._tooltip.registrar(lbl_pasta, f"Pasta dos módulos:\n{PASTA_MODULOS}\n(clique para abrir)")

    def _criar_itens_nav_sidebar(self):
        t = self.t
        especs = (
            ("todos", "⊞", "Todas as Ferramentas", t["bg_sidebar_active"]),
            ("favoritos", "☆", "Favoritos", "#92400E"),
            ("abertos", "●", "Em Execução", "#0F766E"),
            ("integrados", "⚡", "Integradas", "#1D4ED8"),
            ("externos", "❐", "Janela Separada", "#0369A1"),
            ("erros", "⚠️", "Com Erro", t["danger"]),
        )
        for chave, icone, rotulo, cor_ativa in especs:
            row = tk.Frame(self._nav_container, bg=t["bg_sidebar"], cursor="hand2", padx=10, pady=8)
            lbl_ico = tk.Label(row, text=icone, bg=t["bg_sidebar"], fg=t["sidebar_text"], font=("Segoe UI", 9, "bold"), width=2, cursor="hand2")
            lbl_ico.pack(side="left")

            lbl_txt = tk.Label(row, text=rotulo, bg=t["bg_sidebar"], fg=t["sidebar_text"], font=("Segoe UI", 9), anchor="w", cursor="hand2")
            lbl_txt.pack(side="left", padx=(6, 0), fill="x", expand=True)

            lbl_cnt = tk.Label(row, text="0", bg=t["bg_sidebar_pill"], fg=t["sidebar_text"], font=("Segoe UI", 7, "bold"), padx=6, pady=1, cursor="hand2")
            lbl_cnt.pack(side="right")

            item = {"row": row, "ico": lbl_ico, "txt": lbl_txt, "cnt": lbl_cnt, "cor_ativa": cor_ativa, "bg_normal": t["bg_sidebar"], "bg_hover": t["bg_sidebar_hover"], "visivel": False}
            self._nav_itens[chave] = item
            widgets_bg = (row, lbl_ico, lbl_txt)

            def _entrar(_e, it=item, ws=widgets_bg):
                for w_ in ws:
                    w_.config(bg=it["bg_hover"])

            def _sair(_e, it=item, ws=widgets_bg):
                for w_ in ws:
                    w_.config(bg=it["bg_normal"])

            for w_ in (*widgets_bg, lbl_cnt):
                w_.bind("<Enter>", _entrar)
                w_.bind("<Leave>", _sair)
                w_.bind("<Button-1>", lambda _e, k=chave: self._definir_filtro_tipo(k))

    def _construir_workspace(self, shell: tk.Frame, termo_preservado: str):
        t = self.t
        workspace = tk.Frame(shell, bg=t["bg_app"])
        workspace.pack(side="left", fill="both", expand=True)

        topbar = tk.Frame(workspace, bg=t["bg_app"], padx=24, pady=16)
        topbar.pack(fill="x")

        tit_box = tk.Frame(topbar, bg=t["bg_app"])
        tit_box.pack(side="left")

        self.lbl_secao_titulo = tk.Label(tit_box, text=TITULOS_SECAO.get(self._filtro_tipo, "Todas as Ferramentas"), bg=t["bg_app"], fg=t["text_primary"], font=("Segoe UI", 14, "bold"), anchor="w")
        self.lbl_secao_titulo.pack(side="left")

        self.lbl_secao_sub = tk.Label(tit_box, text="0", bg=t["bg_subtle"], fg=t["text_muted"], font=("Segoe UI", 8, "bold"), padx=8, pady=2)
        self.lbl_secao_sub.pack(side="left", padx=(10, 0), pady=(2, 0))

        ctrl_dir = tk.Frame(topbar, bg=t["bg_app"])
        ctrl_dir.pack(side="right")

        self.btn_ordenar = self._criar_botao_hover(
            ctrl_dir, text=self._rotulo_ordenacao(), bg=t["bg_app"], fg=t["text_secondary"], hover_bg=t["bg_subtle"],
            font=("Segoe UI", 8, "bold"), padx=9, pady=5, command=self._alternar_ordenacao,
            tooltip="Alternar ordenação: Ordem padrão → A–Z → Recentes",
        )
        self.btn_ordenar.pack(side="left", padx=(0, 8))

        seg_view = tk.Frame(ctrl_dir, bg=t["bg_subtle"], highlightthickness=1, highlightbackground=t["border"], padx=2, pady=2)
        seg_view.pack(side="left")

        self.btn_view_grade = tk.Button(seg_view, text="⊞ Grade", font=("Segoe UI", 8, "bold"), relief="flat", bd=0, padx=9, pady=3, cursor="hand2", command=lambda: self._definir_modo_visualizacao("grade"))
        self.btn_view_grade.pack(side="left")
        self._tooltip.registrar(self.btn_view_grade, f"Quadrados fixos 1:1 ({TILE_SIZE}×{TILE_SIZE}px)")

        self.btn_view_lista = tk.Button(seg_view, text="☰ Lista", font=("Segoe UI", 8, "bold"), relief="flat", bd=0, padx=9, pady=3, cursor="hand2", command=lambda: self._definir_modo_visualizacao("lista"))
        self.btn_view_lista.pack(side="left", padx=(2, 0))
        self._tooltip.registrar(self.btn_view_lista, "Visualização em lista horizontal")
        self._atualizar_estilo_botoes_view()

        self.search_box = tk.Frame(topbar, bg=t["bg_input"], highlightthickness=1, highlightbackground=t["border_strong"], padx=12, pady=6)
        self.search_box.pack(side="left", fill="x", expand=True, padx=(24, 18))

        tk.Label(self.search_box, text="🔍", bg=t["bg_input"], fg=t["text_muted"], font=("Segoe UI", 9)).pack(side="left", padx=(0, 8))

        self.entry_busca = tk.Entry(self.search_box, textvariable=self.filtro_var, bg=t["bg_input"], fg=t["text_placeholder"], insertbackground=t["text_primary"], font=("Segoe UI", 9), relief="flat", bd=0)
        self.entry_busca.pack(side="left", fill="x", expand=True)

        self.btn_limpar_busca = tk.Button(self.search_box, text="✕", bg=t["bg_input"], fg=t["text_placeholder"], activebackground=t["bg_subtle_hover"], activeforeground=t["text_primary"], font=("Segoe UI", 8, "bold"), relief="flat", bd=0, cursor="hand2", command=self._limpar_busca)
        self._tooltip.registrar(self.btn_limpar_busca, "Limpar busca (Esc)")

        if termo_preservado:
            self._busca_placeholder_ativo = False
            self.filtro_var.set(termo_preservado)
            self.entry_busca.config(fg=t["text_primary"])
            self._atualizar_botao_limpar_busca()
        else:
            self._definir_placeholder_busca()

        self.entry_busca.bind("<FocusIn>", self._ao_focar_busca)
        self.entry_busca.bind("<FocusOut>", self._ao_sair_busca)
        self.entry_busca.bind("<KeyRelease>", self._agendar_filtro_busca)
        self.entry_busca.bind("<Return>", self._abrir_primeiro_resultado_busca)

        self.banner_permissao = tk.Frame(workspace, bg=t["warn_bg"], highlightthickness=1, highlightbackground=t["warn_border"], padx=14, pady=8)
        self.banner_atualizacao = tk.Frame(workspace, bg=t["info_bg"], highlightthickness=1, highlightbackground=t["info"], padx=14, pady=8)

        area_grade = tk.Frame(workspace, bg=t["bg_app"])
        area_grade.pack(fill="both", expand=True, padx=18, pady=(4, 10))

        self.canvas = tk.Canvas(area_grade, bg=t["bg_app"], highlightthickness=0)
        scrollbar = ttk.Scrollbar(area_grade, orient="vertical", command=self.canvas.yview, style="Central.Vertical.TScrollbar")
        self.grid_frame = tk.Frame(self.canvas, bg=t["bg_app"])

        self.grid_frame.bind("<Configure>", self._agendar_scrollregion)
        self._canvas_win = self.canvas.create_window((0, 0), window=self.grid_frame, anchor="nw")
        self.canvas.bind("<Configure>", self._ao_redimensionar_canvas)
        self.canvas.configure(yscrollcommand=scrollbar.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        rodape_app = tk.Frame(workspace, bg=t["bg_footer"])
        rodape_app.pack(fill="x")

        self.lbl_status = tk.Label(rodape_app, text=f"📁 {PASTA_MODULOS}", bg=t["bg_footer"], fg=t["text_muted"], font=("Segoe UI", 8), anchor="w", padx=18, pady=5, cursor="hand2")
        self.lbl_status.pack(side="left", fill="x", expand=True)
        self.lbl_status.bind("<Button-1>", lambda _e: self.abrir_pasta_modulos())
        self._tooltip.registrar(self.lbl_status, "Clique para abrir a pasta de módulos")

        self.lbl_feedback = tk.Label(rodape_app, text="", bg=t["bg_footer"], fg=t["success_fg"], font=("Segoe UI", 8, "bold"), padx=18, pady=5)
        self.lbl_feedback.pack(side="right")

    def _vincular_dnd(self, shell: tk.Frame):
        if HAS_DND and hasattr(shell, "drop_target_register"):
            with suppress(Exception):
                shell.drop_target_register(DND_FILES)
                shell.dnd_bind("<<Drop>>", self._ao_soltar_arquivos_externos)
                self._dnd_alvo = shell

    # --------------------------------------------------------------------------
    # TEMA, VISUALIZAÇÃO, ORDENAÇÃO, FAVORITOS E BADGES DE UPDATE
    # --------------------------------------------------------------------------
    def _alternar_tema(self):
        self._tema_nome = "claro" if self._tema_nome == "escuro" else "escuro"
        self._salvar_preferencias(imediato=True)
        self.mostrar_menu_principal()
        if self._abas:
            self._mostrar_feedback("Tema atualizado (recarregue abas abertas para aplicar o novo tema nelas)", cor=self.t["text_secondary"], duracao_ms=4200)

    def _atualizar_botao_escuro_modulos(self):
        btn = self.btn_escuro_modulos
        if btn is None or not btn.winfo_exists():
            return
        t = self.t
        ativo = self._escuro_nos_modulos
        bg = "#1E3A8A" if ativo else t["bg_sidebar_hover"]
        hover = "#1D4ED8" if ativo else "#3A4458"
        fg = "#FFFFFF" if ativo else t["sidebar_muted"]
        btn._bg_normal = bg
        btn._bg_hover = hover
        btn.config(text="🎨  Escuro nos módulos: ON" if ativo else "🎨  Escuro nos módulos: OFF", bg=bg, fg=fg, activebackground=hover, activeforeground=fg)

    def _alternar_escuro_nos_modulos(self):
        self._escuro_nos_modulos = not self._escuro_nos_modulos
        self._salvar_preferencias()
        self._atualizar_botao_escuro_modulos()
        self._mostrar_feedback(f"🎨 Modo escuro automático nos módulos {'ativado' if self._escuro_nos_modulos else 'desativado'}")

    def _rotulo_ordenacao(self) -> str:
        return f"↕  {ORDENACOES_MAPA.get(self._ordenacao, 'Ordem')}"

    def _alternar_ordenacao(self):
        idx = (ORDENACOES_CHAVES.index(self._ordenacao) + 1) % len(ORDENACOES_CHAVES) if self._ordenacao in ORDENACOES_CHAVES else 0
        self._ordenacao = ORDENACOES_CHAVES[idx]
        self._salvar_preferencias()
        if self.btn_ordenar is not None and self.btn_ordenar.winfo_exists():
            self.btn_ordenar.config(text=self._rotulo_ordenacao())
        self._renderizar_grade()
        self._mostrar_feedback(f"Ordenação: {ORDENACOES_MAPA[self._ordenacao]}", cor=self.t["text_secondary"])

    def _definir_modo_visualizacao(self, modo: str):
        if self._modo_visualizacao == modo:
            return
        self._modo_visualizacao = modo
        self._salvar_preferencias()
        self._atualizar_estilo_botoes_view()
        self._ultimo_layout_grade = None
        self._ultimas_cols_config = None
        for entry in self._cards_cache.values():
            with suppress(Exception):
                entry["card"].destroy()
        self._cards_cache.clear()
        if self._card_adicionar is not None:
            with suppress(Exception):
                self._card_adicionar.destroy()
            self._card_adicionar = None
        if self._modo_visualizacao == "grade" and self.canvas is not None and self.canvas.winfo_exists():
            self._cols_atual = self._calcular_colunas_1x1(self.canvas.winfo_width())
        self._renderizar_grade()

    def _atualizar_estilo_botoes_view(self):
        t = self.t
        for modo, btn in (("grade", self.btn_view_grade), ("lista", self.btn_view_lista)):
            if btn is None or not btn.winfo_exists():
                continue
            ativo = self._modo_visualizacao == modo
            btn.config(
                bg=t["bg_sidebar_active"] if ativo else t["bg_subtle"],
                fg="#FFFFFF" if ativo else t["text_secondary"],
                activebackground=t["accent"] if ativo else t["bg_subtle_hover"],
                activeforeground="#FFFFFF" if ativo else t["text_primary"],
            )

    def _atualizar_estrela_card(self, caminho: str, eh_fav: bool):
        entry = self._cards_cache.get(caminho)
        if not entry:
            return
        if entry["modo"] == "grade":
            cv: tk.Canvas = entry["card"]
            if cv.winfo_exists():
                cv.itemconfig(entry["id_fav"], text="★" if eh_fav else "☆", fill="#FDE047" if eh_fav else "#DCE7F5")
        else:
            btn_fav: tk.Button = entry["btn_fav"]
            if btn_fav.winfo_exists():
                t = self.t
                cor_fg = t["star_active"] if eh_fav else t["star_inactive"]
                btn_fav.config(text="★" if eh_fav else "☆", fg=cor_fg, activeforeground=cor_fg)

    def _atualizar_badges_update_cards(self):
        """Mostra selo/botão individual '⬆ ATUALIZAR' apenas nos módulos que têm nova versão no GitHub."""
        if not self._cards_cache:
            return
        with ModoEscuroUniversal.pausado():
            for entry in self._cards_cache.values():
                mod: ModuloInfo = entry["mod"]
                tem_upd = mod.arquivo in self._modulos_com_update
                if entry.get("tem_update") == tem_upd:
                    continue
                entry["tem_update"] = tem_upd

                if entry["modo"] == "grade":
                    cv: tk.Canvas = entry["card"]
                    if not cv.winfo_exists():
                        continue
                    estado_vis = "normal" if tem_upd else "hidden"
                    cv.itemconfig(entry["id_upd_bg"], state=estado_vis)
                    cv.itemconfig(entry["id_upd_txt"], state=estado_vis)
                else:
                    btn_upd: tk.Button = entry["btn_upd"]
                    if btn_upd.winfo_exists():
                        if tem_upd and not btn_upd.winfo_ismapped():
                            btn_upd.pack(side="left", padx=(0, 6), before=entry["btn_fav"])
                        elif not tem_upd and btn_upd.winfo_ismapped():
                            btn_upd.pack_forget()

    def _atualizar_estado_aberto_cards(self):
        if not self._cards_cache:
            return
        t = self.t
        abertos = self._caminhos_em_execucao()
        with ModoEscuroUniversal.pausado():
            for caminho, entry in self._cards_cache.items():
                mod: ModuloInfo = entry["mod"]
                if mod.erro_sintaxe or not mod.integrado:
                    continue
                aberto = caminho in abertos
                if entry.get("aberto") == aberto:
                    continue
                entry["aberto"] = aberto

                if entry["modo"] == "grade":
                    cv: tk.Canvas = entry["card"]
                    if not cv.winfo_exists():
                        continue
                    if aberto:
                        cv.itemconfig(entry["id_badge_txt"], text="● EM USO")
                        cv.itemconfig(entry["id_badge_bg"], fill="#0F172A", outline="#38BDF8")
                        cv.itemconfig(entry["id_btn_txt"], text="● Ir para aba")
                    else:
                        cv.itemconfig(entry["id_badge_txt"], text="INTEGRADO")
                        cv.itemconfig(entry["id_badge_bg"], fill=entry["badge_fill_padrao"], outline="")
                        cv.itemconfig(entry["id_btn_txt"], text="▶  Abrir")
                else:
                    btn_abrir: tk.Button = entry["btn_abrir"]
                    lbl_tag: tk.Label = entry["lbl_tag"]
                    if aberto:
                        cor_btn = t["running"]
                        cor_hover = misturar_cor(cor_btn, "#000000", 0.14)
                        if btn_abrir.winfo_exists():
                            btn_abrir._bg_normal = cor_btn
                            btn_abrir._bg_hover = cor_hover
                            btn_abrir.config(text="● Em uso", bg=cor_btn, activebackground=cor_hover)
                        if lbl_tag.winfo_exists():
                            lbl_tag.config(text="EM USO", bg=t["running_bg"], fg=t["running_fg"])
                    else:
                        cor_btn = mod.cor
                        cor_hover = misturar_cor(cor_btn, "#000000", 0.14)
                        if btn_abrir.winfo_exists():
                            btn_abrir._bg_normal = cor_btn
                            btn_abrir._bg_hover = cor_hover
                            btn_abrir.config(text="▶ Abrir", bg=cor_btn, activebackground=cor_hover)
                        if lbl_tag.winfo_exists():
                            lbl_tag.config(text="INTEGRADO", bg=t["success_bg"], fg=t["success_fg"])

    def _alternar_favorito(self, mod: ModuloInfo):
        eh_fav = mod.arquivo not in self._favoritos
        if eh_fav:
            self._favoritos.add(mod.arquivo)
            msg = f"★ '{mod.nome}' adicionado aos favoritos"
        else:
            self._favoritos.discard(mod.arquivo)
            msg = f"☆ '{mod.nome}' removido dos favoritos"

        self._salvar_preferencias()
        self._atualizar_estrela_card(mod.caminho, eh_fav)
        self._atualizar_nav_sidebar()
        if self._filtro_tipo == "favoritos":
            self._renderizar_grade()
        self._mostrar_feedback(msg, cor=self.t["text_secondary"])

    # --------------------------------------------------------------------------
    # CARREGAMENTO EM SEGUNDO PLANO
    # --------------------------------------------------------------------------
    def recarregar_lista_async(self, mostrar_feedback: bool = False):
        self._scan_token += 1
        token = self._scan_token

        def _worker():
            modulos, sem_permissao = listar_modulos_disponiveis()
            with suppress(Exception):
                self.root.after(0, lambda: self._aplicar_lista_modulos(token, modulos, sem_permissao, mostrar_feedback))

        threading.Thread(target=_worker, daemon=True).start()

    def _aplicar_lista_modulos(self, token: int, modulos: list[ModuloInfo], sem_permissao: bool, mostrar_feedback: bool):
        if token != self._scan_token:
            return
        if self.grid_frame is None or not self.grid_frame.winfo_exists():
            return

        mudou = modulos != self.modulos or sem_permissao != self._pasta_sem_permissao
        self.modulos = modulos
        self._pasta_sem_permissao = sem_permissao

        if mudou or (not self._cards_cache and self._estado_vazio_frame is None):
            with ModoEscuroUniversal.pausado():
                self._atualizar_banner_permissao()
                self._atualizar_nav_sidebar()
                self._renderizar_grade()

        if mostrar_feedback:
            self._mostrar_feedback("✓ Lista atualizada")
        elif self.lbl_feedback and self.lbl_feedback.cget("text") == "Carregando módulos...":
            self.lbl_feedback.config(text="")

    # --------------------------------------------------------------------------
    # NAVEGAÇÃO LATERAL, FEEDBACK, BUSCA E REDIMENSIONAMENTO 1:1
    # --------------------------------------------------------------------------
    def _atualizar_nav_sidebar(self):
        if not self._nav_itens:
            return

        t = self.t
        total = len(self.modulos)
        abertos_set = self._caminhos_em_execucao()
        qtd_fav = qtd_abertos = qtd_int = qtd_ext = qtd_err = 0
        favs = self._favoritos
        for m in self.modulos:
            if m.arquivo in favs:
                qtd_fav += 1
            if m.caminho in abertos_set:
                qtd_abertos += 1
            if m.erro_sintaxe:
                qtd_err += 1
            elif m.integrado:
                qtd_int += 1
            else:
                qtd_ext += 1

        if self._filtro_tipo == "erros" and qtd_err == 0:
            self._filtro_tipo = "todos"
        if self._filtro_tipo == "abertos" and qtd_abertos == 0:
            self._filtro_tipo = "todos"

        contagens = {"todos": total, "favoritos": qtd_fav, "abertos": qtd_abertos, "integrados": qtd_int, "externos": qtd_ext, "erros": qtd_err}

        for chave, item in self._nav_itens.items():
            qtd = contagens[chave]
            row: tk.Frame = item["row"]
            mostrar = (chave not in ("erros", "abertos")) or qtd > 0

            if mostrar and not item["visivel"]:
                row.pack(fill="x", pady=2)
                item["visivel"] = True
            elif not mostrar and item["visivel"]:
                row.pack_forget()
                item["visivel"] = False

            if not mostrar:
                continue

            ativo = self._filtro_tipo == chave
            cor_ativa: str = item["cor_ativa"]
            bg_item = cor_ativa if ativo else t["bg_sidebar"]
            fg_item = t["sidebar_text_active"] if ativo else t["sidebar_text"]
            hover_item = misturar_cor(cor_ativa, "#FFFFFF", 0.08) if ativo else t["bg_sidebar_hover"]
            bg_pill = misturar_cor(cor_ativa, "#000000", 0.25) if ativo else t["bg_sidebar_pill"]

            item["bg_normal"] = bg_item
            item["bg_hover"] = hover_item

            row.config(bg=bg_item)
            item["ico"].config(bg=bg_item, fg="#38BDF8" if (chave == "abertos" and not ativo) else fg_item)
            item["txt"].config(bg=bg_item, fg=fg_item, font=("Segoe UI", 9, "bold" if ativo else "normal"))
            item["cnt"].config(text=str(qtd), bg=bg_pill, fg="#FFFFFF" if ativo else t["sidebar_text"])

    def _mostrar_feedback(self, mensagem: str, cor: str | None = None, duracao_ms: int = 3200):
        if self.lbl_feedback is None or not self.lbl_feedback.winfo_exists():
            return
        if self._status_after_id is not None:
            with suppress(Exception):
                self.root.after_cancel(self._status_after_id)
        self.lbl_feedback.config(text=mensagem, fg=cor or self.t["success_fg"])
        self._status_after_id = self.root.after(
            duracao_ms,
            lambda: self.lbl_feedback is not None and self.lbl_feedback.winfo_exists() and self.lbl_feedback.config(text=""),
        )

    def _definir_placeholder_busca(self):
        self._busca_placeholder_ativo = True
        self.filtro_var.set(self.PLACEHOLDER_BUSCA)
        if self.entry_busca is not None and self.entry_busca.winfo_exists():
            self.entry_busca.config(fg=self.t["text_placeholder"])
        self._atualizar_botao_limpar_busca()

    def _ao_focar_busca(self, _event=None):
        t = self.t
        if self.search_box is not None and self.search_box.winfo_exists():
            self.search_box.config(highlightbackground=t["accent"])
        if self._busca_placeholder_ativo:
            self._busca_placeholder_ativo = False
            self.filtro_var.set("")
            if self.entry_busca is not None and self.entry_busca.winfo_exists():
                self.entry_busca.config(fg=t["text_primary"])
        elif self.entry_busca is not None and self.entry_busca.winfo_exists():
            self.entry_busca.select_range(0, tk.END)
        self._atualizar_botao_limpar_busca()

    def _ao_sair_busca(self, _event=None):
        if self.search_box is not None and self.search_box.winfo_exists():
            self.search_box.config(highlightbackground=self.t["border_strong"])
        if not self.filtro_var.get().strip():
            self._definir_placeholder_busca()

    def _atalho_focar_busca(self, _event=None):
        if self._menu_ativo and self.entry_busca is not None and self.entry_busca.winfo_exists():
            self.entry_busca.focus_set()
            if not self._busca_placeholder_ativo:
                self.entry_busca.select_range(0, tk.END)
            return "break"
        return None

    def _abrir_primeiro_resultado_busca(self, _event=None):
        if self._filtrados_visiveis:
            self.executar_modulo(self._filtrados_visiveis[0])
        return "break"

    def _atualizar_botao_limpar_busca(self):
        if self.btn_limpar_busca is None or not self.btn_limpar_busca.winfo_exists():
            return
        tem_texto = not self._busca_placeholder_ativo and bool(self.filtro_var.get().strip())
        if tem_texto:
            if not self.btn_limpar_busca.winfo_ismapped():
                self.btn_limpar_busca.pack(side="right", padx=(4, 0))
        elif self.btn_limpar_busca.winfo_ismapped():
            self.btn_limpar_busca.pack_forget()

    def _agendar_filtro_busca(self, _event=None):
        self._atualizar_botao_limpar_busca()
        if self._busca_after_id is not None:
            with suppress(Exception):
                self.root.after_cancel(self._busca_after_id)
        self._busca_after_id = self.root.after(70, self._renderizar_grade)

    def _limpar_busca(self):
        self._busca_placeholder_ativo = False
        self.filtro_var.set("")
        if self.entry_busca is not None and self.entry_busca.winfo_exists():
            self.entry_busca.config(fg=self.t["text_primary"])
            self.entry_busca.focus_set()
        self._atualizar_botao_limpar_busca()
        self._renderizar_grade()

    def _limpar_filtros(self):
        if not self._menu_ativo:
            return
        mudou = False
        if self._filtro_tipo != "todos":
            self._filtro_tipo = "todos"
            mudou = True
        if not self._busca_placeholder_ativo and self.filtro_var.get():
            self._definir_placeholder_busca()
            self.root.focus_set()
            mudou = True
        if mudou:
            self._atualizar_nav_sidebar()
            self._renderizar_grade()

    def _obter_termo_busca(self) -> str:
        return "" if self._busca_placeholder_ativo else normalizar_texto(self.filtro_var.get().strip())

    def _definir_filtro_tipo(self, tipo: str):
        if self._filtro_tipo != tipo:
            self._filtro_tipo = tipo
            self._atualizar_nav_sidebar()
            self._renderizar_grade()

    def _agendar_scrollregion(self, _event=None):
        if self._scroll_after_id is not None:
            return
        self._scroll_after_id = self.root.after_idle(self._atualizar_scrollregion)

    def _atualizar_scrollregion(self):
        self._scroll_after_id = None
        if self.canvas is not None and self.canvas.winfo_exists():
            bbox = self.canvas.bbox("all")
            if bbox:
                self.canvas.configure(scrollregion=bbox)

    def _pode_rolar(self) -> bool:
        if not self._menu_ativo or self.canvas is None or not self.canvas.winfo_exists():
            return False
        topo, base = self.canvas.yview()
        return not (topo <= 0.0 and base >= 1.0)

    def _ao_rolar_mouse(self, event):
        if self._pode_rolar() and self.canvas is not None:
            passos = int(-1 * (event.delta / 120)) if event.delta else 0
            if passos:
                self.canvas.yview_scroll(passos, "units")

    def _ao_rolar_mouse_linux(self, event):
        if self._pode_rolar() and self.canvas is not None:
            self.canvas.yview_scroll(-1 if event.num == 4 else 1, "units")

    def _calcular_colunas_1x1(self, largura_canvas: int) -> int:
        passo = TILE_SIZE + TILE_GAP
        return max(1, min(MAX_COLS_GRADE, max(passo, largura_canvas - 8) // passo))

    def _ao_redimensionar_canvas(self, event):
        if self.canvas is None or not self.canvas.winfo_exists():
            return
        self.canvas.itemconfig(self._canvas_win, width=event.width)
        if self._modo_visualizacao != "grade":
            return

        novo_cols = self._calcular_colunas_1x1(event.width)
        if novo_cols != self._cols_atual:
            self._cols_atual = novo_cols
            if self._resize_after_id is not None:
                with suppress(Exception):
                    self.root.after_cancel(self._resize_after_id)
            self._resize_after_id = self.root.after(40, self._renderizar_grade)

    # --------------------------------------------------------------------------
    # FILTRAGEM, ORDENAÇÃO E RENDERIZAÇÃO INCREMENTAL (1:1 TRAVADO)
    # --------------------------------------------------------------------------
    def _atualizar_banner_permissao(self):
        if self.banner_permissao is None or not self.banner_permissao.winfo_exists():
            return
        t = self.t
        for w in self.banner_permissao.winfo_children():
            w.destroy()

        if self._pasta_sem_permissao:
            tk.Label(
                self.banner_permissao,
                text=f"⚠️ Sem permissão para criar a pasta {PASTA_MODULOS}. Reinicie como Administrador.",
                bg=t["warn_bg"], fg=t["warn_fg"], font=("Segoe UI", 8, "bold"), anchor="w",
            ).pack(side="left", fill="x", expand=True)

            if sys.platform.startswith("win"):
                self._criar_botao_hover(self.banner_permissao, text="🛡️ Reiniciar como Admin", bg="#B45309", fg="#FFFFFF", padx=10, pady=4, command=self._reiniciar_admin_agora).pack(side="right", padx=(10, 0))

            if not self.banner_permissao.winfo_ismapped() and self.canvas is not None:
                self.banner_permissao.pack(fill="x", padx=24, pady=(0, 8), before=self.canvas.master)
        elif self.banner_permissao.winfo_ismapped():
            self.banner_permissao.pack_forget()

    def _filtrar_e_ordenar_modulos(self, termo: str) -> list[ModuloInfo]:
        filtro = self._filtro_tipo
        favs = self._favoritos
        abertos = self._caminhos_em_execucao() if filtro == "abertos" else None
        resultado = []
        for m in self.modulos:
            if filtro == "favoritos" and m.arquivo not in favs:
                continue
            if filtro == "abertos" and abertos is not None and m.caminho not in abertos:
                continue
            if filtro == "integrados" and not (m.integrado and not m.erro_sintaxe):
                continue
            if filtro == "externos" and not (not m.integrado and not m.erro_sintaxe):
                continue
            if filtro == "erros" and not m.erro_sintaxe:
                continue
            if termo and termo not in m.busca_norm:
                continue
            resultado.append(m)

        if self._ordenacao == "az":
            resultado.sort(key=lambda m: m.nome_norm)
        elif self._ordenacao == "recentes":
            indice_rec = {arq: i for i, arq in enumerate(self._recentes)}
            resultado.sort(key=lambda m: (indice_rec.get(m.arquivo, 9999), m.ordem, m.nome_norm))
        else:
            resultado.sort(key=lambda m: (m.ordem, m.nome_norm))
        return resultado

    def _limpar_estado_vazio(self):
        if self._estado_vazio_frame is not None:
            with suppress(Exception):
                self._estado_vazio_frame.destroy()
            self._estado_vazio_frame = None

    def _sincronizar_cache_cards(self) -> bool:
        atuais = {m.caminho: m for m in self.modulos}
        alterou = False
        for caminho in tuple(self._cards_cache.keys()):
            entry = self._cards_cache[caminho]
            novo_mod = atuais.get(caminho)
            if (
                novo_mod is None
                or novo_mod != entry["mod"]
                or entry["modo"] != self._modo_visualizacao
                or not entry["card"].winfo_exists()
            ):
                with suppress(Exception):
                    entry["card"].destroy()
                self._cards_cache.pop(caminho, None)
                alterou = True
        return alterou

    def _renderizar_grade(self):
        self._resize_after_id = None
        self._busca_after_id = None
        if self.grid_frame is None or not self.grid_frame.winfo_exists():
            return

        t = self.t
        cache_mudou = self._sincronizar_cache_cards()
        termo = self._obter_termo_busca()
        filtrados = self._filtrar_e_ordenar_modulos(termo)
        self._filtrados_visiveis = filtrados

        total = len(self.modulos)
        visiveis = len(filtrados)

        if self.lbl_secao_titulo is not None:
            self.lbl_secao_titulo.config(text=TITULOS_SECAO.get(self._filtro_tipo, "Todas as Ferramentas"))

        if self.lbl_secao_sub is not None:
            self.lbl_secao_sub.config(text=f"{visiveis} / {total}" if (termo or self._filtro_tipo != "todos") else str(total))

        if self.lbl_status is not None:
            if self._pasta_sem_permissao:
                self.lbl_status.config(text=f"📁 {PASTA_MODULOS}  (Aguardando permissão de Administrador)", fg=t["danger_fg"])
            else:
                usr_info = f"👤 {self._usuario_ativo.nome_completo}" if self._usuario_ativo else "👤 Visitante (sem login)"
                repo_info = f"   •   🐙 {self._github_repo}" if self._github_repo else ""
                self.lbl_status.config(text=f"{usr_info}{repo_info}   •   📁 {PASTA_MODULOS}", fg=t["text_muted"])

        eh_lista = self._modo_visualizacao == "lista"
        eh_vazio = not filtrados
        cols = 1 if (eh_lista or eh_vazio) else self._cols_atual
        mostrar_adicionar = self._eh_adm_logado() and not eh_lista and not termo and self._filtro_tipo == "todos" and bool(self.modulos)

        layout_chave = (
            self._modo_visualizacao, cols, tuple(m.caminho for m in filtrados),
            mostrar_adicionar, total == 0, self._filtro_tipo if eh_vazio else "", termo if eh_vazio else "",
        )

        if not cache_mudou and layout_chave == self._ultimo_layout_grade:
            self._atualizar_estado_aberto_cards()
            self._atualizar_badges_update_cards()
            return
        self._ultimo_layout_grade = layout_chave

        cfg_cols = (eh_lista, cols, eh_vazio)
        if self._ultimas_cols_config != cfg_cols:
            self._ultimas_cols_config = cfg_cols
            for c in range(MAX_COLS_GRADE):
                if eh_lista or eh_vazio:
                    self.grid_frame.columnconfigure(c, weight=1 if c == 0 else 0, minsize=0, uniform="")
                else:
                    self.grid_frame.columnconfigure(c, weight=0, minsize=(TILE_SIZE + TILE_GAP) if c < cols else 0, uniform="")

        self._limpar_estado_vazio()
        for entry in self._cards_cache.values():
            entry["card"].grid_forget()
        if self._card_adicionar is not None and self._card_adicionar.winfo_exists():
            self._card_adicionar.grid_forget()

        if not self.modulos and not termo and self._filtro_tipo == "todos":
            self._renderizar_estado_vazio_inicial()
            if self.canvas is not None:
                self.canvas.yview_moveto(0)
            self._agendar_scrollregion()
            return

        if not filtrados:
            self._renderizar_estado_sem_resultados(termo)
            if self.canvas is not None:
                self.canvas.yview_moveto(0)
            self._agendar_scrollregion()
            return

        pad_half = TILE_GAP // 2
        with ModoEscuroUniversal.pausado():
            for idx, mod in enumerate(filtrados):
                r, c = (idx, 0) if eh_lista else divmod(idx, cols)
                entry = self._cards_cache.get(mod.caminho)
                if entry is None:
                    entry = self._criar_linha_modulo(mod) if eh_lista else self._criar_quadrado_modulo_gradiente(mod)
                    self._cards_cache[mod.caminho] = entry
                card: tk.Widget = entry["card"]
                if eh_lista:
                    card.grid(row=r, column=0, sticky="ew", padx=4, pady=3)
                else:
                    card.grid(row=r, column=c, sticky="", padx=pad_half, pady=pad_half)

            if mostrar_adicionar:
                r, c = divmod(len(filtrados), cols)
                if self._card_adicionar is None or not self._card_adicionar.winfo_exists():
                    self._card_adicionar = self._criar_quadrado_adicionar_tracejado()
                self._card_adicionar.grid(row=r, column=c, sticky="", padx=pad_half, pady=pad_half)

        self._atualizar_estado_aberto_cards()
        self._atualizar_badges_update_cards()
        self._agendar_scrollregion()

    def _renderizar_estado_vazio_inicial(self):
        t = self.t
        eh_adm = self._eh_adm_logado()
        caixa = tk.Frame(self.grid_frame, bg=t["bg_surface"], highlightthickness=1, highlightbackground=t["border_strong"], padx=36, pady=44)
        caixa.grid(row=0, column=0, sticky="ew", padx=12, pady=24)
        self._estado_vazio_frame = caixa

        tk.Label(caixa, text="🧰", bg=t["bg_surface"], font=("Segoe UI Emoji", 34)).pack()
        tk.Label(caixa, text="Nenhuma ferramenta instalada localmente", bg=t["bg_surface"], fg=t["text_primary"], font=("Segoe UI", 13, "bold")).pack(pady=(8, 4))

        dica = (
            "Baixe módulos individualmente do GitHub, importe arquivos .py ou crie um módulo modelo."
            if eh_adm
            else "Abra o Catálogo Online (GitHub) para escolher e baixar os módulos que precisa."
        )
        tk.Label(caixa, text=dica, bg=t["bg_surface"], fg=t["text_muted"], font=("Segoe UI", 9), justify="center").pack(pady=(0, 18))

        botoes = tk.Frame(caixa, bg=t["bg_surface"])
        botoes.pack()

        self._criar_botao_hover(botoes, text="🐙  Abrir Catálogo Online (GitHub)", bg=t["accent"], fg="#FFFFFF", font=("Segoe UI", 9, "bold"), padx=16, pady=8, command=self.abrir_catalogo_github).pack(side="left", padx=6)

        if eh_adm:
            self._criar_botao_hover(botoes, text="→  Importar arquivo .py", bg=t["import_btn"], fg="#FFFFFF", hover_bg=t["import_btn_hover"], font=("Segoe UI", 9, "bold"), padx=16, pady=8, command=self.importar_codigo_py).pack(side="left", padx=6)
        else:
            self._criar_botao_hover(botoes, text="🔒  Entrar como ADM", bg=t["bg_subtle"], fg=t["text_primary"], font=("Segoe UI", 9, "bold"), padx=16, pady=8, command=lambda: self.abrir_dialogo_login("login")).pack(side="left", padx=6)

    def _renderizar_estado_sem_resultados(self, termo: str):
        t = self.t
        caixa = tk.Frame(self.grid_frame, bg=t["bg_app"], pady=54)
        caixa.grid(row=0, column=0, sticky="ew")
        self._estado_vazio_frame = caixa

        if termo:
            ico, msg = "🔎", f"Nenhuma ferramenta encontrada para '{self.filtro_var.get().strip()}'."
        elif self._filtro_tipo == "favoritos":
            ico, msg = "⭐", "Você ainda não favoritou nenhuma ferramenta."
        elif self._filtro_tipo == "abertos":
            ico, msg = "🟢", "Nenhuma ferramenta está aberta em abas no momento."
        else:
            ico, msg = "📂", "Nenhuma ferramenta nesta categoria."

        tk.Label(caixa, text=ico, bg=t["bg_app"], font=("Segoe UI Emoji", 26)).pack()
        tk.Label(caixa, text=msg, bg=t["bg_app"], fg=t["text_secondary"], font=("Segoe UI", 10, "bold"), justify="center").pack(pady=(6, 12))
        self._criar_botao_hover(caixa, text="Ver todas as ferramentas", bg=t["accent"], fg="#FFFFFF", padx=14, pady=6, command=self._limpar_filtros).pack()

    def _abrir_menu_contexto_modulo(self, mod: ModuloInfo, x_root: int, y_root: int):
        self._destruir_menu_popup("_menu_contexto")

        t = self.t
        eh_adm = self._eh_adm_logado()
        tem_update = mod.arquivo in self._modulos_com_update
        with ModoEscuroUniversal.pausado():
            menu = tk.Menu(self.root, tearoff=0, bg=t["bg_surface"], fg=t["text_primary"], activebackground=t["bg_subtle_hover"], activeforeground=t["text_primary"], font=("Segoe UI", 9))
            ModoEscuroUniversal.registrar_prefixo_ignorado(menu)
            self._menu_contexto = menu

            if tem_update:
                menu.add_command(
                    label="🔄  Atualizar este módulo do GitHub",
                    foreground=t["info_fg"],
                    activeforeground=t["info_fg"],
                    command=lambda m=mod: self.atualizar_modulo_individual_github(m),
                )
                menu.add_separator()

            if not mod.erro_sintaxe:
                menu.add_command(label="▶  Abrir ferramenta", command=lambda m=mod: self.executar_modulo(m))
                if mod.integrado:
                    menu.add_command(label="❐  Abrir em nova aba", command=lambda m=mod: self.executar_modulo(m, forcar_nova_aba=True))
                menu.add_command(label="↗  Abrir em janela separada", command=lambda m=mod: self.executar_modulo_externo(m))
                menu.add_separator()
            else:
                menu.add_command(label="⚠️  Ver detalhes do erro", command=lambda m=mod: self.executar_modulo(m))
                menu.add_separator()

            eh_fav = mod.arquivo in self._favoritos
            menu.add_command(
                label="☆  Remover dos favoritos" if eh_fav else "★  Adicionar aos favoritos",
                command=lambda m=mod: self._alternar_favorito(m),
            )

            if self._sync.esta_configurado() and not tem_update:
                menu.add_command(label="↻  Rebaixar este módulo do GitHub", command=lambda m=mod: self.atualizar_modulo_individual_github(m))

            if eh_adm:
                menu.add_separator()
                menu.add_command(label="☁️  Publicar este módulo no GitHub", command=lambda m=mod: self.publicar_modulo_especifico_github(m))
                menu.add_command(label="📝  Editar código (.py)", command=lambda m=mod: self.abrir_codigo_modulo(m))
                menu.add_command(
                    label="🗑️  Remover módulo (local + GitHub)",
                    foreground=t["danger_fg"],
                    activeforeground=t["danger_fg"],
                    command=lambda m=mod: self.remover_modulo(m),
                )

        try:
            menu.tk_popup(x_root, y_root)
        finally:
            menu.grab_release()

    # --------------------------------------------------------------------------
    # CARDS 1:1 COM CANTOS QUADRADOS + GRADIENTE + SELO INDIVIDUAL DE UPDATE
    # --------------------------------------------------------------------------
    def _criar_quadrado_modulo_gradiente(self, mod: ModuloInfo) -> dict[str, object]:
        t = self.t
        s = TILE_SIZE
        cor_tema = t["danger"] if mod.erro_sintaxe else mod.cor
        cor_topo = misturar_cor(cor_tema, "#FFFFFF", 0.08)
        cor_base = misturar_cor(cor_tema, "#182030", 0.48)
        cor_borda = misturar_cor(cor_tema, "#FFFFFF", 0.30)

        cor_topo_h = misturar_cor(cor_tema, "#FFFFFF", 0.16)
        cor_base_h = misturar_cor(cor_tema, "#182030", 0.36)
        cor_borda_h = misturar_cor(cor_tema, "#FFFFFF", 0.58)

        img_normal = self._obter_img_card_gradiente(cor_topo, cor_base, cor_borda, t["bg_app"], esp_borda=1)
        img_hover = self._obter_img_card_gradiente(cor_topo_h, cor_base_h, cor_borda_h, t["bg_app"], esp_borda=1)

        cv = tk.Canvas(self.grid_frame, width=s, height=s, bg=t["bg_app"], highlightthickness=0, bd=0, cursor="hand2")
        id_bg = cv.create_image(0, 0, anchor="nw", image=img_normal)

        if mod.erro_sintaxe:
            tag_txt, badge_fill = "ERRO", misturar_cor("#7F1D1D", "#000000", 0.20)
        elif mod.integrado:
            tag_txt, badge_fill = "INTEGRADO", misturar_cor(cor_tema, "#0B1120", 0.42)
        else:
            tag_txt, badge_fill = "JANELA", misturar_cor(cor_tema, "#0B1120", 0.42)

        badge_w = 72 if tag_txt == "INTEGRADO" else 56
        id_badge_bg = desenhar_retangulo_arredondado(cv, 12, 12, 12 + badge_w, 30, raio=0, fill=badge_fill, outline="")
        id_badge_txt = cv.create_text(12 + badge_w / 2, 21, text=tag_txt, fill="#F8FAFC", font=("Segoe UI", 6, "bold"))

        # Selo clicável individual "⬆ ATUALIZAR" (oculto até o GitHub avisar nova versão deste módulo)
        upd_rect = (12, 34, 96, 51)
        id_upd_bg = desenhar_retangulo_arredondado(cv, *upd_rect, raio=0, fill="#F59E0B", outline="#FEF3C7", width=1, state="hidden")
        id_upd_txt = cv.create_text(
            (upd_rect[0] + upd_rect[2]) / 2,
            (upd_rect[1] + upd_rect[3]) / 2,
            text="⬆ ATUALIZAR",
            fill="#0F172A",
            font=("Segoe UI", 6, "bold"),
            state="hidden",
        )

        eh_fav = mod.arquivo in self._favoritos
        fav_rect = (s - 50, 8, s - 30, 32)
        menu_rect = (s - 28, 8, s - 8, 32)

        id_fav_bg = desenhar_retangulo_arredondado(cv, *fav_rect, raio=0, fill="", outline="")
        id_fav = cv.create_text((fav_rect[0] + fav_rect[2]) / 2, (fav_rect[1] + fav_rect[3]) / 2, text="★" if eh_fav else "☆", fill="#FDE047" if eh_fav else "#DCE7F5", font=("Segoe UI", 10, "bold"))

        id_menu_bg = desenhar_retangulo_arredondado(cv, *menu_rect, raio=0, fill="", outline="")
        cv.create_text((menu_rect[0] + menu_rect[2]) / 2, (menu_rect[1] + menu_rect[3]) / 2, text="⋮", fill="#E2E8F0", font=("Segoe UI", 11, "bold"))

        ico_bg_cor = misturar_cor(cor_tema, "#FFFFFF", 0.28)
        ico_cx, ico_cy = s / 2, 62
        desenhar_retangulo_arredondado(cv, ico_cx - 21, ico_cy - 21, ico_cx + 21, ico_cy + 21, raio=0, fill=ico_bg_cor, outline=misturar_cor(cor_tema, "#FFFFFF", 0.45), width=1)
        cv.create_text(ico_cx, ico_cy, text=mod.icone, fill="#FFFFFF", font=("Segoe UI Emoji", 18))

        cv.create_text(s / 2, 106, text=truncar_texto(mod.nome, 34), fill="#FFFFFF", font=("Segoe UI", 9, "bold"), width=s - 24, justify="center")
        cv.create_text(s / 2, 132, text=truncar_texto(mod.arquivo, 26), fill=misturar_cor("#FFFFFF", cor_base, 0.22), font=("Consolas", 7))

        pill_fill = misturar_cor(cor_base, "#FFFFFF", 0.20)
        pill_hover = misturar_cor(cor_base, "#FFFFFF", 0.34)
        pill_outline = misturar_cor(cor_base, "#FFFFFF", 0.36)

        if not mod.erro_sintaxe and mod.integrado:
            btn_rect = (34, s - 42, s - 46, s - 16)
            ext_rect = (s - 40, s - 42, s - 14, s - 16)
        else:
            btn_rect = (42, s - 42, s - 42, s - 16)
            ext_rect = None

        id_btn_bg = desenhar_retangulo_arredondado(cv, *btn_rect, raio=0, fill=pill_fill, outline=pill_outline, width=1)
        texto_abrir = "⚠️ Ver Erro" if mod.erro_sintaxe else ("▶  Abrir" if mod.integrado else "↗  Abrir")
        id_btn_txt = cv.create_text((btn_rect[0] + btn_rect[2]) / 2, (btn_rect[1] + btn_rect[3]) / 2, text=texto_abrir, fill="#FFFFFF", font=("Segoe UI", 8, "bold"))

        id_ext_bg = None
        if ext_rect is not None:
            id_ext_bg = desenhar_retangulo_arredondado(cv, *ext_rect, raio=0, fill=pill_fill, outline=pill_outline, width=1)
            cv.create_text((ext_rect[0] + ext_rect[2]) / 2, (ext_rect[1] + ext_rect[3]) / 2, text="↗", fill="#FFFFFF", font=("Segoe UI", 8, "bold"))

        entry: dict[str, object] = {
            "mod": mod, "modo": "grade", "card": cv, "id_fav": id_fav,
            "id_badge_bg": id_badge_bg, "id_badge_txt": id_badge_txt,
            "id_upd_bg": id_upd_bg, "id_upd_txt": id_upd_txt,
            "id_btn_txt": id_btn_txt, "badge_fill_padrao": badge_fill,
            "aberto": False, "tem_update": False,
        }

        estado = {"card_hover": False, "zona": ""}
        hover_pill_top = misturar_cor(cor_topo_h, "#000000", 0.22)

        def _dentro(x: int, y: int, rect: tuple[float, float, float, float] | None) -> bool:
            return rect is not None and rect[0] <= x <= rect[2] and rect[1] <= y <= rect[3]

        def _atualizar_hover(event):
            if not estado["card_hover"]:
                estado["card_hover"] = True
                cv.itemconfig(id_bg, image=img_hover)

            x, y = event.x, event.y
            if entry["tem_update"] and _dentro(x, y, upd_rect):
                nova_zona = "upd"
            elif _dentro(x, y, fav_rect):
                nova_zona = "fav"
            elif _dentro(x, y, menu_rect):
                nova_zona = "menu"
            elif _dentro(x, y, ext_rect):
                nova_zona = "ext"
            elif _dentro(x, y, btn_rect):
                nova_zona = "abrir"
            else:
                nova_zona = "card"

            if nova_zona != estado["zona"]:
                estado["zona"] = nova_zona
                cv.itemconfig(id_upd_bg, fill="#FBBF24" if nova_zona == "upd" else "#F59E0B")
                cv.itemconfig(id_fav_bg, fill=hover_pill_top if nova_zona == "fav" else "")
                cv.itemconfig(id_menu_bg, fill=hover_pill_top if nova_zona == "menu" else "")
                cv.itemconfig(id_btn_bg, fill=pill_hover if nova_zona == "abrir" else pill_fill)
                if id_ext_bg is not None:
                    cv.itemconfig(id_ext_bg, fill=pill_hover if nova_zona == "ext" else pill_fill)

        def _ao_sair(_event):
            estado["card_hover"] = False
            estado["zona"] = ""
            cv.itemconfig(id_bg, image=img_normal)
            cv.itemconfig(id_upd_bg, fill="#F59E0B")
            cv.itemconfig(id_fav_bg, fill="")
            cv.itemconfig(id_menu_bg, fill="")
            cv.itemconfig(id_btn_bg, fill=pill_fill)
            if id_ext_bg is not None:
                cv.itemconfig(id_ext_bg, fill=pill_fill)

        def _ao_clicar(event):
            x, y = event.x, event.y
            if entry["tem_update"] and _dentro(x, y, upd_rect):
                self.atualizar_modulo_individual_github(mod)
            elif _dentro(x, y, fav_rect):
                self._alternar_favorito(mod)
            elif _dentro(x, y, menu_rect):
                self._abrir_menu_contexto_modulo(mod, event.x_root, event.y_root)
            elif _dentro(x, y, ext_rect):
                self.executar_modulo_externo(mod)
            else:
                self.executar_modulo(mod)

        cv.bind("<Enter>", _atualizar_hover)
        cv.bind("<Motion>", _atualizar_hover)
        cv.bind("<Leave>", _ao_sair)
        cv.bind("<Button-1>", _ao_clicar)
        cv.bind("<Button-3>", lambda e, m=mod: self._abrir_menu_contexto_modulo(m, e.x_root, e.y_root))
        if sys.platform == "darwin":
            cv.bind("<Button-2>", lambda e, m=mod: self._abrir_menu_contexto_modulo(m, e.x_root, e.y_root))

        self._tooltip.registrar(cv, f"{mod.nome}\n{mod.erro_sintaxe or mod.descricao}\nArquivo: {mod.arquivo}")
        return entry

    def _criar_quadrado_adicionar_tracejado(self) -> tk.Canvas:
        t = self.t
        s = TILE_SIZE
        cv = tk.Canvas(self.grid_frame, width=s, height=s, bg=t["bg_app"], highlightthickness=0, bd=0, cursor="hand2")

        id_box = desenhar_retangulo_arredondado(cv, 2, 2, s - 2, s - 2, raio=TILE_RADIUS, fill=t["add_card_bg"], outline=t["add_card_dash"], width=2, dash=(6, 4))
        id_mais = cv.create_text(s / 2, 66, text="＋", fill=t["text_secondary"], font=("Segoe UI", 22))
        cv.create_text(s / 2, 106, text="Adicionar Nova Ferramenta", fill=t["text_primary"], font=("Segoe UI", 9, "bold"), width=s - 28, justify="center")
        cv.create_text(s / 2, 136, text="arrastar e soltar (.py) • ADM" if HAS_DND else "clique para importar (.py) • ADM", fill=t["text_muted"], font=("Segoe UI", 7), width=s - 26, justify="center")

        cv.bind("<Enter>", lambda _e: (cv.itemconfig(id_box, fill=t["add_card_hover"], outline=t["import_btn"]), cv.itemconfig(id_mais, fill=t["import_btn"])))
        cv.bind("<Leave>", lambda _e: (cv.itemconfig(id_box, fill=t["add_card_bg"], outline=t["add_card_dash"]), cv.itemconfig(id_mais, fill=t["text_secondary"])))
        cv.bind("<Button-1>", lambda _e: self.importar_codigo_py())
        self._tooltip.registrar(cv, "Clique para importar arquivos .py e publicar no GitHub (somente ADM)")
        return cv

    def _vincular_interacao_linha(self, row, widgets_clique, widgets_fundo_hover, cor_hover, comando_abrir, widgets_contexto=(), comando_contexto=None):
        t = self.t
        cor_normal = t["border_strong"]
        bg_normal = row.cget("bg")
        bg_hover = t["bg_card_hover"]
        ativo = [False]

        def _ao_entrar(_event):
            if not ativo[0]:
                ativo[0] = True
                row.config(highlightbackground=cor_hover, bg=bg_hover)
                for w_bg in widgets_fundo_hover:
                    w_bg.config(bg=bg_hover)

        def _ao_sair(_event):
            if not ativo[0]:
                return
            x = row.winfo_pointerx() - row.winfo_rootx()
            y = row.winfo_pointery() - row.winfo_rooty()
            if not (0 <= x < row.winfo_width() and 0 <= y < row.winfo_height()):
                ativo[0] = False
                row.config(highlightbackground=cor_normal, bg=bg_normal)
                for w_bg in widgets_fundo_hover:
                    w_bg.config(bg=bg_normal)

        for w in (row, *widgets_clique):
            w.bind("<Enter>", _ao_entrar)
            w.bind("<Leave>", _ao_sair)
            w.bind("<Button-1>", lambda _e: comando_abrir())

        if comando_contexto is not None:
            eh_mac = sys.platform == "darwin"
            for w in (row, *widgets_clique, *widgets_contexto):
                w.bind("<Button-3>", comando_contexto)
                if eh_mac:
                    w.bind("<Button-2>", comando_contexto)

    def _criar_linha_modulo(self, mod: ModuloInfo) -> dict[str, object]:
        t = self.t
        cor_tema = t["danger"] if mod.erro_sintaxe else mod.cor
        cor_badge_bg = misturar_cor(cor_tema, t["bg_surface"], t["badge_mix"])
        eh_fav = mod.arquivo in self._favoritos

        row = tk.Frame(self.grid_frame, bg=t["bg_surface"], height=54, highlightthickness=1, highlightbackground=t["border_strong"], cursor="hand2")
        row.pack_propagate(False)

        faixa = tk.Frame(row, bg=cor_tema, width=4)
        faixa.pack(side="left", fill="y")

        corpo = tk.Frame(row, bg=t["bg_surface"], padx=10, pady=6)
        corpo.pack(side="left", fill="both", expand=True)

        icone_box = tk.Frame(corpo, bg=cor_badge_bg, width=34, height=34)
        icone_box.pack(side="left")
        icone_box.pack_propagate(False)
        lbl_icone = tk.Label(icone_box, text=mod.icone, bg=cor_badge_bg, font=("Segoe UI Emoji", 14))
        lbl_icone.pack(expand=True)

        info_box = tk.Frame(corpo, bg=t["bg_surface"])
        info_box.pack(side="left", fill="x", expand=True, padx=(10, 8))

        lbl_titulo = tk.Label(info_box, text=mod.nome, bg=t["bg_surface"], fg=t["text_primary"], font=("Segoe UI", 9, "bold"), anchor="w")
        lbl_titulo.pack(anchor="w")

        sub_linha = f"{truncar_texto(mod.erro_sintaxe or mod.descricao, 64)}  •  {mod.arquivo}"
        lbl_sub = tk.Label(info_box, text=sub_linha, bg=t["bg_surface"], fg=t["danger_fg"] if mod.erro_sintaxe else t["text_muted"], font=("Segoe UI", 7), anchor="w")
        lbl_sub.pack(anchor="w")

        acoes = tk.Frame(row, bg=t["bg_surface"], padx=8)
        acoes.pack(side="right", fill="y")

        if mod.erro_sintaxe:
            tag_txt, tag_bg, tag_fg = "ERRO", t["danger_bg"], t["danger_fg"]
        elif mod.integrado:
            tag_txt, tag_bg, tag_fg = "INTEGRADO", t["success_bg"], t["success_fg"]
        else:
            tag_txt, tag_bg, tag_fg = "JANELA", t["info_bg"], t["info_fg"]

        lbl_tag = tk.Label(acoes, text=tag_txt, bg=tag_bg, fg=tag_fg, font=("Segoe UI", 7, "bold"), padx=7, pady=2)
        lbl_tag.pack(side="left", padx=(0, 8))

        btn_upd = self._criar_botao_hover(
            acoes, text="⬆ Atualizar", bg="#F59E0B", fg="#0F172A", hover_bg="#FBBF24",
            font=("Segoe UI", 7, "bold"), padx=8, pady=3,
            command=lambda m=mod: self.atualizar_modulo_individual_github(m),
            tooltip="Nova versão disponível no GitHub — clique para atualizar este módulo",
        )

        btn_fav = self._criar_botao_hover(
            acoes, text="★" if eh_fav else "☆", bg=t["bg_surface"],
            fg=t["star_active"] if eh_fav else t["star_inactive"], hover_bg=t["bg_subtle_hover"],
            font=("Segoe UI", 10, "bold"), padx=5, pady=2, command=lambda m=mod: self._alternar_favorito(m),
        )
        btn_fav.pack(side="left", padx=(0, 4))

        btn_abrir = self._criar_botao_hover(
            acoes, text="⚠️ Erro" if mod.erro_sintaxe else "▶ Abrir", bg=cor_tema, fg="#FFFFFF",
            font=("Segoe UI", 8, "bold"), padx=10, pady=4, command=lambda m=mod: self.executar_modulo(m),
        )
        btn_abrir.pack(side="left", padx=(0, 4))

        widgets_extra_ctx = [btn_upd, btn_fav, btn_abrir]
        if not mod.erro_sintaxe and mod.integrado:
            btn_ext = self._criar_botao_hover(
                acoes, text="↗", bg=t["bg_subtle"], fg=t["text_primary"], hover_bg=t["bg_subtle_hover"],
                font=("Segoe UI", 8, "bold"), width=3, padx=0, pady=4,
                command=lambda m=mod: self.executar_modulo_externo(m), tooltip="Abrir em janela separada",
            )
            btn_ext.pack(side="left", padx=(0, 4))
            widgets_extra_ctx.append(btn_ext)

        btn_menu = self._criar_botao_hover(acoes, text="⋮", bg=t["bg_surface"], fg=t["text_muted"], hover_bg=t["bg_subtle_hover"], font=("Segoe UI", 10, "bold"), padx=5, pady=2, command=lambda: None, tooltip="Mais opções")
        btn_menu.config(command=lambda b=btn_menu, m=mod: self._abrir_menu_contexto_modulo(m, b.winfo_rootx(), b.winfo_rooty() + b.winfo_height()))
        btn_menu.pack(side="left")
        widgets_extra_ctx.append(btn_menu)

        self._vincular_interacao_linha(
            row,
            widgets_clique=(faixa, corpo, icone_box, lbl_icone, info_box, lbl_titulo, lbl_sub, acoes, lbl_tag),
            widgets_fundo_hover=(corpo, info_box, lbl_titulo, lbl_sub, acoes),
            cor_hover=cor_tema,
            comando_abrir=lambda m=mod: self.executar_modulo(m),
            widgets_contexto=widgets_extra_ctx,
            comando_contexto=lambda e, m=mod: self._abrir_menu_contexto_modulo(m, e.x_root, e.y_root),
        )
        return {
            "mod": mod, "modo": "lista", "card": row, "btn_fav": btn_fav,
            "btn_upd": btn_upd, "btn_abrir": btn_abrir, "lbl_tag": lbl_tag,
            "aberto": False, "tem_update": False,
        }

    # --------------------------------------------------------------------------
    # EXECUÇÃO EM ABAS E GERENCIAMENTO DE MÓDULOS (MODIFICAÇÕES SOMENTE ADM)
    # --------------------------------------------------------------------------
    def executar_modulo(self, mod: ModuloInfo, forcar_nova_aba: bool = False) -> str | None:
        if mod.erro_sintaxe:
            messagebox.showerror("Erro no Módulo", f"O arquivo '{mod.arquivo}' contém erro de sintaxe:\n\n{mod.erro_sintaxe}")
            return None

        if not mod.integrado:
            self.executar_modulo_externo(mod)
            return None

        if not forcar_nova_aba:
            for tid in self._ordem_abas:
                aba_existente = self._abas.get(tid)
                if aba_existente is not None and aba_existente.modulo.caminho == mod.caminho:
                    self._selecionar_aba(tid)
                    return tid

        publicar_sessao_usuario_ambiente(self._usuario_ativo)
        self._registrar_uso_modulo(mod.arquivo)
        self._seq_aba += 1
        tab_id = f"aba_{self._seq_aba}"
        base_nome = RE_NOME_INTERNO.sub("_", os.path.splitext(mod.arquivo)[0])
        nome_interno = f"modulo_dinamico_{base_nome}_{self._seq_aba}"
        cwd_modulo = os.path.dirname(os.path.abspath(mod.caminho))

        self.root.config(cursor="watch")
        self.root.update_idletasks()

        host: ModuloTabHost | None = None
        try:
            if cwd_modulo not in sys.path:
                sys.path.insert(0, cwd_modulo)

            usar_escuro_modulo = self._tema_nome == "escuro" and self._escuro_nos_modulos
            if usar_escuro_modulo:
                ModoEscuroUniversal.ativar(self.root, preservar_raiz=True)
                self._configurar_estilo_ttk()
            else:
                if not self._abas:
                    ModoEscuroUniversal.desativar(self.root)
                    self._configurar_estilo_ttk()
                self.root.after(15, lambda: aplicar_barra_titulo_escura_windows(self.root, self._tema_nome == "escuro"))

            bg_host = "#1B1F27" if usar_escuro_modulo else "#F1F5F9"
            host = ModuloTabHost(
                self._conteudo_stack,
                root_real=self.root,
                tab_id=tab_id,
                titulo_inicial=mod.nome,
                on_close_request=self.fechar_aba,
                on_title_change=self._ao_mudar_titulo_aba,
                on_menu_change=self._ao_mudar_menu_aba,
                bg=bg_host,
            )
            _GerenciadorBindsAbas.registrar_tab(tab_id, host)

            aba = AbaModulo(tab_id=tab_id, modulo=mod, host=host, nome_interno=nome_interno, cwd=cwd_modulo, titulo=mod.nome)
            self._abas[tab_id] = aba
            self._ordem_abas.append(tab_id)

            self._selecionar_aba(tab_id)

            modulo_carregado = _carregar_modulo_dinamico(mod.caminho, nome_interno)
            _invocar_iniciar_modulo(modulo_carregado, host, self.voltar_ao_menu)

            if host._tab_title and host._tab_title != aba.titulo:
                aba.titulo = host._tab_title
            if self._aba_ativa == tab_id:
                self.root.title(f"{aba.titulo} — Central Modular de Ferramentas")
                with suppress(Exception):
                    self.root.config(menu=host._tab_menu or "", cursor="")

            self._atualizar_estado_aberto_cards()
            self._atualizar_nav_sidebar()
            self._renderizar_barra_abas()
            return tab_id
        except Exception as e:
            erro_completo = traceback.format_exc()
            self._abas.pop(tab_id, None)
            _GerenciadorBindsAbas.remover_tab(tab_id)
            with suppress(ValueError):
                self._ordem_abas.remove(tab_id)
            if host is not None:
                host._fechando_pela_central = True
                with suppress(Exception):
                    if host.winfo_exists():
                        host.destroy()
            sys.modules.pop(nome_interno, None)

            if not self._ordem_abas:
                ModoEscuroUniversal.desativar(self.root)
                self._configurar_estilo_ttk()
                self._selecionar_aba("menu")
            else:
                self._selecionar_aba(self._ordem_abas[-1])

            with suppress(Exception):
                self.root.config(cursor="")
            messagebox.showerror(f"Erro ao abrir '{mod.nome}'", f"Falha ao executar o módulo:\n{e}\n\nDetalhes:\n{erro_completo[:700]}")
            return None

    def executar_modulo_externo(self, mod: ModuloInfo):
        if mod.erro_sintaxe:
            messagebox.showerror("Erro no Módulo", f"O arquivo '{mod.arquivo}' contém erro de sintaxe:\n\n{mod.erro_sintaxe}")
            return
        try:
            publicar_sessao_usuario_ambiente(self._usuario_ativo)
            self._registrar_uso_modulo(mod.arquivo)
            cmd = [sys.executable, "--rodar", mod.caminho] if getattr(sys, "frozen", False) else [sys.executable, os.path.abspath(__file__), "--rodar", mod.caminho]
            subprocess.Popen(cmd, cwd=os.path.dirname(mod.caminho))
            self._mostrar_feedback(f"↗ '{mod.nome}' iniciado em janela separada")
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível iniciar o arquivo externo:\n{e}")

    def abrir_codigo_modulo(self, mod: ModuloInfo):
        if not self._exigir_adm("editar o código dos módulos"):
            return
        caminho = mod.caminho
        if not os.path.exists(caminho):
            messagebox.showwarning("Aviso", f"O arquivo '{mod.arquivo}' não foi encontrado.")
            self.recarregar_lista_async()
            return

        try:
            if sys.platform.startswith("win"):
                vscode = shutil.which("code")
                if vscode:
                    subprocess.Popen([vscode, caminho])
                else:
                    try:
                        os.startfile(caminho, "edit")
                    except OSError:
                        subprocess.Popen(["notepad.exe", caminho])
            elif sys.platform == "darwin":
                subprocess.Popen(["open", "-t", caminho])
            else:
                subprocess.Popen(["xdg-open", caminho])
            self._mostrar_feedback("Após salvar a edição, clique direito no módulo → Publicar no GitHub.", cor=self.t["info_fg"], duracao_ms=5200)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível abrir o arquivo de código:\n{e}")

    def remover_modulo(self, mod: ModuloInfo):
        if not self._exigir_adm("remover módulos"):
            return
        caminho = mod.caminho
        if not os.path.exists(caminho):
            self.recarregar_lista_async()
            return

        confirmado = messagebox.askyesno(
            "Remover Módulo (ADM)",
            f"Deseja remover o módulo '{mod.nome}'?\n\n"
            f"O arquivo '{mod.arquivo}' será excluído localmente de:\n{PASTA_MODULOS}"
            + (f"\n\nTambém será removido do repositório GitHub ({self._github_repo})." if self._sync.pode_publicar() else ""),
            icon="warning",
        )
        if not confirmado:
            return

        try:
            for tid in [t for t in list(self._ordem_abas) if self._abas[t].modulo.caminho == caminho]:
                self.fechar_aba(tid, forcar=True)

            invalidar_cache_modulo(caminho)
            os.remove(caminho)
            if mod.arquivo in self._favoritos:
                self._favoritos.discard(mod.arquivo)
                self._salvar_preferencias()
            if self._sync.pode_publicar():
                admin = self._usuario_ativo
                threading.Thread(
                    target=lambda arq=mod.arquivo: (
                        self._sync.remover_modulo_da_internet(arq, admin),
                        self.root.after(0, lambda: self._verificar_rede_async(silencioso=True)),
                    ),
                    daemon=True,
                ).start()
            self.recarregar_lista_async()
            self._mostrar_feedback(f"🗑️ '{mod.nome}' removido", cor=self.t["text_secondary"])
        except PermissionError:
            self._tratar_erro_permissao(f"remover '{mod.arquivo}'")
        except Exception as e:
            messagebox.showerror("Erro ao remover", f"Não foi possível excluir o arquivo:\n{e}")

    def _importar_lista_arquivos(self, caminhos):
        if not self._exigir_adm("importar ou atualizar módulos"):
            return
        try:
            os.makedirs(PASTA_MODULOS, exist_ok=True)
            copiados_caminhos: list[str] = []
            for origem in caminhos:
                if not os.path.isfile(origem) or not origem.lower().endswith(".py"):
                    continue
                destino = os.path.join(PASTA_MODULOS, os.path.basename(origem))
                if os.path.abspath(origem) == os.path.abspath(destino):
                    copiados_caminhos.append(destino)
                    continue
                if os.path.exists(destino):
                    if not messagebox.askyesno(
                        "Substituir / Atualizar Módulo?",
                        f"O módulo '{os.path.basename(origem)}' já existe.\nDeseja atualizar e publicar a nova versão no GitHub?",
                    ):
                        continue
                shutil.copy2(origem, destino)
                invalidar_cache_modulo(destino)
                copiados_caminhos.append(destino)

            self.recarregar_lista_async()
            if copiados_caminhos:
                self._mostrar_feedback(f"✓ {len(copiados_caminhos)} módulo(s) salvo(s) localmente")
                self._publicar_caminhos_no_github_async(copiados_caminhos, aviso_sem_config=True)
        except PermissionError:
            self._tratar_erro_permissao("importar módulos")
        except Exception as e:
            messagebox.showerror("Erro ao importar", f"Não foi possível copiar os arquivos:\n{e}")

    def importar_codigo_py(self):
        if not self._exigir_adm("importar ou atualizar módulos"):
            return
        caminhos = filedialog.askopenfilenames(
            title="Selecione um ou mais arquivos Python (.py) para instalar/publicar",
            filetypes=[("Arquivos Python", "*.py")],
        )
        if caminhos:
            self._importar_lista_arquivos(caminhos)

    def _ao_soltar_arquivos_externos(self, event):
        if not self._exigir_adm("importar módulos arrastando arquivos"):
            return
        caminhos = [(g1 or g2) for g1, g2 in RE_DND_FILES.findall(event.data.strip()) if (g1 or g2).lower().endswith(".py")]
        if caminhos:
            self._importar_lista_arquivos(caminhos)
        else:
            self._mostrar_feedback("⚠️ Apenas arquivos .py podem ser importados", cor=self.t["warn_fg"])

    def criar_arquivo_modelo(self):
        if not self._exigir_adm("criar um novo módulo"):
            return
        try:
            os.makedirs(PASTA_MODULOS, exist_ok=True)
        except PermissionError:
            self._tratar_erro_permissao("criar a pasta MODULOS")
            return

        caminho = filedialog.asksaveasfilename(
            title="Criar novo arquivo de módulo",
            initialdir=PASTA_MODULOS,
            initialfile="novo_modulo.py",
            defaultextension=".py",
            filetypes=[("Arquivo Python", "*.py")],
        )
        if not caminho:
            return
        try:
            with open(caminho, "w", encoding="utf-8") as f:
                f.write(TEMPLATE_NOVO_MODULO)
            invalidar_cache_modulo(caminho)
            self.recarregar_lista_async()
            self._mostrar_feedback(f"✓ Modelo '{os.path.basename(caminho)}' criado")
            self._publicar_caminhos_no_github_async([caminho], aviso_sem_config=False)
        except PermissionError:
            self._tratar_erro_permissao("salvar o arquivo modelo")
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível salvar o modelo:\n{e}")

    def abrir_pasta_modulos(self):
        try:
            os.makedirs(PASTA_MODULOS, exist_ok=True)
        except PermissionError:
            self._tratar_erro_permissao("criar a pasta MODULOS")
            return

        try:
            if sys.platform.startswith("win"):
                os.startfile(PASTA_MODULOS)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", PASTA_MODULOS])
            else:
                subprocess.Popen(["xdg-open", PASTA_MODULOS])
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível abrir a pasta:\n{e}")


def main():
    multiprocessing.freeze_support()

    if len(sys.argv) >= 3 and sys.argv[1] == "--rodar":
        executar_arquivo_em_processo_isolado(sys.argv[2])
        return

    try:
        root = criar_janela_raiz()
        CentralFerramentasApp(root)
        root.mainloop()
    except Exception:
        erro = traceback.format_exc()
        try:
            temp_root = tk.Tk()
            temp_root.withdraw()
            messagebox.showerror("Erro ao iniciar a Central", erro)
        except Exception:
            print(erro)


if __name__ == "__main__":
    main()
# ======================== FIM DA PARTE 3 DE 3 ========================