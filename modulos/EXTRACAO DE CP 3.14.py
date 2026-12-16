from collections import Counter
from contextlib import suppress
import datetime
import json
import os
import re
import shutil
import subprocess
import tempfile
import threading
import tkinter as tk
import traceback
import unicodedata
from tkinter import filedialog, messagebox, ttk

import openpyxl
from openpyxl.utils import get_column_letter

try:
    import docx
except ImportError:
    docx = None

try:
    import pypdf
except ImportError:
    pypdf = None

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    import pandas as pd
except ImportError:
    pd = None


# ==============================================================================
# METADADOS PARA A CENTRAL MODULAR
# ==============================================================================

MODULO_INFO = {
    "nome": "Extração de CP",
    "descricao": "Leitura de documentos (Excel, Word, PDF), cálculo de estacas e amostragem (Projetos 818, 889, 804, 915 e 866), impressão direta e exportação em XLSX/PDF.",
    "cor": "#15803D",
    "ordem": 2,
}


# ==============================================================================
# CONFIGURAÇÕES E PERSISTÊNCIA DA PLANILHA MODELO
# ==============================================================================

ARQUIVO_CONFIG_NOME = "extracao_cp_modelo_config.json"
ARQUIVO_MODELO_SALVO_NOME = "extracao_cp_modelo_ficha_salvo.xlsx"


def _obter_pasta_config() -> str:
    """Retorna uma pasta gravável para salvar a configuração e a cópia da planilha modelo."""
    candidatos = []
    try:
        candidatos.append(os.path.dirname(os.path.abspath(__file__)))
    except NameError:
        pass
    candidatos.append(os.path.join(os.path.expanduser("~"), ".extracao_cp_config"))

    for pasta in candidatos:
        try:
            os.makedirs(pasta, exist_ok=True)
            teste = os.path.join(pasta, ".teste_gravacao_cp")
            with open(teste, "w", encoding="utf-8") as f:
                f.write("ok")
            os.remove(teste)
            return pasta
        except OSError:
            continue
    return tempfile.gettempdir()


def salvar_modelo_config(caminho_xlsx: str):
    """Salva o caminho da planilha modelo e mantém uma cópia local para recarga automática."""
    caminho_abs = os.path.abspath(caminho_xlsx)
    nome_original = os.path.basename(caminho_abs)
    pasta_cfg = _obter_pasta_config()
    caminho_cfg = os.path.join(pasta_cfg, ARQUIVO_CONFIG_NOME)
    caminho_backup = os.path.join(pasta_cfg, ARQUIVO_MODELO_SALVO_NOME)

    with suppress(OSError):
        if os.path.isfile(caminho_abs) and os.path.abspath(caminho_backup) != caminho_abs:
            shutil.copy2(caminho_abs, caminho_backup)

    dados = {
        "caminho_modelo": caminho_abs,
        "nome_original": nome_original,
        "backup_local": caminho_backup if os.path.isfile(caminho_backup) else "",
        "atualizado_em": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    with suppress(OSError):
        with open(caminho_cfg, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, indent=2)


def carregar_modelo_config():
    """Carrega automaticamente a planilha modelo salva anteriormente.
    Retorna (caminho_arquivo, nome_exibicao) ou ('', '') se não houver modelo salvo."""
    pasta_cfg = _obter_pasta_config()
    caminho_cfg = os.path.join(pasta_cfg, ARQUIVO_CONFIG_NOME)
    caminho_backup_padrao = os.path.join(pasta_cfg, ARQUIVO_MODELO_SALVO_NOME)

    if os.path.isfile(caminho_cfg):
        with suppress(Exception):
            with open(caminho_cfg, "r", encoding="utf-8") as f:
                dados = json.load(f)
            caminho_orig = str(dados.get("caminho_modelo") or "").strip()
            nome_orig = str(dados.get("nome_original") or "").strip()
            backup_salvo = str(dados.get("backup_local") or caminho_backup_padrao).strip()

            if caminho_orig and os.path.isfile(caminho_orig):
                return caminho_orig, (nome_orig or os.path.basename(caminho_orig))
            if backup_salvo and os.path.isfile(backup_salvo):
                exib = f"{nome_orig} (cópia salva)" if nome_orig else os.path.basename(backup_salvo)
                return backup_salvo, exib

    if os.path.isfile(caminho_backup_padrao):
        return caminho_backup_padrao, "Modelo salvo"

    return "", ""


def limpar_modelo_config():
    """Remove a configuração e a cópia local da planilha modelo salva."""
    pasta_cfg = _obter_pasta_config()
    for nome in (ARQUIVO_CONFIG_NOME, ARQUIVO_MODELO_SALVO_NOME):
        alvo = os.path.join(pasta_cfg, nome)
        if os.path.isfile(alvo):
            with suppress(OSError):
                os.remove(alvo)


# ==============================================================================
# CONFIGURAÇÕES, TEMA DARK DASHBOARD E REGEX PRÉ-COMPILADOS
# ==============================================================================

PROJETOS_DISPONIVEIS = (
    "818 GAP",
    "889 EGL+RAP",
    "804 EGL",
    "915 GAP+RAP",
    "866 BASE NEGRA",
)

MAPA_NOMES_PROJ = {
    "818": "818 GAP",
    "889": "889 EGL+RAP",
    "804": "804 EGL",
    "915": "915 GAP+RAP",
    "866": "866 BASE NEGRA",
}

DESCRICOES_PROJETOS = {
    "818 GAP": "Subtrechos exatos de 100 m separados por faixa (1 ficha por faixa, furo a 30 m).",
    "915 GAP+RAP": "Subtrechos exatos de 100 m separados por faixa (1 ficha por faixa, furo a 30 m).",
    "889 EGL+RAP": "1 ensaio por placa; agrupa pares de 10 cm no mesmo furo. Alinha com 866.",
    "804 EGL": "1 ensaio por placa; agrupa pares de 10 cm no mesmo furo. Alinha com 866.",
    "866 BASE NEGRA": "Por caminhões (1→2 | 2–5→5 | >5→1/cam.), sem estacas repetidas. Alinha c/ 889/804.",
}

TEMA = {
    "bg": "#0F172A",
    "bg_status": "#0B1120",
    "sidebar": "#141D2F",
    "sidebar_ativo": "#22304A",
    "card": "#182235",
    "card_alt": "#1E2B42",
    "campo": "#111A2B",
    "borda": "#26334D",
    "borda_forte": "#334669",
    "header": "#141D2F",
    "header_btn": "#22304A",
    "texto": "#F1F5F9",
    "texto_sec": "#94A3B8",
    "texto_suave": "#64748B",
    "primaria": "#16A34A",
    "primaria_hover": "#15803D",
    "azul": "#2563EB",
    "azul_claro": "#3B82F6",
    "vermelho": "#DC2626",
    "vermelho_bg": "#3A1B24",
    "vermelho_fg": "#FCA5A5",
    "verde_bg": "#123127",
    "verde_fg": "#4ADE80",
    "verde_borda": "#166534",
    "ambar_bg": "#352613",
    "ambar_fg": "#FBBF24",
    "azul_bg": "#172A4D",
    "azul_fg": "#60A5FA",
    "cinza_btn": "#24324A",
    "zebra": "#151F33",
    "selecao": "#1D4ED8",
    "ciano": "#0D9488",
    "ciano_bg": "#113338",
    "ciano_fg": "#2DD4BF",
}

LINHAS_POR_QUADRO = 21
SENTIDOS_VALIDOS = ("LESTE", "OESTE", "NORTE", "SUL", "AMBOS")
TOLERANCIA_ALINHAMENTO_M = 70

MAPA_PLACA = str.maketrans({
    "Α": "A", "Β": "B", "Ε": "E", "Ζ": "Z", "Η": "H",
    "Ι": "I", "Κ": "K", "Μ": "M", "Ν": "N", "Ο": "O",
    "Ρ": "P", "Τ": "T", "Υ": "Y", "Χ": "X",
})

RE_DATA = re.compile(r"(\d{2}/\d{2}/\d{4})")
RE_PREFIXO_KM = re.compile(r"^(?:KM|Km|km|ESTACA|Estaca|estaca)\.?\s*")
RE_NUM_DECIMAL = re.compile(r"\d+(?:\.\d+)?")
RE_PROJ_MARCADO_ANTES = re.compile(
    r"[\(\[]\s*[xX]\s*[\)\]]\s*(?:PROJETO|PROJ\.?)?\s*(818|889|804|915|866)\b",
    re.I,
)
RE_PROJ_MARCADO_DEPOIS = re.compile(
    r"\b(818|889|804|915|866)\b(?:\s*[:\-–—/]?\s*(?:EGL(?:\s*\+?\s*RAP)?|GAP(?:\s*\+?\s*RAP)?|BASE\s*NEGRA))?\s*[\(\[]\s*[xX]\s*[\)\]]",
    re.I,
)
RE_QUALQUER_CHECKBOX = re.compile(r"[\(\[]\s*[xX]?\s*[\)\]]")
RE_CHECKBOX_GERAL = re.compile(r"([\(\[])\s*[xX]?\s*([\)\]])")
RE_PALAVRAS_ALFANUM = re.compile(r"[A-Z0-9]+")
RE_PROJ_CHECKBOX_VAZIO = re.compile(
    r"(?:[\(\[]\s*[\)\]]\s*(?:PROJETO|PROJ\.?)?\s*(?:818|889|804|915|866)\b"
    r"|\b(?:818|889|804|915|866)\b\s*[\(\[]\s*[\)\]])",
    re.I,
)
RE_PROJ_ROTULO = re.compile(
    r"(?:(?:PROJETO|PROJ\.?|C[ÓO]D(?:IGO)?\.?|OBRA|CONTRATO)\s*(?:N[º°\.]?\s*)?[:\-–—]?\s*(?:(?:EGL|GAP|BASE\s*NEGRA)(?:\s*\+?\s*RAP)?\s*[:\-–—/]?\s*)?(818|889|804|915|866)\b"
    r"|\b(?:EGL(?:\s*\+?\s*RAP)?|GAP(?:\s*\+?\s*RAP)?|BASE\s*NEGRA)\s*[:\-–—/]?\s*(818|889|804|915|866)\b"
    r"|\b(818|889|804|915|866)\s*[:\-–—/]?\s*(?:EGL|GAP|BASE\s*NEGRA)\b)",
    re.I,
)
RE_PROJ_INICIO = re.compile(r"^\s*(818|889|804|915|866)(?=\s|[_\-–—/]|$)")
RE_PROJ_PROD_PREFIXO = re.compile(r"(?:^|[\s\|;])(818|889|804|915|866)\s*[_\-–—]\s*v\d", re.I)
RE_PROJ_COD = re.compile(r"(?<![\+\d,\.])(818|889|804|915|866)(?![\+\d]|,[0-9]|\.[1-9]|\.[0-9]{2})")
RE_PROJ_GAP_RAP = re.compile(r"GAP\s*\+?\s*RAP|GAP.*?\bRAP\b")
RE_PROJ_EGL_RAP = re.compile(r"EGL\s*\+?\s*RAP|EGL.*?\bRAP\b")
RE_PROJ_GAP = re.compile(r"\bGAP(?:[\s_]+GRADED)?\b")
RE_PROJ_EGL = re.compile(r"\bEGL(?:\d|\b)")
RE_PLACA_EXATA = re.compile(r"^[A-Z]{3}[\-\s]?[0-9A-Z][A-Z0-9]\d{2}$", re.I)
RE_PLACA_INLINE = re.compile(r"\b([A-Z]{3}[\-\s]?[0-9A-Z][A-Z0-9]\d{2})\b")
RE_PLACA_HDR = re.compile(r"PLACA\s*(?:DO\s*CAMINH[ÃA]O)?")
RE_KM_INLINE = re.compile(
    r"(?:KM|Km|km|ESTACA|Estaca)?\.?\s*(\d{1,3}(?:\s*\+\s*\d{1,3}(?:[,.]\d+)?|[,.]\d{1,3}))",
    re.I,
)
RE_ESP_FULL = re.compile(r"(\d+(?:\.\d+)?)\s*(?:cm|mm)?")
RE_ESP_UNID = re.compile(r"(?<![\+\d])(\d+(?:\.\d+)?)\s*(?:cm|mm)\b")
RE_UNID_CM_MM = re.compile(r"\b(?:cm|mm)\b", re.I)
RE_ESP_HDR = re.compile(r"ESP\.?(?:\s*\(CM\))?")
RE_ESP_HDR_XL = re.compile(r"ESP\.?(?:\s*\(?(?:CM|MM)\)?)?")
RE_ESP_HDR_XL2 = re.compile(r"\bESP\.?\s*(?:DE\s*)?(?:PROJETO|CAMADA|CM|MM)\b")
RE_KM_HDR_XL = re.compile(
    r"(?:KMINICIAL|KMFINAL|KM[_\s\-]?(?:INICIAL|FINAL|INI\.?|FIM|IN[ÍI]CIO|T[ÉE]RMINO)|\b(?:KM|INICIAL|FINAL|IN[ÍI]CIO|T[ÉE]RMINO|INI\.?|FIM|EST\.?)\b)",
    re.I,
)
RE_PROJ_HDR_XL = re.compile(
    r"\b(?:PROJETO|PROJ\.?|PRODUTO|TRA[ÇC]O|MISTURA|CBUQ|CAMADA|TIPO\s*(?:DE\s*)?(?:MASSA|MISTURA|CBUQ|CAMADA|CAP))\b",
    re.I,
)
RE_PROJ_HDR_PRIO = re.compile(r"\b(?:PROJETO|PROJ\.?|PRODUTO|TRA[ÇC]O|MISTURA)\b", re.I)
RE_PROJ_HDR_BLOQUEIO = re.compile(r"\b(?:TEMP|TON|PESO|CARGA|ESPESSURA|ESP\.?|LARGURA|NOTA|TICKET|KM)\b", re.I)
RE_ESP_TEXTO = (
    re.compile(r"(?:ESPESSURA|ESP\.?)\s*(?:DE\s*)?(?:PROJETO|PROJ\.?|MÉDIA|MEDIA|CAMADA)?\s*[:=\-]?\s*(\d+(?:[,.]\d+)?\s*(?:cm|mm)?)", re.I),
    re.compile(r"(?:CAMADA|CBUQ|GAP\s*GRADED|BASE\s*NEGRA|EGL|GAP)\s*(?:DE\s*)?(\d+(?:[,.]\d+)?)\s*(?:cm|mm)\b", re.I),
    re.compile(r"(?<![\+\d])(\d+(?:[,.]\d+)?)\s*(?:cm|mm)\b", re.I),
)
RE_FS = re.compile(r"\b(?:F\.?\s*S\.?|(?:FAIXA|FX\.?|F\.?)\s*(?:DE\s*)?SEG\.?)\b")
RE_CABINE_NUM = re.compile(
    r"\b(?:CABINE\s*(?:N[º°\.]?\s*)?[:\-]?\s*0*(\d{1,3})|(?:CAB\.?|AVI)\s*(?:N[º°\.]?\s*)?[:\-]?\s*0*(\d{1,2}))(?![\dA-Za-z])",
    re.I,
)
RE_CABINE_SOLTA = re.compile(r"\b(?:CABINE|AVI)\b", re.I)
RE_CABINE_CELL_SOLTA = re.compile(r"^\s*(?:CABINE|CAB\.?|AVI)\s*$", re.I)
RE_CABINE_HDR = re.compile(r"\b(?:CABINE|CAB\.?|AVI)\b", re.I)
RE_FAIXA_NUM = re.compile(r"(?:FAIXA|FX\.?)?\s*[:\-]?\s*0*(\d+)\b")
RE_FAIXA_TXT = re.compile(r"(?:FAIXA|FX\.?)\s*[:\-]?\s*0*(\d+)\b")
RE_FAIXA_WORD = re.compile(r"\bFAIXA\b")
RE_TOKENS_SPLIT = re.compile(r"[\s\|\t\;\,\/\(\)]+")
RE_CHECKBOX_VAZIO = re.compile(r"\(\s*[xX]?\s*\)")
RE_NON_DIGIT = re.compile(r"\D")
RE_ESPACOS_MULTIPLOS = re.compile(r"\s+")
RE_ARQUIVO_INVALIDO = re.compile(r'[\\/:*?"<>|]+')

_EQUIPE_KW = (
    r"(?:EQUIPE(?:\s+DE\s+(?:APLICA[ÇC][ÃA]O|PAVIMENTA[ÇC][ÃA]O|OBRA|PRODU[ÇC][ÃA]O|CAMPO|SERVI[ÇC]O|MASSA|FRENTE))?"
    r"|ENCARREGADO(?:\s+DE\s+(?:OBRA|CAMPO|PAVIMENTA[ÇC][ÃA]O|EQUIPE|TURMA|FRENTE))?"
    r"|FRENTE(?:\s+DE\s+(?:SERVI[ÇC]O|OBRA|TRABALHO|APLICA[ÇC][ÃA]O))?"
    r"|TURMA(?:\s+DE\s+(?:SERVI[ÇC]O|OBRA|APLICA[ÇC][ÃA]O))?)"
)
RE_EQUIPE_PREFIXO = re.compile(rf"\b{_EQUIPE_KW}\b", re.I)
RE_EQUIPE_ROTULO_EXATO = re.compile(rf"^\s*{_EQUIPE_KW}\s*[:=\-–—/]?\s*$", re.I)
RE_EQUIPE_INLINE = re.compile(rf"\b{_EQUIPE_KW}\s*(?:[:=\-–—]\s*|\s+)([^\n\|;]+)", re.I)
RE_EQUIPE_PARADA = re.compile(
    r"\b(?:DATA|PROJETO|PROJ\.?|PISTA|SENTIDO|FAIXA|CABINE|ESTACA|KM|ESPESSURA|ESP\.?|"
    r"PLACA|RODOVIA|TRECHO|OBRA|CONTRATO|LOTE|USINA|MASSA|TEMP(?:ERATURA)?|HORA|"
    r"TURNO|TON(?:ELADAS)?|QTD|QNTD|OBS(?:ERVA[ÇC][ÕO]ES)?|ASSINATURA|FISCALIZA[ÇC][ÃA]O|"
    r"LABORAT[ÓO]RIO|CONCESSION[ÁA]RIA|PREENCHIDO|ENCARREGADO|EQUIPE|FRENTE|TURMA)\b\s*[:=\-–—/]?",
    re.I,
)
RE_EQUIPE_ARQUIVO = re.compile(
    r"(?:^|[\s\-–—_\(\)\[\]])(?:EQUIPE|ENCARREGADO|FRENTE|TURMA)\s*[:=\-–—_]?\s*"
    r"([A-Za-zÀ-ÿ0-9][A-Za-zÀ-ÿ0-9\s\.]{0,35}?)"
    r"(?=\s*(?:[\-–—_\(\)\[\]]|\d{2}[\.\-_]\d{2}|PROJETO|PROJ|818|889|804|915|866|$))",
    re.I,
)
RE_HORA_SIMPLES = re.compile(r"^\d{1,2}:\d{2}(?::\d{2})?$")
RE_PREFIXO_EQUIPE_INICIO = re.compile(r"^EQUIPE\s+", re.I)

STOPWORDS_ENCARREGADO = {
    "EQUIPE", "ENCARREGADO", "FRENTE", "TURMA",
    "DE", "DA", "DO", "DOS", "DAS", "E", "X",
}

TERMOS_INVALIDOS_EQUIPE = {
    "", "NAN", "NONE", "NAT", "-", "--", "N/A", "S/N",
    "EQUIPE", "ENCARREGADO", "FRENTE", "TURMA", "EQUIPAMENTO",
    "DATA", "PROJETO", "PROJ", "PRODUTO", "PISTA", "SENTIDO", "LADO", "FAIXA",
    "CABINE", "ESTACA", "KM", "ESPESSURA", "ESP", "PLACA", "RODOVIA",
    "TRECHO", "OBRA", "CONTRATO", "LOTE", "USINA", "HORA", "CLIMA",
    "TURNO", "OBS", "OBSERVACAO", "OBSERVACOES", "OBSERVAÇÃO", "OBSERVAÇÕES",
    "TOTAL", "LESTE", "OESTE", "NORTE", "SUL", "AMBOS", "FS", "ACOST", "ACOST.",
    "ASSINATURA", "LABORATORIO", "LABORATÓRIO", "FISCALIZACAO", "FISCALIZAÇÃO",
    "CONCESSIONARIA", "CONCESSIONÁRIA", "OPERADOR", "FORNECEDOR", "CLIENTE",
    "CAMADA", "SERVICO", "SERVIÇO", "POSICAO", "POSIÇÃO", "ROMANEIO",
    "ACABADORA", "ROLO", "PRODUCAO", "PRODUÇÃO",
}

TERMOS_IGNORAR_KM = (
    "TEMP", "CARGA", "TON", "MASSA", "QNTD", "QTD",
    "ITEM", "NOTA", "TICKET", "HORA", "LARGURA",
    "PROJETO", "PROJ", "PRODUTO", "COD", "CÓD", "EXTENS",
    "COMPR", "ÁREA", "AREA", "PESO", "NF", "SEQUEN", "SEQ", "VIAGEM",
    "HOD", "HORIM", "HORÍM", "ROMANEIO", "DENSID", "VOLUME",
    "PERDA", "DESPERD", "UNIDADE", "PROTOCOLO", "EQUIPAMENTO",
    "CLIMA", "OPERADOR", "FORNECEDOR", "CLIENTE", "POSTADO",
    "LIBERA", "LOCALIZA", "REFER", "PREFIXO", "CHEGADA", "ROLAGEM",
    "SERVICO", "SERVIÇO", "POSICAO", "POSIÇÃO", "OBSERVA", "TIPO", "PRODU",
)


# ==============================================================================
# UTILITÁRIOS DE INTERFACE (DARK DASHBOARD) E CONVERSÃO
# ==============================================================================

def configurar_estilos_cp(root=None):
    """Configura estilos escuros dedicados para o módulo Extração de CP."""
    style = ttk.Style()
    with suppress(Exception):
        style.theme_use("clam")

    if root is not None:
        with suppress(Exception):
            root.option_add("*TCombobox*Listbox.background", TEMA["card"])
            root.option_add("*TCombobox*Listbox.foreground", TEMA["texto"])
            root.option_add("*TCombobox*Listbox.selectBackground", TEMA["azul"])
            root.option_add("*TCombobox*Listbox.selectForeground", "#FFFFFF")

    style.configure(
        "CP.Treeview",
        background=TEMA["campo"],
        fieldbackground=TEMA["campo"],
        foreground=TEMA["texto"],
        rowheight=24,
        font=("Segoe UI", 9),
        borderwidth=0,
        relief="flat",
    )
    style.configure(
        "CP.Treeview.Heading",
        background=TEMA["card_alt"],
        foreground=TEMA["texto_sec"],
        font=("Segoe UI", 8, "bold"),
        relief="flat",
        borderwidth=0,
        padding=(5, 4),
    )
    style.map(
        "CP.Treeview.Heading",
        background=[("active", TEMA["sidebar_ativo"])],
        foreground=[("active", TEMA["texto"])],
    )
    style.map(
        "CP.Treeview",
        background=[("selected", TEMA["selecao"])],
        foreground=[("selected", "#FFFFFF")],
    )

    style.configure(
        "CP.Fichas.Treeview",
        background=TEMA["campo"],
        fieldbackground=TEMA["campo"],
        foreground=TEMA["texto"],
        rowheight=28,
        font=("Segoe UI", 10),
        borderwidth=0,
        relief="flat",
    )
    style.configure(
        "CP.Fichas.Treeview.Heading",
        background=TEMA["card_alt"],
        foreground=TEMA["texto_sec"],
        font=("Segoe UI", 9, "bold"),
        relief="flat",
        borderwidth=0,
        padding=(6, 5),
    )
    style.map(
        "CP.Fichas.Treeview.Heading",
        background=[("active", TEMA["sidebar_ativo"])],
        foreground=[("active", TEMA["texto"])],
    )
    style.map(
        "CP.Fichas.Treeview",
        background=[("selected", TEMA["selecao"])],
        foreground=[("selected", "#FFFFFF")],
    )

    style.configure(
        "CP.TCombobox",
        fieldbackground=TEMA["campo"],
        background=TEMA["card_alt"],
        foreground=TEMA["texto"],
        arrowcolor=TEMA["texto_sec"],
        bordercolor=TEMA["borda"],
        lightcolor=TEMA["borda"],
        darkcolor=TEMA["borda"],
        padding=(6, 5),
        font=("Segoe UI", 9),
    )
    style.map(
        "CP.TCombobox",
        fieldbackground=[("readonly", TEMA["campo"]), ("focus", TEMA["campo"])],
        foreground=[("readonly", TEMA["texto"]), ("focus", TEMA["texto"])],
        selectbackground=[("readonly", TEMA["campo"])],
        selectforeground=[("readonly", TEMA["texto"])],
        bordercolor=[("focus", TEMA["azul_claro"])],
    )

    style.configure(
        "CP.TEntry",
        fieldbackground=TEMA["campo"],
        foreground=TEMA["texto"],
        insertcolor=TEMA["texto"],
        bordercolor=TEMA["borda"],
        lightcolor=TEMA["borda"],
        darkcolor=TEMA["borda"],
        padding=(6, 5),
        font=("Segoe UI", 9),
    )
    style.map("CP.TEntry", bordercolor=[("focus", TEMA["azul_claro"])])

    style.configure(
        "CP.Small.TEntry",
        fieldbackground=TEMA["campo"],
        foreground=TEMA["texto"],
        insertcolor=TEMA["texto"],
        bordercolor=TEMA["borda"],
        lightcolor=TEMA["borda"],
        darkcolor=TEMA["borda"],
        padding=(6, 5),
        font=("Segoe UI", 10),
    )
    style.map(
        "CP.Small.TEntry",
        bordercolor=[("focus", TEMA["azul_claro"])],
        fieldbackground=[("disabled", TEMA["card"])],
        foreground=[("disabled", TEMA["texto_suave"])],
    )

    style.configure(
        "CP.Small.TCombobox",
        fieldbackground=TEMA["campo"],
        background=TEMA["card_alt"],
        foreground=TEMA["texto"],
        arrowcolor=TEMA["texto_sec"],
        bordercolor=TEMA["borda"],
        lightcolor=TEMA["borda"],
        darkcolor=TEMA["borda"],
        padding=(6, 5),
        font=("Segoe UI", 10),
    )
    style.map(
        "CP.Small.TCombobox",
        fieldbackground=[("readonly", TEMA["campo"]), ("focus", TEMA["campo"]), ("disabled", TEMA["card"])],
        foreground=[("readonly", TEMA["texto"]), ("focus", TEMA["texto"]), ("disabled", TEMA["texto_suave"])],
        selectbackground=[("readonly", TEMA["campo"])],
        selectforeground=[("readonly", TEMA["texto"])],
        bordercolor=[("focus", TEMA["azul_claro"])],
    )

    style.configure(
        "CP.Vertical.TScrollbar",
        background=TEMA["cinza_btn"],
        troughcolor=TEMA["campo"],
        arrowcolor=TEMA["texto_sec"],
        bordercolor=TEMA["campo"],
        relief="flat",
    )
    style.map("CP.Vertical.TScrollbar", background=[("active", TEMA["borda_forte"])])

    style.configure(
        "CP.Horizontal.TScrollbar",
        background=TEMA["cinza_btn"],
        troughcolor=TEMA["campo"],
        arrowcolor=TEMA["texto_sec"],
        bordercolor=TEMA["campo"],
        relief="flat",
    )
    style.map("CP.Horizontal.TScrollbar", background=[("active", TEMA["borda_forte"])])

    style.configure(
        "CP.Horizontal.TProgressbar",
        background=TEMA["azul_claro"],
        troughcolor=TEMA["campo"],
        bordercolor=TEMA["borda"],
        lightcolor=TEMA["azul_claro"],
        darkcolor=TEMA["azul"],
    )


def criar_botao(
    parent,
    texto,
    comando,
    bg=None,
    fg=None,
    padx=12,
    pady=6,
    font_size=9,
    bold=True,
    borda=None,
):
    """Cria botão plano estilizado para o tema escuro."""
    bg_final = bg if bg is not None else TEMA["cinza_btn"]
    fg_final = fg if fg is not None else TEMA["texto"]
    peso = "bold" if bold else "normal"
    kw = {}
    if borda:
        kw["highlightbackground"] = borda
        kw["highlightthickness"] = 1
    return tk.Button(
        parent,
        text=texto,
        command=comando,
        bg=bg_final,
        fg=fg_final,
        activebackground=bg_final,
        activeforeground=fg_final,
        font=("Segoe UI", font_size, peso),
        relief="flat",
        bd=0,
        padx=padx,
        pady=pady,
        cursor="hand2",
        **kw,
    )


def criar_card(parent, padx=14, pady=12, bg=None, borda=None):
    """Cria um painel escuro com borda sutil e cantos retos."""
    cor_bg = bg if bg is not None else TEMA["card"]
    cor_borda = borda if borda is not None else TEMA["borda"]
    externo = tk.Frame(parent, bg=cor_bg, highlightbackground=cor_borda, highlightthickness=1)
    interno = tk.Frame(externo, bg=cor_bg, padx=padx, pady=pady)
    interno.pack(fill="both", expand=True)
    return externo, interno


def criar_cabecalho_modulo(parent, titulo: str, subtitulo: str = "", voltar_menu_callback=None, ajuda_callback=None):
    """Cria a barra superior escura com linha divisória inferior."""
    wrapper = tk.Frame(parent, bg=TEMA["borda"])
    wrapper.pack(side="top", fill="x")

    header = tk.Frame(wrapper, bg=TEMA["header"], height=54)
    header.pack(fill="x", pady=(0, 1))
    header.pack_propagate(False)

    if voltar_menu_callback:
        criar_botao(
            header,
            "← Menu Principal",
            voltar_menu_callback,
            bg=TEMA["header_btn"],
            fg=TEMA["texto"],
            padx=12,
            pady=6,
            font_size=8,
        ).pack(side="left", padx=(14, 6), pady=11)

    centro = tk.Frame(header, bg=TEMA["header"])
    centro.pack(side="left", padx=14, pady=6)
    tk.Label(
        centro,
        text=titulo,
        bg=TEMA["header"],
        fg=TEMA["texto"],
        font=("Segoe UI", 11, "bold"),
        anchor="w",
    ).pack(anchor="w")
    if subtitulo:
        tk.Label(
            centro,
            text=subtitulo,
            bg=TEMA["header"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8),
            anchor="w",
        ).pack(anchor="w")

    if ajuda_callback:
        criar_botao(
            header,
            "? Critérios",
            ajuda_callback,
            bg=TEMA["header_btn"],
            fg=TEMA["texto"],
            padx=12,
            pady=6,
            font_size=8,
        ).pack(side="right", padx=14, pady=11)

    return header


def criar_modal_progresso(parent, titulo: str, mensagem: str, largura: int = 380) -> tk.Toplevel:
    """Cria uma janela modal de progresso no tema escuro."""
    modal = tk.Toplevel(parent)
    modal.title(titulo)
    modal.geometry(f"{largura}x135")
    modal.configure(bg=TEMA["card"])
    modal.resizable(False, False)
    modal.grab_set()

    tk.Label(
        modal,
        text=mensagem,
        bg=TEMA["card"],
        fg=TEMA["texto"],
        font=("Segoe UI", 9, "bold"),
        pady=20,
    ).pack()
    prog_bar = ttk.Progressbar(
        modal,
        mode="indeterminate",
        length=largura - 65,
        style="CP.Horizontal.TProgressbar",
    )
    prog_bar.pack(pady=4)
    prog_bar.start(10)
    return modal


def _eh_nulo(val) -> bool:
    return val is None or val != val


def sanitizar_nome_arquivo(texto: str) -> str:
    """Remove caracteres proibidos para nomes de arquivo no sistema operacional."""
    limpo = RE_ARQUIVO_INVALIDO.sub(" ", str(texto or ""))
    return RE_ESPACOS_MULTIPLOS.sub(" ", limpo).strip(" .-_")


def gerar_nome_arquivo_saida(caminho_doc: str, projeto_tipo: str, equipe: str = "") -> str:
    """Monta o nome padrão do arquivo final (.xlsx), incluindo a equipe identificada quando disponível."""
    base_name = sanitizar_nome_arquivo(os.path.splitext(os.path.basename(caminho_doc))[0]) or "FICHA"
    proj_limpo = sanitizar_nome_arquivo(projeto_tipo) or "818 GAP"
    equipe_limpa = sanitizar_nome_arquivo(equipe).upper()
    equipe_limpa = RE_PREFIXO_EQUIPE_INICIO.sub("", equipe_limpa).strip()

    if equipe_limpa:
        ja_tem_equipe = bool(re.search(rf"\bEQUIPE\s+{re.escape(equipe_limpa)}\b", base_name, re.I))
        if not ja_tem_equipe:
            return f"{base_name} - EQUIPE {equipe_limpa} - PROJETO {proj_limpo} - PREENCHIDO.xlsx"
    return f"{base_name} - PROJETO {proj_limpo} - PREENCHIDO.xlsx"


def formatar_km(metros: int) -> str:
    """Converte metros inteiros para o formato AAA+BBB (ex: 214565 -> '214+565')."""
    km, m = divmod(metros, 1000)
    return f"{km}+{m:03d}"


def parse_km_para_metros(valor_str) -> int:
    """Converte '214+565', '214+565,5', '184,3', '214,565' ou número decimal para metros inteiros."""
    if _eh_nulo(valor_str):
        raise ValueError("KM vazio")
    if isinstance(valor_str, (int, float)):
        val_float = float(valor_str)
        if val_float <= 0:
            raise ValueError("KM não positivo")
        return int(round(val_float * 1000)) if val_float < 1000 else int(round(val_float))

    s = str(valor_str).strip()
    if not s or ":" in s or "/" in s:
        raise ValueError("Não é KM")
    s = RE_PREFIXO_KM.sub("", s).replace(" ", "")

    if "+" in s:
        partes = s.split("+")
        if len(partes) != 2 or not partes[0] or not partes[1]:
            raise ValueError("Formato + inválido")
        km_digits = RE_NON_DIGIT.sub("", partes[0])
        if not km_digits:
            raise ValueError("KM sem dígito")
        m_parte = int(round(float(partes[1].replace(",", "."))))
        return int(km_digits) * 1000 + m_parte

    s_clean = s.replace(",", ".")
    if not RE_NUM_DECIMAL.fullmatch(s_clean):
        raise ValueError(f"Texto não numérico para KM: {valor_str}")
    val_float = float(s_clean)
    if val_float <= 0:
        raise ValueError("KM não positivo")
    return int(round(val_float * 1000)) if val_float < 1000 else int(round(val_float))


def corrigir_placa(placa: str) -> str:
    """Corrige caracteres cirílicos/gregos comuns em OCR ou digitação de placas."""
    return str(placa).upper().strip().translate(MAPA_PLACA).rstrip(".")


def _formatar_placa_token(token: str):
    v_clean = corrigir_placa(token).replace(" ", "")
    if RE_PLACA_EXATA.match(v_clean):
        return f"{v_clean[:3]}-{v_clean[3:]}" if ("-" not in v_clean and len(v_clean) == 7) else v_clean
    return None


def _eh_rotulo_outro_campo(texto: str) -> bool:
    """Retorna True se a célula parecer o rótulo de outro campo de cabeçalho (ex: DATA:, PROJETO:)."""
    s = str(texto or "").strip().upper()
    if not s:
        return False
    s_base = s.rstrip(":-–—/ ").strip()
    if s_base in TERMOS_INVALIDOS_EQUIPE:
        return True
    if RE_EQUIPE_PARADA.match(s) and (":" in s or len(s_base.split()) <= 2):
        return True
    return False


def normalizar_equipe(valor) -> str:
    """Normaliza o nome/identificador da equipe em maiúsculas sem espaços extras, rejeitando falsos positivos."""
    if _eh_nulo(valor) or isinstance(valor, bool):
        return ""
    if isinstance(valor, (datetime.datetime, datetime.date)):
        return ""
    if pd is not None and isinstance(valor, pd.Timestamp):
        return ""
    if isinstance(valor, (int, float)):
        num = float(valor)
        if num.is_integer() and 1 <= int(num) <= 99:
            return str(int(num))
        return ""

    s = str(valor).replace("\r", " ").replace("\n", " ").strip()
    if not s:
        return ""

    s = RE_DATA.split(s)[0]
    s = RE_ESPACOS_MULTIPLOS.sub(" ", s).strip(" :;-–—/|.,\"'()")
    s = s.upper()

    if not s or len(s) > 45:
        return ""
    if s in TERMOS_INVALIDOS_EQUIPE:
        return ""
    if s in MAPA_NOMES_PROJ:
        return ""
    if "+" in s or RE_HORA_SIMPLES.match(s):
        return ""
    if RE_PLACA_EXATA.match(s.replace(" ", "")):
        return ""
    if RE_UNID_CM_MM.search(s) and RE_NUM_DECIMAL.search(s):
        return ""
    if s.isdigit():
        num_i = int(s)
        return s if 1 <= num_i <= 99 else ""
    if RE_NUM_DECIMAL.fullmatch(s.replace(",", ".")):
        return ""

    return s


def detectar_equipe(texto: str) -> str:
    """Identifica automaticamente a equipe a partir de linhas de texto contendo Equipe/Encarregado/Frente/Turma."""
    if not texto:
        return ""

    for linha in str(texto).splitlines():
        linha_limpa = linha.strip()
        if not linha_limpa or not RE_EQUIPE_PREFIXO.search(linha_limpa):
            continue

        for m in RE_EQUIPE_INLINE.finditer(linha_limpa):
            trecho = m.group(1).strip()
            trecho = RE_EQUIPE_PARADA.split(trecho)[0]
            eq = normalizar_equipe(trecho)
            if eq:
                return eq

    return ""


def detectar_equipe_nome_arquivo(nome_arquivo: str) -> str:
    """Fallback para detectar a equipe no nome do arquivo ou aba (ex: '... EQUIPE MEZENGA ...')."""
    if not nome_arquivo:
        return ""
    m = RE_EQUIPE_ARQUIVO.search(str(nome_arquivo))
    if m:
        trecho = RE_EQUIPE_PARADA.split(m.group(1))[0]
        return normalizar_equipe(trecho)
    return detectar_equipe(nome_arquivo)


def _detectar_projeto_checkbox(texto: str):
    """Identifica projeto marcado em checkbox '( X ) 804' ou '804 ( X )' respeitando a orientação da linha."""
    for linha in texto.splitlines():
        if not RE_QUALQUER_CHECKBOX.search(linha):
            continue
        m_chk = RE_QUALQUER_CHECKBOX.search(linha)
        m_cod = RE_PROJ_COD.search(linha)
        if not m_chk or not m_cod:
            continue
        if m_chk.start() < m_cod.start():
            m = RE_PROJ_MARCADO_ANTES.search(linha)
            if m:
                return m.group(1)
            m = RE_PROJ_MARCADO_DEPOIS.search(linha)
            if m:
                return m.group(1)
        else:
            m = RE_PROJ_MARCADO_DEPOIS.search(linha)
            if m:
                return m.group(1)
            m = RE_PROJ_MARCADO_ANTES.search(linha)
            if m:
                return m.group(1)
    return None


def _remover_linhas_checkbox_vazios(texto: str) -> str:
    """Remove linhas de legenda com 2+ checkboxes todos vazios (ex: '818 GAP ( )  889 EGL ( )')
    para evitar falsos positivos na detecção de projeto."""
    linhas_ok = []
    for linha in str(texto).splitlines():
        chks = RE_QUALQUER_CHECKBOX.findall(linha)
        if len(chks) >= 2 and not any("X" in c.upper() for c in chks):
            continue
        linhas_ok.append(linha)
    return "\n".join(linhas_ok)


def detectar_projeto(texto: str):
    """Identifica automaticamente o código do projeto (818, 889, 804, 915 ou 866)."""
    if not texto:
        return None

    proj_chk = _detectar_projeto_checkbox(texto)
    if proj_chk:
        return proj_chk

    texto_filtrado = _remover_linhas_checkbox_vazios(texto)
    if not texto_filtrado.strip():
        return None

    m_ini = RE_PROJ_INICIO.match(texto_filtrado)
    if m_ini:
        return m_ini.group(1)

    m_prod = RE_PROJ_PROD_PREFIXO.search(texto_filtrado)
    if m_prod:
        return m_prod.group(1)

    m_rotulo = RE_PROJ_ROTULO.search(texto_filtrado)
    if m_rotulo:
        return m_rotulo.group(1) or m_rotulo.group(2) or m_rotulo.group(3)

    texto_sem_vazio = RE_PROJ_CHECKBOX_VAZIO.sub(" ", texto_filtrado)
    m_cod = RE_PROJ_COD.search(texto_sem_vazio)
    if m_cod:
        return m_cod.group(1)

    upper = texto_sem_vazio.upper()
    if "BASE NEGRA" in upper or "BASENEGRA" in upper:
        return "866"
    if RE_PROJ_GAP_RAP.search(upper):
        return "915"
    if RE_PROJ_EGL_RAP.search(upper):
        return "889"
    if RE_PROJ_GAP.search(upper):
        return "818"
    if RE_PROJ_EGL.search(upper):
        return "804"
    return None


def detectar_projeto_forte(texto: str):
    """Versão estrita para linhas de dados (sem coluna de projeto dedicada):
    exige checkbox marcado, prefixo de produto (ex: '915_v1.0', '818 - v1.0'), rótulo explícito
    ou nome de mistura (GAP, EGL, BASE NEGRA), evitando confundir números soltos com códigos de projeto."""
    if not texto:
        return None

    proj_chk = _detectar_projeto_checkbox(texto)
    if proj_chk:
        return proj_chk

    texto_filtrado = _remover_linhas_checkbox_vazios(texto)
    if not texto_filtrado.strip():
        return None

    m_prod = RE_PROJ_PROD_PREFIXO.search(texto_filtrado)
    if m_prod:
        return m_prod.group(1)

    m_rotulo = RE_PROJ_ROTULO.search(texto_filtrado)
    if m_rotulo:
        return m_rotulo.group(1) or m_rotulo.group(2) or m_rotulo.group(3)

    upper = RE_PROJ_CHECKBOX_VAZIO.sub(" ", texto_filtrado).upper()
    if "BASE NEGRA" in upper or "BASENEGRA" in upper:
        return "866"
    if RE_PROJ_GAP_RAP.search(upper):
        return "915"
    if RE_PROJ_EGL_RAP.search(upper):
        return "889"
    if RE_PROJ_GAP.search(upper):
        return "818"
    if RE_PROJ_EGL.search(upper):
        return "804"
    return None


def normalizar_espessura(valor_str):
    """Converte texto ou número de espessura para valor numérico em cm ou mantém '"'."""
    if _eh_nulo(valor_str) or isinstance(valor_str, bool):
        return None
    if isinstance(valor_str, (int, float)):
        num = float(valor_str)
        if num <= 0:
            return None
        if num >= 20 and num.is_integer():
            num /= 10.0
        return round(num, 2) if 1.0 <= num <= 25.0 else None

    v = str(valor_str).strip().lower().replace(",", ".")
    if not v or v in ("none", "nan", "nat", "-"):
        return None
    if v in ('"', "”", "“", "''"):
        return '"'
    if "+" in v or ":" in v or "/" in v:
        return None

    m = RE_ESP_FULL.fullmatch(v) or RE_ESP_UNID.search(v)
    if not m:
        return None

    num = float(m.group(1))
    if "mm" in v and num >= 15:
        num /= 10.0
    elif num >= 20 and "." not in m.group(1):
        num /= 10.0

    return round(num, 2) if 1.0 <= num <= 25.0 else None


def extrair_espessura_texto(texto: str):
    """Extrai espessura de cabeçalhos ou linhas de texto evitando falsos positivos com KM/Faixa."""
    if not texto:
        return None
    for padrao in RE_ESP_TEXTO:
        m = padrao.search(texto)
        if m:
            raw_val = m.group(1).strip().lower().replace(",", ".")
            if "+" in raw_val:
                continue
            num_m = RE_NUM_DECIMAL.search(raw_val)
            if not num_m:
                continue
            num_str = num_m.group(0)
            num = float(num_str)
            if "mm" in raw_val and num >= 15:
                num /= 10.0
            elif num >= 20 and "." not in num_str:
                num /= 10.0
            if 1.0 <= num <= 25.0:
                return round(num, 2)
    return None


def _extrair_cabine_match(texto: str):
    """Extrai nomenclatura 'AVI XX' de um texto contendo Cabine/Cab./AVI + número."""
    m = RE_CABINE_NUM.search(texto)
    if not m:
        return None
    num_str = m.group(1) if m.group(1) is not None else m.group(2)
    return f"AVI {int(num_str):02d}"


def normalizar_faixa(valor, padrao: str = "1", eh_cabine: bool = False) -> str:
    """Padroniza a faixa/cabine:
    - Cabine / AVI (ex: 'Cabine 1', 'Cabine 05', 'CAB 3', 'AVI 12') -> 'AVI 01', 'AVI 05', 'AVI 03', 'AVI 12' (ou 'AVI 00')
    - Faixa de Segurança -> 'FS'
    - Acostamento -> 'ACOST.'
    - Faixas numeradas ('FAIXA 01', 'Faixa 02', '01', '1', etc.) -> número sem zero à esquerda ('1', '2'...)
    """
    if _eh_nulo(valor):
        return padrao
    if isinstance(valor, (int, float)):
        num = int(round(float(valor)))
        if eh_cabine:
            return f"AVI {num:02d}" if num >= 0 else "AVI 00"
        return str(num) if num > 0 else padrao

    s = str(valor).strip().upper()
    if not s or s in ("NAN", "NONE", "NAT", "-", "FAIXA", '"', "”", "“", "''"):
        return padrao

    cab_fmt = _extrair_cabine_match(s)
    if cab_fmt is not None:
        return cab_fmt
    if RE_CABINE_CELL_SOLTA.match(s):
        return "AVI 00"

    if "SEGURAN" in s or RE_FS.search(s):
        return "FS"
    if "ACOST" in s:
        return "ACOST."

    m_num = RE_FAIXA_NUM.search(s)
    if m_num:
        num = int(m_num.group(1))
        if eh_cabine:
            return f"AVI {num:02d}"
        return str(num) if num > 0 else padrao

    s_limpo = RE_FAIXA_WORD.sub("", s).strip(" :-.")
    return s_limpo if s_limpo else padrao


def detectar_faixa(texto: str, faixa_padrao: str = "1") -> str:
    """Identifica Cabine ('AVI XX'), Faixa de Segurança ('FS'), Acostamento ('ACOST.') ou Faixa numerada ('1', '2'...)."""
    upper = str(texto or "").upper()
    sem_placas = RE_PLACA_INLINE.sub(" ", upper)

    cab_fmt = _extrair_cabine_match(sem_placas)
    if cab_fmt is not None:
        return cab_fmt
    if RE_CABINE_SOLTA.search(sem_placas) and "FAIXA" not in sem_placas:
        return "AVI 00"

    if "SEGURAN" in sem_placas or RE_FS.search(sem_placas):
        return "FS"
    if "ACOST" in sem_placas:
        return "ACOST."
    m_fx = RE_FAIXA_TXT.search(sem_placas)
    if m_fx:
        num = int(m_fx.group(1))
        return str(num) if num > 0 else normalizar_faixa(faixa_padrao, "1")
    return normalizar_faixa(faixa_padrao, "1")


# ==============================================================================
# LEITURA E EXTRAÇÃO DE DOCUMENTOS (WORD, PDF, EXCEL)
# ==============================================================================

def ler_texto_word(caminho_docx: str) -> str:
    if docx is None:
        raise ImportError(
            "A biblioteca 'python-docx' não está instalada.\n"
            "Para ler arquivos Word (.docx), instale com: pip install python-docx"
        )
    doc = docx.Document(caminho_docx)
    linhas = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    for tabela in doc.tables:
        for row in tabela.rows:
            linha_tab = " | ".join(cell.text.strip().replace("\n", " ") for cell in row.cells)
            if linha_tab.strip(" |"):
                linhas.append(linha_tab)
    return "\n".join(linhas)


def ler_texto_pdf(caminho_pdf: str) -> str:
    texto_total = []
    if pdfplumber is not None:
        with suppress(Exception):
            with pdfplumber.open(caminho_pdf) as pdf:
                for page in pdf.pages:
                    t = page.extract_text()
                    if t:
                        texto_total.append(t)
                    for table in page.extract_tables():
                        for row in table:
                            texto_total.append(" | ".join(str(c or "").strip().replace("\n", " ") for c in row))
                if texto_total:
                    return "\n".join(texto_total)

    if pypdf is None:
        raise ImportError("A biblioteca 'pypdf' não está instalada.")

    reader = pypdf.PdfReader(caminho_pdf)
    for page in reader.pages:
        t = page.extract_text()
        if t:
            texto_total.append(t)

    resultado = "\n".join(texto_total)
    if not resultado.strip():
        raise ValueError("O PDF parece ser uma imagem digitalizada sem camada de texto.")
    return resultado


def extrair_dados_texto_geral(texto_completo: str):
    data_producao = None
    m_data = RE_DATA.search(texto_completo)
    if m_data:
        with suppress(ValueError):
            data_producao = datetime.datetime.strptime(m_data.group(1), "%d/%m/%Y")

    codigo_projeto = detectar_projeto(texto_completo)
    espessura_global = extrair_espessura_texto(texto_completo)
    equipe_encontrada = detectar_equipe(texto_completo)
    equipes_tabela = Counter()

    registros = []
    sentido_atual = "LESTE"
    faixa_atual = "1"
    espessura_atual = espessura_global
    projeto_atual = None
    data_atual = data_producao
    equipe_atual = equipe_encontrada
    col_esp_idx = None
    col_fx_idx = None
    col_eq_idx = None
    col_proj_idx = None
    col_fx_eh_cabine = False

    for linha in texto_completo.splitlines():
        linha_limpa = linha.strip()
        if not linha_limpa:
            continue

        upper_l = linha_limpa.upper()
        tem_pipe = "|" in linha_limpa
        partes_linha = [p.strip() for p in linha_limpa.split("|")] if tem_pipe else None

        if tem_pipe:
            for idx_p, parte in enumerate(partes_linha):
                if RE_EQUIPE_ROTULO_EXATO.match(parte):
                    for prox_p in partes_linha[idx_p + 1 : idx_p + 4]:
                        if not prox_p:
                            continue
                        if _eh_rotulo_outro_campo(prox_p):
                            break
                        eq_p = normalizar_equipe(prox_p)
                        if eq_p:
                            equipe_atual = eq_p
                            if not equipe_encontrada:
                                equipe_encontrada = eq_p
                        break
                    break

        if tem_pipe and ("PLACA" in upper_l or "ESTACA" in upper_l or "KM" in upper_l):
            for idx_c, nome_c in enumerate(partes_linha):
                nome_u = nome_c.upper()
                if "ESPESSURA" in nome_u or RE_ESP_HDR.fullmatch(nome_u):
                    col_esp_idx = idx_c
                if "FAIXA" in nome_u or nome_u in ("FX", "FX."):
                    col_fx_idx = idx_c
                    col_fx_eh_cabine = False
                elif RE_CABINE_HDR.search(nome_u):
                    col_fx_idx = idx_c
                    col_fx_eh_cabine = True
                if RE_EQUIPE_ROTULO_EXATO.match(nome_u):
                    col_eq_idx = idx_c
                if RE_PROJ_HDR_XL.search(nome_u) and not RE_PROJ_HDR_BLOQUEIO.search(nome_u):
                    col_proj_idx = idx_c
            continue

        m_data_l = RE_DATA.search(linha_limpa)
        if m_data_l:
            with suppress(ValueError):
                data_atual = datetime.datetime.strptime(m_data_l.group(1), "%d/%m/%Y")
                if data_producao is None:
                    data_producao = data_atual

        eq_linha_txt = detectar_equipe(linha_limpa)
        if eq_linha_txt:
            equipe_atual = eq_linha_txt
            if not equipe_encontrada:
                equipe_encontrada = eq_linha_txt

        if col_eq_idx is not None and partes_linha and col_eq_idx < len(partes_linha):
            eq_tab = normalizar_equipe(partes_linha[col_eq_idx])
            if eq_tab:
                equipes_tabela[eq_tab] += 1
                equipe_atual = eq_tab

        esp_cand = extrair_espessura_texto(linha_limpa)
        if esp_cand is not None:
            espessura_atual = esp_cand
            if espessura_global is None:
                espessura_global = esp_cand

        esp_linha_tab = None
        if col_esp_idx is not None and partes_linha and col_esp_idx < len(partes_linha):
            esp_linha_tab = normalizar_espessura(partes_linha[col_esp_idx])
            if esp_linha_tab is not None and esp_linha_tab != '"':
                espessura_atual = esp_linha_tab
                if espessura_global is None:
                    espessura_global = esp_linha_tab

        for s in SENTIDOS_VALIDOS:
            if s in upper_l:
                sentido_atual = s
                break

        faixa_atual = detectar_faixa(linha_limpa, faixa_atual)
        if col_fx_idx is not None and partes_linha and col_fx_idx < len(partes_linha) and partes_linha[col_fx_idx]:
            faixa_atual = normalizar_faixa(partes_linha[col_fx_idx], faixa_atual, eh_cabine=col_fx_eh_cabine)

        placa_encontrada = None
        for tok in RE_TOKENS_SPLIT.split(linha_limpa):
            placa_encontrada = _formatar_placa_token(tok)
            if placa_encontrada:
                break

        if not placa_encontrada:
            m_pl_inline = RE_PLACA_INLINE.search(corrigir_placa(linha_limpa))
            if m_pl_inline:
                placa_encontrada = _formatar_placa_token(m_pl_inline.group(1))

        if tem_pipe and partes_linha and (col_esp_idx is not None or col_eq_idx is not None or col_proj_idx is not None):
            trecho_km = " | ".join(
                p for i_p, p in enumerate(partes_linha) if i_p not in (col_esp_idx, col_eq_idx, col_proj_idx)
            )
        else:
            trecho_km = linha_limpa

        kms_mais = []
        kms_gerais = []
        for km_str in RE_KM_INLINE.findall(trecho_km):
            with suppress(ValueError):
                val_m = parse_km_para_metros(km_str)
                if "+" in km_str and val_m not in kms_mais:
                    kms_mais.append(val_m)
                if val_m not in kms_gerais:
                    kms_gerais.append(val_m)
        kms = kms_mais if len(kms_mais) >= 2 else kms_gerais

        eh_linha_dados = bool(placa_encontrada and len(kms) >= 2)
        proj_linha = None
        if col_proj_idx is not None and partes_linha and col_proj_idx < len(partes_linha):
            cel_proj = partes_linha[col_proj_idx].strip()
            if cel_proj and cel_proj not in ('"', "”", "“", "''", "-"):
                proj_linha = detectar_projeto(cel_proj)
                if proj_linha:
                    projeto_atual = proj_linha

        if not eh_linha_dados:
            proj_hdr = detectar_projeto(linha_limpa)
            if proj_hdr:
                projeto_atual = proj_hdr
                if not codigo_projeto:
                    codigo_projeto = proj_hdr
        else:
            if not proj_linha:
                proj_inline = detectar_projeto_forte(linha_limpa)
                if proj_inline:
                    proj_linha = proj_inline
                    projeto_atual = proj_inline

            proj_reg = proj_linha or projeto_atual or codigo_projeto
            if proj_reg and not codigo_projeto:
                codigo_projeto = proj_reg
            registros.append({
                "placa": placa_encontrada,
                "km_ini_m": kms[0],
                "km_fim_m": kms[1],
                "sentido": sentido_atual,
                "faixa": normalizar_faixa(faixa_atual, "1"),
                "espessura": esp_linha_tab if esp_linha_tab is not None else espessura_atual,
                "projeto": proj_reg,
                "data_reg": data_atual,
                "equipe_reg": equipe_atual,
            })

    if not equipe_encontrada and equipes_tabela:
        equipe_encontrada = equipes_tabela.most_common(1)[0][0]

    for r in registros:
        if not r.get("projeto"):
            r["projeto"] = codigo_projeto
        if not r.get("equipe_reg"):
            r["equipe_reg"] = equipe_encontrada
        if not r.get("data_reg"):
            r["data_reg"] = data_producao

    return data_producao, codigo_projeto, espessura_global, equipe_encontrada, registros
# === FIM DA PARTE 1 ===
# === INÍCIO DA PARTE 2 ===
def _identificar_colunas_excel(rows_header):
    """Localiza índices de colunas de cabeçalho (espessura, placa, km, faixa/cabine, equipe, projeto, pista, data).
    Prioriza a linha real de cabeçalho da tabela (contendo PLACA + KM/ESTACA/INICIAL/FINAL) para não
    confundir campos de formulário acima da tabela nem colunas como HOD. INICIAL / HOD. FINAL."""
    col_esp_indices = set()
    col_km_indices = set()
    col_faixa_indices = set()
    col_cabine_indices = set()
    col_equipe_indices = set()
    col_proj_prio = set()
    col_proj_sec = set()
    col_pista_indices = set()
    col_data_indices = set()
    col_placa_indices = set()
    col_ignorar_km = set()

    linhas_cabecalho = []
    for r_idx, row_vals in enumerate(rows_header):
        row_upper = " ".join(str(v).strip().upper() for v in row_vals if not _eh_nulo(v))
        tem_placa = "PLACA" in row_upper or "CAMINH" in row_upper
        tem_km = any(k in row_upper for k in ("ESTACA", "KM", "INICIAL", "FINAL", "INÍCIO", "INICIO"))
        if tem_placa and tem_km:
            linhas_cabecalho.append(r_idx)
            if r_idx + 1 < len(rows_header):
                prox_upper = " ".join(str(v).strip().upper() for v in rows_header[r_idx + 1] if not _eh_nulo(v))
                if any(k in prox_upper for k in ("INICIAL", "FINAL", "INI", "FIM", "INÍCIO", "TÉRMINO")) and not RE_PLACA_INLINE.search(prox_upper):
                    linhas_cabecalho.append(r_idx + 1)

    if linhas_cabecalho:
        indices_varrer = sorted(set(linhas_cabecalho))
    else:
        indices_varrer = []
        for r_idx, row_vals in enumerate(rows_header):
            textos_limpos = [str(v).strip().upper() for v in row_vals if not _eh_nulo(v) and str(v).strip()]
            if not textos_limpos:
                continue
            row_upper = " ".join(textos_limpos)
            sinais = sum(
                1 for kw in ("PLACA", "ESTACA", "KM", "INICIAL", "FINAL", "FAIXA", "PISTA", "LADO")
                if kw in row_upper
            )
            if sinais >= 2:
                indices_varrer.append(r_idx)

    for r_idx in indices_varrer:
        row_vals = rows_header[r_idx]
        for c_idx, val in enumerate(row_vals):
            if _eh_nulo(val):
                continue
            txt = str(val).strip().upper()
            if not txt or txt.endswith(":"):
                continue

            if "PLACA" in txt or "CAMINH" in txt or "VEIC" in txt or "VEÍC" in txt:
                col_placa_indices.add(c_idx)
                col_ignorar_km.add(c_idx)
                continue

            if txt == "DATA" or "DATA" in txt or txt in ("PRODUÇÃO", "PRODUCAO"):
                if not any(k in txt for k in ("PROTOCOLO", "CHEGADA", "ROLAGEM")):
                    col_data_indices.add(c_idx)
                col_ignorar_km.add(c_idx)
                continue

            if (
                "ESPESSURA" in txt
                or RE_ESP_HDR_XL.fullmatch(txt)
                or RE_ESP_HDR_XL2.search(txt)
            ):
                col_esp_indices.add(c_idx)
                col_ignorar_km.add(c_idx)
                continue

            if "FAIXA" in txt or txt in ("FX", "FX."):
                col_faixa_indices.add(c_idx)
                col_ignorar_km.add(c_idx)
                continue
            elif RE_CABINE_HDR.search(txt):
                col_faixa_indices.add(c_idx)
                col_cabine_indices.add(c_idx)
                col_ignorar_km.add(c_idx)
                continue

            if txt in ("PISTA", "SENTIDO", "LADO") or "SENTIDO" in txt:
                col_pista_indices.add(c_idx)
                col_ignorar_km.add(c_idx)
                continue

            if RE_EQUIPE_ROTULO_EXATO.match(txt):
                col_equipe_indices.add(c_idx)
                col_ignorar_km.add(c_idx)
                continue

            if RE_PROJ_HDR_XL.search(txt) and not RE_PROJ_HDR_BLOQUEIO.search(txt):
                if RE_PROJ_HDR_PRIO.search(txt):
                    col_proj_prio.add(c_idx)
                else:
                    col_proj_sec.add(c_idx)
                col_ignorar_km.add(c_idx)
                continue

            # Ignora colunas como HOD. INICIAL / HOD. FINAL antes de testar RE_KM_HDR_XL
            if any(k in txt for k in TERMOS_IGNORAR_KM):
                col_ignorar_km.add(c_idx)
                continue

            if "ESTACA" in txt or RE_KM_HDR_XL.search(txt):
                col_km_indices.add(c_idx)
                continue

    col_proj_ord = sorted(col_proj_prio - col_placa_indices - col_km_indices) + sorted(
        col_proj_sec - col_proj_prio - col_placa_indices - col_km_indices
    )
    col_esp_indices -= col_placa_indices | col_km_indices
    col_ignorar_km -= col_km_indices

    return (
        sorted(col_esp_indices),
        sorted(col_km_indices),
        sorted(col_faixa_indices),
        col_cabine_indices,
        sorted(col_equipe_indices),
        col_proj_ord,
        sorted(col_pista_indices),
        sorted(col_data_indices),
        col_ignorar_km,
    )


def _extrair_equipe_matriz_excel(matriz, col_equipe_indices):
    """Detecta a equipe em cabeçalhos (mesma célula, célula à direita ou abaixo) ou em colunas de tabela Excel."""
    n_rows = len(matriz)

    for r_idx, row_vals in enumerate(matriz):
        row_upper = " ".join(str(v).strip().upper() for v in row_vals if not _eh_nulo(v))
        eh_cabecalho_tabela = "PLACA" in row_upper and ("ESTACA" in row_upper or "KM" in row_upper)

        for c_idx, val in enumerate(row_vals):
            if _eh_nulo(val) or not isinstance(val, str):
                continue
            txt = val.strip()
            if not txt or not RE_EQUIPE_PREFIXO.search(txt):
                continue

            if RE_EQUIPE_ROTULO_EXATO.match(txt):
                if not eh_cabecalho_tabela:
                    # 1. Busca à direita (pulando células mescladas vazias)
                    for c_next in range(c_idx + 1, min(len(row_vals), c_idx + 6)):
                        cand_raw = row_vals[c_next]
                        if _eh_nulo(cand_raw):
                            continue
                        if isinstance(cand_raw, str) and _eh_rotulo_outro_campo(cand_raw):
                            break
                        eq = normalizar_equipe(cand_raw)
                        if eq:
                            return eq
                        break

                    # 2. Busca imediatamente abaixo (layout vertical de bloco de cabeçalho)
                    for r_next in range(r_idx + 1, min(n_rows, r_idx + 3)):
                        if c_idx >= len(matriz[r_next]):
                            continue
                        cand_raw = matriz[r_next][c_idx]
                        if _eh_nulo(cand_raw):
                            continue
                        if isinstance(cand_raw, str) and _eh_rotulo_outro_campo(cand_raw):
                            break
                        eq = normalizar_equipe(cand_raw)
                        if eq:
                            return eq
                        break
            elif not eh_cabecalho_tabela:
                eq = detectar_equipe(txt)
                if eq:
                    return eq

    if col_equipe_indices:
        contagem = Counter()
        for row_vals in matriz:
            for c_eq in col_equipe_indices:
                if c_eq < len(row_vals) and not _eh_nulo(row_vals[c_eq]):
                    eq = normalizar_equipe(row_vals[c_eq])
                    if eq:
                        contagem[eq] += 1
        if contagem:
            return contagem.most_common(1)[0][0]

    return ""


def _celula_excel_para_str(v) -> str:
    if _eh_nulo(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _extrair_data_celula(val):
    """Tenta converter uma célula (datetime, Timestamp ou string DD/MM/AAAA...) em datetime."""
    if _eh_nulo(val):
        return None
    if isinstance(val, (datetime.datetime, datetime.date, pd.Timestamp)):
        dt = pd.to_datetime(val).to_pydatetime()
        return dt if dt.year >= 2005 else None
    m_data = RE_DATA.search(str(val))
    if m_data:
        with suppress(ValueError):
            dt = datetime.datetime.strptime(m_data.group(1), "%d/%m/%Y")
            return dt if dt.year >= 2005 else None
    return None


def ler_dados_excel(caminho_xlsx: str):
    if pd is None:
        raise ImportError("A biblioteca 'pandas' é necessária.")

    registros = []
    data_producao = None
    codigo_projeto = None
    espessura_encontrada = None
    equipe_encontrada = ""

    with pd.ExcelFile(caminho_xlsx) as xls:
        codigo_proj_aba_fallback = None
        equipe_aba_fallback = ""
        for sheet_name in xls.sheet_names:
            proj_nome_aba = detectar_projeto(str(sheet_name))
            eq_nome_aba = detectar_equipe_nome_arquivo(str(sheet_name))
            if not codigo_proj_aba_fallback and proj_nome_aba:
                codigo_proj_aba_fallback = proj_nome_aba
            if not equipe_aba_fallback and eq_nome_aba:
                equipe_aba_fallback = eq_nome_aba

            df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
            matriz = df.to_numpy(dtype=object)
            if matriz.size == 0:
                continue

            (
                col_esp_indices,
                col_km_indices,
                col_faixa_indices,
                col_cabine_set,
                col_equipe_indices,
                col_proj_indices,
                col_pista_indices,
                col_data_indices,
                col_ignorar_km,
            ) = _identificar_colunas_excel(matriz[:30])

            equipe_aba = _extrair_equipe_matriz_excel(matriz, col_equipe_indices) or eq_nome_aba
            if equipe_aba and not equipe_encontrada:
                equipe_encontrada = equipe_aba

            linhas_texto_aba = []
            for row_scan in matriz:
                celulas_txt = [_celula_excel_para_str(v_scan) for v_scan in row_scan if not _eh_nulo(v_scan)]
                celulas_txt = [c for c in celulas_txt if c]
                if celulas_txt:
                    linhas_texto_aba.append(" ".join(celulas_txt))
            codigo_proj_aba = detectar_projeto("\n".join(linhas_texto_aba)) or proj_nome_aba
            if codigo_proj_aba and not codigo_projeto:
                codigo_projeto = codigo_proj_aba

            col_esp_set = set(col_esp_indices)
            col_km_set = set(col_km_indices)
            col_proj_set = set(col_proj_indices)

            sentido_atual = "LESTE"
            faixa_atual = "1"
            espessura_aba = None
            ultima_espessura_valida = None
            projeto_atual = proj_nome_aba
            data_aba = None
            equipe_secao = equipe_aba or equipe_encontrada
            registros_aba = []

            for vals_raw in matriz:
                linha_vals = [_celula_excel_para_str(v) for v in vals_raw if not _eh_nulo(v)]
                linha_vals = [v for v in linha_vals if v]
                if not linha_vals:
                    continue

                linha_str = " ".join(linha_vals)
                upper_linha = linha_str.upper()
                eh_linha_cabecalho = "PLACA" in upper_linha and ("ESTACA" in upper_linha or "KM" in upper_linha)

                # Texto auxiliar sem colunas de produto/projeto para não confundir 'FX-2' ou '19MM' do traço com faixa/espessura
                if col_proj_set:
                    linha_sem_proj = " ".join(
                        _celula_excel_para_str(v)
                        for ci, v in enumerate(vals_raw)
                        if ci not in col_proj_set and not _eh_nulo(v)
                    )
                else:
                    linha_sem_proj = linha_str

                # Data: prioriza colunas explícitas de DATA/PRODUÇÃO; fallback na linha inteira
                dt_linha = None
                if col_data_indices and not eh_linha_cabecalho:
                    for c_dt in col_data_indices:
                        if c_dt < len(vals_raw):
                            dt_cand = _extrair_data_celula(vals_raw[c_dt])
                            if dt_cand is not None:
                                dt_linha = dt_cand
                                break
                if dt_linha is None and not eh_linha_cabecalho:
                    for val in vals_raw:
                        dt_cand = _extrair_data_celula(val)
                        if dt_cand is not None:
                            dt_linha = dt_cand
                            break
                if dt_linha is not None:
                    data_aba = dt_linha
                    if not data_producao:
                        data_producao = dt_linha

                # Equipe: nunca extrair da linha de cabeçalho; priorizar coluna EQUIPE quando existir
                eq_linha_reg = None
                if not eh_linha_cabecalho:
                    for c_eq in col_equipe_indices:
                        if c_eq < len(vals_raw) and not _eh_nulo(vals_raw[c_eq]):
                            eq_c = normalizar_equipe(vals_raw[c_eq])
                            if eq_c:
                                eq_linha_reg = eq_c
                                equipe_secao = eq_c
                                if not equipe_encontrada:
                                    equipe_encontrada = eq_c
                                break
                    if not eq_linha_reg:
                        eq_txt = detectar_equipe(linha_sem_proj)
                        if eq_txt:
                            eq_linha_reg = eq_txt
                            equipe_secao = eq_txt
                            if not equipe_encontrada:
                                equipe_encontrada = eq_txt

                if not col_esp_indices or eh_linha_cabecalho:
                    esp_cand = extrair_espessura_texto(linha_sem_proj)
                    if esp_cand is not None:
                        espessura_aba = esp_cand
                        ultima_espessura_valida = esp_cand
                        if espessura_encontrada is None:
                            espessura_encontrada = esp_cand

                if not eh_linha_cabecalho:
                    # Pista / Sentido: prioriza coluna LADO/PISTA/SENTIDO quando existir
                    sentido_col_ok = False
                    for c_ps in col_pista_indices:
                        if c_ps < len(vals_raw) and not _eh_nulo(vals_raw[c_ps]):
                            val_ps = str(vals_raw[c_ps]).strip().upper()
                            for s in SENTIDOS_VALIDOS:
                                if s in val_ps:
                                    sentido_atual = s
                                    sentido_col_ok = True
                                    break
                            if sentido_col_ok:
                                break
                    if not sentido_col_ok:
                        upper_sem_proj = linha_sem_proj.upper()
                        for s in SENTIDOS_VALIDOS:
                            if s in upper_sem_proj:
                                sentido_atual = s
                                break

                    # Faixa: prioriza coluna FAIXA/CABINE; usa linha sem PRODUTO como fallback
                    faixa_col_ok = False
                    faixa_linha = faixa_atual
                    for c_fx in col_faixa_indices:
                        if c_fx < len(vals_raw) and not _eh_nulo(vals_raw[c_fx]):
                            raw_fx = vals_raw[c_fx]
                            val_fx = str(raw_fx).strip().upper()
                            if val_fx and val_fx not in ("FAIXA", "CABINE", "CAB", "CAB.", "AVI", "NAN", "-", '"', "”", "“", "''"):
                                faixa_linha = normalizar_faixa(
                                    raw_fx,
                                    faixa_atual,
                                    eh_cabine=(c_fx in col_cabine_set),
                                )
                                faixa_col_ok = True
                                break
                    if not faixa_col_ok:
                        faixa_linha = detectar_faixa(linha_sem_proj, faixa_atual)
                    faixa_atual = faixa_linha

                placa_encontrada = None
                kms_prioritarios = []
                kms_formato_mais = []
                kms_gerais = []
                esp_col = None
                proj_col = None

                if not eh_linha_cabecalho:
                    for c_pr in col_proj_indices:
                        if c_pr < len(vals_raw) and not _eh_nulo(vals_raw[c_pr]):
                            cel_pr_txt = _celula_excel_para_str(vals_raw[c_pr])
                            if cel_pr_txt and cel_pr_txt not in ('"', "”", "“", "''", "-"):
                                p_det = detectar_projeto(cel_pr_txt)
                                if p_det:
                                    proj_col = p_det
                                    projeto_atual = p_det
                                    break

                for c_esp in col_esp_indices:
                    if c_esp < len(vals_raw) and not _eh_nulo(vals_raw[c_esp]):
                        val_esp_norm = normalizar_espessura(vals_raw[c_esp])
                        if val_esp_norm is not None:
                            esp_col = val_esp_norm
                            if val_esp_norm != '"':
                                ultima_espessura_valida = val_esp_norm
                                if espessura_encontrada is None:
                                    espessura_encontrada = val_esp_norm
                            break

                for c_idx, val in enumerate(vals_raw):
                    if _eh_nulo(val):
                        continue

                    s_val = str(val).strip()
                    if not placa_encontrada:
                        pl = _formatar_placa_token(s_val)
                        if not pl:
                            m_pl_cel = RE_PLACA_INLINE.search(corrigir_placa(s_val))
                            if m_pl_cel:
                                pl = _formatar_placa_token(m_pl_cel.group(1))
                        if pl:
                            placa_encontrada = pl
                            continue

                    if c_idx in col_esp_set or c_idx in col_proj_set or c_idx in col_ignorar_km:
                        continue

                    try:
                        val_m = parse_km_para_metros(val if isinstance(val, (int, float)) else s_val)
                        if val_m > 0:
                            if c_idx in col_km_set and val_m not in kms_prioritarios:
                                kms_prioritarios.append(val_m)
                            if isinstance(val, str) and "+" in s_val and val_m not in kms_formato_mais:
                                kms_formato_mais.append(val_m)
                            if val_m not in kms_gerais:
                                kms_gerais.append(val_m)
                    except ValueError:
                        if isinstance(val, str) and "+" in s_val:
                            for km_str in RE_KM_INLINE.findall(s_val):
                                with suppress(ValueError):
                                    val_m = parse_km_para_metros(km_str)
                                    if val_m > 0:
                                        if c_idx in col_km_set and val_m not in kms_prioritarios:
                                            kms_prioritarios.append(val_m)
                                        if val_m not in kms_formato_mais:
                                            kms_formato_mais.append(val_m)
                                        if val_m not in kms_gerais:
                                            kms_gerais.append(val_m)

                if len(kms_prioritarios) >= 2:
                    kms = kms_prioritarios
                elif len(kms_formato_mais) >= 2:
                    kms = kms_formato_mais
                else:
                    kms = kms_gerais

                if esp_col is None and not col_esp_indices:
                    for c_idx, val in enumerate(vals_raw):
                        if _eh_nulo(val) or c_idx in col_proj_set:
                            continue
                        s_val = str(val).strip()
                        if s_val in ('"', "”", "“"):
                            esp_col = '"'
                            break
                        if RE_UNID_CM_MM.search(s_val):
                            val_esp_norm = normalizar_espessura(s_val)
                            if val_esp_norm is not None:
                                esp_col = val_esp_norm
                                ultima_espessura_valida = val_esp_norm
                                if espessura_encontrada is None:
                                    espessura_encontrada = val_esp_norm
                                break

                eh_linha_dados = bool(placa_encontrada and len(kms) >= 2)
                if not eh_linha_dados:
                    if not eh_linha_cabecalho:
                        proj_secao = detectar_projeto(linha_str)
                        if proj_secao:
                            projeto_atual = proj_secao
                            if not codigo_projeto:
                                codigo_projeto = proj_secao
                else:
                    if not proj_col:
                        proj_inline = detectar_projeto_forte(linha_str)
                        if proj_inline:
                            proj_col = proj_inline
                            projeto_atual = proj_inline

                    proj_reg = proj_col or projeto_atual or codigo_proj_aba
                    if proj_reg and not codigo_projeto:
                        codigo_projeto = proj_reg

                    esp_final_reg = (
                        esp_col
                        if esp_col is not None
                        else (ultima_espessura_valida or espessura_aba or espessura_encontrada)
                    )
                    registros_aba.append({
                        "placa": placa_encontrada,
                        "km_ini_m": kms[0],
                        "km_fim_m": kms[1],
                        "sentido": sentido_atual,
                        "faixa": normalizar_faixa(faixa_atual, "1"),
                        "espessura": esp_final_reg,
                        "projeto": proj_reg,
                        "data_reg": dt_linha or data_aba,
                        "equipe_reg": eq_linha_reg or equipe_secao,
                    })

            for r_aba in registros_aba:
                if not r_aba.get("projeto"):
                    r_aba["projeto"] = codigo_proj_aba
                if not r_aba.get("data_reg"):
                    r_aba["data_reg"] = data_aba
                if not r_aba.get("equipe_reg"):
                    r_aba["equipe_reg"] = equipe_aba
            registros.extend(registros_aba)

    if not codigo_projeto:
        codigo_projeto = codigo_proj_aba_fallback

    if not equipe_encontrada:
        equipe_encontrada = equipe_aba_fallback

    if espessura_encontrada is None:
        espessura_encontrada = next(
            (r["espessura"] for r in registros if isinstance(r.get("espessura"), (int, float))),
            None,
        )

    for r in registros:
        if not r.get("projeto"):
            r["projeto"] = codigo_projeto
        if not r.get("data_reg"):
            r["data_reg"] = data_producao
        if not r.get("equipe_reg"):
            r["equipe_reg"] = equipe_encontrada

    return equipe_encontrada, data_producao, codigo_projeto, espessura_encontrada, registros


def extrair_dados_documento(caminho_doc: str):
    ext = os.path.splitext(caminho_doc)[1].lower()
    nome_arquivo = os.path.splitext(os.path.basename(caminho_doc))[0]

    if ext in (".xlsx", ".xls"):
        equipe, data_p, proj, esp, registros = ler_dados_excel(caminho_doc)
        if not proj:
            proj = detectar_projeto(nome_arquivo)
        if not equipe:
            equipe = detectar_equipe_nome_arquivo(nome_arquivo)
        if not registros:
            raise ValueError(
                "O arquivo Excel foi aberto, mas não foram encontrados lançamentos"
                " válidos.\nCertifique-se de que a planilha possui colunas com as"
                " Placas dos caminhões e as Quilometragens (KM)."
            )
        for r in registros:
            if not r.get("projeto"):
                r["projeto"] = proj
            if not r.get("equipe_reg"):
                r["equipe_reg"] = equipe
            if not r.get("data_reg"):
                r["data_reg"] = data_p
        return data_p, proj, esp, equipe, registros

    if ext == ".docx":
        texto_completo = ler_texto_word(caminho_doc)
    elif ext == ".pdf":
        texto_completo = ler_texto_pdf(caminho_doc)
    else:
        raise ValueError("Formato não suportado. Selecione Excel, Word ou PDF.")

    if not texto_completo.strip():
        raise ValueError("O documento selecionado está vazio.")

    data_p, proj, esp, equipe, registros = extrair_dados_texto_geral(texto_completo)
    if not proj:
        proj = detectar_projeto(nome_arquivo)
    if not equipe:
        equipe = detectar_equipe_nome_arquivo(nome_arquivo)
    if not registros:
        raise ValueError(
            "Não foi possível localizar lançamentos (Placa + KM) neste documento.\nVerifique"
            " se o documento contém as placas dos caminhões e as quilometragens."
        )
    for r in registros:
        if not r.get("projeto"):
            r["projeto"] = proj
        if not r.get("equipe_reg"):
            r["equipe_reg"] = equipe
        if not r.get("data_reg"):
            r["data_reg"] = data_p

    return data_p, proj, esp, equipe, registros


def extrair_fichas_documento(caminho_doc: str):
    """Extrai os dados do documento e separa automaticamente em fichas independentes
    quando o arquivo contém lançamentos de mais de um projeto (ex.: 818 + 866, 889 + 866).
    Retorna lista de dicionários com: data_producao, codigo_projeto, espessura_global, equipe, registros, multi_projeto."""
    data_p, proj_global, esp_global, equipe_global, registros = extrair_dados_documento(caminho_doc)

    projetos_identificados = []
    grupos_proj = {}
    for reg in registros:
        cod = reg.get("projeto") or proj_global
        chave = cod or "__PADRAO__"
        if chave not in grupos_proj:
            grupos_proj[chave] = []
            if cod:
                projetos_identificados.append(cod)
        grupos_proj[chave].append(reg)

    # Se alguns registros ficaram sem projeto mas há um único projeto identificado no arquivo, mescla nele
    if "__PADRAO__" in grupos_proj and len(projetos_identificados) == 1:
        unico_cod = projetos_identificados[0]
        grupos_proj[unico_cod] = grupos_proj.pop("__PADRAO__") + grupos_proj[unico_cod]

    chaves_ord = list(grupos_proj.keys())
    eh_multi = len(chaves_ord) > 1

    fichas = []
    for chave in chaves_ord:
        regs_p = grupos_proj[chave]
        cod_p = None if chave == "__PADRAO__" else chave
        data_f = next((r.get("data_reg") for r in regs_p if r.get("data_reg")), data_p)
        equipe_f = next((r.get("equipe_reg") for r in regs_p if r.get("equipe_reg")), equipe_global) or equipe_global
        esp_f = next(
            (r["espessura"] for r in regs_p if isinstance(r.get("espessura"), (int, float))),
            esp_global,
        )
        fichas.append({
            "data_producao": data_f,
            "codigo_projeto": cod_p,
            "espessura_global": esp_f,
            "equipe": equipe_f,
            "registros": regs_p,
            "multi_projeto": eh_multi,
        })
    return fichas


# ==============================================================================
# CÁLCULO DE AMOSTRAGEM E SUBTRECHOS (NORMA PROC–IBR–ROD 101/2020)
# ==============================================================================

def _limpar_pista(sentido) -> str:
    return str(sentido).replace("PISTA ", "").replace("PISTA", "").strip()


def buscar_dados_trecho(registros_indexados, km_ini_m: int, km_fim_m: int):
    sub_lo, sub_hi = (km_ini_m, km_fim_m) if km_ini_m <= km_fim_m else (km_fim_m, km_ini_m)
    melhor_sobreposicao = -1
    melhor_reg = None

    for reg_lo, reg_hi, reg in registros_indexados:
        if reg_lo <= sub_lo and sub_hi <= reg_hi:
            return reg["placa"], reg["sentido"], normalizar_faixa(reg["faixa"], "1"), reg.get("espessura")
        sobreposicao = min(sub_hi, reg_hi) - max(sub_lo, reg_lo)
        if sobreposicao > melhor_sobreposicao:
            melhor_sobreposicao = sobreposicao
            melhor_reg = reg

    if melhor_reg is not None and melhor_sobreposicao > 0:
        return (
            melhor_reg["placa"],
            melhor_reg["sentido"],
            normalizar_faixa(melhor_reg["faixa"], "1"),
            melhor_reg.get("espessura"),
        )

    meio_sub = (sub_lo + sub_hi) * 0.5
    _, _, mais_proximo = min(
        registros_indexados,
        key=lambda item: min(abs(item[0] - meio_sub), abs(item[1] - meio_sub)),
    )
    return (
        mais_proximo["placa"],
        mais_proximo["sentido"],
        normalizar_faixa(mais_proximo["faixa"], "1"),
        mais_proximo.get("espessura"),
    )


def _eh_espessura_10cm(esp) -> bool:
    return isinstance(esp, (int, float)) and abs(float(esp) - 10.0) <= 0.6


def _segmentos_batem(lo_a: int, hi_a: int, lo_b: int, hi_b: int) -> bool:
    if lo_a == lo_b and hi_a == hi_b:
        return True
    overlap = min(hi_a, hi_b) - max(lo_a, lo_b)
    if overlap <= 0:
        return False
    menor_ext = min(hi_a - lo_a, hi_b - lo_b)
    return True if menor_ext == 0 else (overlap / menor_ext) >= 0.5


def _gerar_blocos_continuos(registros, tolerancia_m: int = 5, apenas_continuidade_km: bool = False):
    """Agrupa registros contíguos em blocos contínuos.
    Reinicia novo bloco sempre que houver salto de KM (> tolerancia_m), inversão de sentido de KM,
    mudança de faixa (1, 2, FS, ACOST., AVI XX...) ou mudança de pista (quando apenas_continuidade_km=False)."""
    if not registros:
        return []
    blocos = []
    bloco_atual = [registros[0]]
    for reg in registros[1:]:
        ant = bloco_atual[-1]
        continua_km = abs(reg["km_ini_m"] - ant["km_fim_m"]) <= tolerancia_m
        dir_ant = 1 if ant["km_fim_m"] > ant["km_ini_m"] else (-1 if ant["km_fim_m"] < ant["km_ini_m"] else 0)
        dir_reg = 1 if reg["km_fim_m"] > reg["km_ini_m"] else (-1 if reg["km_fim_m"] < reg["km_ini_m"] else 0)
        mesma_direcao = (dir_ant == 0 or dir_reg == 0 or dir_ant == dir_reg)

        if apenas_continuidade_km:
            deve_continuar = continua_km and mesma_direcao
        else:
            mesma_pista = str(reg.get("sentido", "")).strip().upper() == str(ant.get("sentido", "")).strip().upper()
            mesma_faixa = normalizar_faixa(reg.get("faixa"), "1") == normalizar_faixa(ant.get("faixa"), "1")
            deve_continuar = continua_km and mesma_direcao and mesma_pista and mesma_faixa

        if deve_continuar:
            bloco_atual.append(reg)
        else:
            blocos.append(bloco_atual)
            bloco_atual = [reg]
    blocos.append(bloco_atual)
    return blocos


def _processar_bloco_100m(
    bloco_regs,
    qntd_inicial: int,
    passo_m: int = 100,
    diff_ensaio_m: int = 30,
    estrito_100m: bool = False,
):
    primeiro_km = bloco_regs[0]["km_ini_m"]
    ultimo_km = bloco_regs[-1]["km_fim_m"]
    if primeiro_km == ultimo_km:
        return [], qntd_inicial

    registros_indexados = [
        (min(r["km_ini_m"], r["km_fim_m"]), max(r["km_ini_m"], r["km_fim_m"]), r)
        for r in bloco_regs
    ]

    direcao = 1 if ultimo_km > primeiro_km else -1
    linhas = []
    atual_m = primeiro_km
    qntd = qntd_inicial

    while (ultimo_km - atual_m) * direcao > 0:
        restante = abs(ultimo_km - atual_m)
        if restante < passo_m:
            if estrito_100m or restante <= 50:
                break
            prox_m = ultimo_km
            continuar = False
        else:
            prox_m = atual_m + direcao * passo_m
            continuar = True

        ensaio_m = int(round((atual_m + direcao * diff_ensaio_m) / 10.0) * 10)
        placa, sentido, faixa, esp = buscar_dados_trecho(registros_indexados, atual_m, prox_m)
        linhas.append({
            "qntd": qntd,
            "placa": placa,
            "estaca_ini": formatar_km(atual_m),
            "estaca_fim": formatar_km(prox_m),
            "pista": _limpar_pista(sentido),
            "faixa": faixa,
            "espessura": esp,
            "estaca_ensaio": formatar_km(ensaio_m),
        })
        qntd += 1
        if not continuar:
            break
        atual_m = prox_m

    return linhas, qntd


def _escolher_estaca_unica_866(alvo_m: float, lo_m: int, hi_m: int, usadas: set) -> int:
    """Retorna uma estaca de ensaio não repetida, priorizando múltiplos de 10 m dentro de [lo_m, hi_m]."""
    if lo_m > hi_m:
        lo_m, hi_m = hi_m, lo_m

    p10 = ((lo_m + 9) // 10) * 10
    u10 = (hi_m // 10) * 10
    if p10 <= u10:
        cands_10 = [m for m in range(p10, u10 + 1, 10) if m not in usadas]
        if cands_10:
            return min(cands_10, key=lambda m: (abs(m - alvo_m), m))

    p5 = ((lo_m + 4) // 5) * 5
    u5 = (hi_m // 5) * 5
    if p5 <= u5:
        cands_5 = [m for m in range(p5, u5 + 1, 5) if m not in usadas]
        if cands_5:
            return min(cands_5, key=lambda m: (abs(m - alvo_m), m))

    cands_1 = [m for m in range(lo_m, hi_m + 1) if m not in usadas]
    if cands_1:
        return min(cands_1, key=lambda m: (abs(m - alvo_m), m))

    base_10 = int(round(alvo_m / 10.0) * 10)
    k = 0
    while True:
        cand_up = base_10 + k * 10
        if cand_up not in usadas:
            return cand_up
        cand_dn = base_10 - k * 10
        if cand_dn >= 0 and cand_dn not in usadas:
            return cand_dn
        k += 1


def _gerar_ensaios_866(registros):
    """Regra do Projeto 866 BASE NEGRA por quantidade de caminhões únicos (separando faixas):
    - 1 caminhão: 2 ensaios dividindo o lançamento em 2 partes iguais.
    - 2 a 5 caminhões: 5 ensaios distribuídos uniformemente (extras nos de maior extensão).
    - > 5 caminhões: 1 ensaio por caminhão único, sem repetir placa na mesma faixa.
    - Garante um ensaio por faixa mesmo quando o mesmo segmento já teve ensaio em outra faixa;
      estacas não se repetem dentro da mesma (pista, faixa).
    """
    if not registros:
        return []

    grupos_por_chave = {}
    for reg in registros:
        fx = normalizar_faixa(reg.get("faixa"), "1")
        grupos_por_chave.setdefault((reg["placa"], fx), []).append(reg)

    caminhoes = list(grupos_por_chave.values())
    qtd_caminhoes = len(caminhoes)

    if qtd_caminhoes == 1:
        ensaios_por_caminhao = [2]
    elif 2 <= qtd_caminhoes <= 5:
        base, resto = divmod(5, qtd_caminhoes)
        ensaios_por_caminhao = [base] * qtd_caminhoes
        if resto > 0:
            ordem_extensao = sorted(
                range(qtd_caminhoes),
                key=lambda i: (-sum(abs(r["km_fim_m"] - r["km_ini_m"]) for r in caminhoes[i]), i),
            )
            for idx_extra in ordem_extensao[:resto]:
                ensaios_por_caminhao[idx_extra] += 1
    else:
        ensaios_por_caminhao = [1] * qtd_caminhoes

    slots = []
    for lancamentos, qtd_ens in zip(caminhoes, ensaios_por_caminhao):
        n_lanc = len(lancamentos)
        if qtd_ens <= n_lanc:
            indices_escolhidos = sorted(
                sorted(
                    range(n_lanc),
                    key=lambda i: (-abs(lancamentos[i]["km_fim_m"] - lancamentos[i]["km_ini_m"]), i),
                )[:qtd_ens]
            )
            alocacao_lancs = [(lancamentos[i], 1) for i in indices_escolhidos]
        else:
            base_l, resto_l = divmod(qtd_ens, n_lanc)
            sub_counts = [base_l] * n_lanc
            if resto_l > 0:
                ordem_l = sorted(
                    range(n_lanc),
                    key=lambda i: (-abs(lancamentos[i]["km_fim_m"] - lancamentos[i]["km_ini_m"]), i),
                )
                for idx_l in ordem_l[:resto_l]:
                    sub_counts[idx_l] += 1
            alocacao_lancs = list(zip(lancamentos, sub_counts))

        for reg, sub_qtd in alocacao_lancs:
            ini_m, fim_m = reg["km_ini_m"], reg["km_fim_m"]
            delta_m = fim_m - ini_m
            pista_limpa = _limpar_pista(reg["sentido"])
            faixa_limpa = normalizar_faixa(reg.get("faixa"), "1")
            esp = reg.get("espessura")

            for j in range(sub_qtd):
                sub_ini = ini_m + (delta_m * j) / sub_qtd
                sub_fim = ini_m + (delta_m * (j + 1)) / sub_qtd
                slots.append({
                    "placa": reg["placa"],
                    "sub_ini": sub_ini,
                    "sub_fim": sub_fim,
                    "pista": pista_limpa,
                    "faixa": faixa_limpa,
                    "espessura": esp,
                })

    estacas_usadas_por_faixa = {}
    estacas_escolhidas = {}
    ordem_atribuicao = sorted(
        range(len(slots)),
        key=lambda i: (abs(slots[i]["sub_fim"] - slots[i]["sub_ini"]), i),
    )

    for idx in ordem_atribuicao:
        slot = slots[idx]
        chave_pf = (slot["pista"].upper(), slot["faixa"])
        usadas_pf = estacas_usadas_por_faixa.setdefault(chave_pf, set())
        lo_m = int(round(min(slot["sub_ini"], slot["sub_fim"])))
        hi_m = int(round(max(slot["sub_ini"], slot["sub_fim"])))
        alvo_m = (slot["sub_ini"] + slot["sub_fim"]) * 0.5
        ensaio_m = _escolher_estaca_unica_866(alvo_m, lo_m, hi_m, usadas_pf)
        usadas_pf.add(ensaio_m)
        estacas_escolhidas[idx] = ensaio_m

    linhas = []
    for idx, slot in enumerate(slots):
        linhas.append({
            "qntd": idx + 1,
            "placa": slot["placa"],
            "estaca_ini": formatar_km(int(round(slot["sub_ini"]))),
            "estaca_fim": formatar_km(int(round(slot["sub_fim"]))),
            "pista": slot["pista"],
            "faixa": slot["faixa"],
            "espessura": slot["espessura"],
            "estaca_ensaio": formatar_km(estacas_escolhidas[idx]),
        })

    return linhas


def _montar_linha_889(placa: str, reg, esp_val, ensaio_val: str):
    return {
        "placa": placa,
        "estaca_ini": formatar_km(reg["km_ini_m"]),
        "estaca_fim": formatar_km(reg["km_fim_m"]),
        "pista": _limpar_pista(reg["sentido"]),
        "faixa": normalizar_faixa(reg.get("faixa"), "1"),
        "espessura": esp_val,
        "estaca_ensaio": ensaio_val,
    }


def gerar_subtrechos(registros, projeto_tipo="818", passo_m: int = 100, diff_ensaio_m: int = 30):
    cod_proj = RE_NON_DIGIT.sub("", str(projeto_tipo)) or "818"

    if cod_proj == "866":
        return _gerar_ensaios_866(registros)

    if cod_proj in ("889", "804"):
        # Separa sempre por (placa, faixa) para garantir 1 ensaio próprio por faixa
        grupos_por_placa_faixa = {}
        for reg in registros:
            fx = normalizar_faixa(reg.get("faixa"), "1")
            grupos_por_placa_faixa.setdefault((reg["placa"], fx), []).append(reg)

        segmentos_map = []
        segmentos_ensaiados_10cm = []

        for (placa, fx_grupo), lancamentos in grupos_por_placa_faixa.items():
            lancamentos_10cm = [r for r in lancamentos if _eh_espessura_10cm(r.get("espessura"))]

            if lancamentos_10cm:
                reg_batendo = None
                seg_alvo = None
                for reg in lancamentos_10cm:
                    lo_atual, hi_atual = min(reg["km_ini_m"], reg["km_fim_m"]), max(reg["km_ini_m"], reg["km_fim_m"])
                    pista_reg = _limpar_pista(reg["sentido"]).upper()
                    faixa_reg = normalizar_faixa(reg.get("faixa"), "1")
                    # Só compartilha o mesmo furo (") se for MESMA faixa e MESMA pista
                    seg_alvo = next(
                        (
                            seg for seg in segmentos_ensaiados_10cm
                            if len(seg["entradas"]) < 2
                            and seg["faixa"] == faixa_reg
                            and seg["pista"] == pista_reg
                            and _segmentos_batem(lo_atual, hi_atual, seg["lo"], seg["hi"])
                        ),
                        None,
                    )
                    if seg_alvo is not None:
                        reg_batendo = reg
                        break

                if reg_batendo is not None:
                    seg_alvo["entradas"].append(_montar_linha_889(placa, reg_batendo, '"', seg_alvo["ensaio"]))
                    continue

                reg_escolhido = max(lancamentos_10cm, key=lambda r: abs(r["km_fim_m"] - r["km_ini_m"]))
                ini_m, fim_m = reg_escolhido["km_ini_m"], reg_escolhido["km_fim_m"]
                ensaio_val = formatar_km(int(((ini_m + fim_m) / 2.0 + 5) // 10) * 10)
                esp_val = reg_escolhido.get("espessura") if reg_escolhido.get("espessura") is not None else 10.0

                novo_seg = {
                    "lo": min(ini_m, fim_m),
                    "hi": max(ini_m, fim_m),
                    "pista": _limpar_pista(reg_escolhido["sentido"]).upper(),
                    "faixa": normalizar_faixa(reg_escolhido.get("faixa"), "1"),
                    "ensaio": ensaio_val,
                    "entradas": [_montar_linha_889(placa, reg_escolhido, esp_val, ensaio_val)],
                }
                segmentos_ensaiados_10cm.append(novo_seg)
                segmentos_map.append(novo_seg)
            else:
                reg_escolhido = max(lancamentos, key=lambda r: abs(r["km_fim_m"] - r["km_ini_m"]))
                ini_m, fim_m = reg_escolhido["km_ini_m"], reg_escolhido["km_fim_m"]
                ensaio_val = formatar_km(int(((ini_m + fim_m) / 2.0 + 5) // 10) * 10)
                segmentos_map.append({
                    "lo": min(ini_m, fim_m),
                    "hi": max(ini_m, fim_m),
                    "pista": _limpar_pista(reg_escolhido["sentido"]).upper(),
                    "faixa": normalizar_faixa(reg_escolhido.get("faixa"), "1"),
                    "ensaio": ensaio_val,
                    "entradas": [_montar_linha_889(placa, reg_escolhido, reg_escolhido.get("espessura"), ensaio_val)],
                })

        linhas = []
        for seg in segmentos_map:
            for entrada in seg["entradas"]:
                entrada["qntd"] = len(linhas) + 1
                linhas.append(entrada)
        return linhas

    if cod_proj in ("818", "915"):
        grupos_faixa = {}
        for reg in registros:
            fx = normalizar_faixa(reg.get("faixa"), "1")
            grupos_faixa.setdefault(fx, []).append(reg)

        linhas = []
        for fx in sorted(grupos_faixa.keys(), key=_chave_ordenacao_faixa):
            regs_faixa = grupos_faixa[fx]
            qntd_fx = 1
            for bloco in _gerar_blocos_continuos(regs_faixa, tolerancia_m=5, apenas_continuidade_km=False):
                linhas_bloco, qntd_fx = _processar_bloco_100m(
                    bloco,
                    qntd_fx,
                    passo_m=passo_m,
                    diff_ensaio_m=diff_ensaio_m,
                    estrito_100m=True,
                )
                linhas.extend(linhas_bloco)
        return linhas

    linhas, _ = _processar_bloco_100m(registros, 1, passo_m=passo_m, diff_ensaio_m=diff_ensaio_m, estrito_100m=False)
    return linhas


def _chave_ordenacao_faixa(faixa) -> tuple:
    """Chave de ordenação consistente para faixas: 1, 2, 3..., FS, ACOST., AVI 01, AVI 02..."""
    fx = normalizar_faixa(faixa, "1")
    if fx.isdigit():
        return (0, int(fx), fx)
    if fx == "FS":
        return (1, 0, fx)
    if fx == "ACOST.":
        return (2, 0, fx)
    if fx.startswith("AVI "):
        dig = RE_NON_DIGIT.sub("", fx)
        return (3, int(dig) if dig else 0, fx)
    return (4, 0, fx)


def _organizar_linhas_por_faixa_818_915(linhas, cod_proj: str):
    """Organiza e renumera as linhas da ficha:
    - Para projetos 818 e 915: mantém tudo na mesma lista, agrupado/ordenado por faixa
      (ordenação estável) e com numeração (#) reiniciando em 1 para cada faixa.
    - Para demais projetos: apenas normaliza a faixa e numera sequencialmente 1..N.
    Retorna a lista ordenada de faixas distintas encontradas."""
    for ln in linhas:
        ln["faixa"] = normalizar_faixa(ln.get("faixa"), "1")

    if cod_proj in ("818", "915"):
        linhas.sort(key=lambda ln: _chave_ordenacao_faixa(ln["faixa"]))
        cont_faixa = {}
        faixas_ord = []
        for ln in linhas:
            fx = ln["faixa"]
            if fx not in cont_faixa:
                cont_faixa[fx] = 0
                faixas_ord.append(fx)
            cont_faixa[fx] += 1
            ln["qntd"] = cont_faixa[fx]
        return faixas_ord

    faixas_ord = []
    for pos, ln in enumerate(linhas, start=1):
        ln["qntd"] = pos
        if ln["faixa"] not in faixas_ord:
            faixas_ord.append(ln["faixa"])
    return faixas_ord


def _gerar_nome_saida_com_faixa(nome_saida: str, faixa: str) -> str:
    """Insere o identificador da faixa/cabine no nome do arquivo de saída (.xlsx)."""
    fx_norm = normalizar_faixa(faixa, "1")
    if fx_norm.startswith("AVI "):
        sufixo = fx_norm
    elif fx_norm in ("FS", "ACOST."):
        sufixo = fx_norm.rstrip(".")
    else:
        sufixo = f"FAIXA {fx_norm}"
    sufixo_limpo = sanitizar_nome_arquivo(sufixo)

    base, ext = os.path.splitext(str(nome_saida or "FICHA.xlsx"))
    ext = ext or ".xlsx"
    if base.upper().endswith(" - PREENCHIDO"):
        return f"{base[:-13]} - {sufixo_limpo} - PREENCHIDO{ext}"
    return f"{base} - {sufixo_limpo}{ext}"


def _expandir_tarefas_por_faixa(tarefas):
    """Para projetos 818 e 915 com mais de uma faixa, desdobra a tarefa em uma ficha
    independente para cada faixa (renumerando 1..N em cada ficha e ajustando o nome de saída)."""
    resultado = []
    for t in tarefas:
        linhas = [dict(l) for l in t.get("linhas_planilha", [])]
        if not linhas:
            continue
        cod_proj = _obter_codigo_projeto(t)
        if cod_proj in ("818", "915"):
            grupos = {}
            for ln in linhas:
                fx = normalizar_faixa(ln.get("faixa"), "1")
                ln["faixa"] = fx
                grupos.setdefault(fx, []).append(ln)

            faixas_ord = sorted(grupos.keys(), key=_chave_ordenacao_faixa)
            if len(faixas_ord) > 1:
                for fx in faixas_ord:
                    linhas_fx = []
                    for pos, ln in enumerate(grupos[fx], start=1):
                        copia = dict(ln)
                        copia["qntd"] = pos
                        linhas_fx.append(copia)
                    rot_fx = fx if (fx.startswith("AVI ") or fx in ("FS", "ACOST.")) else f"Faixa {fx}"
                    resultado.append({
                        **t,
                        "saida": _gerar_nome_saida_com_faixa(t["saida"], fx),
                        "linhas_planilha": linhas_fx,
                        "faixa_ficha": rot_fx,
                    })
                continue

        linhas_norm = []
        for pos, ln in enumerate(linhas, start=1):
            copia = dict(ln)
            copia["qntd"] = pos
            linhas_norm.append(copia)
        resultado.append({
            **t,
            "linhas_planilha": linhas_norm,
            "faixa_ficha": "",
        })
    return resultado


# ==============================================================================
# ALINHAMENTO DE FUROS ENTRE 866 (CAMADA INFERIOR) E 889 / 804 (CAMADA SUPERIOR)
# ==============================================================================

def _obter_codigo_projeto(tarefa) -> str:
    return RE_NON_DIGIT.sub("", str(tarefa.get("projeto_tipo") or tarefa.get("codigo_projeto") or "")) or "818"


def _nome_exibicao_tarefa(tarefa) -> str:
    """Retorna o nome legível da ficha (incluindo o código do projeto quando separada de arquivo multi-projeto)."""
    return str(tarefa.get("nome_exib") or os.path.basename(tarefa["doc"]))


def _construir_unidades_ensaio(tarefa_idx: int, linhas, cod_proj: str):
    """Agrupa linhas que representam o mesmo furo (como pares agrupados de 10 cm no projeto 889)."""
    unidades = []
    for linha in linhas:
        est_txt = str(linha.get("estaca_ensaio") or "").strip()
        if not est_txt:
            continue
        try:
            ini_m = parse_km_para_metros(linha["estaca_ini"])
            fim_m = parse_km_para_metros(linha["estaca_fim"])
            ens_m = parse_km_para_metros(est_txt)
        except ValueError:
            continue

        lo, hi = (ini_m, fim_m) if ini_m <= fim_m else (fim_m, ini_m)
        pista = _limpar_pista(linha.get("pista", "")).upper()
        faixa = normalizar_faixa(linha.get("faixa"), "1")
        travada = bool(linha.get("trava_ensaio"))

        if (
            cod_proj in ("889", "804")
            and linha.get("espessura") == '"'
            and unidades
            and unidades[-1]["pista"] == pista
            and unidades[-1]["faixa"] == faixa
            and unidades[-1]["ensaio_m"] == ens_m
        ):
            ant = unidades[-1]
            inter_lo = max(ant["lo"], lo)
            inter_hi = min(ant["hi"], hi)
            if inter_lo <= inter_hi:
                ant["lo"], ant["hi"] = inter_lo, inter_hi
            ant["linhas"].append(linha)
            ant["travada"] = ant["travada"] or travada
            continue

        unidades.append({
            "id": (tarefa_idx, len(unidades)),
            "tarefa_idx": tarefa_idx,
            "pista": pista,
            "faixa": faixa,
            "lo": lo,
            "hi": hi,
            "ensaio_m": ens_m,
            "travada": travada,
            "fixada_alinhamento": False,
            "linhas": [linha],
        })

    return unidades


def _calcular_alvo_alinhamento(u866, usup, tolerancia_m: int):
    """Determina a melhor estaca alinhada dentro da interseção dos trechos da 866 e da 889/804."""
    if u866["pista"] != usup["pista"] or u866["faixa"] != usup["faixa"]:
        return None

    ens_866 = u866["ensaio_m"]
    ens_sup = usup["ensaio_m"]
    dist_orig = abs(ens_866 - ens_sup)
    if dist_orig > tolerancia_m:
        return None

    lo_inter = max(u866["lo"], usup["lo"])
    hi_inter = min(u866["hi"], usup["hi"])
    if lo_inter > hi_inter:
        return None

    if ens_866 == ens_sup:
        return (0, ens_866, 0)

    u866_bloqueada = u866["travada"] or u866["fixada_alinhamento"]
    usup_bloqueada = usup["travada"]

    if not usup_bloqueada and lo_inter <= ens_866 <= hi_inter:
        return (1, ens_866, dist_orig)

    if not u866_bloqueada and lo_inter <= ens_sup <= hi_inter:
        return (2, ens_sup, dist_orig)

    if not u866_bloqueada and not usup_bloqueada:
        primeiro_10 = ((lo_inter + 9) // 10) * 10
        ultimo_10 = (hi_inter // 10) * 10
        if primeiro_10 <= ultimo_10:
            alvo_ideal = (ens_866 + ens_sup) * 0.5
            cand_10 = int(round(alvo_ideal / 10.0) * 10)
            estaca_alvo = max(primeiro_10, min(ultimo_10, cand_10))
        else:
            estaca_alvo = int(round((lo_inter + hi_inter) * 0.5))

        if abs(estaca_alvo - ens_866) <= tolerancia_m and abs(estaca_alvo - ens_sup) <= tolerancia_m:
            desloc = abs(estaca_alvo - ens_866) + abs(estaca_alvo - ens_sup)
            return (3, estaca_alvo, desloc)

    return None


def alinhar_ensaios_866_889_804(tarefas, tolerancia_m: int = TOLERANCIA_ALINHAMENTO_M) -> int:
    """Alinha estacas de ensaio próximas entre fichas 866 (camada inferior) e 889/804 (camada superior)."""
    for tarefa in tarefas:
        tarefa["alinhados_count"] = 0
        for linha in tarefa["linhas_planilha"]:
            if "estaca_ensaio_orig" not in linha:
                linha["estaca_ensaio_orig"] = linha.get("estaca_ensaio", "")
            linha["estaca_ensaio"] = linha["estaca_ensaio_orig"]
            linha["alinhado_com_866"] = False

    indices_866 = [i for i, t in enumerate(tarefas) if _obter_codigo_projeto(t) == "866"]
    indices_sup = [i for i, t in enumerate(tarefas) if _obter_codigo_projeto(t) in ("889", "804")]

    if not indices_866 or not indices_sup:
        return 0

    unidades_866 = []
    estacas_usadas_866 = {}
    for idx_866 in indices_866:
        unids = _construir_unidades_ensaio(idx_866, tarefas[idx_866]["linhas_planilha"], "866")
        unidades_866.extend(unids)
        estacas_usadas_866[idx_866] = Counter((u["pista"], u["faixa"], u["ensaio_m"]) for u in unids)

    total_pares_alinhados = 0

    for idx_sup in indices_sup:
        cod_sup = _obter_codigo_projeto(tarefas[idx_sup])
        unidades_sup = _construir_unidades_ensaio(idx_sup, tarefas[idx_sup]["linhas_planilha"], cod_sup)
        if not unidades_sup:
            continue

        estacas_usadas_sup = Counter((u["pista"], u["faixa"], u["ensaio_m"]) for u in unidades_sup)

        candidatos = []
        for u866 in unidades_866:
            for usup in unidades_sup:
                res = _calcular_alvo_alinhamento(u866, usup, tolerancia_m)
                if res is not None:
                    prioridade, estaca_alvo, desloc_total = res
                    dist_orig = abs(u866["ensaio_m"] - usup["ensaio_m"])
                    candidatos.append((dist_orig, prioridade, desloc_total, u866, usup))

        candidatos.sort(key=lambda item: (item[0], item[1], item[2]))

        usados_866_nesta_sup = set()
        usados_sup = set()

        for _, _, _, u866, usup in candidatos:
            if u866["id"] in usados_866_nesta_sup or usup["id"] in usados_sup:
                continue

            res = _calcular_alvo_alinhamento(u866, usup, tolerancia_m)
            if res is None:
                continue
            _, estaca_alvo, _ = res

            chave_sup_nova = (usup["pista"], usup["faixa"], estaca_alvo)
            chave_sup_ant = (usup["pista"], usup["faixa"], usup["ensaio_m"])
            chave_866_nova = (u866["pista"], u866["faixa"], estaca_alvo)
            chave_866_ant = (u866["pista"], u866["faixa"], u866["ensaio_m"])
            usadas_desta_866 = estacas_usadas_866[u866["tarefa_idx"]]

            if estaca_alvo != usup["ensaio_m"] and estacas_usadas_sup[chave_sup_nova] > 0:
                continue
            if estaca_alvo != u866["ensaio_m"] and usadas_desta_866[chave_866_nova] > 0:
                continue

            estaca_fmt = formatar_km(estaca_alvo)

            if estaca_alvo != usup["ensaio_m"]:
                estacas_usadas_sup[chave_sup_ant] -= 1
                estacas_usadas_sup[chave_sup_nova] += 1
                usup["ensaio_m"] = estaca_alvo
            for linha in usup["linhas"]:
                linha["estaca_ensaio"] = estaca_fmt
                linha["alinhado_com_866"] = True

            if estaca_alvo != u866["ensaio_m"]:
                usadas_desta_866[chave_866_ant] -= 1
                usadas_desta_866[chave_866_nova] += 1
                u866["ensaio_m"] = estaca_alvo
            for linha in u866["linhas"]:
                linha["estaca_ensaio"] = estaca_fmt
                linha["alinhado_com_866"] = True

            u866["fixada_alinhamento"] = True
            usados_866_nesta_sup.add(u866["id"])
            usados_sup.add(usup["id"])
            total_pares_alinhados += 1

    for tarefa in tarefas:
        tarefa["alinhados_count"] = sum(
            1 for linha in tarefa["linhas_planilha"] if linha.get("alinhado_com_866")
        )

    return total_pares_alinhados


# ==============================================================================
# GRAVAÇÃO DE PLANILHA (COM MARCAÇÃO À DIREITA DO ENCARREGADO) E CONVERSÃO PDF
# ==============================================================================

def _construir_mapas_mescladas(ws):
    """Pré-calcula mapas O(1) para redirecionamento de células mescladas e última coluna mesclada."""
    mapa_topo = {}
    mapa_max_col = {}
    for rng in ws.merged_cells.ranges:
        top_left = (rng.min_row, rng.min_col)
        max_col = rng.max_col
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                mapa_topo[(r, c)] = top_left
                mapa_max_col[(r, c)] = max_col
    return mapa_topo, mapa_max_col


def _escrever_celula_segura(ws, row_idx: int, col_idx: int, valor, number_format: str = None, mapa_mescladas=None):
    """Escreve em células normais ou mescladas redirecionando para a célula principal."""
    if mapa_mescladas is not None:
        target_row, target_col = mapa_mescladas.get((row_idx, col_idx), (row_idx, col_idx))
    else:
        target_row, target_col = row_idx, col_idx
        if isinstance(ws.cell(row_idx, col_idx), openpyxl.cell.cell.MergedCell):
            for rng in ws.merged_cells.ranges:
                if rng.min_row <= row_idx <= rng.max_row and rng.min_col <= col_idx <= rng.max_col:
                    target_row, target_col = rng.min_row, rng.min_col
                    break

    celula_destino = ws.cell(target_row, target_col)
    celula_destino.value = valor
    if number_format:
        celula_destino.number_format = number_format


def _ler_celula_segura(ws, row_idx: int, col_idx: int, mapa_mescladas=None) -> str:
    if mapa_mescladas is not None:
        r_t, c_t = mapa_mescladas.get((row_idx, col_idx), (row_idx, col_idx))
        return str(ws.cell(r_t, c_t).value or "")
    return str(ws.cell(row_idx, col_idx).value or "")


def _marcar_projeto_no_bloco(ws, row_idx: int, col_ini: int, col_fim: int, proj_alvo: str, mapa_mescladas=None):
    """Marca com ( X ) apenas o projeto selecionado dentro da faixa de colunas do quadro."""
    for col_idx in range(col_ini, col_fim + 1):
        val = str(ws.cell(row_idx, col_idx).value or "")
        if not val.strip():
            continue

        m_mesma = RE_PROJ_COD.search(val)
        if m_mesma and "(" in val and ")" in val:
            marca = "( X )" if m_mesma.group(1) == proj_alvo else "(   )"
            _escrever_celula_segura(ws, row_idx, col_idx, RE_CHECKBOX_VAZIO.sub(marca, val), mapa_mescladas=mapa_mescladas)
            continue

        if RE_CHECKBOX_VAZIO.fullmatch(val.strip()):
            prev_val = _ler_celula_segura(ws, row_idx, max(col_ini, col_idx - 1), mapa_mescladas)
            m_adj = RE_PROJ_COD.search(prev_val)
            if not m_adj and col_idx + 1 <= col_fim:
                next_val = _ler_celula_segura(ws, row_idx, col_idx + 1, mapa_mescladas)
                m_adj = RE_PROJ_COD.search(next_val)
            if m_adj:
                marca = "( X )" if m_adj.group(1) == proj_alvo else "(   )"
                _escrever_celula_segura(ws, row_idx, col_idx, marca, mapa_mescladas=mapa_mescladas)


def _normalizar_sem_acento(texto: str) -> str:
    """Remove acentos e converte o texto para maiúsculas ASCII para comparação robusta."""
    nfd = unicodedata.normalize("NFD", str(texto or ""))
    sem_acentos = "".join(ch for ch in nfd if unicodedata.category(ch) != "Mn")
    return sem_acentos.upper()


def _extrair_tokens_encarregado(texto: str):
    """Retorna os tokens relevantes de um nome de encarregado, removendo stopwords e símbolos."""
    limpo = RE_CHECKBOX_GERAL.sub(" ", _normalizar_sem_acento(texto))
    return [
        tok for tok in RE_PALAVRAS_ALFANUM.findall(limpo)
        if tok not in STOPWORDS_ENCARREGADO and (len(tok) >= 2 or tok.isdigit())
    ]


_PALAVRAS_BLOQUEIO_ENCARREGADO = {
    "DATA", "PROJETO", "PROJ", "FICHA", "ENSAIO", "PRODUCAO", "NORMA", "PROC",
    "IBR", "ROD", "RODOVIA", "CONTRATO", "CONCESSIONARIA", "LABORATORIO",
    "PISTA", "FAIXA", "SENTIDO", "PLACA", "ESTACA", "INICIAL", "FINAL",
    "ESPESSURA", "QNTD", "QTD", "ITEM", "818", "889", "804", "915", "866",
    "GAP", "EGL", "RAP", "BASE", "NEGRA", "OBSERVACAO", "OBSERVACOES",
}


def _pontuar_correspondencia_encarregado(texto_celula: str, tokens_alvo):
    """Retorna tupla de pontuação (nivel, qtd_comuns, -diferenca_tokens) ou (0, 0, 0) se não corresponder."""
    if not tokens_alvo:
        return (0, 0, 0)
    tokens_cel = _extrair_tokens_encarregado(texto_celula)
    if not tokens_cel:
        return (0, 0, 0)
    if any(tok in _PALAVRAS_BLOQUEIO_ENCARREGADO for tok in tokens_cel):
        return (0, 0, 0)

    if tokens_cel == tokens_alvo:
        return (4, len(tokens_alvo), 0)

    set_cel = set(tokens_cel)
    set_alvo = set(tokens_alvo)
    diff = abs(len(set_cel) - len(set_alvo))

    if set_alvo.issubset(set_cel):
        return (3, len(set_alvo), -diff)
    if set_cel.issubset(set_alvo):
        return (2, len(set_cel), -diff)

    comuns_longos = [t for t in (set_cel & set_alvo) if len(t) >= 4]
    if comuns_longos:
        return (1, len(comuns_longos), -diff)

    return (0, 0, 0)


def _eh_celula_caixa_x(texto: str) -> bool:
    """Identifica se o conteúdo de uma célula é uma caixa de marcação vazia, com X ou parênteses/colchetes."""
    s = str(texto or "").strip()
    if not s:
        return True
    if RE_CHECKBOX_GERAL.fullmatch(s):
        return True
    return s.upper() in ("X", "(X)", "[X]")


def _aplicar_marca_na_celula_caixa(ws, r: int, c: int, marcar: bool, mapa_mescladas=None):
    """Marca ou desmarca X em uma célula-caixa (preservando '()' ou '[]' se existirem)."""
    atual = _ler_celula_segura(ws, r, c, mapa_mescladas).strip()
    m_chk = RE_CHECKBOX_GERAL.fullmatch(atual)
    if m_chk:
        g1, g2 = m_chk.group(1), m_chk.group(2)
        novo = f"{g1} X {g2}" if marcar else f"{g1}   {g2}"
        _escrever_celula_segura(ws, r, c, novo, mapa_mescladas=mapa_mescladas)
    else:
        _escrever_celula_segura(ws, r, c, "X" if marcar else None, mapa_mescladas=mapa_mescladas)


def _celulas_logicas_linha(ws, r: int, col_ini: int, col_fim: int, mapa_mescladas=None, mapa_max_col=None):
    """Lista células lógicas (respeitando mesclagens) em uma linha dentro de [col_ini, col_fim]."""
    itens = []
    vistos = set()
    c = col_ini
    while c <= col_fim:
        topo = mapa_mescladas.get((r, c), (r, c)) if mapa_mescladas is not None else (r, c)
        c_min = topo[1]
        c_max = mapa_max_col.get((r, c), c) if mapa_max_col is not None else c
        if topo not in vistos:
            vistos.add(topo)
            itens.append({
                "r": topo[0],
                "c_min": c_min,
                "c_max": c_max,
                "val": str(ws.cell(topo[0], topo[1]).value or ""),
            })
        c = max(c + 1, c_max + 1)
    return itens


def _marcar_multiplos_checkboxes_celula(texto: str, tokens_alvo):
    """Quando uma única célula contém várias opções (ex: 'NOME1 ( )   NOME2 ( )'),
    prioriza SEMPRE a caixa à DIREITA de cada nome (texto antes do checkbox)."""
    matches = list(RE_CHECKBOX_GERAL.finditer(texto))
    if len(matches) < 2:
        return None

    scores_antes = []
    for i, m in enumerate(matches):
        ini_seg = matches[i - 1].end() if i > 0 else 0
        seg = texto[ini_seg : m.start()]
        scores_antes.append(_pontuar_correspondencia_encarregado(seg, tokens_alvo))

    max_a = max(scores_antes)
    if max_a[0] > 0:
        idx_alvo = scores_antes.index(max_a)
    else:
        scores_depois = []
        for i, m in enumerate(matches):
            fim_seg = matches[i + 1].start() if i + 1 < len(matches) else len(texto)
            seg = texto[m.end() : fim_seg]
            scores_depois.append(_pontuar_correspondencia_encarregado(seg, tokens_alvo))
        max_d = max(scores_depois)
        if max_d[0] <= 0:
            return None
        idx_alvo = scores_depois.index(max_d)

    partes = []
    cursor = 0
    for i, m in enumerate(matches):
        partes.append(texto[cursor : m.start()])
        g1, g2 = m.group(1), m.group(2)
        partes.append(f"{g1} X {g2}" if i == idx_alvo else f"{g1}   {g2}")
        cursor = m.end()
    partes.append(texto[cursor:])
    return "".join(partes)


def _eh_celula_nome_encarregado(texto: str) -> bool:
    """Retorna True se o texto parece um nome de encarregado (e não um rótulo de cabeçalho ou caixa)."""
    s = str(texto or "").strip()
    if not s or _eh_celula_caixa_x(s) or RE_EQUIPE_ROTULO_EXATO.match(s) or _eh_rotulo_outro_campo(s):
        return False
    tokens = _extrair_tokens_encarregado(s)
    if not tokens:
        return False
    return not any(tok in _PALAVRAS_BLOQUEIO_ENCARREGADO for tok in tokens)


def _marcar_encarregado_no_bloco(ws, quadro, equipe_alvo: str, mapa_mescladas=None, mapa_max_col=None) -> bool:
    """Localiza o nome do encarregado no cabeçalho do quadro e marca X na caixa
    imediatamente à DIREITA do nome correspondente, sem escrever na frente de EQUIPE."""
    tokens_alvo = _extrair_tokens_encarregado(equipe_alvo)
    if not tokens_alvo:
        return False

    col_ini = quadro["col_ini"]
    col_fim = quadro["col_fim"]
    col_fim_busca = min(ws.max_column or col_fim, col_fim + 1)
    linha_proj = quadro["linha_proj"]
    linha_data = quadro.get("linha_data")
    col_data = quadro.get("col_data")
    linha_cab_fim = quadro.get("linha_cabecalho_fim", max(1, quadro["linha_inicio_dados"] - 2))

    melhor = None
    for r in range(1, linha_cab_fim + 1):
        if r == linha_proj:
            continue

        celulas = _celulas_logicas_linha(ws, r, col_ini, col_fim_busca, mapa_mescladas, mapa_max_col)
        for idx_c, cel in enumerate(celulas):
            val = cel["val"].strip()
            if not val:
                continue

            matches_chk = list(RE_CHECKBOX_GERAL.finditer(val))
            if len(matches_chk) >= 2:
                novo_txt = _marcar_multiplos_checkboxes_celula(val, tokens_alvo)
                if novo_txt is not None:
                    cand = ((5, 1, 0), 3, "multi_celula", (cel["r"], cel["c_min"], novo_txt))
                    if melhor is None or cand[:2] > melhor[:2]:
                        melhor = cand
                continue

            if len(matches_chk) == 1 and not RE_CHECKBOX_GERAL.fullmatch(val):
                score = _pontuar_correspondencia_encarregado(val, tokens_alvo)
                if score[0] > 0:
                    cand = (score, 2, "checkbox_mesma_celula", (r, cel, celulas))
                    if melhor is None or cand[:2] > melhor[:2]:
                        melhor = cand
                continue

            if not RE_CHECKBOX_GERAL.search(val) and not RE_EQUIPE_ROTULO_EXATO.match(val):
                score = _pontuar_correspondencia_encarregado(val, tokens_alvo)
                if score[0] > 0:
                    cand = (score, 1, "celula_adjacente", (r, idx_c, celulas))
                    if melhor is None or cand[:2] > melhor[:2]:
                        melhor = cand

    if melhor is None:
        return False

    _, _, tipo, dados = melhor

    if tipo == "multi_celula":
        r_alvo, c_alvo, novo_txt = dados
        _escrever_celula_segura(ws, r_alvo, c_alvo, novo_txt, mapa_mescladas=mapa_mescladas)
        return True

    if tipo == "checkbox_mesma_celula":
        r_alvo, cel_alvo, celulas_linha = dados
        linhas_limpar = [r_alvo]
        for r_viz in (r_alvo - 1, r_alvo + 1):
            if 1 <= r_viz <= linha_cab_fim and r_viz != linha_proj:
                cels_viz = _celulas_logicas_linha(ws, r_viz, col_ini, col_fim_busca, mapa_mescladas, mapa_max_col)
                if any(
                    len(RE_CHECKBOX_GERAL.findall(c_v["val"])) == 1 and _eh_celula_nome_encarregado(c_v["val"])
                    for c_v in cels_viz
                ):
                    linhas_limpar.append(r_viz)

        for r_l in linhas_limpar:
            cels_l = celulas_linha if r_l == r_alvo else _celulas_logicas_linha(ws, r_l, col_ini, col_fim_busca, mapa_mescladas, mapa_max_col)
            for c_item in cels_l:
                v_i = c_item["val"]
                if len(RE_CHECKBOX_GERAL.findall(v_i)) == 1 and _eh_celula_nome_encarregado(v_i):
                    eh_alvo = (c_item["r"] == cel_alvo["r"] and c_item["c_min"] == cel_alvo["c_min"])
                    novo_v = RE_CHECKBOX_GERAL.sub(
                        (lambda m: f"{m.group(1)} X {m.group(2)}") if eh_alvo else (lambda m: f"{m.group(1)}   {m.group(2)}"),
                        v_i,
                    )
                    _escrever_celula_segura(ws, c_item["r"], c_item["c_min"], novo_v, mapa_mescladas=mapa_mescladas)
        return True

    # Layout C: a caixa de marcação da equipe fica SEMPRE à DIREITA do nome do encarregado
    r_alvo, idx_alvo, celulas_linha = dados
    n_cels = len(celulas_linha)

    caixa_alvo = None
    if idx_alvo + 1 < n_cels:
        cand_dir = celulas_linha[idx_alvo + 1]
        eh_celula_data = (linha_data == cand_dir["r"] and col_data is not None and cand_dir["c_min"] <= col_data <= cand_dir["c_max"])
        if not eh_celula_data and _eh_celula_caixa_x(cand_dir["val"]):
            caixa_alvo = cand_dir

    if caixa_alvo is None:
        c_prox = celulas_linha[idx_alvo]["c_max"] + 1
        if c_prox <= (ws.max_column or c_prox):
            topo_p = mapa_mescladas.get((r_alvo, c_prox), (r_alvo, c_prox)) if mapa_mescladas is not None else (r_alvo, c_prox)
            val_p = _ler_celula_segura(ws, topo_p[0], topo_p[1], mapa_mescladas)
            if _eh_celula_caixa_x(val_p):
                caixa_alvo = {"r": topo_p[0], "c_min": topo_p[1], "c_max": c_prox, "val": val_p}

    if caixa_alvo is None:
        return False

    for r_l in range(max(1, r_alvo - 3), min(linha_cab_fim, r_alvo + 3) + 1):
        if r_l == linha_proj:
            continue
        cels_l = celulas_linha if r_l == r_alvo else _celulas_logicas_linha(ws, r_l, col_ini, col_fim_busca, mapa_mescladas, mapa_max_col)
        for i, cel_nome in enumerate(cels_l[:-1]):
            if not _eh_celula_nome_encarregado(cel_nome["val"]):
                continue
            cx = cels_l[i + 1]
            if cx["r"] == caixa_alvo["r"] and cx["c_min"] == caixa_alvo["c_min"]:
                continue
            eh_cel_data = (linha_data == cx["r"] and col_data is not None and cx["c_min"] <= col_data <= cx["c_max"])
            if not eh_cel_data and _eh_celula_caixa_x(cx["val"]) and cx["val"].strip():
                _aplicar_marca_na_celula_caixa(ws, cx["r"], cx["c_min"], False, mapa_mescladas=mapa_mescladas)

    _aplicar_marca_na_celula_caixa(ws, caixa_alvo["r"], caixa_alvo["c_min"], True, mapa_mescladas=mapa_mescladas)
    return True


def _detectar_quadros_na_aba(ws, mapa_max_col=None):
    """Detecta todos os quadros dispostos lado a lado (da esquerda para a direita) na mesma aba,
    cada um com capacidade exata de 21 linhas (LINHAS_POR_QUADRO = 21)."""
    max_r = ws.max_row or 60
    max_c = ws.max_column or 100

    grid = list(ws.iter_rows(min_row=1, max_row=max_r, min_col=1, max_col=max_c, values_only=True))

    def _valor_celula(r: int, c: int) -> str:
        if 1 <= r <= len(grid) and 1 <= c <= len(grid[r - 1]):
            v = grid[r - 1][c - 1]
            return "" if v is None else str(v)
        return ""

    ancoras_placa = []
    for r_idx, row_vals in enumerate(grid, start=1):
        for c_idx, v in enumerate(row_vals, start=1):
            if v is None:
                continue
            val = str(v).strip().upper()
            if val == "PLACA" or RE_PLACA_HDR.fullmatch(val):
                ancoras_placa.append((r_idx, c_idx))

    if not ancoras_placa:
        return [{
            "col_ini": 2,
            "col_fim": 17,
            "cols_map": {
                "qntd": 2, "placa": 3, "estaca_ini": 4, "estaca_fim": 5,
                "pista": 6, "faixa": 7, "espessura": 8, "estaca_ensaio": 10,
            },
            "col_data": 14,
            "linha_data": 4,
            "linha_cabecalho_fim": 10,
            "linha_proj": 10,
            "linha_inicio_dados": 13,
            "capacidade": LINHAS_POR_QUADRO,
        }]

    ancoras_placa.sort()
    quadros = []

    for row_placa, col_placa in ancoras_placa:
        col_ini = max(1, col_placa - 2)
        col_fim = col_placa + 16
        for r_other, c_other in ancoras_placa:
            if abs(r_other - row_placa) <= 3 and c_other > col_placa:
                col_fim = min(col_fim, c_other - 2)

        cols_map = {}
        for r_hdr in (row_placa, row_placa + 1):
            if r_hdr > max_r:
                continue
            for c in range(col_ini, col_fim + 1):
                txt = _valor_celula(r_hdr, c).strip().upper()
                if not txt:
                    continue
                if "QNTD" in txt or "QTD" in txt or "ITEM" in txt:
                    cols_map.setdefault("qntd", c)
                elif "PLACA" in txt:
                    cols_map.setdefault("placa", c)
                elif "INICIAL" in txt or "INI" in txt:
                    cols_map.setdefault("estaca_ini", c)
                elif "FINAL" in txt or "FIM" in txt:
                    cols_map.setdefault("estaca_fim", c)
                elif "PISTA" in txt or "SENTIDO" in txt:
                    cols_map.setdefault("pista", c)
                elif "FAIXA" in txt or RE_CABINE_HDR.search(txt):
                    cols_map.setdefault("faixa", c)
                elif "ESPESSURA" in txt or txt.startswith("ESP"):
                    cols_map.setdefault("espessura", c)
                elif "ENSAIO" in txt or "EXTRA" in txt:
                    cols_map.setdefault("estaca_ensaio", c)

        cp = cols_map.get("placa", col_placa)
        cols_map.setdefault("qntd", max(1, cp - 1))
        cols_map.setdefault("placa", cp)
        cols_map.setdefault("estaca_ini", cp + 1)
        cols_map.setdefault("estaca_fim", cp + 2)
        cols_map.setdefault("pista", cp + 3)
        cols_map.setdefault("faixa", cp + 4)
        cols_map.setdefault("espessura", cp + 5)
        cols_map.setdefault("estaca_ensaio", cp + 7)

        txt_sub = " ".join(_valor_celula(row_placa + 1, c).upper() for c in range(col_ini, col_fim + 1))
        linha_inicio_dados = row_placa + 2 if ("INICIAL" in txt_sub or "FINAL" in txt_sub) else row_placa + 1

        linha_proj = max(1, row_placa - 2)
        for cand_p in range(max(1, row_placa - 6), row_placa):
            txt_p = " ".join(_valor_celula(cand_p, c) for c in range(col_ini, col_fim + 1))
            if RE_PROJ_COD.search(txt_p):
                linha_proj = cand_p
                break

        linha_data = max(1, linha_proj - 6)
        col_data = cp + 11
        for cand_d in range(max(1, linha_proj - 8), linha_proj):
            for c in range(col_ini, col_fim + 1):
                if "DATA" in _valor_celula(cand_d, c).strip().upper():
                    linha_data = cand_d
                    if mapa_max_col is not None:
                        c_busca = mapa_max_col.get((cand_d, c), c) + 1
                    else:
                        c_busca = c + 1
                        for rng in ws.merged_cells.ranges:
                            if rng.min_row <= cand_d <= rng.max_row and rng.min_col <= c <= rng.max_col:
                                c_busca = rng.max_col + 1
                                break
                    if c_busca <= col_fim:
                        col_data = c_busca
                    break

        quadros.append({
            "col_ini": col_ini,
            "col_fim": col_fim,
            "cols_map": cols_map,
            "col_data": col_data,
            "linha_data": linha_data,
            "linha_cabecalho_fim": max(1, row_placa - 1),
            "linha_proj": linha_proj,
            "linha_inicio_dados": linha_inicio_dados,
            "capacidade": LINHAS_POR_QUADRO,
        })

    return quadros


def salvar_planilha_final(
    caminho_xlsx: str,
    caminho_saida: str,
    data_producao,
    codigo_projeto,
    espessura_global,
    lin_planilha,
    projeto_tipo="818",
    ajustar_area_impressao_preenchida: bool = False,
    equipe: str = "",
):
    wb = openpyxl.load_workbook(caminho_xlsx)
    try:
        nome_aba_ficha = next((nome for nome in wb.sheetnames if nome.startswith("Ficha de Ensaio Produção")), None)
        if not nome_aba_ficha:
            raise ValueError("Nenhuma aba 'Ficha de Ensaio Produção' foi encontrada na planilha modelo.")

        ws = wb[nome_aba_ficha]
        mapa_mescladas, mapa_max_col = _construir_mapas_mescladas(ws)
        quadros = _detectar_quadros_na_aba(ws, mapa_max_col=mapa_max_col)
        proj_alvo = RE_NON_DIGIT.sub("", str(codigo_projeto or projeto_tipo)) or "818"
        equipe_limpa = normalizar_equipe(equipe)

        capacidade_total_aba = len(quadros) * LINHAS_POR_QUADRO
        if len(lin_planilha) > capacidade_total_aba:
            raise ValueError(
                f"A quantidade de linhas ({len(lin_planilha)}) excede a capacidade total "
                f"dos {len(quadros)} quadro(s) na mesma aba ({capacidade_total_aba} linhas, "
                f"{LINHAS_POR_QUADRO} por quadro).\n"
                "Adicione mais quadros à direita na aba 'Ficha de Ensaio Produção' do modelo."
            )

        idx_item = 0
        quadros_preenchidos = []
        for quadro in quadros:
            if idx_item >= len(lin_planilha):
                break

            quadros_preenchidos.append(quadro)
            cmap = quadro["cols_map"]

            if data_producao and quadro["linha_data"]:
                _escrever_celula_segura(ws, quadro["linha_data"], quadro["col_data"], data_producao, mapa_mescladas=mapa_mescladas)

            # Marca apenas X na caixa à DIREITA do nome do encarregado
            if equipe_limpa:
                _marcar_encarregado_no_bloco(
                    ws,
                    quadro,
                    equipe_limpa,
                    mapa_mescladas=mapa_mescladas,
                    mapa_max_col=mapa_max_col,
                )

            _marcar_projeto_no_bloco(ws, quadro["linha_proj"], quadro["col_ini"], quadro["col_fim"], proj_alvo, mapa_mescladas=mapa_mescladas)

            bloco = lin_planilha[idx_item : idx_item + LINHAS_POR_QUADRO]
            idx_item += len(bloco)

            for i, item in enumerate(bloco):
                r = quadro["linha_inicio_dados"] + i
                _escrever_celula_segura(ws, r, cmap["qntd"], item["qntd"], mapa_mescladas=mapa_mescladas)
                _escrever_celula_segura(ws, r, cmap["placa"], item["placa"], mapa_mescladas=mapa_mescladas)
                _escrever_celula_segura(ws, r, cmap["estaca_ini"], item["estaca_ini"], "@", mapa_mescladas)
                _escrever_celula_segura(ws, r, cmap["estaca_fim"], item["estaca_fim"], "@", mapa_mescladas)
                _escrever_celula_segura(ws, r, cmap["pista"], item["pista"], mapa_mescladas=mapa_mescladas)
                _escrever_celula_segura(ws, r, cmap["faixa"], normalizar_faixa(item.get("faixa"), "1"), "@", mapa_mescladas)

                esp_final = item["espessura"] if item["espessura"] is not None else espessura_global
                if esp_final == '"':
                    _escrever_celula_segura(ws, r, cmap["espessura"], '"', "@", mapa_mescladas)
                elif esp_final is not None:
                    _escrever_celula_segura(ws, r, cmap["espessura"], float(esp_final), "0.0", mapa_mescladas)

                est_ensaio_val = item.get("estaca_ensaio") or ""
                _escrever_celula_segura(ws, r, cmap["estaca_ensaio"], est_ensaio_val or None, "@", mapa_mescladas)

        if ajustar_area_impressao_preenchida and quadros_preenchidos:
            primeiro_q, ultimo_q = quadros_preenchidos[0], quadros_preenchidos[-1]
            col_min, col_max = primeiro_q["col_ini"], ultimo_q["col_fim"]

            for rng in ws.merged_cells.ranges:
                if ultimo_q["col_ini"] <= rng.min_col <= ultimo_q["col_fim"] and rng.max_col > col_max:
                    col_max = rng.max_col

            row_max = ws.max_row or (ultimo_q["linha_inicio_dados"] + LINHAS_POR_QUADRO + 8)
            ws.print_area = f"{get_column_letter(col_min)}1:{get_column_letter(col_max)}{row_max}"
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth = len(quadros_preenchidos)
            ws.page_setup.fitToHeight = 1

        wb.save(caminho_saida)
        return len(lin_planilha), nome_aba_ficha
    finally:
        wb.close()


def obter_impressoras_disponiveis():
    """Retorna (impressora_padrao, lista_impressoras) no Windows via win32print, com fallback seguro."""
    padrao = ""
    lista = []
    with suppress(Exception):
        import win32print

        with suppress(Exception):
            padrao = str(win32print.GetDefaultPrinter() or "").strip()

        flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
        for item in win32print.EnumPrinters(flags):
            nome = str(item[2] or "").strip() if len(item) > 2 else ""
            if nome and nome not in lista:
                lista.append(nome)

    if padrao and padrao not in lista:
        lista.insert(0, padrao)
    elif padrao and lista and lista[0] != padrao:
        lista.remove(padrao)
        lista.insert(0, padrao)

    return padrao, lista


class ExcelPdfConverterSession:
    """Gerencia uma única instância do Excel COM (ou fallback LibreOffice) para exportação PDF e impressão direta."""

    def __init__(self):
        self.excel = None
        self.com_inicializado = False
        self.com_disponivel = False
        self.erro_init = ""

    def __enter__(self):
        try:
            import pythoncom
            import win32com.client

            pythoncom.CoInitialize()
            self.com_inicializado = True
            self.excel = win32com.client.DispatchEx("Excel.Application")
            self.excel.Visible = False
            self.excel.DisplayAlerts = False
            self.com_disponivel = True
        except Exception as e:
            self.erro_init = f"{e}\n\n{traceback.format_exc()}"
            self.com_disponivel = False
        return self

    def converter(self, caminho_xlsx: str, aba_nome: str, caminho_pdf: str):
        erro_detalhe = self.erro_init
        if self.com_disponivel and self.excel is not None:
            wb = None
            try:
                wb = self.excel.Workbooks.Open(os.path.abspath(caminho_xlsx), ReadOnly=True)
                ws = wb.Worksheets(aba_nome)
                ws.ExportAsFixedFormat(0, os.path.abspath(caminho_pdf))
                wb.Close(False)
                return True, ""
            except Exception as e:
                erro_detalhe = f"{e}\n\n{traceback.format_exc()}"
                if wb is not None:
                    with suppress(Exception):
                        wb.Close(False)

        libreoffice_path = shutil.which("libreoffice") or shutil.which("soffice")
        if libreoffice_path:
            temp_out_dir = os.path.dirname(os.path.abspath(caminho_pdf))
            try:
                subprocess.run(
                    [
                        libreoffice_path,
                        "--headless",
                        "--convert-to",
                        "pdf",
                        "--outdir",
                        temp_out_dir,
                        os.path.abspath(caminho_xlsx),
                    ],
                    check=True,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )
                base_pdf = os.path.splitext(os.path.basename(caminho_xlsx))[0] + ".pdf"
                gerado_pdf = os.path.join(temp_out_dir, base_pdf)
                if os.path.exists(gerado_pdf):
                    if os.path.abspath(gerado_pdf) != os.path.abspath(caminho_pdf):
                        os.replace(gerado_pdf, caminho_pdf)
                    return True, ""
            except Exception as e_lo:
                erro_detalhe += f"\n\nLibreOffice fallback falhou: {e_lo}"

        return False, erro_detalhe

    def imprimir(self, caminho_xlsx: str, aba_nome: str, copias: int = 1, impressora: str = ""):
        """Envia a aba preenchida diretamente para a impressora sem gerar PDF."""
        erro_detalhe = self.erro_init
        qtd_copias = max(1, int(copias or 1))
        caminho_abs = os.path.abspath(caminho_xlsx)
        impressora_alvo = str(impressora or "").strip()

        if self.com_disponivel and self.excel is not None:
            wb = None
            padrao_anterior = None
            trocou_padrao = False
            try:
                if impressora_alvo:
                    with suppress(Exception):
                        import win32print

                        padrao_atual = str(win32print.GetDefaultPrinter() or "").strip()
                        if padrao_atual != impressora_alvo:
                            win32print.SetDefaultPrinter(impressora_alvo)
                            padrao_anterior = padrao_atual
                            trocou_padrao = True

                wb = self.excel.Workbooks.Open(caminho_abs, ReadOnly=True)
                ws = wb.Worksheets(aba_nome)
                ws.PrintOut(Copies=qtd_copias)
                wb.Close(False)
                return True, ""
            except Exception as e:
                erro_detalhe = f"{e}\n\n{traceback.format_exc()}"
                if wb is not None:
                    with suppress(Exception):
                        wb.Close(False)
            finally:
                if trocou_padrao and padrao_anterior:
                    with suppress(Exception):
                        import win32print

                        win32print.SetDefaultPrinter(padrao_anterior)

        libreoffice_path = shutil.which("libreoffice") or shutil.which("soffice")
        if libreoffice_path:
            try:
                cmd = (
                    [libreoffice_path, "--headless", "--pt", impressora_alvo, caminho_abs]
                    if impressora_alvo
                    else [libreoffice_path, "--headless", "-p", caminho_abs]
                )
                for _ in range(qtd_copias):
                    subprocess.run(
                        cmd,
                        check=True,
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL,
                    )
                return True, ""
            except Exception as e_lo:
                erro_detalhe += f"\n\nLibreOffice impressão falhou: {e_lo}"

        if hasattr(os, "startfile"):
            try:
                for _ in range(qtd_copias):
                    os.startfile(caminho_abs, "print")
                return True, ""
            except Exception as e_st:
                erro_detalhe += f"\n\nImpressão via sistema falhou: {e_st}"

        return False, erro_detalhe

    def __exit__(self, exc_type, exc_val, exc_tb):
        if self.excel is not None:
            with suppress(Exception):
                self.excel.Quit()
        if self.com_inicializado:
            with suppress(Exception):
                import pythoncom
                pythoncom.CoUninitialize()
# === FIM DA PARTE 2 ===
# === INÍCIO DA PARTE 3 ===
# ==============================================================================
# INTERFACE: JANELA DE AJUDA / CRITÉRIOS (TEMA DARK)
# ==============================================================================

def abrir_janela_criterios(parent):
    pop = tk.Toplevel(parent)
    pop.title("Critérios de Amostragem — PROC–IBR–ROD 101/2020")
    pop.geometry("620x520")
    pop.configure(bg=TEMA["bg"])
    pop.resizable(False, False)
    pop.grab_set()

    criar_cabecalho_modulo(
        pop,
        "Critérios de Cálculo e Alinhamento",
        "Regras aplicadas automaticamente na geração das fichas",
    )

    rodape = tk.Frame(pop, bg=TEMA["bg_status"], pady=10, padx=16)
    rodape.pack(side="bottom", fill="x")
    criar_botao(
        rodape,
        "Entendi",
        pop.destroy,
        bg=TEMA["azul"],
        fg="#FFFFFF",
        padx=24,
        pady=7,
    ).pack(side="right")

    card_ext, card = criar_card(pop, padx=18, pady=14)
    card_ext.pack(fill="both", expand=True, padx=16, pady=(12, 12))

    itens = (
        ("818 GAP e 915 GAP+RAP", "Subtrechos exatos de 100 m separados por faixa (mantidos na mesma tabela de edição organizados por faixa). Ao exportar/imprimir, gera 1 ficha por faixa com estaca de ensaio a 30 m."),
        ("889 EGL+RAP e 804 EGL", "1 ensaio por placa/faixa (maior lançamento). Lançamentos de 10 cm sobrepostos só são agrupados no mesmo furo (espessura '\"') quando estão na MESMA faixa e pista; faixas diferentes sempre geram ensaios separados."),
        ("Separação Automática por Projeto", "Se um arquivo (Excel, Word ou PDF) contiver lançamentos de mais de um projeto (por abas, seções ou coluna Projeto), o sistema separa automaticamente em fichas independentes."),
        ("866 BASE NEGRA", "Por caminhões únicos: 1 caminhão → 2 ensaios; 2 a 5 caminhões → 5 ensaios distribuídos; > 5 caminhões → 1 por caminhão. Nunca repete a mesma estaca de ensaio."),
        ("Alinhamento Automático (866 × 889/804)", "Ativado apenas quando há ficha 866 carregada junto com 889 e/ou 804. Ensaios próximos na mesma pista/faixa e com trechos sobrepostos são alinhados para o mesmo furo."),
        ("Marcação do Encarregado (X à Direita)", "O nome não é escrito na frente de 'EQUIPE'; o sistema localiza o nome do encarregado no cabeçalho da ficha modelo e marca X na caixa imediatamente à direita do nome."),
        ("Nomenclatura de Faixa / Cabine", "Faixas numeradas → '1', '2'... (sem zero à esquerda) | Faixa de Segurança → 'FS' | Acostamento → 'ACOST.' | Cabines (ex: Cabine 3) → 'AVI 03' (ou 'AVI 00' se sem número)."),
    )

    for titulo, desc in itens:
        bloco = tk.Frame(card, bg=TEMA["campo"], highlightbackground=TEMA["borda"], highlightthickness=1, padx=10, pady=7)
        bloco.pack(fill="x", pady=(0, 7))
        tk.Label(bloco, text=titulo, bg=TEMA["campo"], fg=TEMA["azul_fg"], font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
        tk.Label(bloco, text=desc, bg=TEMA["campo"], fg=TEMA["texto_sec"], font=("Segoe UI", 8), wraplength=530, justify="left", anchor="w").pack(fill="x", pady=(2, 0))


# ==============================================================================
# INTERFACE: CONFIRMAÇÃO DE IMPRESSÃO DIRETA (SEM GERAR PDF)
# ==============================================================================

class JanelaConfirmarImpressao(tk.Toplevel):
    """Modal compacto para confirmar impressora, escopo (fichas ou linhas da prévia) e cópias na impressão direta."""

    def __init__(
        self,
        parent,
        total_fichas: int,
        selecionadas_indices,
        callback_imprimir,
        linhas_previa_sel: int = 0,
        total_linhas_ficha_ativa: int = 0,
        nome_ficha_ativa: str = "",
        escopo_inicial: str = None,
        total_fichas_saida_todas: int = 0,
        total_fichas_saida_sel: int = 0,
        total_fichas_saida_linhas: int = 0,
    ):
        super().__init__(parent)
        self.title("Imprimir Direto — Extração de CP")
        self.geometry("485x355")
        self.configure(bg=TEMA["bg"])
        self.resizable(False, False)
        self.grab_set()

        self.callback_imprimir = callback_imprimir
        self.selecionadas_indices = list(selecionadas_indices or [])
        self.total_fichas = total_fichas
        self.linhas_previa_sel = int(linhas_previa_sel or 0)
        self.total_linhas_ficha_ativa = int(total_linhas_ficha_ativa or 0)

        criar_cabecalho_modulo(
            self,
            "Impressão Direta das Fichas",
            "Imprime fichas completas ou apenas linhas selecionadas na prévia",
        )

        sep_bot = tk.Frame(self, bg=TEMA["borda"], height=1)
        sep_bot.pack(side="bottom", fill="x")

        rodape = tk.Frame(self, bg=TEMA["bg_status"], padx=14, pady=10)
        rodape.pack(side="bottom", fill="x")

        criar_botao(
            rodape,
            "🖨 Imprimir Agora",
            self._confirmar,
            bg=TEMA["ciano"],
            fg="#FFFFFF",
            padx=18,
            pady=7,
            font_size=9,
        ).pack(side="right", padx=(8, 0))

        criar_botao(
            rodape,
            "Cancelar",
            self.destroy,
            bg=TEMA["cinza_btn"],
            fg=TEMA["texto"],
            padx=14,
            pady=7,
            font_size=9,
        ).pack(side="right")

        card_ext, card = criar_card(self, padx=16, pady=12)
        card_ext.pack(fill="both", expand=True, padx=14, pady=12)

        # Escopo de impressão
        tk.Label(
            card,
            text="O QUE IMPRIMIR",
            bg=TEMA["card"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 7, "bold"),
            anchor="w",
        ).pack(fill="x")

        qtd_sel = len(self.selecionadas_indices)
        qtd_ln = self.linhas_previa_sel
        tot_ln = self.total_linhas_ficha_ativa

        if escopo_inicial == "linhas_previa" and qtd_ln > 0:
            padrao_escopo = "linhas_previa"
        elif escopo_inicial == "selecionadas" and qtd_sel > 0:
            padrao_escopo = "selecionadas"
        elif 0 < qtd_ln < tot_ln:
            padrao_escopo = "linhas_previa"
        elif 0 < qtd_sel < total_fichas:
            padrao_escopo = "selecionadas"
        else:
            padrao_escopo = "todas"

        self.var_escopo = tk.StringVar(value=padrao_escopo)
        escopo_box = tk.Frame(card, bg=TEMA["card"])
        escopo_box.pack(fill="x", pady=(4, 10))

        qtd_out_todas = total_fichas_saida_todas or total_fichas
        txt_todas = (
            f"Todas as fichas carregadas ({total_fichas} → {qtd_out_todas} fichas por faixa)"
            if qtd_out_todas > total_fichas
            else f"Todas as fichas carregadas ({total_fichas})"
        )
        tk.Radiobutton(
            escopo_box,
            text=txt_todas,
            variable=self.var_escopo,
            value="todas",
            bg=TEMA["card"],
            fg=TEMA["texto"],
            selectcolor=TEMA["campo"],
            activebackground=TEMA["card"],
            activeforeground=TEMA["texto"],
            font=("Segoe UI", 8),
            cursor="hand2",
        ).pack(anchor="w")

        qtd_out_sel = total_fichas_saida_sel or qtd_sel
        txt_sel = (
            f"Apenas fichas selecionadas ({qtd_sel} → {qtd_out_sel} fichas por faixa)"
            if qtd_sel > 0 and qtd_out_sel > qtd_sel
            else f"Apenas fichas selecionadas na tabela ({qtd_sel})"
        )
        rb_sel = tk.Radiobutton(
            escopo_box,
            text=txt_sel,
            variable=self.var_escopo,
            value="selecionadas",
            bg=TEMA["card"],
            fg=TEMA["texto"] if qtd_sel > 0 else TEMA["texto_suave"],
            selectcolor=TEMA["campo"],
            activebackground=TEMA["card"],
            activeforeground=TEMA["texto"],
            font=("Segoe UI", 8),
            state="normal" if qtd_sel > 0 else "disabled",
            cursor="hand2" if qtd_sel > 0 else "arrow",
        )
        rb_sel.pack(anchor="w")

        nome_curto = nome_ficha_ativa if len(nome_ficha_ativa) <= 24 else nome_ficha_ativa[:21] + "…"
        if qtd_ln > 0 and nome_curto:
            extra_fx_ln = f" → {total_fichas_saida_linhas} fichas" if total_fichas_saida_linhas > 1 else ""
            txt_ln = f"Apenas linhas selecionadas na prévia ({qtd_ln} de {tot_ln}{extra_fx_ln} — {nome_curto})"
        else:
            txt_ln = "Apenas linhas selecionadas na prévia (selecione na prévia)"

        rb_ln = tk.Radiobutton(
            escopo_box,
            text=txt_ln,
            variable=self.var_escopo,
            value="linhas_previa",
            bg=TEMA["card"],
            fg=TEMA["ciano_fg"] if qtd_ln > 0 else TEMA["texto_suave"],
            selectcolor=TEMA["campo"],
            activebackground=TEMA["card"],
            activeforeground=TEMA["ciano_fg"] if qtd_ln > 0 else TEMA["texto_suave"],
            font=("Segoe UI", 8, "bold" if qtd_ln > 0 else "normal"),
            state="normal" if qtd_ln > 0 else "disabled",
            cursor="hand2" if qtd_ln > 0 else "arrow",
        )
        rb_ln.pack(anchor="w")

        # Impressora
        tk.Label(
            card,
            text="IMPRESSORA",
            bg=TEMA["card"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 7, "bold"),
            anchor="w",
        ).pack(fill="x")

        padrao, lista_imp = obter_impressoras_disponiveis()
        opcoes_imp = lista_imp if lista_imp else ["Impressora Padrão do Sistema"]
        self._usa_padrao_sistema = not bool(lista_imp)

        self.combo_impressora = ttk.Combobox(
            card,
            values=opcoes_imp,
            state="readonly",
            style="CP.TCombobox",
        )
        self.combo_impressora.set(padrao if padrao in opcoes_imp else opcoes_imp[0])
        self.combo_impressora.pack(fill="x", pady=(4, 10))

        # Cópias
        linha_copias = tk.Frame(card, bg=TEMA["card"])
        linha_copias.pack(fill="x")

        tk.Label(
            linha_copias,
            text="CÓPIAS POR FICHA:",
            bg=TEMA["card"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")

        self.var_copias = tk.IntVar(value=1)

        criar_botao(
            linha_copias,
            "−",
            lambda: self._ajustar_copias(-1),
            bg=TEMA["cinza_btn"],
            padx=9,
            pady=2,
            font_size=9,
        ).pack(side="left", padx=(10, 4))

        self.lbl_copias = tk.Label(
            linha_copias,
            text="1",
            width=4,
            bg=TEMA["campo"],
            fg=TEMA["texto"],
            font=("Segoe UI", 9, "bold"),
            highlightbackground=TEMA["borda"],
            highlightthickness=1,
            pady=3,
        )
        self.lbl_copias.pack(side="left")

        criar_botao(
            linha_copias,
            "+",
            lambda: self._ajustar_copias(1),
            bg=TEMA["cinza_btn"],
            padx=9,
            pady=2,
            font_size=9,
        ).pack(side="left", padx=(4, 0))

        self.bind("<Return>", lambda e: self._confirmar())
        self.bind("<Escape>", lambda e: self.destroy())

    def _ajustar_copias(self, delta: int):
        novo = max(1, min(20, self.var_copias.get() + delta))
        self.var_copias.set(novo)
        self.lbl_copias.config(text=str(novo))

    def _confirmar(self):
        escopo = self.var_escopo.get()
        impressora = "" if self._usa_padrao_sistema else self.combo_impressora.get().strip()
        copias = self.var_copias.get()
        self.destroy()
        self.callback_imprimir(escopo=escopo, impressora=impressora, copias=copias)


# ==============================================================================
# DESENHO DE ÍCONES DE DOCUMENTO AMPLIADOS PARA OS QUADRADOS DE ARQUIVOS
# ==============================================================================

def _criar_canvas_icone_documento(parent, tipo: str, cor_selo: str = "#15803D", texto_extra: str = ""):
    """Desenha ícone vetorial compacto (48×40) do documento (folha dobrada + selo
    Excel/PDF/Word/Manual ou anel circular para 'PROCURAR')."""
    cv = tk.Canvas(
        parent,
        width=48,
        height=40,
        bg=TEMA["campo"],
        highlightthickness=0,
        bd=0,
        cursor="hand2",
    )

    tipo_u = str(tipo or "").upper()

    if tipo_u == "PROCURAR":
        cv.create_oval(9, 5, 39, 35, outline=TEMA["borda_forte"], width=3)
        cv.create_arc(9, 5, 39, 35, start=100, extent=220, style="arc", outline=TEMA["primaria"], width=3)
        cv.create_arc(9, 5, 39, 35, start=340, extent=100, style="arc", outline=TEMA["azul_claro"], width=3)
        cv.create_text(24, 20, text="+", fill=TEMA["texto"], font=("Segoe UI", 15, "bold"))
        return cv

    # Corpo da folha com canto superior direito dobrado
    cv.create_polygon(
        12, 2,
        31, 2,
        39, 10,
        39, 38,
        12, 38,
        fill="#F8FAFC",
        outline="#CBD5E1",
        width=1.2,
    )
    cv.create_polygon(
        31, 2,
        31, 10,
        39, 10,
        fill="#CBD5E1",
        outline="#94A3B8",
        width=1,
    )

    if tipo_u in ("MODELO", "XLSX", "XLS"):
        for y_ln in (15, 20, 25, 30):
            cv.create_line(25, y_ln, 35, y_ln, fill="#CBD5E1", width=1.1)
        cv.create_line(30, 14, 30, 32, fill="#CBD5E1", width=1.1)
        cv.create_rectangle(5, 12, 26, 32, fill=cor_selo, outline="")
        cv.create_text(15, 22, text="X", fill="#FFFFFF", font=("Segoe UI", 11, "bold"))
    elif tipo_u == "PDF":
        cv.create_line(16, 11, 28, 11, fill="#CBD5E1", width=1.1)
        cv.create_line(16, 15, 35, 15, fill="#CBD5E1", width=1.1)
        cv.create_rectangle(6, 19, 42, 34, fill="#DC2626", outline="")
        cv.create_text(24, 26, text="PDF", fill="#FFFFFF", font=("Segoe UI", 8, "bold"))
    elif tipo_u in ("DOCX", "DOC"):
        for y_ln in (15, 20, 25, 30):
            cv.create_line(26, y_ln, 35, y_ln, fill="#CBD5E1", width=1.1)
        cv.create_rectangle(5, 12, 26, 32, fill="#2563EB", outline="")
        cv.create_text(15, 22, text="W", fill="#FFFFFF", font=("Segoe UI", 10, "bold"))
    elif tipo_u == "MANUAL":
        cv.create_line(16, 11, 28, 11, fill="#CBD5E1", width=1.1)
        cv.create_line(16, 15, 35, 15, fill="#CBD5E1", width=1.1)
        cv.create_rectangle(6, 19, 42, 34, fill=TEMA["ciano"], outline="")
        cv.create_text(24, 26, text="MAN", fill="#FFFFFF", font=("Segoe UI", 8, "bold"))
    elif tipo_u == "MAIS":
        cv.create_line(16, 11, 28, 11, fill="#CBD5E1", width=1.1)
        cv.create_rectangle(6, 17, 42, 34, fill=TEMA["card_alt"], outline=TEMA["azul_claro"], width=1.2)
        cv.create_text(24, 25, text=texto_extra or "+1", fill=TEMA["azul_fg"], font=("Segoe UI", 9, "bold"))
    else:
        for y_ln in (13, 18, 23, 28):
            cv.create_line(16, y_ln, 35, y_ln, fill="#94A3B8", width=1.1)

    return cv


# ==============================================================================
# INTERFACE PRINCIPAL: EXTRAÇÃO DE CP — DARK DASHBOARD (LATERAL ESQ. + COMPACTO)
# ==============================================================================

class ExtracaoCPApp:
    def __init__(self, root, voltar_menu_callback=None):
        self.root = root
        self.voltar_menu_callback = voltar_menu_callback
        self.root.title("Extração de CP — Central de Ferramentas")

        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        larg = min(1360, max(1140, sw - 40))
        alt = min(760, max(620, sh - 60))
        self.root.geometry(f"{larg}x{alt}")
        self.root.minsize(1060, 600)
        self.root.configure(bg=TEMA["bg"])

        self.caminho_modelo = ""
        self.nome_modelo_exib = ""
        self.ultima_pasta_saida = ""
        self.tarefas = []
        self.total_pares_alinhados = 0
        self._contador_manual = 0
        self._indice_previa_atual = None
        self._ultimo_nome_auto_cab = ""
        self._drag_prev_idx = None
        self._drag_prev_moved = False
        self._atualizando_ui = False
        self._ultimo_max_tiles = None
        self._resize_after_id = None

        configurar_estilos_cp(self.root)

        # 1. Barra de status inferior (ancorada primeiro na base)
        self._construir_barra_status(self.root)

        # 2. Barra de ações de exportação / impressão direta (acima da barra de status)
        self._construir_barra_acoes_rodape(self.root)

        # 3. Cabeçalho superior enxuto
        self._construir_topbar(self.root)

        # 4. Área principal em 2 colunas:
        #    - Lateral Esquerda: DADOS E CONFIGURAÇÕES (256px)
        #    - Área Direita: ARQUIVOS DO PROCESSO (topo) + TABELAS LADO A LADO (Fichas menor | Prévia maior)
        conteudo = tk.Frame(self.root, bg=TEMA["bg"], padx=12, pady=8)
        conteudo.pack(side="top", fill="both", expand=True)
        conteudo.columnconfigure(0, weight=0, minsize=256)
        conteudo.columnconfigure(1, weight=1)
        conteudo.rowconfigure(0, weight=1)

        # 4A. Lateral Esquerda — Dados e Configurações
        self._construir_painel_configuracoes(conteudo)

        # 4B. Área Direita — Arquivos (topo) + Duas Tabelas Lado a Lado (base)
        area_dir = tk.Frame(conteudo, bg=TEMA["bg"])
        area_dir.grid(row=0, column=1, sticky="nsew", padx=(10, 0))
        area_dir.columnconfigure(0, weight=1)
        area_dir.rowconfigure(0, weight=0)
        area_dir.rowconfigure(1, weight=1)

        self._construir_painel_arquivos(area_dir)

        # Contêiner das tabelas lado a lado: Fichas (38%) + Edição & Prévia (62%)
        tabelas_row = tk.Frame(area_dir, bg=TEMA["bg"])
        tabelas_row.grid(row=1, column=0, sticky="nsew")
        tabelas_row.columnconfigure(0, weight=38, uniform="tbl_split")
        tabelas_row.columnconfigure(1, weight=62, uniform="tbl_split")
        tabelas_row.rowconfigure(0, weight=1)

        self._construir_painel_fichas(tabelas_row)
        self._construir_painel_previa(tabelas_row)

        # Recarrega modelo salvo automaticamente, detecta impressora e atualiza a UI
        self._atualizar_info_impressora_padrao()
        self._carregar_modelo_salvo()
        self.atualizar_tabela()

    # ------------------------------------------------------------------
    # CONSTRUÇÃO DOS BLOCOS VISUAIS (DARK DASHBOARD ORGANIZADO)
    # ------------------------------------------------------------------

    def _construir_topbar(self, parent):
        wrapper = tk.Frame(parent, bg=TEMA["borda"])
        wrapper.pack(side="top", fill="x")

        bar = tk.Frame(wrapper, bg=TEMA["header"], height=52, padx=12)
        bar.pack(fill="x", pady=(0, 1))
        bar.pack_propagate(False)

        # Botões à direita empacotados PRIMEIRO para nunca ficarem escondidos
        dir_box = tk.Frame(bar, bg=TEMA["header"])
        dir_box.pack(side="right", pady=11)

        criar_botao(
            dir_box,
            "+ Ficha Manual",
            self.criar_ficha_manual,
            bg=TEMA["verde_bg"],
            fg=TEMA["verde_fg"],
            padx=9,
            pady=5,
            font_size=8,
            borda=TEMA["verde_borda"],
        ).pack(side="left", padx=(0, 5))

        criar_botao(
            dir_box,
            "↑ Carregar",
            self.adicionar_documentos,
            bg=TEMA["header_btn"],
            fg=TEMA["texto"],
            padx=9,
            pady=5,
            font_size=8,
            borda=TEMA["borda_forte"],
        ).pack(side="left", padx=(0, 5))

        criar_botao(
            dir_box,
            "📁 Pasta Saída",
            self.abrir_ultima_pasta_saida,
            bg=TEMA["header_btn"],
            fg=TEMA["texto"],
            padx=9,
            pady=5,
            font_size=8,
            borda=TEMA["borda_forte"],
        ).pack(side="left", padx=(0, 5))

        criar_botao(
            dir_box,
            "? Critérios",
            lambda: abrir_janela_criterios(self.root),
            bg=TEMA["header_btn"],
            fg=TEMA["texto"],
            padx=9,
            pady=5,
            font_size=8,
            borda=TEMA["borda_forte"],
        ).pack(side="left")

        if self.voltar_menu_callback:
            criar_botao(
                bar,
                "← Menu",
                self.voltar_menu_callback,
                bg=TEMA["header_btn"],
                fg=TEMA["texto"],
                padx=10,
                pady=5,
                font_size=8,
                borda=TEMA["borda_forte"],
            ).pack(side="left", padx=(0, 10), pady=11)

        esq = tk.Frame(bar, bg=TEMA["header"])
        esq.pack(side="left", fill="x", expand=True, pady=6)
        tk.Label(
            esq,
            text="Extração de CP",
            bg=TEMA["header"],
            fg=TEMA["texto"],
            font=("Segoe UI", 11, "bold"),
            anchor="w",
        ).pack(anchor="w")
        tk.Label(
            esq,
            text="Estacas, alinhamento 866 × 889/804, impressão direta e exportação XLSX/PDF",
            bg=TEMA["header"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8),
            anchor="w",
        ).pack(anchor="w")

    def _construir_painel_configuracoes(self, parent):
        """Lateral esquerda organizada contendo todos os dados e configurações do processo."""
        box = tk.Frame(parent, bg=TEMA["bg"], width=256)
        box.grid(row=0, column=0, sticky="nsew")
        box.grid_propagate(False)

        hdr = tk.Frame(box, bg=TEMA["bg"])
        hdr.pack(fill="x", pady=(0, 4))
        tk.Label(
            hdr,
            text="DADOS E CONFIGURAÇÕES",
            bg=TEMA["bg"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")

        card_ext, card = criar_card(box, padx=9, pady=9, bg=TEMA["sidebar"], borda=TEMA["borda"])
        card_ext.pack(fill="both", expand=True)

        # 1. Planilha Modelo Salva
        b2 = tk.Frame(card, bg=TEMA["campo"], highlightbackground=TEMA["borda"], highlightthickness=1, padx=9, pady=7)
        b2.pack(fill="x", pady=(0, 6))

        b2_top = tk.Frame(b2, bg=TEMA["campo"])
        b2_top.pack(fill="x")
        self.badge_modelo = tk.Label(
            b2_top,
            text="Pendente",
            bg=TEMA["ambar_bg"],
            fg=TEMA["ambar_fg"],
            font=("Segoe UI", 7, "bold"),
            padx=5,
            pady=1,
        )
        self.badge_modelo.pack(side="right")
        tk.Label(
            b2_top,
            text="MODELO (.XLSX)",
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7, "bold"),
        ).pack(side="left")

        self.lbl_modelo = tk.Label(
            b2,
            text="Nenhum modelo selecionado",
            bg=TEMA["campo"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        )
        self.lbl_modelo.pack(fill="x", pady=(4, 6))

        b2_btns = tk.Frame(b2, bg=TEMA["campo"])
        b2_btns.pack(fill="x")
        self.btn_selecionar_modelo = criar_botao(
            b2_btns,
            "Selecionar",
            self.selecionar_modelo,
            bg=TEMA["azul"],
            fg="#FFFFFF",
            padx=9,
            pady=4,
            font_size=8,
        )
        self.btn_selecionar_modelo.pack(side="left")
        self.btn_esquecer_modelo = criar_botao(
            b2_btns,
            "Esquecer",
            self.esquecer_modelo,
            bg=TEMA["cinza_btn"],
            fg=TEMA["texto_sec"],
            padx=8,
            pady=4,
            font_size=8,
        )

        # 3. Indicadores lado a lado (Fichas Revisadas / Total de Ensaios)
        kpi_row = tk.Frame(card, bg=TEMA["sidebar"])
        kpi_row.pack(fill="x", pady=(0, 6))
        kpi_row.columnconfigure(0, weight=1, uniform="kpi")
        kpi_row.columnconfigure(1, weight=1, uniform="kpi")

        b3_esq = tk.Frame(kpi_row, bg=TEMA["campo"], highlightbackground=TEMA["borda"], highlightthickness=1, padx=8, pady=6)
        b3_esq.grid(row=0, column=0, sticky="nsew", padx=(0, 3))
        tk.Label(b3_esq, text="FICHAS / REV.", bg=TEMA["campo"], fg=TEMA["texto_suave"], font=("Segoe UI", 7, "bold"), anchor="w").pack(fill="x")
        self.lbl_kpi_fichas = tk.Label(b3_esq, text="0  (0 rev.)", bg=TEMA["campo"], fg=TEMA["texto"], font=("Segoe UI", 8, "bold"), anchor="w")
        self.lbl_kpi_fichas.pack(fill="x", pady=(2, 0))

        b3_dir = tk.Frame(kpi_row, bg=TEMA["campo"], highlightbackground=TEMA["borda"], highlightthickness=1, padx=8, pady=6)
        b3_dir.grid(row=0, column=1, sticky="nsew", padx=(3, 0))
        tk.Label(b3_dir, text="TOTAL ENSAIOS", bg=TEMA["campo"], fg=TEMA["texto_suave"], font=("Segoe UI", 7, "bold"), anchor="w").pack(fill="x")
        self.lbl_kpi_ensaios = tk.Label(b3_dir, text="0 ensaios", bg=TEMA["campo"], fg=TEMA["azul_fg"], font=("Segoe UI", 8, "bold"), anchor="w")
        self.lbl_kpi_ensaios.pack(fill="x", pady=(2, 0))

        # 4. Alinhamento 866 × 889/804
        self.box_alinhamento = tk.Frame(
            card,
            bg=TEMA["campo"],
            highlightbackground=TEMA["borda"],
            highlightthickness=1,
            padx=9,
            pady=6,
        )
        self.box_alinhamento.pack(fill="x", pady=(0, 6))
        self.lbl_alin_titulo = tk.Label(
            self.box_alinhamento,
            text="ALINHAMENTO 866 × 889/804",
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7, "bold"),
            anchor="w",
        )
        self.lbl_alin_titulo.pack(fill="x")
        self.lbl_kpi_alinhamento = tk.Label(
            self.box_alinhamento,
            text="Inativo (só 866 + 889/804)",
            bg=TEMA["campo"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        )
        self.lbl_kpi_alinhamento.pack(fill="x", pady=(2, 0))

        # 5. Impressora Padrão Detectada (apoio à Impressão Direta)
        b5 = tk.Frame(card, bg=TEMA["campo"], highlightbackground=TEMA["borda"], highlightthickness=1, padx=9, pady=6)
        b5.pack(fill="x")
        tk.Label(
            b5,
            text="IMPRESSORA PADRÃO",
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7, "bold"),
            anchor="w",
        ).pack(fill="x")
        self.lbl_impressora_padrao = tk.Label(
            b5,
            text="Padrão do sistema",
            bg=TEMA["campo"],
            fg=TEMA["ciano_fg"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        )
        self.lbl_impressora_padrao.pack(fill="x", pady=(2, 0))

    def _construir_painel_arquivos(self, parent):
        box = tk.Frame(parent, bg=TEMA["bg"])
        box.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        hdr = tk.Frame(box, bg=TEMA["bg"])
        hdr.pack(fill="x", pady=(0, 4))
        tk.Label(
            hdr,
            text="ARQUIVOS DO PROCESSO",
            bg=TEMA["bg"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")
        self.lbl_contagem_arquivos = tk.Label(
            hdr,
            text="0 ficha(s) carregada(s)",
            bg=TEMA["bg"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 8),
        )
        self.lbl_contagem_arquivos.pack(side="right")

        card_ext, card = criar_card(box, padx=10, pady=8)
        card_ext.pack(fill="x")

        self.tiles_frame = tk.Frame(card, bg=TEMA["card"], height=120)
        self.tiles_frame.pack(fill="x", pady=(0, 6))
        self.tiles_frame.bind("<Configure>", self._ao_redimensionar_tiles)

        self.resumo_arqs_bar = tk.Frame(
            card,
            bg=TEMA["campo"],
            highlightbackground=TEMA["borda"],
            highlightthickness=1,
            padx=10,
            pady=3,
        )
        self.resumo_arqs_bar.pack(fill="x")
        self.lbl_resumo_arqs = tk.Label(
            self.resumo_arqs_bar,
            text="Selecione a planilha modelo e adicione suas fichas (.xlsx, .docx ou .pdf) ou crie uma ficha manual.",
            bg=TEMA["campo"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.lbl_resumo_arqs.pack(fill="x")

    def _ao_redimensionar_tiles(self, event=None):
        """Reajusta automaticamente a quantidade de tiles exibidos conforme a largura da tela."""
        if event is None:
            return
        max_tiles = max(3, (event.width + 8) // 130)
        if max_tiles != self._ultimo_max_tiles:
            self._ultimo_max_tiles = max_tiles
            if self._resize_after_id is not None:
                with suppress(Exception):
                    self.root.after_cancel(self._resize_after_id)
            self._resize_after_id = self.root.after(60, self._renderizar_tiles_arquivos)

    def _criar_tile_quadrado(
        self,
        parent,
        tipo_icone: str,
        cor_selo: str,
        titulo: str,
        subtitulo: str,
        status_txt: str,
        status_fg: str,
        comando,
        duplo_clique=None,
        destaque_borda=None,
        texto_extra_icone: str = "",
        ao_remover=None,
    ):
        """Cria um bloco quadrado (122×118) com ícone vetorial (48×40) e 3 linhas de texto
        totalmente visíveis (sem cortes), além do botão '✕' opcional no canto superior direito."""
        borda_cor = destaque_borda or TEMA["borda"]
        tile = tk.Frame(
            parent,
            bg=TEMA["campo"],
            highlightbackground=borda_cor,
            highlightthickness=1,
            width=122,
            height=118,
            cursor="hand2",
        )
        tile.pack(side="left", padx=(0, 8))
        tile.pack_propagate(False)

        inner = tk.Frame(tile, bg=TEMA["campo"], padx=5, pady=5)
        inner.pack(fill="both", expand=True)

        icone = _criar_canvas_icone_documento(
            inner,
            tipo_icone,
            cor_selo=cor_selo,
            texto_extra=texto_extra_icone,
        )
        icone.pack(pady=(2, 4))

        lbl_t = tk.Label(
            inner,
            text=titulo,
            bg=TEMA["campo"],
            fg=TEMA["texto"],
            font=("Segoe UI", 8, "bold"),
            anchor="center",
            pady=0,
            bd=0,
        )
        lbl_t.pack(fill="x", pady=(0, 1))

        lbl_s = tk.Label(
            inner,
            text=subtitulo,
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7),
            anchor="center",
            pady=0,
            bd=0,
        )
        lbl_s.pack(fill="x", pady=(0, 2))

        lbl_st = tk.Label(
            inner,
            text=status_txt,
            bg=TEMA["campo"],
            fg=status_fg,
            font=("Segoe UI", 7, "bold"),
            anchor="center",
            pady=0,
            bd=0,
        )
        lbl_st.pack(side="bottom", fill="x")

        widgets = (tile, inner, icone, lbl_t, lbl_s, lbl_st)
        for w in widgets:
            if comando is not None:
                w.bind("<Button-1>", lambda e, fn=comando: fn())
            if duplo_clique is not None:
                w.bind("<Double-1>", lambda e, fn=duplo_clique: fn())

        if ao_remover is not None:
            btn_x = tk.Button(
                tile,
                text="✕",
                command=ao_remover,
                bg=TEMA["campo"],
                fg=TEMA["vermelho_fg"],
                activebackground=TEMA["vermelho"],
                activeforeground="#FFFFFF",
                font=("Segoe UI", 8, "bold"),
                relief="flat",
                bd=0,
                padx=4,
                pady=0,
                cursor="hand2",
            )
            btn_x.place(relx=1.0, x=-2, y=2, anchor="ne")
            btn_x.lift()

        return tile

    def _remover_ficha_por_indice(self, idx: int):
        """Remove uma ficha diretamente pelo botão '✕' do seu quadrado e atualiza tabela e alinhamentos."""
        if 0 <= idx < len(self.tarefas):
            del self.tarefas[idx]
            self.recalcular_alinhamentos()

    def _renderizar_tiles_arquivos(self):
        self._resize_after_id = None
        for child in self.tiles_frame.winfo_children():
            child.destroy()

        larg_disp = self.tiles_frame.winfo_width()
        max_tiles = max(3, (larg_disp + 8) // 130) if larg_disp > 100 else 6
        self._ultimo_max_tiles = max_tiles
        # 2 slots fixos: Modelo + Procurar
        slots_fichas = max(1, max_tiles - 2)

        # 1. Tile fixo da Planilha Modelo
        if self.caminho_modelo:
            nome_m = self.nome_modelo_exib or os.path.basename(self.caminho_modelo)
            curto_m = nome_m if len(nome_m) <= 15 else nome_m[:13] + "…"
            self._criar_tile_quadrado(
                self.tiles_frame,
                "MODELO",
                TEMA["primaria"],
                curto_m,
                "Modelo Ficha",
                "✓ Salvo",
                TEMA["verde_fg"],
                self.selecionar_modelo,
                destaque_borda=TEMA["verde_borda"],
            )
        else:
            self._criar_tile_quadrado(
                self.tiles_frame,
                "MODELO",
                "#D97706",
                "Selecionar",
                "Modelo .xlsx",
                "● Pendente",
                TEMA["ambar_fg"],
                self.selecionar_modelo,
                destaque_borda=TEMA["ambar_fg"],
            )

        # 2. Tiles das fichas carregadas ou manuais
        total_t = len(self.tarefas)
        qtd_exibir = total_t if total_t <= slots_fichas else max(1, slots_fichas - 1)

        for idx, t in enumerate(self.tarefas[:qtd_exibir]):
            nome_arq_real = os.path.basename(t["doc"])
            nome_exib = _nome_exibicao_tarefa(t)
            eh_manual = bool(t.get("manual"))
            ext = "MANUAL" if eh_manual else (os.path.splitext(nome_arq_real)[1].upper().lstrip(".") or "DOC")
            curto = nome_exib if len(nome_exib) <= 15 else nome_exib[:13] + "…"
            cor_ext = {
                "XLSX": "#15803D",
                "XLS": "#15803D",
                "PDF": "#DC2626",
                "DOCX": "#2563EB",
                "MANUAL": TEMA["ciano"],
            }.get(ext, "#475569")

            proj_curto = (t.get("projeto_tipo") or "").split()[0] or "CP"
            st_txt = "✓ Conferido" if t.get("conferido") else "● Revisar"
            st_fg = TEMA["verde_fg"] if t.get("conferido") else TEMA["ambar_fg"]

            self._criar_tile_quadrado(
                self.tiles_frame,
                ext,
                cor_ext,
                curto,
                f"Proj. {proj_curto}",
                st_txt,
                st_fg,
                comando=lambda i=idx: self._selecionar_ficha_por_indice(i),
                duplo_clique=lambda i=idx: self._abrir_conferencia_indice(i),
                ao_remover=lambda i=idx: self._remover_ficha_por_indice(i),
            )

        if total_t > slots_fichas:
            extras = total_t - qtd_exibir
            self._criar_tile_quadrado(
                self.tiles_frame,
                "MAIS",
                TEMA["card_alt"],
                "Mais fichas",
                "Ver na tabela",
                f"{total_t} total",
                TEMA["azul_fg"],
                comando=lambda: self.tree.focus_set(),
                texto_extra_icone=f"+{extras}",
            )

        # 3. Tile quadrado "Procurar"
        self._criar_tile_quadrado(
            self.tiles_frame,
            "PROCURAR",
            TEMA["azul"],
            "Procurar",
            "Adicionar",
            "XLSX/DOCX/PDF",
            TEMA["azul_fg"],
            self.adicionar_documentos,
            destaque_borda=TEMA["azul"],
        )

        # Atualiza barra resumo inferior
        self.lbl_contagem_arquivos.config(text=f"{total_t} ficha(s) carregada(s)")
        if self.tarefas:
            nomes_juntos = "  •  ".join(_nome_exibicao_tarefa(t) for t in self.tarefas[:5])
            if total_t > 5:
                nomes_juntos += f"  (+{total_t - 5})"
            self.lbl_resumo_arqs.config(text=nomes_juntos, fg=TEMA["verde_fg"])
        else:
            msg_vazio = (
                f"Modelo pronto: {self.nome_modelo_exib}  •  Carregue arquivos ou crie uma ficha manual."
                if self.caminho_modelo
                else "Selecione a planilha modelo (.xlsx) uma única vez — ela ficará salva automaticamente."
            )
            self.lbl_resumo_arqs.config(text=msg_vazio, fg=TEMA["texto_sec"])

    def _construir_painel_fichas(self, parent):
        """Tabela de fichas (coluna esquerda — mais compacta que a prévia) com botões organizados em 2 linhas."""
        box = tk.Frame(parent, bg=TEMA["bg"])
        box.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        hdr_sec = tk.Frame(box, bg=TEMA["bg"])
        hdr_sec.pack(fill="x", pady=(0, 4))

        tk.Label(
            hdr_sec,
            text="Clique: editar ao lado",
            bg=TEMA["bg"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7),
        ).pack(side="right")

        tk.Label(
            hdr_sec,
            text="FICHAS DE PRODUÇÃO",
            bg=TEMA["bg"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")

        card_ext, card = criar_card(box, padx=8, pady=7)
        card_ext.pack(fill="both", expand=True)

        # Botões organizados em 2 linhas balanceadas para nunca esconder nenhum botão
        toolbar = tk.Frame(card, bg=TEMA["card"])
        toolbar.pack(fill="x", pady=(0, 6))

        row_b1 = tk.Frame(toolbar, bg=TEMA["card"])
        row_b1.pack(fill="x", pady=(0, 4))
        for col_i in range(3):
            row_b1.columnconfigure(col_i, weight=1, uniform="btn_r1")

        criar_botao(
            row_b1,
            "+ Carregar",
            self.adicionar_documentos,
            bg=TEMA["azul"],
            fg="#FFFFFF",
            padx=6,
            pady=4,
            font_size=8,
        ).grid(row=0, column=0, sticky="ew", padx=(0, 4))
        criar_botao(
            row_b1,
            "+ Manual",
            self.criar_ficha_manual,
            bg=TEMA["primaria"],
            fg="#FFFFFF",
            padx=6,
            pady=4,
            font_size=8,
        ).grid(row=0, column=1, sticky="ew", padx=(0, 4))
        criar_botao(
            row_b1,
            "✎ Editar",
            self.abrir_conferencia_selecionado,
            bg=TEMA["azul_bg"],
            fg=TEMA["azul_fg"],
            padx=6,
            pady=4,
            font_size=8,
        ).grid(row=0, column=2, sticky="ew")

        row_b2 = tk.Frame(toolbar, bg=TEMA["card"])
        row_b2.pack(fill="x")
        row_b2.columnconfigure(0, weight=1, uniform="btn_r2")
        row_b2.columnconfigure(1, weight=1, uniform="btn_r2")

        criar_botao(
            row_b2,
            "✕ Limpar Estacas",
            self.remover_estacas_selecionadas,
            bg=TEMA["ambar_bg"],
            fg=TEMA["ambar_fg"],
            padx=6,
            pady=4,
            font_size=8,
        ).grid(row=0, column=0, sticky="ew", padx=(0, 4))
        criar_botao(
            row_b2,
            "Remover Ficha",
            self.remover_documento,
            bg=TEMA["vermelho_bg"],
            fg=TEMA["vermelho_fg"],
            padx=6,
            pady=4,
            font_size=8,
        ).grid(row=0, column=1, sticky="ew")

        tree_wrap = tk.Frame(card, bg=TEMA["campo"], highlightbackground=TEMA["borda"], highlightthickness=1)
        tree_wrap.pack(fill="both", expand=True)
        tree_wrap.rowconfigure(0, weight=1)
        tree_wrap.columnconfigure(0, weight=1)

        cols = ("num", "doc", "projeto", "ensaios", "status")
        self.tree = ttk.Treeview(tree_wrap, columns=cols, show="headings", height=8, selectmode="extended", style="CP.Fichas.Treeview")
        self.tree.tag_configure("conferido", background=TEMA["verde_bg"], foreground=TEMA["verde_fg"])
        self.tree.tag_configure("pendente", background=TEMA["campo"], foreground=TEMA["texto"])
        self.tree.tag_configure("impar", background=TEMA["zebra"], foreground=TEMA["texto"])

        for col_id, titulo, largura, anchor, stretch in (
            ("num", "#", 30, "center", False),
            ("doc", "Ficha / Arquivo", 132, "w", True),
            ("projeto", "Projeto", 96, "center", False),
            ("ensaios", "Ens.", 56, "center", False),
            ("status", "Status", 76, "center", False),
        ):
            self.tree.heading(col_id, text=titulo)
            self.tree.column(col_id, width=largura, minwidth=28, anchor=anchor, stretch=stretch)

        self.tree.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview, style="CP.Vertical.TScrollbar")
        scrollbar.grid(row=0, column=1, sticky="ns")
        sb_x = ttk.Scrollbar(tree_wrap, orient="horizontal", command=self.tree.xview, style="CP.Horizontal.TScrollbar")
        sb_x.grid(row=1, column=0, sticky="ew")
        self.tree.configure(yscrollcommand=scrollbar.set, xscrollcommand=sb_x.set)

        self.tree.bind("<<TreeviewSelect>>", self._ao_selecionar_ficha_tabela)
        self.tree.bind("<Double-1>", self.abrir_conferencia_evento)
        self.tree.bind("<Delete>", lambda e: self.remover_documento())
        self.tree.bind("<Control-a>", self._selecionar_todas_fichas)
        self.tree.bind("<Control-A>", self._selecionar_todas_fichas)

        # Estado vazio compacto sobre a tabela
        self.empty_state = tk.Frame(tree_wrap, bg=TEMA["campo"])
        tk.Label(
            self.empty_state,
            text="Nenhuma ficha carregada",
            bg=TEMA["campo"],
            fg=TEMA["texto"],
            font=("Segoe UI", 9, "bold"),
        ).pack(pady=(0, 3))
        tk.Label(
            self.empty_state,
            text="Carregue arquivos ou crie uma ficha manualmente.",
            bg=TEMA["campo"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8),
            wraplength=240,
            justify="center",
        ).pack(pady=(0, 8))
        empty_btns = tk.Frame(self.empty_state, bg=TEMA["campo"])
        empty_btns.pack()
        criar_botao(
            empty_btns,
            "+ Arquivos",
            self.adicionar_documentos,
            bg=TEMA["azul"],
            fg="#FFFFFF",
            padx=10,
            pady=4,
            font_size=8,
        ).pack(side="left", padx=(0, 5))
        criar_botao(
            empty_btns,
            "+ Ficha Manual",
            self.criar_ficha_manual,
            bg=TEMA["primaria"],
            fg="#FFFFFF",
            padx=10,
            pady=4,
            font_size=8,
        ).pack(side="left")

    def _construir_painel_previa(self, parent):
        """Painel direito (maior) com cabeçalho organizado em grade uniforme, barra de ações,
        tabela de prévia com multi-seleção (Ctrl/Shift+Clique) e barra de impressão parcial."""
        box = tk.Frame(parent, bg=TEMA["bg"])
        box.grid(row=0, column=1, sticky="nsew")

        hdr_prev = tk.Frame(box, bg=TEMA["bg"])
        hdr_prev.pack(fill="x", pady=(0, 4))

        self.lbl_previa_qtd = tk.Label(
            hdr_prev,
            text="0 linha(s)",
            bg=TEMA["bg"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7, "bold"),
        )
        self.lbl_previa_qtd.pack(side="right")

        tk.Label(
            hdr_prev,
            text="EDIÇÃO E PRÉVIA DA FICHA",
            bg=TEMA["bg"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")

        card_ext, card = criar_card(box, padx=8, pady=7)
        card_ext.pack(fill="both", expand=True)

        # --------------------------------------------------------------
        # BLOCO 1: CABEÇALHO DA FICHA ORGANIZADO EM GRADE UNIFORME (2 LINHAS)
        # --------------------------------------------------------------
        cab_box = tk.Frame(
            card,
            bg=TEMA["campo"],
            highlightbackground=TEMA["borda"],
            highlightthickness=1,
            padx=10,
            pady=9,
        )
        cab_box.pack(fill="x", pady=(0, 6))

        # Linha 1: Data | Projeto | Encarregado (expansível) | Espessura + Aplicar (agrupados)
        cab_r1 = tk.Frame(cab_box, bg=TEMA["campo"])
        cab_r1.pack(fill="x", pady=(0, 8))
        cab_r1.columnconfigure(0, weight=0, minsize=108)
        cab_r1.columnconfigure(1, weight=0, minsize=148)
        cab_r1.columnconfigure(2, weight=1)
        cab_r1.columnconfigure(3, weight=0, minsize=128)

        tk.Label(
            cab_r1,
            text="DATA",
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="w", padx=(0, 8))
        tk.Label(
            cab_r1,
            text="PROJETO",
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        ).grid(row=0, column=1, sticky="w", padx=(0, 8))
        tk.Label(
            cab_r1,
            text="ENCARREGADO (MARCA X)",
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        ).grid(row=0, column=2, sticky="w", padx=(0, 8))
        tk.Label(
            cab_r1,
            text="ESPESSURA (CM)",
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        ).grid(row=0, column=3, sticky="w")

        self.ent_cab_data = ttk.Entry(cab_r1, width=12, style="CP.Small.TEntry")
        self.ent_cab_data.grid(row=1, column=0, sticky="ew", padx=(0, 8), pady=(3, 0))

        self.cmb_cab_proj = ttk.Combobox(
            cab_r1,
            values=PROJETOS_DISPONIVEIS,
            width=16,
            state="readonly",
            style="CP.Small.TCombobox",
        )
        self.cmb_cab_proj.grid(row=1, column=1, sticky="ew", padx=(0, 8), pady=(3, 0))
        self.cmb_cab_proj.bind("<<ComboboxSelected>>", self._ao_mudar_projeto_inline)

        self.ent_cab_equipe = ttk.Entry(cab_r1, width=16, style="CP.Small.TEntry")
        self.ent_cab_equipe.grid(row=1, column=2, sticky="ew", padx=(0, 8), pady=(3, 0))
        self.ent_cab_equipe.bind("<KeyRelease>", self._sincronizar_nome_saida_inline)

        esp_grp = tk.Frame(cab_r1, bg=TEMA["campo"])
        esp_grp.grid(row=1, column=3, sticky="ew", pady=(3, 0))
        esp_grp.columnconfigure(0, weight=1)

        self.ent_cab_esp = ttk.Entry(esp_grp, width=7, style="CP.Small.TEntry")
        self.ent_cab_esp.grid(row=0, column=0, sticky="ew", padx=(0, 5))

        self.btn_cab_aplicar_esp = criar_botao(
            esp_grp,
            "Aplicar",
            self._aplicar_espessura_todas_inline,
            bg=TEMA["cinza_btn"],
            fg=TEMA["texto"],
            padx=10,
            pady=4,
            font_size=8,
        )
        self.btn_cab_aplicar_esp.grid(row=0, column=1, sticky="e")

        # Linha 2: Arquivo Final (.xlsx) | Conferência (mesmo padrão rótulo em cima + controle embaixo)
        cab_r2 = tk.Frame(cab_box, bg=TEMA["campo"])
        cab_r2.pack(fill="x")
        cab_r2.columnconfigure(0, weight=1)
        cab_r2.columnconfigure(1, weight=0, minsize=128)

        tk.Label(
            cab_r2,
            text="ARQUIVO FINAL (.XLSX)",
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="w", padx=(0, 8))
        tk.Label(
            cab_r2,
            text="STATUS",
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        ).grid(row=0, column=1, sticky="w")

        self.ent_cab_saida = ttk.Entry(cab_r2, style="CP.Small.TEntry")
        self.ent_cab_saida.grid(row=1, column=0, sticky="ew", padx=(0, 8), pady=(3, 0))

        self.btn_cab_conferido = criar_botao(
            cab_r2,
            "✓ Marcar OK",
            self._alternar_conferido_inline,
            bg=TEMA["verde_bg"],
            fg=TEMA["verde_fg"],
            padx=10,
            pady=4,
            font_size=8,
            borda=TEMA["verde_borda"],
        )
        self.btn_cab_conferido.grid(row=1, column=1, sticky="ew", pady=(3, 0))

        self._campos_cabecalho_inline = (
            self.ent_cab_data,
            self.cmb_cab_proj,
            self.ent_cab_equipe,
            self.ent_cab_esp,
            self.ent_cab_saida,
        )
        for idx_c, w_c in enumerate(self._campos_cabecalho_inline):
            w_c.bind("<Return>", lambda e, i=idx_c: self._avancar_campo_cabecalho_inline(i))
            w_c.bind("<KP_Enter>", lambda e, i=idx_c: self._avancar_campo_cabecalho_inline(i))
            if isinstance(w_c, ttk.Entry):
                w_c.bind("<FocusOut>", lambda e: self._salvar_cabecalho_inline(silencioso=True))

        # --------------------------------------------------------------
        # BLOCO 2: BARRA DE AÇÕES DAS LINHAS (EDITA/CRIA LINHA EM POPUP)
        # --------------------------------------------------------------
        ln_bar = tk.Frame(card, bg=TEMA["card"])
        ln_bar.pack(fill="x", pady=(0, 5))

        # Botões da direita empacotados primeiro para nunca ficarem ocultos
        self.btn_ln_recalc = criar_botao(
            ln_bar,
            "↺ Recalc.",
            self._recalcular_padrao_inline,
            bg=TEMA["cinza_btn"],
            padx=7,
            pady=3,
            font_size=8,
        )
        self.btn_ln_recalc.pack(side="right", padx=(4, 0))

        self.btn_ln_limpar_est = criar_botao(
            ln_bar,
            "Limpar Est.",
            self._limpar_estacas_ficha_atual_inline,
            bg=TEMA["ambar_bg"],
            fg=TEMA["ambar_fg"],
            padx=7,
            pady=3,
            font_size=8,
        )
        self.btn_ln_limpar_est.pack(side="right")

        # Botões da esquerda
        self.btn_ln_subir = criar_botao(
            ln_bar,
            "↑",
            lambda: self._mover_linha_inline(-1),
            bg=TEMA["cinza_btn"],
            padx=6,
            pady=3,
            font_size=8,
        )
        self.btn_ln_subir.pack(side="left", padx=(0, 3))

        self.btn_ln_descer = criar_botao(
            ln_bar,
            "↓",
            lambda: self._mover_linha_inline(1),
            bg=TEMA["cinza_btn"],
            padx=6,
            pady=3,
            font_size=8,
        )
        self.btn_ln_descer.pack(side="left", padx=(0, 6))

        self.btn_ln_editar = criar_botao(
            ln_bar,
            "✎ Editar",
            self._editar_linha_selecionada_popup,
            bg=TEMA["azul_bg"],
            fg=TEMA["azul_fg"],
            padx=9,
            pady=3,
            font_size=8,
        )
        self.btn_ln_editar.pack(side="left", padx=(0, 4))

        self.btn_ln_nova = criar_botao(
            ln_bar,
            "+ Nova Linha",
            self._adicionar_nova_linha_popup,
            bg=TEMA["verde_bg"],
            fg=TEMA["verde_fg"],
            padx=9,
            pady=3,
            font_size=8,
        )
        self.btn_ln_nova.pack(side="left", padx=(0, 4))

        self.btn_ln_excluir = criar_botao(
            ln_bar,
            "Excluir",
            self._remover_linha_inline,
            bg=TEMA["vermelho_bg"],
            fg=TEMA["vermelho_fg"],
            padx=8,
            pady=3,
            font_size=8,
        )
        self.btn_ln_excluir.pack(side="left")

        # --------------------------------------------------------------
        # BLOCO 3: TABELA DE PRÉVIA COM MULTI-SELEÇÃO (Ctrl/Shift+Clique)
        # --------------------------------------------------------------
        prev_wrap = tk.Frame(card, bg=TEMA["campo"], highlightbackground=TEMA["borda"], highlightthickness=1)
        prev_wrap.pack(fill="both", expand=True)
        prev_wrap.rowconfigure(0, weight=1)
        prev_wrap.columnconfigure(0, weight=1)

        cols_prev = ("qntd", "placa", "estaca_ini", "estaca_fim", "pista", "faixa", "espessura", "estaca_ensaio", "vinculo")
        self.tree_previa = ttk.Treeview(
            prev_wrap,
            columns=cols_prev,
            show="headings",
            height=8,
            selectmode="extended",
            style="CP.Treeview",
        )
        self.tree_previa.tag_configure("alinhado", background=TEMA["verde_bg"], foreground=TEMA["verde_fg"])
        self.tree_previa.tag_configure("manual", background=TEMA["azul_bg"], foreground=TEMA["azul_fg"])
        self.tree_previa.tag_configure("impar", background=TEMA["zebra"], foreground=TEMA["texto"])
        self.tree_previa.tag_configure("faixa_alt", background="#192844", foreground=TEMA["texto"])
        self.tree_previa.tag_configure("faixa_alt_impar", background="#1E2F4F", foreground=TEMA["texto"])

        for col_id, titulo, largura, stretch in (
            ("qntd", "#", 28, False),
            ("placa", "Placa", 74, False),
            ("estaca_ini", "Est. Ini", 68, True),
            ("estaca_fim", "Est. Fim", 68, True),
            ("pista", "Pista", 56, False),
            ("faixa", "Faixa", 52, False),
            ("espessura", "Esp.", 42, False),
            ("estaca_ensaio", "Ensaio", 68, True),
            ("vinculo", "Origem", 68, False),
        ):
            self.tree_previa.heading(col_id, text=titulo)
            self.tree_previa.column(col_id, width=largura, minwidth=26, anchor="center", stretch=stretch)

        self.tree_previa.grid(row=0, column=0, sticky="nsew")
        sb_prev = ttk.Scrollbar(prev_wrap, orient="vertical", command=self.tree_previa.yview, style="CP.Vertical.TScrollbar")
        sb_prev.grid(row=0, column=1, sticky="ns")
        sb_prev_x = ttk.Scrollbar(prev_wrap, orient="horizontal", command=self.tree_previa.xview, style="CP.Horizontal.TScrollbar")
        sb_prev_x.grid(row=1, column=0, sticky="ew")
        self.tree_previa.configure(yscrollcommand=sb_prev.set, xscrollcommand=sb_prev_x.set)

        self.tree_previa.bind("<<TreeviewSelect>>", self._ao_selecionar_linhas_previa)
        self.tree_previa.bind("<Double-1>", self._editar_linha_duplo_clique_popup)
        self.tree_previa.bind("<Return>", lambda e: self._editar_linha_selecionada_popup())
        self.tree_previa.bind("<Delete>", lambda e: self._remover_linha_inline())
        self.tree_previa.bind("<Control-a>", self._selecionar_todas_linhas_previa)
        self.tree_previa.bind("<Control-A>", self._selecionar_todas_linhas_previa)
        self.tree_previa.bind("<ButtonPress-1>", self._iniciar_drag_linha_previa)
        self.tree_previa.bind("<B1-Motion>", self._mover_drag_linha_previa)
        self.tree_previa.bind("<ButtonRelease-1>", self._finalizar_drag_linha_previa)

        self.empty_previa_box = tk.Frame(prev_wrap, bg=TEMA["campo"])
        self.lbl_empty_previa = tk.Label(
            self.empty_previa_box,
            text="Selecione ou crie uma ficha ao lado para visualizar e editar aqui.",
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 8),
            wraplength=360,
            justify="center",
        )
        self.lbl_empty_previa.pack(pady=(0, 6))
        self.btn_empty_nova_linha = criar_botao(
            self.empty_previa_box,
            "+ Adicionar Nova Linha",
            self._adicionar_nova_linha_popup,
            bg=TEMA["primaria"],
            fg="#FFFFFF",
            padx=12,
            pady=4,
            font_size=8,
        )

        # --------------------------------------------------------------
        # BLOCO 4: BARRA DE MULTI-SELEÇÃO E IMPRESSÃO PARCIAL DO LANÇAMENTO
        # --------------------------------------------------------------
        sel_bar = tk.Frame(
            card,
            bg=TEMA["campo"],
            highlightbackground=TEMA["borda"],
            highlightthickness=1,
            padx=7,
            pady=4,
        )
        sel_bar.pack(fill="x", pady=(5, 0))

        self.btn_imp_sel_previa = criar_botao(
            sel_bar,
            "🖨 Imp. Selecionadas",
            self._abrir_impressao_linhas_selecionadas,
            bg=TEMA["cinza_btn"],
            fg=TEMA["texto_sec"],
            padx=9,
            pady=2,
            font_size=7,
        )
        self.btn_imp_sel_previa.pack(side="right")

        self.btn_limpar_sel_previa = criar_botao(
            sel_bar,
            "Limpar",
            self._limpar_selecao_linhas_previa,
            bg=TEMA["cinza_btn"],
            fg=TEMA["texto_sec"],
            padx=7,
            pady=2,
            font_size=7,
            bold=False,
        )
        self.btn_limpar_sel_previa.pack(side="right", padx=(0, 4))

        self.btn_sel_todas_previa = criar_botao(
            sel_bar,
            "Todas",
            self._selecionar_todas_linhas_previa,
            bg=TEMA["cinza_btn"],
            fg=TEMA["texto"],
            padx=7,
            pady=2,
            font_size=7,
            bold=False,
        )
        self.btn_sel_todas_previa.pack(side="right", padx=(0, 4))

        self.lbl_sel_previa = tk.Label(
            sel_bar,
            text="Ctrl/Shift+Clique: selecionar partes • 0 selecionada(s)",
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7),
            anchor="w",
        )
        self.lbl_sel_previa.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self._botoes_editor_inline = (
            self.btn_cab_aplicar_esp,
            self.btn_cab_conferido,
            self.btn_ln_editar,
            self.btn_ln_nova,
            self.btn_ln_subir,
            self.btn_ln_descer,
            self.btn_ln_excluir,
            self.btn_ln_recalc,
            self.btn_ln_limpar_est,
            self.btn_sel_todas_previa,
            self.btn_limpar_sel_previa,
            self.btn_imp_sel_previa,
        )

    def _construir_barra_acoes_rodape(self, parent):
        sep = tk.Frame(parent, bg=TEMA["borda"], height=1)
        sep.pack(side="bottom", fill="x")

        bar = tk.Frame(parent, bg=TEMA["header"], padx=12, pady=8)
        bar.pack(side="bottom", fill="x")

        # Botões empacotados PRIMEIRO à direita para garantir visibilidade total em qualquer largura
        btns_box = tk.Frame(bar, bg=TEMA["header"])
        btns_box.pack(side="right")

        criar_botao(
            btns_box,
            "Limpar Tudo",
            self.limpar_documentos,
            bg=TEMA["cinza_btn"],
            fg=TEMA["texto"],
            padx=11,
            pady=6,
            font_size=8,
        ).pack(side="left", padx=(0, 6))

        criar_botao(
            btns_box,
            "Gerar Excel (.xlsx)",
            lambda: self.iniciar_processamento_async(gerar_pdf=False),
            bg=TEMA["primaria"],
            fg="#FFFFFF",
            padx=12,
            pady=6,
            font_size=8,
        ).pack(side="left", padx=(0, 6))

        criar_botao(
            btns_box,
            "SALVAR PDF",
            lambda: self.iniciar_processamento_async(gerar_pdf=True),
            bg=TEMA["azul"],
            fg="#FFFFFF",
            padx=13,
            pady=6,
            font_size=8,
        ).pack(side="left", padx=(0, 6))

        criar_botao(
            btns_box,
            "🖨 IMPRIMIR DIRETO",
            self.abrir_dialogo_impressao_direta,
            bg=TEMA["ciano"],
            fg="#FFFFFF",
            padx=14,
            pady=6,
            font_size=8,
        ).pack(side="left")

        self.lbl_prontidao = tk.Label(
            bar,
            text="Selecione o modelo e carregue ou crie suas fichas.",
            bg=TEMA["header"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.lbl_prontidao.pack(side="left", fill="x", expand=True, padx=(0, 10))

    def _construir_barra_status(self, parent):
        st = tk.Frame(parent, bg=TEMA["bg_status"], height=26, padx=12)
        st.pack(side="bottom", fill="x")
        st.pack_propagate(False)

        criar_botao(
            st,
            "✎ Focar Editor da Ficha",
            self.abrir_conferencia_selecionado,
            bg=TEMA["bg_status"],
            fg=TEMA["azul_fg"],
            padx=6,
            pady=1,
            font_size=8,
            bold=False,
        ).pack(side="right")

        self.lbl_status_esq = tk.Label(
            st,
            text="● Aguardando planilha modelo",
            bg=TEMA["bg_status"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.lbl_status_esq.pack(side="left", fill="x", expand=True)

    # ------------------------------------------------------------------
    # INTERAÇÕES, PERSISTÊNCIA DO MODELO E GESTÃO DE FICHAS
    # ------------------------------------------------------------------

    def _atualizar_info_impressora_padrao(self):
        padrao, _ = obter_impressoras_disponiveis()
        if padrao:
            curto = padrao if len(padrao) <= 27 else padrao[:24] + "…"
            self.lbl_impressora_padrao.config(text=curto, fg=TEMA["ciano_fg"])
        else:
            self.lbl_impressora_padrao.config(text="Padrão do sistema", fg=TEMA["texto_sec"])

    def _selecionar_todas_fichas(self, event=None):
        children = self.tree.get_children()
        if children:
            self.tree.selection_set(children)
        return "break"

    @staticmethod
    def _focar_campo(widget):
        """Move o foco para o campo informado e seleciona o texto quando editável."""
        widget.focus_set()
        if isinstance(widget, (tk.Entry, ttk.Entry)):
            with suppress(Exception):
                widget.selection_range(0, tk.END)
                widget.icursor(tk.END)

    def _obter_tarefa_ativa(self):
        if self._indice_previa_atual is not None and 0 <= self._indice_previa_atual < len(self.tarefas):
            return self.tarefas[self._indice_previa_atual]
        return None

    def _definir_estado_editor_inline(self, habilitado: bool):
        st_entry = "normal" if habilitado else "disabled"
        st_combo = "readonly" if habilitado else "disabled"
        for w in self._campos_cabecalho_inline:
            w.configure(state=st_combo if isinstance(w, ttk.Combobox) else st_entry)
        for btn in self._botoes_editor_inline:
            btn.configure(state=st_entry)

    def _selecionar_ficha_por_indice(self, idx: int, focar_editor: bool = False):
        if self._indice_previa_atual is not None and self._indice_previa_atual != idx:
            self._salvar_cabecalho_inline(silencioso=True)
        children = self.tree.get_children()
        if 0 <= idx < len(children):
            self._atualizando_ui = True
            try:
                self.tree.selection_set(children[idx])
                self.tree.see(children[idx])
            finally:
                self._atualizando_ui = False
            self._atualizar_previa_ficha(idx)
            if focar_editor:
                self._focar_campo(self.ent_cab_data)

    def _ao_selecionar_ficha_tabela(self, event=None):
        if self._atualizando_ui:
            return
        sel = self.tree.selection()
        novo_idx = self.tree.index(sel[0]) if sel else None
        if self._indice_previa_atual is not None and self._indice_previa_atual != novo_idx:
            self._salvar_cabecalho_inline(silencioso=True)
        self._atualizar_previa_ficha(novo_idx)

    def _abrir_conferencia_indice(self, idx: int):
        """Seleciona a ficha e foca o cabeçalho na própria tela principal (sem abrir outra tela)."""
        if 0 <= idx < len(self.tarefas):
            self._selecionar_ficha_por_indice(idx, focar_editor=True)

    def criar_ficha_manual(self):
        """Cria uma nova ficha manual direto na tela principal e foca o cabeçalho editável."""
        self._salvar_cabecalho_inline(silencioso=True)
        self._contador_manual += 1
        proj_atual = "818 GAP"
        nomes_existentes = {os.path.basename(t["doc"]).upper() for t in self.tarefas}
        num = self._contador_manual
        while f"FICHA MANUAL {num:02d}" in nomes_existentes:
            num += 1
        self._contador_manual = num
        nome_doc = f"FICHA MANUAL {num:02d}"

        nova_tarefa = {
            "doc": nome_doc,
            "saida": gerar_nome_arquivo_saida(nome_doc, proj_atual, ""),
            "data_producao": datetime.datetime.now(),
            "codigo_projeto": proj_atual,
            "projeto_tipo": proj_atual,
            "equipe": "",
            "espessura_global": None,
            "registros": [],
            "linhas_planilha": [],
            "alinhados_count": 0,
            "conferido": False,
            "manual": True,
        }
        self.tarefas.append(nova_tarefa)
        novo_idx = len(self.tarefas) - 1
        self._indice_previa_atual = novo_idx
        self.recalcular_alinhamentos()
        self.root.after(20, lambda: self._focar_campo(self.ent_cab_data))

    def _eh_projeto_866_tarefa(self, tarefa) -> bool:
        return bool(tarefa) and _obter_codigo_projeto(tarefa) == "866"

    def _estacas_usadas_tarefa(self, tarefa, ignorar_idx=None, pista: str = None, faixa: str = None) -> set:
        usadas = set()
        pista_alvo = _limpar_pista(pista).upper() if pista is not None else None
        faixa_alvo = normalizar_faixa(faixa, "1") if faixa is not None else None
        for i, item in enumerate(tarefa["linhas_planilha"]):
            if ignorar_idx is not None and i == ignorar_idx:
                continue
            if pista_alvo is not None and _limpar_pista(item.get("pista", "")).upper() != pista_alvo:
                continue
            if faixa_alvo is not None and normalizar_faixa(item.get("faixa"), "1") != faixa_alvo:
                continue
            txt = str(item.get("estaca_ensaio") or "").strip()
            if txt:
                with suppress(ValueError):
                    usadas.add(parse_km_para_metros(txt))
        return usadas

    def _sugerir_estaca_ensaio_tarefa(self, tarefa, ini_m: int, fim_m: int, ignorar_idx=None, pista: str = None, faixa: str = None) -> str:
        cod = _obter_codigo_projeto(tarefa)
        if cod == "866":
            lo_m, hi_m = min(ini_m, fim_m), max(ini_m, fim_m)
            ens_m = _escolher_estaca_unica_866(
                (ini_m + fim_m) * 0.5,
                lo_m,
                hi_m,
                self._estacas_usadas_tarefa(tarefa, ignorar_idx=ignorar_idx, pista=pista, faixa=faixa),
            )
            return formatar_km(ens_m)
        if cod in ("889", "804"):
            return formatar_km(int(((ini_m + fim_m) / 2.0 + 5) // 10) * 10)
        direcao = 1 if fim_m >= ini_m else -1
        ens_m = int(round((ini_m + direcao * 30) / 10.0) * 10)
        return formatar_km(ens_m)

    def _criar_dict_nova_linha_tarefa(self, tarefa):
        esp_padrao = tarefa.get("espessura_global")
        linhas = tarefa["linhas_planilha"]
        if linhas:
            base = linhas[-1]
            try:
                ini_m = parse_km_para_metros(base["estaca_fim"])
                ant_ini_m = parse_km_para_metros(base["estaca_ini"])
                direcao = 1 if ini_m >= ant_ini_m else -1
                fim_m = max(0, ini_m + direcao * 100)
                nova_ini = formatar_km(ini_m)
                nova_fim = formatar_km(fim_m)
                nova_ens = self._sugerir_estaca_ensaio_tarefa(
                    tarefa,
                    ini_m,
                    fim_m,
                    pista=base.get("pista", "LESTE"),
                    faixa=normalizar_faixa(base.get("faixa"), "1"),
                )
            except Exception:
                nova_ini, nova_fim, nova_ens = base.get("estaca_fim", ""), "", ""

            return {
                "qntd": len(linhas) + 1,
                "placa": base.get("placa", ""),
                "estaca_ini": nova_ini,
                "estaca_fim": nova_fim,
                "pista": base.get("pista", "LESTE"),
                "faixa": normalizar_faixa(base.get("faixa"), "1"),
                "espessura": base.get("espessura") if base.get("espessura") is not None else esp_padrao,
                "estaca_ensaio": nova_ens,
                "estaca_ensaio_orig": nova_ens,
                "trava_ensaio": False,
                "alinhado_com_866": False,
            }

        return {
            "qntd": 1,
            "placa": "",
            "estaca_ini": "",
            "estaca_fim": "",
            "pista": "LESTE",
            "faixa": "1",
            "espessura": esp_padrao,
            "estaca_ensaio": "",
            "estaca_ensaio_orig": "",
            "trava_ensaio": False,
            "alinhado_com_866": False,
        }

    def _atualizar_linha_ficha_na_arvore_esq(self, idx: int):
        """Atualiza visualmente apenas a linha da ficha na tabela da esquerda e nos KPIs."""
        if not (0 <= idx < len(self.tarefas)):
            return
        children = self.tree.get_children()
        if idx >= len(children):
            return
        t = self.tarefas[idx]
        linhas = t["linhas_planilha"]
        qtd = len(linhas)
        com_estaca = sum(1 for l in linhas if str(l.get("estaca_ensaio") or "").strip())
        alinhados = t.get("alinhados_count", 0)
        cod_t = _obter_codigo_projeto(t)
        qtd_fx = len({normalizar_faixa(l.get("faixa"), "1") for l in linhas}) if cod_t in ("818", "915") else 1
        if qtd > 0 and com_estaca == 0:
            ensaios_txt = f"{qtd} (s/ est)"
        elif alinhados > 0:
            ensaios_txt = f"{qtd} ({alinhados} al)"
        elif qtd_fx > 1:
            ensaios_txt = f"{qtd} ({qtd_fx} fx)"
        else:
            ensaios_txt = str(qtd)
        status_txt = "✓ OK" if t["conferido"] else "● Revisar"
        tag = ("conferido",) if t["conferido"] else (("impar",) if idx % 2 == 1 else ("pendente",))
        self.tree.item(
            children[idx],
            values=(idx + 1, _nome_exibicao_tarefa(t), t["projeto_tipo"], ensaios_txt, status_txt),
            tags=tag,
        )
        total_ensaios = sum(len(x["linhas_planilha"]) for x in self.tarefas)
        total_conferidas = sum(1 for x in self.tarefas if x["conferido"])
        self.lbl_kpi_fichas.config(text=f"{len(self.tarefas)}  ({total_conferidas} rev.)")
        self.lbl_kpi_ensaios.config(text=f"{total_ensaios} ensaios")
        self._atualizar_prontidao()

    def _atualizar_botao_conferido_inline(self, tarefa):
        if tarefa and tarefa.get("conferido"):
            self.btn_cab_conferido.config(
                text="✓ Conferido",
                bg=TEMA["primaria"],
                fg="#FFFFFF",
                activebackground=TEMA["primaria"],
                activeforeground="#FFFFFF",
            )
        else:
            self.btn_cab_conferido.config(
                text="✓ Marcar OK",
                bg=TEMA["verde_bg"],
                fg=TEMA["verde_fg"],
                activebackground=TEMA["verde_bg"],
                activeforeground=TEMA["verde_fg"],
            )

    def _sincronizar_nome_saida_inline(self, event=None):
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None or self._atualizando_ui:
            return
        atual = self.ent_cab_saida.get().strip()
        novo_auto = gerar_nome_arquivo_saida(
            tarefa["doc"],
            self.cmb_cab_proj.get(),
            self.ent_cab_equipe.get().strip(),
        )
        if not atual or atual == self._ultimo_nome_auto_cab:
            self.ent_cab_saida.delete(0, tk.END)
            self.ent_cab_saida.insert(0, novo_auto)
        self._ultimo_nome_auto_cab = novo_auto

    def _salvar_cabecalho_inline(self, silencioso: bool = False) -> bool:
        """Persiste os dados do cabeçalho inline na tarefa ativa."""
        if self._atualizando_ui:
            return True
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None:
            return True

        txt_data = self.ent_cab_data.get().strip()
        data_n = None
        if txt_data:
            try:
                data_n = datetime.datetime.strptime(txt_data, "%d/%m/%Y")
            except ValueError:
                if silencioso:
                    return False
                messagebox.showerror("Data Inválida", "Use o formato DD/MM/AAAA no campo Data.", parent=self.root)
                self._focar_campo(self.ent_cab_data)
                return False

        equipe_n = RE_ESPACOS_MULTIPLOS.sub(" ", self.ent_cab_equipe.get().strip()).upper()
        proj_n = self.cmb_cab_proj.get() or tarefa.get("projeto_tipo", "818 GAP")
        esp_padrao = normalizar_espessura(self.ent_cab_esp.get())

        saida_bruta = self.ent_cab_saida.get().strip()
        if not saida_bruta:
            saida_n = gerar_nome_arquivo_saida(tarefa["doc"], proj_n, equipe_n)
        else:
            stem = saida_bruta[:-5] if saida_bruta.lower().endswith(".xlsx") else saida_bruta
            stem_limpo = sanitizar_nome_arquivo(stem) or "FICHA"
            saida_n = f"{stem_limpo}.xlsx"

        tarefa["data_producao"] = data_n
        tarefa["equipe"] = equipe_n
        tarefa["projeto_tipo"] = proj_n
        tarefa["codigo_projeto"] = proj_n
        tarefa["espessura_global"] = esp_padrao if esp_padrao != '"' else None
        tarefa["saida"] = saida_n
        self._ultimo_nome_auto_cab = gerar_nome_arquivo_saida(tarefa["doc"], proj_n, equipe_n)

        if self._indice_previa_atual is not None:
            self._atualizar_linha_ficha_na_arvore_esq(self._indice_previa_atual)
        return True

    def _avancar_campo_cabecalho_inline(self, idx_atual: int):
        if idx_atual == 0:
            if not self._salvar_cabecalho_inline(silencioso=False):
                return "break"
        elif idx_atual == 2:
            self._sincronizar_nome_saida_inline()
            self._salvar_cabecalho_inline(silencioso=True)
        else:
            self._salvar_cabecalho_inline(silencioso=True)

        if idx_atual + 1 < len(self._campos_cabecalho_inline):
            self._focar_campo(self._campos_cabecalho_inline[idx_atual + 1])
        else:
            tarefa = self._obter_tarefa_ativa()
            if tarefa is not None:
                if not tarefa["linhas_planilha"]:
                    self._adicionar_nova_linha_popup()
                else:
                    self.tree_previa.focus_set()
                    children = self.tree_previa.get_children()
                    if children and not self.tree_previa.selection():
                        self.tree_previa.selection_set(children[0])
                        self.tree_previa.focus(children[0])
        return "break"

    def _ao_mudar_projeto_inline(self, event=None):
        if self._atualizando_ui:
            return
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None:
            return
        novo_proj = self.cmb_cab_proj.get()
        tarefa["projeto_tipo"] = novo_proj
        tarefa["codigo_projeto"] = novo_proj
        if tarefa.get("registros"):
            tarefa["linhas_planilha"] = gerar_subtrechos(tarefa["registros"], projeto_tipo=novo_proj)
        self._sincronizar_nome_saida_inline()
        self._salvar_cabecalho_inline(silencioso=True)
        self.recalcular_alinhamentos()

    def _aplicar_espessura_todas_inline(self):
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None:
            return
        val = normalizar_espessura(self.ent_cab_esp.get())
        if val is None or val == '"':
            messagebox.showwarning("Aviso", "Digite uma espessura válida no campo 'Esp. (cm)'.", parent=self.root)
            self._focar_campo(self.ent_cab_esp)
            return
        tarefa["espessura_global"] = val
        for item in tarefa["linhas_planilha"]:
            if item.get("espessura") != '"':
                item["espessura"] = val
        sel_p = self.tree_previa.selection()
        manter_ln = self.tree_previa.index(sel_p[0]) if sel_p else None
        self._atualizar_previa_ficha(self._indice_previa_atual, manter_linha_idx=manter_ln)

    def _alternar_conferido_inline(self):
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None:
            return
        if not self._salvar_cabecalho_inline(silencioso=False):
            return
        if not tarefa["linhas_planilha"] and not tarefa.get("conferido"):
            messagebox.showwarning("Sem Linhas", "Adicione pelo menos 1 linha antes de marcar a ficha como conferida.", parent=self.root)
            return
        tarefa["conferido"] = not bool(tarefa.get("conferido"))
        self._atualizar_botao_conferido_inline(tarefa)
        if self._indice_previa_atual is not None:
            self._atualizar_linha_ficha_na_arvore_esq(self._indice_previa_atual)
        self._renderizar_tiles_arquivos()

    # ------------------------------------------------------------------
    # POPUP DEDICADO APENAS PARA EDITAR OU CRIAR NOVA LINHA (COM ENTER)
    # ------------------------------------------------------------------

    def _editar_linha_duplo_clique_popup(self, event):
        item_id = self.tree_previa.identify_row(event.y)
        if item_id:
            self._abrir_editor_linha_popup(linha_idx=self.tree_previa.index(item_id), eh_nova=False)

    def _editar_linha_selecionada_popup(self):
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None:
            return
        sel = self.tree_previa.selection()
        if not sel:
            messagebox.showwarning("Aviso", "Selecione uma linha na prévia para editar.", parent=self.root)
            return
        self._abrir_editor_linha_popup(linha_idx=self.tree_previa.index(sel[0]), eh_nova=False)

    def _adicionar_nova_linha_popup(self):
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None:
            return
        self._salvar_cabecalho_inline(silencioso=True)
        self._abrir_editor_linha_popup(linha_idx=None, eh_nova=True)

    def _abrir_editor_linha_popup(self, linha_idx=None, eh_nova: bool = False):
        """Abre a tela de edição/criação de linha. Enter avança os campos e, no último campo,
        salva a linha e já inicia a próxima na mesma janela (sem voltar para a tela principal)."""
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None:
            return
        self._salvar_cabecalho_inline(silencioso=True)

        pop = tk.Toplevel(self.root)
        pop.geometry("490x425")
        pop.configure(bg=TEMA["bg"])
        pop.resizable(False, False)
        pop.grab_set()

        card_ext, form = criar_card(pop, padx=16, pady=14)
        card_ext.pack(fill="both", expand=True, padx=14, pady=14)
        form.columnconfigure(1, weight=1)

        rotulos_campos = (
            "Placa:",
            "Estaca Inicial (ex: 214+565):",
            "Estaca Final (ex: 214+465):",
            "Pista / Sentido:",
            "Faixa/Cabine (1, 2, FS, ACOST., AVI 01):",
            "Espessura (cm ou \"\"):",
            "Estaca Ensaio (ex: 214+535):",
        )

        entries = []
        for row_i, label_txt in enumerate(rotulos_campos):
            tk.Label(form, text=label_txt, bg=TEMA["card"], fg=TEMA["texto_sec"], font=("Segoe UI", 8, "bold")).grid(row=row_i, column=0, sticky="w", pady=6)
            ent = ttk.Entry(form, width=18, style="CP.TEntry")
            ent.grid(row=row_i, column=1, sticky="ew", padx=(10, 0), pady=6)
            entries.append(ent)

        estado = {
            "idx": linha_idx,
            "eh_nova": bool(eh_nova or linha_idx is None),
            "ini_fim": ("", ""),
            "ensaio_auto": "",
        }

        lbl_feedback = tk.Label(
            form,
            text="Enter: próximo campo • No último campo, Enter salva e já inicia nova linha (Esc fecha)",
            bg=TEMA["card"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7),
            anchor="w",
        )
        lbl_feedback.grid(row=len(rotulos_campos), column=0, columnspan=2, sticky="w", pady=(6, 0))

        def _carregar_no_formulario(alvo_idx, eh_nova_flag: bool, msg_feedback: str = ""):
            estado["eh_nova"] = bool(eh_nova_flag)
            if eh_nova_flag:
                estado["idx"] = None
                dados = self._criar_dict_nova_linha_tarefa(tarefa)
                num_linha = len(tarefa["linhas_planilha"]) + 1
            else:
                estado["idx"] = alvo_idx
                dados = tarefa["linhas_planilha"][alvo_idx]
                num_linha = dados.get("qntd", alvo_idx + 1)

            esp_v = dados.get("espessura")
            esp_s = '"' if esp_v == '"' else (str(esp_v) if esp_v is not None else "")
            valores = (
                dados.get("placa", ""),
                dados.get("estaca_ini", ""),
                dados.get("estaca_fim", ""),
                dados.get("pista", "LESTE"),
                normalizar_faixa(dados.get("faixa"), "1"),
                esp_s,
                dados.get("estaca_ensaio", ""),
            )
            for ent, val_str in zip(entries, valores):
                ent.delete(0, tk.END)
                ent.insert(0, val_str)

            estado["ini_fim"] = (valores[1], valores[2])
            estado["ensaio_auto"] = valores[6]

            pop.title(f"Nova Linha #{num_linha}" if eh_nova_flag else f"Editar Linha #{num_linha}")
            if msg_feedback:
                lbl_feedback.config(text=msg_feedback, fg=TEMA["verde_fg"])
            else:
                lbl_feedback.config(
                    text="Enter: próximo campo • No último campo, Enter salva e já inicia nova linha (Esc fecha)",
                    fg=TEMA["texto_suave"],
                )
            self._focar_campo(entries[0])

        def _atualizar_estaca_ensaio_sugerida():
            atual_ens = entries[6].get().strip()
            ini_txt = entries[1].get().strip()
            fim_txt = entries[2].get().strip()
            alterou_trecho = (ini_txt, fim_txt) != estado["ini_fim"]
            pode_sugerir = (not atual_ens) or (estado["eh_nova"] and alterou_trecho and atual_ens == estado["ensaio_auto"])
            if pode_sugerir:
                with suppress(ValueError):
                    ini_m = parse_km_para_metros(ini_txt)
                    fim_m = parse_km_para_metros(fim_txt)
                    sug = self._sugerir_estaca_ensaio_tarefa(
                        tarefa,
                        ini_m,
                        fim_m,
                        ignorar_idx=estado["idx"],
                        pista=entries[3].get().strip().upper() or "LESTE",
                        faixa=normalizar_faixa(entries[4].get(), "1"),
                    )
                    if sug:
                        entries[6].delete(0, tk.END)
                        entries[6].insert(0, sug)
                        estado["ini_fim"] = (ini_txt, fim_txt)
                        estado["ensaio_auto"] = sug

        def salvar_edicao(iniciar_nova_linha: bool = False):
            eh_nova_atual = estado["eh_nova"] or estado["idx"] is None
            ignorar_idx = None if eh_nova_atual else estado["idx"]
            try:
                placa_txt = corrigir_placa(entries[0].get())
                if not placa_txt:
                    messagebox.showwarning("Placa Obrigatória", "Informe a placa do caminhão.", parent=pop)
                    self._focar_campo(entries[0])
                    return

                est_ini_fmt = formatar_km(parse_km_para_metros(entries[1].get().strip()))
                est_fim_fmt = formatar_km(parse_km_para_metros(entries[2].get().strip()))
                est_ens_txt = entries[6].get().strip()
                esp_txt_input = entries[5].get().strip()
                novo_est_ens = ""
                pista_atual_ed = entries[3].get().strip().upper() or "LESTE"
                faixa_atual_ed = normalizar_faixa(entries[4].get(), "1")
                if est_ens_txt:
                    ens_m = parse_km_para_metros(est_ens_txt)
                    if self._eh_projeto_866_tarefa(tarefa) and ens_m in self._estacas_usadas_tarefa(
                        tarefa,
                        ignorar_idx=ignorar_idx,
                        pista=pista_atual_ed,
                        faixa=faixa_atual_ed,
                    ):
                        messagebox.showwarning(
                            "Estaca Duplicada (866)",
                            f"A estaca de ensaio {formatar_km(ens_m)} já está em uso na mesma pista/faixa ({pista_atual_ed} / {faixa_atual_ed}) desta ficha 866.\n"
                            "Os ensaios do projeto 866 não podem se repetir na mesma estaca da mesma faixa.",
                            parent=pop,
                        )
                        self._focar_campo(entries[6])
                        return
                    novo_est_ens = formatar_km(ens_m)

                esp_val = '"' if esp_txt_input == '"' else normalizar_espessura(esp_txt_input)
                if esp_val is None and tarefa.get("espessura_global") not in (None, '"'):
                    esp_val = tarefa["espessura_global"]

                if eh_nova_atual:
                    linha_salva_ref = {
                        "qntd": len(tarefa["linhas_planilha"]) + 1,
                        "placa": placa_txt,
                        "estaca_ini": est_ini_fmt,
                        "estaca_fim": est_fim_fmt,
                        "pista": entries[3].get().strip().upper() or "LESTE",
                        "faixa": normalizar_faixa(entries[4].get(), "1"),
                        "espessura": esp_val,
                        "estaca_ensaio": novo_est_ens,
                        "estaca_ensaio_orig": novo_est_ens,
                        "trava_ensaio": True,
                        "alinhado_com_866": False,
                    }
                    tarefa["linhas_planilha"].append(linha_salva_ref)
                else:
                    idx_salva_orig = estado["idx"]
                    item_orig = tarefa["linhas_planilha"][idx_salva_orig]
                    alterou_ensaio = novo_est_ens != (item_orig.get("estaca_ensaio") or "")
                    linha_salva_ref = {
                        "qntd": item_orig.get("qntd", idx_salva_orig + 1),
                        "placa": placa_txt,
                        "estaca_ini": est_ini_fmt,
                        "estaca_fim": est_fim_fmt,
                        "pista": entries[3].get().strip().upper() or "LESTE",
                        "faixa": normalizar_faixa(entries[4].get(), "1"),
                        "espessura": esp_val,
                        "estaca_ensaio": novo_est_ens,
                        "estaca_ensaio_orig": novo_est_ens if alterou_ensaio else item_orig.get("estaca_ensaio_orig", novo_est_ens),
                        "trava_ensaio": True if alterou_ensaio else bool(item_orig.get("trava_ensaio")),
                        "alinhado_com_866": False if alterou_ensaio else bool(item_orig.get("alinhado_com_866")),
                    }
                    tarefa["linhas_planilha"][idx_salva_orig] = linha_salva_ref

                _organizar_linhas_por_faixa_818_915(tarefa["linhas_planilha"], _obter_codigo_projeto(tarefa))
                idx_salva = next(
                    (i_r for i_r, x in enumerate(tarefa["linhas_planilha"]) if x is linha_salva_ref),
                    len(tarefa["linhas_planilha"]) - 1,
                )

                self.total_pares_alinhados = alinhar_ensaios_866_889_804(self.tarefas)
                self.atualizar_tabela(manter_linha_idx=idx_salva)

                if iniciar_nova_linha:
                    prox_num = len(tarefa["linhas_planilha"]) + 1
                    num_exib_salva = linha_salva_ref.get("qntd", idx_salva + 1)
                    _carregar_no_formulario(
                        None,
                        eh_nova_flag=True,
                        msg_feedback=f"✓ Linha #{num_exib_salva} (Faixa {linha_salva_ref['faixa']}) salva! Preenchendo Nova Linha #{prox_num} (Esc para fechar)",
                    )
                else:
                    pop.destroy()
            except Exception as e:
                messagebox.showerror("Erro de Formato", f"Verifique os valores digitados.\nDetalhe: {e}", parent=pop)

        def _avancar_campo_linha(i_atual: int):
            if i_atual + 1 < len(entries):
                if i_atual + 1 == 6:
                    _atualizar_estaca_ensaio_sugerida()
                self._focar_campo(entries[i_atual + 1])
            else:
                salvar_edicao(iniciar_nova_linha=True)
            return "break"

        for i_ent, ent in enumerate(entries):
            ent.bind("<Return>", lambda e, i=i_ent: _avancar_campo_linha(i))
            ent.bind("<KP_Enter>", lambda e, i=i_ent: _avancar_campo_linha(i))

        botoes_pop = tk.Frame(form, bg=TEMA["card"])
        botoes_pop.grid(row=len(rotulos_campos) + 1, column=0, columnspan=2, pady=(10, 0), sticky="e")
        criar_botao(
            botoes_pop,
            "Cancelar / Fechar",
            pop.destroy,
            bg=TEMA["cinza_btn"],
            padx=12,
            pady=6,
            font_size=8,
        ).pack(side="left", padx=(0, 6))
        criar_botao(
            botoes_pop,
            "Salvar e Fechar",
            lambda: salvar_edicao(iniciar_nova_linha=False),
            bg=TEMA["azul"],
            fg="#FFFFFF",
            padx=12,
            pady=6,
            font_size=8,
        ).pack(side="left", padx=(0, 6))
        criar_botao(
            botoes_pop,
            "Salvar e + Nova Linha",
            lambda: salvar_edicao(iniciar_nova_linha=True),
            bg=TEMA["primaria"],
            fg="#FFFFFF",
            padx=14,
            pady=6,
            font_size=8,
        ).pack(side="left")

        pop.bind("<Escape>", lambda e: pop.destroy())
        _carregar_no_formulario(linha_idx, eh_nova_flag=(eh_nova or linha_idx is None))
        pop.after(20, lambda: self._focar_campo(entries[0]))

    def _ao_selecionar_linhas_previa(self, event=None):
        if self._atualizando_ui:
            return
        self._atualizar_barra_selecao_previa()

    def _selecionar_todas_linhas_previa(self, event=None):
        children = self.tree_previa.get_children()
        if children:
            self.tree_previa.selection_set(children)
            self._atualizar_barra_selecao_previa()
        return "break"

    def _limpar_selecao_linhas_previa(self):
        sel = self.tree_previa.selection()
        if sel:
            self.tree_previa.selection_remove(sel)
            self._atualizar_barra_selecao_previa()

    def _atualizar_barra_selecao_previa(self):
        tarefa = self._obter_tarefa_ativa()
        total_ln = len(tarefa["linhas_planilha"]) if tarefa else 0
        qtd_sel = len(self.tree_previa.selection()) if tarefa and total_ln > 0 else 0

        if not tarefa or total_ln == 0:
            self.lbl_sel_previa.config(
                text="Ctrl/Shift+Clique: selecionar partes • 0 selecionada(s)",
                fg=TEMA["texto_suave"],
            )
            self.btn_imp_sel_previa.config(
                text="🖨 Imp. Selecionadas",
                bg=TEMA["cinza_btn"],
                fg=TEMA["texto_sec"],
                activebackground=TEMA["cinza_btn"],
                activeforeground=TEMA["texto_sec"],
            )
            return

        if qtd_sel > 0:
            self.lbl_sel_previa.config(
                text=f"✓ {qtd_sel} de {total_ln} linha(s) selecionada(s) (Ctrl/Shift+Clique)",
                fg=TEMA["ciano_fg"],
            )
            self.btn_imp_sel_previa.config(
                text=f"🖨 Imp. Selecionadas ({qtd_sel})",
                bg=TEMA["ciano"],
                fg="#FFFFFF",
                activebackground=TEMA["ciano"],
                activeforeground="#FFFFFF",
            )
        else:
            self.lbl_sel_previa.config(
                text=f"Ctrl/Shift+Clique: selecionar partes • 0 de {total_ln} selecionada(s)",
                fg=TEMA["texto_suave"],
            )
            self.btn_imp_sel_previa.config(
                text="🖨 Imp. Selecionadas",
                bg=TEMA["cinza_btn"],
                fg=TEMA["texto_sec"],
                activebackground=TEMA["cinza_btn"],
                activeforeground=TEMA["texto_sec"],
            )

    def _abrir_impressao_linhas_selecionadas(self):
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None:
            return
        if not self.tree_previa.selection():
            messagebox.showinfo(
                "Selecione as Linhas",
                "Selecione uma ou mais linhas na tabela de prévia para imprimir apenas essas partes do lançamento.\n\n"
                "Dica: segure Ctrl para escolher linhas alternadas ou Shift para selecionar um intervalo.",
                parent=self.root,
            )
            return
        self.abrir_dialogo_impressao_direta(escopo_inicial="linhas_previa")

    def _iniciar_drag_linha_previa(self, event):
        # Não inicia arraste quando Ctrl ou Shift estão pressionados para não interferir na multi-seleção
        if event.state & 0x0001 or event.state & 0x0004:
            self._drag_prev_idx = None
            self._drag_prev_moved = False
            return
        item_id = self.tree_previa.identify_row(event.y)
        if item_id:
            self._drag_prev_idx = self.tree_previa.index(item_id)
            self._drag_prev_moved = False

    def _mover_drag_linha_previa(self, event):
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None or self._drag_prev_idx is None:
            return
        if len(self.tree_previa.selection()) > 1:
            self._drag_prev_idx = None
            return
        item_alvo = self.tree_previa.identify_row(event.y)
        if not item_alvo:
            return
        idx_alvo = self.tree_previa.index(item_alvo)
        linhas = tarefa["linhas_planilha"]
        if idx_alvo != self._drag_prev_idx and 0 <= idx_alvo < len(linhas):
            cod_t = _obter_codigo_projeto(tarefa)
            if cod_t in ("818", "915"):
                fx_orig = normalizar_faixa(linhas[self._drag_prev_idx].get("faixa"), "1")
                fx_dest = normalizar_faixa(linhas[idx_alvo].get("faixa"), "1")
                if fx_orig != fx_dest:
                    return
            linhas.insert(idx_alvo, linhas.pop(self._drag_prev_idx))
            _organizar_linhas_por_faixa_818_915(linhas, cod_t)
            children = self.tree_previa.get_children()
            self.tree_previa.move(children[self._drag_prev_idx], "", idx_alvo)
            children_atual = self.tree_previa.get_children()
            for pos in range(len(linhas)):
                self.tree_previa.set(children_atual[pos], "qntd", linhas[pos]["qntd"])
            self._drag_prev_idx = idx_alvo
            self._drag_prev_moved = True

    def _finalizar_drag_linha_previa(self, event):
        if self._drag_prev_idx is not None:
            idx_final = self._drag_prev_idx
            moveu = self._drag_prev_moved
            self._drag_prev_idx = None
            self._drag_prev_moved = False
            if moveu:
                children = self.tree_previa.get_children()
                if 0 <= idx_final < len(children):
                    self.tree_previa.selection_set(children[idx_final])
                    self.tree_previa.see(children[idx_final])
                    self._atualizar_barra_selecao_previa()

    def _mover_linha_inline(self, direcao: int):
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None:
            return
        sel = self.tree_previa.selection()
        if not sel:
            messagebox.showwarning("Aviso", "Selecione uma ou mais linhas na prévia para mover.", parent=self.root)
            return
        linhas = tarefa["linhas_planilha"]
        cod_t = _obter_codigo_projeto(tarefa)
        indices = sorted(self.tree_previa.index(it) for it in sel)
        if direcao < 0:
            if indices[0] <= 0:
                return
            if cod_t in ("818", "915"):
                for idx in indices:
                    if normalizar_faixa(linhas[idx - 1].get("faixa"), "1") != normalizar_faixa(linhas[idx].get("faixa"), "1"):
                        return
            for idx in indices:
                linhas[idx - 1], linhas[idx] = linhas[idx], linhas[idx - 1]
            novos_indices = [i - 1 for i in indices]
        else:
            if indices[-1] >= len(linhas) - 1:
                return
            if cod_t in ("818", "915"):
                for idx in indices:
                    if normalizar_faixa(linhas[idx + 1].get("faixa"), "1") != normalizar_faixa(linhas[idx].get("faixa"), "1"):
                        return
            for idx in reversed(indices):
                linhas[idx], linhas[idx + 1] = linhas[idx + 1], linhas[idx]
            novos_indices = [i + 1 for i in indices]

        self._atualizar_previa_ficha(self._indice_previa_atual)
        children = self.tree_previa.get_children()
        itens_sel = [children[i] for i in novos_indices if 0 <= i < len(children)]
        if itens_sel:
            self.tree_previa.selection_set(itens_sel)
            self.tree_previa.see(itens_sel[0])
            self._atualizar_barra_selecao_previa()

    def _remover_linha_inline(self):
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None:
            return
        sel = self.tree_previa.selection()
        if not sel:
            messagebox.showwarning("Aviso", "Selecione uma ou mais linhas na prévia para excluir.", parent=self.root)
            return
        indices = sorted((self.tree_previa.index(it) for it in sel), reverse=True)
        if len(indices) > 1:
            if not messagebox.askyesno(
                "Excluir Linhas Selecionadas",
                f"Deseja excluir as {len(indices)} linhas selecionadas desta ficha?",
                parent=self.root,
            ):
                return
        linhas = tarefa["linhas_planilha"]
        ultimo_idx = indices[-1]
        for idx in indices:
            if 0 <= idx < len(linhas):
                del linhas[idx]
        prox_idx = min(ultimo_idx, len(linhas) - 1) if linhas else None
        self.total_pares_alinhados = alinhar_ensaios_866_889_804(self.tarefas)
        self.atualizar_tabela(manter_linha_idx=prox_idx)

    def _recalcular_padrao_inline(self):
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None:
            return
        registros_base = tarefa.get("registros") or []
        if not registros_base:
            regs = []
            for item in tarefa["linhas_planilha"]:
                try:
                    ini_m = parse_km_para_metros(item["estaca_ini"])
                    fim_m = parse_km_para_metros(item["estaca_fim"])
                except ValueError:
                    continue
                regs.append({
                    "placa": item.get("placa", ""),
                    "km_ini_m": ini_m,
                    "km_fim_m": fim_m,
                    "sentido": item.get("pista", "LESTE"),
                    "faixa": normalizar_faixa(item.get("faixa"), "1"),
                    "espessura": item.get("espessura"),
                })
            registros_base = regs

        if not registros_base:
            messagebox.showinfo("Recalcular Padrão", "Adicione pelo menos uma linha antes de recalcular.", parent=self.root)
            return
        if not messagebox.askyesno(
            "Recalcular Padrão",
            "Deseja recalcular as linhas e estacas de ensaio automaticamente para este projeto?\nAlterações manuais nas estacas desta ficha serão substituídas.",
            parent=self.root,
        ):
            return
        proj_atual = self.cmb_cab_proj.get() or tarefa["projeto_tipo"]
        tarefa["projeto_tipo"] = proj_atual
        tarefa["codigo_projeto"] = proj_atual
        tarefa["linhas_planilha"] = gerar_subtrechos(registros_base, projeto_tipo=proj_atual)
        self.recalcular_alinhamentos()

    def _limpar_estacas_ficha_atual_inline(self):
        tarefa = self._obter_tarefa_ativa()
        if tarefa is None or not tarefa["linhas_planilha"]:
            return
        if not messagebox.askyesno("Confirmar", "Deseja limpar todas as Estacas de Ensaio desta ficha?", parent=self.root):
            return
        for item in tarefa["linhas_planilha"]:
            item["estaca_ensaio"] = ""
            item["estaca_ensaio_orig"] = ""
            item["trava_ensaio"] = True
            item["alinhado_com_866"] = False
        self.recalcular_alinhamentos()

    def _aplicar_estado_modelo_ui(self, caminho: str, nome_exibicao: str = ""):
        """Atualiza o cartão lateral e os indicadores da planilha modelo."""
        self.caminho_modelo = caminho
        self.nome_modelo_exib = nome_exibicao or (os.path.basename(caminho) if caminho else "")

        if caminho:
            curto = self.nome_modelo_exib if len(self.nome_modelo_exib) <= 25 else self.nome_modelo_exib[:22] + "…"
            self.lbl_modelo.config(text=curto, fg=TEMA["texto"])
            self.badge_modelo.config(text="✓ Salvo", bg=TEMA["verde_bg"], fg=TEMA["verde_fg"])
            self.btn_selecionar_modelo.config(text="Trocar")
            if not self.btn_esquecer_modelo.winfo_ismapped():
                self.btn_esquecer_modelo.pack(side="left", padx=(6, 0))
        else:
            self.lbl_modelo.config(text="Nenhum modelo selecionado", fg=TEMA["texto_sec"])
            self.badge_modelo.config(text="Pendente", bg=TEMA["ambar_bg"], fg=TEMA["ambar_fg"])
            self.btn_selecionar_modelo.config(text="Selecionar")
            if self.btn_esquecer_modelo.winfo_ismapped():
                self.btn_esquecer_modelo.pack_forget()

        self._renderizar_tiles_arquivos()
        self._atualizar_prontidao()

    def _carregar_modelo_salvo(self):
        caminho, nome_exib = carregar_modelo_config()
        if caminho and os.path.isfile(caminho):
            self._aplicar_estado_modelo_ui(caminho, nome_exib)
        else:
            self._aplicar_estado_modelo_ui("")

    def selecionar_modelo(self):
        caminho = filedialog.askopenfilename(title="Selecione a planilha Excel modelo", filetypes=[("Planilhas Excel", "*.xlsx")])
        if caminho:
            salvar_modelo_config(caminho)
            self._aplicar_estado_modelo_ui(caminho, os.path.basename(caminho))

    def esquecer_modelo(self):
        if not self.caminho_modelo:
            return
        if messagebox.askyesno(
            "Esquecer Planilha Modelo",
            "Deseja remover a planilha modelo salva?\nNa próxima vez será necessário selecioná-la novamente.",
        ):
            limpar_modelo_config()
            self._aplicar_estado_modelo_ui("")

    def abrir_ultima_pasta_saida(self):
        if not self.ultima_pasta_saida or not os.path.isdir(self.ultima_pasta_saida):
            messagebox.showinfo("Pasta de Saída", "Nenhuma pasta de exportação foi utilizada nesta sessão ainda.")
            return
        try:
            if hasattr(os, "startfile"):
                os.startfile(self.ultima_pasta_saida)
            else:
                subprocess.Popen(["xdg-open", self.ultima_pasta_saida])
        except Exception as e:
            messagebox.showwarning("Aviso", f"Não foi possível abrir a pasta:\n{e}")

    def recalcular_alinhamentos(self):
        self.total_pares_alinhados = alinhar_ensaios_866_889_804(self.tarefas)
        self.atualizar_tabela()

    def adicionar_documentos(self):
        caminhos = filedialog.askopenfilenames(
            title="Selecione os documentos de produção",
            filetypes=[
                ("Suportados", "*.xlsx *.xls *.docx *.pdf"),
                ("Excel", "*.xlsx *.xls"),
                ("Word", "*.docx"),
                ("PDF", "*.pdf"),
            ],
        )
        if not caminhos:
            return

        chaves_existentes = {
            (t.get("origem_arquivo") or t["doc"], t.get("projeto_tipo"))
            for t in self.tarefas
        }
        erros_leitura = []
        arquivos_separados = []
        primeiro_idx_novo = None

        for c in caminhos:
            try:
                fichas_extraidas = extrair_fichas_documento(c)
                eh_multi = len(fichas_extraidas) > 1
                projetos_deste_arq = []

                for ficha in fichas_extraidas:
                    proj = ficha["codigo_projeto"]
                    proj_tipo = MAPA_NOMES_PROJ.get(proj, "818 GAP")
                    chave_dup = (c, proj_tipo)
                    if chave_dup in chaves_existentes:
                        continue
                    chaves_existentes.add(chave_dup)

                    data_p = ficha["data_producao"]
                    esp = ficha["espessura_global"]
                    equipe = ficha["equipe"]
                    registros = ficha["registros"]
                    cod_curto = RE_NON_DIGIT.sub("", proj_tipo) or proj_tipo
                    nome_exib = f"{os.path.basename(c)} [{cod_curto}]" if eh_multi else os.path.basename(c)

                    if primeiro_idx_novo is None:
                        primeiro_idx_novo = len(self.tarefas)

                    self.tarefas.append({
                        "doc": c,
                        "origem_arquivo": c,
                        "nome_exib": nome_exib,
                        "saida": gerar_nome_arquivo_saida(c, proj_tipo, equipe),
                        "data_producao": data_p,
                        "codigo_projeto": proj_tipo,
                        "projeto_tipo": proj_tipo,
                        "equipe": equipe,
                        "espessura_global": esp,
                        "registros": registros,
                        "linhas_planilha": gerar_subtrechos(registros, projeto_tipo=proj_tipo),
                        "alinhados_count": 0,
                        "conferido": False,
                    })
                    projetos_deste_arq.append(proj_tipo)

                if eh_multi and len(projetos_deste_arq) > 1:
                    arquivos_separados.append(
                        f"• {os.path.basename(c)} → {len(projetos_deste_arq)} fichas ({', '.join(projetos_deste_arq)})"
                    )
            except Exception as e:
                erros_leitura.append(f"• {os.path.basename(c)}: {e}")

        self.recalcular_alinhamentos()
        if erros_leitura:
            messagebox.showwarning("Aviso", "Erro ao ler alguns arquivos:\n\n" + "\n".join(erros_leitura))
        if arquivos_separados:
            messagebox.showinfo(
                "Projetos Separados por Ficha",
                "Mais de um projeto foi identificado no mesmo arquivo e separado automaticamente em fichas individuais:\n\n"
                + "\n".join(arquivos_separados),
            )
        if primeiro_idx_novo is not None and 0 <= primeiro_idx_novo < len(self.tarefas):
            self._selecionar_ficha_por_indice(primeiro_idx_novo, focar_editor=(len(caminhos) == 1))

    def abrir_conferencia_evento(self, event):
        item_id = self.tree.identify_row(event.y)
        if item_id:
            self._abrir_conferencia_indice(self.tree.index(item_id))

    def abrir_conferencia_selecionado(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Aviso", "Selecione uma ficha na tabela para revisar ou editar.")
            return
        self._abrir_conferencia_indice(self.tree.index(sel[0]))

    def remover_estacas_selecionadas(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning(
                "Nenhuma Ficha Selecionada",
                "Selecione uma ou mais fichas na tabela para remover as estacas de ensaio.\n\n"
                "Dica: segure Ctrl ou Shift (ou pressione Ctrl+A) para selecionar várias fichas de uma vez.",
            )
            return

        indices = [self.tree.index(item) for item in sel]
        nomes = [_nome_exibicao_tarefa(self.tarefas[i]) for i in indices]
        lista_nomes = "\n".join(f"• {n}" for n in nomes[:6])
        if len(nomes) > 6:
            lista_nomes += f"\n... e mais {len(nomes) - 6} ficha(s)"

        if not messagebox.askyesno(
            "Remover Estacas de Ensaio em Lote",
            f"Deseja remover todas as Estacas de Ensaio das {len(indices)} ficha(s) selecionada(s)?\n\n{lista_nomes}",
        ):
            return

        for idx in indices:
            for linha in self.tarefas[idx]["linhas_planilha"]:
                linha["estaca_ensaio"] = ""
                linha["estaca_ensaio_orig"] = ""
                linha["trava_ensaio"] = True
                linha["alinhado_com_866"] = False

        self.recalcular_alinhamentos()

        children = self.tree.get_children()
        itens_manter = [children[i] for i in indices if 0 <= i < len(children)]
        if itens_manter:
            self.tree.selection_set(itens_manter)

    def remover_documento(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Aviso", "Selecione uma ou mais fichas na tabela para remover.")
            return
        for idx in sorted((self.tree.index(item) for item in sel), reverse=True):
            del self.tarefas[idx]
        self.recalcular_alinhamentos()

    def limpar_documentos(self):
        if not self.tarefas:
            return
        if messagebox.askyesno("Limpar Lista", "Deseja remover todas as fichas carregadas?"):
            self.tarefas.clear()
            self.recalcular_alinhamentos()

    def _atualizar_prontidao(self):
        qtd = len(self.tarefas)
        total_ensaios = sum(len(t["linhas_planilha"]) for t in self.tarefas)

        if not self.caminho_modelo and qtd == 0:
            self.lbl_prontidao.config(text="Selecione o modelo (.xlsx) e carregue ou crie suas fichas.", fg=TEMA["texto_sec"])
        elif not self.caminho_modelo:
            self.lbl_prontidao.config(text="⚠ Selecione o modelo (.xlsx) para exportar ou imprimir.", fg=TEMA["ambar_fg"])
        elif qtd == 0:
            self.lbl_prontidao.config(text="✓ Modelo salvo! Carregue arquivos ou crie uma ficha manual.", fg=TEMA["azul_fg"])
        else:
            self.lbl_prontidao.config(text=f"✓ Pronto: {qtd} ficha(s) • {total_ensaios} ensaio(s)", fg=TEMA["verde_fg"])

        st_modelo = "✓ Modelo pronto" if self.caminho_modelo else "⚠ Modelo pendente"
        st_alin = f"Alinhados: {self.total_pares_alinhados}" if self.total_pares_alinhados > 0 else "Alinhamento: inativo"
        cor_st = TEMA["verde_fg"] if (self.caminho_modelo and qtd > 0) else TEMA["texto_sec"]
        self.lbl_status_esq.config(
            text=f"{st_modelo}   •   Fichas: {qtd}   •   Ensaios: {total_ensaios}   •   {st_alin}",
            fg=cor_st,
        )

    def _atualizar_previa_ficha(self, idx, manter_linha_idx=None):
        """Popula o cabeçalho editável e a tabela de prévia da ficha selecionada."""
        self._atualizando_ui = True
        try:
            self.tree_previa.delete(*self.tree_previa.get_children())

            if idx is None or not (0 <= idx < len(self.tarefas)):
                self._indice_previa_atual = None
                self._ultimo_nome_auto_cab = ""
                self.lbl_previa_qtd.config(text="0 linha(s)", fg=TEMA["texto_suave"])

                self._definir_estado_editor_inline(True)
                for w in self._campos_cabecalho_inline:
                    if isinstance(w, ttk.Combobox):
                        w.set("")
                    else:
                        w.delete(0, tk.END)
                self._atualizar_botao_conferido_inline(None)
                self._definir_estado_editor_inline(False)
                self.lbl_empty_previa.config(
                    text="Selecione ou crie uma ficha ao lado para visualizar e editar aqui."
                )
                self.btn_empty_nova_linha.pack_forget()
                self.empty_previa_box.place(relx=0.5, rely=0.52, anchor="center")
                return

            self._indice_previa_atual = idx
            t = self.tarefas[idx]
            linhas = t["linhas_planilha"]
            cod_t = _obter_codigo_projeto(t)
            faixas_ord = _organizar_linhas_por_faixa_818_915(linhas, cod_t)
            multi_faixa_sep = cod_t in ("818", "915") and len(faixas_ord) > 1
            mapa_grupo_faixa = {fx: i_fx for i_fx, fx in enumerate(faixas_ord)}

            self._definir_estado_editor_inline(True)

            data_txt = t["data_producao"].strftime("%d/%m/%Y") if t.get("data_producao") else ""
            equipe_txt = t.get("equipe") or ""
            esp_padrao = t.get("espessura_global")
            esp_txt_hdr = str(esp_padrao) if esp_padrao not in (None, '"') else ""

            self.ent_cab_data.delete(0, tk.END)
            self.ent_cab_data.insert(0, data_txt)
            self.cmb_cab_proj.set(t.get("projeto_tipo", "818 GAP"))
            self.ent_cab_equipe.delete(0, tk.END)
            self.ent_cab_equipe.insert(0, equipe_txt)
            self.ent_cab_esp.delete(0, tk.END)
            self.ent_cab_esp.insert(0, esp_txt_hdr)
            self.ent_cab_saida.delete(0, tk.END)
            self.ent_cab_saida.insert(0, t.get("saida", ""))
            self._ultimo_nome_auto_cab = gerar_nome_arquivo_saida(t["doc"], t.get("projeto_tipo", "818 GAP"), equipe_txt)
            self._atualizar_botao_conferido_inline(t)

            alinhadas = sum(1 for item in linhas if item.get("alinhado_com_866"))
            extra_info = ""
            if multi_faixa_sep:
                lista_fx = ", ".join(faixas_ord[:4]) + ("…" if len(faixas_ord) > 4 else "")
                extra_info = f" • {len(faixas_ord)} faixas ({lista_fx}) → {len(faixas_ord)} fichas"
            elif alinhadas > 0:
                extra_info = f" • {alinhadas} alin. 866"
            cor_hdr_prev = TEMA["ciano_fg"] if multi_faixa_sep else (TEMA["verde_fg"] if alinhadas > 0 else TEMA["azul_fg"])
            self.lbl_previa_qtd.config(
                text=f"{_nome_exibicao_tarefa(t)} • {len(linhas)} linha(s){extra_info}",
                fg=cor_hdr_prev,
            )

            if not linhas:
                self.lbl_empty_previa.config(
                    text="Nenhuma linha lançada nesta ficha ainda."
                )
                if not self.btn_empty_nova_linha.winfo_ismapped():
                    self.btn_empty_nova_linha.pack()
                self.empty_previa_box.place(relx=0.5, rely=0.52, anchor="center")
                return

            self.empty_previa_box.place_forget()
            for i_l, item in enumerate(linhas):
                esp_val = item.get("espessura")
                if esp_val == '"':
                    esp_txt = '"'
                elif esp_val is None:
                    esp_txt = f"{esp_padrao:.1f}" if isinstance(esp_padrao, (int, float)) else "—"
                else:
                    esp_txt = f"{esp_val:.1f}" if isinstance(esp_val, (int, float)) else str(esp_val)

                fx_item = normalizar_faixa(item.get("faixa"), "1")
                eh_grupo_alt = multi_faixa_sep and (mapa_grupo_faixa.get(fx_item, 0) % 2 == 1)

                if item.get("alinhado_com_866"):
                    tag = ("alinhado",)
                    origem_txt = "✓ Alin. 866"
                elif item.get("trava_ensaio") or t.get("manual"):
                    tag = ("faixa_alt",) if eh_grupo_alt else ("manual",)
                    origem_txt = "Manual"
                elif eh_grupo_alt:
                    tag = ("faixa_alt_impar",) if (item.get("qntd", i_l + 1) % 2 == 0) else ("faixa_alt",)
                    origem_txt = "Auto"
                else:
                    tag = ("impar",) if (item.get("qntd", i_l + 1) % 2 == 0) else ()
                    origem_txt = "Auto"

                self.tree_previa.insert(
                    "",
                    "end",
                    values=(
                        item.get("qntd", i_l + 1),
                        item.get("placa", ""),
                        item.get("estaca_ini", ""),
                        item.get("estaca_fim", ""),
                        item.get("pista", ""),
                        normalizar_faixa(item.get("faixa"), "1"),
                        esp_txt,
                        item.get("estaca_ensaio", ""),
                        origem_txt,
                    ),
                    tags=tag,
                )

            if manter_linha_idx is not None:
                children_prev = self.tree_previa.get_children()
                alvo_ln = max(0, min(manter_linha_idx, len(linhas) - 1))
                if 0 <= alvo_ln < len(children_prev):
                    self.tree_previa.selection_set(children_prev[alvo_ln])
                    self.tree_previa.see(children_prev[alvo_ln])
        finally:
            self._atualizando_ui = False
            self._atualizar_barra_selecao_previa()

    def atualizar_tabela(self, manter_linha_idx=None):
        self._atualizando_ui = True
        try:
            sel_atual = self.tree.selection()
            idx_manter = self._indice_previa_atual
            if sel_atual and (idx_manter is None or idx_manter >= len(self.tarefas)):
                idx_manter = self.tree.index(sel_atual[0])

            self.tree.delete(*self.tree.get_children())
            total_ensaios = 0
            total_conferidas = 0

            for idx, t in enumerate(self.tarefas):
                linhas = t["linhas_planilha"]
                qtd = len(linhas)
                com_estaca = sum(1 for l in linhas if str(l.get("estaca_ensaio") or "").strip())
                total_ensaios += qtd
                if t["conferido"]:
                    total_conferidas += 1

                alinhados = t.get("alinhados_count", 0)
                cod_t = _obter_codigo_projeto(t)
                qtd_fx = len({normalizar_faixa(l.get("faixa"), "1") for l in linhas}) if cod_t in ("818", "915") else 1
                if qtd > 0 and com_estaca == 0:
                    ensaios_txt = f"{qtd} (s/ est)"
                elif alinhados > 0:
                    ensaios_txt = f"{qtd} ({alinhados} al)"
                elif qtd_fx > 1:
                    ensaios_txt = f"{qtd} ({qtd_fx} fx)"
                else:
                    ensaios_txt = str(qtd)

                status_txt = "✓ OK" if t["conferido"] else "● Revisar"
                tag = ("conferido",) if t["conferido"] else (("impar",) if idx % 2 == 1 else ("pendente",))

                self.tree.insert(
                    "",
                    "end",
                    values=(
                        idx + 1,
                        _nome_exibicao_tarefa(t),
                        t["projeto_tipo"],
                        ensaios_txt,
                        status_txt,
                    ),
                    tags=tag,
                )

            self.lbl_kpi_fichas.config(text=f"{len(self.tarefas)}  ({total_conferidas} rev.)")
            self.lbl_kpi_ensaios.config(text=f"{total_ensaios} ensaios")

            if self.total_pares_alinhados > 0:
                self.box_alinhamento.config(bg=TEMA["verde_bg"], highlightbackground=TEMA["verde_borda"])
                self.lbl_alin_titulo.config(bg=TEMA["verde_bg"], fg=TEMA["verde_fg"])
                self.lbl_kpi_alinhamento.config(
                    text=f"✓ {self.total_pares_alinhados} furo(s) alinhado(s)",
                    bg=TEMA["verde_bg"],
                    fg=TEMA["verde_fg"],
                )
            else:
                tem_866 = any(_obter_codigo_projeto(t) == "866" for t in self.tarefas)
                tem_sup = any(_obter_codigo_projeto(t) in ("889", "804") for t in self.tarefas)
                txt_alin = "Sem trechos próximos" if (tem_866 and tem_sup) else "Inativo (só 866 + 889/804)"
                self.box_alinhamento.config(bg=TEMA["campo"], highlightbackground=TEMA["borda"])
                self.lbl_alin_titulo.config(bg=TEMA["campo"], fg=TEMA["texto_suave"])
                self.lbl_kpi_alinhamento.config(text=txt_alin, bg=TEMA["campo"], fg=TEMA["texto_sec"])

            idx_sel_final = None
            if not self.tarefas:
                self.empty_state.place(relx=0.5, rely=0.52, anchor="center")
            else:
                self.empty_state.place_forget()
                idx_sel_final = 0 if idx_manter is None else max(0, min(idx_manter, len(self.tarefas) - 1))
                children = self.tree.get_children()
                if 0 <= idx_sel_final < len(children):
                    self.tree.selection_set(children[idx_sel_final])
                    self.tree.see(children[idx_sel_final])
        finally:
            self._atualizando_ui = False

        self._atualizar_previa_ficha(idx_sel_final, manter_linha_idx=manter_linha_idx)
        self._renderizar_tiles_arquivos()
        self._atualizar_prontidao()

    def _validar_pronto_para_gerar(self) -> bool:
        if not self._salvar_cabecalho_inline(silencioso=False):
            return False
        if not self.caminho_modelo or not os.path.isfile(self.caminho_modelo):
            caminho_rec, nome_rec = carregar_modelo_config()
            if caminho_rec and os.path.isfile(caminho_rec):
                self._aplicar_estado_modelo_ui(caminho_rec, nome_rec)
            else:
                self._aplicar_estado_modelo_ui("")
                messagebox.showerror("Modelo Necessário", "Selecione a planilha modelo Excel (.xlsx) antes de continuar.")
                return False
        if not self.tarefas:
            messagebox.showerror("Sem Documentos", "Carregue pelo menos uma ficha antes de continuar.")
            return False
        fichas_vazias = [_nome_exibicao_tarefa(t) for t in self.tarefas if not t.get("linhas_planilha")]
        if fichas_vazias:
            messagebox.showwarning(
                "Ficha Sem Linhas",
                "Adicione pelo menos 1 linha nas seguintes fichas antes de exportar ou imprimir:\n\n• "
                + "\n• ".join(fichas_vazias),
            )
            return False
        return True

    def abrir_dialogo_impressao_direta(self, escopo_inicial: str = None):
        """Abre a confirmação rápida de impressão direta (fichas inteiras ou linhas selecionadas na prévia)."""
        if not self._validar_pronto_para_gerar():
            return
        sel = self.tree.selection()
        indices_sel = [self.tree.index(item) for item in sel]

        tarefa_ativa = self._obter_tarefa_ativa()
        linhas_prev_sel = len(self.tree_previa.selection()) if tarefa_ativa else 0
        total_linhas_ativa = len(tarefa_ativa["linhas_planilha"]) if tarefa_ativa else 0
        nome_ficha_ativa = _nome_exibicao_tarefa(tarefa_ativa) if tarefa_ativa else ""

        if escopo_inicial == "linhas_previa" and linhas_prev_sel == 0:
            messagebox.showwarning(
                "Nenhuma Linha Selecionada",
                "Selecione uma ou mais linhas na tabela de prévia para imprimir partes específicas do lançamento.",
                parent=self.root,
            )
            return

        qtd_out_todas = len(_expandir_tarefas_por_faixa(self.tarefas))
        tarefas_sel = [self.tarefas[i] for i in indices_sel if 0 <= i < len(self.tarefas)]
        qtd_out_sel = len(_expandir_tarefas_por_faixa(tarefas_sel)) if tarefas_sel else 0
        tarefa_ln_parcial, _ = self._montar_tarefa_linhas_selecionadas_previa()
        qtd_out_ln = len(_expandir_tarefas_por_faixa([tarefa_ln_parcial])) if tarefa_ln_parcial else 0

        JanelaConfirmarImpressao(
            self.root,
            len(self.tarefas),
            indices_sel,
            self._iniciar_impressao_direta_async,
            linhas_previa_sel=linhas_prev_sel,
            total_linhas_ficha_ativa=total_linhas_ativa,
            nome_ficha_ativa=nome_ficha_ativa,
            escopo_inicial=escopo_inicial,
            total_fichas_saida_todas=qtd_out_todas,
            total_fichas_saida_sel=qtd_out_sel,
            total_fichas_saida_linhas=qtd_out_ln,
        )

    def _montar_tarefa_linhas_selecionadas_previa(self):
        """Retorna cópia da ficha ativa contendo apenas as linhas selecionadas na prévia (renumeradas 1..N)."""
        tarefa_ativa = self._obter_tarefa_ativa()
        if tarefa_ativa is None:
            return None, 0
        indices_ln = sorted(self.tree_previa.index(it) for it in self.tree_previa.selection())
        linhas_orig = tarefa_ativa["linhas_planilha"]
        linhas_filtradas = []
        for novo_q, idx_l in enumerate(indices_ln, start=1):
            if 0 <= idx_l < len(linhas_orig):
                copia_ln = dict(linhas_orig[idx_l])
                copia_ln["qntd"] = novo_q
                linhas_filtradas.append(copia_ln)
        if not linhas_filtradas:
            return None, 0
        tarefa_parcial = {
            **tarefa_ativa,
            "linhas_planilha": linhas_filtradas,
        }
        return tarefa_parcial, len(linhas_orig)

    def _iniciar_impressao_direta_async(self, escopo: str, impressora: str, copias: int):
        detalhe_resumo = ""
        if escopo == "linhas_previa":
            tarefa_parcial, total_orig = self._montar_tarefa_linhas_selecionadas_previa()
            if tarefa_parcial is None:
                messagebox.showwarning("Aviso", "Nenhuma linha selecionada na prévia para impressão.")
                return
            alvo_tarefas = [tarefa_parcial]
            qtd_ln = len(tarefa_parcial["linhas_planilha"])
            detalhe_resumo = f"{qtd_ln} de {total_orig} linha(s) ({_nome_exibicao_tarefa(tarefa_parcial)})"
        elif escopo == "selecionadas":
            sel = self.tree.selection()
            indices = [self.tree.index(item) for item in sel]
            alvo_tarefas = [self.tarefas[i] for i in indices if 0 <= i < len(self.tarefas)]
        else:
            alvo_tarefas = list(self.tarefas)

        if not alvo_tarefas:
            messagebox.showwarning("Aviso", "Nenhuma ficha selecionada para impressão.")
            return

        msg_prog = (
            f"Imprimindo {detalhe_resumo}..."
            if detalhe_resumo
            else f"Enviando {len(alvo_tarefas)} ficha(s) diretamente para a impressora..."
        )
        self.janela_progresso = criar_modal_progresso(
            self.root,
            "Imprimindo Direto...",
            msg_prog,
            largura=420,
        )

        caminho_modelo_snap = self.caminho_modelo
        tarefas_snap = _expandir_tarefas_por_faixa(alvo_tarefas)
        if not detalhe_resumo and len(tarefas_snap) > len(alvo_tarefas):
            detalhe_resumo = f"{len(tarefas_snap)} ficha(s) separada(s) por faixa"
        threading.Thread(
            target=self._executar_impressao_thread,
            args=(caminho_modelo_snap, tarefas_snap, impressora, copias, detalhe_resumo),
            daemon=True,
        ).start()

    def _executar_impressao_thread(
        self,
        caminho_modelo: str,
        tarefas_snap,
        impressora: str,
        copias: int,
        detalhe_resumo: str = "",
    ):
        sucessos, erros = 0, []
        temp_dir = tempfile.mkdtemp(prefix="extracao_cp_print_")

        try:
            with ExcelPdfConverterSession() as sessao:
                for idx_t, tarefa in enumerate(tarefas_snap):
                    try:
                        temp_xlsx = os.path.join(temp_dir, f"print_ficha_{idx_t}.xlsx")
                        _, nome_aba = salvar_planilha_final(
                            caminho_modelo,
                            temp_xlsx,
                            tarefa["data_producao"],
                            tarefa["codigo_projeto"],
                            tarefa["espessura_global"],
                            tarefa["linhas_planilha"],
                            projeto_tipo=tarefa["projeto_tipo"],
                            ajustar_area_impressao_preenchida=True,
                            equipe=tarefa.get("equipe", ""),
                        )
                        ok, detalhe_erro = sessao.imprimir(
                            temp_xlsx,
                            nome_aba,
                            copias=copias,
                            impressora=impressora,
                        )
                        if not ok:
                            raise RuntimeError(f"Falha ao enviar para impressora:\n{detalhe_erro[:400]}")
                        sucessos += 1
                    except Exception as e:
                        erros.append(f"• {os.path.basename(tarefa['doc'])}: {e}")
        finally:
            shutil.rmtree(temp_dir, ignore_errors=True)

        def _finalizar_print_ui():
            with suppress(Exception):
                self.janela_progresso.destroy()

            dest_imp = impressora or "Impressora Padrão"
            extra_ln = f"\n• Seleção impressa: {detalhe_resumo}" if detalhe_resumo else ""
            msg = (
                f"Impressão direta concluída!\n\n"
                f"• Fichas enviadas: {sucessos}{extra_ln}\n"
                f"• Cópias por ficha: {copias}\n"
                f"• Impressora: {dest_imp}"
            )
            if erros:
                msg += "\n\n• Erros:\n" + "\n".join(erros)
                messagebox.showwarning("Aviso na Impressão", msg)
            else:
                messagebox.showinfo("Impressão Enviada", msg)

        self.root.after(0, _finalizar_print_ui)

    def iniciar_processamento_async(self, gerar_pdf: bool):
        if not self._validar_pronto_para_gerar():
            return

        titulo_pasta = "Selecione a pasta de destino para os PDFs" if gerar_pdf else "Selecione a pasta de destino"
        pasta = filedialog.askdirectory(title=titulo_pasta)
        if not pasta:
            return
        self.ultima_pasta_saida = pasta

        self.janela_progresso = criar_modal_progresso(
            self.root,
            "Gerando PDF..." if gerar_pdf else "Gerando Planilhas...",
            "Exportando páginas preenchidas para PDF..." if gerar_pdf else "Gerando planilhas finais (.xlsx)...",
            largura=380,
        )

        caminho_modelo_snap = self.caminho_modelo
        tarefas_snap = _expandir_tarefas_por_faixa(self.tarefas)
        threading.Thread(
            target=self._executar_processamento_thread,
            args=(pasta, gerar_pdf, caminho_modelo_snap, tarefas_snap),
            daemon=True,
        ).start()

    def _executar_processamento_thread(self, pasta: str, gerar_pdf: bool, caminho_modelo: str, tarefas_snap):
        sucessos, erros = 0, []
        temp_dir = tempfile.mkdtemp(prefix="extracao_cp_pdf_") if gerar_pdf else None

        try:
            if gerar_pdf:
                with ExcelPdfConverterSession() as conversor:
                    for idx_t, tarefa in enumerate(tarefas_snap):
                        try:
                            temp_xlsx = os.path.join(temp_dir, f"temp_ficha_{idx_t}.xlsx")
                            _, nome_aba = salvar_planilha_final(
                                caminho_modelo,
                                temp_xlsx,
                                tarefa["data_producao"],
                                tarefa["codigo_projeto"],
                                tarefa["espessura_global"],
                                tarefa["linhas_planilha"],
                                projeto_tipo=tarefa["projeto_tipo"],
                                ajustar_area_impressao_preenchida=True,
                                equipe=tarefa.get("equipe", ""),
                            )
                            nome_pdf = os.path.splitext(tarefa["saida"])[0] + ".pdf"
                            ok, detalhe_erro = conversor.converter(temp_xlsx, nome_aba, os.path.join(pasta, nome_pdf))
                            if not ok:
                                raise RuntimeError(f"Falha ao converter para PDF:\n{detalhe_erro[:400]}")
                            sucessos += 1
                        except Exception as e:
                            erros.append(f"• {os.path.basename(tarefa['doc'])}: {e}")
            else:
                for tarefa in tarefas_snap:
                    try:
                        salvar_planilha_final(
                            caminho_modelo,
                            os.path.join(pasta, tarefa["saida"]),
                            tarefa["data_producao"],
                            tarefa["codigo_projeto"],
                            tarefa["espessura_global"],
                            tarefa["linhas_planilha"],
                            projeto_tipo=tarefa["projeto_tipo"],
                            ajustar_area_impressao_preenchida=False,
                            equipe=tarefa.get("equipe", ""),
                        )
                        sucessos += 1
                    except Exception as e:
                        erros.append(f"• {os.path.basename(tarefa['doc'])}: {e}")
        finally:
            if temp_dir:
                shutil.rmtree(temp_dir, ignore_errors=True)

        def _finalizar_ui():
            with suppress(Exception):
                self.janela_progresso.destroy()

            label_qtd = "PDFs gerados" if gerar_pdf else "Planilhas geradas"
            titulo_fim = "Exportação em PDF concluída!" if gerar_pdf else "Processamento concluído!"
            msg = f"{titulo_fim}\n\n• {label_qtd}: {sucessos}"
            if erros:
                msg += "\n• Erros:\n" + "\n".join(erros)
                messagebox.showwarning("Aviso", msg)
            else:
                messagebox.showinfo("Sucesso", msg)

        self.root.after(0, _finalizar_ui)


def iniciar(root, voltar_menu_callback=None):
    """Ponto de entrada integrado chamado pela Central Modular."""
    app = ExtracaoCPApp(root, voltar_menu_callback=voltar_menu_callback)
    root._modulo_ativo = app
    return app


def main():
    try:
        root = tk.Tk()
        iniciar(root)
        root.mainloop()
    except Exception:
        erro = traceback.format_exc()
        try:
            temp_root = tk.Tk()
            temp_root.withdraw()
            messagebox.showerror("Erro ao iniciar o programa", erro)
        except Exception:
            print(erro)


if __name__ == "__main__":
    main()
# === FIM DA PARTE 3 ===
