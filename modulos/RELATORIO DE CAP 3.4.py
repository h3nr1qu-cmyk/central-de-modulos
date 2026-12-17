from collections import OrderedDict
from concurrent.futures import ThreadPoolExecutor
from contextlib import suppress
import datetime
import io
from itertools import permutations
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
import threading
import tkinter as tk
import traceback
from tkinter import filedialog, messagebox, ttk

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.styles import Alignment, Font
from PIL import Image as PILImage, ImageOps, ImageTk

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except ImportError:
    DND_FILES = None
    TkinterDnD = None
    HAS_DND = False

try:
    import pypdf
    HAS_PYPDF = True
except ImportError:
    pypdf = None
    HAS_PYPDF = False

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    import fitz  # PyMuPDF (opcional para miniatura visual das páginas da NF)
except ImportError:
    fitz = None

try:
    import pypdfium2 as pdfium  # Alternativa opcional para miniatura visual das páginas da NF
except ImportError:
    pdfium = None


# ==============================================================================
# METADADOS PARA A CENTRAL MODULAR
# ==============================================================================

MODULO_INFO = {
    'nome': 'Relatório de Chegada de CAP',
    'descricao': 'Preenchimento automático da planilha de CAP com 6 registros fotográficos, auto-identificação visual offline, organização/rotação global de PDFs em A4 e geração de PDF completo.',
    'cor': '#1E3A8A',
    'icone': '🛢️',
    'ordem': 1,
}


# ==============================================================================
# CONFIGURAÇÕES GLOBAIS — RELATÓRIO DE CAP
# ==============================================================================

ABA_DESTINO_PADRAO = "RELATÓRIO DE CAP - FIXA GPT"
CAPA_PADRAO_NOME = "CAPA - ENSAIOS DE LIGANTES.pdf"
MAX_REFS_POR_QUADRO = 6

QUADROS_CONFIG = (
    {"key": "carreta",      "num": "1", "titulo": "CARRETA / PLACA",       "coords": (2, 8, 6, 17)},   # C9:F17
    {"key": "viscosidade",  "num": "2", "titulo": "VISCOSIDADE",           "coords": (7, 8, 11, 17)},  # H9:K17
    {"key": "amolecimento", "num": "3", "titulo": "PONTO DE AMOLECIMENTO", "coords": (2, 19, 6, 28)},  # C20:F28
    {"key": "penetracao",   "num": "4", "titulo": "PENETRAÇÃO",            "coords": (7, 19, 11, 28)}, # H20:K28
    {"key": "elasticidade", "num": "5", "titulo": "RECUPERAÇÃO ELÁSTICA",  "coords": (2, 30, 6, 39)},  # C31:F39
    {"key": "fulgor",       "num": "6", "titulo": "PONTO DE FULGOR",       "coords": (7, 30, 11, 39)}, # H31:K39
)

QUADRO_KEYS = tuple(q["key"] for q in QUADROS_CONFIG)
EXTENSOES_IMAGEM = (".jpg", ".jpeg", ".png", ".bmp", ".webp")
TEXTO_SEM_FOTO = "SEM REGISTRO FOTOGRÁFICO"

PALAVRAS_CHAVE = {
    "carreta": ("carreta", "placa", "caminhao", "caminhão", "tkf", "3257"),
    "viscosidade": ("viscosidade", "visco", "dv2", "brookfield"),
    "amolecimento": ("amolecimento", "anel", "bola"),
    "penetracao": ("penetracao", "penetração", "solotest", "agulha"),
    "elasticidade": ("recuperacao", "recuperação", "elastica", "elástica", "elasticidade", "ductilidade", "ductilometro"),
    "fulgor": ("fulgor", "soloterm", "cleveland"),
}

THUMB_BASE_MAX = 720
PREVIEW_MIN_H_3X2 = 96    # Piso mínimo; expande automaticamente para preencher toda a tela
PREVIEW_MIN_H_2X3 = 210   # Modo 2x3 (espelho da planilha)
MAX_FOTO_EXPORT_PX = 1600
NF_PREVIEW_CACHE_MAX = 16

# Dimensões padrão A4 em pontos PDF (72 pontos por polegada: 210mm x 297mm)
A4_WIDTH_PT = 595.28
A4_HEIGHT_PT = 841.89

RE_DATA_FLEX = re.compile(r"(\d{2})[/\.\-](\d{2})[/\.\-](\d{2,4})")
RE_DND_FILES = re.compile(r"\{([^}]+)\}|([^\s]+)")
RE_NF_PDF = re.compile(
    r"(?:Nota\s*Fiscal|N\.?\s*F\.?(?:\s*\-?\s*e)?|N[º°o\.]\s*(?:da\s*)?NF|DANFE)\s*(?:n[º°o\.]*)?\s*[:\-]?\s*0*([0-9][0-9\.\-\/]*)",
    re.I,
)
RE_CERT_PDF = re.compile(
    r"(?:Certificado(?:\s*de\s*Ensaio|\s*de\s*An[áa]lise|\s*de\s*Qualidade)?|Cert\.?|Boletim(?:\s*de\s*An[áa]lise|\s*de\s*Ensaio)?|Relat[óo]rio(?:\s*de\s*Ensaio|\s*de\s*An[áa]lise)?|Laudo(?:\s*de\s*Ensaio)?)"
    r"(?:[\s_]*(?:n[º°o\.]*|n[úu]mero|de\s*ensaio|de\s*an[áa]lise|de\s*qualidade))*[\s:;\-\.]*([A-Z0-9]*\d[A-Z0-9\-\.\/]*)",
    re.I,
)
RE_CERT_FALLBACK = re.compile(
    r"\b(\d{1,5}[\-\.]\d{2,6}/\d{2,4}|\d{2,7}/\d{2,4}|\d{2,4}[\-\.]\d{3,7})\b"
)
RE_DATAS_ENSAIO_PDF = (
    re.compile(r"(?:Data(?:\s*do|\s*de)?\s*Ensaio|Ensaio\s*em|Realizado\s*em)\s*[:\-]?\s*(\d{2}[/\.\-]\d{2}[/\.\-]\d{2,4})", re.I),
    re.compile(r"(?:Data(?:\s*de)?\s*(?:Emiss[ãa]o|Recebimento|Coleta|Sa[íi]da)?)\s*[:\-]?\s*(\d{2}[/\.\-]\d{2}[/\.\-]\d{2,4})", re.I),
    re.compile(r"\b(\d{2}[/\.\-]\d{2}[/\.\-]\d{2,4})\b"),
)
RE_SEPARADOR_DATA = re.compile(r"[\.\-]")
RE_NON_ALNUM = re.compile(r"[^0-9A-Za-z]")
RE_NON_DIGIT = re.compile(r"\D")

PREFIXOS_NORMA_IGNORAR = ("DNIT", "NBR", "ASTM", "DNER", "CAP", "AB")

# Paleta Dark Moderna
UI_COLORS = {
    "bg": "#0E1525",
    "sidebar_bg": "#131C2E",
    "sidebar_active": "#1E2D4A",
    "sidebar_hover": "#1A253B",
    "surface": "#161F31",
    "surface_alt": "#1B253A",
    "surface_elev": "#212D45",
    "input_bg": "#101827",
    "drop_bg": "#111A2B",
    "border": "#26334D",
    "border_subtle": "#1F2B42",
    "border_strong": "#364769",
    "text": "#F1F5F9",
    "text_muted": "#94A3B8",
    "text_hint": "#64748B",
    "primary": "#2563EB",
    "primary_hover": "#1D4ED8",
    "primary_soft": "#172A4D",
    "primary_text": "#60A5FA",
    "excel": "#16803C",
    "excel_hover": "#15803D",
    "pdf_btn": "#2563EB",
    "pdf_btn_hover": "#1D4ED8",
    "pdf_icon": "#DC2626",
    "excel_icon": "#16A34A",
    "ok_bg": "#123426",
    "ok_fg": "#4ADE80",
    "ok_border": "#22C55E",
    "warn_bg": "#3A2811",
    "warn_fg": "#FBBF24",
    "warn_hover": "#4B3314",
    "danger_bg": "#3A171C",
    "danger_fg": "#F87171",
    "danger_hover": "#531E26",
    "info_bg": "#162A4C",
    "info_fg": "#60A5FA",
    "pending_bg": "#232F46",
    "pending_fg": "#94A3B8",
    "btn_sec_bg": "#212D45",
    "btn_sec_hover": "#2B3A57",
    "drop_highlight": "#3B82F6",
}


# ==============================================================================
# PERSISTÊNCIA DE CONFIGURAÇÕES (PLANILHA, CAPA, LAYOUT E PADRÕES VISUAIS)
# ==============================================================================

def _obter_caminho_config() -> str:
    """Retorna o caminho do JSON de configuração persistente do módulo."""
    base_dir = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base_dir, "RelatorioCAP", "config.json")


def _ler_config_salva() -> dict:
    """Lê as configurações salvas em disco (planilha, capa, layout e referências visuais)."""
    caminho = _obter_caminho_config()
    if not os.path.isfile(caminho):
        return {}
    with suppress(Exception):
        with open(caminho, "r", encoding="utf-8") as f:
            dados = json.load(f)
            if isinstance(dados, dict):
                return dados
    return {}


def _gravar_config_salva(dados: dict):
    """Salva as configurações persistentes em disco de forma segura."""
    caminho = _obter_caminho_config()
    with suppress(Exception):
        os.makedirs(os.path.dirname(caminho), exist_ok=True)
        with open(caminho, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, indent=2)


# ==============================================================================
# AUTO-IDENTIFICAÇÃO VISUAL OFFLINE DAS 6 FOTOS (SOMENTE PILLOW)
# ==============================================================================

def _normalizar_vetor(valores):
    norma = math.sqrt(sum(v * v for v in valores))
    if norma <= 1e-9:
        return [0.0 for _ in valores]
    return [v / norma for v in valores]


def _similaridade_cosseno(v1, v2) -> float:
    if not v1 or not v2 or len(v1) != len(v2):
        return 0.0
    return sum(a * b for a, b in zip(v1, v2))


def _extrair_assinatura_visual(caminho: str):
    """
    Extrai assinatura visual compacta (histogramas HSV superior/inferior, grade espacial RGB 4x4,
    bordas e métricas calibradas para os 6 ensaios) ignorando a região de bússola/mapa no canto inferior esquerdo.
    """
    with PILImage.open(caminho) as raw_img:
        img = ImageOps.exif_transpose(raw_img).convert("RGB")
        orig_w, orig_h = img.size
        img_small = img.resize((64, 64), PILImage.Resampling.BILINEAR)

    hsv_pixels = list(img_small.convert("HSV").getdata())
    rgb_pixels = list(img_small.getdata())
    gray_pixels = list(img_small.convert("L").getdata())

    hist_top = [0.0] * 20
    hist_bot = [0.0] * 20

    n_valid = n_top = n_bot = n_center = n_ntm = n_dbc = n_lbc = 0
    vivid_yellow = vivid_yellow_mid_low = brass_warm = 0
    blue_top = blue_mid = blue_bot = 0
    red_vivid = red_bot = 0
    white_center = neutral_top_mid = 0
    dark_total = dark_top = dark_bot_center = light_bot_center = 0

    for idx_px, (h, s, v) in enumerate(hsv_pixels):
        y, x = divmod(idx_px, 64)
        if x < 14 and y >= 48:
            continue

        n_valid += 1
        if y < 32:
            n_top += 1
            target_hist = hist_top
        else:
            n_bot += 1
            target_hist = hist_bot

        h_bin = min(11, (h * 12) // 256)
        s_bin = min(3, s // 64)
        v_bin = min(3, v // 64)
        peso_hue = (s / 255.0) * (0.35 + 0.65 * (v / 255.0))
        target_hist[h_bin] += peso_hue * 2.2
        target_hist[12 + s_bin] += 0.6
        target_hist[16 + v_bin] += 0.6

        if 32 <= h <= 50 and s >= 115 and v >= 145:
            vivid_yellow += 1
            if y >= 28:
                vivid_yellow_mid_low += 1

        if 20 <= h <= 42 and 40 <= s <= 150 and 70 <= v <= 205:
            brass_warm += 1

        if 135 <= h <= 178 and s >= 75 and v >= 55:
            if y < 18:
                blue_top += 1
            elif y >= 34:
                blue_bot += 1
            else:
                blue_mid += 1

        if (h <= 14 or h >= 242) and s >= 95 and v >= 95:
            red_vivid += 1
            if y >= 42:
                red_bot += 1

        if 10 <= x <= 54 and 8 <= y <= 46:
            n_center += 1
            if s <= 40 and v >= 178:
                white_center += 1

        if 12 <= x <= 52 and 4 <= y <= 34:
            n_ntm += 1
            if s <= 42 and 90 <= v <= 195:
                neutral_top_mid += 1

        if v <= 72:
            dark_total += 1
            if y < 32:
                dark_top += 1

        if 20 <= x <= 44 and 44 <= y <= 60:
            n_dbc += 1
            if v <= 65:
                dark_bot_center += 1

        if 16 <= x <= 48 and 40 <= y <= 62:
            n_lbc += 1
            if s <= 85 and v >= 145:
                light_bot_center += 1

    grid_rgb = []
    step = 13
    for gy in range(4):
        y0 = 6 + gy * step
        y1 = min(64, y0 + step)
        for gx in range(4):
            x0 = 6 + gx * step
            x1 = min(64, x0 + step)
            sr = sg = sb = cnt = 0
            for yy in range(y0, y1):
                row_off = yy * 64
                for xx in range(x0, x1):
                    r, g, b = rgb_pixels[row_off + xx]
                    sr += r
                    sg += g
                    sb += b
                    cnt += 1
            inv = 1.0 / (cnt * 255.0) if cnt else 0.0
            grid_rgb.extend((sr * inv, sg * inv, sb * inv))

    edge_upper_sum = 0.0
    edge_upper_cnt = 0
    horiz_screw_sum = 0.0
    horiz_screw_cnt = 0

    for y in range(2, 31):
        row_off = y * 64
        next_off = (y + 1) * 64
        for x in range(4, 60):
            g0 = gray_pixels[row_off + x]
            dx = abs(gray_pixels[row_off + x + 1] - g0)
            dy = abs(gray_pixels[next_off + x] - g0)
            edge_upper_sum += (dx + dy)
            edge_upper_cnt += 1
            if 8 <= y <= 24:
                horiz_screw_sum += dy
                horiz_screw_cnt += 1

    n_valid = max(1, n_valid)
    n_top = max(1, n_top)
    n_bot = max(1, n_bot)
    n_center = max(1, n_center)
    n_ntm = max(1, n_ntm)
    n_dbc = max(1, n_dbc)
    n_lbc = max(1, n_lbc)

    vec_hist = _normalizar_vetor(hist_top) + _normalizar_vetor(hist_bot)
    vec_grid = _normalizar_vetor(grid_rgb)
    vec_final = _normalizar_vetor([v * 1.2 for v in vec_hist] + [v * 0.9 for v in vec_grid])
    vec_compacto = [round(v, 4) for v in vec_final]

    edge_upper = min(1.0, (edge_upper_sum / max(1, edge_upper_cnt)) / 55.0)
    horiz_screw = min(1.0, (horiz_screw_sum / max(1, horiz_screw_cnt)) / 32.0)

    metricas = {
        "aspect": (orig_w / orig_h) if orig_h else 1.0,
        "vivid_yellow": vivid_yellow / n_valid,
        "vivid_yellow_mid_low": vivid_yellow_mid_low / n_valid,
        "brass_warm": brass_warm / n_valid,
        "blue_top": blue_top / n_top,
        "blue_mid": blue_mid / n_valid,
        "blue_bot": blue_bot / n_bot,
        "blue_all": (blue_top + blue_mid + blue_bot) / n_valid,
        "red_vivid": red_vivid / n_valid,
        "red_bot": red_bot / n_bot,
        "white_center": white_center / n_center,
        "neutral_top_mid": neutral_top_mid / n_ntm,
        "dark_total": dark_total / n_valid,
        "dark_top": dark_top / n_top,
        "dark_bot_center": dark_bot_center / n_dbc,
        "light_bot_center": light_bot_center / n_lbc,
        "edge_upper": edge_upper,
        "horiz_screw": horiz_screw,
    }
    return {"vec": vec_compacto, "metricas": metricas}


def _pontuar_nativo_foto(metricas: dict) -> dict:
    """Calcula a pontuação heurística pré-calibrada para cada um dos 6 quadros do relatório de CAP."""
    m = metricas
    vy = m["vivid_yellow"]
    vy_ml = m["vivid_yellow_mid_low"]
    brass = m["brass_warm"]
    bt = m["blue_top"]
    bm = m["blue_mid"]
    bb = m["blue_bot"]
    ball = m["blue_all"]
    red = m["red_vivid"]
    red_bot = m["red_bot"]
    wc = m["white_center"]
    ntm = m["neutral_top_mid"]
    dark = m["dark_total"]
    dark_top = m["dark_top"]
    dbc = m["dark_bot_center"]
    lbc = m["light_bot_center"]
    edge_u = m["edge_upper"]
    horiz_u = m["horiz_screw"]
    paisagem = 1.0 if m["aspect"] > 1.12 else 0.0

    s_fulgor = (
        min(1.0, vy * 24.0) * 5.2
        + min(1.0, vy_ml * 28.0) * 2.4
        + min(1.0, dark * 1.8) * 1.4
        - min(1.0, bb * 8.0) * 2.0
        - min(1.0, wc * 2.0) * 1.8
    )

    s_visco = (
        min(1.0, wc * 2.0) * 5.2
        + min(1.0, bt * 14.0) * 2.2
        - min(1.0, bb * 6.5) * 2.6
        - min(1.0, vy * 20.0) * 2.5
        - min(1.0, brass * 2.8) * 1.6
    )

    s_penetracao = (
        min(1.0, bb * 8.0) * 5.2
        + min(1.0, ntm * 1.5) * 2.0
        + min(1.0, dbc * 2.5) * 1.2
        - min(1.0, wc * 2.2) * 1.8
        - min(1.0, vy * 20.0) * 2.2
        - min(1.0, red_bot * 10.0) * 2.2
    )

    s_elasticidade = (
        min(1.0, brass * 2.6) * 5.2
        + horiz_u * 1.8
        - min(1.0, vy * 22.0) * 2.8
        - min(1.0, ball * 10.0) * 2.2
        - min(1.0, red_bot * 10.0) * 2.2
        - min(1.0, wc * 2.0) * 1.5
    )

    s_amolecimento = (
        edge_u * 2.3
        + min(1.0, dark_top * 2.0) * 1.8
        + min(1.0, lbc * 2.4) * 1.7
        + paisagem * 0.5
        - min(1.0, vy * 22.0) * 2.5
        - min(1.0, bb * 8.0) * 2.2
        - min(1.0, wc * 2.2) * 1.8
        - min(1.0, brass * 2.6) * 1.6
        - min(1.0, red_bot * 10.0) * 2.5
    )

    s_carreta = (
        1.1
        + min(1.0, red_bot * 12.0) * 3.8
        + min(1.0, red * 8.0) * 1.4
        + min(1.0, bm * 28.0) * 1.6
        + paisagem * 0.9
        - min(1.0, vy * 22.0) * 2.5
        - min(1.0, wc * 2.2) * 1.8
        - min(1.0, bb * 8.0) * 1.6
        - min(1.0, brass * 2.6) * 1.4
    )

    return {
        "carreta": s_carreta,
        "viscosidade": s_visco,
        "amolecimento": s_amolecimento,
        "penetracao": s_penetracao,
        "elasticidade": s_elasticidade,
        "fulgor": s_fulgor,
    }


def _classificar_lote_fotos_inteligente(arquivos, referencias_visuais: dict, chaves_disponiveis=None):
    """
    Distribui um lote de fotos nos quadros de CAP combinando:
      1. Palavras-chave explícitas no nome do arquivo (prioridade máxima)
      2. Similaridade visual com referências memorizadas do laboratório (100% offline)
      3. Classificador visual nativo calibrado para os 6 equipamentos
      4. Alocação global ótima (permutação que maximiza a soma de pontuações)
    """
    keys_alvo = list(chaves_disponiveis or QUADRO_KEYS)
    if not arquivos or not keys_alvo:
        return {}, 0

    alocados = {}
    pendentes = []

    for arq in arquivos:
        nome_base = os.path.basename(arq).lower()
        chave_match = next(
            (
                key
                for key in keys_alvo
                if key not in alocados and any(t in nome_base for t in PALAVRAS_CHAVE.get(key, ()))
            ),
            None,
        )
        if chave_match:
            alocados[chave_match] = arq
        else:
            pendentes.append(arq)

    chaves_livres = [k for k in keys_alvo if k not in alocados]
    if not pendentes or not chaves_livres:
        return alocados, 0

    pendentes = pendentes[: len(chaves_livres)]
    n_fotos = len(pendentes)
    n_slots = len(chaves_livres)

    matriz_scores = []
    identificadas_visual = 0

    for arq in pendentes:
        sig = None
        with suppress(Exception):
            sig = _extrair_assinatura_visual(arq)

        scores_foto = {}
        if sig is not None:
            identificadas_visual += 1
            nativos = _pontuar_nativo_foto(sig["metricas"])
            vec = sig["vec"]
            for key in chaves_livres:
                score = nativos.get(key, 0.0)
                refs = referencias_visuais.get(key) or []
                if refs:
                    melhor_sim = max(_similaridade_cosseno(vec, r) for r in refs)
                    score += melhor_sim * 8.5
                scores_foto[key] = score
        else:
            for key in chaves_livres:
                scores_foto[key] = 0.0
        matriz_scores.append(scores_foto)

    melhor_total = -1e9
    melhor_atribuicao = None

    if n_fotos <= n_slots:
        for perm_slots in permutations(chaves_livres, n_fotos):
            total = sum(matriz_scores[i][perm_slots[i]] for i in range(n_fotos))
            if total > melhor_total:
                melhor_total = total
                melhor_atribuicao = perm_slots

        if melhor_atribuicao is not None:
            for i, key in enumerate(melhor_atribuicao):
                alocados[key] = pendentes[i]

    return alocados, identificadas_visual


# ==============================================================================
# UTILITÁRIOS DE INTERFACE (DARK MODE) E CONVERSÃO PARA PDF
# ==============================================================================

class _Tooltip:
    """Tooltip leve exibido ao passar o mouse sobre botões."""

    def __init__(self, widget, texto: str, delay_ms: int = 420):
        self.widget = widget
        self.texto = texto
        self.delay_ms = delay_ms
        self._after_id = None
        self._tip_win = None
        widget.bind("<Enter>", self._agendar, add="+")
        widget.bind("<Leave>", self._esconder, add="+")
        widget.bind("<ButtonPress>", self._esconder, add="+")
        widget.bind("<Destroy>", self._esconder, add="+")

    def _agendar(self, _event=None):
        self._cancelar()
        with suppress(tk.TclError):
            self._after_id = self.widget.after(self.delay_ms, self._mostrar)

    def _cancelar(self):
        if self._after_id is not None:
            with suppress(tk.TclError):
                self.widget.after_cancel(self._after_id)
            self._after_id = None

    def _mostrar(self):
        self._after_id = None
        if self._tip_win is not None or not self.widget.winfo_exists():
            return
        with suppress(tk.TclError):
            x = self.widget.winfo_rootx() + 10
            y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
            win = tk.Toplevel(self.widget)
            win.wm_overrideredirect(True)
            win.wm_geometry(f"+{x}+{y}")
            tk.Label(
                win,
                text=self.texto,
                bg="#090E1A",
                fg="#F8FAFC",
                font=("Segoe UI", 8),
                padx=9,
                pady=5,
                highlightbackground=UI_COLORS["border_strong"],
                highlightthickness=1,
            ).pack()
            self._tip_win = win

    def _esconder(self, _event=None):
        self._cancelar()
        if self._tip_win is not None:
            with suppress(tk.TclError):
                self._tip_win.destroy()
            self._tip_win = None


def registrar_drop_arquivos(widget, callback):
    """Registra suporte drag-and-drop de arquivos externos de forma segura."""
    if HAS_DND and hasattr(widget, "drop_target_register"):
        with suppress(Exception):
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", callback)


def _extrair_caminhos_dnd(raw_data: str):
    """Converte string de evento DnD em lista de caminhos existentes."""
    caminhos = RE_DND_FILES.findall((raw_data or "").strip())
    return [(g1 or g2) for g1, g2 in caminhos if os.path.isfile(g1 or g2)]


def _criar_botao(
    parent,
    text: str,
    command,
    bg: str = UI_COLORS["btn_sec_bg"],
    fg: str = UI_COLORS["text"],
    hover_bg: str = UI_COLORS["btn_sec_hover"],
    font=("Segoe UI", 9, "bold"),
    padx: int = 12,
    pady: int = 5,
    width: int = 0,
    border: bool = False,
    border_color: str = UI_COLORS["border_strong"],
    tooltip: str = "",
):
    """Cria um botão estilizado dark com efeito hover suave e tooltip opcional."""
    kwargs = {
        "text": text,
        "command": command,
        "bg": bg,
        "fg": fg,
        "activebackground": hover_bg,
        "activeforeground": fg,
        "font": font,
        "padx": padx,
        "pady": pady,
        "cursor": "hand2",
        "relief": "flat",
        "bd": 0,
        "highlightthickness": 1 if border else 0,
        "highlightbackground": border_color if border else bg,
        "highlightcolor": border_color if border else bg,
    }
    if width:
        kwargs["width"] = width
    btn = tk.Button(parent, **kwargs)
    btn._base_bg = bg
    btn._hover_bg = hover_bg
    btn.bind("<Enter>", lambda _e, b=btn: b.configure(bg=b._hover_bg))
    btn.bind("<Leave>", lambda _e, b=btn: b.configure(bg=b._base_bg))
    if tooltip:
        _Tooltip(btn, tooltip)
    return btn


def _desenhar_icone_documento(parent, tipo: str, bg: str) -> tk.Canvas:
    """Desenha um ícone compacto e nítido de documento Excel (.xlsx) ou PDF."""
    c = tk.Canvas(parent, width=34, height=38, bg=bg, highlightthickness=0, bd=0, cursor="hand2")
    c.create_polygon(
        5, 3,
        22, 3,
        29, 10,
        29, 35,
        5, 35,
        fill="#E2E8F0",
        outline="#94A3B8",
        width=1,
    )
    c.create_polygon(
        22, 3,
        22, 10,
        29, 10,
        fill="#CBD5E1",
        outline="#94A3B8",
        width=1,
    )

    if tipo == "excel":
        for y_ln in (14, 19, 24, 29):
            c.create_line(16, y_ln, 26, y_ln, fill="#94A3B8", width=1)
        c.create_rectangle(2, 13, 17, 28, fill=UI_COLORS["excel_icon"], outline="#15803D", width=1)
        c.create_text(9, 20, text="X", fill="#FFFFFF", font=("Segoe UI", 9, "bold"))
    else:
        c.create_line(9, 12, 19, 12, fill="#94A3B8", width=1)
        c.create_line(9, 16, 25, 16, fill="#94A3B8", width=1)
        c.create_rectangle(2, 20, 32, 32, fill=UI_COLORS["pdf_icon"], outline="#B91C1C", width=1)
        c.create_text(17, 26, text="PDF", fill="#FFFFFF", font=("Segoe UI", 7, "bold"))

    return c


def criar_modal_progresso(parent, titulo: str, mensagem: str, largura: int = 390) -> tk.Toplevel:
    """Cria uma janela modal de progresso dark centralizada."""
    modal = tk.Toplevel(parent)
    modal.title(titulo)
    altura = 132
    modal.resizable(False, False)
    modal.configure(bg=UI_COLORS["surface"])
    modal.transient(parent)
    modal.grab_set()

    with suppress(Exception):
        parent.update_idletasks()
        px = parent.winfo_rootx() + (parent.winfo_width() - largura) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - altura) // 2
        modal.geometry(f"{largura}x{altura}+{max(0, px)}+{max(0, py)}")

    body = tk.Frame(
        modal,
        bg=UI_COLORS["surface"],
        highlightbackground=UI_COLORS["border_strong"],
        highlightthickness=1,
        padx=22,
        pady=18,
    )
    body.pack(fill="both", expand=True)

    tk.Label(
        body,
        text=mensagem,
        bg=UI_COLORS["surface"],
        fg=UI_COLORS["text"],
        font=("Segoe UI", 9, "bold"),
    ).pack(pady=(0, 10))

    prog_bar = ttk.Progressbar(body, mode="indeterminate", length=largura - 60, style="Dark.Horizontal.TProgressbar")
    prog_bar.pack(pady=(0, 8))
    prog_bar.start(10)

    tk.Label(
        body,
        text="Isso pode levar alguns segundos dependendo do tamanho das fotos e PDFs.",
        bg=UI_COLORS["surface"],
        fg=UI_COLORS["text_muted"],
        font=("Segoe UI", 8),
    ).pack()

    return modal


def _preparar_foto_para_excel(args):
    """Processa uma foto (EXIF, rotação, redimensionamento e JPEG otimizado) em worker."""
    idx, key, img_path, rot_foto, coords, temp_dir = args
    temp_jpg = os.path.join(temp_dir, f"quadro_{idx}_{key}.jpg")
    with PILImage.open(img_path) as pil_img:
        img_proc = ImageOps.exif_transpose(pil_img)
        if rot_foto:
            img_proc = img_proc.rotate(-rot_foto, expand=True)
        if max(img_proc.size) > MAX_FOTO_EXPORT_PX:
            img_proc.thumbnail((MAX_FOTO_EXPORT_PX, MAX_FOTO_EXPORT_PX), PILImage.Resampling.LANCZOS)
        img_proc.convert("RGB").save(temp_jpg, format="JPEG", quality=88, optimize=True)
    return temp_jpg, coords


class ExcelPdfConverterSession:
    """Gerencia uma única instância do Excel COM (ou fallback LibreOffice) para conversões em lote ou únicas."""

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

    def __exit__(self, exc_type, exc_val, exc_tb):
        if self.excel is not None:
            with suppress(Exception):
                self.excel.Quit()
        if self.com_inicializado:
            with suppress(Exception):
                import pythoncom
                pythoncom.CoUninitialize()


def converter_aba_xlsx_para_pdf(caminho_xlsx: str, aba_nome: str, caminho_pdf: str):
    with ExcelPdfConverterSession() as conv:
        return conv.converter(caminho_xlsx, aba_nome, caminho_pdf)


# ==============================================================================
# INTERFACE: RELATÓRIO DE CAP (DARK DASHBOARD AJUSTADO À TELA)
# ==============================================================================

class RelatorioCAPApp:
    def __init__(self, root, voltar_menu_callback=None):
        self.root = root
        self.voltar_menu_callback = voltar_menu_callback
        self.root.title("Relatório de Chegada de CAP — Central de Ferramentas")
        self.root.configure(bg=UI_COLORS["bg"])
        self._configurar_geometria_inicial()

        self.planilha_path = tk.StringVar()
        self.aba_destino = ABA_DESTINO_PADRAO
        self.data_ensaio = tk.StringVar()
        self.nota_fiscal = tk.StringVar()
        self.certificado = tk.StringVar()

        self.nf_pdf_path = tk.StringVar()
        self.capa_pdf_path = tk.StringVar()
        self.resultados_pdf_path = tk.StringVar()

        self.paginas_nf = []
        self.nf_preview_photo = None
        self.nf_pil_original = None
        self.nf_preview_cache = OrderedDict()
        self.nf_render_state = None
        self.nf_zoom_fator = 1.0
        self.nf_drag_idx = None
        self._nf_resize_after_id = None
        self._nf_empty_size = None
        self._status_after_id = None
        self._thumb_resize_after_id = None
        self._tab1_vbar_visivel = False
        self._tab1_last_win_size = None

        self._aba_atual = 0
        self._abas_frames = []
        self._sidebar_nav = []
        self._carregando_config = False
        self.layout_fotos = "3x2"
        self._layout_btns = {}

        self.imagens_selecionadas = {q["key"]: None for q in QUADROS_CONFIG}
        self.rotacoes_fotos = {q["key"]: 0 for q in QUADROS_CONFIG}
        self.referencias_visuais = {q["key"]: [] for q in QUADROS_CONFIG}
        self.thumbnails_base = {}
        self.thumbnails = {}
        self._thumb_render_sizes = {}
        self.preview_boxes = {}
        self.preview_labels = {}
        self.filename_labels = {}
        self.card_frames = {}
        self.card_status_badges = {}
        self.file_tiles = {}
        self.drag_source_key = None
        self._drag_hover_key = None
        self._ultimo_caminho_planilha = ""
        self._ultimos_caminhos_pdf = {"NF": "", "Capa": "", "Ensaios": ""}

        self._criar_interface()
        self._vincular_traces_status()
        self._carregar_configuracoes_salvas()
        self._aplicar_layout_fotos(self.layout_fotos, salvar_config=False)
        self._atualizar_botao_padrao_visual()
        self._atualizar_resumo_status()
        self._selecionar_aba(0)

    def _configurar_geometria_inicial(self):
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        largura = min(1380, max(1000, sw - 24))
        altura = min(880, max(640, sh - 64))
        pos_x = max(0, (sw - largura) // 2)
        pos_y = max(0, (sh - altura) // 2 - 14)
        self.root.geometry(f"{largura}x{altura}+{pos_x}+{pos_y}")
        self.root.minsize(980, 620)
        if os.name == "nt":
            with suppress(Exception):
                self.root.state("zoomed")

    def _carregar_configuracoes_salvas(self):
        """Restaura automaticamente os caminhos fixos (Planilha e Capa), layout e padrões visuais salvos."""
        self._carregando_config = True
        try:
            cfg = _ler_config_salva()

            layout_salvo = str(cfg.get("layout_fotos", "3x2")).strip()
            if layout_salvo in ("3x2", "2x3"):
                self.layout_fotos = layout_salvo

            refs_salvas = cfg.get("referencias_visuais")
            if isinstance(refs_salvas, dict):
                for key in QUADRO_KEYS:
                    lista = refs_salvas.get(key)
                    if isinstance(lista, list):
                        self.referencias_visuais[key] = [
                            [float(x) for x in vec]
                            for vec in lista
                            if isinstance(vec, list) and len(vec) >= 40
                        ][-MAX_REFS_POR_QUADRO:]

            plan_salva = str(cfg.get("planilha_path", "")).strip()
            if plan_salva and os.path.isfile(plan_salva):
                self._carregar_planilha_por_caminho(plan_salva, silencioso=True, salvar_config=False)

            if "capa_pdf_path" in cfg:
                capa_salva = str(cfg.get("capa_pdf_path", "")).strip()
                if capa_salva and os.path.isfile(capa_salva):
                    self._carregar_capa_por_caminho(capa_salva, salvar_config=False)
            elif os.path.isfile(CAPA_PADRAO_NOME):
                self._carregar_capa_por_caminho(os.path.abspath(CAPA_PADRAO_NOME), salvar_config=False)
        finally:
            self._carregando_config = False

    def _salvar_configuracoes(self):
        """Persiste os caminhos fixos (Planilha e Capa), layout e referências visuais em disco."""
        if self._carregando_config:
            return
        plan = self.planilha_path.get().strip()
        capa = self.capa_pdf_path.get().strip()
        dados = {
            "planilha_path": os.path.abspath(plan) if (plan and os.path.isfile(plan)) else "",
            "capa_pdf_path": os.path.abspath(capa) if (capa and os.path.isfile(capa)) else "",
            "layout_fotos": self.layout_fotos,
            "referencias_visuais": {
                key: self.referencias_visuais.get(key, [])[-MAX_REFS_POR_QUADRO:]
                for key in QUADRO_KEYS
            },
        }
        _gravar_config_salva(dados)

    def _atualizar_botao_padrao_visual(self):
        """Atualiza o visual do botão de memorização de padrões das fotos."""
        if not hasattr(self, "btn_memorizar_padrao"):
            return
        quadros_com_ref = sum(1 for k in QUADRO_KEYS if self.referencias_visuais.get(k))
        if quadros_com_ref > 0:
            self.btn_memorizar_padrao._base_bg = UI_COLORS["ok_bg"]
            self.btn_memorizar_padrao._hover_bg = "#194835"
            self.btn_memorizar_padrao.configure(
                text=f"★ Padrão ({quadros_com_ref}/6)",
                bg=UI_COLORS["ok_bg"],
                fg=UI_COLORS["ok_fg"],
                activebackground="#194835",
                activeforeground=UI_COLORS["ok_fg"],
            )
        else:
            self.btn_memorizar_padrao._base_bg = UI_COLORS["primary_soft"]
            self.btn_memorizar_padrao._hover_bg = "#1E3A6D"
            self.btn_memorizar_padrao.configure(
                text="★ Memorizar",
                bg=UI_COLORS["primary_soft"],
                fg=UI_COLORS["primary_text"],
                activebackground="#1E3A6D",
                activeforeground=UI_COLORS["primary_text"],
            )

    def memorizar_padrao_fotos_atuais(self):
        """Salva a assinatura visual das fotos atualmente posicionadas para refinar a auto-identificação offline."""
        carregadas = [
            (key, path)
            for key, path in self.imagens_selecionadas.items()
            if path and os.path.isfile(path)
        ]
        if not carregadas:
            messagebox.showinfo(
                "Memorizar Padrão",
                "Carregue e posicione pelo menos uma foto nos quadros corretos antes de memorizar o padrão visual.",
            )
            return

        adicionadas = 0
        for key, path in carregadas:
            with suppress(Exception):
                sig = _extrair_assinatura_visual(path)
                vec = sig["vec"]
                lista = self.referencias_visuais.setdefault(key, [])
                if not any(_similaridade_cosseno(vec, existente) > 0.992 for existente in lista):
                    lista.append(vec)
                    if len(lista) > MAX_REFS_POR_QUADRO:
                        del lista[:-MAX_REFS_POR_QUADRO]
                    adicionadas += 1

        self._salvar_configuracoes()
        self._atualizar_botao_padrao_visual()

        if adicionadas > 0:
            messagebox.showinfo(
                "Padrão Memorizado",
                f"{adicionadas} referência(s) visual(is) salva(s) com sucesso!\n\n"
                "Nas próximas vezes que você carregar fotos em lote, o programa usará esses exemplos do seu laboratório para identificá-las automaticamente.",
            )
        else:
            messagebox.showinfo(
                "Padrão já Memorizado",
                "As fotos atuais já correspondem aos padrões visuais salvos neste computador.",
            )

    def _resetar_padroes_visuais(self, _event=None):
        """Limpa os padrões visuais memorizados (botão direito sobre '★ Padrão')."""
        total_refs = sum(len(v) for v in self.referencias_visuais.values())
        if total_refs == 0:
            return
        if messagebox.askyesno(
            "Limpar Padrões Visuais",
            f"Deseja apagar as {total_refs} referências visuais memorizadas?\n\n(A auto-identificação nativa dos 6 equipamentos continuará funcionando.)",
        ):
            self.referencias_visuais = {k: [] for k in QUADRO_KEYS}
            self._salvar_configuracoes()
            self._atualizar_botao_padrao_visual()

    def auto_organizar_fotos_carregadas(self):
        """Reclassifica automaticamente todas as fotos que já estão nos quadros."""
        atuais = [
            (key, path, self.rotacoes_fotos.get(key, 0))
            for key, path in self.imagens_selecionadas.items()
            if path and os.path.isfile(path)
        ]
        if len(atuais) < 2:
            messagebox.showinfo(
                "Auto-Organizar",
                "Carregue pelo menos 2 fotos para usar a auto-organização automática.",
            )
            return

        rot_por_caminho = {path: rot for _k, path, rot in atuais}
        caminhos = [path for _k, path, _r in atuais]
        alocados, _ = _classificar_lote_fotos_inteligente(caminhos, self.referencias_visuais)

        for key in QUADRO_KEYS:
            if key in alocados:
                arq = alocados[key]
                self.definir_foto(key, arq, rotacao=rot_por_caminho.get(arq, 0))
            else:
                self.limpar_foto(key)

    def _voltar_menu_limpo(self):
        """Limpa bindings e callbacks pendentes antes de retornar ao menu da Central Modular."""
        for seq in ("<MouseWheel>", "<Control-Key-1>", "<Control-Key-2>"):
            with suppress(Exception):
                self.root.unbind_all(seq)
        for attr in ("_nf_resize_after_id", "_status_after_id", "_thumb_resize_after_id"):
            after_id = getattr(self, attr, None)
            if after_id is not None:
                with suppress(Exception):
                    self.root.after_cancel(after_id)
                setattr(self, attr, None)
        if self.voltar_menu_callback:
            self.voltar_menu_callback()

    def _configurar_estilos(self):
        style = ttk.Style()
        style.theme_use("clam")

        style.configure(
            "Dark.Vertical.TScrollbar",
            troughcolor=UI_COLORS["bg"],
            background="#2B3A57",
            darkcolor="#2B3A57",
            lightcolor="#2B3A57",
            bordercolor=UI_COLORS["bg"],
            arrowcolor="#94A3B8",
            gripcount=0,
        )
        style.map(
            "Dark.Vertical.TScrollbar",
            background=[("active", "#3B4F75"), ("pressed", "#475E8A")],
        )
        style.configure(
            "Dark.Horizontal.TScrollbar",
            troughcolor=UI_COLORS["bg"],
            background="#2B3A57",
            darkcolor="#2B3A57",
            lightcolor="#2B3A57",
            bordercolor=UI_COLORS["bg"],
            arrowcolor="#94A3B8",
            gripcount=0,
        )
        style.map(
            "Dark.Horizontal.TScrollbar",
            background=[("active", "#3B4F75"), ("pressed", "#475E8A")],
        )

        style.configure(
            "Dark.Horizontal.TProgressbar",
            troughcolor=UI_COLORS["input_bg"],
            background=UI_COLORS["primary"],
            bordercolor=UI_COLORS["border"],
            lightcolor=UI_COLORS["primary"],
            darkcolor=UI_COLORS["primary"],
        )

        style.configure(
            "NFList.Treeview",
            font=("Segoe UI", 9),
            rowheight=30,
            background=UI_COLORS["input_bg"],
            fieldbackground=UI_COLORS["input_bg"],
            foreground=UI_COLORS["text"],
            borderwidth=0,
        )
        style.configure(
            "NFList.Treeview.Heading",
            font=("Segoe UI", 9, "bold"),
            background=UI_COLORS["surface_alt"],
            foreground=UI_COLORS["text_muted"],
            relief="flat",
            padding=(6, 5),
        )
        style.map(
            "NFList.Treeview",
            background=[("selected", "#1E3A8A")],
            foreground=[("selected", "#FFFFFF")],
        )

    def _criar_painel_card(self, parent, titulo: str, subtitulo: str = "", right_widget_factory=None, pad_body=(8, 6)):
        """Cria um cartão dark limpo com cabeçalho interno compacto e borda sutil."""
        outer = tk.Frame(
            parent,
            bg=UI_COLORS["surface"],
            highlightbackground=UI_COLORS["border"],
            highlightthickness=1,
        )
        header = tk.Frame(outer, bg=UI_COLORS["surface"], padx=10, pady=5)
        header.pack(fill="x")

        left = tk.Frame(header, bg=UI_COLORS["surface"])
        left.pack(side="left", fill="x", expand=True)

        tk.Label(
            left,
            text=titulo,
            bg=UI_COLORS["surface"],
            fg=UI_COLORS["text"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        ).pack(side="left")

        if subtitulo:
            tk.Label(
                left,
                text=f"  •  {subtitulo}",
                bg=UI_COLORS["surface"],
                fg=UI_COLORS["text_hint"],
                font=("Segoe UI", 7),
                anchor="w",
            ).pack(side="left")

        if right_widget_factory is not None:
            right_widget_factory(header)

        tk.Frame(outer, bg=UI_COLORS["border_subtle"], height=1).pack(fill="x")

        body = tk.Frame(outer, bg=UI_COLORS["surface"], padx=pad_body[0], pady=pad_body[1])
        body.pack(fill="both", expand=True)
        return outer, body

    def _criar_sidebar(self, parent):
        """Cria a barra lateral esquerda escura compacta."""
        sidebar = tk.Frame(parent, bg=UI_COLORS["sidebar_bg"], width=158)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        tk.Frame(parent, bg=UI_COLORS["border"], width=1).pack(side="left", fill="y")

        brand = tk.Frame(sidebar, bg=UI_COLORS["sidebar_bg"], padx=12, pady=10)
        brand.pack(fill="x")

        tk.Label(
            brand,
            text="⚙",
            bg=UI_COLORS["primary_soft"],
            fg=UI_COLORS["primary_text"],
            font=("Segoe UI", 12, "bold"),
            width=3,
            pady=2,
        ).pack(side="left", padx=(0, 8))

        brand_txt = tk.Frame(brand, bg=UI_COLORS["sidebar_bg"])
        brand_txt.pack(side="left", fill="x")
        tk.Label(
            brand_txt,
            text="CAP",
            bg=UI_COLORS["sidebar_bg"],
            fg=UI_COLORS["text"],
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(anchor="w")
        tk.Label(
            brand_txt,
            text="Laboratório",
            bg=UI_COLORS["sidebar_bg"],
            fg=UI_COLORS["text_hint"],
            font=("Segoe UI", 7),
            anchor="w",
        ).pack(anchor="w")

        tk.Frame(sidebar, bg=UI_COLORS["border_subtle"], height=1).pack(fill="x", padx=10, pady=(0, 8))

        self._sidebar_nav = []
        nav_defs = (
            (0, "▦", "Relatório", "0/6"),
            (1, "▤", "PDFs", "0 pág."),
        )
        for aba_idx, icone, rotulo, badge_init in nav_defs:
            row = tk.Frame(sidebar, bg=UI_COLORS["sidebar_bg"], cursor="hand2")
            row.pack(fill="x", padx=6, pady=2)

            indicador = tk.Frame(row, bg=UI_COLORS["sidebar_bg"], width=3)
            indicador.pack(side="left", fill="y")

            inner = tk.Frame(row, bg=UI_COLORS["sidebar_bg"], padx=7, pady=7)
            inner.pack(side="left", fill="both", expand=True)

            ic_lbl = tk.Label(
                inner,
                text=icone,
                bg=UI_COLORS["sidebar_bg"],
                fg=UI_COLORS["text_muted"],
                font=("Segoe UI", 9),
                width=2,
            )
            ic_lbl.pack(side="left", padx=(0, 5))

            txt_lbl = tk.Label(
                inner,
                text=rotulo,
                bg=UI_COLORS["sidebar_bg"],
                fg=UI_COLORS["text_muted"],
                font=("Segoe UI", 8, "bold"),
                anchor="w",
            )
            txt_lbl.pack(side="left", fill="x", expand=True)

            bdg_lbl = tk.Label(
                inner,
                text=badge_init,
                bg=UI_COLORS["pending_bg"],
                fg=UI_COLORS["pending_fg"],
                font=("Segoe UI", 7, "bold"),
                padx=5,
                pady=1,
            )
            bdg_lbl.pack(side="right")

            info = {
                "idx": aba_idx,
                "row": row,
                "inner": inner,
                "ind": indicador,
                "icon": ic_lbl,
                "text": txt_lbl,
                "badge": bdg_lbl,
            }
            self._sidebar_nav.append(info)

            for w in (row, inner, ic_lbl, txt_lbl, bdg_lbl):
                w.bind("<Button-1>", lambda _e, i=aba_idx: self._selecionar_aba(i))
                w.bind("<Enter>", lambda _e, i=aba_idx: self._hover_sidebar_nav(i, True))
                w.bind("<Leave>", lambda _e, i=aba_idx: self._hover_sidebar_nav(i, False))

        tk.Frame(sidebar, bg=UI_COLORS["border_subtle"], height=1).pack(fill="x", padx=10, pady=10)

        tk.Label(
            sidebar,
            text="AÇÕES RÁPIDAS",
            bg=UI_COLORS["sidebar_bg"],
            fg=UI_COLORS["text_hint"],
            font=("Segoe UI", 7, "bold"),
            anchor="w",
        ).pack(fill="x", padx=14, pady=(0, 4))

        acoes = (
            ("↑", "Carregar 6 Fotos", self.carregar_lote_fotos, "Seleciona até 6 fotos e identifica automaticamente cada quadro"),
            ("⚡", "Auto-Organizar", self.auto_organizar_fotos_carregadas, "Reorganiza visualmente as fotos já carregadas"),
            ("★", "Memorizar Padrão", self.memorizar_padrao_fotos_atuais, "Salva o padrão visual das fotos atuais para uso futuro"),
            ("↻", "Reler Planilha", self._reler_cabecalho_manual, "Lê novamente os dados C3:C5 da planilha modelo"),
        )
        for icone, rotulo, cmd, dica in acoes:
            btn = _criar_botao(
                sidebar,
                text=f" {icone}  {rotulo}",
                command=cmd,
                bg=UI_COLORS["sidebar_bg"],
                fg=UI_COLORS["text_muted"],
                hover_bg=UI_COLORS["sidebar_hover"],
                font=("Segoe UI", 8, "bold"),
                padx=6,
                pady=6,
                tooltip=dica,
            )
            btn.configure(anchor="w")
            btn.pack(fill="x", padx=6, pady=1)

        if self.voltar_menu_callback:
            _criar_botao(
                sidebar,
                text="←  Menu Principal",
                command=self._voltar_menu_limpo,
                bg=UI_COLORS["surface_elev"],
                fg=UI_COLORS["text"],
                hover_bg=UI_COLORS["btn_sec_hover"],
                font=("Segoe UI", 8, "bold"),
                padx=8,
                pady=6,
                border=True,
                tooltip="Retornar ao menu da Central Modular",
            ).pack(side="bottom", fill="x", padx=8, pady=10)
        else:
            tk.Label(
                sidebar,
                text="Atalhos: Ctrl+1 / Ctrl+2",
                bg=UI_COLORS["sidebar_bg"],
                fg=UI_COLORS["text_hint"],
                font=("Segoe UI", 7),
                anchor="w",
            ).pack(side="bottom", fill="x", padx=12, pady=10)

    def _hover_sidebar_nav(self, idx: int, entrando: bool):
        if idx == self._aba_atual:
            return
        bg = UI_COLORS["sidebar_hover"] if entrando else UI_COLORS["sidebar_bg"]
        item = self._sidebar_nav[idx]
        for k in ("row", "inner", "icon", "text"):
            item[k].configure(bg=bg)

    def _selecionar_aba(self, idx: int):
        idx = max(0, min(len(self._abas_frames) - 1, idx))
        self._aba_atual = idx

        for i, frame in enumerate(self._abas_frames):
            if i == idx:
                frame.pack(fill="both", expand=True)
            else:
                frame.pack_forget()

        for item in self._sidebar_nav:
            ativo = item["idx"] == idx
            bg = UI_COLORS["sidebar_active"] if ativo else UI_COLORS["sidebar_bg"]
            fg = "#FFFFFF" if ativo else UI_COLORS["text_muted"]
            ic_fg = UI_COLORS["primary_text"] if ativo else UI_COLORS["text_muted"]
            for k in ("row", "inner", "icon", "text"):
                item[k].configure(bg=bg)
            item["text"].configure(fg=fg)
            item["icon"].configure(fg=ic_fg)
            item["ind"].configure(bg=UI_COLORS["primary"] if ativo else bg)

        if idx == 0:
            self.root.after_idle(self._atualizar_scroll_tab1)
            self._agendar_redimensionar_miniaturas()
        elif idx == 1:
            self.root.after_idle(self._ao_entrar_aba_pdf)

    def _ao_entrar_aba_pdf(self):
        """Garante renderização nítida da prévia do PDF assim que a Aba 2 fica visível."""
        if not hasattr(self, "canvas_nf_preview") or not self.canvas_nf_preview.winfo_exists():
            return
        if self.paginas_nf:
            if not self.tree_nf.selection():
                children = self.tree_nf.get_children()
                if children:
                    self.tree_nf.selection_set(children[0])
                    self.tree_nf.see(children[0])
            self.nf_render_state = None
            self.atualizar_preview_pagina_nf()
        else:
            self._nf_empty_size = None
            self._desenhar_estado_vazio_nf()

    def _criar_interface(self):
        self._configurar_estilos()

        shell = tk.Frame(self.root, bg=UI_COLORS["bg"])
        shell.pack(fill="both", expand=True)

        self._criar_sidebar(shell)

        workspace = tk.Frame(shell, bg=UI_COLORS["bg"])
        workspace.pack(side="left", fill="both", expand=True)

        # ----------------------------------------------------------------------
        # TOPBAR COMPACTA
        # ----------------------------------------------------------------------
        topbar = tk.Frame(workspace, bg=UI_COLORS["bg"], padx=12, pady=6)
        topbar.pack(side="top", fill="x")
        tk.Frame(workspace, bg=UI_COLORS["border_subtle"], height=1).pack(side="top", fill="x")

        title_left = tk.Frame(topbar, bg=UI_COLORS["bg"])
        title_left.pack(side="left", fill="x", expand=True)

        tk.Label(
            title_left,
            text="Relatório de Chegada de CAP — Central de Ferramentas",
            bg=UI_COLORS["bg"],
            fg=UI_COLORS["text"],
            font=("Segoe UI", 11, "bold"),
            anchor="w",
        ).pack(side="left")

        top_actions = tk.Frame(topbar, bg=UI_COLORS["bg"])
        top_actions.pack(side="right")

        _criar_botao(
            top_actions,
            text="↑  Carregar 6 Fotos",
            command=self.carregar_lote_fotos,
            bg=UI_COLORS["surface_elev"],
            fg=UI_COLORS["text"],
            hover_bg=UI_COLORS["btn_sec_hover"],
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
            border=True,
            tooltip="Seleciona até 6 imagens e identifica automaticamente o quadro de cada ensaio",
        ).pack(side="left", padx=(0, 6))

        _criar_botao(
            top_actions,
            text="▤  Organizar PDFs",
            command=lambda: self._selecionar_aba(1 if self._aba_atual == 0 else 0),
            bg=UI_COLORS["primary_soft"],
            fg=UI_COLORS["primary_text"],
            hover_bg="#1E3A6D",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
            border=True,
            border_color="#29487D",
            tooltip="Alterna entre Relatório/Fotos e Organizador de Páginas PDF",
        ).pack(side="left")

        # ----------------------------------------------------------------------
        # RODAPÉ FIXO COMPACTO
        # ----------------------------------------------------------------------
        footer = tk.Frame(workspace, bg=UI_COLORS["sidebar_bg"], padx=12, pady=6)
        footer.pack(side="bottom", fill="x")
        tk.Frame(workspace, bg=UI_COLORS["border"], height=1).pack(side="bottom", fill="x")

        status_col = tk.Frame(footer, bg=UI_COLORS["sidebar_bg"])
        status_col.pack(side="left", fill="x", expand=True)

        pills_row = tk.Frame(status_col, bg=UI_COLORS["sidebar_bg"])
        pills_row.pack(anchor="w")

        self.pill_planilha = tk.Label(
            pills_row,
            text="Planilha: Pendente",
            bg=UI_COLORS["warn_bg"],
            fg=UI_COLORS["warn_fg"],
            font=("Segoe UI", 8, "bold"),
            padx=7,
            pady=1,
        )
        self.pill_planilha.pack(side="left", padx=(0, 5))

        self.pill_fotos = tk.Label(
            pills_row,
            text="Fotos: 0/6",
            bg=UI_COLORS["pending_bg"],
            fg=UI_COLORS["pending_fg"],
            font=("Segoe UI", 8, "bold"),
            padx=7,
            pady=1,
        )
        self.pill_fotos.pack(side="left", padx=(0, 5))

        self.pill_nf = tk.Label(
            pills_row,
            text="PDFs: Opcional",
            bg=UI_COLORS["pending_bg"],
            fg=UI_COLORS["pending_fg"],
            font=("Segoe UI", 8, "bold"),
            padx=7,
            pady=1,
        )
        self.pill_nf.pack(side="left")

        self.lbl_nome_saida = tk.Label(
            status_col,
            text="",
            bg=UI_COLORS["sidebar_bg"],
            fg=UI_COLORS["text_muted"],
            font=("Segoe UI", 7),
            anchor="w",
        )
        self.lbl_nome_saida.pack(anchor="w", pady=(2, 0))

        actions_col = tk.Frame(footer, bg=UI_COLORS["sidebar_bg"])
        actions_col.pack(side="right")

        _criar_botao(
            actions_col,
            text="Limpar Tudo",
            command=self.limpar_tudo_novo_documento,
            bg=UI_COLORS["btn_sec_bg"],
            fg=UI_COLORS["text"],
            hover_bg=UI_COLORS["btn_sec_hover"],
            font=("Segoe UI", 8, "bold"),
            padx=12,
            pady=6,
            border=True,
            tooltip="Limpa fotos, NF, ensaios e cabeçalho (mantém Planilha, Capa e padrões visuais salvos)",
        ).pack(side="left", padx=(0, 6))

        _criar_botao(
            actions_col,
            text="Gerar Apenas Excel (.xlsx)",
            command=lambda: self.iniciar_processamento_async(salvar_pdf=False),
            bg=UI_COLORS["excel"],
            fg="#FFFFFF",
            hover_bg=UI_COLORS["excel_hover"],
            font=("Segoe UI", 8, "bold"),
            padx=13,
            pady=6,
            tooltip="Salva somente a planilha preenchida com cabeçalho e fotos",
        ).pack(side="left", padx=(0, 6))

        _criar_botao(
            actions_col,
            text="SALVAR PDF COMPLETO",
            command=lambda: self.iniciar_processamento_async(salvar_pdf=True),
            bg=UI_COLORS["pdf_btn"],
            fg="#FFFFFF",
            hover_bg=UI_COLORS["pdf_btn_hover"],
            font=("Segoe UI", 8, "bold"),
            padx=16,
            pady=6,
            tooltip="Gera o PDF completo unindo todos os PDFs organizados em A4 + planilha com fotos",
        ).pack(side="left")

        # ----------------------------------------------------------------------
        # CONTEÚDO CENTRAL (2 ABAS)
        # ----------------------------------------------------------------------
        stage_host = tk.Frame(workspace, bg=UI_COLORS["bg"])
        stage_host.pack(fill="both", expand=True)

        tab_principal_outer = tk.Frame(stage_host, bg=UI_COLORS["bg"])
        tab_nf_outer = tk.Frame(stage_host, bg=UI_COLORS["bg"], padx=10, pady=8)
        self._abas_frames = [tab_principal_outer, tab_nf_outer]

        self._construir_aba_1_relatorio_e_fotos(tab_principal_outer)
        self._construir_aba_2_organizar_pdf(tab_nf_outer)

        self.root.bind_all("<MouseWheel>", self._ao_rolar_mousewheel)
        self.root.bind_all("<Control-Key-1>", lambda _e: self._selecionar_aba(0))
        self.root.bind_all("<Control-Key-2>", lambda _e: self._selecionar_aba(1))

    # --------------------------------------------------------------------------
    # ABA 1: CARTÕES DE ARQUIVOS + CABEÇALHO + GRADE FOTOGRÁFICA (TUDO NA TELA)
    # --------------------------------------------------------------------------
    def _construir_aba_1_relatorio_e_fotos(self, tab_principal_outer):
        tab_principal_outer.rowconfigure(0, weight=1)
        tab_principal_outer.columnconfigure(0, weight=1)

        self._tab1_canvas = tk.Canvas(
            tab_principal_outer,
            bg=UI_COLORS["bg"],
            highlightthickness=0,
            bd=0,
        )
        self._tab1_canvas.grid(row=0, column=0, sticky="nsew")

        self._tab1_vbar = ttk.Scrollbar(
            tab_principal_outer,
            orient="vertical",
            command=self._tab1_canvas.yview,
            style="Dark.Vertical.TScrollbar",
        )
        self._tab1_vbar.grid(row=0, column=1, sticky="ns")
        self._tab1_vbar.grid_remove()
        self._tab1_canvas.configure(yscrollcommand=self._tab1_vbar.set)

        self._tab1_inner = tk.Frame(self._tab1_canvas, bg=UI_COLORS["bg"], padx=10, pady=6)
        self._tab1_window_id = self._tab1_canvas.create_window((0, 0), window=self._tab1_inner, anchor="nw")

        self._tab1_inner.bind("<Configure>", self._atualizar_scroll_tab1)
        self._tab1_canvas.bind("<Configure>", self._ao_redimensionar_tab1)

        # --- LINHA SUPERIOR COMPACTA: ARQUIVOS (ESQ) + DADOS DO CABEÇALHO (DIR) ---
        top_split = tk.Frame(self._tab1_inner, bg=UI_COLORS["bg"])
        top_split.pack(fill="x", pady=(0, 6))
        top_split.columnconfigure(0, weight=13)
        top_split.columnconfigure(1, weight=9)

        arquivos_card, arquivos_body = self._criar_painel_card(
            top_split,
            "ARQUIVOS DO RELATÓRIO",
            "Planilha e Capa salvas automaticamente • clique ou arraste" if HAS_DND else "Planilha e Capa salvas automaticamente",
            pad_body=(8, 6),
        )
        arquivos_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        tiles_row = tk.Frame(arquivos_body, bg=UI_COLORS["surface"])
        tiles_row.pack(fill="both", expand=True)
        for col in range(4):
            tiles_row.columnconfigure(col, weight=1, uniform="file_tile")

        self._criar_tile_arquivo(
            tiles_row,
            col=0,
            chave="planilha",
            titulo="Planilha Modelo",
            tipo_icone="excel",
            cmd=self.selecionar_planilha,
            badge_padrao="Obrigatório",
            extensoes=(".xlsx",),
            drop_callback=self._carregar_planilha_por_caminho,
            opcional=False,
            persistente=True,
        )
        self._criar_tile_arquivo(
            tiles_row,
            col=1,
            chave="capa",
            titulo="PDF de Capa",
            tipo_icone="pdf",
            cmd=self.selecionar_capa_pdf,
            badge_padrao="Opcional",
            extensoes=(".pdf",),
            drop_callback=self._carregar_capa_por_caminho,
            opcional=True,
            persistente=True,
        )
        self._criar_tile_arquivo(
            tiles_row,
            col=2,
            chave="nf",
            titulo="Nota Fiscal",
            tipo_icone="pdf",
            cmd=self.selecionar_nf_pdf,
            badge_padrao="Opcional",
            extensoes=(".pdf",),
            drop_callback=self._carregar_nf_por_caminho,
            opcional=True,
            persistente=False,
        )
        self._criar_tile_arquivo(
            tiles_row,
            col=3,
            chave="ensaios",
            titulo="PDF de Ensaios",
            tipo_icone="pdf",
            cmd=self.selecionar_resultados_pdf,
            badge_padrao="Auto-lê",
            extensoes=(".pdf",),
            drop_callback=self._carregar_resultados_por_caminho,
            opcional=True,
            persistente=False,
        )

        # --- Cartão Direito: DADOS DO CABEÇALHO ---
        def _btn_reler(header_frame):
            _criar_botao(
                header_frame,
                text="↻ Reler",
                command=self._reler_cabecalho_manual,
                bg=UI_COLORS["btn_sec_bg"],
                fg=UI_COLORS["text_muted"],
                hover_bg=UI_COLORS["btn_sec_hover"],
                font=("Segoe UI", 7, "bold"),
                padx=8,
                pady=1,
                tooltip="Lê novamente os campos C3, C4 e C5 da planilha modelo",
            ).pack(side="right")

        dados_card, dados_body = self._criar_painel_card(
            top_split,
            "DADOS DO CABEÇALHO",
            "células C3:C5",
            right_widget_factory=_btn_reler,
            pad_body=(8, 6),
        )
        dados_card.grid(row=0, column=1, sticky="nsew")
        dados_body.columnconfigure(0, weight=1)

        self._criar_campo_dark(dados_body, row=0, icone="📅", rotulo="Data do Ensaio:", var=self.data_ensaio, exemplo="26/11/2026")
        self._criar_campo_dark(dados_body, row=1, icone="📄", rotulo="Nota Fiscal (NF):", var=self.nota_fiscal, exemplo="12345")
        self._criar_campo_dark(dados_body, row=2, icone="☑", rotulo="Certificado:", var=self.certificado, exemplo="0123/2026")

        ordem_box = tk.Frame(
            dados_body,
            bg=UI_COLORS["input_bg"],
            highlightbackground=UI_COLORS["border_subtle"],
            highlightthickness=1,
            padx=8,
            pady=3,
        )
        ordem_box.grid(row=3, column=0, sticky="ew", pady=(5, 0))

        tk.Label(
            ordem_box,
            text="Ordem PDF:  NF → Capa → Ensaios → Planilha",
            bg=UI_COLORS["input_bg"],
            fg=UI_COLORS["primary_text"],
            font=("Segoe UI", 7, "bold"),
            anchor="w",
        ).pack(side="left", fill="x", expand=True)

        _criar_botao(
            ordem_box,
            text="Organizar →",
            command=lambda: self._selecionar_aba(1),
            bg=UI_COLORS["primary_soft"],
            fg=UI_COLORS["primary_text"],
            hover_bg="#1E3A6D",
            font=("Segoe UI", 7, "bold"),
            padx=8,
            pady=2,
            tooltip="Abre o organizador para reordenar, girar ou visualizar as páginas dos PDFs",
        ).pack(side="right", padx=(6, 0))

        # --- SEÇÃO INFERIOR: GRADE FOTOGRÁFICA RESPONSIVA (3x2 ou 2x3) ---
        def _controles_lote_fotos(header_frame):
            self.lbl_fotos_contador = tk.Label(
                header_frame,
                text="0 / 6",
                bg=UI_COLORS["pending_bg"],
                fg=UI_COLORS["pending_fg"],
                font=("Segoe UI", 8, "bold"),
                padx=7,
                pady=1,
            )
            self.lbl_fotos_contador.pack(side="right", padx=(6, 0))

            layout_wrap = tk.Frame(header_frame, bg=UI_COLORS["input_bg"], padx=2, pady=1)
            layout_wrap.pack(side="right", padx=(6, 0))

            self._layout_btns = {}
            for modo, rotulo, dica in (
                ("3x2", "3×2", "3 colunas × 2 linhas (todos os 6 quadros inteiros na tela)"),
                ("2x3", "2×3", "2 colunas × 3 linhas (quadros maiores na mesma disposição da planilha)"),
            ):
                b = _criar_botao(
                    layout_wrap,
                    text=rotulo,
                    command=lambda m=modo: self._aplicar_layout_fotos(m, salvar_config=True),
                    bg=UI_COLORS["surface_alt"],
                    fg=UI_COLORS["text_muted"],
                    hover_bg=UI_COLORS["btn_sec_hover"],
                    font=("Segoe UI", 7, "bold"),
                    padx=6,
                    pady=1,
                    tooltip=dica,
                )
                b.pack(side="left", padx=(0 if modo == "3x2" else 2, 0))
                self._layout_btns[modo] = b

            _criar_botao(
                header_frame,
                text="Limpar",
                command=self.limpar_todas_fotos,
                bg=UI_COLORS["danger_bg"],
                fg=UI_COLORS["danger_fg"],
                hover_bg=UI_COLORS["danger_hover"],
                font=("Segoe UI", 8, "bold"),
                padx=8,
                pady=2,
                tooltip="Remove todas as fotos carregadas sem alterar os arquivos ou cabeçalho",
            ).pack(side="right", padx=(5, 0))

            self.btn_memorizar_padrao = _criar_botao(
                header_frame,
                text="★ Memorizar",
                command=self.memorizar_padrao_fotos_atuais,
                bg=UI_COLORS["primary_soft"],
                fg=UI_COLORS["primary_text"],
                hover_bg="#1E3A6D",
                font=("Segoe UI", 8, "bold"),
                padx=8,
                pady=2,
                tooltip="Salva o padrão visual das fotos atuais para melhorar a auto-identificação (clique direito para limpar)",
            )
            self.btn_memorizar_padrao.pack(side="right", padx=(5, 0))
            self.btn_memorizar_padrao.bind("<Button-3>", self._resetar_padroes_visuais)

            _criar_botao(
                header_frame,
                text="⚡ Auto",
                command=self.auto_organizar_fotos_carregadas,
                bg=UI_COLORS["btn_sec_bg"],
                fg=UI_COLORS["text"],
                hover_bg=UI_COLORS["btn_sec_hover"],
                font=("Segoe UI", 8, "bold"),
                padx=8,
                pady=2,
                tooltip="Identifica visualmente as fotos já carregadas e posiciona cada uma no quadro correspondente",
            ).pack(side="right", padx=(5, 0))

            _criar_botao(
                header_frame,
                text="+ 6 Fotos",
                command=self.carregar_lote_fotos,
                bg=UI_COLORS["primary"],
                fg="#FFFFFF",
                hover_bg=UI_COLORS["primary_hover"],
                font=("Segoe UI", 8, "bold"),
                padx=10,
                pady=2,
                tooltip="Seleciona até 6 imagens e identifica automaticamente o quadro de cada ensaio",
            ).pack(side="right")

        fotos_card, fotos_body = self._criar_painel_card(
            self._tab1_inner,
            "REGISTROS FOTOGRÁFICOS",
            "duplo clique para trocar • arraste fotos entre os quadros",
            right_widget_factory=_controles_lote_fotos,
            pad_body=(6, 5),
        )
        fotos_card.pack(fill="both", expand=True)

        self.grid_frame = tk.Frame(fotos_body, bg=UI_COLORS["surface"])
        self.grid_frame.pack(fill="both", expand=True)
        self.grid_frame.bind("<Configure>", self._agendar_redimensionar_miniaturas)

        for quadro in QUADROS_CONFIG:
            key = quadro["key"]

            card = tk.Frame(
                self.grid_frame,
                bg=UI_COLORS["surface_alt"],
                highlightbackground=UI_COLORS["border"],
                highlightthickness=1,
                padx=7,
                pady=5,
            )
            self.card_frames[key] = card

            top_card = tk.Frame(card, bg=UI_COLORS["surface_alt"])
            top_card.pack(fill="x", pady=(0, 4))

            tk.Label(
                top_card,
                text=quadro["num"],
                bg=UI_COLORS["primary_soft"],
                fg=UI_COLORS["primary_text"],
                font=("Segoe UI", 8, "bold"),
                width=2,
            ).pack(side="left", padx=(0, 5))

            tk.Label(
                top_card,
                text=quadro["titulo"],
                bg=UI_COLORS["surface_alt"],
                fg=UI_COLORS["text"],
                font=("Segoe UI", 8, "bold"),
                anchor="w",
            ).pack(side="left", fill="x", expand=True)

            badge = tk.Label(
                top_card,
                text="Pendente",
                bg=UI_COLORS["pending_bg"],
                fg=UI_COLORS["pending_fg"],
                font=("Segoe UI", 7, "bold"),
                padx=6,
                pady=0,
            )
            badge.pack(side="right")
            self.card_status_badges[key] = badge

            # Área de prévia flexível (cresce para ocupar todo o espaço disponível na tela)
            preview_box = tk.Frame(
                card,
                bg=UI_COLORS["border"],
                height=PREVIEW_MIN_H_3X2,
                padx=1,
                pady=1,
            )
            preview_box.pack_propagate(False)
            preview_box.pack(fill="both", expand=True)
            self.preview_boxes[key] = preview_box

            preview = tk.Label(
                preview_box,
                text="🖼\nClique ou arraste para adicionar foto",
                bg=UI_COLORS["drop_bg"],
                fg=UI_COLORS["text_muted"],
                font=("Segoe UI", 8),
                cursor="hand2",
                justify="center",
            )
            preview.pack(fill="both", expand=True)
            self.preview_labels[key] = preview

            preview.bind("<Button-1>", lambda e, k=key: self._ao_clicar_preview(e, k))
            preview.bind("<B1-Motion>", self._ao_arrastar_interno_motion)
            preview.bind("<ButtonRelease-1>", self.soltar_arrasto_interno)
            preview.bind("<Double-Button-1>", lambda _e, k=key: self.selecionar_foto_individual(k))

            registrar_drop_arquivos(preview, lambda e, k=key: self.ao_soltar_arquivo_externo(e, k))
            registrar_drop_arquivos(card, lambda e, k=key: self.ao_soltar_arquivo_externo(e, k))

            lbl_name = tk.Label(
                card,
                text="Nenhum arquivo selecionado",
                bg=UI_COLORS["surface_alt"],
                fg=UI_COLORS["text_hint"],
                font=("Segoe UI", 7),
                anchor="w",
            )
            lbl_name.pack(fill="x", pady=(3, 3))
            self.filename_labels[key] = lbl_name

            # 3 botões ampliados (sem botão Alterar)
            btn_row = tk.Frame(card, bg=UI_COLORS["surface_alt"])
            btn_row.pack(fill="x")
            for b_col in range(3):
                btn_row.columnconfigure(b_col, weight=1, uniform="card_btn")

            _criar_botao(
                btn_row,
                text="↺  -90°",
                command=lambda k=key: self.rotacionar_foto(k, -90),
                bg=UI_COLORS["surface_elev"],
                fg=UI_COLORS["text"],
                hover_bg=UI_COLORS["btn_sec_hover"],
                font=("Segoe UI", 9, "bold"),
                padx=8,
                pady=4,
                border=True,
                tooltip="Girar foto -90° (anti-horário)",
            ).grid(row=0, column=0, sticky="ew", padx=(0, 4))

            _criar_botao(
                btn_row,
                text="↻  +90°",
                command=lambda k=key: self.rotacionar_foto(k, 90),
                bg=UI_COLORS["surface_elev"],
                fg=UI_COLORS["text"],
                hover_bg=UI_COLORS["btn_sec_hover"],
                font=("Segoe UI", 9, "bold"),
                padx=8,
                pady=4,
                border=True,
                tooltip="Girar foto +90° (horário)",
            ).grid(row=0, column=1, sticky="ew", padx=(0, 4))

            _criar_botao(
                btn_row,
                text="✕  Limpar",
                command=lambda k=key: self.limpar_foto(k),
                bg=UI_COLORS["danger_bg"],
                fg=UI_COLORS["danger_fg"],
                hover_bg=UI_COLORS["danger_hover"],
                font=("Segoe UI", 9, "bold"),
                padx=8,
                pady=4,
                border=True,
                border_color="#5C242C",
                tooltip="Remover foto deste quadro",
            ).grid(row=0, column=2, sticky="ew")

    def _criar_tile_arquivo(
        self,
        parent,
        col: int,
        chave: str,
        titulo: str,
        tipo_icone: str,
        cmd,
        badge_padrao: str,
        extensoes,
        drop_callback,
        opcional: bool,
        persistente: bool,
    ):
        """Cria um cartão visual compacto de arquivo (ícone Excel/PDF + nome + selo de status)."""
        tile = tk.Frame(
            parent,
            bg=UI_COLORS["surface_alt"],
            highlightbackground=UI_COLORS["border"],
            highlightthickness=1,
            padx=6,
            pady=5,
            cursor="hand2",
        )
        tile.grid(row=0, column=col, sticky="nsew", padx=(0 if col == 0 else 5, 0))

        top_bar = tk.Frame(tile, bg=UI_COLORS["surface_alt"])
        top_bar.pack(fill="x")

        lbl_tipo = tk.Label(
            top_bar,
            text="FIXO" if persistente else "ATUAL",
            bg=UI_COLORS["surface_alt"],
            fg=UI_COLORS["text_hint"],
            font=("Segoe UI", 6, "bold"),
            anchor="w",
        )
        lbl_tipo.pack(side="left")

        clear_btn = None
        if opcional:
            clear_btn = tk.Label(
                top_bar,
                text="✕",
                bg=UI_COLORS["surface_alt"],
                fg=UI_COLORS["text_hint"],
                font=("Segoe UI", 8, "bold"),
                padx=3,
                cursor="hand2",
            )
            clear_btn.pack(side="right")
            clear_btn.bind("<Button-1>", lambda _e, k=chave: self._limpar_pdf_opcional(k))
            clear_btn.bind("<Enter>", lambda _e, b=clear_btn: b.configure(fg=UI_COLORS["danger_fg"]))
            clear_btn.bind("<Leave>", lambda _e, b=clear_btn: b.configure(fg=UI_COLORS["text_hint"]))
            _Tooltip(clear_btn, "Remover este arquivo PDF")

        icon_canvas = _desenhar_icone_documento(tile, tipo_icone, UI_COLORS["surface_alt"])
        icon_canvas.pack(pady=(2, 3))

        lbl_titulo = tk.Label(
            tile,
            text=titulo,
            bg=UI_COLORS["surface_alt"],
            fg=UI_COLORS["text"],
            font=("Segoe UI", 8, "bold"),
        )
        lbl_titulo.pack()

        lbl_arq = tk.Label(
            tile,
            text="Clique para escolher",
            bg=UI_COLORS["surface_alt"],
            fg=UI_COLORS["text_hint"],
            font=("Segoe UI", 7),
        )
        lbl_arq.pack(pady=(1, 3))

        badge = tk.Label(
            tile,
            text=badge_padrao,
            bg=UI_COLORS["warn_bg"] if not opcional else UI_COLORS["pending_bg"],
            fg=UI_COLORS["warn_fg"] if not opcional else UI_COLORS["pending_fg"],
            font=("Segoe UI", 7, "bold"),
            padx=7,
            pady=1,
        )
        badge.pack()

        self.file_tiles[chave] = {
            "tile": tile,
            "top_bar": top_bar,
            "lbl_tipo": lbl_tipo,
            "icon": icon_canvas,
            "titulo": lbl_titulo,
            "arq": lbl_arq,
            "badge": badge,
            "clear_btn": clear_btn,
            "badge_padrao": badge_padrao,
            "opcional": opcional,
            "persistente": persistente,
            "ativo": False,
        }

        clicaveis = [tile, top_bar, lbl_tipo, icon_canvas, lbl_titulo, lbl_arq, badge]

        def _on_click(_e, fn=cmd):
            fn()

        def _on_enter(_e, k=chave):
            info = self.file_tiles[k]
            info["tile"].configure(bg=UI_COLORS["surface_elev"], highlightbackground=UI_COLORS["drop_highlight"])
            for w_bg in (info["top_bar"], info["lbl_tipo"], info["icon"], info["titulo"], info["arq"]):
                w_bg.configure(bg=UI_COLORS["surface_elev"])
            if info["clear_btn"] is not None:
                info["clear_btn"].configure(bg=UI_COLORS["surface_elev"])

        def _on_leave(_e, k=chave):
            info = self.file_tiles[k]
            borda = UI_COLORS["ok_border"] if info["ativo"] else UI_COLORS["border"]
            info["tile"].configure(bg=UI_COLORS["surface_alt"], highlightbackground=borda)
            for w_bg in (info["top_bar"], info["lbl_tipo"], info["icon"], info["titulo"], info["arq"]):
                w_bg.configure(bg=UI_COLORS["surface_alt"])
            if info["clear_btn"] is not None:
                info["clear_btn"].configure(bg=UI_COLORS["surface_alt"])

        def _on_drop(event, exts=extensoes, cb=drop_callback):
            for caminho in _extrair_caminhos_dnd(event.data):
                if caminho.lower().endswith(exts):
                    cb(caminho)
                    break

        for w in clicaveis:
            w.bind("<Button-1>", _on_click)
            w.bind("<Enter>", _on_enter)
            w.bind("<Leave>", _on_leave)
            registrar_drop_arquivos(w, _on_drop)

    def _criar_campo_dark(self, parent, row: int, icone: str, rotulo: str, var: tk.StringVar, exemplo: str):
        """Cria um campo de texto dark compacto com destaque azul ao focar."""
        box = tk.Frame(
            parent,
            bg=UI_COLORS["input_bg"],
            highlightbackground=UI_COLORS["border"],
            highlightthickness=1,
            padx=8,
            pady=3,
        )
        box.grid(row=row, column=0, sticky="ew", pady=(0 if row == 0 else 4, 0))

        tk.Label(
            box,
            text=icone,
            bg=UI_COLORS["input_bg"],
            fg=UI_COLORS["text_muted"],
            font=("Segoe UI", 8),
            width=2,
        ).pack(side="left", padx=(0, 3))

        tk.Label(
            box,
            text=rotulo,
            bg=UI_COLORS["input_bg"],
            fg=UI_COLORS["text_muted"],
            font=("Segoe UI", 8, "bold"),
            width=14,
            anchor="w",
        ).pack(side="left", padx=(0, 4))

        entry = tk.Entry(
            box,
            textvariable=var,
            bg=UI_COLORS["input_bg"],
            fg=UI_COLORS["text"],
            insertbackground=UI_COLORS["text"],
            selectbackground=UI_COLORS["primary"],
            selectforeground="#FFFFFF",
            font=("Segoe UI", 9),
            relief="flat",
            bd=0,
            highlightthickness=0,
        )
        entry.pack(side="left", fill="x", expand=True)

        tk.Label(
            box,
            text=exemplo,
            bg=UI_COLORS["input_bg"],
            fg=UI_COLORS["text_hint"],
            font=("Segoe UI", 7),
        ).pack(side="right", padx=(5, 0))

        entry.bind("<FocusIn>", lambda _e, f=box: f.configure(highlightbackground=UI_COLORS["drop_highlight"]))
        entry.bind("<FocusOut>", lambda _e, f=box: f.configure(highlightbackground=UI_COLORS["border"]))

    def _aplicar_layout_fotos(self, modo: str, salvar_config: bool = True):
        """Organiza os 6 quadros fotográficos em grade 3×2 (tela cheia sem rolagem) ou 2×3 (espelho da planilha)."""
        if modo not in ("3x2", "2x3"):
            modo = "3x2"
        self.layout_fotos = modo

        n_cols = 3 if modo == "3x2" else 2
        n_rows = 2 if modo == "3x2" else 3
        min_h = PREVIEW_MIN_H_3X2 if modo == "3x2" else PREVIEW_MIN_H_2X3

        for m, btn in self._layout_btns.items():
            ativo = m == modo
            bg = UI_COLORS["primary"] if ativo else UI_COLORS["surface_alt"]
            fg = "#FFFFFF" if ativo else UI_COLORS["text_muted"]
            hover = UI_COLORS["primary_hover"] if ativo else UI_COLORS["btn_sec_hover"]
            btn._base_bg = bg
            btn._hover_bg = hover
            btn.configure(bg=bg, fg=fg, activebackground=hover, activeforeground=fg)

        for col in range(3):
            self.grid_frame.columnconfigure(
                col,
                weight=1 if col < n_cols else 0,
                uniform="foto_col" if col < n_cols else "",
            )
        for row in range(3):
            self.grid_frame.rowconfigure(
                row,
                weight=1 if row < n_rows else 0,
                uniform="foto_row" if row < n_rows else "",
            )

        for idx, quadro in enumerate(QUADROS_CONFIG):
            key = quadro["key"]
            r, c = divmod(idx, n_cols)
            self.preview_boxes[key].configure(height=min_h)
            self.card_frames[key].grid(row=r, column=c, sticky="nsew", padx=4, pady=4)

        self._thumb_render_sizes.clear()
        self._tab1_last_win_size = None
        if salvar_config:
            self._salvar_configuracoes()

        self.root.after_idle(self._atualizar_scroll_tab1)
        self._agendar_redimensionar_miniaturas()

    def _agendar_redimensionar_miniaturas(self, _event=None):
        """Aplica debounce ao redimensionar a grade para reajustar as miniaturas ao tamanho atual dos quadros."""
        if self._thumb_resize_after_id is not None:
            with suppress(Exception):
                self.root.after_cancel(self._thumb_resize_after_id)
        with suppress(tk.TclError):
            self._thumb_resize_after_id = self.root.after(60, self._reajustar_todas_miniaturas)

    def _reajustar_todas_miniaturas(self):
        self._thumb_resize_after_id = None
        if self._aba_atual != 0 or not self.grid_frame.winfo_exists():
            return
        for key in QUADRO_KEYS:
            if self.imagens_selecionadas.get(key):
                self._atualizar_miniatura_foto(key, somente_se_mudou_tamanho=True)

    # --------------------------------------------------------------------------
    # ABA 2: ORGANIZAR PÁGINAS DE PDF E VISUALIZAÇÃO AMPLIADA (DARK MODE)
    # --------------------------------------------------------------------------
    def _construir_aba_2_organizar_pdf(self, tab_nf):
        nf_body = tk.Frame(tab_nf, bg=UI_COLORS["bg"])
        nf_body.pack(fill="both", expand=True)
        nf_body.columnconfigure(0, weight=5)
        nf_body.columnconfigure(1, weight=7)
        nf_body.rowconfigure(0, weight=1)

        def _acoes_lista_topo(header_frame):
            _criar_botao(
                header_frame,
                text="↻ Sincronizar",
                command=self.sincronizar_pdfs_aba1,
                bg=UI_COLORS["btn_sec_bg"],
                fg=UI_COLORS["text"],
                hover_bg=UI_COLORS["btn_sec_hover"],
                font=("Segoe UI", 8, "bold"),
                padx=8,
                pady=2,
                tooltip="Recarrega NF, Capa e Ensaios da Aba 1 na ordem padrão, preservando rotações",
            ).pack(side="right", padx=(6, 0))

            _criar_botao(
                header_frame,
                text="+ Adicionar PDF",
                command=self.adicionar_pdfs_nf_organizador,
                bg=UI_COLORS["primary"],
                fg="#FFFFFF",
                hover_bg=UI_COLORS["primary_hover"],
                font=("Segoe UI", 8, "bold"),
                padx=10,
                pady=2,
                tooltip="Adiciona um ou mais arquivos PDF à lista",
            ).pack(side="right")

        nf_list_card, nf_list_body = self._criar_painel_card(
            nf_body,
            "ORDEM DAS PÁGINAS",
            "arraste para reordenar",
            right_widget_factory=_acoes_lista_topo,
            pad_body=(10, 8),
        )
        nf_list_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        edit_strip = tk.Frame(nf_list_body, bg=UI_COLORS["surface"])
        edit_strip.pack(fill="x", pady=(0, 6))

        _criar_botao(
            edit_strip,
            text="↑ Subir",
            command=lambda: self.mover_pagina_nf(-1),
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=3,
            tooltip="Move a página selecionada uma posição para cima",
        ).pack(side="left", padx=(0, 4))

        _criar_botao(
            edit_strip,
            text="↓ Descer",
            command=lambda: self.mover_pagina_nf(1),
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=3,
            tooltip="Move a página selecionada uma posição para baixo",
        ).pack(side="left", padx=(0, 8))

        _criar_botao(
            edit_strip,
            text="↺ -90°",
            command=lambda: self.rotacionar_pagina_nf(-90),
            bg=UI_COLORS["primary_soft"],
            fg=UI_COLORS["primary_text"],
            hover_bg="#1E3A6D",
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=3,
            tooltip="Gira a página selecionada em -90°",
        ).pack(side="left", padx=(0, 4))

        _criar_botao(
            edit_strip,
            text="↻ +90°",
            command=lambda: self.rotacionar_pagina_nf(90),
            bg=UI_COLORS["primary_soft"],
            fg=UI_COLORS["primary_text"],
            hover_bg="#1E3A6D",
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=3,
            tooltip="Gira a página selecionada em +90°",
        ).pack(side="left")

        _criar_botao(
            edit_strip,
            text="Limpar",
            command=self.limpar_lista_nf,
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=3,
            tooltip="Limpa toda a lista de páginas",
        ).pack(side="right")

        _criar_botao(
            edit_strip,
            text="✕ Remover",
            command=self.remover_pagina_nf,
            bg=UI_COLORS["danger_bg"],
            fg=UI_COLORS["danger_fg"],
            hover_bg=UI_COLORS["danger_hover"],
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=3,
            tooltip="Remove somente a página selecionada (tecla Delete)",
        ).pack(side="right", padx=(0, 4))

        tree_wrap = tk.Frame(
            nf_list_body,
            bg=UI_COLORS["input_bg"],
            highlightbackground=UI_COLORS["border"],
            highlightthickness=1,
        )
        tree_wrap.pack(fill="both", expand=True)

        self.tree_nf = ttk.Treeview(
            tree_wrap,
            columns=("ordem", "origem", "arquivo", "pagina", "rotacao"),
            show="headings",
            height=14,
            selectmode="browse",
            style="NFList.Treeview",
        )
        for col_id, titulo, largura, anchor in (
            ("ordem", "#", 40, "center"),
            ("origem", "Origem", 64, "center"),
            ("arquivo", "Arquivo PDF", 175, "w"),
            ("pagina", "Pág.", 50, "center"),
            ("rotacao", "Rot.", 44, "center"),
        ):
            self.tree_nf.heading(col_id, text=titulo)
            self.tree_nf.column(col_id, width=largura, minwidth=38, anchor=anchor)

        self.tree_nf.tag_configure("NF", background="#121C2E", foreground="#E2E8F0")
        self.tree_nf.tag_configure("Capa", background="#1B1933", foreground="#DDD6FE")
        self.tree_nf.tag_configure("Ensaios", background="#112620", foreground="#BBF7D0")
        self.tree_nf.tag_configure("Extra", background="#241E14", foreground="#FDE68A")

        self.tree_nf.pack(side="left", fill="both", expand=True)
        sb_nf = ttk.Scrollbar(
            tree_wrap,
            orient="vertical",
            command=self.tree_nf.yview,
            style="Dark.Vertical.TScrollbar",
        )
        sb_nf.pack(side="right", fill="y")
        self.tree_nf.configure(yscrollcommand=sb_nf.set)

        self.tree_nf.bind("<<TreeviewSelect>>", self.atualizar_preview_pagina_nf)
        self.tree_nf.bind("<ButtonPress-1>", self._iniciar_drag_linha_nf)
        self.tree_nf.bind("<B1-Motion>", self._mover_drag_linha_nf)
        self.tree_nf.bind("<ButtonRelease-1>", self._finalizar_drag_linha_nf)
        self.tree_nf.bind("<Delete>", lambda _e: self.remover_pagina_nf())
        registrar_drop_arquivos(self.tree_nf, self._ao_soltar_pdfs_externos_nf)
        registrar_drop_arquivos(nf_list_card, self._ao_soltar_pdfs_externos_nf)

        def _controles_preview_topo(header_frame):
            _criar_botao(
                header_frame,
                text="Salvar Somente NF (A4)",
                command=self.salvar_somente_nf_organizada,
                bg=UI_COLORS["excel"],
                fg="#FFFFFF",
                hover_bg=UI_COLORS["excel_hover"],
                font=("Segoe UI", 8, "bold"),
                padx=10,
                pady=2,
                tooltip="Exporta apenas as páginas de Nota Fiscal normalizadas em A4",
            ).pack(side="right", padx=(8, 0))

            zoom_group = tk.Frame(header_frame, bg=UI_COLORS["surface"])
            zoom_group.pack(side="right")

            _criar_botao(
                zoom_group,
                text="−",
                command=lambda: self.alterar_zoom_nf(-0.25),
                font=("Segoe UI", 8, "bold"),
                padx=6,
                pady=1,
                tooltip="Diminuir zoom",
            ).pack(side="left")

            self.lbl_nf_zoom = tk.Label(
                zoom_group,
                text="100%",
                bg=UI_COLORS["input_bg"],
                fg=UI_COLORS["text"],
                font=("Segoe UI", 8, "bold"),
                width=5,
                pady=1,
            )
            self.lbl_nf_zoom.pack(side="left", padx=2)

            _criar_botao(
                zoom_group,
                text="+",
                command=lambda: self.alterar_zoom_nf(0.25),
                font=("Segoe UI", 8, "bold"),
                padx=6,
                pady=1,
                tooltip="Aumentar zoom",
            ).pack(side="left", padx=(0, 3))

            _criar_botao(
                zoom_group,
                text="Ajustar",
                command=lambda: self.alterar_zoom_nf(0, resetar=True),
                font=("Segoe UI", 8, "bold"),
                padx=7,
                pady=1,
                tooltip="Ajustar página à janela (100%)",
            ).pack(side="left")

        nf_prev_card, nf_prev_body = self._criar_painel_card(
            nf_body,
            "VISUALIZAÇÃO DA PÁGINA",
            "arraste para mover • Ctrl+Scroll para zoom",
            right_widget_factory=_controles_preview_topo,
            pad_body=(10, 8),
        )
        nf_prev_card.grid(row=0, column=1, sticky="nsew")
        nf_prev_body.rowconfigure(1, weight=1)
        nf_prev_body.columnconfigure(0, weight=1)

        self.lbl_nf_preview_info = tk.Label(
            nf_prev_body,
            text="Nenhuma página selecionada",
            bg=UI_COLORS["input_bg"],
            fg=UI_COLORS["text_muted"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            padx=8,
            pady=4,
        )
        self.lbl_nf_preview_info.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 5))

        self.canvas_nf_preview = tk.Canvas(
            nf_prev_body,
            bg=UI_COLORS["drop_bg"],
            highlightthickness=1,
            highlightbackground=UI_COLORS["border"],
            cursor="fleur",
        )
        self.canvas_nf_preview.grid(row=1, column=0, sticky="nsew")

        vbar_prev = ttk.Scrollbar(
            nf_prev_body,
            orient="vertical",
            command=self.canvas_nf_preview.yview,
            style="Dark.Vertical.TScrollbar",
        )
        vbar_prev.grid(row=1, column=1, sticky="ns")
        hbar_prev = ttk.Scrollbar(
            nf_prev_body,
            orient="horizontal",
            command=self.canvas_nf_preview.xview,
            style="Dark.Horizontal.TScrollbar",
        )
        hbar_prev.grid(row=2, column=0, sticky="ew")

        self.canvas_nf_preview.configure(yscrollcommand=vbar_prev.set, xscrollcommand=hbar_prev.set)
        self.canvas_nf_preview.bind("<ButtonPress-1>", lambda e: self.canvas_nf_preview.scan_mark(e.x, e.y))
        self.canvas_nf_preview.bind("<B1-Motion>", lambda e: self.canvas_nf_preview.scan_dragto(e.x, e.y, gain=1))
        self.canvas_nf_preview.bind("<Configure>", self._agendar_render_canvas_nf)
        registrar_drop_arquivos(self.canvas_nf_preview, self._ao_soltar_pdfs_externos_nf)

        self.txt_nf_fallback = tk.Text(
            nf_prev_body,
            wrap="word",
            font=("Consolas", 10),
            bg=UI_COLORS["input_bg"],
            fg=UI_COLORS["text"],
            padx=12,
            pady=12,
            relief="flat",
            bd=0,
            state="disabled",
        )

        bottom_nf = tk.Frame(tab_nf, bg=UI_COLORS["bg"])
        bottom_nf.pack(fill="x", pady=(6, 0))

        _criar_botao(
            bottom_nf,
            text="← Voltar para Relatório e Fotos",
            command=lambda: self._selecionar_aba(0),
            bg=UI_COLORS["surface_elev"],
            fg=UI_COLORS["text"],
            hover_bg=UI_COLORS["btn_sec_hover"],
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=3,
            border=True,
        ).pack(side="left", padx=(0, 10))

        self.lbl_nf_status = tk.Label(
            bottom_nf,
            text="Dica: Clique e arraste uma página na lista à esquerda para mudar sua ordem no PDF final.",
            bg=UI_COLORS["bg"],
            fg=UI_COLORS["text_muted"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.lbl_nf_status.pack(side="left", fill="x", expand=True)

        self._desenhar_estado_vazio_nf()

    def _ao_redimensionar_tab1(self, _event=None):
        self._atualizar_scroll_tab1()
        self._agendar_redimensionar_miniaturas()

    def _atualizar_scroll_tab1(self, _event=None):
        with suppress(tk.TclError):
            if not self._tab1_canvas.winfo_exists():
                return
            cw = self._tab1_canvas.winfo_width()
            ch = self._tab1_canvas.winfo_height()
            if cw <= 1 or ch <= 1:
                return

            req_h = self._tab1_inner.winfo_reqheight()
            target_h = max(req_h, ch)
            alvo_size = (cw, target_h)
            if self._tab1_last_win_size != alvo_size:
                self._tab1_last_win_size = alvo_size
                self._tab1_canvas.itemconfigure(self._tab1_window_id, width=cw, height=target_h)

            self._tab1_canvas.configure(scrollregion=(0, 0, cw, target_h))
            precisa_scroll = req_h > ch + 2
            if precisa_scroll and not self._tab1_vbar_visivel:
                self._tab1_vbar.grid()
                self._tab1_vbar_visivel = True
            elif not precisa_scroll and self._tab1_vbar_visivel:
                self._tab1_vbar.grid_remove()
                self._tab1_canvas.yview_moveto(0)
                self._tab1_vbar_visivel = False

    def _limpar_pdf_opcional(self, chave: str):
        """Remove o vínculo de um PDF opcional e exclui suas páginas do organizador."""
        mapa = {
            "nf": ("NF", self.nf_pdf_path),
            "capa": ("Capa", self.capa_pdf_path),
            "ensaios": ("Ensaios", self.resultados_pdf_path),
        }
        if chave not in mapa:
            return
        origem, var = mapa[chave]
        var.set("")
        self._ultimos_caminhos_pdf[origem] = ""
        if chave == "capa":
            self._salvar_configuracoes()
        antes = len(self.paginas_nf)
        self.paginas_nf = [p for p in self.paginas_nf if p.get("origem") != origem]
        if len(self.paginas_nf) != antes:
            self.nf_render_state = None
            self.atualizar_tree_nf(selecionar_indices=[0] if self.paginas_nf else None)
        else:
            self._agendar_atualizacao_status()

    def _vincular_traces_status(self):
        for var in (
            self.planilha_path,
            self.data_ensaio,
            self.nota_fiscal,
            self.certificado,
            self.nf_pdf_path,
            self.capa_pdf_path,
            self.resultados_pdf_path,
        ):
            var.trace_add("write", lambda *_: self._agendar_atualizacao_status())

    def _agendar_atualizacao_status(self):
        """Agrupa múltiplas alterações consecutivas em um único redesenho de status."""
        if self._status_after_id is None:
            with suppress(tk.TclError):
                self._status_after_id = self.root.after_idle(self._atualizar_resumo_status)

    def _atualizar_resumo_status(self):
        self._status_after_id = None
        if not self._abas_frames:
            return
        with suppress(tk.TclError):
            if not self.root.winfo_exists():
                return

        plan_path = self.planilha_path.get().strip()
        nf_path = self.nf_pdf_path.get().strip()
        capa_path = self.capa_pdf_path.get().strip()
        res_path = self.resultados_pdf_path.get().strip()

        plan_ok = bool(plan_path and os.path.exists(plan_path))
        nf_ok = bool(nf_path and os.path.exists(nf_path))
        capa_ok = bool(capa_path and os.path.exists(capa_path))
        res_ok = bool(res_path and os.path.exists(res_path))

        for chave, caminho, existe in (
            ("planilha", plan_path, plan_ok),
            ("capa", capa_path, capa_ok),
            ("nf", nf_path, nf_ok),
            ("ensaios", res_path, res_ok),
        ):
            info = self.file_tiles[chave]
            info["ativo"] = existe
            badge = info["badge"]
            lbl_arq = info["arq"]

            if existe:
                nome = os.path.basename(caminho)
                nome_curto = nome if len(nome) <= 19 else f"{nome[:16]}..."
                lbl_arq.configure(text=nome_curto, fg=UI_COLORS["text_muted"])
                badge.configure(
                    text="✓ Salva" if info["persistente"] else "✓ OK",
                    bg=UI_COLORS["ok_bg"],
                    fg=UI_COLORS["ok_fg"],
                )
                info["tile"].configure(highlightbackground=UI_COLORS["ok_border"])
            elif caminho and not info["opcional"]:
                lbl_arq.configure(text="Não encontrado", fg=UI_COLORS["warn_fg"])
                badge.configure(text="Não achado", bg=UI_COLORS["warn_bg"], fg=UI_COLORS["warn_fg"])
                info["tile"].configure(highlightbackground=UI_COLORS["warn_fg"])
            else:
                lbl_arq.configure(text="Clique para escolher", fg=UI_COLORS["text_hint"])
                badge.configure(
                    text=info["badge_padrao"],
                    bg=UI_COLORS["warn_bg"] if not info["opcional"] else UI_COLORS["pending_bg"],
                    fg=UI_COLORS["warn_fg"] if not info["opcional"] else UI_COLORS["pending_fg"],
                )
                info["tile"].configure(highlightbackground=UI_COLORS["border"])

        if plan_ok:
            self.pill_planilha.config(text="✓ Planilha pronta", bg=UI_COLORS["ok_bg"], fg=UI_COLORS["ok_fg"])
        else:
            self.pill_planilha.config(text="Planilha: Pendente", bg=UI_COLORS["warn_bg"], fg=UI_COLORS["warn_fg"])

        total_quadros = len(QUADROS_CONFIG)
        qtd_fotos = sum(1 for p in self.imagens_selecionadas.values() if p)
        if qtd_fotos == total_quadros:
            f_bg, f_fg = UI_COLORS["ok_bg"], UI_COLORS["ok_fg"]
        elif qtd_fotos > 0:
            f_bg, f_fg = UI_COLORS["info_bg"], UI_COLORS["info_fg"]
        else:
            f_bg, f_fg = UI_COLORS["pending_bg"], UI_COLORS["pending_fg"]

        self.lbl_fotos_contador.config(text=f"{qtd_fotos} / {total_quadros}", bg=f_bg, fg=f_fg)
        self.pill_fotos.config(text=f"Fotos: {qtd_fotos}/{total_quadros}", bg=f_bg, fg=f_fg)
        self._sidebar_nav[0]["badge"].config(text=f"{qtd_fotos}/{total_quadros}", bg=f_bg, fg=f_fg)

        qtd_nf = len(self.paginas_nf)
        if qtd_nf > 0:
            self.pill_nf.config(text=f"PDFs: {qtd_nf} pág.", bg=UI_COLORS["ok_bg"], fg=UI_COLORS["ok_fg"])
            self._sidebar_nav[1]["badge"].config(text=f"{qtd_nf} pág.", bg=UI_COLORS["ok_bg"], fg=UI_COLORS["ok_fg"])
        elif nf_ok or capa_ok or res_ok:
            self.pill_nf.config(text="PDFs: Vinculados", bg=UI_COLORS["info_bg"], fg=UI_COLORS["info_fg"])
            self._sidebar_nav[1]["badge"].config(text="OK", bg=UI_COLORS["info_bg"], fg=UI_COLORS["info_fg"])
        else:
            self.pill_nf.config(text="PDFs: Opcional", bg=UI_COLORS["pending_bg"], fg=UI_COLORS["pending_fg"])
            self._sidebar_nav[1]["badge"].config(text="0 pág.", bg=UI_COLORS["pending_bg"], fg=UI_COLORS["pending_fg"])

        self.lbl_nome_saida.config(text=f"Nome previsto do PDF: {self.gerar_nome_padrao_arquivo('.pdf')}")

    def _ao_rolar_mousewheel(self, event):
        """Gerencia rolagem na Aba 1 (quando necessário) e lista/zoom na Aba 2."""
        with suppress(tk.TclError):
            if not self._abas_frames:
                return
            delta = -1 if event.delta < 0 else 1

            if self._aba_atual == 0 and self._tab1_vbar_visivel:
                self._tab1_canvas.yview_scroll(-delta, "units")
            elif self._aba_atual == 1:
                widget_alvo = self.root.winfo_containing(event.x_root, event.y_root)
                if widget_alvo == self.tree_nf:
                    self.tree_nf.yview_scroll(-delta, "units")
                    return
                if self.nf_pil_original is not None:
                    if event.state & 0x0004:  # Ctrl
                        self.alterar_zoom_nf(0.15 * delta)
                    elif event.state & 0x0001:  # Shift
                        self.canvas_nf_preview.xview_scroll(-delta, "units")
                    else:
                        self.canvas_nf_preview.yview_scroll(-delta, "units")

    # --------------------------------------------------------------------------
    # MÉTODOS DO ORGANIZADOR E VISUALIZAÇÃO AMPLIADA DA NOTA FISCAL
    # --------------------------------------------------------------------------
    def _desenhar_estado_vazio_nf(self):
        self._nf_resize_after_id = None
        if not self.canvas_nf_preview.winfo_exists():
            return
        cw = max(320, self.canvas_nf_preview.winfo_width())
        ch = max(260, self.canvas_nf_preview.winfo_height())
        if self._nf_empty_size == (cw, ch):
            return
        self._nf_empty_size = (cw, ch)

        self.canvas_nf_preview.delete("all")
        self.canvas_nf_preview.create_text(
            cw // 2,
            ch // 2,
            text="Nenhuma página de PDF carregada.\n\nSelecione os PDFs na Aba 1, clique em '+ Adicionar PDF' ou arraste arquivos PDF para cá.",
            fill=UI_COLORS["text_muted"],
            font=("Segoe UI", 10),
            justify="center",
        )
        self.canvas_nf_preview.configure(scrollregion=(0, 0, cw, ch))
        if hasattr(self, "lbl_nf_preview_info"):
            self.lbl_nf_preview_info.config(text="Nenhuma página selecionada")

    def _agendar_render_canvas_nf(self, _event=None):
        """Aplica debounce no redimensionamento do canvas para evitar re-renderizações excessivas."""
        if self._nf_resize_after_id is not None:
            with suppress(Exception):
                self.root.after_cancel(self._nf_resize_after_id)
        alvo = self._desenhar_estado_vazio_nf if self.nf_pil_original is None else self._renderizar_imagem_no_canvas_nf
        self._nf_resize_after_id = self.root.after(40, alvo)

    def _iniciar_drag_linha_nf(self, event):
        item_id = self.tree_nf.identify_row(event.y)
        if item_id:
            self.nf_drag_idx = self.tree_nf.index(item_id)
            self.tree_nf.selection_set(item_id)

    def _mover_drag_linha_nf(self, event):
        if self.nf_drag_idx is None:
            return
        item_alvo = self.tree_nf.identify_row(event.y)
        if not item_alvo:
            return
        idx_alvo = self.tree_nf.index(item_alvo)
        if idx_alvo != self.nf_drag_idx and 0 <= idx_alvo < len(self.paginas_nf):
            item_movido = self.paginas_nf.pop(self.nf_drag_idx)
            self.paginas_nf.insert(idx_alvo, item_movido)

            children = self.tree_nf.get_children()
            self.tree_nf.move(children[self.nf_drag_idx], "", idx_alvo)

            ini_renum = min(self.nf_drag_idx, idx_alvo)
            fim_renum = max(self.nf_drag_idx, idx_alvo)
            children_atualizados = self.tree_nf.get_children()
            for pos in range(ini_renum, fim_renum + 1):
                self.tree_nf.set(children_atualizados[pos], "ordem", f"{pos + 1}º")

            self.nf_drag_idx = idx_alvo

    def _finalizar_drag_linha_nf(self, _event):
        if self.nf_drag_idx is not None:
            idx_final = self.nf_drag_idx
            self.nf_drag_idx = None
            children = self.tree_nf.get_children()
            if 0 <= idx_final < len(children):
                self.tree_nf.selection_set(children[idx_final])
                self.tree_nf.see(children[idx_final])
                self.atualizar_preview_pagina_nf()

    def _ao_soltar_pdfs_externos_nf(self, event):
        arquivos_pdf = [c for c in _extrair_caminhos_dnd(event.data) if c.lower().endswith(".pdf")]
        for c in arquivos_pdf:
            origem = "NF" if not self.nf_pdf_path.get().strip() else "Extra"
            if origem == "NF":
                self._ultimos_caminhos_pdf["NF"] = c
                self.nf_pdf_path.set(c)
            self._carregar_paginas_de_arquivo_nf(c, substituir=False, origem=origem)

    def _carregar_paginas_de_arquivo_nf(
        self,
        caminho_pdf: str,
        substituir: bool = False,
        origem: str = "NF",
        substituir_origem: bool = False,
        rotacoes_preservadas=None,
    ):
        if not HAS_PYPDF or not caminho_pdf or not os.path.exists(caminho_pdf):
            return
        try:
            reader = pypdf.PdfReader(caminho_pdf)
            total_pags = len(reader.pages)
            mapa_rot = dict(rotacoes_preservadas or {})
            if substituir_origem:
                for p in self.paginas_nf:
                    if p.get("origem") == origem:
                        chave_rot = (os.path.abspath(p["arquivo"]), p["pagina_idx"])
                        mapa_rot.setdefault(chave_rot, p.get("rotacao", 0))

            arq_abs = os.path.abspath(caminho_pdf)
            novas_paginas = [
                {
                    "arquivo": caminho_pdf,
                    "pagina_idx": idx_p,
                    "rotacao": mapa_rot.get((arq_abs, idx_p), 0) % 360,
                    "origem": origem,
                }
                for idx_p in range(total_pags)
            ]

            if substituir:
                self.paginas_nf.clear()
                self.nf_preview_cache.clear()
                self.nf_render_state = None
                idx_insercao = 0
                self.paginas_nf.extend(novas_paginas)
            elif substituir_origem:
                indices_antigos = [i for i, p in enumerate(self.paginas_nf) if p.get("origem") == origem]
                if indices_antigos:
                    idx_insercao = indices_antigos[0]
                    self.paginas_nf = [p for p in self.paginas_nf if p.get("origem") != origem]
                else:
                    prioridade = {"NF": 0, "Capa": 1, "Ensaios": 2, "Extra": 3}
                    alvo_prio = prioridade.get(origem, 3)
                    idx_insercao = next(
                        (
                            i
                            for i, p in enumerate(self.paginas_nf)
                            if prioridade.get(p.get("origem", "Extra"), 3) > alvo_prio
                        ),
                        len(self.paginas_nf),
                    )
                self.paginas_nf[idx_insercao:idx_insercao] = novas_paginas
                self.nf_render_state = None
            else:
                idx_insercao = len(self.paginas_nf)
                self.paginas_nf.extend(novas_paginas)

            self.atualizar_tree_nf(selecionar_indices=[idx_insercao] if total_pags > 0 else None)
            if origem == "NF":
                self._preencher_nf_e_data_se_vazios(caminho_pdf, reader=reader)
        except Exception as e:
            messagebox.showerror("Erro ao ler PDF", f"Não foi possível ler as páginas do arquivo:\n{e}")

    def _preencher_nf_e_data_se_vazios(self, caminho_pdf: str, reader=None):
        """Caso NF ou Data ainda estejam em branco, tenta identificá-los página a página no PDF da NF."""
        if not HAS_PYPDF or (reader is None and (not caminho_pdf or not os.path.exists(caminho_pdf))):
            return
        precisa_nf = not self.nota_fiscal.get().strip()
        precisa_dt = not self.data_ensaio.get().strip()
        if not precisa_nf and not precisa_dt:
            return

        with suppress(Exception):
            pdf_reader = reader or pypdf.PdfReader(caminho_pdf)
            for pagina in pdf_reader.pages:
                texto = pagina.extract_text() or ""
                if not texto:
                    continue
                if precisa_nf:
                    m_nf = RE_NF_PDF.search(texto)
                    if m_nf:
                        self.nota_fiscal.set(m_nf.group(1).strip())
                        precisa_nf = False
                if precisa_dt:
                    for padrao in RE_DATAS_ENSAIO_PDF:
                        m_dt = padrao.search(texto)
                        if m_dt:
                            self.data_ensaio.set(RE_SEPARADOR_DATA.sub("/", m_dt.group(1).strip()))
                            precisa_dt = False
                            break
                if not precisa_nf and not precisa_dt:
                    break

    def adicionar_pdfs_nf_organizador(self):
        caminhos = filedialog.askopenfilenames(
            title="Selecione um ou mais PDFs para organizar",
            filetypes=[("Arquivos PDF", "*.pdf")],
        )
        if not caminhos:
            return
        for c in caminhos:
            origem = "NF" if not self.nf_pdf_path.get().strip() else "Extra"
            if origem == "NF":
                self._ultimos_caminhos_pdf["NF"] = c
                self.nf_pdf_path.set(c)
            self._carregar_paginas_de_arquivo_nf(c, substituir=False, origem=origem)

    def sincronizar_pdfs_aba1(self):
        """Recarrega na Aba 2 todos os PDFs vinculados na Aba 1 na ordem padrão (NF → Capa → Ensaios), preservando rotações."""
        rotacoes_salvas = {
            (os.path.abspath(p["arquivo"]), p["pagina_idx"]): p.get("rotacao", 0)
            for p in self.paginas_nf
            if p.get("arquivo")
        }
        self.paginas_nf.clear()
        self.nf_preview_cache.clear()
        self.nf_render_state = None

        carregou_algum = False
        for origem, caminho in (
            ("NF", self.nf_pdf_path.get().strip()),
            ("Capa", self.capa_pdf_path.get().strip()),
            ("Ensaios", self.resultados_pdf_path.get().strip()),
        ):
            self._ultimos_caminhos_pdf[origem] = caminho if (caminho and os.path.exists(caminho)) else ""
            if caminho and os.path.exists(caminho):
                self._carregar_paginas_de_arquivo_nf(
                    caminho,
                    origem=origem,
                    substituir_origem=True,
                    rotacoes_preservadas=rotacoes_salvas,
                )
                carregou_algum = True

        if not carregou_algum:
            self.atualizar_tree_nf()

    def gerar_nome_padrao_nf_pdf(self) -> str:
        """
        Gera o nome padrão da Nota Fiscal no formato:
        'AAAA-MM-DD - STRATURA - CAPFLEX AB-08 (GRANADA) NF XXXXX.pdf'
        """
        if (not self.nota_fiscal.get().strip() or not self.data_ensaio.get().strip()) and self.paginas_nf:
            pags_nf_origem = [p for p in self.paginas_nf if p.get("origem") == "NF"]
            alvo = pags_nf_origem[0] if pags_nf_origem else self.paginas_nf[0]
            self._preencher_nf_e_data_se_vazios(alvo["arquivo"])

        match_data = RE_DATA_FLEX.search(self.data_ensaio.get().strip())
        if match_data:
            dia, mes, ano = match_data.group(1), match_data.group(2), match_data.group(3)
            if len(ano) == 2:
                ano = f"20{ano}"
            data_iso = f"{ano}-{mes}-{dia}"
        else:
            data_iso = datetime.date.today().strftime("%Y-%m-%d")

        nf_bruta = self.nota_fiscal.get().strip()
        nf_digitos = RE_NON_DIGIT.sub("", nf_bruta).lstrip("0")
        if not nf_digitos:
            nf_digitos = RE_NON_ALNUM.sub("", nf_bruta) or "00000"

        return f"{data_iso} - STRATURA - CAPFLEX AB-08 (GRANADA) NF {nf_digitos}.pdf"

    @classmethod
    def _adicionar_paginas_nf_ao_writer(
        cls,
        writer,
        paginas_nf,
        target_w: float,
        target_h: float,
        respeitar_orientacao_pagina: bool = False,
    ):
        """
        Adiciona páginas da Nota Fiscal ao PdfWriter normalizadas para target_w x target_h,
        lendo cada arquivo uma única vez sem duplicar o grafo interno do PdfReader.
        """
        bytes_cache = {}
        readers_cache = {}
        consumidas = set()

        for item_pag in paginas_nf:
            arq_nf = item_pag["arquivo"]
            if not arq_nf or not os.path.exists(arq_nf):
                continue

            if arq_nf not in bytes_cache:
                with open(arq_nf, "rb") as f_pdf:
                    bytes_cache[arq_nf] = f_pdf.read()
                readers_cache[arq_nf] = pypdf.PdfReader(io.BytesIO(bytes_cache[arq_nf]))

            pag_idx = item_pag["pagina_idx"]
            chave = (arq_nf, pag_idx)
            if chave in consumidas:
                reader_nf = pypdf.PdfReader(io.BytesIO(bytes_cache[arq_nf]))
            else:
                reader_nf = readers_cache[arq_nf]
                consumidas.add(chave)

            if 0 <= pag_idx < len(reader_nf.pages):
                page_obj = reader_nf.pages[pag_idx]
                rot = item_pag.get("rotacao", 0)
                page_norm = cls._normalizar_pagina_nf(
                    page_obj,
                    target_w,
                    target_h,
                    rotacao=rot,
                    respeitar_orientacao_pagina=respeitar_orientacao_pagina,
                )
                writer.add_page(page_norm)

    def salvar_somente_nf_organizada(self):
        """
        Salva um arquivo PDF contendo exclusivamente as páginas organizadas da Nota Fiscal,
        convertendo e ajustando proporcionalmente todas as páginas para o formato A4.
        """
        if not HAS_PYPDF:
            messagebox.showerror("Erro", "A biblioteca 'pypdf' não está instalada.")
            return

        paginas_nf_apenas = [p for p in self.paginas_nf if p.get("origem") == "NF"]
        paginas_para_salvar = paginas_nf_apenas or list(self.paginas_nf)
        if not paginas_para_salvar:
            nf_path = self.nf_pdf_path.get().strip()
            if nf_path and os.path.exists(nf_path):
                self._carregar_paginas_de_arquivo_nf(nf_path, origem="NF", substituir_origem=True)
                paginas_para_salvar = [p for p in self.paginas_nf if p.get("origem") == "NF"]

        if not paginas_para_salvar:
            messagebox.showwarning(
                "Atenção",
                "Adicione ou selecione um PDF de Nota Fiscal primeiro antes de salvar.",
            )
            return

        nome_sugerido = self.gerar_nome_padrao_nf_pdf()
        caminho_destino = filedialog.asksaveasfilename(
            title="Salvar Nota Fiscal Organizada (A4)",
            defaultextension=".pdf",
            initialfile=nome_sugerido,
            filetypes=[("Arquivo PDF", "*.pdf")],
        )
        if not caminho_destino:
            return

        try:
            writer = pypdf.PdfWriter()
            self._adicionar_paginas_nf_ao_writer(
                writer,
                paginas_para_salvar,
                A4_WIDTH_PT,
                A4_HEIGHT_PT,
                respeitar_orientacao_pagina=True,
            )
            with open(caminho_destino, "wb") as out_pdf:
                writer.write(out_pdf)
            writer.close()

            messagebox.showinfo(
                "Sucesso",
                f"Nota Fiscal salva e convertida para A4 com sucesso em:\n{caminho_destino}",
            )
        except Exception as e:
            messagebox.showerror(
                "Erro ao salvar NF",
                f"Ocorreu um erro ao salvar o PDF da Nota Fiscal:\n{e}",
            )

    def atualizar_tree_nf(self, selecionar_indices=None, atualizar_preview: bool = True):
        self.tree_nf.delete(*self.tree_nf.get_children())
        for idx, item in enumerate(self.paginas_nf, start=1):
            origem = item.get("origem", "NF")
            tag = origem if origem in ("NF", "Capa", "Ensaios", "Extra") else "Extra"
            self.tree_nf.insert(
                "",
                "end",
                values=(
                    f"{idx}º",
                    origem,
                    os.path.basename(item["arquivo"]),
                    f"Pág. {item['pagina_idx'] + 1}",
                    f"{item['rotacao']}°",
                ),
                tags=(tag,),
            )

        qtd = len(self.paginas_nf)
        if qtd > 0:
            self.lbl_nf_status.config(
                text=f"Total: {qtd} página(s) organizada(s). A ordem e a rotação definidas aqui serão aplicadas a TODOS os PDFs no relatório final.",
                fg=UI_COLORS["ok_fg"],
            )
        else:
            self.lbl_nf_status.config(
                text="Nenhuma página carregada no organizador (usará os arquivos PDF selecionados na Aba 1).",
                fg=UI_COLORS["text_muted"],
            )
            self.nf_preview_photo = None
            self.nf_pil_original = None
            self.nf_preview_cache.clear()
            self.nf_render_state = None
            self._nf_empty_size = None
            self.txt_nf_fallback.grid_forget()
            self.canvas_nf_preview.grid(row=1, column=0, sticky="nsew")
            self._desenhar_estado_vazio_nf()

        self._agendar_atualizacao_status()

        if selecionar_indices:
            children = self.tree_nf.get_children()
            itens_sel = [children[i] for i in selecionar_indices if 0 <= i < len(children)]
            if itens_sel:
                self.tree_nf.selection_set(itens_sel)
                self.tree_nf.see(itens_sel[0])
                if atualizar_preview:
                    self.atualizar_preview_pagina_nf()

    def mover_pagina_nf(self, direcao: int):
        sel = self.tree_nf.selection()
        if not sel:
            return
        idx = self.tree_nf.index(sel[0])
        novo_idx = idx + direcao
        if 0 <= novo_idx < len(self.paginas_nf):
            self.paginas_nf[idx], self.paginas_nf[novo_idx] = self.paginas_nf[novo_idx], self.paginas_nf[idx]
            self.atualizar_tree_nf(selecionar_indices=[novo_idx])

    def rotacionar_pagina_nf(self, angulo: int = 90):
        sel = self.tree_nf.selection()
        if not sel:
            return
        item_id = sel[0]
        idx = self.tree_nf.index(item_id)
        if not (0 <= idx < len(self.paginas_nf)):
            return
        nova_rot = (self.paginas_nf[idx]["rotacao"] + angulo) % 360
        self.paginas_nf[idx]["rotacao"] = nova_rot
        self.tree_nf.set(item_id, "rotacao", f"{nova_rot}°")
        self.nf_render_state = None
        self.atualizar_preview_pagina_nf()

    def remover_pagina_nf(self):
        sel = self.tree_nf.selection()
        if not sel:
            return
        idx = self.tree_nf.index(sel[0])
        del self.paginas_nf[idx]
        self.nf_render_state = None
        prox_sel = [min(idx, len(self.paginas_nf) - 1)] if self.paginas_nf else None
        self.atualizar_tree_nf(selecionar_indices=prox_sel)

    def limpar_lista_nf(self):
        if self.paginas_nf:
            self.paginas_nf.clear()
            self.atualizar_tree_nf()

    def alterar_zoom_nf(self, delta: float, resetar: bool = False):
        self.nf_zoom_fator = 1.0 if resetar else max(0.5, min(3.0, self.nf_zoom_fator + delta))
        self.lbl_nf_zoom.config(text=f"{int(round(self.nf_zoom_fator * 100))}%")
        self.nf_render_state = None
        self._renderizar_imagem_no_canvas_nf()

    def _renderizar_imagem_no_canvas_nf(self):
        self._nf_resize_after_id = None
        if self.nf_pil_original is None or not self.canvas_nf_preview.winfo_exists():
            return

        cw = max(300, self.canvas_nf_preview.winfo_width() - 16)
        ch = max(300, self.canvas_nf_preview.winfo_height() - 16)
        state_atual = (id(self.nf_pil_original), cw, ch, self.nf_zoom_fator)
        if self.nf_render_state == state_atual:
            return
        self.nf_render_state = state_atual
        self._nf_empty_size = None

        img_w, img_h = self.nf_pil_original.size
        escala_final = min(cw / img_w, ch / img_h) * self.nf_zoom_fator
        novo_w = max(1, int(img_w * escala_final))
        novo_h = max(1, int(img_h * escala_final))

        img_redim = self.nf_pil_original.resize((novo_w, novo_h), PILImage.Resampling.BILINEAR)
        self.nf_preview_photo = ImageTk.PhotoImage(img_redim)

        self.canvas_nf_preview.delete("all")
        pos_x = max(8, (cw - novo_w) // 2 + 8)
        self.canvas_nf_preview.create_image(pos_x, 8, anchor="nw", image=self.nf_preview_photo)
        self.canvas_nf_preview.configure(scrollregion=(0, 0, max(cw + 16, novo_w + 16), max(ch + 16, novo_h + 16)))

    def atualizar_preview_pagina_nf(self, _event=None):
        sel = self.tree_nf.selection()
        if not sel:
            return
        idx = self.tree_nf.index(sel[0])
        if not (0 <= idx < len(self.paginas_nf)):
            return

        info = self.paginas_nf[idx]
        caminho, pag_idx, rot = info["arquivo"], info["pagina_idx"], info["rotacao"]
        origem = info.get("origem", "NF")
        chave_atual = (caminho, pag_idx)

        self.lbl_nf_preview_info.config(
            text=f"Posição {idx + 1}/{len(self.paginas_nf)}  •  [{origem}] {os.path.basename(caminho)} (Pág. {pag_idx + 1} • Rotação: {rot}°)"
        )

        pil_render = self.nf_preview_cache.get(chave_atual)
        if pil_render is not None:
            self.nf_preview_cache.move_to_end(chave_atual)
        else:
            if fitz is not None:
                with suppress(Exception):
                    with fitz.open(caminho) as doc:
                        pix = doc.load_page(pag_idx).get_pixmap(
                            matrix=fitz.Matrix(2.2, 2.2),
                            colorspace=fitz.csRGB,
                            alpha=False,
                        )
                        pil_render = PILImage.frombytes("RGB", (pix.width, pix.height), pix.samples)
            elif pdfium is not None:
                with suppress(Exception):
                    pdf = pdfium.PdfDocument(caminho)
                    try:
                        page = pdf[pag_idx]
                        try:
                            pil_render = page.render(scale=2.2).to_pil()
                        finally:
                            page.close()
                    finally:
                        pdf.close()

            if pil_render is not None:
                self.nf_preview_cache[chave_atual] = pil_render
                if len(self.nf_preview_cache) > NF_PREVIEW_CACHE_MAX:
                    self.nf_preview_cache.popitem(last=False)

        if pil_render is not None:
            self.txt_nf_fallback.grid_forget()
            self.canvas_nf_preview.grid(row=1, column=0, sticky="nsew")
            self.nf_pil_original = pil_render.rotate(-rot, expand=True) if rot else pil_render
            self.nf_render_state = None
            self._renderizar_imagem_no_canvas_nf()
            return

        self.nf_pil_original = None
        self.nf_preview_photo = None
        self.nf_render_state = None
        self.canvas_nf_preview.grid_forget()
        self.txt_nf_fallback.grid(row=1, column=0, sticky="nsew")

        resumo_texto = ""
        if HAS_PYPDF:
            with suppress(Exception):
                resumo_texto = (pypdf.PdfReader(caminho).pages[pag_idx].extract_text() or "").strip()

        info_str = (
            f"POSIÇÃO NO PDF FINAL: {idx + 1}ª página   |   ORIGEM: {origem}\n"
            f"ARQUIVO: {os.path.basename(caminho)}\n"
            f"PÁGINA ORIGINAL: {pag_idx + 1}   |   ROTAÇÃO: {rot}°\n"
            f"{'=' * 64}\n\n"
            f"{resumo_texto or '(Página digitalizada como imagem. Instale pymupdf ou pypdfium2 para visualizar a imagem do PDF aqui.)'}"
        )
        self.txt_nf_fallback.config(state="normal")
        self.txt_nf_fallback.delete("1.0", "end")
        self.txt_nf_fallback.insert("1.0", info_str)
        self.txt_nf_fallback.config(state="disabled")

    # --------------------------------------------------------------------------
    # DEMAIS MÉTODOS DO MÓDULO DE CAP
    # --------------------------------------------------------------------------
    def gerar_nome_padrao_arquivo(self, extensao):
        nf_limpa = RE_NON_ALNUM.sub("", self.nota_fiscal.get().strip())
        nf_parte = f"NF{nf_limpa}" if nf_limpa else "NF00000"

        match_data = RE_DATA_FLEX.search(self.data_ensaio.get().strip())
        data_parte = f"{match_data.group(1)}-{match_data.group(2)}-{match_data.group(3)[-2:]}" if match_data else "00-00-00"
        return f"RELATÓRIO COMPLETO DE CAP - {nf_parte} - {data_parte}{extensao}"

    def limpar_todas_fotos(self):
        if not any(self.imagens_selecionadas.values()):
            return
        if not messagebox.askyesno("Limpar Fotos", "Deseja remover todas as fotos carregadas?"):
            return
        for quadro in QUADROS_CONFIG:
            self.limpar_foto(quadro["key"])

    def limpar_tudo_novo_documento(self):
        if not messagebox.askyesno(
            "Novo Documento",
            "Deseja limpar todas as fotos, PDFs de NF/Ensaios e dados de NF/Certificado/Data para iniciar um novo documento?\n\n(A Planilha Modelo, a Capa e os padrões visuais permanecem salvos.)",
        ):
            return

        for quadro in QUADROS_CONFIG:
            self.limpar_foto(quadro["key"])

        self.nf_pdf_path.set("")
        self.resultados_pdf_path.set("")
        self.data_ensaio.set("")
        self.nota_fiscal.set("")
        self.certificado.set("")
        self._ultimos_caminhos_pdf["NF"] = ""
        self._ultimos_caminhos_pdf["Ensaios"] = ""
        self.limpar_lista_nf()

        capa_fixa = self.capa_pdf_path.get().strip()
        if capa_fixa and os.path.exists(capa_fixa):
            self._carregar_capa_por_caminho(capa_fixa, salvar_config=False)

    @staticmethod
    def _extrair_texto_pdf_pypdf(caminho_pdf: str) -> str:
        if not HAS_PYPDF:
            return ""
        partes = []
        with suppress(Exception):
            reader = pypdf.PdfReader(caminho_pdf)
            for page in reader.pages:
                t = page.extract_text()
                if t:
                    partes.append(t)
        return "\n".join(partes)

    @staticmethod
    def _extrair_texto_pdf_plumber(caminho_pdf: str) -> str:
        if pdfplumber is None:
            return ""
        partes = []
        with suppress(Exception):
            with pdfplumber.open(caminho_pdf) as pdf:
                for page in pdf.pages:
                    t = page.extract_text()
                    if t:
                        partes.append(t)
                    for table in page.extract_tables():
                        for row in table:
                            linha_t = " ".join(str(c or "").strip() for c in row if c)
                            if linha_t:
                                partes.append(linha_t)
        return "\n".join(partes)

    @staticmethod
    def _extrair_metadados_texto_ensaio(texto_busca: str, nf_atual: str = ""):
        """Extrai (nf, certificado, data) de uma string de texto do PDF de ensaio."""
        datas_invalidas = set(RE_DATAS_ENSAIO_PDF[2].findall(texto_busca))

        nf_encontrada = ""
        for m_nf in RE_NF_PDF.finditer(texto_busca):
            cand_nf = m_nf.group(1).strip(" .-/")
            if cand_nf and cand_nf not in datas_invalidas and any(c.isdigit() for c in cand_nf):
                nf_encontrada = cand_nf
                break

        nf_ref = nf_encontrada or nf_atual

        def _eh_cert_valido(val: str) -> bool:
            v = val.strip(" .:-/")
            if len(v) < 2 or not any(c.isdigit() for c in v):
                return False
            if v == nf_ref or v in datas_invalidas:
                return False
            return not v.upper().startswith(PREFIXOS_NORMA_IGNORAR)

        cert_encontrado = ""
        for match_cert in RE_CERT_PDF.finditer(texto_busca):
            val = match_cert.group(1).strip(" .:-/")
            if _eh_cert_valido(val):
                cert_encontrado = val
                break

        if not cert_encontrado and nf_ref:
            pos_nf = texto_busca.find(nf_ref)
            if pos_nf != -1:
                trecho_proximo = texto_busca[max(0, pos_nf - 300) : min(len(texto_busca), pos_nf + 300)]
                cert_encontrado = next(
                    (c.strip(" .:-/") for c in RE_CERT_FALLBACK.findall(trecho_proximo) if _eh_cert_valido(c)),
                    "",
                )

        if not cert_encontrado:
            cert_encontrado = next(
                (c.strip(" .:-/") for c in RE_CERT_FALLBACK.findall(texto_busca) if _eh_cert_valido(c)),
                "",
            )

        data_encontrada = ""
        for padrao in RE_DATAS_ENSAIO_PDF:
            match_data = padrao.search(texto_busca)
            if match_data:
                data_encontrada = RE_SEPARADOR_DATA.sub("/", match_data.group(1).strip())
                break

        return nf_encontrada, cert_encontrado, data_encontrada

    def extrair_dados_do_pdf_ensaio(self, caminho_pdf):
        if not caminho_pdf or not os.path.exists(caminho_pdf):
            return

        with suppress(Exception):
            nome_arq = os.path.splitext(os.path.basename(caminho_pdf))[0]
            nf_atual = self.nota_fiscal.get().strip()

            texto_pypdf = self._extrair_texto_pdf_pypdf(caminho_pdf)
            nf_val, cert_val, data_val = self._extrair_metadados_texto_ensaio(
                f"{texto_pypdf}\n{nome_arq}",
                nf_atual=nf_atual,
            )

            if not (nf_val and cert_val and data_val) and pdfplumber is not None:
                texto_plumber = self._extrair_texto_pdf_plumber(caminho_pdf)
                if texto_plumber:
                    nf_p, cert_p, data_p = self._extrair_metadados_texto_ensaio(
                        f"{texto_pypdf}\n{texto_plumber}\n{nome_arq}",
                        nf_atual=nf_val or nf_atual,
                    )
                    nf_val = nf_val or nf_p
                    cert_val = cert_val or cert_p
                    data_val = data_val or data_p

            if nf_val:
                self.nota_fiscal.set(nf_val)
            if cert_val:
                self.certificado.set(cert_val)
            if data_val:
                self.data_ensaio.set(data_val)

        if not self.certificado.get().strip() or not self.nota_fiscal.get().strip() or not self.data_ensaio.get().strip():
            self.ler_cabecalho_planilha()

    def _carregar_planilha_por_caminho(self, caminho: str, silencioso: bool = False, salvar_config: bool = True):
        self._ultimo_caminho_planilha = caminho
        self.planilha_path.set(caminho)
        try:
            wb = openpyxl.load_workbook(caminho, read_only=True)
            nomes = list(wb.sheetnames)
            wb.close()
            self.aba_destino = ABA_DESTINO_PADRAO if ABA_DESTINO_PADRAO in nomes else nomes[0]
            self.ler_cabecalho_planilha()
            if salvar_config:
                self._salvar_configuracoes()
        except Exception as e:
            if not silencioso:
                messagebox.showerror("Erro", f"Não foi possível abrir a planilha:\n{e}")

    def _carregar_nf_por_caminho(self, caminho: str):
        self._ultimos_caminhos_pdf["NF"] = caminho
        self.nf_pdf_path.set(caminho)
        self._carregar_paginas_de_arquivo_nf(caminho, origem="NF", substituir_origem=True)

    def _carregar_capa_por_caminho(self, caminho: str, salvar_config: bool = True):
        self._ultimos_caminhos_pdf["Capa"] = caminho
        self.capa_pdf_path.set(caminho)
        self._carregar_paginas_de_arquivo_nf(caminho, origem="Capa", substituir_origem=True)
        if salvar_config:
            self._salvar_configuracoes()

    def _carregar_resultados_por_caminho(self, caminho: str):
        self._ultimos_caminhos_pdf["Ensaios"] = caminho
        self.resultados_pdf_path.set(caminho)
        self.extrair_dados_do_pdf_ensaio(caminho)
        self._carregar_paginas_de_arquivo_nf(caminho, origem="Ensaios", substituir_origem=True)

    def selecionar_planilha(self):
        caminho = filedialog.askopenfilename(title="Selecione a planilha modelo", filetypes=[("Planilhas Excel", "*.xlsx")])
        if caminho:
            self._carregar_planilha_por_caminho(caminho)

    def selecionar_nf_pdf(self):
        caminho = filedialog.askopenfilename(title="Selecione o PDF da Nota Fiscal", filetypes=[("Arquivos PDF", "*.pdf")])
        if caminho:
            self._carregar_nf_por_caminho(caminho)

    def selecionar_capa_pdf(self):
        caminho = filedialog.askopenfilename(title="Selecione o PDF de Capa", filetypes=[("Arquivos PDF", "*.pdf")])
        if caminho:
            self._carregar_capa_por_caminho(caminho)

    def selecionar_resultados_pdf(self):
        caminho = filedialog.askopenfilename(title="Selecione o PDF com Resultados de Ensaios", filetypes=[("Arquivos PDF", "*.pdf")])
        if caminho:
            self._carregar_resultados_por_caminho(caminho)

    def _reler_cabecalho_manual(self):
        caminho = self.planilha_path.get().strip()
        if not caminho or not os.path.exists(caminho):
            messagebox.showinfo("Planilha não selecionada", "Selecione uma planilha modelo (.xlsx) primeiro para ler o cabeçalho.")
            return
        self.data_ensaio.set("")
        self.nota_fiscal.set("")
        self.certificado.set("")
        self.ler_cabecalho_planilha()

    def ler_cabecalho_planilha(self):
        caminho = self.planilha_path.get().strip()
        if not caminho or not os.path.exists(caminho):
            return
        with suppress(Exception):
            wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
            aba = self.aba_destino if self.aba_destino in wb.sheetnames else (
                ABA_DESTINO_PADRAO if ABA_DESTINO_PADRAO in wb.sheetnames else wb.sheetnames[0]
            )
            self.aba_destino = aba
            ws = wb[aba]
            c3 = str(ws["C3"].value or "")
            c4 = str(ws["C4"].value or "")
            c5 = str(ws["C5"].value or "")
            wb.close()
            for var, bruto in ((self.data_ensaio, c3), (self.nota_fiscal, c4), (self.certificado, c5)):
                if not var.get().strip():
                    val = bruto.split(":", 1)[1].strip() if ":" in bruto else bruto.strip()
                    if val:
                        var.set(val)

    def _aplicar_lote_fotos(self, arquivos):
        """Distribui uma lista de imagens usando identificação visual automática + palavras-chave."""
        imagens = [a for a in sorted(arquivos) if a.lower().endswith(EXTENSOES_IMAGEM)]
        if not imagens:
            return
        alocados, _ = _classificar_lote_fotos_inteligente(imagens, self.referencias_visuais)
        for key, arq in alocados.items():
            self.definir_foto(key, arq)

    def carregar_lote_fotos(self):
        arquivos = filedialog.askopenfilenames(
            title="Selecione as fotos dos ensaios",
            filetypes=[("Imagens", "*.jpg *.jpeg *.png *.bmp *.webp")],
        )
        if not arquivos:
            return
        self._aplicar_lote_fotos(arquivos)

    def ao_soltar_arquivo_externo(self, event, key):
        caminhos = [c for c in _extrair_caminhos_dnd(event.data) if c.lower().endswith(EXTENSOES_IMAGEM)]
        if not caminhos:
            return
        if len(caminhos) > 1:
            self._aplicar_lote_fotos(caminhos)
        else:
            self.definir_foto(key, caminhos[0])

    def selecionar_foto_individual(self, key):
        arquivo = filedialog.askopenfilename(
            title="Selecione a imagem para este quadro",
            filetypes=[("Imagens", "*.jpg *.jpeg *.png *.bmp *.webp")],
        )
        if arquivo:
            self.definir_foto(key, arquivo)

    def definir_foto(self, key, caminho, rotacao: int = 0):
        self.imagens_selecionadas[key] = caminho
        self.rotacoes_fotos[key] = rotacao % 360
        self.thumbnails_base.pop(key, None)
        self._thumb_render_sizes.pop(key, None)
        self._atualizar_miniatura_foto(key)

    def rotacionar_foto(self, key, angulo: int = 90):
        """Gira a foto do quadro selecionado em +90° (horário) ou -90° (anti-horário) usando a miniatura em cache."""
        caminho = self.imagens_selecionadas.get(key)
        if not caminho or not os.path.exists(caminho):
            return
        self.rotacoes_fotos[key] = (self.rotacoes_fotos.get(key, 0) + angulo) % 360
        self._thumb_render_sizes.pop(key, None)
        self._atualizar_miniatura_foto(key)

    def _obter_dimensoes_preview_quadro(self, key):
        """Retorna as dimensões úteis atuais da área de prévia do quadro."""
        lbl = self.preview_labels[key]
        w = lbl.winfo_width()
        h = lbl.winfo_height()
        if w < 40 or h < 40:
            box = self.preview_boxes[key]
            w = max(w, box.winfo_width() - 2)
            h = max(h, box.winfo_height() - 2)
        if w < 40:
            w = 340 if self.layout_fotos == "3x2" else 520
        if h < 40:
            h = max(130, PREVIEW_MIN_H_3X2) if self.layout_fotos == "3x2" else PREVIEW_MIN_H_2X3
        return max(100, w - 6), max(80, h - 6)

    def _atualizar_miniatura_foto(self, key, somente_se_mudou_tamanho: bool = False):
        caminho = self.imagens_selecionadas.get(key)
        rot = self.rotacoes_fotos.get(key, 0)
        if not caminho:
            self.limpar_foto(key)
            return

        alvo_w, alvo_h = self._obter_dimensoes_preview_quadro(key)
        if somente_se_mudou_tamanho:
            ultimo = self._thumb_render_sizes.get(key)
            if ultimo and abs(ultimo[0] - alvo_w) < 4 and abs(ultimo[1] - alvo_h) < 4 and ultimo[2] == rot:
                return

        nome_curto = os.path.basename(caminho)
        sufixo_rot = f" ({rot}°)" if rot else ""
        limite_chars = 36 if self.layout_fotos == "3x2" else 52
        if sufixo_rot:
            limite_chars -= len(sufixo_rot)
        if len(nome_curto) > limite_chars:
            nome_curto = nome_curto[: max(12, limite_chars - 3)] + "..."
        self.filename_labels[key].config(text=f"{nome_curto}{sufixo_rot}", fg=UI_COLORS["text_muted"])

        try:
            img_base = self.thumbnails_base.get(key)
            if img_base is None:
                with PILImage.open(caminho) as img:
                    img_corrigida = ImageOps.exif_transpose(img)
                    img_corrigida.thumbnail((THUMB_BASE_MAX, THUMB_BASE_MAX), PILImage.Resampling.LANCZOS)
                    img_base = img_corrigida.copy()
                self.thumbnails_base[key] = img_base

            img_rot = img_base.rotate(-rot, expand=True) if rot else img_base
            img_exib = ImageOps.contain(img_rot, (alvo_w, alvo_h), method=PILImage.Resampling.LANCZOS)
            tk_img = ImageTk.PhotoImage(img_exib)

            self.thumbnails[key] = tk_img
            self._thumb_render_sizes[key] = (alvo_w, alvo_h, rot)
            self.preview_labels[key].config(image=tk_img, text="", bg="#090E1A", cursor="fleur")
            self.card_status_badges[key].config(
                text=f"✓ OK{sufixo_rot}",
                bg=UI_COLORS["ok_bg"],
                fg=UI_COLORS["ok_fg"],
            )
            self.card_frames[key].config(highlightbackground=UI_COLORS["ok_border"])
        except Exception:
            self.preview_labels[key].config(image="", text="Erro ao carregar imagem", bg=UI_COLORS["danger_bg"], fg=UI_COLORS["danger_fg"])
            self.card_status_badges[key].config(text="Erro", bg=UI_COLORS["danger_bg"], fg=UI_COLORS["danger_fg"])

        if not somente_se_mudou_tamanho:
            self._agendar_atualizacao_status()

    def limpar_foto(self, key):
        self.imagens_selecionadas[key] = None
        self.rotacoes_fotos[key] = 0
        self.thumbnails_base.pop(key, None)
        self.thumbnails.pop(key, None)
        self._thumb_render_sizes.pop(key, None)
        self.filename_labels[key].config(text="Nenhum arquivo selecionado", fg=UI_COLORS["text_hint"])
        self.preview_labels[key].config(
            image="",
            text="🖼\nClique ou arraste para adicionar foto",
            bg=UI_COLORS["drop_bg"],
            fg=UI_COLORS["text_muted"],
            cursor="hand2",
        )
        self.card_status_badges[key].config(
            text="Pendente",
            bg=UI_COLORS["pending_bg"],
            fg=UI_COLORS["pending_fg"],
        )
        self.card_frames[key].config(highlightbackground=UI_COLORS["border"])
        self._agendar_atualizacao_status()

    def _ao_clicar_preview(self, _event, key):
        if self.imagens_selecionadas[key]:
            self.iniciar_arrasto_interno(key)
        else:
            self.selecionar_foto_individual(key)

    def _identificar_card_sob_cursor(self, x_root: int, y_root: int):
        widget = self.root.winfo_containing(x_root, y_root)
        if widget is None:
            return None
        w_str = str(widget)
        for k, card in self.card_frames.items():
            if widget == card or w_str.startswith(f"{card}."):
                return k
        return None

    def _limpar_destaque_arrasto(self):
        for k, card in self.card_frames.items():
            borda = UI_COLORS["ok_border"] if self.imagens_selecionadas.get(k) else UI_COLORS["border"]
            card.config(highlightbackground=borda, highlightthickness=1)
        self._drag_hover_key = None

    def iniciar_arrasto_interno(self, key):
        if self.imagens_selecionadas[key]:
            self.drag_source_key = key
            self.card_frames[key].config(highlightbackground=UI_COLORS["primary_text"], highlightthickness=2)

    def _ao_arrastar_interno_motion(self, event):
        if not self.drag_source_key:
            return
        alvo = self._identificar_card_sob_cursor(event.x_root, event.y_root)
        if alvo == self._drag_hover_key:
            return
        self._limpar_destaque_arrasto()
        self.card_frames[self.drag_source_key].config(highlightbackground=UI_COLORS["primary_text"], highlightthickness=2)
        if alvo and alvo != self.drag_source_key:
            self.card_frames[alvo].config(highlightbackground=UI_COLORS["drop_highlight"], highlightthickness=2)
            self._drag_hover_key = alvo

    def soltar_arrasto_interno(self, event):
        if not self.drag_source_key:
            return
        source_key = self.drag_source_key
        self.drag_source_key = None
        self._limpar_destaque_arrasto()

        target_key = self._identificar_card_sob_cursor(event.x_root, event.y_root)
        if not target_key or source_key == target_key:
            return

        img_source = self.imagens_selecionadas[source_key]
        img_target = self.imagens_selecionadas[target_key]
        rot_source = self.rotacoes_fotos.get(source_key, 0)
        rot_target = self.rotacoes_fotos.get(target_key, 0)
        base_source = self.thumbnails_base.pop(source_key, None)
        base_target = self.thumbnails_base.pop(target_key, None)

        for dest_key, img_val, rot_val, base_val in (
            (target_key, img_source, rot_source, base_source),
            (source_key, img_target, rot_target, base_target),
        ):
            self._thumb_render_sizes.pop(dest_key, None)
            if img_val:
                self.imagens_selecionadas[dest_key] = img_val
                self.rotacoes_fotos[dest_key] = rot_val
                if base_val is not None:
                    self.thumbnails_base[dest_key] = base_val
                self._atualizar_miniatura_foto(dest_key)
            else:
                self.limpar_foto(dest_key)

    def iniciar_processamento_async(self, salvar_pdf):
        caminho_origem = self.planilha_path.get().strip()
        if not caminho_origem or not os.path.exists(caminho_origem):
            messagebox.showwarning("Atenção", "Selecione uma planilha modelo válida primeiro.")
            self._selecionar_aba(0)
            return

        extensao = ".pdf" if salvar_pdf else ".xlsx"
        tipo_arquivo = [("Arquivo PDF", "*.pdf")] if salvar_pdf else [("Planilhas Excel", "*.xlsx")]
        caminho_destino = filedialog.asksaveasfilename(
            title="Salvar arquivo gerado",
            defaultextension=extensao,
            initialfile=self.gerar_nome_padrao_arquivo(extensao),
            filetypes=tipo_arquivo,
        )
        if not caminho_destino:
            return

        self.janela_progresso = criar_modal_progresso(
            self.root,
            "Processando...",
            "Gerando PDF completo, por favor aguarde..." if salvar_pdf else "Gerando planilha Excel, por favor aguarde...",
            largura=390,
        )

        snapshot = {
            "caminho_origem": caminho_origem,
            "aba": self.aba_destino,
            "data_ensaio": self.data_ensaio.get().strip(),
            "nota_fiscal": self.nota_fiscal.get().strip(),
            "certificado": self.certificado.get().strip(),
            "nf_pdf_path": self.nf_pdf_path.get().strip(),
            "capa_pdf_path": self.capa_pdf_path.get().strip(),
            "resultados_pdf_path": self.resultados_pdf_path.get().strip(),
            "imagens": dict(self.imagens_selecionadas),
            "rotacoes": dict(self.rotacoes_fotos),
            "paginas_nf": [dict(p) for p in self.paginas_nf],
        }
        threading.Thread(
            target=self.gerar_arquivo_thread,
            args=(caminho_destino, salvar_pdf, snapshot),
            daemon=True,
        ).start()

    @staticmethod
    def _definir_texto_quadro_excel(ws, coords, texto):
        """Escreve ou limpa texto no quadro (coords 0-based do TwoCellAnchor) respeitando células mescladas."""
        c1, r1, c2, r2 = coords
        min_col, min_row = c1 + 1, r1 + 1
        max_col, max_row = c2, r2

        alvo_row, alvo_col = min_row, min_col
        possui_mescla_sobreposta = False

        for rng in ws.merged_cells.ranges:
            if not (rng.max_col < min_col or rng.min_col > max_col or rng.max_row < min_row or rng.min_row > max_row):
                possui_mescla_sobreposta = True
                if rng.min_col <= min_col <= rng.max_col and rng.min_row <= min_row <= rng.max_row:
                    alvo_row, alvo_col = rng.min_row, rng.min_col
                    break

        if texto and not possui_mescla_sobreposta:
            ws.merge_cells(
                start_row=min_row,
                start_column=min_col,
                end_row=max_row,
                end_column=max_col,
            )

        celula = ws.cell(row=alvo_row, column=alvo_col)
        if texto:
            celula.value = texto
            fonte_atual = celula.font
            celula.font = Font(
                name=(fonte_atual.name if fonte_atual and fonte_atual.name else "Calibri"),
                size=11,
                bold=True,
                color="595959",
            )
            celula.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            celula.value = None

    @staticmethod
    def _obter_rotacao_original_pagina(page_obj) -> int:
        """Obtém a rotação efetiva (/Rotate) da página, inclusive se herdada do nó /Pages pai."""
        obj = page_obj
        visitados = set()
        while obj is not None:
            obj_id = id(obj)
            if obj_id in visitados:
                break
            visitados.add(obj_id)
            with suppress(Exception):
                if "/Rotate" in obj:
                    val = obj["/Rotate"]
                    if hasattr(val, "get_object"):
                        val = val.get_object()
                    return int(val) % 360
            parent = obj.get("/Parent") if hasattr(obj, "get") else None
            obj = parent.get_object() if hasattr(parent, "get_object") else parent
        return 0

    @classmethod
    def _obter_dimensoes_referencia_pdf(cls, caminhos_referencia):
        """Obtém largura e altura (em pontos PDF) das páginas padrão do relatório (ex: A4)."""
        for caminho in caminhos_referencia:
            if caminho and os.path.exists(caminho):
                with suppress(Exception):
                    reader = pypdf.PdfReader(caminho)
                    if reader.pages:
                        p = reader.pages[0]
                        rot = cls._obter_rotacao_original_pagina(p)
                        box = p.cropbox if getattr(p, "cropbox", None) is not None else p.mediabox
                        w = float(box.width)
                        h = float(box.height)
                        if rot in (90, 270):
                            w, h = h, w
                        if w > 0 and h > 0:
                            return w, h
        return A4_WIDTH_PT, A4_HEIGHT_PT

    @classmethod
    def _normalizar_pagina_nf(
        cls,
        page_obj,
        target_w: float,
        target_h: float,
        rotacao: int = 0,
        respeitar_orientacao_pagina: bool = False,
    ):
        """
        Ajusta proporcionalmente e centraliza uma página PDF em uma folha A4 (target_w x target_h),
        aplicando a rotação original (inclusive herdada) + rotação escolhida pelo usuário diretamente
        na matriz de transformação para garantir que a página fique exatamente na posição deixada na prévia.
        """
        rot_usuario = int(rotacao or 0) % 360
        try:
            rot_orig = cls._obter_rotacao_original_pagina(page_obj)
            rot_total = (rot_orig + rot_usuario) % 360

            box = page_obj.cropbox if getattr(page_obj, "cropbox", None) is not None else page_obj.mediabox
            orig_w = float(box.width)
            orig_h = float(box.height)
            if orig_w <= 0 or orig_h <= 0:
                box = page_obj.mediabox
                orig_w = float(box.width)
                orig_h = float(box.height)

            if orig_w <= 0 or orig_h <= 0:
                if rot_usuario:
                    page_obj.rotate(rot_usuario)
                return page_obj

            cx = float(box.left) + orig_w / 2.0
            cy = float(box.bottom) + orig_h / 2.0

            vis_w, vis_h = (orig_h, orig_w) if rot_total in (90, 270) else (orig_w, orig_h)

            dest_w, dest_h = target_w, target_h
            if respeitar_orientacao_pagina:
                menor_lado = min(target_w, target_h)
                maior_lado = max(target_w, target_h)
                dest_w, dest_h = (maior_lado, menor_lado) if vis_w > vis_h else (menor_lado, maior_lado)

            escala = min(dest_w / vis_w, dest_h / vis_h)

            if hasattr(pypdf, "PageObject") and hasattr(pypdf, "Transformation"):
                nova_pag = pypdf.PageObject.create_blank_page(width=dest_w, height=dest_h)
                transf = (
                    pypdf.Transformation()
                    .translate(tx=-cx, ty=-cy)
                    .rotate(-rot_total)
                    .scale(sx=escala, sy=escala)
                    .translate(tx=dest_w / 2.0, ty=dest_h / 2.0)
                )
                if hasattr(nova_pag, "merge_transformed_page"):
                    nova_pag.merge_transformed_page(page_obj, transf)
                    return nova_pag

            if rot_usuario:
                page_obj.rotate(rot_usuario)
            if hasattr(page_obj, "scale_to"):
                page_obj.scale_to(width=dest_w, height=dest_h)
            return page_obj
        except Exception:
            with suppress(Exception):
                if rot_usuario:
                    page_obj.rotate(rot_usuario)
            return page_obj

    def gerar_arquivo_thread(self, caminho_destino, salvar_pdf, snapshot):
        temp_dir = tempfile.mkdtemp(prefix="cap_relatorio_")
        wb = None
        try:
            caminho_origem = snapshot["caminho_origem"]
            aba = snapshot["aba"]
            imagens_snap = snapshot["imagens"]
            rotacoes_snap = snapshot["rotacoes"]
            paginas_nf_snap = snapshot["paginas_nf"]

            tarefas_fotos = [
                (idx, q["key"], imagens_snap[q["key"]], rotacoes_snap.get(q["key"], 0), q["coords"], temp_dir)
                for idx, q in enumerate(QUADROS_CONFIG)
                if imagens_snap.get(q["key"]) and os.path.exists(imagens_snap[q["key"]])
            ]

            fotos_prontas = []
            if tarefas_fotos:
                workers = min(len(tarefas_fotos), max(2, os.cpu_count() or 4))
                with ThreadPoolExecutor(max_workers=workers) as pool:
                    fut_fotos = [pool.submit(_preparar_foto_para_excel, t) for t in tarefas_fotos]
                    wb = openpyxl.load_workbook(caminho_origem)
                    fotos_prontas = [f.result() for f in fut_fotos]
            else:
                wb = openpyxl.load_workbook(caminho_origem)

            if aba not in wb.sheetnames:
                if ABA_DESTINO_PADRAO in wb.sheetnames:
                    aba = ABA_DESTINO_PADRAO
                else:
                    aba = wb.sheetnames[0]
            ws = wb[aba]

            if ws._images:
                logo_path = os.path.join(temp_dir, "logo_cabecalho.png")
                with open(logo_path, "wb") as f:
                    f.write(ws._images[0]._data())
                ws._images[0].ref = logo_path
                ws._images = [ws._images[0]]

            ws["C3"].value = f"DATA DE ENSAIO: {snapshot['data_ensaio']}"
            ws["C4"].value = f"NOTA FISCAL: {snapshot['nota_fiscal']}"
            ws["C5"].value = f"CERTIFICADO DE ENSAIO: {snapshot['certificado']}"

            chaves_com_foto = {t[1] for t in tarefas_fotos}
            for quadro in QUADROS_CONFIG:
                if quadro["key"] in chaves_com_foto:
                    self._definir_texto_quadro_excel(ws, quadro["coords"], None)
                else:
                    self._definir_texto_quadro_excel(ws, quadro["coords"], TEXTO_SEM_FOTO)

            for temp_jpg, (c1, r1, c2, r2) in fotos_prontas:
                xl_img = XLImage(temp_jpg)
                anchor = TwoCellAnchor()
                anchor.editAs = "twoCell"
                anchor._from = AnchorMarker(col=c1, colOff=12700, row=r1, rowOff=12700)
                anchor.to = AnchorMarker(col=c2, colOff=-12700, row=r2, rowOff=-12700)
                xl_img.anchor = anchor
                ws.add_image(xl_img)

            if salvar_pdf:
                temp_xlsx = os.path.join(temp_dir, "temp_excel.xlsx")
                wb.save(temp_xlsx)
                temp_fotos_pdf = os.path.join(temp_dir, "temp_fotos.pdf")

                convertido, erro_excel = converter_aba_xlsx_para_pdf(temp_xlsx, aba, temp_fotos_pdf)
                if not convertido:
                    self.root.after(0, self.janela_progresso.destroy)
                    self.root.after(0, lambda: messagebox.showerror(
                        "Erro de Conversão",
                        f"Não foi possível converter o relatório para PDF.\n\nDetalhe técnico:\n{erro_excel[:600]}",
                    ))
                    return

                if HAS_PYPDF:
                    writer = pypdf.PdfWriter()
                    capa_path = snapshot["capa_pdf_path"]
                    resultados_path = snapshot["resultados_pdf_path"]

                    target_w, target_h = self._obter_dimensoes_referencia_pdf(
                        (temp_fotos_pdf, capa_path, resultados_path)
                    )

                    if paginas_nf_snap:
                        self._adicionar_paginas_nf_ao_writer(
                            writer,
                            paginas_nf_snap,
                            target_w,
                            target_h,
                            respeitar_orientacao_pagina=True,
                        )
                    else:
                        nf_path = snapshot["nf_pdf_path"]
                        for pdf_fallback in (nf_path, capa_path, resultados_path):
                            if pdf_fallback and os.path.exists(pdf_fallback):
                                reader_fb = pypdf.PdfReader(pdf_fallback)
                                for page_obj in reader_fb.pages:
                                    page_ajustada = self._normalizar_pagina_nf(
                                        page_obj,
                                        target_w,
                                        target_h,
                                        rotacao=0,
                                        respeitar_orientacao_pagina=True,
                                    )
                                    writer.add_page(page_ajustada)

                    writer.append(temp_fotos_pdf)
                    with open(caminho_destino, "wb") as out_pdf:
                        writer.write(out_pdf)
                    writer.close()
                else:
                    shutil.copy(temp_fotos_pdf, caminho_destino)
            else:
                wb.save(caminho_destino)

            self.root.after(0, self.janela_progresso.destroy)
            self.root.after(0, lambda: messagebox.showinfo("Sucesso", f"Arquivo gerado com sucesso em:\n{caminho_destino}"))

        except Exception as e:
            self.root.after(0, self.janela_progresso.destroy)
            err_msg = traceback.format_exc()
            self.root.after(0, lambda: messagebox.showerror("Erro", f"Ocorreu um erro durante o processamento:\n{e}\n\n{err_msg[:500]}"))
        finally:
            if wb is not None:
                with suppress(Exception):
                    wb.close()
            shutil.rmtree(temp_dir, ignore_errors=True)


def iniciar(root, voltar_menu_callback=None):
    """Ponto de entrada integrado chamado pela Central Modular."""
    app = RelatorioCAPApp(root, voltar_menu_callback=voltar_menu_callback)
    root._modulo_ativo = app
    return app


def main():
    try:
        if HAS_DND and TkinterDnD is not None:
            try:
                root = TkinterDnD.Tk()
            except Exception:
                root = tk.Tk()
        else:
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