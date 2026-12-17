from __future__ import annotations

import ctypes
import json
import math
import os
import re
import subprocess
import sys
import tempfile
import traceback
import uuid
from contextlib import suppress
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# =============================================================================
# METADADOS LIDOS AUTOMATICAMENTE PELA CENTRAL MODULAR (CARD CINZA GRAFITE)
# =============================================================================
MODULO_INFO = {
    "nome": "Organizador de PDF",
    "descricao": "Organize, gire, duplique, extraia, junte e imprima páginas de arquivos PDF.",
    "cor": "#4B5563",
    "icone": "📄",
    "ordem": 20,
}

# =============================================================================
# DEPENDÊNCIAS SOB DEMANDA (SEGURAS PARA EXECUÇÃO EM ABA NA CENTRAL)
# =============================================================================
BIBLIOTECAS_OBRIGATORIAS = [
    ("fitz", "PyMuPDF"),
    ("PIL", "Pillow"),
]
if sys.platform == "win32":
    BIBLIOTECAS_OBRIGATORIAS.append(("win32print", "pywin32"))

fitz = None
Image = None
ImageOps = None
ImageTk = None
ImageWin = None
win32print = None
win32ui = None
win32gui = None
win32con = None

try:
    from tkinterdnd2 import DND_FILES
    HAS_DND = True
except Exception:
    DND_FILES = None
    HAS_DND = False

RE_DND_FILES = re.compile(r"\{([^}]+)\}|([^\s]+)")

# =============================================================================
# PALETA AZUL-ESCURO ALINHADA À CENTRAL MODULAR
# =============================================================================
CORES = {
    "bg_main": "#1B1F27",
    "bg_bar": "#14171E",
    "bg_card": "#222731",
    "bg_card_item": "#111827",
    "bg_card_hover": "#172033",
    "bg_card_sel": "#172554",
    "bg_preview": "#0B1120",
    "bg_input": "#14171E",
    "bg_input_dis": "#1C212B",
    "bg_btn": "#29303D",
    "bg_btn_hover": "#353E4F",
    "border": "#2F3646",
    "border_strong": "#3E4759",
    "border_sel": "#3B82F6",
    "fg_text": "#F8FAFC",
    "fg_sec": "#CBD5E1",
    "fg_muted": "#8B97AD",
    "accent": "#2563EB",
    "accent_hover": "#1D4ED8",
    "save": "#0F766E",
    "save_hover": "#0D9488",
    "print": "#1E40AF",
    "print_hover": "#1D4ED8",
    "danger": "#7F1D1D",
    "danger_hover": "#991B1B",
    "danger_fg": "#FECACA",
    "ok_fg": "#86EFAC",
    "info_fg": "#7DD3FC",
    "warn_fg": "#FDE68A",
    "err_fg": "#FCA5A5",
}


def _resolver_janela_pai(widget):
    if widget is None:
        return None
    with suppress(Exception):
        if widget.winfo_exists():
            return widget.winfo_toplevel()
    return None


def aplicar_barra_titulo_escura_windows(janela):
    if sys.platform != "win32" or not isinstance(janela, (tk.Tk, tk.Toplevel)):
        return
    with suppress(Exception):
        janela.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(janela.winfo_id()) or janela.winfo_id()
        valor = ctypes.c_int(1)
        for attr in (20, 19):
            if ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, attr, ctypes.byref(valor), ctypes.sizeof(valor)
            ) == 0:
                break


def obter_usuario_central() -> str:
    nome = os.environ.get("CENTRAL_USUARIO_NOME", "").strip()
    if nome:
        return nome
    with suppress(Exception):
        arq = Path(__file__).resolve().parent / "_usuario_ativo.json"
        if arq.is_file():
            dados = json.loads(arq.read_text(encoding="utf-8"))
            if isinstance(dados, dict):
                return str(dados.get("nome_completo") or "").strip()
    return ""


def garantir_bibliotecas_carregadas(parent=None) -> tuple[bool, str]:
    global fitz, Image, ImageOps, ImageTk, ImageWin, win32print, win32ui, win32gui, win32con
    pai = _resolver_janela_pai(parent)

    faltando = []
    for modulo, pacote in BIBLIOTECAS_OBRIGATORIAS:
        try:
            __import__(modulo)
        except Exception:
            faltando.append(pacote)

    if faltando:
        lista_str = ", ".join(faltando)
        instalar = messagebox.askyesno(
            "Bibliotecas faltando",
            f"Para abrir o módulo '{MODULO_INFO['nome']}', faltam estas bibliotecas no Python:\n\n"
            f"  {lista_str}\n\n"
            f"Python em uso:\n  {sys.executable}\n\n"
            f"Deseja instalar automaticamente agora?",
            parent=pai,
        )
        if not instalar:
            # Permite abrir mesmo sem pywin32 (usa fallback do Windows na impressão)
            obrigatorias_faltando = [p for p in faltando if p != "pywin32"]
            if obrigatorias_faltando:
                return False, f"Bibliotecas ausentes: {', '.join(obrigatorias_faltando)}"
        else:
            try:
                subprocess.check_call([sys.executable, "-m", "pip", "install", *faltando])
                messagebox.showinfo(
                    "Instalado",
                    "Bibliotecas instaladas com sucesso! O módulo vai abrir agora.",
                    parent=pai,
                )
            except Exception as erro:
                msg = (
                    f"Não foi possível instalar automaticamente.\n\n"
                    f"Abra o Prompt de Comando (CMD) e execute:\n"
                    f'"{sys.executable}" -m pip install {" ".join(faltando)}\n\n'
                    f"Detalhes: {erro}"
                )
                messagebox.showerror("Erro ao instalar", msg, parent=pai)
                return False, str(erro)

    try:
        import fitz as _fitz
        from PIL import Image as _Image, ImageOps as _ImageOps, ImageTk as _ImageTk

        fitz = _fitz
        Image = _Image
        ImageOps = _ImageOps
        ImageTk = _ImageTk

        if sys.platform == "win32":
            with suppress(Exception):
                from PIL import ImageWin as _ImageWin
                import win32con as _win32con
                import win32gui as _win32gui
                import win32print as _win32print
                import win32ui as _win32ui

                ImageWin = _ImageWin
                win32print = _win32print
                win32ui = _win32ui
                win32gui = _win32gui
                win32con = _win32con

        return True, ""
    except Exception as erro:
        return False, f"Erro ao importar dependências: {erro}"


# =============================================================================
# UTILITÁRIOS DE RENDERIZAÇÃO PDF, INTERVALOS E IMPRESSÃO WINDOWS
# =============================================================================
def _resample_lanczos():
    resampling = getattr(Image, "Resampling", Image)
    return getattr(resampling, "LANCZOS", getattr(Image, "ANTIALIAS", 1))


def _resample_bilinear():
    resampling = getattr(Image, "Resampling", Image)
    return getattr(resampling, "BILINEAR", 2)


def renderizar_pagina_pil(
    doc,
    page_idx: int,
    rotacao: int,
    largura_alvo: int,
    escala_cinza: bool = False,
    com_borda: bool = True,
):
    """Renderiza uma página do PDF em PIL.Image já rotacionada, com fundo branco preservado."""
    pagina = doc[page_idx]
    rect = pagina.rect
    maior_lado = max(rect.width, rect.height, 1.0)
    escala = max(0.1, float(largura_alvo) / maior_lado)

    cs = fitz.csGRAY if escala_cinza else fitz.csRGB
    pix = pagina.get_pixmap(matrix=fitz.Matrix(escala, escala), colorspace=cs, alpha=False)
    modo = "L" if escala_cinza else "RGB"
    img = Image.frombytes(modo, (pix.width, pix.height), pix.samples)
    if modo != "RGB":
        img = img.convert("RGB")

    rot = rotacao % 360
    if rot != 0:
        # PIL rotate usa sentido anti-horário; negativo = sentido horário
        img = img.rotate(-rot, expand=True)

    if com_borda:
        img = ImageOps.expand(img, border=1, fill=(51, 65, 85))
    return img


def renderizar_pagina_impressao_pil(doc, page_idx: int, rotacao: int, dpi: int, escala_cinza: bool):
    """Renderiza página em alta resolução (PIL RGB) para envio direto à impressora."""
    pagina = doc[page_idx]
    zoom = float(dpi) / 72.0
    cs = fitz.csGRAY if escala_cinza else fitz.csRGB
    pix = pagina.get_pixmap(matrix=fitz.Matrix(zoom, zoom), colorspace=cs, alpha=False)
    modo = "L" if escala_cinza else "RGB"
    img = Image.frombytes(modo, (pix.width, pix.height), pix.samples)
    if modo != "RGB":
        img = img.convert("RGB")

    rot = rotacao % 360
    if rot != 0:
        img = img.rotate(-rot, expand=True)
    return img


def interpretar_intervalo_paginas(texto: str, total: int) -> list[int]:
    """Converte '1-3, 5, 8-6' em índices 0-based respeitando a ordem digitada."""
    texto = texto.strip()
    if not texto:
        return []

    indices: list[int] = []
    partes = [p.strip() for p in texto.replace(";", ",").split(",") if p.strip()]
    for parte in partes:
        if "-" in parte:
            pedacos = [x.strip() for x in parte.split("-", 1)]
            if len(pedacos) != 2 or not pedacos[0].isdigit() or not pedacos[1].isdigit():
                raise ValueError(f"Intervalo inválido: '{parte}'")
            inicio, fim = int(pedacos[0]), int(pedacos[1])
            if not (1 <= inicio <= total) or not (1 <= fim <= total):
                raise ValueError(f"Página fora do limite (1 a {total}): '{parte}'")
            passo = 1 if inicio <= fim else -1
            for num in range(inicio, fim + passo, passo):
                indices.append(num - 1)
        else:
            if not parte.isdigit():
                raise ValueError(f"Valor inválido: '{parte}'")
            num = int(parte)
            if not (1 <= num <= total):
                raise ValueError(f"Página {num} fora do limite (1 a {total})")
            indices.append(num - 1)
    return indices


def listar_impressoras_sistema() -> tuple[list[str], str]:
    """Retorna (lista_de_impressoras, impressora_padrao)."""
    if win32print is not None:
        try:
            flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
            printers = [p[2] for p in win32print.EnumPrinters(flags)]
            padrao = ""
            with suppress(Exception):
                padrao = win32print.GetDefaultPrinter()
            if padrao and padrao not in printers:
                printers.insert(0, padrao)
            return printers, padrao
        except Exception:
            pass
    return [], ""


def _widget_eh_campo_texto(widget) -> bool:
    if widget is None:
        return False
    return isinstance(widget, (tk.Entry, ttk.Entry, tk.Spinbox, ttk.Spinbox, tk.Text, ttk.Combobox))


def _criar_btn_flat(
    parent,
    text: str,
    command,
    bg: str = CORES["bg_btn"],
    hover_bg: str = CORES["bg_btn_hover"],
    fg: str = CORES["fg_text"],
    padx: int = 11,
    pady: int = 6,
    width: int | None = None,
    font=("Segoe UI", 9, "bold"),
) -> tk.Button:
    kwargs = {
        "text": text,
        "command": command,
        "bg": bg,
        "fg": fg,
        "activebackground": hover_bg,
        "activeforeground": fg,
        "disabledforeground": "#64748B",
        "font": font,
        "relief": "flat",
        "bd": 0,
        "highlightthickness": 1,
        "highlightbackground": CORES["border_strong"],
        "padx": padx,
        "pady": pady,
        "cursor": "hand2",
    }
    if width is not None:
        kwargs["width"] = width
    btn = tk.Button(parent, **kwargs)
    btn._bg_normal = bg
    btn._bg_hover = hover_bg

    def _enter(_e, b=btn):
        if str(b.cget("state")) != "disabled":
            b.config(bg=b._bg_hover)

    def _leave(_e, b=btn):
        b.config(bg=b._bg_normal)

    btn.bind("<Enter>", _enter, add="+")
    btn.bind("<Leave>", _leave, add="+")
    return btn


# =============================================================================
# MODAL: VISUALIZAÇÃO AMPLIADA DE PÁGINA (ZOOM NÍTIDO + ARRASTAR + ATALHOS)
# =============================================================================
class JanelaVisualizacao(tk.Toplevel):
    LARGURA_BASE = 820

    def __init__(self, principal: OrganizadorPDFApp, linha_inicial: int):
        top = _resolver_janela_pai(principal.root)
        super().__init__(top)
        self.principal = principal
        self.linha_atual = linha_inicial
        self.fator_zoom = 1.0
        self._pil_atual = None
        self._photo_atual = None
        self._after_nitidez = None

        self.title("Visualizar Página — Organizador de PDF")
        self.configure(bg=CORES["bg_main"])
        self.transient(top)

        sw = max(840, self.winfo_screenwidth())
        sh = max(600, self.winfo_screenheight())
        w = min(980, int(sw * 0.88))
        h = min(880, int(sh * 0.88))
        x = max(12, (sw - w) // 2)
        y = max(8, (sh - h) // 2 - 16)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(680, 480)
        aplicar_barra_titulo_escura_windows(self)

        self._montar()
        self._vincular_atalhos()
        self._renderizar_alta_nitidez()

    def _montar(self):
        topo = tk.Frame(self, bg=CORES["bg_bar"], padx=10, pady=8)
        topo.pack(fill="x")

        self.lbl_info = tk.Label(
            topo, text="", bg=CORES["bg_bar"], fg=CORES["fg_text"], font=("Segoe UI", 9, "bold"), anchor="w"
        )
        self.lbl_info.pack(side="left", fill="x", expand=True)

        controles = tk.Frame(topo, bg=CORES["bg_bar"])
        controles.pack(side="right")

        _criar_btn_flat(controles, "−", lambda: self._aplicar_zoom(-1), padx=8, pady=4).pack(side="left", padx=2)
        self.btn_zoom_reset = _criar_btn_flat(controles, "100%", self._resetar_zoom, padx=8, pady=4)
        self.btn_zoom_reset.pack(side="left", padx=2)
        _criar_btn_flat(controles, "+", lambda: self._aplicar_zoom(1), padx=8, pady=4).pack(side="left", padx=(2, 8))

        _criar_btn_flat(controles, "◀ Anterior", lambda: self.navegar(-1), padx=9, pady=4).pack(side="left", padx=2)
        _criar_btn_flat(controles, "Próxima ▶", lambda: self.navegar(1), padx=9, pady=4).pack(side="left", padx=2)
        _criar_btn_flat(controles, "↻ Girar", lambda: self.girar_atual(90), padx=9, pady=4).pack(side="left", padx=2)
        _criar_btn_flat(
            controles, "🖨 Imprimir", self.imprimir_atual, bg=CORES["print"], hover_bg=CORES["print_hover"], padx=9, pady=4
        ).pack(side="left", padx=2)
        _criar_btn_flat(
            controles, "Salvar Esta", self.salvar_atual, bg=CORES["save"], hover_bg=CORES["save_hover"], padx=9, pady=4
        ).pack(side="left", padx=(2, 0))

        tk.Frame(self, bg=CORES["border"], height=1).pack(fill="x")

        area = tk.Frame(self, bg=CORES["bg_preview"])
        area.pack(fill="both", expand=True, padx=10, pady=10)

        self.canvas = tk.Canvas(
            area,
            bg=CORES["bg_preview"],
            highlightthickness=1,
            highlightbackground=CORES["border"],
            cursor="fleur",
        )
        sb_v = ttk.Scrollbar(area, orient="vertical", command=self.canvas.yview, style="OrgPDF.Vertical.TScrollbar")
        sb_h = ttk.Scrollbar(area, orient="horizontal", command=self.canvas.xview, style="OrgPDF.Horizontal.TScrollbar")
        self.canvas.configure(yscrollcommand=sb_v.set, xscrollcommand=sb_h.set)

        self.canvas.grid(row=0, column=0, sticky="nsew")
        sb_v.grid(row=0, column=1, sticky="ns")
        sb_h.grid(row=1, column=0, sticky="ew")
        area.rowconfigure(0, weight=1)
        area.columnconfigure(0, weight=1)

        self.canvas.bind("<Configure>", lambda _e: self._centralizar_imagem())
        self.canvas.bind("<ButtonPress-1>", self._iniciar_pan)
        self.canvas.bind("<B1-Motion>", self._mover_pan)
        self.canvas.bind("<MouseWheel>", self._ao_rolar_mouse)
        self.canvas.bind("<Button-4>", lambda e: self._ao_rolar_linux(e, -1))
        self.canvas.bind("<Button-5>", lambda e: self._ao_rolar_linux(e, 1))

    def _vincular_atalhos(self):
        self.bind("<Left>", lambda _e: self.navegar(-1))
        self.bind("<Right>", lambda _e: self.navegar(1))
        self.bind("<Control-r>", lambda _e: self.girar_atual(90))
        self.bind("<Control-R>", lambda _e: self.girar_atual(90))
        self.bind("<Control-Shift-R>", lambda _e: self.girar_atual(-90))
        self.bind("<Control-z>", lambda _e: self.desfazer_atual())
        self.bind("<Control-Z>", lambda _e: self.desfazer_atual())
        self.bind("<Control-y>", lambda _e: self.refazer_atual())
        self.bind("<Control-Y>", lambda _e: self.refazer_atual())
        self.bind("<Control-0>", lambda _e: self._resetar_zoom())
        self.bind("<Control-plus>", lambda _e: self._aplicar_zoom(1))
        self.bind("<Control-equal>", lambda _e: self._aplicar_zoom(1))
        self.bind("<Control-minus>", lambda _e: self._aplicar_zoom(-1))
        self.bind("<Control-p>", lambda _e: self.imprimir_atual())
        self.bind("<Control-P>", lambda _e: self.imprimir_atual())
        self.bind("<Escape>", lambda _e: self.destroy())

    def _iniciar_pan(self, event):
        self.canvas.scan_mark(event.x, event.y)

    def _mover_pan(self, event):
        self.canvas.scan_dragto(event.x, event.y, gain=1)

    def _ao_rolar_mouse(self, event):
        ctrl = bool(event.state & 0x0004)
        shift = bool(event.state & 0x0001)
        if ctrl:
            self._aplicar_zoom(1 if event.delta > 0 else -1)
            return "break"
        passos = int(-1 * (event.delta / 120)) or (-1 if event.delta > 0 else 1)
        if shift:
            self.canvas.xview_scroll(passos * 2, "units")
        else:
            self.canvas.yview_scroll(passos * 2, "units")
        return "break"

    def _ao_rolar_linux(self, event, direcao: int):
        if event.state & 0x0004:
            self._aplicar_zoom(-direcao)
        elif event.state & 0x0001:
            self.canvas.xview_scroll(direcao * 2, "units")
        else:
            self.canvas.yview_scroll(direcao * 2, "units")
        return "break"

    def navegar(self, delta: int):
        total = len(self.principal.paginas)
        if total == 0:
            self.destroy()
            return
        self.linha_atual = max(0, min(total - 1, self.linha_atual + delta))
        self._renderizar_alta_nitidez()

    def girar_atual(self, angulo: int = 90):
        if 0 <= self.linha_atual < len(self.principal.paginas):
            self.principal.girar_indices([self.linha_atual], angulo)
            self._renderizar_alta_nitidez()

    def desfazer_atual(self):
        self.principal.desfazer()
        total = len(self.principal.paginas)
        if total == 0:
            self.destroy()
            return
        self.linha_atual = max(0, min(total - 1, self.linha_atual))
        self._renderizar_alta_nitidez()

    def refazer_atual(self):
        self.principal.refazer()
        total = len(self.principal.paginas)
        if total == 0:
            self.destroy()
            return
        self.linha_atual = max(0, min(total - 1, self.linha_atual))
        self._renderizar_alta_nitidez()

    def imprimir_atual(self):
        if 0 <= self.linha_atual < len(self.principal.paginas):
            self.principal.abrir_impressao(indices_preselecionados=[self.linha_atual])
            if self.winfo_exists():
                self._renderizar_alta_nitidez()

    def salvar_atual(self):
        if 0 <= self.linha_atual < len(self.principal.paginas):
            self.principal.salvar_lista_em_unico_pdf(
                [self.principal.paginas[self.linha_atual]],
                f"pagina_{self.linha_atual + 1:02d}.pdf",
                parent_override=self,
            )

    def _resetar_zoom(self):
        self.fator_zoom = 1.0
        self.btn_zoom_reset.config(text="100%")
        self._renderizar_alta_nitidez()

    def _aplicar_zoom(self, direcao: int):
        fator_antigo = self.fator_zoom
        mult = 1.15 if direcao > 0 else (1.0 / 1.15)
        self.fator_zoom = max(0.35, min(3.5, self.fator_zoom * mult))
        if abs(self.fator_zoom - fator_antigo) < 1e-4:
            return
        self.btn_zoom_reset.config(text=f"{int(round(self.fator_zoom * 100))}%")

        if self._pil_atual is not None:
            prop = self.fator_zoom / fator_antigo
            nw = max(80, int(round(self._pil_atual.width * prop)))
            nh = max(80, int(round(self._pil_atual.height * prop)))
            previa = self._pil_atual.resize((nw, nh), _resample_bilinear())
            self._exibir_pil(previa)

        if self._after_nitidez is not None:
            with suppress(Exception):
                self.after_cancel(self._after_nitidez)
        self._after_nitidez = self.after(110, self._renderizar_alta_nitidez)

    def _exibir_pil(self, pil_img):
        self._photo_atual = ImageTk.PhotoImage(pil_img)
        self.canvas.delete("all")
        cw = max(self.canvas.winfo_width(), pil_img.width + 24)
        ch = max(self.canvas.winfo_height(), pil_img.height + 24)
        cx = cw // 2
        cy = ch // 2
        self.canvas.create_image(cx, cy, image=self._photo_atual, anchor="center")
        self.canvas.configure(scrollregion=(0, 0, cw, ch))

    def _centralizar_imagem(self):
        if self._pil_atual is not None:
            self._exibir_pil(self._pil_atual)

    def _renderizar_alta_nitidez(self):
        self._after_nitidez = None
        if not self.winfo_exists() or not (0 <= self.linha_atual < len(self.principal.paginas)):
            return
        pag = self.principal.paginas[self.linha_atual]
        doc = self.principal.documentos[pag["doc_id"]]
        larg = int(round(self.LARGURA_BASE * self.fator_zoom))
        self._pil_atual = renderizar_pagina_pil(doc, pag["page_idx"], pag["rotacao"], larg, com_borda=True)
        self._exibir_pil(self._pil_atual)
        self.btn_zoom_reset.config(text=f"{int(round(self.fator_zoom * 100))}%")
        self.lbl_info.config(
            text=f"Página {self.linha_atual + 1} de {len(self.principal.paginas)}  •  "
            f"Origem: {pag['origem']} (pág. {pag['page_idx'] + 1})"
        )


# =============================================================================
# MODAL: IMPRESSÃO DIRETA COM PRÉ-VISUALIZAÇÃO E FILA EDITÁVEL
# =============================================================================
class JanelaImpressao(tk.Toplevel):
    def __init__(self, principal: OrganizadorPDFApp, indices_preselecionados: list[int] | None = None):
        top = _resolver_janela_pai(principal.root)
        super().__init__(top)
        self.principal = principal
        self.total_grade = len(principal.paginas)
        self.todos_indices = list(range(self.total_grade))
        self.selecionados_iniciais = (
            list(indices_preselecionados)
            if indices_preselecionados is not None
            else sorted(principal.selecionados)
        )
        self.fila_indices: list[int] = []
        self.idx_preview = 0
        self._photo_folha = None
        self._devmode_custom = None

        self.title("Imprimir Páginas — Organizador de PDF")
        self.configure(bg=CORES["bg_main"])
        self.transient(top)
        self.grab_set()

        sw = max(860, self.winfo_screenwidth())
        sh = max(600, self.winfo_screenheight())
        w = min(920, int(sw * 0.90))
        h = min(640, int(sh * 0.86))
        x = max(12, (sw - w) // 2)
        y = max(12, (sh - h) // 2 - 16)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(780, 560)
        aplicar_barra_titulo_escura_windows(self)

        self.impressoras, self.impressora_padrao = listar_impressoras_sistema()
        self.var_impressora = tk.StringVar(
            self, value=self.impressora_padrao or (self.impressoras[0] if self.impressoras else "Impressora padrão do Windows")
        )
        self.var_escopo = tk.StringVar(self, value="selecionadas" if self.selecionados_iniciais else "todas")
        self.var_intervalo = tk.StringVar(self, value="")
        self.var_copias = tk.IntVar(self, value=1)
        self.var_orientacao = tk.StringVar(self, value="Automática (ajustar à folha)")
        self.var_escala = tk.StringVar(self, value="Ajustar à página")
        self.var_cor = tk.StringVar(self, value="Colorido")
        self.var_duplex = tk.StringVar(self, value="1 lado (Simples)")
        self.var_dpi = tk.StringVar(self, value="Alta (300 DPI)")

        self._montar()
        self._atualizar_fila()

        self.bind("<Left>", lambda e: None if _widget_eh_campo_texto(e.widget) else self._navegar_preview(-1))
        self.bind("<Right>", lambda e: None if _widget_eh_campo_texto(e.widget) else self._navegar_preview(1))
        self.bind("<Control-r>", lambda _e: self._girar_preview())
        self.bind("<Control-R>", lambda _e: self._girar_preview())
        self.bind("<Escape>", lambda _e: self.destroy())

    def _montar(self):
        raiz = tk.Frame(self, bg=CORES["bg_main"], padx=14, pady=14)
        raiz.pack(fill="both", expand=True)

        # ---- ESQUERDA: Pré-visualização na folha ----
        card_prev = tk.Frame(
            raiz, bg=CORES["bg_card"], highlightthickness=1, highlightbackground=CORES["border_strong"], padx=12, pady=12
        )
        card_prev.pack(side="left", fill="both", expand=True, padx=(0, 12))

        self.lbl_prev_info = tk.Label(
            card_prev, text="Pré-visualização", bg=CORES["bg_card"], fg=CORES["fg_text"], font=("Segoe UI", 9, "bold"), anchor="w"
        )
        self.lbl_prev_info.pack(fill="x", pady=(0, 8))

        self.cv_folha = tk.Canvas(
            card_prev, bg=CORES["bg_preview"], highlightthickness=1, highlightbackground=CORES["border"], width=380, height=440
        )
        self.cv_folha.pack(fill="both", expand=True)

        ctrls = tk.Frame(card_prev, bg=CORES["bg_card"])
        ctrls.pack(fill="x", pady=(10, 0))

        self.btn_ant = _criar_btn_flat(ctrls, "◀", lambda: self._navegar_preview(-1), padx=10, pady=4)
        self.btn_ant.pack(side="left", padx=(0, 4))
        self.btn_prox = _criar_btn_flat(ctrls, "▶", lambda: self._navegar_preview(1), padx=10, pady=4)
        self.btn_prox.pack(side="left")

        self.btn_tirar = _criar_btn_flat(
            ctrls, "Tirar da fila", self._remover_da_fila, bg=CORES["danger"], hover_bg=CORES["danger_hover"], fg=CORES["danger_fg"], padx=10, pady=4
        )
        self.btn_tirar.pack(side="right")

        self.btn_girar = _criar_btn_flat(ctrls, "↻ Girar 90°", self._girar_preview, padx=10, pady=4)
        self.btn_girar.pack(side="right", padx=(0, 6))

        # ---- DIREITA: Impressora, Páginas e Ajustes ----
        card_cfg = tk.Frame(
            raiz, bg=CORES["bg_card"], highlightthickness=1, highlightbackground=CORES["border_strong"], padx=14, pady=12, width=410
        )
        card_cfg.pack(side="right", fill="y")
        card_cfg.pack_propagate(False)

        tk.Label(card_cfg, text="IMPRESSORA", bg=CORES["bg_card"], fg="#93C5FD", font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")
        vals_imp = self.impressoras if self.impressoras else ["Impressora padrão do Windows"]
        self.cb_imp = ttk.Combobox(card_cfg, textvariable=self.var_impressora, values=vals_imp, state="readonly", style="OrgPDF.TCombobox")
        self.cb_imp.pack(fill="x", pady=(4, 10))
        self.cb_imp.bind("<<ComboboxSelected>>", lambda _e: setattr(self, "_devmode_custom", None))

        tk.Label(card_cfg, text="PÁGINAS PARA IMPRIMIR", bg=CORES["bg_card"], fg="#93C5FD", font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")

        ttk.Radiobutton(
            card_cfg,
            text=f"Todas as páginas ({self.total_grade})",
            variable=self.var_escopo,
            value="todas",
            style="OrgPDF.TRadiobutton",
            command=self._atualizar_fila,
        ).pack(anchor="w", pady=(4, 1))

        rb_sel = ttk.Radiobutton(
            card_cfg,
            text=f"Selecionadas na grade ({len(self.selecionados_iniciais)})",
            variable=self.var_escopo,
            value="selecionadas",
            style="OrgPDF.TRadiobutton",
            command=self._atualizar_fila,
        )
        rb_sel.pack(anchor="w", pady=1)
        if not self.selecionados_iniciais:
            rb_sel.configure(state="disabled")

        ttk.Radiobutton(
            card_cfg,
            text="Intervalo / Ordem personalizada:",
            variable=self.var_escopo,
            value="personalizado",
            style="OrgPDF.TRadiobutton",
            command=self._atualizar_fila,
        ).pack(anchor="w", pady=(1, 3))

        self.ent_interv = tk.Entry(
            card_cfg,
            textvariable=self.var_intervalo,
            bg=CORES["bg_input"],
            fg=CORES["fg_text"],
            insertbackground=CORES["fg_text"],
            relief="solid",
            bd=1,
            highlightthickness=1,
            highlightbackground=CORES["border_strong"],
            font=("Segoe UI", 9),
        )
        self.ent_interv.pack(fill="x", ipady=3)
        self.ent_interv.bind("<KeyRelease>", self._ao_editar_intervalo)

        atalhos_p = tk.Frame(card_cfg, bg=CORES["bg_card"])
        atalhos_p.pack(fill="x", pady=(6, 4))
        _criar_btn_flat(atalhos_p, "Só Ímpares", lambda: self._atalho_pags("impares"), padx=8, pady=3, font=("Segoe UI", 8, "bold")).pack(side="left", expand=True, fill="x", padx=(0, 4))
        _criar_btn_flat(atalhos_p, "Só Pares", lambda: self._atalho_pags("pares"), padx=8, pady=3, font=("Segoe UI", 8, "bold")).pack(side="left", expand=True, fill="x", padx=2)
        _criar_btn_flat(atalhos_p, "Inverter Ordem", lambda: self._atalho_pags("inverter"), padx=8, pady=3, font=("Segoe UI", 8, "bold")).pack(side="left", expand=True, fill="x", padx=(4, 0))

        self.lbl_resumo = tk.Label(card_cfg, text="", bg=CORES["bg_card"], fg=CORES["ok_fg"], font=("Segoe UI", 8, "bold"), anchor="w")
        self.lbl_resumo.pack(fill="x", pady=(2, 10))

        tk.Label(card_cfg, text="AJUSTES DE IMPRESSÃO", bg=CORES["bg_card"], fg="#93C5FD", font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x", pady=(0, 6))

        form = tk.Frame(card_cfg, bg=CORES["bg_card"])
        form.pack(fill="x")
        form.columnconfigure(1, weight=1)

        def _row(idx, label, widget):
            tk.Label(form, text=label, bg=CORES["bg_card"], fg=CORES["fg_sec"], font=("Segoe UI", 8, "bold"), anchor="w").grid(
                row=idx, column=0, sticky="w", padx=(0, 10), pady=4
            )
            widget.grid(row=idx, column=1, sticky="ew", pady=4)

        spin_cls = getattr(ttk, "Spinbox", tk.Spinbox)
        if spin_cls is getattr(ttk, "Spinbox", None):
            sp_cop = spin_cls(form, from_=1, to=99, textvariable=self.var_copias, style="OrgPDF.TSpinbox")
        else:
            sp_cop = spin_cls(form, from_=1, to=99, textvariable=self.var_copias, bg=CORES["bg_input"], fg=CORES["fg_text"])
        _row(0, "Cópias:", sp_cop)

        cb_ori = ttk.Combobox(
            form,
            textvariable=self.var_orientacao,
            values=("Automática (ajustar à folha)", "Retrato", "Paisagem"),
            state="readonly",
            style="OrgPDF.TCombobox",
        )
        cb_ori.bind("<<ComboboxSelected>>", lambda _e: self._atualizar_preview())
        _row(1, "Orientação:", cb_ori)

        cb_esc = ttk.Combobox(
            form,
            textvariable=self.var_escala,
            values=("Ajustar à página", "Tamanho real (100%)"),
            state="readonly",
            style="OrgPDF.TCombobox",
        )
        cb_esc.bind("<<ComboboxSelected>>", lambda _e: self._atualizar_preview())
        _row(2, "Escala:", cb_esc)

        cb_cor = ttk.Combobox(
            form,
            textvariable=self.var_cor,
            values=("Colorido", "Preto e branco"),
            state="readonly",
            style="OrgPDF.TCombobox",
        )
        cb_cor.bind("<<ComboboxSelected>>", lambda _e: self._atualizar_preview())
        _row(3, "Cor:", cb_cor)

        cb_dup = ttk.Combobox(
            form,
            textvariable=self.var_duplex,
            values=("1 lado (Simples)", "Frente e verso (Borda longa)", "Frente e verso (Borda curta)"),
            state="readonly",
            style="OrgPDF.TCombobox",
        )
        _row(4, "Lados:", cb_dup)

        cb_dpi = ttk.Combobox(
            form,
            textvariable=self.var_dpi,
            values=("Alta (300 DPI)", "Rápida (150 DPI)"),
            state="readonly",
            style="OrgPDF.TCombobox",
        )
        _row(5, "Qualidade:", cb_dpi)

        rodape = tk.Frame(card_cfg, bg=CORES["bg_card"])
        rodape.pack(side="bottom", fill="x", pady=(12, 0))

        self.btn_driver = _criar_btn_flat(rodape, "Opções Windows...", self._abrir_opcoes_windows, padx=9, pady=6, font=("Segoe UI", 8, "bold"))
        self.btn_driver.pack(side="left")

        self.btn_imprimir = _criar_btn_flat(
            rodape,
            "🖨 Imprimir Direto",
            self._imprimir_direto,
            bg=CORES["print"],
            hover_bg=CORES["print_hover"],
            padx=12,
            pady=6,
            font=("Segoe UI", 9, "bold"),
        )
        self.btn_imprimir.pack(side="right")

        _criar_btn_flat(rodape, "Cancelar", self.destroy, padx=10, pady=6, font=("Segoe UI", 8, "bold")).pack(
            side="right", padx=(0, 6)
        )

    def _ao_editar_intervalo(self, _event=None):
        self.var_escopo.set("personalizado")
        self._atualizar_fila()

    def _atalho_pags(self, tipo: str):
        if self.total_grade == 0:
            return
        if tipo == "impares":
            nums = [str(i + 1) for i in range(self.total_grade) if (i + 1) % 2 == 1]
        elif tipo == "pares":
            nums = [str(i + 1) for i in range(self.total_grade) if (i + 1) % 2 == 0]
        else:
            base = self.fila_indices if self.fila_indices else self.todos_indices
            nums = [str(i + 1) for i in reversed(base)]
        self.var_escopo.set("personalizado")
        self.var_intervalo.set(", ".join(nums))
        self._atualizar_fila()

    def _atualizar_fila(self):
        escopo = self.var_escopo.get()
        erro = ""
        if escopo == "todas":
            self.fila_indices = list(self.todos_indices)
        elif escopo == "selecionadas":
            self.fila_indices = list(self.selecionados_iniciais)
        else:
            try:
                self.fila_indices = interpretar_intervalo_paginas(self.var_intervalo.get(), self.total_grade)
            except ValueError as exc:
                self.fila_indices = []
                erro = str(exc)

        self.idx_preview = min(self.idx_preview, max(0, len(self.fila_indices) - 1))
        tem_fila = bool(self.fila_indices)
        self.btn_imprimir.config(state="normal" if tem_fila else "disabled")
        self.btn_driver.config(state="normal" if tem_fila else "disabled")

        if erro:
            self.lbl_resumo.config(text=f"⚠ {erro}", fg=CORES["err_fg"])
        elif not tem_fila:
            self.lbl_resumo.config(text="Digite as páginas (ex.: 1-3, 5) ou escolha acima.", fg=CORES["fg_muted"])
        else:
            self.lbl_resumo.config(text=f"Pronto para imprimir: {len(self.fila_indices)} página(s)", fg=CORES["ok_fg"])

        self._atualizar_preview()

    def _navegar_preview(self, delta: int):
        if not self.fila_indices:
            return
        self.idx_preview = max(0, min(len(self.fila_indices) - 1, self.idx_preview + delta))
        self._atualizar_preview()

    def _girar_preview(self):
        if not self.fila_indices:
            return
        idx_grade = self.fila_indices[self.idx_preview]
        self.principal.girar_indices([idx_grade], 90)
        self._atualizar_preview()

    def _remover_da_fila(self):
        if not self.fila_indices:
            return
        restantes = list(self.fila_indices)
        restantes.pop(self.idx_preview)
        self.var_escopo.set("personalizado")
        self.var_intervalo.set(", ".join(str(i + 1) for i in restantes))
        self._atualizar_fila()

    def _atualizar_preview(self):
        total = len(self.fila_indices)
        tem = total > 0
        self.btn_ant.config(state="normal" if (tem and self.idx_preview > 0) else "disabled")
        self.btn_prox.config(state="normal" if (tem and self.idx_preview < total - 1) else "disabled")
        self.btn_girar.config(state="normal" if tem else "disabled")
        self.btn_tirar.config(state="normal" if tem else "disabled")

        self.cv_folha.delete("all")
        if not tem:
            self.lbl_prev_info.config(text="Pré-visualização")
            self.cv_folha.create_text(190, 220, text="Nenhuma página na fila", fill=CORES["fg_muted"], font=("Segoe UI", 10))
            return

        idx_grade = self.fila_indices[self.idx_preview]
        pag = self.principal.paginas[idx_grade]
        doc = self.principal.documentos[pag["doc_id"]]
        pb = self.var_cor.get() == "Preto e branco"

        self.lbl_prev_info.config(text=f"Fila {self.idx_preview + 1}/{total}  •  Pág. {idx_grade + 1} da grade")

        img_pag = renderizar_pagina_pil(doc, pag["page_idx"], pag["rotacao"], largura_alvo=380, escala_cinza=pb, com_borda=True)
        ori = self.var_orientacao.get()
        eh_paisagem = ori == "Paisagem" or (ori.startswith("Automática") and img_pag.width > img_pag.height)
        lw, lh = (340, 240) if eh_paisagem else (260, 368)

        folha = Image.new("RGB", (lw, lh), (255, 255, 255))
        margem = 14
        max_w, max_h = lw - 2 * margem, lh - 2 * margem
        escala = min(max_w / max(img_pag.width, 1), max_h / max(img_pag.height, 1))
        nw = max(1, int(round(img_pag.width * escala)))
        nh = max(1, int(round(img_pag.height * escala)))
        img_red = img_pag.resize((nw, nh), _resample_lanczos())
        folha.paste(img_red, (margem + (max_w - nw) // 2, margem + (max_h - nh) // 2))
        folha = ImageOps.expand(folha, border=1, fill=(71, 85, 105))

        self._photo_folha = ImageTk.PhotoImage(folha)
        self.cv_folha.update_idletasks()
        cw = max(self.cv_folha.winfo_width(), 380)
        ch = max(self.cv_folha.winfo_height(), 420)
        self.cv_folha.create_image(cw // 2, ch // 2, image=self._photo_folha, anchor="center")

    def _abrir_opcoes_windows(self):
        if not self.fila_indices:
            return
        printer_name = self.var_impressora.get()
        if win32print is not None and win32con is not None and printer_name in self.impressoras:
            try:
                hprinter = win32print.OpenPrinter(printer_name)
                try:
                    props = win32print.GetPrinter(hprinter, 2)
                    dm = self._devmode_custom or props.get("pDevMode")
                    hwnd = ctypes.windll.user32.GetParent(self.winfo_id()) or self.winfo_id()
                    flags = win32con.DM_IN_PROMPT | win32con.DM_OUT_BUFFER
                    if dm is not None:
                        flags |= win32con.DM_IN_BUFFER
                    res = win32print.DocumentProperties(hwnd, hprinter, printer_name, dm, dm, flags)
                    if res == win32con.IDOK:
                        self._devmode_custom = dm
                        if messagebox.askyesno(
                            "Imprimir agora?",
                            "Preferências do driver aplicadas.\nDeseja enviar a fila para impressão agora?",
                            parent=self,
                        ):
                            self._imprimir_direto()
                    return
                finally:
                    win32print.ClosePrinter(hprinter)
            except Exception:
                pass

        # Fallback: gera PDF temporário e envia ao visualizador/impressão do sistema
        self._imprimir_via_pdf_temporario(abrir_para_imprimir=True)

    def _imprimir_via_pdf_temporario(self, abrir_para_imprimir: bool = False):
        tmp_path = os.path.join(tempfile.gettempdir(), f"org_pdf_print_{uuid.uuid4().hex[:8]}.pdf")
        try:
            novo = fitz.open()
            for idx in self.fila_indices:
                pag = self.principal.paginas[idx]
                origem = self.principal.documentos[pag["doc_id"]]
                novo.insert_pdf(origem, from_page=pag["page_idx"], to_page=pag["page_idx"])
                if pag["rotacao"] % 360 != 0:
                    p = novo[-1]
                    p.set_rotation((p.rotation + pag["rotacao"]) % 360)
            novo.save(tmp_path, garbage=3, deflate=True)
            novo.close()
            if sys.platform == "win32":
                verbo = "open" if abrir_para_imprimir else "print"
                os.startfile(tmp_path, verbo)
                messagebox.showinfo(
                    "Impressão",
                    "PDF preparado e enviado ao Windows."
                    if not abrir_para_imprimir
                    else "PDF aberto no visualizador padrão para configurar e imprimir.",
                    parent=self,
                )
                self.destroy()
        except Exception as exc:
            messagebox.showerror("Erro ao preparar impressão", str(exc), parent=self)

    def _imprimir_direto(self):
        if not self.fila_indices:
            return
        printer_name = self.var_impressora.get()

        if win32print is None or win32ui is None or ImageWin is None or printer_name not in self.impressoras:
            self._imprimir_via_pdf_temporario(abrir_para_imprimir=False)
            return

        dpi_render = 300 if "300" in self.var_dpi.get() else 150
        escala_cinza = self.var_cor.get() == "Preto e branco"
        ori_txt = self.var_orientacao.get()
        orient_auto = ori_txt.startswith("Automática")
        ajustar_pagina = self.var_escala.get() == "Ajustar à página"
        try:
            copias = max(1, min(99, int(self.var_copias.get())))
        except Exception:
            copias = 1

        # Diálogo leve de progresso
        prog = tk.Toplevel(self)
        prog.title("Imprimindo")
        prog.configure(bg=CORES["bg_card"])
        prog.transient(self)
        prog.grab_set()
        prog.resizable(False, False)
        prog.geometry(f"380x125+{self.winfo_rootx() + 240}+{self.winfo_rooty() + 220}")
        aplicar_barra_titulo_escura_windows(prog)

        cancelado = [False]
        lbl_p = tk.Label(prog, text="Preparando impressão...", bg=CORES["bg_card"], fg=CORES["fg_text"], font=("Segoe UI", 9, "bold"))
        lbl_p.pack(fill="x", padx=16, pady=(14, 6))
        bar = ttk.Progressbar(
            prog,
            orient="horizontal",
            mode="determinate",
            maximum=max(1, len(self.fila_indices)),
            style="OrgPDF.Horizontal.TProgressbar",
        )
        bar.pack(fill="x", padx=16, pady=(0, 10))
        _criar_btn_flat(prog, "Cancelar", lambda: cancelado.__setitem__(0, True), padx=12, pady=4).pack()
        prog.update()

        dc = None
        hdc_raw = None
        doc_iniciado = False
        try:
            devmode = None
            hprinter = win32print.OpenPrinter(printer_name)
            try:
                props = win32print.GetPrinter(hprinter, 2)
                devmode = self._devmode_custom or props.get("pDevMode")
            finally:
                win32print.ClosePrinter(hprinter)

            copias_via_loop = copias
            if devmode is not None and win32con is not None and win32gui is not None:
                with suppress(Exception):
                    devmode.Copies = copias
                    copias_via_loop = 1
                with suppress(Exception):
                    if ori_txt == "Paisagem":
                        devmode.Orientation = win32con.DMORIENT_LANDSCAPE
                    elif ori_txt == "Retrato":
                        devmode.Orientation = win32con.DMORIENT_PORTRAIT
                with suppress(Exception):
                    devmode.Color = win32con.DMCOLOR_MONOCHROME if escala_cinza else win32con.DMCOLOR_COLOR
                with suppress(Exception):
                    dup = self.var_duplex.get()
                    if "Borda longa" in dup:
                        devmode.Duplex = win32con.DMDUP_VERTICAL
                    elif "Borda curta" in dup:
                        devmode.Duplex = win32con.DMDUP_HORIZONTAL
                    else:
                        devmode.Duplex = win32con.DMDUP_SIMPLEX
                try:
                    hdc_raw = win32gui.CreateDC("WINSPOOL", printer_name, devmode)
                    dc = win32ui.CreateDCFromHandle(hdc_raw)
                except Exception:
                    dc = None
                    copias_via_loop = copias

            if dc is None:
                dc = win32ui.CreateDC()
                dc.CreatePrinterDC(printer_name)

            area_w = max(1, dc.GetDeviceCaps(8))   # HORZRES
            area_h = max(1, dc.GetDeviceCaps(10))  # VERTRES
            dpi_x = max(72, dc.GetDeviceCaps(88))  # LOGPIXELSX
            dpi_y = max(72, dc.GetDeviceCaps(90))  # LOGPIXELSY

            dc.StartDoc(f"Organizador de PDF ({len(self.fila_indices)} pág.)")
            doc_iniciado = True

            for _copia in range(copias_via_loop):
                for idx_fila, idx_grade in enumerate(self.fila_indices):
                    if cancelado[0]:
                        dc.AbortDoc()
                        doc_iniciado = False
                        prog.destroy()
                        return

                    lbl_p.config(text=f"Imprimindo página {idx_fila + 1} de {len(self.fila_indices)}...")
                    bar.configure(value=idx_fila)
                    prog.update()

                    pag = self.principal.paginas[idx_grade]
                    doc = self.principal.documentos[pag["doc_id"]]
                    img = renderizar_pagina_impressao_pil(doc, pag["page_idx"], pag["rotacao"], dpi_render, escala_cinza)

                    if orient_auto and (img.width > img.height) != (area_w > area_h):
                        img = img.rotate(-90, expand=True)

                    if ajustar_pagina:
                        fator = min(area_w / max(img.width, 1), area_h / max(img.height, 1))
                        w_dest = int(round(img.width * fator))
                        h_dest = int(round(img.height * fator))
                    else:
                        w_dest = int(round((img.width / dpi_render) * dpi_x))
                        h_dest = int(round((img.height / dpi_render) * dpi_y))

                    x = (area_w - w_dest) // 2
                    y = (area_h - h_dest) // 2

                    dc.StartPage()
                    dib = ImageWin.Dib(img)
                    dib.draw(dc.GetHandleOutput(), (x, y, x + w_dest, y + h_dest))
                    dc.EndPage()

                    bar.configure(value=idx_fila + 1)
                    prog.update()

            dc.EndDoc()
            doc_iniciado = False
            prog.destroy()
            messagebox.showinfo(
                "Impressão enviada",
                f"{len(self.fila_indices)} página(s) enviada(s) para:\n{printer_name}",
                parent=self,
            )
            self.destroy()
        except Exception as exc:
            if doc_iniciado and dc is not None:
                with suppress(Exception):
                    dc.AbortDoc()
            with suppress(Exception):
                prog.destroy()
            messagebox.showerror("Erro durante a impressão", str(exc), parent=self)
        finally:
            if dc is not None:
                with suppress(Exception):
                    dc.DeleteDC()


# =============================================================================
# APLICAÇÃO PRINCIPAL INTEGRADA À CENTRAL MODULAR
# =============================================================================
class OrganizadorPDFApp:
    LIMITE_HISTORICO = 50

    def __init__(self, root, voltar_menu_callback=None):
        self.root = root
        self.voltar_menu_callback = voltar_menu_callback
        self._standalone = isinstance(root, tk.Tk)
        self._fechado = False
        self.usuario_central = obter_usuario_central()

        sufixo = f" — {self.usuario_central}" if self.usuario_central else ""
        self.root.title(f"Organizador de PDF{sufixo}")
        self.root.configure(bg=CORES["bg_main"])

        if self._standalone:
            sw = self.root.winfo_screenwidth()
            sh = self.root.winfo_screenheight()
            w = min(1320, max(1000, sw - 60))
            h = min(820, max(640, sh - 80))
            self.root.geometry(f"{w}x{h}+{(sw - w) // 2}+{max(10, (sh - h) // 2 - 20)}")
            self.root.minsize(920, 580)
            aplicar_barra_titulo_escura_windows(self.root)

        self._configurar_estilos()

        self.documentos: dict[str, object] = {}
        self.paginas: list[dict] = []
        self.selecionados: set[int] = set()
        self._ultimo_clicado: int | None = None
        self._hover_idx: int | None = None

        self._cache_pil: dict[tuple[str, int, int], object] = {}
        self._cache_tk: dict[tuple[str, int, int, int], object] = {}
        self._photos_ativos: list[object] = []

        self._historico_undo: list[tuple[list[dict], set[int]]] = []
        self._historico_redo: list[tuple[list[dict], set[int]]] = []

        self.tamanho_miniatura = 175
        self._cols_atual = 5
        self._card_rects: list[tuple[int, int, int, int]] = []
        self._card_bg_ids: list[int] = []
        self._card_txt_ids: list[int] = []

        # Estado de arrastar-e-soltar para reordenar páginas
        self._drag_press_pos: tuple[int, int] | None = None
        self._drag_press_idx: int | None = None
        self._drag_ativo = False
        self._drag_defer_selecao = False
        self._drag_destino: int | None = None
        self._id_drop_line: int | None = None
        self._resize_after_id = None
        self._menu_ctx: tk.Menu | None = None

        self.container = tk.Frame(self.root, bg=CORES["bg_main"])
        self.container.pack(fill="both", expand=True)
        self.container.bind("<Destroy>", self._ao_destruir)

        self._montar_interface()
        self._configurar_atalhos()
        self._vincular_dnd_externo()
        self._atualizar_estado()

        self.root.protocol("WM_DELETE_WINDOW", self._ao_fechar)

    def _configurar_estilos(self):
        style = ttk.Style(self.root)
        with suppress(Exception):
            if style.theme_use() != "clam" and "clam" in style.theme_names():
                style.theme_use("clam")

        style.configure(
            "OrgPDF.Vertical.TScrollbar",
            background="#3B4457",
            troughcolor=CORES["bg_preview"],
            bordercolor=CORES["bg_preview"],
            arrowcolor="#94A3B8",
            lightcolor="#3B4457",
            darkcolor="#3B4457",
        )
        style.configure(
            "OrgPDF.Horizontal.TScrollbar",
            background="#3B4457",
            troughcolor=CORES["bg_preview"],
            bordercolor=CORES["bg_preview"],
            arrowcolor="#94A3B8",
            lightcolor="#3B4457",
            darkcolor="#3B4457",
        )
        style.configure(
            "OrgPDF.TCombobox",
            fieldbackground=CORES["bg_input"],
            background=CORES["bg_btn"],
            foreground=CORES["fg_text"],
            arrowcolor=CORES["fg_sec"],
            bordercolor=CORES["border_strong"],
            padding=4,
            font=("Segoe UI", 9),
        )
        style.map(
            "OrgPDF.TCombobox",
            fieldbackground=[("readonly", CORES["bg_input"]), ("disabled", CORES["bg_input_dis"])],
            foreground=[("readonly", CORES["fg_text"]), ("disabled", CORES["fg_muted"])],
            selectbackground=[("readonly", CORES["bg_input"])],
            selectforeground=[("readonly", CORES["fg_text"])],
        )
        style.configure(
            "OrgPDF.TSpinbox",
            fieldbackground=CORES["bg_input"],
            background=CORES["bg_btn"],
            foreground=CORES["fg_text"],
            arrowcolor=CORES["fg_sec"],
            bordercolor=CORES["border_strong"],
            padding=3,
            font=("Segoe UI", 9),
        )
        style.configure(
            "OrgPDF.TRadiobutton",
            background=CORES["bg_card"],
            foreground=CORES["fg_text"],
            indicatorcolor=CORES["bg_input"],
            font=("Segoe UI", 9),
        )
        style.map(
            "OrgPDF.TRadiobutton",
            background=[("active", CORES["bg_card"])],
            foreground=[("disabled", CORES["fg_muted"])],
            indicatorcolor=[("selected", CORES["accent"])],
        )
        style.configure(
            "OrgPDF.Horizontal.TProgressbar",
            background=CORES["accent"],
            troughcolor=CORES["bg_btn"],
            bordercolor=CORES["border_strong"],
            thickness=10,
        )

    def _montar_interface(self):
        # --- Barra Superior ---
        topo = tk.Frame(self.container, bg=CORES["bg_bar"], padx=10, pady=8)
        topo.pack(fill="x")

        if callable(self.voltar_menu_callback):
            _criar_btn_flat(topo, "← Menu", self.voltar_menu_callback, padx=10, pady=5, font=("Segoe UI", 8, "bold")).pack(
                side="left", padx=(0, 8)
            )

        self.btn_abrir = _criar_btn_flat(
            topo, "+ Adicionar PDFs", self.abrir_pdfs, bg=CORES["accent"], hover_bg=CORES["accent_hover"], padx=12, pady=5
        )
        self.btn_abrir.pack(side="left", padx=(0, 5))

        self.btn_desfazer = _criar_btn_flat(topo, "↶ Desfazer", self.desfazer, padx=10, pady=5)
        self.btn_desfazer.pack(side="left", padx=2)

        self.btn_girar = _criar_btn_flat(topo, "↻ Girar", lambda: self.girar_selecionadas(90), padx=10, pady=5)
        self.btn_girar.pack(side="left", padx=2)

        self.btn_duplicar = _criar_btn_flat(topo, "Duplicar", self.duplicar_selecionadas, padx=10, pady=5)
        self.btn_duplicar.pack(side="left", padx=2)

        self.btn_excluir = _criar_btn_flat(
            topo, "Excluir", self.excluir_selecionadas, bg=CORES["danger"], hover_bg=CORES["danger_hover"], fg=CORES["danger_fg"], padx=10, pady=5
        )
        self.btn_excluir.pack(side="left", padx=2)

        self.btn_limpar = _criar_btn_flat(topo, "Limpar", self.limpar_tudo, padx=10, pady=5)
        self.btn_limpar.pack(side="left", padx=2)

        # Ações à direita
        self.btn_salvar_tudo = _criar_btn_flat(
            topo, "Salvar Tudo", self.salvar_tudo, bg=CORES["save"], hover_bg=CORES["save_hover"], padx=12, pady=5
        )
        self.btn_salvar_tudo.pack(side="right", padx=(4, 0))

        self.btn_salvar_ind = _criar_btn_flat(topo, "Salvar Individuais", self.salvar_individuais, padx=10, pady=5)
        self.btn_salvar_ind.pack(side="right", padx=2)

        self.btn_salvar_sel = _criar_btn_flat(topo, "Salvar Selecionadas", self.salvar_selecionadas_unico, padx=10, pady=5)
        self.btn_salvar_sel.pack(side="right", padx=2)

        self.btn_imprimir = _criar_btn_flat(
            topo, "🖨 Imprimir", lambda: self.abrir_impressao(), bg=CORES["print"], hover_bg=CORES["print_hover"], padx=11, pady=5
        )
        self.btn_imprimir.pack(side="right", padx=(6, 4))

        tk.Frame(self.container, bg=CORES["border"], height=1).pack(fill="x")

        # --- Área Central: Grade de Páginas ---
        centro = tk.Frame(self.container, bg=CORES["bg_preview"])
        centro.pack(fill="both", expand=True)

        self.grade_canvas = tk.Canvas(
            centro,
            bg=CORES["bg_preview"],
            highlightthickness=0,
            bd=0,
            takefocus=1,
        )
        sb = ttk.Scrollbar(centro, orient="vertical", command=self.grade_canvas.yview, style="OrgPDF.Vertical.TScrollbar")
        self.grade_canvas.configure(yscrollcommand=sb.set)
        self.grade_canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        self.grade_canvas.bind("<Configure>", self._ao_redimensionar_grade)
        self.grade_canvas.bind("<ButtonPress-1>", self._ao_pressionar_grade)
        self.grade_canvas.bind("<B1-Motion>", self._ao_arrastar_grade)
        self.grade_canvas.bind("<ButtonRelease-1>", self._ao_soltar_grade)
        self.grade_canvas.bind("<Double-Button-1>", self._ao_duplo_clique_grade)
        self.grade_canvas.bind("<Motion>", self._ao_mover_mouse_grade)
        self.grade_canvas.bind("<Leave>", self._ao_sair_mouse_grade)
        self.grade_canvas.bind("<Button-3>", self._ao_botao_direito_grade)
        if sys.platform == "darwin":
            self.grade_canvas.bind("<Button-2>", self._ao_botao_direito_grade)

        self.grade_canvas.bind("<MouseWheel>", self._ao_rolar_grade)
        self.grade_canvas.bind("<Button-4>", lambda e: self._ao_rolar_grade_linux(e, -1))
        self.grade_canvas.bind("<Button-5>", lambda e: self._ao_rolar_grade_linux(e, 1))

        # --- Barra Inferior ---
        tk.Frame(self.container, bg=CORES["border"], height=1).pack(fill="x")
        rodape = tk.Frame(self.container, bg=CORES["bg_bar"], padx=14, pady=6)
        rodape.pack(fill="x")

        self.lbl_status = tk.Label(
            rodape,
            text="Arraste PDFs aqui ou clique em '+ Adicionar PDFs'",
            bg=CORES["bg_bar"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.lbl_status.pack(side="left")

        self.slider_zoom = tk.Scale(
            rodape,
            from_=100,
            to=340,
            orient="horizontal",
            showvalue=False,
            length=130,
            bg=CORES["bg_bar"],
            fg=CORES["accent"],
            troughcolor=CORES["bg_btn"],
            activebackground=CORES["accent"],
            highlightthickness=0,
            bd=0,
            sliderlength=14,
            command=self._ao_mover_slider_zoom,
        )
        self.slider_zoom.set(self.tamanho_miniatura)
        self.slider_zoom.pack(side="right")

        self.lbl_zoom = tk.Label(
            rodape, text="Zoom: 100%", bg=CORES["bg_bar"], fg=CORES["fg_muted"], font=("Segoe UI", 8)
        )
        self.lbl_zoom.pack(side="right", padx=(8, 6))

        usr_txt = f"  •  👤 {self.usuario_central}" if self.usuario_central else ""
        tk.Label(
            rodape,
            text=f"Ctrl+Z desfazer  •  Ctrl+R girar  •  Ctrl+Scroll zoom  •  Ctrl+P imprimir{usr_txt}",
            bg=CORES["bg_bar"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 8),
        ).pack(side="right", padx=(12, 18))

    def _configurar_atalhos(self):
        # Prefixos <Key-*> e <Control-*> garantem isolamento automático por aba no _GerenciadorBindsAbas da Central
        def _bind_safe(seq, fn, ignorar_em_texto=True):
            def _handler(event):
                if ignorar_em_texto and _widget_eh_campo_texto(event.widget):
                    return None
                fn()
                return "break"

            self.root.bind(seq, _handler, add="+")

        _bind_safe("<Key-Delete>", self.excluir_selecionadas)
        _bind_safe("<Control-z>", self.desfazer)
        _bind_safe("<Control-Z>", self.desfazer)
        _bind_safe("<Control-y>", self.refazer)
        _bind_safe("<Control-Y>", self.refazer)
        _bind_safe("<Control-Shift-Z>", self.refazer)
        _bind_safe("<Control-r>", lambda: self.girar_selecionadas(90))
        _bind_safe("<Control-R>", lambda: self.girar_selecionadas(90))
        _bind_safe("<Control-Shift-R>", lambda: self.girar_selecionadas(-90))
        _bind_safe("<Key-r>", lambda: self.girar_selecionadas(90))
        _bind_safe("<Key-R>", lambda: self.girar_selecionadas(90))
        _bind_safe("<Control-a>", self.selecionar_todas)
        _bind_safe("<Control-A>", self.selecionar_todas)
        _bind_safe("<Control-d>", self.duplicar_selecionadas)
        _bind_safe("<Control-D>", self.duplicar_selecionadas)
        _bind_safe("<Control-s>", self.salvar_tudo)
        _bind_safe("<Control-S>", self.salvar_tudo)
        _bind_safe("<Control-p>", lambda: self.abrir_impressao())
        _bind_safe("<Control-P>", lambda: self.abrir_impressao())
        _bind_safe("<Control-0>", lambda: self.slider_zoom.set(175))
        _bind_safe("<Escape>", self.limpar_selecao, ignorar_em_texto=False)

    def _vincular_dnd_externo(self):
        if HAS_DND and DND_FILES is not None and hasattr(self.grade_canvas, "drop_target_register"):
            with suppress(Exception):
                self.grade_canvas.drop_target_register(DND_FILES)
                self.grade_canvas.dnd_bind("<<Drop>>", self._ao_soltar_arquivos_externos)

    def _ao_soltar_arquivos_externos(self, event):
        bruto = str(getattr(event, "data", "") or "")
        caminhos = [
            (m.group(1) or m.group(2)).strip()
            for m in RE_DND_FILES.finditer(bruto)
            if (m.group(1) or m.group(2)).strip().lower().endswith(".pdf")
        ]
        if caminhos:
            self.carregar_arquivos(caminhos)

    def _ao_destruir(self, event):
        if event.widget is self.container:
            self._fechado = True
            self._encerrar_recursos()

    def _ao_fechar(self):
        self._fechado = True
        self._encerrar_recursos()
        if self._standalone:
            with suppress(Exception):
                self.root.destroy()

    def _encerrar_recursos(self):
        if self._resize_after_id is not None:
            with suppress(Exception):
                self.root.after_cancel(self._resize_after_id)
            self._resize_after_id = None
        for doc in list(self.documentos.values()):
            with suppress(Exception):
                doc.close()
        self.documentos.clear()
        self._cache_pil.clear()
        self._cache_tk.clear()
        self._photos_ativos.clear()

    # =========================================================================
    # CACHE DE MINIATURAS, RENDERIZAÇÃO DA GRADE E ZOOM
    # =========================================================================
    def _dimensoes_celula(self) -> tuple[int, int]:
        w = self.tamanho_miniatura + 30
        h = int(self.tamanho_miniatura * 1.28) + 50
        return w, h

    def _obter_miniatura_tk(self, doc_id: str, page_idx: int, rotacao: int):
        rot = rotacao % 360
        chave_pil = (doc_id, page_idx, rot)
        pil_base = self._cache_pil.get(chave_pil)
        if pil_base is None:
            pil_base = renderizar_pagina_pil(
                self.documentos[doc_id], page_idx, rot, largura_alvo=360, com_borda=True
            )
            self._cache_pil[chave_pil] = pil_base

        chave_tk = (doc_id, page_idx, rot, self.tamanho_miniatura)
        photo = self._cache_tk.get(chave_tk)
        if photo is None:
            cw, ch = self._dimensoes_celula()
            max_w = max(24, cw - 30)
            max_h = max(24, ch - 52)
            escala = min(max_w / max(pil_base.width, 1), max_h / max(pil_base.height, 1))
            nw = max(1, int(round(pil_base.width * escala)))
            nh = max(1, int(round(pil_base.height * escala)))
            img_red = pil_base.resize((nw, nh), _resample_lanczos())
            photo = ImageTk.PhotoImage(img_red)
            self._cache_tk[chave_tk] = photo
        return photo

    def _ao_mover_slider_zoom(self, val):
        novo = int(float(val))
        if novo == self.tamanho_miniatura:
            return
        self.tamanho_miniatura = novo
        self._cache_tk.clear()
        pct = int(round((novo / 175.0) * 100))
        self.lbl_zoom.config(text=f"Zoom: {pct}%")
        self._renderizar_grade(preservar_scroll=True)

    def _ao_rolar_grade(self, event):
        if event.state & 0x0004:
            passo = 20 if event.delta > 0 else -20
            novo = max(100, min(340, self.tamanho_miniatura + passo))
            self.slider_zoom.set(novo)
            return "break"
        topo, base = self.grade_canvas.yview()
        if not (topo <= 0.0 and base >= 1.0) and event.delta:
            passos = int(-1 * (event.delta / 120)) or (-1 if event.delta > 0 else 1)
            self.grade_canvas.yview_scroll(passos * 2, "units")
        return "break"

    def _ao_rolar_grade_linux(self, event, direcao: int):
        if event.state & 0x0004:
            novo = max(100, min(340, self.tamanho_miniatura - direcao * 20))
            self.slider_zoom.set(novo)
            return "break"
        topo, base = self.grade_canvas.yview()
        if not (topo <= 0.0 and base >= 1.0):
            self.grade_canvas.yview_scroll(direcao * 2, "units")
        return "break"

    def _ao_redimensionar_grade(self, _event=None):
        if self._resize_after_id is not None:
            with suppress(Exception):
                self.root.after_cancel(self._resize_after_id)
        self._resize_after_id = self.root.after(45, lambda: self._renderizar_grade(preservar_scroll=True))

    def _renderizar_grade(self, preservar_scroll: bool = True):
        self._resize_after_id = None
        if self._fechado or not self.grade_canvas.winfo_exists():
            return

        y_frac = self.grade_canvas.yview()[0] if preservar_scroll else 0.0
        cv = self.grade_canvas
        cv.delete("all")
        self._photos_ativos.clear()
        self._card_rects.clear()
        self._card_bg_ids.clear()
        self._card_txt_ids.clear()
        self._id_drop_line = None

        largura_cv = max(300, cv.winfo_width())
        altura_cv = max(240, cv.winfo_height())

        if not self.paginas:
            cv.create_text(
                largura_cv // 2,
                altura_cv // 2 - 14,
                text="📄",
                fill=CORES["fg_muted"],
                font=("Segoe UI Emoji", 34),
            )
            cv.create_text(
                largura_cv // 2,
                altura_cv // 2 + 30,
                text="Clique em '+ Adicionar PDFs' ou arraste arquivos PDF para esta área",
                fill=CORES["fg_muted"],
                font=("Segoe UI", 10, "bold"),
            )
            cv.configure(scrollregion=(0, 0, largura_cv, altura_cv))
            self._atualizar_estado()
            return

        cell_w, cell_h = self._dimensoes_celula()
        pad_ext = 12
        cols = max(1, (largura_cv - pad_ext * 2) // cell_w)
        self._cols_atual = cols

        for idx, pag in enumerate(self.paginas):
            r, c = divmod(idx, cols)
            x0 = pad_ext + c * cell_w
            y0 = pad_ext + r * cell_h
            x1 = x0 + cell_w - 10
            y1 = y0 + cell_h - 10
            self._card_rects.append((x0, y0, x1, y1))

            sel = idx in self.selecionados
            hov = idx == self._hover_idx
            bg = CORES["bg_card_sel"] if sel else (CORES["bg_card_hover"] if hov else CORES["bg_card_item"])
            brd = CORES["border_sel"] if sel else (CORES["border_strong"] if hov else CORES["border"])
            fg = "#FFFFFF" if sel else CORES["fg_sec"]

            id_bg = cv.create_rectangle(x0, y0, x1, y1, fill=bg, outline=brd, width=2)
            self._card_bg_ids.append(id_bg)

            photo = self._obter_miniatura_tk(pag["doc_id"], pag["page_idx"], pag["rotacao"])
            self._photos_ativos.append(photo)

            img_cx = (x0 + x1) // 2
            img_cy = y0 + (y1 - y0 - 28) // 2 + 2
            cv.create_image(img_cx, img_cy, image=photo, anchor="center")

            rot = pag["rotacao"] % 360
            sufixo = f" ({rot}°)" if rot != 0 else ""
            id_txt = cv.create_text(
                (x0 + x1) // 2,
                y1 - 14,
                text=f"Pág. {idx + 1}{sufixo}",
                fill=fg,
                font=("Segoe UI", 9, "bold" if sel else "normal"),
            )
            self._card_txt_ids.append(id_txt)

        linhas = math.ceil(len(self.paginas) / cols)
        altura_total = max(altura_cv, pad_ext * 2 + linhas * cell_h)
        cv.configure(scrollregion=(0, 0, largura_cv, altura_total))
        if preservar_scroll:
            cv.yview_moveto(y_frac)
        self._atualizar_estado()

    def _atualizar_estilos_cards(self):
        """Atualiza cores de seleção/hover sem precisar redesenhar imagens."""
        cv = self.grade_canvas
        for idx, (id_bg, id_txt) in enumerate(zip(self._card_bg_ids, self._card_txt_ids)):
            sel = idx in self.selecionados
            hov = idx == self._hover_idx
            bg = CORES["bg_card_sel"] if sel else (CORES["bg_card_hover"] if hov else CORES["bg_card_item"])
            brd = CORES["border_sel"] if sel else (CORES["border_strong"] if hov else CORES["border"])
            fg = "#FFFFFF" if sel else CORES["fg_sec"]
            cv.itemconfig(id_bg, fill=bg, outline=brd)
            cv.itemconfig(id_txt, fill=fg, font=("Segoe UI", 9, "bold" if sel else "normal"))
        self._atualizar_estado()

    def _hit_test_card(self, x_cv: float, y_cv: float) -> int | None:
        for idx, (x0, y0, x1, y1) in enumerate(self._card_rects):
            if x0 <= x_cv <= x1 and y0 <= y_cv <= y1:
                return idx
        return None

    # =========================================================================
    # INTERAÇÕES DE MOUSE (SELEÇÃO, HOVER, DRAG-AND-DROP DE REORDENAÇÃO)
    # =========================================================================
    def _ao_mover_mouse_grade(self, event):
        if self._drag_ativo:
            return
        idx = self._hit_test_card(self.grade_canvas.canvasx(event.x), self.grade_canvas.canvasy(event.y))
        if idx != self._hover_idx:
            self._hover_idx = idx
            self._atualizar_estilos_cards()

    def _ao_sair_mouse_grade(self, _event=None):
        if self._hover_idx is not None:
            self._hover_idx = None
            self._atualizar_estilos_cards()

    def _ao_pressionar_grade(self, event):
        self.grade_canvas.focus_set()
        x_cv = self.grade_canvas.canvasx(event.x)
        y_cv = self.grade_canvas.canvasy(event.y)
        idx = self._hit_test_card(x_cv, y_cv)

        self._drag_press_pos = (event.x, event.y)
        self._drag_press_idx = idx
        self._drag_ativo = False
        self._drag_defer_selecao = False
        self._drag_destino = None

        ctrl = bool(event.state & 0x0004)
        shift = bool(event.state & 0x0001)

        if idx is None:
            if not ctrl and not shift:
                self.selecionados.clear()
                self._atualizar_estilos_cards()
            return

        if shift and self._ultimo_clicado is not None:
            a, b = sorted((self._ultimo_clicado, idx))
            if not ctrl:
                self.selecionados.clear()
            self.selecionados.update(range(a, b + 1))
            self._atualizar_estilos_cards()
        elif ctrl:
            if idx in self.selecionados:
                self.selecionados.discard(idx)
            else:
                self.selecionados.add(idx)
            self._ultimo_clicado = idx
            self._atualizar_estilos_cards()
        else:
            if idx in self.selecionados and len(self.selecionados) > 1:
                # Mantém seleção múltipla caso o usuário comece a arrastar todas juntas
                self._drag_defer_selecao = True
            else:
                self.selecionados = {idx}
                self._ultimo_clicado = idx
                self._atualizar_estilos_cards()

    def _calcular_slot_insercao(self, x_cv: float, y_cv: float) -> tuple[int, int, int, int]:
        """Retorna (indice_insercao, x_linha, y0_linha, y1_linha)."""
        if not self._card_rects:
            return 0, 10, 10, 120

        idx_alvo = self._hit_test_card(x_cv, y_cv)
        if idx_alvo is not None:
            x0, y0, x1, y1 = self._card_rects[idx_alvo]
            depois = x_cv > (x0 + x1) / 2.0
            slot = idx_alvo + (1 if depois else 0)
            x_lin = (x1 + 5) if depois else (x0 - 5)
            return slot, int(x_lin), y0, y1

        # Encontra a linha vertical mais próxima
        melhor_idx = len(self._card_rects) - 1
        for i, (x0, y0, x1, y1) in enumerate(self._card_rects):
            if y0 - 12 <= y_cv <= y1 + 12:
                melhor_idx = i
                if x_cv < (x0 + x1) / 2.0:
                    return i, x0 - 5, y0, y1
        x0, y0, x1, y1 = self._card_rects[melhor_idx]
        return melhor_idx + 1, x1 + 5, y0, y1

    def _ao_arrastar_grade(self, event):
        if self._drag_press_pos is None or self._drag_press_idx is None or not self.selecionados:
            return

        dx = abs(event.x - self._drag_press_pos[0])
        dy = abs(event.y - self._drag_press_pos[1])
        if not self._drag_ativo and (dx > 8 or dy > 8):
            self._drag_ativo = True
            self._drag_defer_selecao = False
            self.grade_canvas.config(cursor="fleur")

        if not self._drag_ativo:
            return

        # Auto-scroll suave nas bordas superior/inferior
        h_vis = self.grade_canvas.winfo_height()
        if event.y < 32:
            self.grade_canvas.yview_scroll(-1, "units")
        elif event.y > h_vis - 32:
            self.grade_canvas.yview_scroll(1, "units")

        x_cv = self.grade_canvas.canvasx(event.x)
        y_cv = self.grade_canvas.canvasy(event.y)
        slot, x_lin, y0, y1 = self._calcular_slot_insercao(x_cv, y_cv)
        self._drag_destino = slot

        if self._id_drop_line is not None:
            self.grade_canvas.delete(self._id_drop_line)
        self._id_drop_line = self.grade_canvas.create_line(x_lin, y0, x_lin, y1, fill="#3B82F6", width=4)

    def _ao_soltar_grade(self, _event):
        if self._id_drop_line is not None:
            self.grade_canvas.delete(self._id_drop_line)
            self._id_drop_line = None
        self.grade_canvas.config(cursor="")

        if self._drag_ativo and self._drag_destino is not None and self.selecionados:
            self._reordenar_selecionadas_para(self._drag_destino)
        elif self._drag_defer_selecao and self._drag_press_idx is not None:
            self.selecionados = {self._drag_press_idx}
            self._ultimo_clicado = self._drag_press_idx
            self._atualizar_estilos_cards()

        self._drag_ativo = False
        self._drag_defer_selecao = False
        self._drag_press_pos = None
        self._drag_press_idx = None
        self._drag_destino = None

    def _reordenar_selecionadas_para(self, slot_destino: int):
        indices_sel = sorted(self.selecionados)
        if not indices_sel:
            return

        selecionados_pags = [self.paginas[i] for i in indices_sel]
        restantes = [p for i, p in enumerate(self.paginas) if i not in self.selecionados]

        ajustado = slot_destino - sum(1 for i in indices_sel if i < slot_destino)
        ajustado = max(0, min(len(restantes), ajustado))

        nova_lista = restantes[:ajustado] + selecionados_pags + restantes[ajustado:]
        if nova_lista == self.paginas:
            return

        self._registrar_undo()
        self.paginas = nova_lista
        self.selecionados = set(range(ajustado, ajustado + len(selecionados_pags)))
        self._ultimo_clicado = ajustado
        self._renderizar_grade(preservar_scroll=True)

    def _ao_duplo_clique_grade(self, event):
        idx = self._hit_test_card(self.grade_canvas.canvasx(event.x), self.grade_canvas.canvasy(event.y))
        if idx is not None:
            self.abrir_visualizacao(idx)

    def _ao_botao_direito_grade(self, event):
        self.grade_canvas.focus_set()
        idx = self._hit_test_card(self.grade_canvas.canvasx(event.x), self.grade_canvas.canvasy(event.y))
        if idx is None:
            return
        if idx not in self.selecionados:
            self.selecionados = {idx}
            self._ultimo_clicado = idx
            self._atualizar_estilos_cards()

        if self._menu_ctx is not None:
            with suppress(Exception):
                self._menu_ctx.destroy()

        qtd = len(self.selecionados)
        menu = tk.Menu(
            self.root,
            tearoff=0,
            bg=CORES["bg_card"],
            fg=CORES["fg_text"],
            activebackground=CORES["accent"],
            activeforeground="#FFFFFF",
            font=("Segoe UI", 9),
        )
        self._menu_ctx = menu

        menu.add_command(label="🔍  Ampliar página", command=lambda i=idx: self.abrir_visualizacao(i))
        menu.add_separator()
        menu.add_command(label="↻  Girar 90° Direita (Ctrl+R)", command=lambda: self.girar_selecionadas(90))
        menu.add_command(label="↺  Girar 90° Esquerda (Ctrl+Shift+R)", command=lambda: self.girar_selecionadas(-90))
        menu.add_command(label="❐  Duplicar (Ctrl+D)", command=self.duplicar_selecionadas)
        menu.add_command(
            label="🗑️  Excluir (Del)",
            foreground=CORES["danger_fg"],
            activeforeground="#FFFFFF",
            command=self.excluir_selecionadas,
        )
        menu.add_separator()
        txt_imp = "🖨  Imprimir esta página..." if qtd == 1 else f"🖨  Imprimir {qtd} selecionadas..."
        menu.add_command(label=txt_imp, command=lambda: self.abrir_impressao())

        txt_sel = "💾  Salvar esta página em PDF..." if qtd == 1 else f"💾  Salvar {qtd} selecionadas em 1 PDF..."
        menu.add_command(label=txt_sel, command=self.salvar_selecionadas_unico)
        menu.add_command(
            label=f"📂  Salvar {qtd} selecionada(s) em arquivos individuais...",
            command=self.salvar_individuais,
        )

        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    # =========================================================================
    # HISTÓRICO UNDO / REDO (CTRL+Z / CTRL+Y)
    # =========================================================================
    def _capturar_estado(self) -> tuple[list[dict], set[int]]:
        return ([dict(p) for p in self.paginas], set(self.selecionados))

    def _registrar_undo(self):
        self._historico_undo.append(self._capturar_estado())
        if len(self._historico_undo) > self.LIMITE_HISTORICO:
            self._historico_undo.pop(0)
        self._historico_redo.clear()

    def desfazer(self):
        if not self._historico_undo:
            return
        self._historico_redo.append(self._capturar_estado())
        if len(self._historico_redo) > self.LIMITE_HISTORICO:
            self._historico_redo.pop(0)
        pags, sel = self._historico_undo.pop()
        self.paginas = pags
        self.selecionados = sel
        self._renderizar_grade(preservar_scroll=True)

    def refazer(self):
        if not self._historico_redo:
            return
        self._historico_undo.append(self._capturar_estado())
        if len(self._historico_undo) > self.LIMITE_HISTORICO:
            self._historico_undo.pop(0)
        pags, sel = self._historico_redo.pop()
        self.paginas = pags
        self.selecionados = sel
        self._renderizar_grade(preservar_scroll=True)

    # =========================================================================
    # CARREGAMENTO E MANIPULAÇÃO DE PÁGINAS
    # =========================================================================
    def abrir_pdfs(self):
        caminhos = filedialog.askopenfilenames(
            title="Selecionar arquivos PDF",
            filetypes=[("Arquivos PDF", "*.pdf")],
            parent=_resolver_janela_pai(self.root),
        )
        if caminhos:
            self.carregar_arquivos(list(caminhos))

    def carregar_arquivos(self, caminhos: list[str]):
        self.root.config(cursor="watch")
        self.root.update_idletasks()
        estado_antes = self._capturar_estado()
        adicionadas = 0
        erros = []

        try:
            for caminho in caminhos:
                try:
                    dados = Path(caminho).read_bytes()
                    doc = fitz.open(stream=dados, filetype="pdf")
                    doc_id = str(uuid.uuid4())
                    self.documentos[doc_id] = doc
                    nome_arq = Path(caminho).name

                    for idx in range(len(doc)):
                        self.paginas.append({
                            "doc_id": doc_id,
                            "page_idx": idx,
                            "rotacao": 0,
                            "origem": nome_arq,
                        })
                        adicionadas += 1
                except Exception as exc:
                    erros.append(f"{Path(caminho).name}: {exc}")
        finally:
            self.root.config(cursor="")

        if adicionadas > 0:
            self._historico_undo.append(estado_antes)
            if len(self._historico_undo) > self.LIMITE_HISTORICO:
                self._historico_undo.pop(0)
            self._historico_redo.clear()

        self._renderizar_grade(preservar_scroll=True)
        if erros:
            messagebox.showwarning("Erro ao abrir", "\n".join(erros), parent=_resolver_janela_pai(self.root))

    def selecionar_todas(self):
        if self.paginas:
            self.selecionados = set(range(len(self.paginas)))
            self._atualizar_estilos_cards()

    def limpar_selecao(self):
        if self.selecionados:
            self.selecionados.clear()
            self._atualizar_estilos_cards()

    def girar_selecionadas(self, angulo: int):
        if self.selecionados:
            self.girar_indices(sorted(self.selecionados), angulo)

    def girar_indices(self, indices: list[int], angulo: int):
        validos = [i for i in indices if 0 <= i < len(self.paginas)]
        if not validos:
            return
        self._registrar_undo()
        for i in validos:
            self.paginas[i]["rotacao"] = (self.paginas[i]["rotacao"] + angulo) % 360
        self._renderizar_grade(preservar_scroll=True)

    def duplicar_selecionadas(self):
        if not self.selecionados:
            return
        self._registrar_undo()
        linhas = sorted(self.selecionados)
        novas_sel = set()
        desloc = 0
        for i in linhas:
            pos = i + desloc
            copia = dict(self.paginas[pos])
            self.paginas.insert(pos + 1, copia)
            novas_sel.add(pos + 1)
            desloc += 1
        self.selecionados = novas_sel
        self._renderizar_grade(preservar_scroll=True)

    def excluir_selecionadas(self):
        if not self.selecionados:
            return
        self._registrar_undo()
        for i in sorted(self.selecionados, reverse=True):
            self.paginas.pop(i)
        self.selecionados.clear()
        self._ultimo_clicado = None
        self._renderizar_grade(preservar_scroll=True)

    def limpar_tudo(self):
        if not self.paginas:
            return
        # Mantém documentos abertos em memória para que Ctrl+Z recupere instantaneamente
        self._registrar_undo()
        self.paginas.clear()
        self.selecionados.clear()
        self._ultimo_clicado = None
        self._renderizar_grade(preservar_scroll=False)

    def abrir_visualizacao(self, idx: int):
        if 0 <= idx < len(self.paginas):
            JanelaVisualizacao(self, idx)

    def abrir_impressao(self, indices_preselecionados: list[int] | None = None):
        if not self.paginas:
            return
        JanelaImpressao(self, indices_preselecionados=indices_preselecionados)

    # =========================================================================
    # SALVAMENTO FLEXÍVEL (ÚNICO, SELECIONADAS, INDIVIDUAIS)
    # =========================================================================
    def salvar_tudo(self):
        if not self.paginas:
            return
        self.salvar_lista_em_unico_pdf(self.paginas, "documento_organizado.pdf")

    def salvar_selecionadas_unico(self):
        indices = sorted(self.selecionados)
        if not indices:
            messagebox.showinfo(
                "Nenhuma página selecionada",
                "Selecione uma ou mais páginas primeiro.",
                parent=_resolver_janela_pai(self.root),
            )
            return
        pags = [self.paginas[i] for i in indices]
        nome_padrao = f"pagina_{indices[0] + 1:02d}.pdf" if len(indices) == 1 else "paginas_selecionadas.pdf"
        self.salvar_lista_em_unico_pdf(pags, nome_padrao)

    def salvar_lista_em_unico_pdf(self, lista_paginas: list[dict], nome_sugerido: str, parent_override=None):
        pai = parent_override or _resolver_janela_pai(self.root)
        caminho = filedialog.asksaveasfilename(
            title="Salvar PDF",
            initialfile=nome_sugerido,
            defaultextension=".pdf",
            filetypes=[("Arquivo PDF", "*.pdf")],
            parent=pai,
        )
        if not caminho:
            return
        if not caminho.lower().endswith(".pdf"):
            caminho += ".pdf"

        try:
            novo_doc = fitz.open()
            for pag in lista_paginas:
                origem = self.documentos[pag["doc_id"]]
                novo_doc.insert_pdf(origem, from_page=pag["page_idx"], to_page=pag["page_idx"])
                if pag["rotacao"] % 360 != 0:
                    p = novo_doc[-1]
                    p.set_rotation((p.rotation + pag["rotacao"]) % 360)

            novo_doc.save(caminho, garbage=4, deflate=True)
            novo_doc.close()
            messagebox.showinfo(
                "Salvo com sucesso",
                f"{len(lista_paginas)} página(s) salva(s) em:\n{caminho}",
                parent=pai,
            )
        except Exception as exc:
            messagebox.showerror("Erro ao salvar", str(exc), parent=pai)

    def salvar_individuais(self):
        indices = sorted(self.selecionados)
        escopo = "selecionada(s)"
        if not indices:
            indices = list(range(len(self.paginas)))
            escopo = "da grade"
        if not indices:
            return

        if len(indices) == 1:
            self.salvar_lista_em_unico_pdf([self.paginas[indices[0]]], f"pagina_{indices[0] + 1:02d}.pdf")
            return

        pai = _resolver_janela_pai(self.root)
        pasta = filedialog.askdirectory(
            title=f"Escolha a pasta para salvar {len(indices)} página(s) {escopo} individualmente",
            parent=pai,
        )
        if not pasta:
            return

        digitos = max(2, len(str(len(self.paginas))))
        try:
            for idx in indices:
                num_pag = idx + 1
                destino = Path(pasta) / f"pagina_{num_pag:0{digitos}d}.pdf"
                contador = 1
                while destino.exists():
                    destino = Path(pasta) / f"pagina_{num_pag:0{digitos}d}_{contador}.pdf"
                    contador += 1

                pag = self.paginas[idx]
                novo_doc = fitz.open()
                origem = self.documentos[pag["doc_id"]]
                novo_doc.insert_pdf(origem, from_page=pag["page_idx"], to_page=pag["page_idx"])
                if pag["rotacao"] % 360 != 0:
                    p = novo_doc[-1]
                    p.set_rotation((p.rotation + pag["rotacao"]) % 360)

                novo_doc.save(str(destino), garbage=4, deflate=True)
                novo_doc.close()

            messagebox.showinfo(
                "Exportação concluída",
                f"{len(indices)} arquivos PDF individuais salvos em:\n{pasta}",
                parent=pai,
            )
        except Exception as exc:
            messagebox.showerror("Erro ao salvar individuais", str(exc), parent=pai)

    def _atualizar_estado(self):
        total = len(self.paginas)
        sel = len(self.selecionados)
        tem_pags = total > 0
        tem_sel = sel > 0

        self.btn_desfazer.config(state="normal" if self._historico_undo else "disabled")
        self.btn_girar.config(state="normal" if tem_sel else "disabled")
        self.btn_duplicar.config(state="normal" if tem_sel else "disabled")
        self.btn_excluir.config(state="normal" if tem_sel else "disabled")
        self.btn_limpar.config(state="normal" if tem_pags else "disabled")
        self.btn_imprimir.config(state="normal" if tem_pags else "disabled")
        self.btn_salvar_sel.config(state="normal" if tem_sel else "disabled")
        self.btn_salvar_ind.config(state="normal" if tem_pags else "disabled")
        self.btn_salvar_tudo.config(state="normal" if tem_pags else "disabled")

        if total == 0:
            self.lbl_status.config(text="Arraste PDFs aqui ou clique em '+ Adicionar PDFs'")
        else:
            self.lbl_status.config(text=f"{total} página(s) no total  •  {sel} selecionada(s)")


# =============================================================================
# PONTO DE ENTRADA CHAMADO PELA CENTRAL MODULAR (MODO INTEGRADO EM ABA)
# =============================================================================
def iniciar(root, voltar_menu_callback=None):
    """Inicializa o Organizador de PDF integrado na aba da Central (ou avulso)."""
    root.title("Organizador de PDF")
    root.configure(bg=CORES["bg_main"])

    ok, erro = garantir_bibliotecas_carregadas(parent=root)
    if not ok:
        aviso = tk.Frame(root, bg=CORES["bg_main"], padx=28, pady=28)
        aviso.pack(fill="both", expand=True)
        tk.Label(
            aviso,
            text="⚠️  Dependências obrigatórias ausentes",
            bg=CORES["bg_main"],
            fg=CORES["warn_fg"],
            font=("Segoe UI", 13, "bold"),
        ).pack(pady=(30, 8))
        tk.Label(
            aviso,
            text=erro,
            bg=CORES["bg_main"],
            fg=CORES["fg_text"],
            font=("Segoe UI", 9),
            justify="center",
            wraplength=540,
        ).pack(pady=(0, 18))

        btns = tk.Frame(aviso, bg=CORES["bg_main"])
        btns.pack()
        _criar_btn_flat(
            btns,
            "↻ Tentar novamente",
            lambda: (aviso.destroy(), iniciar(root, voltar_menu_callback)),
            bg=CORES["accent"],
            hover_bg=CORES["accent_hover"],
            padx=14,
            pady=6,
        ).pack(side="left", padx=6)
        if callable(voltar_menu_callback):
            _criar_btn_flat(btns, "← Voltar ao Menu", voltar_menu_callback, padx=14, pady=6).pack(side="left", padx=6)
        return None

    return OrganizadorPDFApp(root, voltar_menu_callback=voltar_menu_callback)


if __name__ == "__main__":
    try:
        if HAS_DND:
            from tkinterdnd2 import TkinterDnD
            janela = TkinterDnD.Tk()
        else:
            janela = tk.Tk()
        iniciar(janela)
        janela.mainloop()
    except Exception:
        detalhe = traceback.format_exc()
        try:
            r = tk.Tk()
            r.withdraw()
            messagebox.showerror("Erro ao abrir Organizador de PDF", detalhe[:1400])
            r.destroy()
        except Exception:
            print(detalhe)