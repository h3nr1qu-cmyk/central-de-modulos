MODULO_INFO = {
    'nome': 'Gerador De Exe',
    'descricao': 'Script Python independente (abre em janela separada).',
    'cor': '#4D3F72',
    'icone': '⚙️',
    'ordem': 999,
}

import ast
import ctypes
import importlib.util
import json
import os
import queue
import subprocess
import sys
import tempfile
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

PASTA_ATUAL = os.path.dirname(os.path.abspath(__file__))
ARQUIVO_CONFIG = os.path.join(PASTA_ATUAL, "gerador_exe_config.json")
PASTA_MODULOS_SISTEMA = os.path.join(
    os.environ.get("ProgramFiles") or r"C:\Program Files", "MODULOS"
)

# 1. Biblioteca padrão completa do Python
MODULOS_STDLIB = (
    # Arquivos, diretórios e compactação
    "os", "sys", "pathlib", "shutil", "glob", "fnmatch", "tempfile", "stat",
    "filecmp", "linecache", "io", "zipfile", "tarfile", "gzip", "bz2", "lzma",
    # Formatos de dados, banco e texto
    "json", "csv", "sqlite3", "configparser", "tomllib", "xml", "xml.etree.ElementTree",
    "xml.dom", "xml.dom.minidom", "xml.sax", "html", "html.parser", "re", "string",
    "textwrap", "difflib", "unicodedata", "codecs", "locale", "struct", "pprint",
    # Matemática, datas e estatística
    "math", "cmath", "decimal", "fractions", "random", "statistics", "datetime",
    "calendar", "time", "zoneinfo", "bisect", "heapq", "array", "collections",
    "itertools", "functools", "operator", "copy", "enum", "dataclasses", "typing",
    # Segurança, hash e serialização
    "hashlib", "hmac", "secrets", "base64", "binascii", "uuid", "pickle", "shelve",
    # Rede, web e e-mail
    "urllib", "urllib.request", "urllib.parse", "urllib.error", "http", "http.client",
    "http.server", "socket", "ssl", "ftplib", "smtplib", "imaplib", "poplib",
    "email", "email.mime", "email.mime.text", "email.mime.multipart",
    "email.mime.base", "email.mime.application", "email.encoders", "email.utils",
    "ipaddress", "webbrowser",
    # Sistema, processos, concorrência e Windows
    "subprocess", "threading", "multiprocessing", "concurrent", "concurrent.futures",
    "queue", "asyncio", "sched", "signal", "logging", "logging.handlers", "argparse",
    "getopt", "getpass", "platform", "ctypes", "ctypes.wintypes", "winreg", "winsound",
    "msvcrt", "inspect", "importlib", "importlib.util", "runpy", "ast", "traceback",
    "warnings", "contextlib", "atexit", "gc", "weakref", "timeit",
    # Interface Tkinter completa
    "tkinter", "tkinter.ttk", "tkinter.filedialog", "tkinter.messagebox",
    "tkinter.simpledialog", "tkinter.colorchooser", "tkinter.scrolledtext",
    "tkinter.font", "tkinter.commondialog", "tkinter.dnd",
)

# 2. Pacotes que precisam de --collect-all
PACOTES_COLLECT_ALL = (
    "tkinterdnd2",
    "openpyxl",
    "PIL",
    "pypdf",
    "pdfplumber",
    "pdfminer",
    "docx",
    "fitz",
    "pymupdf",
    "pypdfium2",
    "certifi",
    "tzdata",
    "customtkinter",
    "ttkbootstrap",
    "pytesseract",
)

# 3. Pacotes pesados/populares com hooks próprios no PyInstaller
PACOTES_HIDDEN = (
    # Planilhas e dados
    "pandas", "numpy", "scipy", "xlrd", "xlsxwriter", "et_xmlfile", "odf",
    "dateutil", "pytz", "unidecode",
    # PDF e Word
    "PyPDF2", "reportlab", "fpdf", "pikepdf", "docx2pdf", "lxml", "lxml.etree",
    "bs4", "soupsieve",
    # Imagens e gráficos
    "PIL.ImageTk", "PIL.ImageOps", "PIL.ImageDraw", "PIL.ImageFont", "PIL.ImageFilter",
    "matplotlib", "matplotlib.pyplot", "matplotlib.backends.backend_tkagg", "cv2", "qrcode",
    # Automação Windows (pywin32)
    "pythoncom", "pywintypes", "win32com", "win32com.client", "win32com.shell",
    "win32api", "win32con", "win32gui", "win32process", "win32print", "win32event",
    # Rede, monitoramento e automação de desktop/web
    "requests", "urllib3", "charset_normalizer", "chardet", "idna",
    "pyautogui", "pyperclip", "keyboard", "mouse", "schedule", "watchdog",
    "watchdog.observers", "watchdog.events", "psutil", "selenium", "webdriver_manager",
)

MODULOS_IGNORAR_AST = {"PyInstaller", "pip", "setuptools", "wheel", "pkg_resources", "pytest"}


def instalado(nome_modulo: str) -> bool:
    try:
        return importlib.util.find_spec(nome_modulo) is not None
    except Exception:
        return False


def escanear_imports_nos_modulos(*pastas) -> set:
    """Lê todos os arquivos .py nas pastas de módulos e extrai automaticamente seus imports."""
    descobertos = set()
    for pasta in pastas:
        if not pasta or not os.path.isdir(pasta):
            continue
        for arq in os.listdir(pasta):
            if not arq.lower().endswith(".py"):
                continue
            caminho = os.path.join(pasta, arq)
            try:
                with open(caminho, "r", encoding="utf-8", errors="ignore") as f:
                    arvore = ast.parse(f.read(), filename=arq)
            except SyntaxError:
                continue

            for node in ast.walk(arvore):
                if isinstance(node, ast.Import):
                    for alias in node.names:
                        raiz = alias.name.split(".")[0]
                        if raiz and raiz not in MODULOS_IGNORAR_AST:
                            descobertos.add(alias.name)
                elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
                    raiz = node.module.split(".")[0]
                    if raiz and raiz not in MODULOS_IGNORAR_AST:
                        descobertos.add(node.module)
    return descobertos


def converter_png_para_ico(caminho_png: str, destino_ico: str) -> str:
    """Converte PNG para .ico multi-resolução (16x16 até 256x256) centralizado em quadrado."""
    from PIL import Image

    img = Image.open(caminho_png).convert("RGBA")

    lado = max(img.width, img.height)
    quadrado = Image.new("RGBA", (lado, lado), (0, 0, 0, 0))
    offset = ((lado - img.width) // 2, (lado - img.height) // 2)
    quadrado.paste(img, offset, img)

    tamanhos = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    quadrado.save(destino_ico, format="ICO", sizes=tamanhos)
    return destino_ico


def criar_runtime_hook_icone(nome_app: str, nome_arquivo_ico: str) -> str:
    """Cria um runtime hook que aplica o ícone na barra de tarefas e em todas as janelas Tkinter."""
    codigo_hook = f'''
import os
import sys

def _aplicar_icone_global():
    # 1. Define AppUserModelID no Windows para a barra de tarefas usar o ícone do .exe
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("app.{nome_app}.exe")
        except Exception:
            pass

    # 2. Localiza o arquivo .ico embutido no executável
    base_dir = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(sys.executable)))
    caminho_ico = os.path.join(base_dir, {nome_arquivo_ico!r})
    if not os.path.isfile(caminho_ico):
        return

    # 3. Aplica automaticamente o ícone em todas as janelas Tkinter (Tk e Toplevel)
    try:
        import tkinter as tk

        _tk_init_original = tk.Tk.__init__
        _top_init_original = tk.Toplevel.__init__

        def _tk_init_com_icone(self, *args, **kwargs):
            _tk_init_original(self, *args, **kwargs)
            try:
                self.iconbitmap(default=caminho_ico)
            except Exception:
                pass

        def _top_init_com_icone(self, *args, **kwargs):
            _top_init_original(self, *args, **kwargs)
            try:
                self.iconbitmap(caminho_ico)
            except Exception:
                pass

        tk.Tk.__init__ = _tk_init_com_icone
        tk.Toplevel.__init__ = _top_init_com_icone
    except Exception:
        pass

_aplicar_icone_global()
'''
    tmp_hook = tempfile.NamedTemporaryFile(
        mode="w", suffix="_hook_icone.py", encoding="utf-8", delete=False
    )
    tmp_hook.write(codigo_hook.strip() + "\n")
    tmp_hook.close()
    return tmp_hook.name


def aplicar_barra_titulo_escura(janela: tk.Tk):
    """Ativa a barra de título escura nativa no Windows 10/11."""
    if sys.platform != "win32":
        return
    try:
        janela.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(janela.winfo_id())
        valor = ctypes.c_int(2)
        for atributo in (20, 19):
            ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, atributo, ctypes.byref(valor), ctypes.sizeof(valor)
            )
    except Exception:
        pass


class ToggleSwitch(tk.Canvas):
    """Interruptor moderno estilo pill desenhado em Canvas."""

    def __init__(
        self,
        parent,
        variable: tk.BooleanVar,
        bg_parent: str,
        on_color: str = "#3B82F6",
        off_color: str = "#334155",
        knob_color: str = "#F8FAFC",
        command=None,
    ):
        super().__init__(
            parent,
            width=42,
            height=22,
            bg=bg_parent,
            highlightthickness=0,
            bd=0,
            cursor="hand2",
        )
        self.variable = variable
        self.on_color = on_color
        self.off_color = off_color
        self.knob_color = knob_color
        self.command = command
        self._habilitado = True

        self.bind("<Button-1>", self._alternar)
        self.variable.trace_add("write", lambda *_: self._desenhar())
        self._desenhar()

    def set_enabled(self, habilitado: bool):
        self._habilitado = habilitado
        self.configure(cursor="hand2" if habilitado else "arrow")
        self._desenhar()

    def _alternar(self, _event=None):
        if not self._habilitado:
            return
        self.variable.set(not self.variable.get())
        if self.command:
            self.command()

    def _desenhar(self):
        self.delete("all")
        ligado = self.variable.get()
        if not self._habilitado:
            cor_trilho = "#1E293B"
            cor_bola = "#64748B"
        else:
            cor_trilho = self.on_color if ligado else self.off_color
            cor_bola = self.knob_color

        # Trilho arredondado
        self.create_oval(2, 2, 20, 20, fill=cor_trilho, outline=cor_trilho)
        self.create_oval(22, 2, 40, 20, fill=cor_trilho, outline=cor_trilho)
        self.create_rectangle(11, 2, 31, 20, fill=cor_trilho, outline=cor_trilho)

        # Botão deslizante
        if ligado:
            self.create_oval(24, 4, 38, 18, fill=cor_bola, outline=cor_bola)
        else:
            self.create_oval(4, 4, 18, 18, fill=cor_bola, outline=cor_bola)


class GeradorExeApp:
    # Paleta Dark Slate refinada
    BG_APP = "#0B1120"
    BG_CARD = "#131C31"
    BG_CARD_ALT = "#18233B"
    BG_INPUT = "#090F1C"
    BG_BTN_SEC = "#1E293B"
    BG_BTN_SEC_HOVER = "#334155"
    BORDER = "#24324B"
    BORDER_FOCUS = "#3B82F6"

    FG_TITULO = "#F8FAFC"
    FG_TEXTO = "#E2E8F0"
    FG_MUTED = "#94A3B8"
    FG_SUBTLE = "#64748B"

    ACCENT = "#3B82F6"
    ACCENT_HOVER = "#2563EB"
    SUCCESS = "#10B981"
    SUCCESS_HOVER = "#059669"
    WARNING = "#F59E0B"
    DANGER = "#EF4444"
    DANGER_HOVER = "#DC2626"

    ETAPAS = ("Preparando", "Analisando", "Empacotando", "Finalizado")

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Gerador de Executáveis (.EXE) — PyInstaller Studio")
        self.root.geometry("1040x680")
        self.root.minsize(900, 610)
        self.root.configure(bg=self.BG_APP)

        self.processo_atual = None
        self.fila_logs = queue.Queue()
        self.em_execucao = False
        self.ultima_pasta_saida = ""
        self.inicio_compilacao = 0.0
        self._preview_img_ref = None
        self._switches = []
        self._entries_navegacao = []

        # Variáveis de controle
        self.var_script = tk.StringVar()
        self.var_nome_app = tk.StringVar()
        self.var_icone = tk.StringVar()
        self.var_pasta_saida = tk.StringVar()
        self.var_onefile = tk.BooleanVar(value=True)
        self.var_windowed = tk.BooleanVar(value=True)
        self.var_pacote_completo = tk.BooleanVar(value=True)
        self.var_escanear_modulos = tk.BooleanVar(value=True)

        self._carregar_preferencias()
        self._configurar_estilos()
        self._construir_interface()
        aplicar_barra_titulo_escura(self.root)

        # Atualiza preview em tempo real ao digitar nome ou escolher ícone
        self.var_nome_app.trace_add("write", lambda *_: self._atualizar_card_identidade())
        self.var_script.trace_add("write", lambda *_: self._atualizar_card_identidade())
        self.var_icone.trace_add("write", lambda *_: self._atualizar_preview_icone())

        self._atualizar_card_identidade()
        self._atualizar_preview_icone()
        self._processar_fila_logs()

    def _carregar_preferencias(self):
        try:
            if os.path.isfile(ARQUIVO_CONFIG):
                with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                    dados = json.load(f)
                self.var_onefile.set(bool(dados.get("onefile", True)))
                self.var_windowed.set(bool(dados.get("windowed", True)))
                self.var_pacote_completo.set(bool(dados.get("pacote_completo", True)))
                self.var_escanear_modulos.set(bool(dados.get("escanear_modulos", True)))
                pasta_salva = dados.get("pasta_saida", "")
                if pasta_salva and os.path.isdir(pasta_salva):
                    self.var_pasta_saida.set(pasta_salva)
        except Exception:
            pass

    def _salvar_preferencias(self):
        dados = {
            "onefile": self.var_onefile.get(),
            "windowed": self.var_windowed.get(),
            "pacote_completo": self.var_pacote_completo.get(),
            "escanear_modulos": self.var_escanear_modulos.get(),
            "pasta_saida": self.var_pasta_saida.get().strip(),
        }
        try:
            with open(ARQUIVO_CONFIG, "w", encoding="utf-8") as f:
                json.dump(dados, f, indent=2, ensure_ascii=False)
        except Exception:
            pass

    def _configurar_estilos(self):
        style = ttk.Style()
        style.theme_use("clam")

        style.configure(
            "Modern.Horizontal.TProgressbar",
            troughcolor=self.BG_INPUT,
            background=self.ACCENT,
            bordercolor=self.BG_CARD,
            lightcolor=self.ACCENT,
            darkcolor=self.ACCENT,
            thickness=7,
        )

        style.configure(
            "Dark.Vertical.TScrollbar",
            gripcount=0,
            background="#2B3B55",
            darkcolor="#2B3B55",
            lightcolor="#2B3B55",
            troughcolor=self.BG_INPUT,
            bordercolor=self.BG_INPUT,
            arrowcolor=self.FG_MUTED,
            relief="flat",
            width=11,
        )
        style.map(
            "Dark.Vertical.TScrollbar",
            background=[("active", "#3E5275"), ("pressed", "#4F6791")],
        )

    def _criar_botao(
        self,
        parent,
        texto,
        comando,
        bg,
        hover_bg,
        fg="#FFFFFF",
        font=("Segoe UI", 9, "bold"),
        padx=14,
        pady=7,
        border_color=None,
    ):
        btn = tk.Button(
            parent,
            text=texto,
            command=comando,
            bg=bg,
            fg=fg,
            activebackground=hover_bg,
            activeforeground=fg,
            disabledforeground="#64748B",
            relief="flat",
            bd=0,
            cursor="hand2",
            font=font,
            padx=padx,
            pady=pady,
            highlightthickness=1 if border_color else 0,
            highlightbackground=border_color or bg,
        )
        btn._cor_normal = bg
        btn._cor_hover = hover_bg

        def on_enter(_):
            if btn["state"] == "normal":
                btn.configure(bg=btn._cor_hover)

        def on_leave(_):
            if btn["state"] == "normal":
                btn.configure(bg=btn._cor_normal)

        btn.bind("<Enter>", on_enter)
        btn.bind("<Leave>", on_leave)
        return btn

    def _configurar_entry_ux(self, entry: tk.Entry):
        """Seleciona todo o texto ao focar e avança para o próximo campo com Enter."""
        self._entries_navegacao.append(entry)

        def selecionar_tudo(_event):
            entry.after(10, lambda: (entry.select_range(0, tk.END), entry.icursor(tk.END)))

        def proximo_campo(_event):
            try:
                idx = self._entries_navegacao.index(entry)
                prox = self._entries_navegacao[(idx + 1) % len(self._entries_navegacao)]
                prox.focus_set()
            except ValueError:
                pass
            return "break"

        entry.bind("<FocusIn>", selecionar_tudo)
        entry.bind("<Return>", proximo_campo)

    def _criar_entry_estilizado(self, parent, var: tk.StringVar) -> tk.Entry:
        entry = tk.Entry(
            parent,
            textvariable=var,
            bg=self.BG_INPUT,
            fg=self.FG_TITULO,
            insertbackground=self.FG_TITULO,
            selectbackground=self.ACCENT,
            selectforeground="#FFFFFF",
            relief="flat",
            font=("Segoe UI", 10),
            highlightthickness=1,
            highlightbackground=self.BORDER,
            highlightcolor=self.BORDER_FOCUS,
        )
        self._configurar_entry_ux(entry)
        return entry

    def _criar_badge_ambiente(self, parent, nome: str, ok: bool):
        cor_fundo = "#0D2B24" if ok else "#2D161A"
        cor_borda = "#155E4B" if ok else "#7F1D1D"
        cor_texto = "#34D399" if ok else "#F87171"
        simbolo = "●" if ok else "▲"
        texto = f"{simbolo} {nome}" if ok else f"{simbolo} {nome} ausente"

        badge = tk.Label(
            parent,
            text=texto,
            bg=cor_fundo,
            fg=cor_texto,
            font=("Segoe UI", 8, "bold"),
            padx=9,
            pady=3,
            highlightthickness=1,
            highlightbackground=cor_borda,
        )
        badge.pack(side="left", padx=(6, 0))

    def _criar_card(self, parent, titulo: str, subtitulo: str = ""):
        card = tk.Frame(
            parent,
            bg=self.BG_CARD,
            padx=16,
            pady=14,
            highlightthickness=1,
            highlightbackground=self.BORDER,
        )
        card.pack(fill="x", pady=(0, 12))

        topo = tk.Frame(card, bg=self.BG_CARD)
        topo.pack(fill="x", pady=(0, 10))

        tk.Label(
            topo,
            text=titulo,
            bg=self.BG_CARD,
            fg=self.FG_TITULO,
            font=("Segoe UI", 10, "bold"),
        ).pack(side="left")

        if subtitulo:
            tk.Label(
                topo,
                text=subtitulo,
                bg=self.BG_CARD,
                fg=self.FG_SUBTLE,
                font=("Segoe UI", 8),
            ).pack(side="right")

        return card

    def _criar_campo_com_acao(
        self,
        parent,
        rotulo: str,
        var: tk.StringVar,
        texto_btn: str,
        comando_btn,
        comando_limpar=None,
    ):
        bloco = tk.Frame(parent, bg=self.BG_CARD)
        bloco.pack(fill="x", pady=(0, 9))

        tk.Label(
            bloco,
            text=rotulo,
            bg=self.BG_CARD,
            fg=self.FG_MUTED,
            font=("Segoe UI", 8, "bold"),
        ).pack(anchor="w", pady=(0, 4))

        linha = tk.Frame(bloco, bg=self.BG_CARD)
        linha.pack(fill="x")

        entry = self._criar_entry_estilizado(linha, var)
        entry.pack(side="left", fill="x", expand=True, ipady=6, padx=(0, 6))

        if comando_limpar:
            btn_x = self._criar_botao(
                linha,
                "✕",
                comando_limpar,
                bg=self.BG_BTN_SEC,
                hover_bg="#475569",
                fg=self.FG_MUTED,
                padx=8,
                pady=5,
                border_color=self.BORDER,
            )
            btn_x.pack(side="right", padx=(4, 0))

        btn = self._criar_botao(
            linha,
            texto_btn,
            comando_btn,
            bg=self.BG_BTN_SEC,
            hover_bg=self.BG_BTN_SEC_HOVER,
            fg=self.FG_TEXTO,
            padx=12,
            pady=5,
            border_color=self.BORDER,
        )
        btn.pack(side="right")
        return entry

    def _criar_linha_switch(self, parent, titulo: str, descricao: str, var: tk.BooleanVar):
        linha = tk.Frame(parent, bg=self.BG_CARD)
        linha.pack(fill="x", pady=5)

        textos = tk.Frame(linha, bg=self.BG_CARD)
        textos.pack(side="left", fill="x", expand=True, padx=(0, 12))

        lbl_tit = tk.Label(
            textos,
            text=titulo,
            bg=self.BG_CARD,
            fg=self.FG_TEXTO,
            font=("Segoe UI", 9, "bold"),
            anchor="w",
            cursor="hand2",
        )
        lbl_tit.pack(fill="x")

        lbl_desc = tk.Label(
            textos,
            text=descricao,
            bg=self.BG_CARD,
            fg=self.FG_SUBTLE,
            font=("Segoe UI", 8),
            anchor="w",
            cursor="hand2",
        )
        lbl_desc.pack(fill="x")

        sw = ToggleSwitch(
            linha,
            variable=var,
            bg_parent=self.BG_CARD,
            on_color=self.ACCENT,
            off_color="#2A3950",
            command=self._salvar_preferencias,
        )
        sw.pack(side="right", anchor="center")
        self._switches.append(sw)

        # Clicar no texto também alterna o switch
        lbl_tit.bind("<Button-1>", lambda _: sw._alternar())
        lbl_desc.bind("<Button-1>", lambda _: sw._alternar())

    def _construir_interface(self):
        # Barra Superior (Cabeçalho + Diagnóstico de ambiente)
        topbar = tk.Frame(self.root, bg=self.BG_CARD, padx=22, pady=14)
        topbar.pack(fill="x")
        tk.Frame(self.root, bg=self.BORDER, height=1).pack(fill="x")

        titulo_wrap = tk.Frame(topbar, bg=self.BG_CARD)
        titulo_wrap.pack(side="left")

        tk.Label(
            titulo_wrap,
            text="Gerador de Executáveis",
            bg=self.BG_CARD,
            fg=self.FG_TITULO,
            font=("Segoe UI", 15, "bold"),
        ).pack(side="left")

        tk.Label(
            titulo_wrap,
            text="  .EXE",
            bg=self.BG_CARD,
            fg=self.ACCENT,
            font=("Segoe UI", 15, "bold"),
        ).pack(side="left")

        badges_wrap = tk.Frame(topbar, bg=self.BG_CARD)
        badges_wrap.pack(side="right")

        py_ver = f"Python {sys.version_info.major}.{sys.version_info.minor}"
        tk.Label(
            badges_wrap,
            text=py_ver,
            bg=self.BG_BTN_SEC,
            fg=self.FG_MUTED,
            font=("Segoe UI", 8, "bold"),
            padx=9,
            pady=3,
            highlightthickness=1,
            highlightbackground=self.BORDER,
        ).pack(side="left")

        self._criar_badge_ambiente(badges_wrap, "PyInstaller", instalado("PyInstaller"))
        self._criar_badge_ambiente(badges_wrap, "Pillow (PNG)", instalado("PIL"))

        # Corpo Principal em 2 Colunas
        corpo = tk.Frame(self.root, bg=self.BG_APP, padx=18, pady=16)
        corpo.pack(fill="both", expand=True)
        corpo.grid_columnconfigure(0, weight=11, uniform="col")
        corpo.grid_columnconfigure(1, weight=9, uniform="col")
        corpo.grid_rowconfigure(0, weight=1)

        # ================== COLUNA ESQUERDA (CONFIGURAÇÃO) ==================
        col_esq = tk.Frame(corpo, bg=self.BG_APP)
        col_esq.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        # Card 1: Identidade e Arquivos
        card_proj = self._criar_card(col_esq, "1. Projeto e Identidade", "Campos obrigatórios marcados com *")

        # Bloco visual de Preview do Ícone + Nome do .exe
        identidade = tk.Frame(
            card_proj,
            bg=self.BG_CARD_ALT,
            padx=12,
            pady=10,
            highlightthickness=1,
            highlightbackground=self.BORDER,
        )
        identidade.pack(fill="x", pady=(0, 12))

        self.box_preview = tk.Label(
            identidade,
            text="ICO\nPNG",
            bg=self.BG_INPUT,
            fg=self.FG_SUBTLE,
            font=("Segoe UI", 9, "bold"),
            width=7,
            height=3,
            cursor="hand2",
            highlightthickness=1,
            highlightbackground=self.BORDER,
        )
        self.box_preview.pack(side="left", padx=(0, 12))
        self.box_preview.bind("<Button-1>", lambda _: self._selecionar_icone())

        info_ident = tk.Frame(identidade, bg=self.BG_CARD_ALT)
        info_ident.pack(side="left", fill="both", expand=True)

        self.lbl_preview_nome = tk.Label(
            info_ident,
            text="MeuAplicativo.exe",
            bg=self.BG_CARD_ALT,
            fg=self.FG_TITULO,
            font=("Segoe UI", 11, "bold"),
            anchor="w",
        )
        self.lbl_preview_nome.pack(fill="x")

        self.lbl_preview_sub = tk.Label(
            info_ident,
            text="Selecione um script .py e clique no quadrado ao lado para escolher o ícone.",
            bg=self.BG_CARD_ALT,
            fg=self.FG_MUTED,
            font=("Segoe UI", 8),
            anchor="w",
            wraplength=330,
            justify="left",
        )
        self.lbl_preview_sub.pack(fill="x", pady=(2, 0))

        # Campos de arquivo
        self._criar_campo_com_acao(
            card_proj,
            "SCRIPT PYTHON PRINCIPAL (.py) *",
            self.var_script,
            "Selecionar .py",
            self._selecionar_script,
        )

        # Linha dupla: Nome do Executável + Ícone
        linha_dupla = tk.Frame(card_proj, bg=self.BG_CARD)
        linha_dupla.pack(fill="x", pady=(0, 9))
        linha_dupla.grid_columnconfigure(0, weight=5)
        linha_dupla.grid_columnconfigure(1, weight=6)

        bloco_nome = tk.Frame(linha_dupla, bg=self.BG_CARD)
        bloco_nome.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        tk.Label(
            bloco_nome,
            text="NOME DO EXECUTÁVEL",
            bg=self.BG_CARD,
            fg=self.FG_MUTED,
            font=("Segoe UI", 8, "bold"),
        ).pack(anchor="w", pady=(0, 4))
        self._criar_entry_estilizado(bloco_nome, self.var_nome_app).pack(fill="x", ipady=6)

        bloco_ico = tk.Frame(linha_dupla, bg=self.BG_CARD)
        bloco_ico.grid(row=0, column=1, sticky="ew")
        tk.Label(
            bloco_ico,
            text="ÍCONE GLOBAL (.png ou .ico)",
            bg=self.BG_CARD,
            fg=self.FG_MUTED,
            font=("Segoe UI", 8, "bold"),
        ).pack(anchor="w", pady=(0, 4))
        linha_ico = tk.Frame(bloco_ico, bg=self.BG_CARD)
        linha_ico.pack(fill="x")
        self._criar_entry_estilizado(linha_ico, self.var_icone).pack(
            side="left", fill="x", expand=True, ipady=6, padx=(0, 4)
        )
        self._criar_botao(
            linha_ico,
            "✕",
            lambda: self.var_icone.set(""),
            bg=self.BG_BTN_SEC,
            hover_bg="#475569",
            fg=self.FG_MUTED,
            padx=7,
            pady=5,
            border_color=self.BORDER,
        ).pack(side="right", padx=(4, 0))
        self._criar_botao(
            linha_ico,
            "Ícone",
            self._selecionar_icone,
            bg=self.BG_BTN_SEC,
            hover_bg=self.BG_BTN_SEC_HOVER,
            fg=self.FG_TEXTO,
            padx=10,
            pady=5,
            border_color=self.BORDER,
        ).pack(side="right")

        self._criar_campo_com_acao(
            card_proj,
            "PASTA DE SAÍDA (Padrão: pasta 'dist' do script)",
            self.var_pasta_saida,
            "Escolher pasta",
            self._selecionar_saida,
            comando_limpar=lambda: self.var_pasta_saida.set(""),
        )

        # Card 2: Opções de Compilação
        card_opts = self._criar_card(col_esq, "2. Opções de Empacotamento", "Salvo automaticamente")

        self._criar_linha_switch(
            card_opts,
            "Arquivo único (--onefile)",
            "Gera apenas um arquivo .exe portátil em vez de uma pasta com DLLs",
            self.var_onefile,
        )
        self._criar_linha_switch(
            card_opts,
            "Ocultar console (--windowed)",
            "Remove a janela preta de terminal (recomendado para apps gráficos)",
            self.var_windowed,
        )
        self._criar_linha_switch(
            card_opts,
            "Pacote completo (Stdlib + bibliotecas)",
            "Inclui biblioteca padrão e pacotes populares instalados para evitar falhas",
            self.var_pacote_completo,
        )
        self._criar_linha_switch(
            card_opts,
            "Escanear pasta 'modulos' via AST",
            "Detecta automaticamente imports nos arquivos .py auxiliares do projeto",
            self.var_escanear_modulos,
        )

        # Barra de Ações Principais
        acoes = tk.Frame(col_esq, bg=self.BG_APP)
        acoes.pack(fill="x", side="bottom", pady=(2, 0))

        self.btn_gerar = self._criar_botao(
            acoes,
            "▶  GERAR EXECUTÁVEL",
            self._iniciar_compilacao,
            bg=self.ACCENT,
            hover_bg=self.ACCENT_HOVER,
            font=("Segoe UI", 10, "bold"),
            padx=20,
            pady=11,
        )
        self.btn_gerar.pack(side="left", fill="x", expand=True)

        self.btn_cancelar = self._criar_botao(
            acoes,
            "Cancelar",
            self._cancelar_compilacao,
            bg=self.BG_BTN_SEC,
            hover_bg=self.DANGER_HOVER,
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=11,
            border_color=self.BORDER,
        )
        self.btn_cancelar.pack(side="left", padx=(8, 0))
        self.btn_cancelar.configure(state="disabled")

        self.btn_abrir_pasta = self._criar_botao(
            acoes,
            "Abrir Pasta",
            self._abrir_pasta_saida,
            bg=self.BG_BTN_SEC,
            hover_bg=self.SUCCESS_HOVER,
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=11,
            border_color=self.BORDER,
        )
        self.btn_abrir_pasta.pack(side="left", padx=(8, 0))
        self.btn_abrir_pasta.configure(state="disabled")

        # ================== COLUNA DIREITA (MONITORAMENTO & LOG) ==================
        col_dir = tk.Frame(corpo, bg=self.BG_APP)
        col_dir.grid(row=0, column=1, sticky="nsew", padx=(10, 0))

        # Card de Status e Etapas
        card_status = tk.Frame(
            col_dir,
            bg=self.BG_CARD,
            padx=16,
            pady=14,
            highlightthickness=1,
            highlightbackground=self.BORDER,
        )
        card_status.pack(fill="x", pady=(0, 12))

        topo_st = tk.Frame(card_status, bg=self.BG_CARD)
        topo_st.pack(fill="x", pady=(0, 8))

        self.lbl_pill_status = tk.Label(
            topo_st,
            text="● PRONTO",
            bg="#17253D",
            fg="#93C5FD",
            font=("Segoe UI", 8, "bold"),
            padx=9,
            pady=3,
        )
        self.lbl_pill_status.pack(side="left")

        self.lbl_timer = tk.Label(
            topo_st,
            text="00:00",
            bg=self.BG_CARD,
            fg=self.FG_MUTED,
            font=("Consolas", 10, "bold"),
        )
        self.lbl_timer.pack(side="right")

        self.lbl_status = tk.Label(
            card_status,
            text="Selecione um script Python à esquerda para iniciar a compilação.",
            bg=self.BG_CARD,
            fg=self.FG_TEXTO,
            font=("Segoe UI", 9),
            anchor="w",
            wraplength=390,
            justify="left",
        )
        self.lbl_status.pack(fill="x", pady=(0, 10))

        # Barra de Etapas (Stepper)
        stepper = tk.Frame(card_status, bg=self.BG_CARD)
        stepper.pack(fill="x", pady=(0, 10))
        self._labels_etapas = []
        for idx, nome_etapa in enumerate(self.ETAPAS):
            stepper.grid_columnconfigure(idx, weight=1)
            lbl = tk.Label(
                stepper,
                text=f"{idx + 1}. {nome_etapa}",
                bg=self.BG_INPUT,
                fg=self.FG_SUBTLE,
                font=("Segoe UI", 8, "bold"),
                pady=4,
                highlightthickness=1,
                highlightbackground=self.BORDER,
            )
            lbl.grid(row=0, column=idx, sticky="ew", padx=(0 if idx == 0 else 4, 0))
            self._labels_etapas.append(lbl)

        self.progresso = ttk.Progressbar(
            card_status, mode="indeterminate", style="Modern.Horizontal.TProgressbar"
        )
        self.progresso.pack(fill="x")

        # Card de Console / Log
        card_log = tk.Frame(
            col_dir,
            bg=self.BG_CARD,
            padx=14,
            pady=12,
            highlightthickness=1,
            highlightbackground=self.BORDER,
        )
        card_log.pack(fill="both", expand=True)

        topo_log = tk.Frame(card_log, bg=self.BG_CARD)
        topo_log.pack(fill="x", pady=(0, 8))

        tk.Label(
            topo_log,
            text="CONSOLE DE COMPILAÇÃO",
            bg=self.BG_CARD,
            fg=self.FG_MUTED,
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")

        self._criar_botao(
            topo_log,
            "Limpar",
            self._limpar_log,
            bg=self.BG_BTN_SEC,
            hover_bg=self.BG_BTN_SEC_HOVER,
            fg=self.FG_MUTED,
            font=("Segoe UI", 8, "bold"),
            padx=9,
            pady=3,
            border_color=self.BORDER,
        ).pack(side="right", padx=(6, 0))

        self._criar_botao(
            topo_log,
            "Copiar Log",
            self._copiar_log,
            bg=self.BG_BTN_SEC,
            hover_bg=self.BG_BTN_SEC_HOVER,
            fg=self.FG_TEXTO,
            font=("Segoe UI", 8, "bold"),
            padx=9,
            pady=3,
            border_color=self.BORDER,
        ).pack(side="right")

        log_wrap = tk.Frame(
            card_log,
            bg=self.BG_INPUT,
            highlightthickness=1,
            highlightbackground=self.BORDER,
        )
        log_wrap.pack(fill="both", expand=True)

        self.txt_log = tk.Text(
            log_wrap,
            bg=self.BG_INPUT,
            fg="#CBD5E1",
            font=("Consolas", 9),
            relief="flat",
            bd=0,
            padx=10,
            pady=8,
            state="disabled",
            wrap="word",
            selectbackground=self.ACCENT,
            selectforeground="#FFFFFF",
        )
        scroll_log = ttk.Scrollbar(
            log_wrap,
            orient="vertical",
            command=self.txt_log.yview,
            style="Dark.Vertical.TScrollbar",
        )
        self.txt_log.configure(yscrollcommand=scroll_log.set)

        scroll_log.pack(side="right", fill="y")
        self.txt_log.pack(side="left", fill="both", expand=True)

        # Cores semânticas para o console
        self.txt_log.tag_configure("header", foreground="#60A5FA", font=("Consolas", 9, "bold"))
        self.txt_log.tag_configure("ok", foreground="#34D399", font=("Consolas", 9, "bold"))
        self.txt_log.tag_configure("warn", foreground="#FBBF24")
        self.txt_log.tag_configure("err", foreground="#F87171", font=("Consolas", 9, "bold"))
        self.txt_log.tag_configure("muted", foreground="#94A3B8")

    # ================== ATUALIZAÇÕES VISUAIS ==================

    def _atualizar_card_identidade(self):
        nome = self.var_nome_app.get().strip()
        script = self.var_script.get().strip()
        if not nome and script:
            nome = os.path.splitext(os.path.basename(script))[0]
        self.lbl_preview_nome.configure(text=f"{nome or 'MeuAplicativo'}.exe")

        if script and os.path.isfile(script):
            icone = self.var_icone.get().strip()
            info_ico = f"Ícone: {os.path.basename(icone)}" if icone else "Sem ícone personalizado (clique no quadro)"
            self.lbl_preview_sub.configure(text=f"Origem: {os.path.basename(script)}  •  {info_ico}")
        else:
            self.lbl_preview_sub.configure(
                text="Selecione um script .py e clique no quadrado ao lado para escolher o ícone."
            )

    def _atualizar_preview_icone(self):
        caminho = self.var_icone.get().strip()
        self._atualizar_card_identidade()

        if caminho and os.path.isfile(caminho):
            try:
                from PIL import Image, ImageTk

                img = Image.open(caminho).convert("RGBA")
                img.thumbnail((52, 52), Image.Resampling.LANCZOS)
                foto = ImageTk.PhotoImage(img)
                self._preview_img_ref = foto
                self.box_preview.configure(
                    image=foto,
                    text="",
                    width=58,
                    height=58,
                    highlightbackground=self.ACCENT,
                )
                return
            except Exception:
                pass

        self._preview_img_ref = None
        self.box_preview.configure(
            image="",
            text="ICO\nPNG",
            width=7,
            height=3,
            highlightbackground=self.BORDER,
        )

    def _atualizar_etapa(self, indice_ativo: int, sucesso_final: bool = False, erro: bool = False):
        for idx, lbl in enumerate(self._labels_etapas):
            if erro and idx == indice_ativo:
                lbl.configure(bg="#2D161A", fg="#F87171", highlightbackground="#7F1D1D")
            elif sucesso_final or idx < indice_ativo:
                lbl.configure(bg="#0D2B24", fg="#34D399", highlightbackground="#155E4B")
            elif idx == indice_ativo:
                lbl.configure(bg="#172A4D", fg="#60A5FA", highlightbackground=self.ACCENT)
            else:
                lbl.configure(bg=self.BG_INPUT, fg=self.FG_SUBTLE, highlightbackground=self.BORDER)

    def _atualizar_cronometro(self):
        if not self.em_execucao:
            return
        decorrido = int(time.time() - self.inicio_compilacao)
        mins, segs = divmod(decorrido, 60)
        self.lbl_timer.configure(text=f"{mins:02d}:{segs:02d}")
        self.root.after(500, self._atualizar_cronometro)

    # ================== SELEÇÃO DE ARQUIVOS ==================

    def _selecionar_script(self):
        caminho = filedialog.askopenfilename(
            title="Selecione o script Python",
            initialdir=PASTA_ATUAL,
            filetypes=[("Arquivos Python", "*.py"), ("Todos os arquivos", "*.*")],
        )
        if caminho:
            self.var_script.set(caminho)
            nome_base = os.path.splitext(os.path.basename(caminho))[0]
            self.var_nome_app.set(nome_base)
            if not self.var_pasta_saida.get().strip():
                self.var_pasta_saida.set(os.path.join(os.path.dirname(caminho), "dist"))

    def _selecionar_icone(self):
        caminho = filedialog.askopenfilename(
            title="Selecione o ícone (.png ou .ico)",
            filetypes=[
                ("Imagens de Ícone (*.png;*.ico)", "*.png *.ico"),
                ("Imagens PNG", "*.png"),
                ("Ícones do Windows", "*.ico"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if caminho:
            self.var_icone.set(caminho)

    def _selecionar_saida(self):
        pasta = filedialog.askdirectory(title="Selecione a pasta de saída do .exe")
        if pasta:
            self.var_pasta_saida.set(pasta)
            self._salvar_preferencias()

    # ================== LOG & CONSOLE ==================

    def _log(self, texto: str):
        self.fila_logs.put(texto)

    def _limpar_log(self):
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0", tk.END)
        self.txt_log.configure(state="disabled")

    def _copiar_log(self):
        conteudo = self.txt_log.get("1.0", tk.END).strip()
        if not conteudo:
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(conteudo)
        self.lbl_status.configure(text="Log copiado para a área de transferência.", fg=self.FG_TEXTO)

    def _classificar_linha_log(self, linha: str) -> str:
        low = linha.lower()
        if linha.startswith("====") or "iniciando pyinstaller" in low:
            return "header"
        if "sucesso" in low or "completed successfully" in low:
            return "ok"
        if "erro" in low or "error:" in low or "traceback" in low or "failed" in low:
            return "err"
        if "warning" in low or "aviso" in low or "ignorados" in low:
            return "warn"
        return "muted"

    def _detectar_etapa_por_log(self, linha: str):
        if not self.em_execucao:
            return
        low = linha.lower()
        if "analyzing" in low or "loading module hook" in low:
            self._atualizar_etapa(1)
        elif "building pyz" in low or "building pkg" in low or "building exe" in low:
            self._atualizar_etapa(2)

    def _processar_fila_logs(self):
        try:
            inseriu = False
            while True:
                msg = self.fila_logs.get_nowait()
                if not inseriu:
                    self.txt_log.configure(state="normal")
                    inseriu = True
                tag = self._classificar_linha_log(msg)
                self.txt_log.insert(tk.END, msg + "\n", tag)
                self._detectar_etapa_por_log(msg)
        except queue.Empty:
            if inseriu:
                self.txt_log.see(tk.END)
                self.txt_log.configure(state="disabled")
        self.root.after(70, self._processar_fila_logs)

    # ================== COMPILAÇÃO ==================

    def _set_estado_execucao(self, rodando: bool):
        self.em_execucao = rodando
        for sw in self._switches:
            sw.set_enabled(not rodando)

        if rodando:
            self.inicio_compilacao = time.time()
            self.lbl_timer.configure(text="00:00", fg="#60A5FA")
            self.lbl_pill_status.configure(text="● COMPILANDO", bg="#172A4D", fg="#60A5FA")
            self.btn_gerar.configure(state="disabled", bg="#1E293B")
            self.btn_cancelar.configure(state="normal", bg=self.DANGER)
            self.btn_cancelar._cor_normal = self.DANGER
            self.btn_abrir_pasta.configure(state="disabled", bg=self.BG_BTN_SEC)
            self.btn_abrir_pasta._cor_normal = self.BG_BTN_SEC
            self._atualizar_etapa(0)
            self.progresso.start(12)
            self._atualizar_cronometro()
        else:
            self.btn_gerar.configure(state="normal", bg=self.ACCENT)
            self.btn_cancelar.configure(state="disabled", bg=self.BG_BTN_SEC)
            self.btn_cancelar._cor_normal = self.BG_BTN_SEC
            self.progresso.stop()

    def _iniciar_compilacao(self):
        script = self.var_script.get().strip()
        nome_app = self.var_nome_app.get().strip()
        icone = self.var_icone.get().strip()
        pasta_saida = self.var_pasta_saida.get().strip()

        if not script or not os.path.isfile(script):
            messagebox.showerror("Arquivo inválido", "Selecione um arquivo .py válido.")
            return

        if not instalado("PyInstaller"):
            messagebox.showerror(
                "PyInstaller não encontrado",
                "O PyInstaller não está instalado neste Python.\n\nExecute no terminal:\npip install pyinstaller",
            )
            return

        if icone:
            if not os.path.isfile(icone):
                messagebox.showerror("Ícone inválido", "O arquivo de ícone selecionado não foi encontrado.")
                return
            if not icone.lower().endswith(".ico") and not instalado("PIL"):
                messagebox.showerror(
                    "Pillow não encontrado",
                    "Para converter .PNG em ícone, instale a biblioteca Pillow:\n\npip install pillow",
                )
                return

        if not nome_app:
            nome_app = os.path.splitext(os.path.basename(script))[0]
            self.var_nome_app.set(nome_app)

        if not pasta_saida:
            pasta_saida = os.path.join(os.path.dirname(script), "dist")
            self.var_pasta_saida.set(pasta_saida)

        self._salvar_preferencias()
        self._limpar_log()
        self._set_estado_execucao(True)
        self.lbl_status.configure(
            text=f"Compilando {nome_app}.exe... Isso pode levar alguns minutos dependendo das bibliotecas.",
            fg=self.FG_TEXTO,
        )

        config = {
            "script": script,
            "nome_app": nome_app,
            "icone": icone,
            "pasta_saida": pasta_saida,
            "onefile": self.var_onefile.get(),
            "windowed": self.var_windowed.get(),
            "pacote_completo": self.var_pacote_completo.get(),
            "escanear_modulos": self.var_escanear_modulos.get(),
        }

        thread = threading.Thread(
            target=self._executar_pyinstaller,
            args=(config,),
            daemon=True,
        )
        thread.start()

    def _executar_pyinstaller(self, cfg: dict):
        script = cfg["script"]
        nome_app = cfg["nome_app"]
        icone = cfg["icone"]
        pasta_saida = cfg["pasta_saida"]

        pasta_script = os.path.dirname(os.path.abspath(script))
        pasta_modulos_local = os.path.join(pasta_script, "modulos")
        arquivos_temporarios = []

        try:
            cmd = [
                sys.executable,
                "-m",
                "PyInstaller",
                "--noconfirm",
                "--clean",
                "--name",
                nome_app,
                "--distpath",
                pasta_saida,
            ]

            if cfg["onefile"]:
                cmd.append("--onefile")
            if cfg["windowed"]:
                cmd.append("--windowed")

            if icone and os.path.isfile(icone):
                if icone.lower().endswith(".ico"):
                    caminho_ico_final = icone
                else:
                    self._log(f"Convertendo PNG para ICO multi-resolução (16px a 256px): {os.path.basename(icone)}")
                    caminho_ico_final = os.path.join(tempfile.gettempdir(), f"_app_icon_{nome_app}.ico")
                    converter_png_para_ico(icone, caminho_ico_final)
                    arquivos_temporarios.append(caminho_ico_final)

                cmd.extend(["--icon", caminho_ico_final])
                separador = ";" if os.name == "nt" else ":"
                cmd.extend(["--add-data", f"{caminho_ico_final}{separador}."])

                hook_path = criar_runtime_hook_icone(nome_app, os.path.basename(caminho_ico_final))
                arquivos_temporarios.append(hook_path)
                cmd.extend(["--runtime-hook", hook_path])

            collect_usados = []
            hidden_usados = set()
            ausentes = []
            extras_ast = []

            if cfg["pacote_completo"]:
                for pkg in PACOTES_COLLECT_ALL:
                    if instalado(pkg):
                        cmd.extend(["--collect-all", pkg])
                        collect_usados.append(pkg)
                    else:
                        ausentes.append(pkg)

                for mod in MODULOS_STDLIB:
                    if instalado(mod):
                        hidden_usados.add(mod)

                for mod in PACOTES_HIDDEN:
                    raiz = mod.split(".")[0]
                    if instalado(raiz) and instalado(mod):
                        hidden_usados.add(mod)
                    elif not instalado(raiz) and raiz not in ausentes:
                        ausentes.append(raiz)

            if cfg["escanear_modulos"]:
                imports_modulos = escanear_imports_nos_modulos(pasta_modulos_local, PASTA_MODULOS_SISTEMA)
                for mod in sorted(imports_modulos):
                    raiz = mod.split(".")[0]
                    if instalado(raiz) and instalado(mod) and mod not in hidden_usados:
                        hidden_usados.add(mod)
                        extras_ast.append(mod)

            for mod in sorted(hidden_usados):
                cmd.extend(["--hidden-import", mod])

            cmd.append(script)

            self._log("=" * 64)
            self._log(f"Script selecionado : {script}")
            self._log(f"Nome do executável : {nome_app}.exe")
            self._log(f"Pasta de saída     : {pasta_saida}")
            if icone:
                self._log(f"Ícone global       : {icone} (EXE + Barra de Tarefas + Janelas)")
            if collect_usados:
                self._log(f"Pacotes completos (--collect-all): {len(collect_usados)}")
                self._log("  " + ", ".join(collect_usados))
            if hidden_usados:
                self._log(f"Módulos ocultos (--hidden-import): {len(hidden_usados)}")
            if extras_ast:
                self._log("Detectados via AST nos módulos: " + ", ".join(extras_ast))
            if ausentes:
                self._log("Opcionais não instalados (ignorados): " + ", ".join(sorted(set(ausentes))))
            self._log("=" * 64)
            self._log("Iniciando PyInstaller...\n")

            creationflags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0

            self.processo_atual = subprocess.Popen(
                cmd,
                cwd=pasta_script,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
                creationflags=creationflags,
            )

            for linha in self.processo_atual.stdout:
                self._log(linha.rstrip())

            codigo = self.processo_atual.wait()
            self.processo_atual = None

            if codigo == 0:
                if cfg["onefile"]:
                    exe_final = os.path.join(pasta_saida, f"{nome_app}.exe")
                else:
                    exe_final = os.path.join(pasta_saida, nome_app, f"{nome_app}.exe")
                self.ultima_pasta_saida = pasta_saida
                self._log("\n" + "=" * 64)
                self._log("EXECUTÁVEL GERADO COM SUCESSO!")
                self._log(f"Arquivo final: {exe_final}")
                self._log("=" * 64)
                self.root.after(0, lambda: self._finalizar_ui(True, exe_final))
            else:
                self._log(f"\nProcesso encerrado com código {codigo}.")
                self.root.after(0, lambda: self._finalizar_ui(False, ""))

        except Exception as e:
            self._log(f"\nERRO INESPERADO: {e}")
            self.root.after(0, lambda: self._finalizar_ui(False, ""))
        finally:
            for arq in arquivos_temporarios:
                if arq and os.path.exists(arq):
                    try:
                        os.remove(arq)
                    except OSError:
                        pass

    def _finalizar_ui(self, sucesso: bool, exe_final: str):
        decorrido = int(time.time() - self.inicio_compilacao)
        mins, segs = divmod(decorrido, 60)
        tempo_str = f"{mins:02d}:{segs:02d}"

        self._set_estado_execucao(False)
        self.lbl_timer.configure(text=tempo_str)

        if sucesso:
            tamanho_txt = ""
            if exe_final and os.path.isfile(exe_final):
                mb = os.path.getsize(exe_final) / (1024 * 1024)
                tamanho_txt = f"  •  {mb:.1f} MB"

            self._atualizar_etapa(3, sucesso_final=True)
            self.lbl_pill_status.configure(text="● CONCLUÍDO", bg="#0D2B24", fg="#34D399")
            self.lbl_timer.configure(fg="#34D399")
            self.lbl_status.configure(
                text=f"Compilado em {tempo_str}{tamanho_txt}\nSalvo em: {exe_final}",
                fg="#34D399",
            )
            self.btn_abrir_pasta.configure(state="normal", bg=self.SUCCESS)
            self.btn_abrir_pasta._cor_normal = self.SUCCESS
            messagebox.showinfo("Sucesso", f"Executável gerado com sucesso!\n\n{exe_final}")
        else:
            self._atualizar_etapa(2, erro=True)
            self.lbl_pill_status.configure(text="▲ INTERROMPIDO", bg="#2D161A", fg="#F87171")
            self.lbl_timer.configure(fg="#F87171")
            self.lbl_status.configure(
                text="Falha ou cancelamento na compilação. Confira os detalhes no console abaixo.",
                fg="#F87171",
            )

    def _cancelar_compilacao(self):
        if self.processo_atual and self.em_execucao:
            try:
                self.processo_atual.terminate()
                self._log("\n>>> Compilação cancelada pelo usuário.")
            except Exception as e:
                self._log(f"\nErro ao cancelar: {e}")

    def _abrir_pasta_saida(self):
        pasta = self.ultima_pasta_saida or self.var_pasta_saida.get().strip()
        if pasta and os.path.isdir(pasta):
            os.startfile(pasta)


if __name__ == "__main__":
    root = tk.Tk()
    app = GeradorExeApp(root)
    root.mainloop()

# >>> CENTRAL_INTEGRACAO_AUTO_INICIO <<<
def iniciar(root, voltar_menu_callback=None):
    """Ponto de entrada gerado automaticamente pela Central de Ferramentas."""
    import ast as _c_ast
    import sys as _c_sys
    import tkinter as _c_tk

    _alvo_root = root
    if True and voltar_menu_callback:
        _hdr = _c_tk.Frame(root, bg="#0F172A", height=36)
        _hdr.pack(side="top", fill="x")
        _hdr.pack_propagate(False)
        _c_tk.Button(
            _hdr, text="← Menu Principal", bg="#1E293B", fg="#FFFFFF",
            font=("Segoe UI", 8, "bold"), relief="flat", padx=10, pady=3,
            cursor="hand2", command=voltar_menu_callback,
        ).pack(side="left", padx=8, pady=5)
        _c_tk.Label(_hdr, text='Gerador De Exe', bg="#0F172A", fg="#F8FAFC", font=("Segoe UI", 9, "bold")).pack(side="left", padx=8)
        class _CentralAreaProxy(_c_tk.Frame):
            def __init__(self, master_host):
                super().__init__(master_host)
                self._h = master_host
                self.pack(fill="both", expand=True)
            def configure(self, cnf=None, **kw):
                if isinstance(cnf, dict) and "menu" in cnf:
                    cnf = dict(cnf)
                    self._h.configure(menu=cnf.pop("menu"))
                if "menu" in kw:
                    self._h.configure(menu=kw.pop("menu"))
                if not cnf and not kw:
                    return None
                return super().configure(cnf, **kw)
            config = configure
            def title(self, s=None): return self._h.title(s)
            wm_title = title
            def geometry(self, g=None): return self._h.geometry(g)
            wm_geometry = geometry
            def minsize(self, w=None, h=None): return self._h.minsize(w, h)
            wm_minsize = minsize
            def maxsize(self, w=None, h=None): return self._h.maxsize(w, h)
            wm_maxsize = maxsize
            def resizable(self, w=None, h=None): return self._h.resizable(w, h)
            wm_resizable = resizable
            def state(self, s=None): return self._h.state(s)
            wm_state = state
            def attributes(self, *a): return self._h.attributes(*a)
            wm_attributes = attributes
            def protocol(self, n=None, f=None): return self._h.protocol(n, f)
            wm_protocol = protocol
            def mainloop(self, n=0): return None
            def destroy(self): return self._h.destroy()
            def quit(self): return self._h.quit()
            def _noop(self, *a, **k): return ""
            iconbitmap = wm_iconbitmap = iconphoto = wm_iconphoto = _noop
            deiconify = wm_deiconify = withdraw = wm_withdraw = iconify = wm_iconify = _noop
            transient = wm_transient = overrideredirect = wm_overrideredirect = _noop
        _alvo_root = _CentralAreaProxy(root)

    if "_CENTRAL_HOST_REF" in globals():
        globals()["_CENTRAL_HOST_REF"][0] = _alvo_root

    _orig_tk = _c_tk.Tk
    _orig_global_tk = globals().get("Tk")
    _dnd_mod = _c_sys.modules.get("tkinterdnd2")
    _orig_dnd_tk = getattr(getattr(_dnd_mod, "TkinterDnD", None), "Tk", None) if _dnd_mod else None
    _orig_mainloop = getattr(_alvo_root, "mainloop", None)
    _usado = [False]

    def _central_tk_factory(*args, **kwargs):
        if not _usado[0]:
            _usado[0] = True
            return _alvo_root
        return _orig_tk(*args, **kwargs)

    _c_tk.Tk = _central_tk_factory
    if _orig_global_tk is _orig_tk:
        globals()["Tk"] = _central_tk_factory
    if _dnd_mod is not None and _orig_dnd_tk is not None:
        _dnd_mod.TkinterDnD.Tk = _central_tk_factory
    try:
        _alvo_root.mainloop = lambda *a, **k: None
    except Exception:
        pass

    try:
        with open(__file__, "r", encoding="utf-8-sig") as _f_src:
            _arvore = _c_ast.parse(_f_src.read(), filename=__file__)
        _blocos_main = []
        for _n in _arvore.body:
            if isinstance(_n, _c_ast.If) and isinstance(_n.test, _c_ast.Compare) and len(_n.test.ops) == 1 and isinstance(_n.test.ops[0], _c_ast.Eq) and len(_n.test.comparators) == 1:
                _l, _r = _n.test.left, _n.test.comparators[0]
                if (isinstance(_l, _c_ast.Name) and _l.id == "__name__" and isinstance(_r, _c_ast.Constant) and _r.value == "__main__") or (isinstance(_r, _c_ast.Name) and _r.id == "__name__" and isinstance(_l, _c_ast.Constant) and _l.value == "__main__"):
                    _blocos_main.extend(_n.body)
        if _blocos_main:
            _mod_ast = _c_ast.Module(body=_blocos_main, type_ignores=[])
            _c_ast.fix_missing_locations(_mod_ast)
            exec(compile(_mod_ast, __file__, "exec"), globals())
        elif callable(globals().get("main")):
            globals()["main"]()
    except SystemExit:
        pass
    finally:
        _c_tk.Tk = _orig_tk
        if _orig_global_tk is _orig_tk:
            globals()["Tk"] = _orig_tk
        if _dnd_mod is not None and _orig_dnd_tk is not None:
            _dnd_mod.TkinterDnD.Tk = _orig_dnd_tk
        if _orig_mainloop is not None:
            try:
                _alvo_root.mainloop = _orig_mainloop
            except Exception:
                pass
# <<< CENTRAL_INTEGRACAO_AUTO_FIM <<<
