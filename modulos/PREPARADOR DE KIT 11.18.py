# === INÍCIO DA PARTE 1 DE 4 ===

import atexit
from contextlib import contextmanager, suppress
from datetime import date
from functools import lru_cache
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unicodedata
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    import fitz  # PyMuPDF
    from PIL import Image, ImageTk
    _ERRO_DEPS = None
    _RESAMPLE_LANCZOS = getattr(getattr(Image, "Resampling", Image), "LANCZOS")
    _RESAMPLE_BILINEAR = getattr(getattr(Image, "Resampling", Image), "BILINEAR")
except ImportError as e:
    fitz = None
    Image = None
    ImageTk = None
    _ERRO_DEPS = e
    _RESAMPLE_LANCZOS = None
    _RESAMPLE_BILINEAR = None


# ==============================================================================
# METADADOS PARA A CENTRAL MODULAR
# ==============================================================================

MODULO_INFO = {
    "nome": "3. Preparatório Kit de Ensaios",
    "descricao": (
        "Montagem simultânea em abas compactas arrastáveis sem duplicidade, cópia automática na pasta, "
        "seleção múltipla, Lixeira nativa, persistência (.kit_config.json), relatório de pendências em PDF "
        "e consolidado mensal."
    ),
    "cor": "#0F766E",
    "icone": "🗂️",
    "ordem": 3,
}

NOME_ARQUIVO_CONFIG_KIT = ".kit_config.json"
DIAS_ATRASO_KIT = 7
DIAS_CARENCIA_PENDENCIA = 3
_SEM_CACHE = object()

# ==============================================================================
# PALETA VISUAL DARK MODE
# ==============================================================================

TEMA = {
    "bg_app": "#16181D",
    "bg_header": "#121418",
    "bg_tabbar": "#14171D",
    "bg_tab_active": "#222630",
    "bg_tab_inactive": "#191C23",
    "bg_tab_hover": "#20242C",
    "bg_toolbar": "#222630",
    "bg_sidebar": "#1A1D24",
    "bg_section": "#252932",
    "bg_card": "#232730",
    "bg_card_sel": "#273245",
    "bg_subtle": "#1B1F27",
    "bg_input": "#14171D",
    "border": "#2D323E",
    "border_strong": "#3C4353",
    "text_primary": "#F1F5F9",
    "text_secondary": "#94A3B8",
    "text_muted": "#64748B",
    "white": "#FFFFFF",
    "btn_dark": "#2D323D",
    "btn_dark_hover": "#3A404F",
    "teal": "#14B8A6",
    "teal_btn": "#286464",
    "teal_hover": "#1F5252",
    "teal_soft": "#132E2E",
    "blue": "#3B82F6",
    "blue_btn": "#2563EB",
    "blue_hover": "#1D4ED8",
    "blue_soft": "#1B2A44",
    "sky": "#0EA5E9",
    "sky_hover": "#0284C7",
    "purple": "#8B5CF6",
    "purple_btn": "#6D28D9",
    "purple_hover": "#5B21B6",
    "purple_soft": "#2A1F47",
    "amber": "#F59E0B",
    "amber_text": "#FBBF24",
    "amber_hover": "#D97706",
    "amber_soft": "#3A2C12",
    "green": "#4ADE80",
    "green_btn": "#2E7D5B",
    "green_hover": "#24664A",
    "green_soft": "#163026",
    "red": "#F87171",
    "red_btn": "#B91C1C",
    "red_hover": "#991B1B",
    "red_soft": "#3A1C21",
}


# ==============================================================================
# UTILITÁRIOS DE INTERFACE, SCROLL SUAVE E SISTEMA DE ARQUIVOS
# ==============================================================================

_WIDGETS_SCROLL_PROPRIO = (tk.Text, ttk.Combobox, ttk.Treeview, tk.Listbox)


@lru_cache(maxsize=4096)
def normalizar_caminho(caminho):
    """Normaliza caminho de pasta/arquivo para comparações seguras sem duplicidade."""
    if not caminho:
        return ""
    return os.path.normcase(os.path.normpath(os.path.abspath(caminho)))


def criar_botao(
    parent,
    texto,
    comando,
    bg=None,
    fg=None,
    bg_hover=None,
    padx=10,
    pady=5,
    font_size=9,
    bold=False,
    width=None,
    border_color=None,
):
    """Cria botão plano dark moderno com borda sutil e efeito hover."""
    bg = bg or TEMA["btn_dark"]
    fg = fg or TEMA["text_primary"]
    bg_hover = bg_hover or TEMA["btn_dark_hover"]
    peso = "bold" if bold else "normal"

    kwargs = {
        "text": texto,
        "command": comando,
        "bg": bg,
        "fg": fg,
        "activebackground": bg_hover,
        "activeforeground": fg,
        "font": ("Segoe UI", font_size, peso),
        "relief": tk.FLAT,
        "bd": 0,
        "highlightthickness": 1 if border_color else 0,
        "highlightbackground": border_color or bg,
        "highlightcolor": border_color or bg,
        "padx": padx,
        "pady": pady,
        "cursor": "hand2",
    }
    if width is not None:
        kwargs["width"] = width

    btn = tk.Button(parent, **kwargs)
    btn._bg_base = bg
    btn._bg_hover = bg_hover
    btn.bind("<Enter>", lambda e: btn.config(bg=btn._bg_hover) if btn["state"] != tk.DISABLED else None)
    btn.bind("<Leave>", lambda e: btn.config(bg=btn._bg_base) if btn["state"] != tk.DISABLED else None)
    return btn


def vincular_tooltip(widget, texto, border_color=None):
    """Exibe a descrição do botão na barra de status do rodapé, sem abrir janelas (atualizável in-place)."""
    widget._tooltip_texto = texto or ""
    if getattr(widget, "_tooltip_vinculado", False):
        return
    widget._tooltip_vinculado = True
    cache = {"mod": None}

    def _obter_lbl_status():
        mod = cache["mod"]
        if mod is None:
            atual = widget
            while atual is not None:
                mod = getattr(atual, "_modulo_ativo", None)
                if mod is not None:
                    cache["mod"] = mod
                    break
                atual = getattr(atual, "master", None)
        if mod is None:
            return None
        if getattr(mod, "modo_atual", "diario") == "mensal":
            return getattr(mod, "lbl_status_mes", None)
        aba = getattr(mod, "aba_ativa", None)
        return getattr(aba, "lbl_status", None) if aba is not None else None

    def mostrar(_event):
        txt = getattr(widget, "_tooltip_texto", "")
        if not txt:
            return
        lbl = _obter_lbl_status()
        if lbl is not None and lbl.winfo_exists():
            if not hasattr(lbl, "_texto_antes_tip"):
                lbl._texto_antes_tip = lbl.cget("text")
            lbl.config(text=txt)

    def esconder(_event=None):
        lbl = _obter_lbl_status()
        if lbl is not None and lbl.winfo_exists() and hasattr(lbl, "_texto_antes_tip"):
            lbl.config(text=lbl._texto_antes_tip)
            delattr(lbl, "_texto_antes_tip")

    widget.bind("<Enter>", mostrar, add="+")
    widget.bind("<Leave>", esconder, add="+")
    widget.bind("<Button-1>", esconder, add="+")
    widget.bind("<Destroy>", esconder, add="+")


class ControladorScrollCanvas:
    """
    Gerencia rolagem suave com desaceleração (mouse tradicional e touchpads),
    trava de limites (sem overscroll) e atualização segura/agrupada de scrollregion.
    """
    def __init__(
        self,
        canvas,
        frame_interno=None,
        passo_px=20,
        linhas_por_tick=3,
        horizontal=False,
        suavizacao=0.22,
        intervalo_ms=12,
    ):
        self.canvas = canvas
        self.frame_interno = frame_interno
        self.passo_px = max(1, int(passo_px))
        self.linhas_por_tick = max(1, int(linhas_por_tick))
        self.horizontal = horizontal
        self.suavizacao = max(0.08, min(0.85, float(suavizacao)))
        self.intervalo_ms = max(8, int(intervalo_ms))
        self._job_sr = None
        self._job_anim = None
        self._anim_alvo_frac = None
        self._anim_atual_frac = None

        if horizontal:
            canvas.configure(xscrollincrement=1)
        else:
            canvas.configure(yscrollincrement=1)

    def _obter_view(self):
        return self.canvas.xview() if self.horizontal else self.canvas.yview()

    def _mover_para(self, frac):
        if self.horizontal:
            self.canvas.xview_moveto(frac)
        else:
            self.canvas.yview_moveto(frac)

    def _obter_total_px(self):
        with suppress(Exception):
            sr = self.canvas.cget("scrollregion")
            if sr:
                partes = sr.split() if isinstance(sr, str) else list(sr)
                if len(partes) == 4:
                    x0, y0, x1, y1 = (float(v) for v in partes)
                    span = (x1 - x0) if self.horizontal else (y1 - y0)
                    if span > 1.0:
                        return span
        if self.frame_interno is not None and self.frame_interno.winfo_exists():
            req = self.frame_interno.winfo_reqwidth() if self.horizontal else self.frame_interno.winfo_reqheight()
            if req > 1:
                return float(req)
        dim = self.canvas.winfo_width() if self.horizontal else self.canvas.winfo_height()
        return float(max(1, dim))

    def agendar_scrollregion(self):
        if self._job_sr is not None or not self.canvas.winfo_exists():
            return
        self._job_sr = self.canvas.after_idle(self.atualizar_scrollregion_agora)

    def comando_scrollbar(self, *args):
        """Comando da barra de rolagem: para animação e mantém setas com passo confortável."""
        self.parar_animacao()
        if not self.canvas.winfo_exists():
            return
        if len(args) >= 3 and args[0] == "scroll" and args[2] == "units":
            try:
                args = ("scroll", int(args[1]) * self.passo_px, "units")
            except (TypeError, ValueError):
                pass
        if self.horizontal:
            self.canvas.xview(*args)
        else:
            self.canvas.yview(*args)

    def _limitar_view(self):
        ini, fim = self._obter_view()
        if ini <= 0.0 and fim >= 1.0:
            self.parar_animacao()
            self._mover_para(0.0)
        elif fim > 1.0:
            self.parar_animacao()
            self._mover_para(max(0.0, 1.0 - (fim - ini)))
        elif ini < 0.0:
            self.parar_animacao()
            self._mover_para(0.0)

    def atualizar_scrollregion_agora(self):
        self._job_sr = None
        if not self.canvas.winfo_exists():
            return
        if self.frame_interno is None:
            self._limitar_view()
            return
        if not self.frame_interno.winfo_exists():
            return

        cw = max(1, self.canvas.winfo_width())
        ch = max(1, self.canvas.winfo_height())
        req_w = max(cw, self.frame_interno.winfo_reqwidth())
        req_h = max(ch, self.frame_interno.winfo_reqheight())

        if self.horizontal:
            self.canvas.configure(scrollregion=(0, 0, req_w, ch))
        else:
            self.canvas.configure(scrollregion=(0, 0, cw, req_h))
        self._limitar_view()

    def _adicionar_impulso_px(self, delta_px):
        if not delta_px or not self.canvas.winfo_exists():
            return

        ini, fim = self._obter_view()
        if ini <= 0.0 and fim >= 1.0:
            self.parar_animacao()
            return

        total_px = self._obter_total_px()
        if total_px <= 1.0:
            return

        max_frac = max(0.0, 1.0 - (fim - ini))
        if (
            self._job_anim is None
            or self._anim_alvo_frac is None
            or self._anim_atual_frac is None
            or abs(ini - self._anim_atual_frac) > 0.003
        ):
            base = ini
        else:
            base = self._anim_alvo_frac

        novo_alvo = max(0.0, min(max_frac, base + (delta_px / total_px)))
        if abs(novo_alvo - ini) < 1e-6:
            return

        self._anim_alvo_frac = novo_alvo
        self._anim_atual_frac = ini
        if self._job_anim is None:
            self._executar_passo_anim()

    def rolar_para_fracao(self, fracao_alvo):
        """Desliza suavemente até a fração informada (usado ao navegar pela barra lateral)."""
        if not self.canvas.winfo_exists():
            return
        ini, fim = self._obter_view()
        if ini <= 0.0 and fim >= 1.0:
            self.parar_animacao()
            self._mover_para(0.0)
            return
        max_frac = max(0.0, 1.0 - (fim - ini))
        alvo = max(0.0, min(max_frac, float(fracao_alvo)))
        if abs(alvo - ini) < 1e-5:
            self.parar_animacao()
            self._mover_para(alvo)
            return
        self._anim_alvo_frac = alvo
        self._anim_atual_frac = ini
        if self._job_anim is None:
            self._executar_passo_anim()

    def _executar_passo_anim(self):
        self._job_anim = None
        if not self.canvas.winfo_exists() or self._anim_alvo_frac is None:
            self.parar_animacao()
            return

        ini, fim = self._obter_view()
        if ini <= 0.0 and fim >= 1.0:
            self.parar_animacao()
            return

        if self._anim_atual_frac is not None and abs(ini - self._anim_atual_frac) > 0.003:
            self.parar_animacao()
            return

        max_frac = max(0.0, 1.0 - (fim - ini))
        alvo = max(0.0, min(max_frac, self._anim_alvo_frac))
        total_px = self._obter_total_px()
        diff_px = (alvo - ini) * total_px

        if abs(diff_px) <= 0.5:
            self._mover_para(alvo)
            self._anim_alvo_frac = None
            self._anim_atual_frac = None
            return

        passo_px = diff_px * self.suavizacao
        if abs(passo_px) < 1.0:
            passo_px = 1.0 if diff_px > 0 else -1.0
            if abs(passo_px) > abs(diff_px):
                passo_px = diff_px

        prox = max(0.0, min(max_frac, ini + (passo_px / total_px)))
        self._mover_para(prox)
        novo_ini, _ = self._obter_view()
        self._anim_atual_frac = novo_ini

        if abs(novo_ini - ini) < 1e-7 or abs(alvo - novo_ini) * total_px <= 0.5:
            self._mover_para(alvo)
            self._anim_alvo_frac = None
            self._anim_atual_frac = None
            return

        self._job_anim = self.canvas.after(self.intervalo_ms, self._executar_passo_anim)

    def rolar_evento(self, event):
        if not self.canvas.winfo_exists():
            return
        w = getattr(event, "widget", None)
        if isinstance(w, _WIDGETS_SCROLL_PROPRIO):
            return

        delta = getattr(event, "delta", 0) or 0
        if not delta:
            return

        if sys.platform == "darwin":
            delta_px = -float(delta) * self.passo_px
        else:
            delta_px = -(float(delta) / 120.0) * (self.passo_px * self.linhas_por_tick)

        self._adicionar_impulso_px(delta_px)

    def rolar_passos(self, passos):
        if not passos or not self.canvas.winfo_exists():
            return
        delta_px = float(passos) * self.passo_px * self.linhas_por_tick
        self._adicionar_impulso_px(delta_px)

    def parar_animacao(self):
        if self._job_anim is not None:
            with suppress(Exception):
                self.canvas.after_cancel(self._job_anim)
            self._job_anim = None
        self._anim_alvo_frac = None
        self._anim_atual_frac = None

    def cancelar(self):
        self.parar_animacao()
        if self._job_sr is not None:
            with suppress(Exception):
                self.canvas.after_cancel(self._job_sr)
            self._job_sr = None


def vincular_scroll_canvas(widget, canvas, frame_interno=None, passo_px=20, linhas_por_tick=3):
    """Vincula rolagem suave (Windows/macOS/Linux) sem conflitar com caixas de texto ou listas."""
    ctrl = ControladorScrollCanvas(
        canvas,
        frame_interno=frame_interno,
        passo_px=passo_px,
        linhas_por_tick=linhas_por_tick,
        horizontal=False,
    )
    widget.bind("<MouseWheel>", ctrl.rolar_evento, add="+")
    widget.bind("<Button-4>", lambda e: ctrl.rolar_passos(-1) if not isinstance(e.widget, _WIDGETS_SCROLL_PROPRIO) else None, add="+")
    widget.bind("<Button-5>", lambda e: ctrl.rolar_passos(1) if not isinstance(e.widget, _WIDGETS_SCROLL_PROPRIO) else None, add="+")
    return ctrl


@contextmanager
def congelar_redesenho(widget):
    """
    Suspende temporariamente o repintamento de um container Tkinter no Windows
    (WM_SETREDRAW) para trocas de aba, visão ou módulo em um único quadro limpo,
    sem piscadas, sem flash branco e sem glitches visuais.
    """
    if not sys.platform.startswith("win") or widget is None:
        yield
        return
    try:
        if not widget.winfo_exists() or not widget.winfo_ismapped():
            yield
            return
        hwnd = widget.winfo_id()
        if not hwnd:
            yield
            return
    except Exception:
        yield
        return

    profundidade = getattr(widget, "_redraw_lock_count", 0)
    widget._redraw_lock_count = profundidade + 1
    bloqueado = False
    user32 = None
    if profundidade == 0:
        try:
            import ctypes
            user32 = ctypes.windll.user32
            user32.SendMessageW(hwnd, 0x000B, 0, 0)  # WM_SETREDRAW = False
            bloqueado = True
        except Exception:
            bloqueado = False

    try:
        yield
    finally:
        atual = max(0, getattr(widget, "_redraw_lock_count", 1) - 1)
        widget._redraw_lock_count = atual
        if bloqueado and atual == 0 and user32 is not None:
            with suppress(Exception):
                if widget.winfo_exists():
                    widget.update_idletasks()
                    user32.SendMessageW(hwnd, 0x000B, 1, 0)  # WM_SETREDRAW = True
                    # RDW_INVALIDATE (0x0001) | RDW_ALLCHILDREN (0x0080) | RDW_UPDATENOW (0x0100)
                    # Sem RDW_ERASE para evitar flash intermediário
                    user32.RedrawWindow(hwnd, None, None, 0x0181)


def posicionar_janela(janela, largura, altura, pai=None):
    janela.update_idletasks()
    sw = janela.winfo_screenwidth()
    sh = janela.winfo_screenheight()
    w = min(largura, max(820, sw - 40))
    h = min(altura, max(580, sh - 80))

    if pai is not None:
        with suppress(Exception):
            if pai.winfo_exists():
                pai.update_idletasks()
                pw = pai.winfo_width()
                ph = pai.winfo_height()
                px = pai.winfo_rootx()
                py = pai.winfo_rooty()
                if pw > 100 and ph > 100:
                    x = px + (pw - w) // 2
                    y = py + (ph - h) // 2
                    x = max(0, min(max(0, sw - w), x))
                    y = max(0, min(max(0, sh - h), y))
                    janela.geometry(f"{w}x{h}+{x}+{y}")
                    return

    x = max(0, (sw - w) // 2)
    y = max(0, (sh - h) // 2 - 15)
    janela.geometry(f"{w}x{h}+{x}+{y}")


def abrir_pasta_no_explorador(caminho):
    """
    Abre diretamente a pasta no explorador do sistema operacional.
    Se receber um arquivo existente, abre a pasta já destacando o arquivo.
    """
    if not caminho:
        return False, "Nenhuma pasta vinculada a este kit ainda."

    caminho_norm = os.path.normpath(caminho)
    eh_arquivo = os.path.isfile(caminho_norm)
    pasta = os.path.dirname(caminho_norm) if eh_arquivo else caminho_norm

    if not os.path.isdir(pasta):
        return False, f"A pasta não foi encontrada:\n{pasta}"

    try:
        if sys.platform.startswith("win"):
            if eh_arquivo:
                subprocess.Popen(["explorer", f"/select,{caminho_norm}"])
            else:
                os.startfile(pasta)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", "-R", caminho_norm] if eh_arquivo else ["open", pasta])
        else:
            subprocess.Popen(["xdg-open", pasta])
        return True, None
    except Exception as e:
        return False, f"Não foi possível abrir a pasta:\n{e}"


def enviar_para_lixeira(caminho):
    """
    Move o arquivo para a Lixeira do sistema operacional.
    Usa 'send2trash' se instalado; no Windows, usa a Shell API nativa (ctypes)
    sem depender de bibliotecas externas.
    """
    caminho_abs = os.path.normpath(os.path.abspath(caminho))
    if not os.path.exists(caminho_abs):
        return

    try:
        from send2trash import send2trash
        send2trash(caminho_abs)
        return
    except ImportError:
        pass

    if sys.platform.startswith("win"):
        import ctypes
        from ctypes import wintypes

        class _SHFILEOPSTRUCTW(ctypes.Structure):
            if ctypes.sizeof(ctypes.c_void_p) == 4:
                _pack_ = 1
            _fields_ = [
                ("hwnd", wintypes.HWND),
                ("wFunc", wintypes.UINT),
                ("pFrom", ctypes.c_void_p),
                ("pTo", ctypes.c_void_p),
                ("fFlags", wintypes.WORD),
                ("fAnyOperationsAborted", wintypes.BOOL),
                ("hNameMappings", ctypes.c_void_p),
                ("lpszProgressTitle", ctypes.c_void_p),
            ]

        FO_DELETE = 3
        FOF_SILENT = 0x0004
        FOF_NOCONFIRMATION = 0x0010
        FOF_ALLOWUNDO = 0x0040
        FOF_NOERRORUI = 0x0400

        buf_origem = ctypes.create_unicode_buffer(caminho_abs + "\0")
        op = _SHFILEOPSTRUCTW(
            hwnd=None,
            wFunc=FO_DELETE,
            pFrom=ctypes.addressof(buf_origem),
            pTo=None,
            fFlags=FOF_ALLOWUNDO | FOF_NOCONFIRMATION | FOF_SILENT | FOF_NOERRORUI,
            fAnyOperationsAborted=False,
            hNameMappings=None,
            lpszProgressTitle=None,
        )

        shell32 = ctypes.windll.shell32
        shell32.SHFileOperationW.argtypes = [ctypes.POINTER(_SHFILEOPSTRUCTW)]
        shell32.SHFileOperationW.restype = ctypes.c_int
        ret = shell32.SHFileOperationW(ctypes.byref(op))

        if ret != 0 or op.fAnyOperationsAborted or os.path.exists(caminho_abs):
            raise OSError(f"Não foi possível enviar o arquivo para a Lixeira (código {ret}).")
        return

    if sys.platform == "darwin":
        res = subprocess.run(
            ["osascript", "-e", f'tell application "Finder" to delete POSIX file "{caminho_abs}"'],
            capture_output=True,
            text=True,
        )
        if res.returncode != 0:
            raise OSError(res.stderr.strip() or "Falha ao mover para a Lixeira.")
        return

    if shutil.which("gio"):
        res = subprocess.run(["gio", "trash", caminho_abs], capture_output=True, text=True)
        if res.returncode == 0:
            return

    raise OSError("Para usar a Lixeira neste sistema, instale: pip install send2trash")


def listar_pdfs_pasta(pasta, ignorados=None):
    """
    Varre uma pasta com os.scandir e retorna lista ordenada de
    tuplas (nome, caminho_completo, mtime) apenas de PDFs válidos.
    """
    if not pasta or not os.path.isdir(pasta):
        return []
    ign = ignorados or set()
    resultados = []
    try:
        with os.scandir(pasta) as it:
            for entry in it:
                nome_low = entry.name.lower()
                if not nome_low.endswith(".pdf") or nome_low in ign:
                    continue
                try:
                    if entry.is_file():
                        resultados.append((entry.name, entry.path, entry.stat().st_mtime))
                except OSError:
                    continue
    except OSError:
        return []
    resultados.sort(key=lambda item: item[0].lower())
    return resultados


def salvar_json_seguro(caminho, dados):
    """Grava JSON de forma atômica (temp + os.replace) evitando corrupção de arquivo."""
    if not caminho:
        return False
    pasta = os.path.dirname(os.path.abspath(caminho))
    tmp_path = None
    try:
        os.makedirs(pasta, exist_ok=True)
        fd, tmp_path = tempfile.mkstemp(prefix=".tmp_cfg_", suffix=".json", dir=pasta)
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(dados, f, indent=2, ensure_ascii=False)
        os.replace(tmp_path, caminho)
        return True
    except OSError:
        if tmp_path and os.path.exists(tmp_path):
            with suppress(OSError):
                os.remove(tmp_path)
        return False


# ==============================================================================
# CRITÉRIOS OFICIAIS DO KIT E CONSTANTES COMPILADAS
# ==============================================================================

CRITERIOS_KIT = [
    (1, "Capa", [
        ("capa resumo kits", 25),
        ("capa resumo", 22),
        ("ensaios apresentados", 25),
        ("id kit neovia", 25),
        ("relatorio de ensaios", 18),
        ("folha de rosto", 10),
        ("capa", 6),
    ]),
    (2, "Planilha Apontamento", [
        ("relatorio de apontamento diario", 18),
        ("apontamento diario", 14),
        ("planilha apontamento", 12),
        ("planilha de apontamento", 12),
        ("apontamento", 3),
    ]),
    (3, "Ficha Apontamento", [
        ("ficha apontamento", 14),
        ("ficha de apontamento", 14),
    ]),
    (4, "Relatorio de CAP", [
        ("relatorio completo de cap", 28),
        ("relatorio de ensaios de cap", 28),
        ("controle de ligantes", 25),
        ("controle de ligante", 25),
        ("certificado de qualidade cap", 25),
        ("cap borracha", 20),
        ("cimentos asfalticos", 18),
        ("stratura asfaltos", 18),
        ("relatorio de cap", 16),
        ("relatorio cap", 16),
        ("certificado de cap", 16),
        ("ligante asfaltico", 12),
        ("capflex", 12),
        ("cap 50", 10),
        ("cap 30", 10),
        ("cap", 5),
    ]),
    (5, "Granulometria", [
        ("composicao dos materiais", 18),
        ("analise granulometrica", 12),
        ("granulometria", 10),
        ("granulometrica", 10),
        ("peneiramento", 8),
    ]),
    (6, "Equivalente de areia", [
        ("equivalente de areia", 14),
        ("equivalente areia", 14),
    ]),
    (7, "Ensaios de CBUQ", [
        ("controle de ensaios de cbuq", 24),
        ("controle de amostragens", 22),
        ("controle marshall", 22),
        ("ensaios de cbuq", 14),
        ("ensaio de cbuq", 14),
        ("ensaio cbuq", 14),
        ("marshall", 10),
        ("cbuq", 8),
    ]),
    (8, "Temperatura", [
        ("relatorio de usinagem", 18),
        ("controle de temperatura", 14),
        ("temperatura", 8),
    ]),
    (9, "Ficha de Extração", [
        ("extracao de de prova de mistura betuminosa", 20),
        ("extracao de corpo de prova de mistura betuminosa", 20),
        ("prova de mistura betuminosa", 18),
        ("ficha de extracao", 14),
        ("ficha extracao", 14),
        ("extracao de corpo", 12),
        ("extracao de betume", 12),
        ("extracao", 9),
    ]),
    (10, "Relatório Vazios", [
        ("certificado de volume de vazios e espessura", 22),
        ("corpo de prova planilha", 18),
        ("relatorio de vazios", 14),
        ("relatorio vazios", 14),
        ("volume de vazios", 14),
        ("grau de compactacao", 12),
        ("vazios", 9),
    ]),
    (11, "Taxa", [
        ("relatorio de taxa de ligacao", 24),
        ("controle de pintura de ligacao", 24),
        ("taxa de ligacao", 20),
        ("taxa residual", 16),
        ("peso bandeja", 14),
        ("area bandeja", 14),
        ("tipo de emulsao", 14),
        ("taxa de aplicacao", 12),
        ("taxa de ligante", 12),
        ("pintura de ligacao", 12),
        ("imprimacao", 10),
        ("taxa", 7),
    ]),
    (12, "Mancha", [
        ("macrotextura", 14),
        ("macro textura", 14),
        ("mancha de areia", 12),
        ("mancha", 8),
    ]),
    (13, "Pêndulo", [
        ("microtextura", 14),
        ("micro textura", 14),
        ("pendulo britanico", 12),
        ("pendulo", 9),
    ]),
    (14, "Régua", [
        ("regua de 3", 12),
        ("irregularidade", 10),
        ("regua", 8),
    ]),
    (15, "Viga", [
        ("viga benkelman", 12),
        ("deflexao", 10),
        ("viga", 8),
    ]),
]

ENSAIOS_CAMPO = frozenset({11, 12, 13, 14, 15})
ORDENS_EXTRACAO_VAZIOS = frozenset({9, 10})
GRUPO_EXTRACAO_VAZIOS = (9, 10)
TITULO_GRUPO_EXTRACAO_VAZIOS = "09/10 - Ficha de Extração / Relatório Vazios"
MAPA_TITULOS_CRITERIO = {ordem: titulo for ordem, titulo, _ in CRITERIOS_KIT}
LIMITE_COLUNAS_POR_ORDEM = {
    4: 6,  # Relatorio de CAP: máximo de 6 páginas lado a lado (1 relatório por linha)
}


def obter_colunas_grupo(ordem, colunas_disponiveis):
    """Retorna o limite de colunas para a seção, respeitando o espaço visível da janela."""
    colunas_base = max(1, int(colunas_disponiveis))
    limite = LIMITE_COLUNAS_POR_ORDEM.get(ordem)
    return min(colunas_base, limite) if limite else colunas_base


def obter_grupo_visual_ordem(ordem):
    """Unifica Ficha de Extração (09) e Relatório Vazios (10) na mesma seção."""
    return GRUPO_EXTRACAO_VAZIOS if ordem in ORDENS_EXTRACAO_VAZIOS else ordem


def obter_ordem_grupo(ordem):
    """Ordem numérica unificada para manter páginas 09 e 10 juntas sem desfazer a alternância."""
    return 9 if ordem in ORDENS_EXTRACAO_VAZIOS else ordem


NIVEIS_COMPACTACAO = {
    "Sem compactação extra": None,
    "Leve (alta qualidade)": (200, 150, 82),
    "Média (recomendado)": (150, 120, 68),
    "Forte (menor tamanho)": (120, 96, 52),
    "Máxima (menor tamanho)": (105, 92, 44),
}

COMPACTACAO_PADRAO = "Máxima (menor tamanho)"

OBS_PADRAO_CAPA = (
    'Ensaios mencionados como "NA - Não se Aplica" não efetuados devido não '
    "terem atingido valores e condições mínimos exigidos para execução."
)

EQUIPES_PADRAO = ["RODRIGO", "MEZENGA", "VANDERLEY"]
EQUIPES_CONHECIDAS = ("RODRIGO", "MEZENGA", "VANDERLEY", "NIVALDO", "EDER")
CHAVE_TAXA_CAPA = "taxa de pintura de ligacao"

SECOES_CAPA = [
    (
        "PRÉ USINAGEM",
        [
            ("ensaios do ligante", "Ensaios do Ligante"),
            ("umidade ponderada", "Umidade Ponderada"),
            ("equivalente de areia", "Equivalente de areia"),
            ("granulometria dos silos quentes / frios", "Granulometria dos Silos Quentes / Frios"),
        ],
    ),
    (
        "USINAGEM",
        [
            ("controle de temperatura da usina", "Controle de Temperatura da Usina"),
            ("teor de ligante", "Teor de Ligante"),
            ("granulometria da mistura", "Granulometria da Mistura"),
            ("rice test", "Rice Test"),
            ("parametros marshall", "Parâmetros Marshall, RTDC, Estabilidade, Fluência"),
        ],
    ),
    (
        "EXECUÇÃO / APLICAÇÃO",
        [
            ("taxa de pintura de ligacao", "Taxa de Pintura de Ligação"),
            ("mancha de areia", "Mancha de areia"),
            ("pendulo britanico", "Pêndulo Britânico"),
            ("irregularidade pela regua", "Irregularidade pela Régua"),
            ("controle de aplicacao", "Controle de Aplicação (Rastreabilidade)"),
            ("boletim de medicao", "Boletim de Medição"),
        ],
    ),
    (
        "PÓS EXECUÇÃO / APLICAÇÃO",
        [
            ("controle de vazios e espessuras", "Controle de Vazios e Espessuras"),
        ],
    ),
]

CRITERIOS_COMPILADOS = [
    (
        _ord,
        _tit,
        [
            (
                re.compile(r"\brelatorio de ensaios\b(?!\s+de\s+cap\b)")
                if (_ord == 1 and _kw == "relatorio de ensaios")
                else re.compile(rf"\b{re.escape(_kw)}\b"),
                _peso,
            )
            for _kw, _peso in _kws
        ],
    )
    for _ord, _tit, _kws in CRITERIOS_KIT
]

# Expressões regulares pré-compiladas
RX_SEPARADORES = re.compile(r"[_\-.]+")
RX_MACRO = re.compile(r"\bmacro\s?textura\b")
RX_MICRO = re.compile(r"\bmicro\s?textura\b")
RX_CBUQ_CAPA = re.compile(r"controle de ensaios\s+cbuq")
RX_EQUIVALENTE = re.compile(r"\bequivalente\b")
RX_APROVADO = re.compile(r"\baprovado\b")
RX_REPROVADO = re.compile(r"\breprovado\b")
RX_DATA_GENERICA = re.compile(r"(\d{2})[/.\-](\d{2})[/.\-](\d{2,4})")
RX_DATA_PASTA = re.compile(r"(?<!\d)(\d{2})[/.\-_](\d{2})[/.\-_](\d{2,4})(?!\d)")
RX_ROD_3 = re.compile(r"(\d{3})")
RX_ROD_PASTA = re.compile(r"(?:^|[\s\-_])(?:sp[\s\-_]*)?(280|255)(?=$|[\s\-_])")
RX_ROD_SETOR = re.compile(r"\b(?:sp\s*[-\s]*)?(280|255)\b")
RX_SETOR_TXT = re.compile(r"\bsetor\b[^\n]{0,40}?\b(?:sp\s*[-\s]*)?(280|255)\b")
RX_KM = re.compile(r"\b(\d{2,3})\s*\+\s*(\d{3})\b")
RX_ID_KIT = re.compile(r"id\s*kit\s*neovia\s*[:\-]?\s*(\d+)")
RX_KIT_ARQUIVO = re.compile(r"kit[-\s_]*(\d+)", re.IGNORECASE)
RX_NUM_ISOLADO = re.compile(r"(?<!\d)(\d{1,6})(?!\d)")
RX_PALAVRA_AZ = re.compile(r"[a-z]{3,}")
RX_ESPACO_SEP = re.compile(r"[\-_./]+")
RX_EQUIPES_CONHECIDAS = re.compile(
    r"\b(" + "|".join(re.escape(n.lower()) for n in sorted(EQUIPES_CONHECIDAS, key=len, reverse=True)) + r")\b"
)
RX_EQUIPE_TXT = re.compile(r"\b(?:equipes?|encarregado)\b[\s\S]{0,60}?" + RX_EQUIPES_CONHECIDAS.pattern)
RX_EQUIPE_CAPA_FALLBACK = tuple(
    (
        nome_eq,
        re.compile(rf"(?:equipes?|encarregado(?:\s+da?\s+frente)?)\s*[:\-]?[\s\S]{{0,25}}?\b{nome_eq.lower()}\b"),
    )
    for nome_eq in EQUIPES_CONHECIDAS
)
RX_DATAS_KIT = (
    re.compile(r"datas?\s*ex\.?\s*servico\s*[:\-]?\s*(\d{2}/\d{2}/\d{4})"),
    re.compile(r"producao\s*do\s*dia\s*[:\-]?\s*(\d{2}/\d{2}/\d{4})"),
    re.compile(r"data\s*(?:do\s*servico|coleta|apontamento)?\s*[:\-]?\s*(\d{2}/\d{2}/\d{4})"),
)
RX_SEGMENTO_VAZIOS = re.compile(r"segmento\s*ensaiado\s*1\s*[:\-]?\s*(\d+\+\d+)\s+(\d+\+\d+)")
RX_NOME_INVALIDO = re.compile(r'[\\/:*?"<>|]+')
RX_SO_ALFANUM = re.compile(r"[^A-Za-zÀ-ú0-9]+")
RX_SO_LETRAS = re.compile(r"[^a-z]")
RX_DIRECOES = tuple((d, re.compile(rf"\b{d}\b")) for d in ("leste", "oeste", "norte", "sul"))
RX_CAPA_DATA_PROD = re.compile(r"producao\s*do\s*dia\s*[:\-]?\s*(\d{2}[/.\-]\d{2}[/.\-]\d{2,4})")
RX_CAPA_EQUIPE_POS = re.compile(r"equipe\s*[:\-]?", re.IGNORECASE)
RX_CAPA_EQUIPE_CHK = re.compile(r"(?:(?:[☑☒]|\[X\])\s*([A-ZÀ-Ú]{3,})|([A-ZÀ-Ú]{3,})\s*(?:[☑☒]|\[X\]))")
RX_CAPA_PRIMEIRA_PAL = re.compile(r"([A-Za-zÀ-ú]{3,})")
RX_CAPA_ROD_POS = re.compile(r"rodovia\s*[:\-]?", re.IGNORECASE)
RX_CAPA_ROD_CHK = re.compile(r"(?:(?:[☑☒]|\[X\])\s*SP[-\s]*(\d{3})|SP[-\s]*(\d{3})\s*(?:[☑☒]|\[X\]))", re.IGNORECASE)
RX_CAPA_ROD_PLAIN = re.compile(r"(?<!☐)\s*SP[-\s]*(\d{3})", re.IGNORECASE)

_STOPWORDS_PASTA = frozenset({
    "kit", "kits", "diurno", "noturno", "ensaios", "ensaio", "lote", "cbuq",
    "obra", "pista", "leste", "oeste", "norte", "sul", "sp", "spvias", "neovia",
    "motiva", "dia", "mes", "ano", "rodovia", "equipe", "frente", "completo",
    "final", "novo", "pasta", "relatorio", "fresagem", "recomposicao", "pavimento",
})

_MAPA_LATIN1 = str.maketrans({
    "\u201c": '"',
    "\u201d": '"',
    "\u2018": "'",
    "\u2019": "'",
    "\u2013": "-",
    "\u2014": "-",
    "\u2022": "-",
    "\u00a0": " ",
})

_MARCADORES_CAP = (
    "relatorio completo de cap",
    "relatorio de ensaios de cap",
    "controle de ligantes",
    "controle de ligante",
    "certificado de qualidade cap",
    "cap borracha",
    "stratura asfaltos",
)


# =============================================================================
# EXTRAÇÃO DO NOME DA PASTA (Nº DO KIT, DATA, EQUIPE E RODOVIA)
# =============================================================================

@lru_cache(maxsize=4096)
def _normalizar_texto_curto(texto):
    nfkd = unicodedata.normalize("NFKD", texto)
    return "".join(c for c in nfkd if not unicodedata.combining(c)).lower()


def normalizar_texto(texto):
    if not texto:
        return ""
    if len(texto) <= 256:
        return _normalizar_texto_curto(texto)
    nfkd = unicodedata.normalize("NFKD", texto)
    return "".join(c for c in nfkd if not unicodedata.combining(c)).lower()


def parsear_data_kit(data_str):
    """Converte string de data (DD/MM/AAAA ou DD/MM/AA) em datetime.date, ou None."""
    if not data_str:
        return None
    m_dt = RX_DATA_GENERICA.search(str(data_str))
    if not m_dt:
        return None
    dia, mes, ano = int(m_dt.group(1)), int(m_dt.group(2)), int(m_dt.group(3))
    if ano < 100:
        ano += 2000
    with suppress(ValueError):
        return date(ano, mes, dia)
    return None


def extrair_metadados_nome_pasta(pasta):
    """
    Extrai id_kit, data (DD/MM/AAAA), equipe e rodovia diretamente do nome da pasta do kit.
    Exemplos: 'KIT-0303 - 16-11-26 - RODRIGO_280', 'KIT 304 17_11_26 VANDERLEY SP-255'.
    """
    res = {"id_kit": "", "data": "", "equipe": "", "rodovia": ""}
    if not pasta:
        return res

    nome_pasta = os.path.basename(os.path.normpath(pasta))
    if not nome_pasta:
        return res

    trab = normalizar_texto(nome_pasta)

    for m_dt in RX_DATA_PASTA.finditer(trab):
        dia, mes, ano = int(m_dt.group(1)), int(m_dt.group(2)), m_dt.group(3)
        if 1 <= dia <= 31 and 1 <= mes <= 12:
            ano_4 = f"20{ano}" if len(ano) == 2 else ano
            res["data"] = f"{dia:02d}/{mes:02d}/{ano_4}"
            trab = trab[: m_dt.start()] + " " + trab[m_dt.end() :]
            break

    m_kit = RX_KIT_ARQUIVO.search(trab)
    if m_kit:
        res["id_kit"] = m_kit.group(1)
        trab = trab[: m_kit.start()] + " " + trab[m_kit.end() :]

    m_rod = RX_ROD_PASTA.search(trab)
    if m_rod:
        res["rodovia"] = f"SP-{m_rod.group(1)}"
        trab = trab[: m_rod.start()] + " " + trab[m_rod.end() :]

    if not res["id_kit"]:
        m_num = RX_NUM_ISOLADO.search(trab)
        if m_num:
            res["id_kit"] = m_num.group(1)
            trab = trab[: m_num.start()] + " " + trab[m_num.end() :]

    trab_esp = RX_ESPACO_SEP.sub(" ", trab)
    m_eq = RX_EQUIPES_CONHECIDAS.search(trab_esp)
    if m_eq:
        res["equipe"] = m_eq.group(1).upper()
    else:
        for tok in RX_PALAVRA_AZ.findall(trab_esp):
            if tok not in _STOPWORDS_PASTA:
                res["equipe"] = tok.upper()
                break

    return res


# =============================================================================
# PERSISTÊNCIA LOCAL (.kit_config.json) E GLOBAL (config_kit.json)
# =============================================================================

def obter_caminho_estado_pasta(pasta):
    if not pasta or not os.path.isdir(pasta):
        return ""
    return os.path.join(pasta, NOME_ARQUIVO_CONFIG_KIT)


def carregar_estado_pasta_kit(pasta):
    caminho = obter_caminho_estado_pasta(pasta)
    if not caminho or not os.path.isfile(caminho):
        return None
    try:
        with open(caminho, "r", encoding="utf-8") as f:
            dados = json.load(f)
        return dados if isinstance(dados, dict) else None
    except (OSError, json.JSONDecodeError):
        return None


def salvar_estado_pasta_kit(pasta, dados_estado):
    caminho = obter_caminho_estado_pasta(pasta)
    return salvar_json_seguro(caminho, dados_estado) if caminho else False


def obter_caminho_config():
    if sys.platform.startswith("win"):
        base_user = os.environ.get("APPDATA") or os.path.expanduser("~")
        pasta_cfg = os.path.join(base_user, "CentralFerramentas")
    else:
        pasta_cfg = os.path.join(os.path.expanduser("~"), ".central_ferramentas")
    with suppress(OSError):
        os.makedirs(pasta_cfg, exist_ok=True)
    return os.path.join(pasta_cfg, "config_kit.json")


def _obter_caminho_config_legado():
    pasta_base = (
        os.path.dirname(sys.executable)
        if getattr(sys, "frozen", False)
        else os.path.dirname(os.path.abspath(__file__))
    )
    return os.path.join(pasta_base, "config_kit.json")


def carregar_config():
    padrao = {
        "ultimo_id_kit": "",
        "capa_auto": True,
        "ausente_padrao": "NA",
        "logo_esq": "",
        "logo_dir": "",
    }
    caminho = obter_caminho_config()
    if not os.path.isfile(caminho):
        legado = _obter_caminho_config_legado()
        if os.path.isfile(legado):
            caminho = legado
        else:
            return padrao
    try:
        with open(caminho, "r", encoding="utf-8") as f:
            dados = json.load(f)
        if isinstance(dados, dict):
            padrao.update({
                "ultimo_id_kit": str(dados.get("ultimo_id_kit", "")),
                "capa_auto": bool(dados.get("capa_auto", True)),
                "ausente_padrao": str(dados.get("ausente_padrao", "NA"))
                if dados.get("ausente_padrao") in ("NA", "N")
                else "NA",
                "logo_esq": str(dados.get("logo_esq", "") or ""),
                "logo_dir": str(dados.get("logo_dir", "") or ""),
            })
    except (OSError, json.JSONDecodeError):
        pass
    return padrao


def salvar_config(dados_cfg):
    salvar_json_seguro(obter_caminho_config(), dados_cfg)


def sugerir_proximo_id(ultimo_id, delta=1):
    ultimo = (ultimo_id or "").strip()
    if ultimo.isdigit():
        return str(max(0, int(ultimo) + delta)).zfill(len(ultimo))
    return ultimo


# =============================================================================
# REGRA CENTRAL DE STATUS DOS ITENS (CAPA NÃO CONTA COMO OK — ATENÇÃO ⚠)
# =============================================================================

def analisar_status_itens_kit(paginas):
    """
    Separa páginas de conteúdo de páginas de capa (eh_capa=True):
      - Item 01 (Capa do Kit): 'ok' quando presente; caso contrário 'faltando'.
      - Itens 02..15:
          * 'ok'          -> possui >= 1 página de conteúdo (not eh_capa)
          * 'aprovado'    -> item 06 aprovado dentro do CBUQ (com conteúdo)
          * 'apenas_capa' -> possui >= 1 capa e 0 páginas de conteúdo (SINAL ⚠)
          * 'faltando'    -> nenhuma página vinculada
    """
    cont_conteudo = {}
    cont_capa = {}
    eq_aprovado = False

    for p in paginas:
        ordem = p["ordem"]
        if p.get("eh_capa"):
            cont_capa[ordem] = cont_capa.get(ordem, 0) + 1
        else:
            cont_conteudo[ordem] = cont_conteudo.get(ordem, 0) + 1
            if p.get("contem_eq_areia"):
                eq_aprovado = True

    resultado = {}
    for ordem, titulo, _ in CRITERIOS_KIT:
        qtd_cont = cont_conteudo.get(ordem, 0)
        qtd_cap = cont_capa.get(ordem, 0)
        qtd_tot = qtd_cont + qtd_cap

        if ordem == 1:
            estado = "ok" if qtd_tot > 0 else "faltando"
        elif qtd_cont > 0:
            estado = "ok"
        elif ordem == 6 and eq_aprovado:
            estado = "aprovado"
        elif qtd_cap > 0:
            estado = "apenas_capa"
        else:
            estado = "faltando"

        resultado[ordem] = {
            "ordem": ordem,
            "titulo": titulo,
            "estado": estado,
            "qtd_conteudo": qtd_cont,
            "qtd_capa": qtd_cap,
            "qtd_total": qtd_tot,
        }

    return resultado


# =============================================================================
# DETECÇÃO AUTOMÁTICA DE ORIENTAÇÃO (TEXTO VETORIAL + ESCANEADOS)
# =============================================================================

def _detectar_orientacao_por_texto(pagina):
    pesos = {0: 0, 90: 0, 180: 0, 270: 0}
    try:
        flags = getattr(fitz, "TEXT_PRESERVE_WHITESPACE", 0)
        info = pagina.get_text("dict", flags=flags)
    except TypeError:
        try:
            info = pagina.get_text("dict")
        except Exception:
            return None, 0
    except Exception:
        return None, 0

    if not info or "blocks" not in info:
        return None, 0

    for bloco in info["blocks"]:
        if bloco.get("type") != 0:
            continue
        for linha in bloco.get("lines", ()):
            dx, dy = linha.get("dir", (1.0, 0.0))
            qtd_chars = sum(
                1 for span in linha.get("spans", ()) for ch in span.get("text", "") if ch.isalnum()
            )
            if qtd_chars < 2:
                continue

            if abs(dx) >= abs(dy):
                rot_nec = 0 if dx >= 0 else 180
            else:
                rot_nec = 90 if dy < 0 else 270
            pesos[rot_nec] += qtd_chars

    total = sum(pesos.values())
    if total < 12:
        return None, total

    melhor_rot = max(pesos, key=pesos.get)
    if melhor_rot == 0:
        return 0, total
    return (melhor_rot, total) if (pesos[melhor_rot] / float(total)) >= 0.55 else (0, total)


def _detectar_orientacao_por_imagem(img_pil, ordem=None):
    if img_pil is None:
        return 0

    try:
        cinza = img_pil.convert("L")
        w, h = cinza.size
        if w < 40 or h < 40:
            return 0

        escala = 180.0 / max(w, h)
        nw = max(40, int(w * escala))
        nh = max(40, int(h * escala))
        cinza = cinza.resize((nw, nh), _RESAMPLE_BILINEAR)

        mx = max(2, int(nw * 0.08))
        my = max(2, int(nh * 0.08))
        miolo = cinza.crop((mx, my, nw - mx, nh - my))
        mw, mh = miolo.size
        if mw < 20 or mh < 20:
            return 0

        perfil_h = list(miolo.resize((1, mh), _RESAMPLE_BILINEAR).getdata())
        perfil_v = list(miolo.resize((mw, 1), _RESAMPLE_BILINEAR).getdata())

        energia_h = sum(abs(perfil_h[i] - perfil_h[i - 1]) for i in range(1, mh)) / max(1, mh - 1)
        energia_v = sum(abs(perfil_v[i] - perfil_v[i - 1]) for i in range(1, mw)) / max(1, mw - 1)

        if max(energia_h, energia_v) < 2.0:
            return 90 if (ordem == 5 and h > w) else 0
        if energia_v > energia_h * 1.45:
            return 90
        if energia_h > energia_v * 1.15:
            return 0
    except Exception:
        pass

    return 90 if (ordem == 5 and img_pil.height > img_pil.width) else 0


def detectar_rotacao_pagina(pagina, img_pil=None, ordem=None, texto_len=None):
    if texto_len is not None and texto_len < 12:
        return _detectar_orientacao_por_imagem(img_pil, ordem=ordem)
    rot_txt, _ = _detectar_orientacao_por_texto(pagina)
    return rot_txt if rot_txt is not None else _detectar_orientacao_por_imagem(img_pil, ordem=ordem)


# =============================================================================
# RECONHECIMENTO DE DOCUMENTOS E EXTRAÇÃO DE METADADOS
# =============================================================================

def eh_capa_principal_kit(txt_norm):
    if "ensaios apresentados" in txt_norm or "id kit neovia" in txt_norm:
        return True
    return "relatorio de ensaios" in txt_norm and (
        "pre usinagem" in txt_norm or "producao do dia" in txt_norm
    )


def eh_relatorio_cap(nome_norm, txt_norm):
    combinado = f"{nome_norm}\n{txt_norm}"
    return any(m in combinado for m in _MARCADORES_CAP)


def eh_ensaio_cbuq(txt_norm):
    if "controle de amostragens" in txt_norm and (
        "controle marshall" in txt_norm or "cbuq" in txt_norm
    ):
        return True
    return bool(RX_CBUQ_CAPA.search(txt_norm))


def verificar_equivalente_aprovado(txt_norm):
    for match in RX_EQUIVALENTE.finditer(txt_norm):
        trecho = txt_norm[match.start() : match.start() + 300]
        if ("media equiv" in trecho or "areia" in trecho) and RX_APROVADO.search(trecho):
            if not RX_REPROVADO.search(trecho):
                return True
    return False


def pontuar_criterio(txt_norm, ignorar_capa=False):
    if not ignorar_capa and eh_capa_principal_kit(txt_norm):
        return 1, "Capa", 100

    melhor_ord, melhor_tit, melhor_pts = 99, "Não identificado", 0
    for ordem, titulo, padroes in CRITERIOS_COMPILADOS:
        if ignorar_capa and ordem == 1:
            continue
        pts = sum(peso for rx, peso in padroes if rx.search(txt_norm))
        if pts > melhor_pts:
            melhor_ord, melhor_tit, melhor_pts = ordem, titulo, pts

    return melhor_ord, melhor_tit, melhor_pts


def identificar_documento(nome_norm, txt_norm, tem_imagens=False):
    if eh_relatorio_cap(nome_norm, txt_norm):
        return 4, "Relatorio de CAP"
    if eh_ensaio_cbuq(txt_norm):
        return 7, "Ensaios de CBUQ"

    ord_txt, tit_txt, pts_txt = pontuar_criterio(txt_norm)
    ord_nome, tit_nome, pts_nome = pontuar_criterio(nome_norm)

    if pts_txt >= pts_nome and pts_txt > 0:
        return ord_txt, tit_txt
    if pts_nome > 0:
        return ord_nome, tit_nome
    if len(txt_norm.strip()) < 40 and tem_imagens:
        return 3, "Ficha Apontamento"

    return 99, "Não identificado"


def eh_capa_de_campo(ordem, txt_pag_norm):
    if ordem not in ENSAIOS_CAMPO:
        return False
    if ordem == 12 and RX_MACRO.search(txt_pag_norm):
        return True
    if ordem == 13 and RX_MICRO.search(txt_pag_norm):
        return True
    if ordem == 11:
        return (
            "relatorio de taxa de ligacao" in txt_pag_norm
            and "controle de pintura de ligacao" not in txt_pag_norm
            and "peso bandeja" not in txt_pag_norm
            and len(txt_pag_norm.strip()) < 350
        )
    return len(txt_pag_norm.strip()) < 350 and "km" not in txt_pag_norm


def _montar_nome_arquivo_kit(id_kit, data_str, equipe, rodovia):
    data_fmt = ""
    m_data = RX_DATA_GENERICA.search(data_str or "")
    if m_data:
        data_fmt = f"{m_data.group(1)}-{m_data.group(2)}-{m_data.group(3)[-2:]}"

    m_rod = RX_ROD_3.search(rodovia or "")
    rod_num = m_rod.group(1) if m_rod else ""

    eq_limpa = RX_SO_ALFANUM.sub("", (equipe or "").strip()).upper()
    id_limpo = (id_kit or "").strip()

    if not any((id_limpo, data_fmt, eq_limpa, rod_num)):
        return "kit_completo.pdf"

    partes = []
    if id_limpo:
        partes.append(f"KIT-{id_limpo}")
    if data_fmt:
        partes.append(data_fmt)
    if eq_limpa and rod_num:
        partes.append(f"{eq_limpa}_{rod_num}")
    elif eq_limpa:
        partes.append(eq_limpa)
    elif rod_num:
        partes.append(rod_num)

    nome_final = RX_NOME_INVALIDO.sub("", " - ".join(partes)).strip()
    return f"{nome_final}.pdf" if nome_final else "kit_completo.pdf"


def extrair_nome_kit_da_capa(paginas):
    item_capa = next((p for p in paginas if p["ordem"] == 1), None)
    if not item_capa:
        return "kit_completo.pdf"

    dados_capa = item_capa.get("dados_capa")
    if isinstance(dados_capa, dict):
        return _montar_nome_arquivo_kit(
            dados_capa.get("id_kit", ""),
            dados_capa.get("data", ""),
            dados_capa.get("equipe", ""),
            dados_capa.get("rodovia", ""),
        )

    texto_bruto = item_capa.get("texto_bruto")
    if texto_bruto is None:
        try:
            with fitz.open(item_capa["caminho"]) as doc:
                texto_bruto = doc.load_page(item_capa["num_pagina"]).get_text("text") or ""
        except Exception:
            return "kit_completo.pdf"

    txt_norm = normalizar_texto(texto_bruto)
    m_id = RX_ID_KIT.search(txt_norm)
    id_kit = m_id.group(1) if m_id else ""

    m_data = RX_CAPA_DATA_PROD.search(txt_norm)
    data_str = m_data.group(1) if m_data else ""

    equipe = ""
    m_pos_eq = RX_CAPA_EQUIPE_POS.search(texto_bruto)
    if m_pos_eq:
        trecho_eq = texto_bruto[m_pos_eq.end() : m_pos_eq.end() + 140]
        for m_chk in RX_CAPA_EQUIPE_CHK.finditer(trecho_eq):
            cand = (m_chk.group(1) or m_chk.group(2) or "").strip()
            if normalizar_texto(cand) not in ("diurno", "noturno", "ensaios"):
                equipe = cand.upper()
                break
        if not equipe:
            m_first = RX_CAPA_PRIMEIRA_PAL.search(trecho_eq)
            if m_first:
                equipe = m_first.group(1).upper()

    rodovia = ""
    m_pos_rod = RX_CAPA_ROD_POS.search(texto_bruto)
    trecho_rod = (
        texto_bruto[m_pos_rod.end() : m_pos_rod.end() + 140]
        if m_pos_rod
        else texto_bruto[:400]
    )
    m_rod_chk = RX_CAPA_ROD_CHK.search(trecho_rod)
    if m_rod_chk:
        rodovia = m_rod_chk.group(1) or m_rod_chk.group(2)
    else:
        m_rod = RX_CAPA_ROD_PLAIN.search(trecho_rod)
        if m_rod:
            rodovia = m_rod.group(1)

    return _montar_nome_arquivo_kit(id_kit, data_str, equipe, rodovia)


def _agrupar_palavras_por_linha(pagina, tolerancia_y=4.5):
    palavras = pagina.get_text("words")
    if not palavras:
        return []

    palavras.sort(key=lambda w: w[1])
    linhas = []
    grupo = []
    y_ref = None

    for w in palavras:
        if y_ref is None or abs(w[1] - y_ref) <= tolerancia_y:
            grupo.append(w)
            if y_ref is None:
                y_ref = w[1]
        else:
            grupo.sort(key=lambda item: item[0])
            linhas.append((y_ref, grupo))
            grupo = [w]
            y_ref = w[1]

    if grupo:
        grupo.sort(key=lambda item: item[0])
        linhas.append((y_ref, grupo))

    return linhas


def _extrair_rodovia_setor_apontamento(dados_apontamento):
    for linhas, txt_pag_norm in dados_apontamento:
        for idx_l, (_, words) in enumerate(linhas):
            for idx_w, w in enumerate(words):
                tok = normalizar_texto(w[4]).strip(":- ")
                if tok == "setor" or tok.startswith("setor"):
                    resto = normalizar_texto(" ".join(x[4] for x in words[idx_w + 1 :]))
                    m_dir = RX_ROD_SETOR.search(resto)
                    if m_dir:
                        return f"SP-{m_dir.group(1)}"

                    x_min, x_max = w[0] - 40, w[2] + 60
                    for _, prox_words in linhas[idx_l + 1 : idx_l + 8]:
                        abaixo = normalizar_texto(
                            " ".join(pw[4] for pw in prox_words if x_min <= ((pw[0] + pw[2]) / 2) <= x_max)
                        )
                        m_ab = RX_ROD_SETOR.search(abaixo)
                        if m_ab:
                            return f"SP-{m_ab.group(1)}"

        m_txt = RX_SETOR_TXT.search(txt_pag_norm)
        if m_txt:
            return f"SP-{m_txt.group(1)}"

    return ""


def _extrair_equipe_apontamento(dados_apontamento):
    rotulos_parada = frozenset({
        "setor", "rodovia", "turno", "data", "obra", "fiscal", "pista", "faixa", "km",
    })
    palavras_ignorar = rotulos_parada | frozenset({
        "equipe", "equipes", "encarregado", "frente", "diurno", "noturno",
        "inicial", "final", "comp", "larg", "esp", "total", "lote", "servico",
        "placa", "neovia", "motiva", "spvias", "cbuq", "fresagem", "recomposicao",
        "apontamento", "diario", "relatorio", "cliente", "obs", "pavimento",
    })

    candidato_generico = ""
    textos_paginas = []

    for linhas, txt_pag_norm in dados_apontamento:
        textos_paginas.append(txt_pag_norm)

        for idx_l, (_, words) in enumerate(linhas):
            for idx_w, w in enumerate(words):
                tok = normalizar_texto(w[4]).strip(":- ")
                if not (tok in ("equipe", "equipes") or tok.startswith(("equipe", "encarregad"))):
                    continue

                palavras_dir = []
                for x in words[idx_w + 1 :]:
                    if x[0] > w[2] + 220:
                        break
                    tok_x = normalizar_texto(x[4]).strip(":- ")
                    if x[4].strip().endswith(":") or tok_x in rotulos_parada:
                        break
                    palavras_dir.append(x)

                if palavras_dir:
                    m_dir = RX_EQUIPES_CONHECIDAS.search(
                        normalizar_texto(" ".join(x[4] for x in palavras_dir))
                    )
                    if m_dir:
                        return m_dir.group(1).upper()

                x_min = w[0] - 60
                if idx_w > 0 and words[idx_w - 1][2] < w[0] - 10:
                    x_min = max(x_min, words[idx_w - 1][2] + 2)

                x_max = w[2] + 90
                if idx_w + 1 < len(words) and words[idx_w + 1][0] > w[2] + 10:
                    x_max = min(x_max, words[idx_w + 1][0] - 2)

                for _, prox_words in linhas[idx_l + 1 : idx_l + 10]:
                    abaixo_words = [
                        pw for pw in prox_words if x_min <= ((pw[0] + pw[2]) / 2) <= x_max
                    ]
                    if not abaixo_words:
                        continue
                    m_ab = RX_EQUIPES_CONHECIDAS.search(
                        normalizar_texto(" ".join(pw[4] for pw in abaixo_words))
                    )
                    if m_ab:
                        return m_ab.group(1).upper()

                    if not candidato_generico:
                        for pw in abaixo_words:
                            cand = RX_SO_LETRAS.sub("", normalizar_texto(pw[4]))
                            if len(cand) >= 3 and cand not in palavras_ignorar:
                                candidato_generico = cand.upper()
                                break

                if not candidato_generico and palavras_dir:
                    for pw in palavras_dir[:3]:
                        cand = RX_SO_LETRAS.sub("", normalizar_texto(pw[4]))
                        if len(cand) >= 3 and cand not in palavras_ignorar:
                            candidato_generico = cand.upper()
                            break

        m_txt = RX_EQUIPE_TXT.search(txt_pag_norm)
        if m_txt:
            return m_txt.group(1).upper()

    m_geral = RX_EQUIPES_CONHECIDAS.search("\n".join(textos_paginas))
    return m_geral.group(1).upper() if m_geral else candidato_generico


def _extrair_segmento_planilha_apontamento(dados_apontamento):
    lancamentos = []
    faixas_encontradas = []
    texto_geral_paginas = []

    for linhas, txt_pag_norm in dados_apontamento:
        texto_geral_paginas.append(txt_pag_norm)
        y_cabecalho = x_faixa_min = x_faixa_max = None

        for y_linha, words in linhas:
            txt_linha = normalizar_texto(" ".join(w[4] for w in words))
            if "km inicial" in txt_linha and "km final" in txt_linha:
                y_cabecalho = y_linha
                for idx_w, w in enumerate(words):
                    tok = normalizar_texto(w[4])
                    if tok == "faixa":
                        x_faixa_min = w[0] - 25
                    elif tok == "km" and idx_w + 1 < len(words):
                        if normalizar_texto(words[idx_w + 1][4]).startswith("inic"):
                            x_faixa_max = w[0] - 2
                break

        for y_linha, words in linhas:
            if y_cabecalho is not None and y_linha <= y_cabecalho + 2:
                continue

            txt_linha_raw = " ".join(w[4] for w in words)
            txt_linha_norm = normalizar_texto(txt_linha_raw)
            if any(ign in txt_linha_norm for ign in ("lote 1", "172+000", "315+030", "total")):
                continue

            kms = [f"{m.group(1)},{m.group(2)}" for m in RX_KM.finditer(txt_linha_raw)]
            if len(kms) >= 2:
                lancamentos.append((kms[0], kms[1]))
                if x_faixa_min is not None and x_faixa_max is not None:
                    toks_faixa = [
                        w[4].strip().upper()
                        for w in words
                        if x_faixa_min <= ((w[0] + w[2]) / 2) <= x_faixa_max
                    ]
                    if toks_faixa:
                        fx = " ".join(toks_faixa)
                        if fx == "AC":
                            fx = "ACOSTAMENTO"
                        if fx not in faixas_encontradas:
                            faixas_encontradas.append(fx)

    if not lancamentos:
        return ""

    texto_tudo = "\n".join(texto_geral_paginas)
    pista = next((f"P. {d.upper()}" for d, rx in RX_DIRECOES if rx.search(texto_tudo)), "")

    resultado = f"KM {lancamentos[0][0]} AO {lancamentos[-1][1]}"
    if pista:
        resultado += f" - {pista}"
    if faixas_encontradas:
        resultado += f", FAIXA: {' + '.join(faixas_encontradas)}"
    return resultado


def extrair_metadados_do_kit(paginas):
    dados = {
        "id_kit": "",
        "data": "",
        "segmento": "",
        "rodovia": "SP-280",
        "turno": "DIURNO",
        "equipe": "RODRIGO",
        "observacoes": "",
        "origem_id": "",
        "origem_data": "",
        "origem_segmento": "",
        "origem_rodovia": "",
        "origem_equipe": "",
    }

    prioridade = {2: 0, 10: 1, 7: 2, 1: 3}
    pags_ordenadas = sorted(paginas, key=lambda p: prioridade.get(p["ordem"], 9))

    textos_por_ordem = {2: [], 10: [], 7: [], 1: []}
    dados_apontamento = []
    vistos = set()
    docs_cache = {}

    try:
        for p in pags_ordenadas:
            ordem = p["ordem"]
            if (ordem == 1 and p.get("gerada_auto")) or ordem not in textos_por_ordem:
                continue
            chave = (p["caminho"], p["num_pagina"])
            if chave in vistos:
                continue
            vistos.add(chave)

            txt = p.get("texto_bruto")
            if ordem == 2 or txt is None:
                caminho = p["caminho"]
                try:
                    doc = docs_cache.get(caminho)
                    if doc is None:
                        doc = fitz.open(caminho)
                        docs_cache[caminho] = doc
                    pag = doc.load_page(p["num_pagina"])
                    if txt is None:
                        txt = pag.get_text("text") or ""
                    if ordem == 2:
                        dados_apontamento.append((_agrupar_palavras_por_linha(pag), normalizar_texto(txt)))
                except Exception:
                    txt = txt or ""

            if txt.strip():
                textos_por_ordem[ordem].append(txt)
    finally:
        for d in docs_cache.values():
            with suppress(Exception):
                d.close()

    rodovia_definida = False
    equipe_encontrada = False

    if dados_apontamento:
        seg_apont = _extrair_segmento_planilha_apontamento(dados_apontamento)
        if seg_apont:
            dados["segmento"] = seg_apont
            dados["origem_segmento"] = "Planilha de Apontamento"

        rod_setor = _extrair_rodovia_setor_apontamento(dados_apontamento)
        if rod_setor:
            dados["rodovia"] = rod_setor
            dados["origem_rodovia"] = "Setor (Planilha Apontamento)"
            rodovia_definida = True

        eq_apont = _extrair_equipe_apontamento(dados_apontamento)
        if eq_apont:
            dados["equipe"] = eq_apont
            dados["origem_equipe"] = "Equipe (Planilha Apontamento)"
            equipe_encontrada = True

    for ordem in (2, 10, 7, 1):
        if not textos_por_ordem[ordem]:
            continue
        txt_norm = normalizar_texto("\n".join(textos_por_ordem[ordem]))

        if not dados["id_kit"]:
            m_id = RX_ID_KIT.search(txt_norm)
            if m_id:
                dados["id_kit"] = m_id.group(1)
                dados["origem_id"] = "PDF"

        if not dados["data"]:
            for rx_dt in RX_DATAS_KIT:
                m_dt = rx_dt.search(txt_norm)
                if m_dt:
                    dados["data"] = m_dt.group(1)
                    dados["origem_data"] = "PDF"
                    break

        if not rodovia_definida:
            tem_255 = ("sp-255" in txt_norm or "sp 255" in txt_norm)
            tem_280 = ("sp-280" in txt_norm or "sp 280" in txt_norm)
            if tem_255 != tem_280:
                dados["rodovia"] = "SP-255" if tem_255 else "SP-280"
                rodovia_definida = True

        if "periodo" in txt_norm or "turno" in txt_norm:
            if "noturno" in txt_norm:
                dados["turno"] = "NOTURNO"
            elif "diurno" in txt_norm:
                dados["turno"] = "DIURNO"

        if not equipe_encontrada:
            for nome_eq, rx_eq in RX_EQUIPE_CAPA_FALLBACK:
                if rx_eq.search(txt_norm):
                    dados["equipe"] = nome_eq
                    dados["origem_equipe"] = "PDF"
                    equipe_encontrada = True
                    break

        if not dados["segmento"] and ordem == 10:
            m_seg = RX_SEGMENTO_VAZIOS.search(txt_norm)
            if m_seg:
                km1 = m_seg.group(1).replace("+", ",")
                km2 = m_seg.group(2).replace("+", ",")
                pista = "P. OESTE" if "oeste" in txt_norm else "P. LESTE"
                dados["segmento"] = f"KM {km1} AO {km2} - {pista}"
                dados["origem_segmento"] = "Relatório de Vazios"

    return dados


def calcular_status_ensaios_capa(paginas, padrao_ausente="NA", analise=None):
    """
    Calcula S / N / NA para a Capa Resumo considerando APENAS itens com conteúdo efetivo
    (itens que tenham somente página de capa NÃO são marcados como 'S').
    """
    analise = analise or analisar_status_itens_kit(paginas)

    def ok(ordem):
        return analise[ordem]["estado"] in ("ok", "aprovado")

    tem_cbuq = ok(7)
    tem_apont = ok(2) or ok(3)

    def st(condicao):
        return "S" if condicao else padrao_ausente

    return {
        "ensaios do ligante": st(ok(4)),
        "umidade ponderada": st(tem_cbuq),
        "equivalente de areia": st(ok(6)),
        "granulometria dos silos quentes / frios": st(ok(5)),
        "controle de temperatura da usina": st(ok(8)),
        "teor de ligante": st(tem_cbuq),
        "granulometria da mistura": st(tem_cbuq),
        "rice test": st(tem_cbuq),
        "parametros marshall": st(tem_cbuq),
        "taxa de pintura de ligacao": st(ok(11)),
        "mancha de areia": st(ok(12)),
        "pendulo britanico": st(ok(13)),
        "irregularidade pela regua": st(ok(14)),
        "controle de aplicacao": st(tem_apont),
        "boletim de medicao": st(tem_apont),
        "controle de vazios e espessuras": st(ok(10)),
    }

# === FIM DA PARTE 1 DE 4 — COLE A PARTE 2 LOGO ABAIXO ===
# === INÍCIO DA PARTE 2 DE 4 ===

# =============================================================================
# GERADOR NATIVO DE CAPA EM PDF
# =============================================================================

def _sanitizar_latin1(texto):
    return texto.translate(_MAPA_LATIN1).encode("latin-1", "replace").decode("latin-1") if texto else ""


def _inserir_texto_centralizado(page, x0, x1, y0, y1, texto, fontsize=9.5, fontname="hebo", color=(1, 1, 1)):
    txt = _sanitizar_latin1(texto)
    if not txt:
        return
    larg_txt = fitz.get_text_length(txt, fontname=fontname, fontsize=fontsize)
    x = x0 + max(0.0, (x1 - x0 - larg_txt) / 2.0)
    y_base = y0 + (y1 - y0) / 2.0 + (fontsize * 0.34)
    page.insert_text(fitz.Point(x, y_base), txt, fontsize=fontsize, fontname=fontname, color=color)


def _inserir_texto_quebrado(
    page, x0, y_topo, largura_max, texto, fontsize=9.2, fontname="helv",
    color=(0.08, 0.10, 0.14), espaco_linha=12.5, max_linhas=8
):
    txt = _sanitizar_latin1(texto)
    if not txt.strip():
        return

    linhas_finais = []
    for paragrafo in txt.splitlines():
        palavras = paragrafo.split()
        if not palavras:
            linhas_finais.append("")
            continue
        linha_atual = palavras[0]
        for pal in palavras[1:]:
            teste = f"{linha_atual} {pal}"
            if fitz.get_text_length(teste, fontname=fontname, fontsize=fontsize) <= largura_max:
                linha_atual = teste
            else:
                linhas_finais.append(linha_atual)
                linha_atual = pal
        linhas_finais.append(linha_atual)

    for idx_l, linha in enumerate(linhas_finais[:max_linhas]):
        if linha:
            page.insert_text(
                fitz.Point(x0, y_topo + fontsize + (idx_l * espaco_linha)),
                linha, fontsize=fontsize, fontname=fontname, color=color
            )


def _desenhar_checkbox_vetorial(page, x, y, tamanho=9.5, marcado=False):
    page.draw_rect(fitz.Rect(x, y, x + tamanho, y + tamanho), color=(0.15, 0.18, 0.22), fill=(1, 1, 1), width=0.9)
    if marcado:
        pad = 1.8
        cor_x = (0.08, 0.12, 0.28)
        page.draw_line(fitz.Point(x + pad, y + pad), fitz.Point(x + tamanho - pad, y + tamanho - pad), color=cor_x, width=1.25)
        page.draw_line(fitz.Point(x + tamanho - pad, y + pad), fitz.Point(x + pad, y + tamanho - pad), color=cor_x, width=1.25)


def _desenhar_opcao_com_checkbox(
    page, x_chk, y_row, texto, marcado, chk_sz=9.5, fsize=9.5,
    color=(0.08, 0.10, 0.14), x_min=None, espaco=5.0
):
    fname = "hebo" if marcado else "helv"
    txt = _sanitizar_latin1(texto)
    larg_txt = fitz.get_text_length(txt, fontname=fname, fontsize=fsize)
    if x_min is not None:
        while fsize > 6.5 and (x_chk - espaco - larg_txt) < x_min:
            fsize -= 0.4
            larg_txt = fitz.get_text_length(txt, fontname=fname, fontsize=fsize)
    page.insert_text(fitz.Point(x_chk - espaco - larg_txt, y_row + 13.5), txt, fontsize=fsize, fontname=fname, color=color)
    _desenhar_checkbox_vetorial(page, x_chk, y_row + 5.25, chk_sz, marcado=marcado)


def _desenhar_logo_neovia_padrao(page, x0, y0, x1, y1):
    cor_navy, cor_azul, cor_cinza = (0.07, 0.18, 0.42), (0.14, 0.44, 0.78), (0.34, 0.39, 0.46)
    ym = (y0 + y1) / 2.0
    ix, iy = x0 + 11, ym - 13.5

    page.draw_rect(fitz.Rect(ix, iy, ix + 27, iy + 27), color=cor_navy, fill=cor_navy, width=0.5)
    page.draw_rect(fitz.Rect(ix + 5, iy + 5, ix + 9, iy + 22), color=(1, 1, 1), fill=(1, 1, 1), width=0)
    page.draw_rect(fitz.Rect(ix + 18, iy + 5, ix + 22, iy + 22), color=(1, 1, 1), fill=(1, 1, 1), width=0)
    page.draw_polyline(
        [fitz.Point(ix + 5, iy + 5), fitz.Point(ix + 9.5, iy + 5), fitz.Point(ix + 22, iy + 22),
         fitz.Point(ix + 17.5, iy + 22), fitz.Point(ix + 5, iy + 5)],
        color=cor_azul, fill=(1, 1, 1), width=0.4,
    )
    page.draw_rect(fitz.Rect(ix, iy + 24.5, ix + 27, iy + 27), color=cor_azul, fill=cor_azul, width=0)
    page.insert_text(fitz.Point(ix + 33, ym + 1.5), "NEOVIA", fontsize=14.5, fontname="hebo", color=cor_navy)
    page.insert_text(fitz.Point(ix + 33.5, ym + 11.5), "ENGENHARIA", fontsize=7.2, fontname="hebo", color=cor_cinza)


def _desenhar_logo_motiva_padrao(page, x0, y0, x1, y1):
    cor_roxo, cor_acento, cor_cinza = (0.26, 0.14, 0.68), (0.45, 0.25, 0.88), (0.34, 0.39, 0.46)
    ym = (y0 + y1) / 2.0
    larg_txt = fitz.get_text_length("motiva", fontname="hebo", fontsize=16.5)
    sx = x0 + max(6.0, ((x1 - x0) - (27 + larg_txt)) / 2.0)

    my_top, my_bot = ym - 10.5, ym + 4.5
    page.draw_polyline(
        [fitz.Point(sx, my_bot), fitz.Point(sx + 3.5, my_top), fitz.Point(sx + 10.5, ym - 1.5),
         fitz.Point(sx + 17.5, my_top), fitz.Point(sx + 21, my_bot)],
        color=cor_roxo, width=2.8, lineCap=1, lineJoin=1,
    )
    page.draw_circle(fitz.Point(sx + 10.5, my_top - 1.5), 1.8, color=cor_acento, fill=cor_acento)
    page.insert_text(fitz.Point(sx + 26, ym + 2.5), "motiva", fontsize=16.5, fontname="hebo", color=cor_roxo)
    _inserir_texto_centralizado(page, x0, x1, ym + 6, y1 - 3, "SPVIAS", fontsize=7.2, fontname="hebo", color=cor_cinza)


def _inserir_logo_ou_padrao(page, caminho_logo, x0, y0, x1, y1, fn_padrao):
    if caminho_logo and os.path.isfile(caminho_logo):
        try:
            page.insert_image(fitz.Rect(x0 + 6, y0 + 5, x1 - 6, y1 - 5), filename=caminho_logo, keep_proportion=True)
            return
        except Exception:
            pass
    fn_padrao(page, x0, y0, x1, y1)


def criar_documento_capa_pdf(dados, status_ensaios):
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)

    cor_borda = (0.55, 0.60, 0.68)
    cor_borda_forte = (0.20, 0.24, 0.34)
    cor_texto = (0.08, 0.10, 0.14)
    cor_linha_leve = (0.86, 0.88, 0.92)
    cor_azul_topo = (0.24, 0.25, 0.82)
    cor_azul_secao = (0.34, 0.36, 0.88)
    cor_zebra = (0.97, 0.98, 1.00)
    cor_branco = (1, 1, 1)

    m_esq, m_dir = 34, 561
    y_topo, h_cab = 24, 54
    page.draw_rect(fitz.Rect(m_esq, y_topo, m_dir, y_topo + h_cab), color=cor_borda_forte, fill=cor_branco, width=1.1)

    x_div1, x_div2 = m_esq + 138, m_dir - 138
    page.draw_line(fitz.Point(x_div1, y_topo), fitz.Point(x_div1, y_topo + h_cab), color=cor_borda, width=0.6)
    page.draw_line(fitz.Point(x_div2, y_topo), fitz.Point(x_div2, y_topo + h_cab), color=cor_borda, width=0.6)

    _inserir_logo_ou_padrao(page, dados.get("logo_esq", ""), m_esq, y_topo, x_div1, y_topo + h_cab, _desenhar_logo_neovia_padrao)
    _inserir_texto_centralizado(page, x_div1, x_div2, y_topo, y_topo + h_cab, "RELATÓRIO DE ENSAIOS", fontsize=15.0, fontname="hebo", color=cor_texto)
    _inserir_logo_ou_padrao(page, dados.get("logo_dir", ""), x_div2, y_topo, m_dir, y_topo + h_cab, _desenhar_logo_motiva_padrao)

    y, h_meta = y_topo + h_cab + 8, 140
    page.draw_rect(fitz.Rect(m_esq, y, m_dir, y + h_meta), color=cor_borda_forte, fill=cor_branco, width=0.9)

    id_kit = _sanitizar_latin1(dados.get("id_kit", "").strip())
    data_dia = _sanitizar_latin1(dados.get("data", "").strip())
    segmento = _sanitizar_latin1(dados.get("segmento", "").strip())
    rodovia = (dados.get("rodovia") or "SP-280").strip().upper()
    turno = (dados.get("turno") or "DIURNO").strip().upper()
    equipe = _sanitizar_latin1((dados.get("equipe") or "RODRIGO").strip().upper())

    page.insert_text(fitz.Point(m_esq + 10, y + 13.5), "ID KIT NEOVIA:", fontsize=9.8, fontname="hebo", color=cor_texto)
    page.insert_text(fitz.Point(m_esq + 102, y + 13.5), id_kit or "____", fontsize=10.5, fontname="hebo", color=cor_azul_topo)
    page.draw_line(fitz.Point(m_esq, y + 20), fitz.Point(m_dir, y + 20), color=cor_linha_leve, width=0.5)

    page.insert_text(fitz.Point(m_esq + 10, y + 33.5), _sanitizar_latin1("PRODUÇÃO DO DIA:"), fontsize=9.8, fontname="hebo", color=cor_texto)
    page.insert_text(fitz.Point(m_esq + 122, y + 33.5), data_dia or "__/__/____", fontsize=9.8, fontname="hebo", color=cor_texto)
    page.draw_line(fitz.Point(m_esq, y + 40), fitz.Point(m_dir, y + 40), color=cor_linha_leve, width=0.5)

    page.insert_text(fitz.Point(m_esq + 10, y + 52.5), "SEGMENTO ATUADO:", fontsize=9.5, fontname="hebo", color=cor_texto)
    _inserir_texto_quebrado(page, m_esq + 10, y + 56.5, (m_dir - m_esq) - 20, segmento or "-", fontsize=9.2, fontname="helv", color=cor_texto, espaco_linha=11.0, max_linhas=2)
    page.draw_line(fitz.Point(m_esq, y + 80), fitz.Point(m_dir, y + 80), color=cor_linha_leve, width=0.5)

    x_chk1, x_chk2, x_chk3, x_chk4 = m_esq + 124, m_esq + 220, m_esq + 324, m_dir - 22
    chk_sz = 9.5

    y_row = y + 80
    page.insert_text(fitz.Point(m_esq + 10, y_row + 13.5), "RODOVIA:", fontsize=9.5, fontname="hebo", color=cor_texto)
    _desenhar_opcao_com_checkbox(page, x_chk1, y_row, "SP-280", rodovia == "SP-280", chk_sz, color=cor_texto, x_min=m_esq + 68)
    _desenhar_opcao_com_checkbox(page, x_chk2, y_row, "SP-255", rodovia == "SP-255", chk_sz, color=cor_texto, x_min=x_chk1 + chk_sz + 14)
    page.draw_line(fitz.Point(m_esq, y_row + 20), fitz.Point(m_dir, y_row + 20), color=cor_linha_leve, width=0.5)

    y_row = y + 100
    page.insert_text(fitz.Point(m_esq + 10, y_row + 13.5), "TURNO:", fontsize=9.5, fontname="hebo", color=cor_texto)
    _desenhar_opcao_com_checkbox(page, x_chk1, y_row, "DIURNO", turno == "DIURNO", chk_sz, color=cor_texto, x_min=m_esq + 68)
    _desenhar_opcao_com_checkbox(page, x_chk2, y_row, "NOTURNO", turno == "NOTURNO", chk_sz, color=cor_texto, x_min=x_chk1 + chk_sz + 14)
    page.draw_line(fitz.Point(m_esq, y_row + 20), fitz.Point(m_dir, y_row + 20), color=cor_linha_leve, width=0.5)

    y_row = y + 120
    page.insert_text(fitz.Point(m_esq + 10, y_row + 13.5), "EQUIPE:", fontsize=9.5, fontname="hebo", color=cor_texto)
    opcoes_eq = list(EQUIPES_PADRAO)
    if equipe and equipe not in opcoes_eq:
        opcoes_eq.append(equipe)

    slots_eq = (
        (x_chk1, m_esq + 68),
        (x_chk2, x_chk1 + chk_sz + 14),
        (x_chk3, x_chk2 + chk_sz + 14),
        (x_chk4, x_chk3 + chk_sz + 14),
    )
    for nome_eq, (sx_chk, sx_min) in zip(opcoes_eq, slots_eq):
        _desenhar_opcao_com_checkbox(page, sx_chk, y_row, nome_eq, nome_eq == equipe, chk_sz, 9.5, cor_texto, sx_min)

    with suppress(Exception):
        page.insert_text(
            fitz.Point(m_esq + 2, y + h_meta - 2),
            f"RODOVIA: {rodovia} [X] | TURNO: {turno} [X] | EQUIPE: {equipe} [X]",
            fontsize=4, fontname="helv", render_mode=3,
        )

    y = y + h_meta + 8
    larg_col_chk = 38.0
    x_s, x_n, x_na = m_dir - (larg_col_chk * 3), m_dir - (larg_col_chk * 2), m_dir - larg_col_chk
    chk_x_s = x_s + (larg_col_chk - chk_sz) / 2.0
    chk_x_n = x_n + (larg_col_chk - chk_sz) / 2.0
    chk_x_na = x_na + (larg_col_chk - chk_sz) / 2.0

    h_tit = 24
    page.draw_rect(fitz.Rect(m_esq, y, m_dir, y + h_tit), color=cor_borda_forte, fill=cor_azul_topo, width=0.9)
    _inserir_texto_centralizado(page, m_esq, x_s, y, y + h_tit, "ENSAIOS APRESENTADOS", 11.0, "hebo", cor_branco)
    for col_x0, col_x1, rotulo in ((x_s, x_n, "S"), (x_n, x_na, "N"), (x_na, m_dir, "NA")):
        page.draw_line(fitz.Point(col_x0, y), fitz.Point(col_x0, y + h_tit), color=cor_branco, width=0.6)
        _inserir_texto_centralizado(page, col_x0, col_x1, y, y + h_tit, rotulo, 10.0, "hebo", cor_branco)
    y += h_tit

    h_secao, h_linha = 19.5, 19.0
    for titulo_secao, itens_secao in SECOES_CAPA:
        page.draw_rect(fitz.Rect(m_esq, y, m_dir, y + h_secao), color=cor_borda_forte, fill=cor_azul_secao, width=0.7)
        _inserir_texto_centralizado(page, m_esq, m_dir, y, y + h_secao, titulo_secao, 9.5, "hebo", cor_branco)
        y += h_secao

        for idx_i, (chave, rotulo_item) in enumerate(itens_secao):
            fundo = cor_zebra if idx_i % 2 == 1 else cor_branco
            page.draw_rect(fitz.Rect(m_esq, y, m_dir, y + h_linha), color=cor_borda, fill=fundo, width=0.5)
            for col_x in (x_s, x_n, x_na):
                page.draw_line(fitz.Point(col_x, y), fitz.Point(col_x, y + h_linha), color=cor_borda, width=0.5)

            page.insert_text(fitz.Point(m_esq + 10, y + 12.8), _sanitizar_latin1(rotulo_item), fontsize=9.2, fontname="helv", color=cor_texto)

            st_val = (status_ensaios.get(chave) or "NA").upper()
            y_chk = y + (h_linha - chk_sz) / 2.0
            _desenhar_checkbox_vetorial(page, chk_x_s, y_chk, chk_sz, st_val == "S")
            _desenhar_checkbox_vetorial(page, chk_x_n, y_chk, chk_sz, st_val == "N")
            _desenhar_checkbox_vetorial(page, chk_x_na, y_chk, chk_sz, st_val == "NA")
            y += h_linha

    page.draw_rect(fitz.Rect(m_esq, y, m_dir, y + h_secao), color=cor_borda_forte, fill=cor_azul_secao, width=0.7)
    _inserir_texto_centralizado(page, m_esq, m_dir, y, y + h_secao, "OBSERVAÇÕES", 9.5, "hebo", cor_branco)
    y += h_secao

    h_obs = 104
    page.draw_rect(fitz.Rect(m_esq, y, m_dir, y + h_obs), color=cor_borda_forte, fill=cor_branco, width=0.8)
    obs_txt = (dados.get("observacoes") or "").strip()
    if obs_txt:
        _inserir_texto_quebrado(page, m_esq + 10, y + 9, (m_dir - m_esq) - 20, obs_txt, 9.5, "helv", cor_texto, 13.5, 7)
    y += h_obs + 12

    txt_rodape = _sanitizar_latin1("FRESAGEM E RECOMPOSIÇÃO DE PAVIMENTO")
    larg_rod = fitz.get_text_length(txt_rodape, fontname="hebo", fontsize=10.0)
    page.insert_text(fitz.Point(m_dir - larg_rod, y + 12), txt_rodape, fontsize=10.0, fontname="hebo", color=cor_texto)
    return doc


# =============================================================================
# MONTAGEM E COMPACTAÇÃO UNIFICADA DE PDF (INDIVIDUAL E LOTE)
# =============================================================================

def _otimizar_imagens_fallback_pillow(doc_final, dpi_alvo, qualidade):
    """Fallback de recomprimir imagens via Pillow para versões antigas do PyMuPDF."""
    if Image is None:
        return
    import io

    lado_max_px = max(900, int(round(dpi_alvo * 11.7)))
    xrefs_vistos = set()

    for page in doc_final:
        if not hasattr(page, "replace_image"):
            return
        for img_info in page.get_images(full=True):
            xref, smask = img_info[0], img_info[1]
            if xref in xrefs_vistos or smask:
                continue
            xrefs_vistos.add(xref)
            try:
                base = doc_final.extract_image(xref)
                if not base or not base.get("image") or base.get("bpc", 8) == 1:
                    continue
                bytes_orig = base["image"]
                with Image.open(io.BytesIO(bytes_orig)) as im:
                    if im.mode not in ("RGB", "L"):
                        im = im.convert("RGB")
                    if max(im.size) > lado_max_px:
                        im.thumbnail((lado_max_px, lado_max_px), _RESAMPLE_LANCZOS)
                    buf = io.BytesIO()
                    im.save(buf, format="JPEG", quality=qualidade, optimize=True)
                    bytes_novos = buf.getvalue()
                if len(bytes_novos) < len(bytes_orig) * 0.92:
                    page.replace_image(xref, stream=bytes_novos)
            except Exception:
                continue


def salvar_pdf_compactado(doc_final, arquivo_saida, nivel_compactacao, callback_progresso=None):
    params = NIVEIS_COMPACTACAO.get(nivel_compactacao)
    if params:
        dpi_lim, dpi_alvo, qualidade = params
        if callback_progresso:
            callback_progresso(80.0, 88.0, f"Compactando imagens ({nivel_compactacao})...")
        if hasattr(doc_final, "rewrite_images"):
            with suppress(Exception):
                doc_final.rewrite_images(
                    dpi_threshold=dpi_lim,
                    dpi_target=dpi_alvo,
                    quality=qualidade,
                    lossy=True,
                    lossless=True,
                    bitonal=False,
                    color=True,
                    gray=True,
                    set_to_gray=False,
                )
        else:
            _otimizar_imagens_fallback_pillow(doc_final, dpi_alvo, qualidade)

        if callback_progresso:
            callback_progresso(88.0, 92.0, "Otimizando fontes e estrutura do PDF...")
        if hasattr(doc_final, "subset_fonts"):
            with suppress(Exception):
                doc_final.subset_fonts()
        if hasattr(doc_final, "scrub"):
            with suppress(Exception):
                doc_final.scrub(
                    attached_files=False,
                    clean_pages=False,
                    embedded_files=False,
                    hidden_text=False,
                    javascript=True,
                    metadata=True,
                    redactions=False,
                    reset_fields=False,
                    reset_responses=False,
                    thumbnails=True,
                    xml_metadata=True,
                )

    if callback_progresso:
        callback_progresso(92.0, 98.0, "Gravando arquivo PDF final...")

    try:
        doc_final.save(
            arquivo_saida,
            garbage=4,
            deflate=True,
            deflate_images=True,
            deflate_fonts=True,
            clean=True,
            use_objstms=True,
        )
    except TypeError:
        try:
            doc_final.save(
                arquivo_saida,
                garbage=4,
                deflate=True,
                deflate_images=True,
                deflate_fonts=True,
                clean=True,
            )
        except TypeError:
            doc_final.save(arquivo_saida, garbage=4, deflate=True)

    return os.path.getsize(arquivo_saida) / (1024 * 1024)


def montar_e_salvar_pdf_kit(
    itens_salvar,
    arquivo_saida,
    padronizar_a4=True,
    nivel_comp=COMPACTACAO_PADRAO,
    callback_progresso=None,
    pct_inicio=0.0,
    pct_fim=100.0,
    prefixo_msg="",
):
    faixa = max(0.1, pct_fim - pct_inicio)

    def _reportar(pct_local, pct_alvo_local, msg):
        if callback_progresso:
            p_base = pct_inicio + (pct_local / 100.0) * faixa
            p_alvo = pct_inicio + (pct_alvo_local / 100.0) * faixa
            callback_progresso(p_base, p_alvo, f"{prefixo_msg}{msg}")

    cache_docs = {}
    doc_final = None
    try:
        doc_final = fitz.open()
        toc, ultima_ordem = [], None
        total_pags = max(1, len(itens_salvar))
        rect_a4_p = fitz.paper_rect("a4")
        rect_a4_l = fitz.paper_rect("a4-l")

        for idx_pag, (caminho, num_pag, rot, ordem, criterio) in enumerate(itens_salvar, start=1):
            doc_orig = cache_docs.get(caminho)
            if doc_orig is None:
                doc_orig = fitz.open(caminho)
                cache_docs[caminho] = doc_orig

            grupo_toc = obter_grupo_visual_ordem(ordem)
            if grupo_toc != ultima_ordem:
                if ordem == 99:
                    titulo_toc = "Não identificado"
                elif grupo_toc == GRUPO_EXTRACAO_VAZIOS:
                    titulo_toc = TITULO_GRUPO_EXTRACAO_VAZIOS
                else:
                    titulo_toc = f"{ordem:02d} - {MAPA_TITULOS_CRITERIO.get(ordem, criterio)}"
                toc.append([1, titulo_toc, idx_pag])
                ultima_ordem = grupo_toc

            if padronizar_a4:
                pag_orig = doc_orig.load_page(num_pag)
                rect_a4 = rect_a4_l if pag_orig.rect.width > pag_orig.rect.height else rect_a4_p
                nova_pag = doc_final.new_page(width=rect_a4.width, height=rect_a4.height)
                nova_pag.show_pdf_page(rect_a4, doc_orig, num_pag, rotate=0, keep_proportion=True)
                if rot:
                    nova_pag.set_rotation(rot)
            else:
                doc_final.insert_pdf(doc_orig, from_page=num_pag, to_page=num_pag)
                if rot:
                    nova_pag = doc_final[-1]
                    nova_pag.set_rotation((nova_pag.rotation + rot) % 360)

            pct_l = (idx_pag / total_pags) * 75.0
            _reportar(pct_l, pct_l, f"Montando página {idx_pag} de {total_pags}...")

        if toc:
            _reportar(78.0, 79.0, "Gerando sumário (índice) do PDF...")
            doc_final.set_toc(toc)

        os.makedirs(os.path.dirname(os.path.abspath(arquivo_saida)), exist_ok=True)
        return salvar_pdf_compactado(
            doc_final,
            arquivo_saida,
            nivel_comp,
            callback_progresso=lambda b, a, m: _reportar(b, a, m),
        )
    finally:
        if doc_final is not None:
            with suppress(Exception):
                doc_final.close()
        for d in cache_docs.values():
            with suppress(Exception):
                d.close()


def chave_ordenacao_kit_mensal(caminho):
    nome = os.path.basename(caminho)
    m_data = RX_DATA_GENERICA.search(nome)
    m_kit = RX_KIT_ARQUIVO.search(nome)

    if m_data:
        dia, mes, ano = int(m_data.group(1)), int(m_data.group(2)), int(m_data.group(3))
        if ano < 100:
            ano += 2000
        return (0, ano, mes, dia, int(m_kit.group(1)) if m_kit else 999999, nome.lower())

    if m_kit:
        return (1, 0, 0, 0, int(m_kit.group(1)), nome.lower())

    return (2, 0, 0, 0, 999999, nome.lower())


# =============================================================================
# EXPORTAÇÃO DO LEVANTAMENTO DE PENDÊNCIAS EM PDF (A4 PAISAGEM)
# =============================================================================

def _quebrar_linhas_texto_pdf(texto, largura_max, fontsize=8.6, fontname="helv"):
    """Quebra texto em múltiplas linhas respeitando a largura útil da célula."""
    txt = _sanitizar_latin1(texto)
    if not txt.strip():
        return [""]

    linhas = []
    for paragrafo in txt.splitlines():
        palavras = paragrafo.split()
        if not palavras:
            linhas.append("")
            continue
        linha_atual = ""
        for pal in palavras:
            teste = f"{linha_atual} {pal}".strip()
            if fitz.get_text_length(teste, fontname=fontname, fontsize=fontsize) <= largura_max:
                linha_atual = teste
            else:
                if linha_atual:
                    linhas.append(linha_atual)
                    linha_atual = ""
                if fitz.get_text_length(pal, fontname=fontname, fontsize=fontsize) <= largura_max:
                    linha_atual = pal
                else:
                    pedaco = ""
                    for ch in pal:
                        if fitz.get_text_length(pedaco + ch, fontname=fontname, fontsize=fontsize) <= largura_max:
                            pedaco += ch
                        else:
                            if pedaco:
                                linhas.append(pedaco)
                            pedaco = ch
                    linha_atual = pedaco
        if linha_atual:
            linhas.append(linha_atual)
    return linhas or [""]


def _resolver_atraso_registro(reg, data_ref=None):
    """Retorna (em_atraso: bool, dias_atraso: int | None) para um registro de pendência."""
    st_txt = str(reg.get("status", "Pendente")).strip() or "Pendente"
    dias = reg.get("dias_atraso")
    if dias is None:
        dt_obj = reg.get("data_obj") or parsear_data_kit(reg.get("data_str"))
        if dt_obj is not None:
            dias = ((data_ref or date.today()) - dt_obj).days

    if "em_atraso" in reg:
        em_atraso = bool(reg.get("em_atraso"))
    else:
        em_atraso = (st_txt != "Concluído") and (dias is not None) and (dias > DIAS_ATRASO_KIT)

    return em_atraso, dias


def kit_em_carencia_pendencia(reg, data_ref=None, limite_dias=DIAS_CARENCIA_PENDENCIA):
    """Retorna True se o kit tiver 3 dias ou menos (não deve entrar no PDF de pendências)."""
    _, dias = _resolver_atraso_registro(reg, data_ref=data_ref)
    return dias is not None and dias <= limite_dias


def gerar_relatorio_pendencias_pdf(registros, arquivo_saida):
    """
    Gera o PDF de levantamento de pendências em A4 Paisagem com:
      - Faixa vermelha 'KIT ENSAIO PENDENTES - LEVANTAMENTO' + data de geração
      - Barra de resumo (Total, Atrasados >7d, Pendentes, Em Andamento, Concluídos)
      - Tabela com quebra automática de linha, destaque amarelo nas pendências,
        destaque vermelho para kits não salvos com mais de 7 dias de atraso,
        status colorido e paginação automática com cabeçalho repetido
    """
    doc = fitz.open()
    larg_pag, alt_pag = 842.0, 595.0
    m_esq, m_dir = 28.0, 814.0
    y_max = 558.0

    colunas = (
        (m_esq, 90.0, "Kit", "center"),
        (90.0, 186.0, "Data Execução", "center"),
        (186.0, 310.0, "Encarregado", "center"),
        (310.0, 718.0, "Pendência (Documentos Faltantes)", "left"),
        (718.0, m_dir, "Status", "center"),
    )

    cor_titulo_bg = (0.725, 0.110, 0.110)
    cor_kpi_bg = (0.945, 0.961, 0.976)
    cor_cab_bg = (0.118, 0.161, 0.231)
    cor_zebra = (0.973, 0.980, 0.988)
    cor_branco = (1.0, 1.0, 1.0)
    cor_pend_bg = (1.0, 0.902, 0.600)
    cor_ok_suave = (0.925, 0.992, 0.961)
    cor_atraso_linha = (0.996, 0.925, 0.925)
    cor_atraso_faixa = (0.780, 0.110, 0.110)
    cor_atraso_texto = (0.650, 0.080, 0.080)
    cor_atraso_st_bg = (0.992, 0.780, 0.780)
    cor_atraso_st_fg = (0.550, 0.060, 0.060)
    cor_borda = (0.796, 0.835, 0.882)
    cor_borda_escura = (0.059, 0.090, 0.165)
    cor_texto = (0.118, 0.161, 0.231)
    cor_muted = (0.392, 0.455, 0.545)

    cores_status = {
        "Pendente": ((0.996, 0.886, 0.886), (0.600, 0.106, 0.106)),
        "Em Andamento": ((0.996, 0.953, 0.780), (0.573, 0.251, 0.055)),
        "Concluído": ((0.863, 0.988, 0.906), (0.086, 0.396, 0.204)),
    }

    hoje = date.today()
    registros_info = []
    for reg in registros:
        em_at, dias = _resolver_atraso_registro(reg, data_ref=hoje)
        if dias is not None and dias <= DIAS_CARENCIA_PENDENCIA:
            continue
        registros_info.append((reg, em_at, dias))

    total_kits = len(registros_info)
    qtd_atraso = sum(1 for _, em_at, _ in registros_info if em_at)
    qtd_pend = sum(1 for r, _, _ in registros_info if r.get("status") == "Pendente")
    qtd_and = sum(1 for r, _, _ in registros_info if r.get("status") == "Em Andamento")
    qtd_ok = sum(1 for r, _, _ in registros_info if r.get("status") == "Concluído")
    data_hoje = hoje.strftime("%d/%m/%Y")

    def _desenhar_cabecalho_tabela(page, y_ini):
        h_cab = 24.0
        for x0, x1, titulo, alinhamento in colunas:
            page.draw_rect(
                fitz.Rect(x0, y_ini, x1, y_ini + h_cab),
                color=cor_borda_escura,
                fill=cor_cab_bg,
                width=0.7,
            )
            if alinhamento == "left":
                page.insert_text(
                    fitz.Point(x0 + 7, y_ini + 15.2),
                    _sanitizar_latin1(titulo),
                    fontsize=9.2,
                    fontname="hebo",
                    color=cor_branco,
                )
            else:
                _inserir_texto_centralizado(
                    page, x0, x1, y_ini, y_ini + h_cab,
                    titulo, fontsize=9.2, fontname="hebo", color=cor_branco,
                )
        return y_ini + h_cab

    def _nova_pagina(primeira=False):
        page = doc.new_page(width=larg_pag, height=alt_pag)
        y = 24.0
        if primeira:
            h_tit = 34.0
            page.draw_rect(
                fitz.Rect(m_esq, y, m_dir, y + h_tit),
                color=(0.498, 0.114, 0.114),
                fill=cor_titulo_bg,
                width=0.9,
            )
            _inserir_texto_centralizado(
                page, m_esq, m_dir, y, y + h_tit,
                "KIT ENSAIO PENDENTES - LEVANTAMENTO",
                fontsize=14.5, fontname="hebo", color=cor_branco,
            )
            txt_dt = _sanitizar_latin1(f"Gerado em {data_hoje}")
            w_dt = fitz.get_text_length(txt_dt, fontname="helv", fontsize=8.0)
            page.insert_text(
                fitz.Point(m_dir - w_dt - 10, y + 20.5),
                txt_dt, fontsize=8.0, fontname="helv", color=(0.98, 0.88, 0.88),
            )
            y += h_tit + 5.0

            h_kpi = 22.0
            page.draw_rect(
                fitz.Rect(m_esq, y, m_dir, y + h_kpi),
                color=cor_borda,
                fill=cor_kpi_bg,
                width=0.6,
            )
            itens_kpi = (
                (f"Total: {total_kits} kit(s)", cor_texto),
                (f"Atrasados (>{DIAS_ATRASO_KIT}d): {qtd_atraso}", cor_atraso_texto if qtd_atraso else cor_muted),
                (f"Pendentes: {qtd_pend}", (0.725, 0.110, 0.110)),
                (f"Em Andamento: {qtd_and}", (0.573, 0.251, 0.055)),
                (f"Concluídos: {qtd_ok}", (0.086, 0.396, 0.204)),
            )
            larg_kpi = (m_dir - m_esq) / len(itens_kpi)
            for i_k, (txt_k, cor_k) in enumerate(itens_kpi):
                kx0 = m_esq + i_k * larg_kpi
                kx1 = kx0 + larg_kpi
                if i_k > 0:
                    page.draw_line(
                        fitz.Point(kx0, y + 4), fitz.Point(kx0, y + h_kpi - 4),
                        color=cor_borda, width=0.5,
                    )
                _inserir_texto_centralizado(
                    page, kx0, kx1, y, y + h_kpi,
                    txt_k, fontsize=9.0, fontname="hebo", color=cor_k,
                )
            y += h_kpi + 7.0
        else:
            h_tit = 24.0
            page.draw_rect(
                fitz.Rect(m_esq, y, m_dir, y + h_tit),
                color=(0.498, 0.114, 0.114),
                fill=cor_titulo_bg,
                width=0.8,
            )
            _inserir_texto_centralizado(
                page, m_esq, m_dir, y, y + h_tit,
                "KIT ENSAIO PENDENTES - LEVANTAMENTO (CONTINUAÇÃO)",
                fontsize=11.0, fontname="hebo", color=cor_branco,
            )
            y += h_tit + 6.0

        y = _desenhar_cabecalho_tabela(page, y)
        return page, y

    page, y = _nova_pagina(primeira=True)
    fsize = 8.6
    espaco_linha = 11.8
    larg_pend_util = (colunas[3][1] - colunas[3][0]) - 14.0
    larg_enc_util = (colunas[2][1] - colunas[2][0]) - 10.0

    for idx_r, (reg, em_atraso, dias_atraso) in enumerate(registros_info):
        kit_txt = str(reg.get("kit", "")).strip() or "-"
        data_txt = (
            reg["data_obj"].strftime("%d/%m/%Y")
            if reg.get("data_obj") is not None
            else (str(reg.get("data_str", "")).strip() or "-")
        )
        enc_txt = str(reg.get("encarregado", "")).strip() or "-"
        pend_txt = str(reg.get("pendencias", "")).strip() or "-"
        st_txt = str(reg.get("status", "Pendente")).strip() or "Pendente"
        tem_pend = bool(reg.get("tem_pendencia", True))

        linhas_pend = _quebrar_linhas_texto_pdf(pend_txt, larg_pend_util, fontsize=fsize, fontname="helv")
        linhas_enc = _quebrar_linhas_texto_pdf(enc_txt, larg_enc_util, fontsize=fsize, fontname="helv")
        qtd_linhas = max(len(linhas_pend), len(linhas_enc), 2 if em_atraso else 1)
        min_row_h = 28.0 if em_atraso else 21.0
        row_h = max(min_row_h, (qtd_linhas * espaco_linha) + 8.0)

        if y + row_h > y_max:
            page, y = _nova_pagina(primeira=False)

        fundo_linha = cor_atraso_linha if em_atraso else (cor_zebra if idx_r % 2 == 1 else cor_branco)
        if tem_pend:
            fundo_pend = cor_pend_bg
        elif em_atraso:
            fundo_pend = cor_atraso_linha
        else:
            fundo_pend = cor_ok_suave

        if em_atraso:
            fundo_st, cor_st = cor_atraso_st_bg, cor_atraso_st_fg
        else:
            fundo_st, cor_st = cores_status.get(st_txt, (fundo_linha, cor_texto))

        fundos = (fundo_linha, fundo_linha, fundo_linha, fundo_pend, fundo_st)
        for (x0, x1, _, _), bg_c in zip(colunas, fundos):
            page.draw_rect(
                fitz.Rect(x0, y, x1, y + row_h),
                color=cor_borda,
                fill=bg_c,
                width=0.5,
            )

        if em_atraso:
            # Barra lateral vermelha de alerta na borda esquerda da linha
            page.draw_rect(
                fitz.Rect(colunas[0][0], y, colunas[0][0] + 4.0, y + row_h),
                color=cor_atraso_faixa,
                fill=cor_atraso_faixa,
                width=0.0,
            )

        _inserir_texto_centralizado(
            page,
            colunas[0][0] + (3.0 if em_atraso else 0.0),
            colunas[0][1],
            y,
            y + row_h,
            kit_txt,
            fontsize=9.0,
            fontname="hebo",
            color=cor_atraso_texto if em_atraso else cor_texto,
        )

        if em_atraso and dias_atraso is not None:
            meio_y = y + (row_h / 2.0)
            _inserir_texto_centralizado(
                page, colunas[1][0], colunas[1][1], y + 1.0, meio_y + 1.0,
                data_txt, fontsize=8.4, fontname="hebo", color=cor_atraso_texto,
            )
            _inserir_texto_centralizado(
                page, colunas[1][0], colunas[1][1], meio_y - 1.0, y + row_h - 1.0,
                f"({dias_atraso}d atraso)", fontsize=7.4, fontname="hebo", color=cor_atraso_st_fg,
            )
        else:
            _inserir_texto_centralizado(
                page, colunas[1][0], colunas[1][1], y, y + row_h,
                data_txt, fontsize=fsize, fontname="helv", color=cor_texto,
            )

        bloco_enc_h = len(linhas_enc) * espaco_linha
        y_enc = y + (row_h - bloco_enc_h) / 2.0 + (fsize * 0.85)
        for i_e, l_e in enumerate(linhas_enc):
            w_e = fitz.get_text_length(l_e, fontname="helv", fontsize=fsize)
            x_e = colunas[2][0] + max(4.0, (colunas[2][1] - colunas[2][0] - w_e) / 2.0)
            page.insert_text(
                fitz.Point(x_e, y_enc + i_e * espaco_linha),
                l_e, fontsize=fsize, fontname="helv", color=cor_texto,
            )

        bloco_pend_h = len(linhas_pend) * espaco_linha
        y_pend = y + (row_h - bloco_pend_h) / 2.0 + (fsize * 0.85)
        for i_p, l_p in enumerate(linhas_pend):
            page.insert_text(
                fitz.Point(colunas[3][0] + 7.0, y_pend + i_p * espaco_linha),
                l_p, fontsize=fsize, fontname="helv", color=cor_texto,
            )

        if em_atraso:
            meio_y = y + (row_h / 2.0)
            _inserir_texto_centralizado(
                page, colunas[4][0], colunas[4][1], y + 1.0, meio_y + 1.0,
                "ATRASADO", fontsize=8.3, fontname="hebo", color=cor_st,
            )
            _inserir_texto_centralizado(
                page, colunas[4][0], colunas[4][1], meio_y - 1.0, y + row_h - 1.0,
                st_txt, fontsize=7.4, fontname="helv", color=cor_st,
            )
        else:
            _inserir_texto_centralizado(
                page, colunas[4][0], colunas[4][1], y, y + row_h,
                st_txt, fontsize=8.5, fontname="hebo", color=cor_st,
            )

        y += row_h

    total_pags = len(doc)
    for num_p, pag in enumerate(doc, start=1):
        pag.draw_line(fitz.Point(m_esq, 566.0), fitz.Point(m_dir, 566.0), color=cor_borda, width=0.5)
        pag.insert_text(
            fitz.Point(m_esq, 578.0),
            _sanitizar_latin1(
                f"Preparatório Kit de Ensaios - Levantamento de Pendências  |  "
                f"Omitidos kits com até {DIAS_CARENCIA_PENDENCIA} dias  |  "
                f"Vermelho: não salvos com mais de {DIAS_ATRASO_KIT} dias"
            ),
            fontsize=7.8, fontname="helv", color=cor_muted,
        )
        txt_pag = _sanitizar_latin1(f"Página {num_p} de {total_pags}")
        w_pag = fitz.get_text_length(txt_pag, fontname="helv", fontsize=7.8)
        pag.insert_text(
            fitz.Point(m_dir - w_pag, 578.0),
            txt_pag, fontsize=7.8, fontname="helv", color=cor_muted,
        )

    os.makedirs(os.path.dirname(os.path.abspath(arquivo_saida)), exist_ok=True)
    doc.save(arquivo_saida, deflate=True, garbage=4)
    doc.close()


# =============================================================================
# ABA INDIVIDUAL DE KIT DIÁRIO
# (SCROLL SUAVE + SELEÇÃO MÚLTIPLA + LIXEIRA + STATUS DE COR + PERSISTÊNCIA)
# =============================================================================
class AbaKitDiario:
    def __init__(self, app, container_kits, numero_aba):
        self.app = app
        self.root = app.root
        self.container_kits = container_kits
        self.numero_aba = numero_aba

        self.frame = tk.Frame(container_kits, bg=TEMA["bg_app"])

        # Estado isolado deste kit
        self.paginas = []
        self.contador_docs = 0
        self.cards = []
        self.cards_por_idx = {}
        self._card_rects = []
        self._botoes_canvas = []
        self._btn_canvas_hover = None
        self._frame_vazio = None
        self._vazio_win_id = None
        self._altura_grade_px = 1
        self._tooltip_status_orig = None
        self.itens_checklist = {}
        self.secoes_renderizadas = {}
        self.ordem_ativa_sidebar = None
        self.indice_selecionado = None       # Âncora / último índice clicado
        self.indices_selecionados = set()    # Conjunto para seleção múltipla
        self._ultimo_sel_renderizada = set()
        self._ultimo_drop_destaque = None

        # Pasta vinculada, metadados do nome da pasta e persistência (.kit_config.json)
        self.pasta_origem = ""
        self.meta_pasta = {"id_kit": "", "data": "", "equipe": "", "rodovia": ""}
        self.ultimo_arquivo_salvo = ""
        self.salvo_recentemente = False
        self.arquivos_mtime = {}         # {chave_arq: float mtime}
        self.paginas_removidas = set()   # {(chave_arq, num_pagina)}
        self.arquivos_ignorados = set()  # {basename_lower} (PDF final já exportado)
        self._carregando_estado = False
        self._grade_pendente = False
        self._ultimo_estado_config = None

        # Caches e timers de debounce (performance)
        self._cache_analise = None
        self._cache_titulo = None
        self._cache_data_kit = _SEM_CACHE
        self._cache_nome_final = None
        self._job_salvar_estado = None
        self._job_resize = None
        self._job_autoscroll = None
        self._autoscroll_dir = 0

        self.var_padronizar_a4 = tk.BooleanVar(value=True)
        self.var_capa_auto = tk.BooleanVar(value=app.config.get("capa_auto", True))
        self.var_compactacao_diario = tk.StringVar(value=COMPACTACAO_PADRAO)

        # Capa automática isolada por aba
        self.capa_pasta_tmp = tempfile.mkdtemp(prefix=f"kit_capa_{numero_aba}_")
        atexit.register(self._limpar_pasta_tmp)
        self.capa_dados_manuais = {}
        self.capa_status_manuais = {}
        self.capa_removida_pelo_usuario = False

        self.niveis_thumb = [(155, 215), (195, 265), (245, 335), (300, 410)]
        self.nivel_thumb_idx = 1
        self.colunas_atuais = 4
        self.largura_canvas_atual = app.obter_largura_canvas_estimada()
        self._largura_grade_renderizada = 0
        self._posicionado_no_container = False

        # Estado Drag & Drop dos cards (individual ou em bloco)
        self.drag_origem = None
        self.drag_destino = None
        self.drag_ativo = False
        self.drag_inicio = (0, 0)
        self._drag_colapsar_no_release = False
        self.ghost_window = None

        self._construir_interface()
        self._grade_pendente = True

    # -------------------------------------------------------------------------
    # Caches, status visual da aba, ciclo de vida e utilitários internos
    # -------------------------------------------------------------------------
    def _invalidar_cache(self):
        self._cache_analise = None
        self._cache_titulo = None
        self._cache_data_kit = _SEM_CACHE
        self._cache_nome_final = None

    def _liberar_imagens_paginas(self):
        for p in self.paginas:
            p["thumb"] = None
            p["pil_img_orig"] = None
            cache_t = p.get("thumb_cache")
            if isinstance(cache_t, dict):
                cache_t.clear()

    def obter_analise(self):
        if self._cache_analise is None:
            self._cache_analise = analisar_status_itens_kit(self.paginas)
        return self._cache_analise

    def obter_nome_final_kit(self):
        if self._cache_nome_final is None:
            self._cache_nome_final = extrair_nome_kit_da_capa(self.paginas) if self.paginas else ""
        return self._cache_nome_final

    def obter_data_kit(self):
        """Retorna a data de execução do kit (datetime.date) com cache, ou None."""
        if self._cache_data_kit is not _SEM_CACHE:
            return self._cache_data_kit

        item_capa = next((p for p in self.paginas if p["ordem"] == 1), None)
        dados_capa = (
            item_capa.get("dados_capa")
            if (item_capa and isinstance(item_capa.get("dados_capa"), dict))
            else {}
        )

        dt = None
        for fonte in (
            self.capa_dados_manuais.get("data"),
            dados_capa.get("data"),
            self.meta_pasta.get("data"),
        ):
            dt = parsear_data_kit(fonte)
            if dt is not None:
                break

        if dt is None:
            for ordem_busca in (1, 2):
                for p in self.paginas:
                    if p["ordem"] != ordem_busca or p.get("gerada_auto"):
                        continue
                    txt_b = p.get("texto_bruto")
                    if not txt_b:
                        continue
                    txt_n = normalizar_texto(txt_b)
                    for rx_dt in RX_DATAS_KIT:
                        m_dt = rx_dt.search(txt_n)
                        if m_dt:
                            dt = parsear_data_kit(m_dt.group(1))
                            if dt is not None:
                                break
                    if dt is not None:
                        break
                if dt is not None:
                    break

        self._cache_data_kit = dt
        return dt

    def obter_dias_atraso(self, data_ref=None):
        """Retorna quantos dias se passaram desde a data do kit, ou None se sem data."""
        dt = self.obter_data_kit()
        if dt is None:
            return None
        hoje = data_ref or date.today()
        return (hoje - dt).days

    def esta_em_atraso(self, limite_dias=DIAS_ATRASO_KIT, data_ref=None):
        """Retorna True se o kit ainda não foi salvo e está com mais de 1 semana (> 7 dias) de atraso."""
        if self.salvo_recentemente:
            return False
        dias = self.obter_dias_atraso(data_ref=data_ref)
        return dias is not None and dias > limite_dias

    def eh_pasta_vazia(self):
        """Retorna True quando não há nenhum PDF real carregado (mesmo com Capa Automática)."""
        return not any(not p.get("gerada_auto") for p in self.paginas)

    def tem_alerta_so_capa(self):
        if not self.paginas:
            return False
        return any(info["estado"] == "apenas_capa" for info in self.obter_analise().values())

    def tem_pendencias(self):
        """Retorna True se faltar algum item obrigatório (1..14) ou houver item só com capa."""
        analise = self.obter_analise()
        for ordem, info in analise.items():
            estado = info["estado"]
            if estado == "apenas_capa":
                return True
            if ordem != 15 and estado == "faltando":
                return True
        return False

    def obter_cor_status_aba(self):
        """
        Cor da marcação da aba:
          - Verde   (#4ADE80): kit já salvo
          - Vermelho(#F87171): kit não salvo com mais de 1 semana (> 7 dias) de atraso
          - Branca  (#FFFFFF): pasta vazia (sem PDFs de ensaios) dentro do prazo
          - Amarela (#F59E0B): kit com pendências dentro do prazo
          - Azul    (#3B82F6): kit completo (sem pendências), porém ainda não salvo
        """
        if self.salvo_recentemente:
            return TEMA["green"]
        if self.esta_em_atraso():
            return TEMA["red"]
        if self.eh_pasta_vazia():
            return TEMA["white"]
        if self.tem_pendencias():
            return TEMA["amber"]
        return TEMA["blue"]

    def _limpar_pasta_tmp(self):
        if self.capa_pasta_tmp and os.path.isdir(self.capa_pasta_tmp):
            with suppress(OSError):
                shutil.rmtree(self.capa_pasta_tmp, ignore_errors=True)

    def _parar_autoscroll(self):
        self._autoscroll_dir = 0
        if self._job_autoscroll is not None:
            with suppress(Exception):
                self.root.after_cancel(self._job_autoscroll)
            self._job_autoscroll = None

    def limpar_recursos(self):
        self._parar_autoscroll()
        if hasattr(self, "scroll_ctrl") and self.scroll_ctrl is not None:
            self.scroll_ctrl.cancelar()
        tinha_pendente = self._job_salvar_estado is not None
        if self._job_salvar_estado:
            with suppress(Exception):
                self.root.after_cancel(self._job_salvar_estado)
            self._job_salvar_estado = None
        if self._job_resize:
            with suppress(Exception):
                self.root.after_cancel(self._job_resize)
            self._job_resize = None
        if tinha_pendente and self.pasta_origem and os.path.isdir(self.pasta_origem):
            self.salvar_estado_local()
        if self.ghost_window:
            with suppress(Exception):
                self.ghost_window.destroy()
            self.ghost_window = None
        self._limpar_hover_canvas(restaurar_status=False)
        if self._frame_vazio is not None:
            with suppress(Exception):
                self._frame_vazio.destroy()
            self._frame_vazio = None
            self._vazio_win_id = None
        if hasattr(self, "canvas") and self.canvas.winfo_exists():
            with suppress(Exception):
                self.canvas.delete("all")
        self._liberar_imagens_paginas()
        self.paginas.clear()
        self.cards.clear()
        self.cards_por_idx.clear()
        self._card_rects.clear()
        self._botoes_canvas.clear()
        self.secoes_renderizadas.clear()
        self.indices_selecionados.clear()
        self._ultimo_sel_renderizada.clear()
        self._ultimo_drop_destaque = None
        self.indice_selecionado = None
        self._invalidar_cache()
        with suppress(Exception):
            atexit.unregister(self._limpar_pasta_tmp)
        self._limpar_pasta_tmp()

    def esta_ativa(self):
        return self.app.aba_ativa is self

    @property
    def thumb_dim(self):
        return self.niveis_thumb[self.nivel_thumb_idx]

    @property
    def largura_card(self):
        return self.thumb_dim[0] + 38

    def _esta_na_pasta_kit(self, caminho):
        if not self.pasta_origem or not caminho:
            return False
        try:
            return normalizar_caminho(os.path.dirname(os.path.abspath(caminho))) == normalizar_caminho(
                self.pasta_origem
            )
        except Exception:
            return False

    def _chave_arquivo(self, caminho):
        if self._esta_na_pasta_kit(caminho):
            return os.path.basename(caminho).lower()
        return normalizar_caminho(caminho)

    def _nome_relativo_ou_caminho(self, caminho):
        return os.path.basename(caminho) if self._esta_na_pasta_kit(caminho) else caminho

    def obter_id_capa_atual(self):
        if self.capa_dados_manuais.get("id_kit"):
            return str(self.capa_dados_manuais["id_kit"]).strip()
        item_capa = next((p for p in self.paginas if p["ordem"] == 1), None)
        if item_capa and isinstance(item_capa.get("dados_capa"), dict):
            val = (item_capa["dados_capa"].get("id_kit") or "").strip()
            if val:
                return val
        if self.meta_pasta.get("id_kit"):
            return str(self.meta_pasta["id_kit"]).strip()
        return ""

    def obter_titulo_aba(self):
        """Exibe SOMENTE o número do kit na aba compacta (com cache)."""
        if self._cache_titulo is not None:
            return self._cache_titulo
        id_kit = self.obter_id_capa_atual()
        if id_kit:
            titulo = id_kit
        elif self.paginas:
            m_kit = RX_KIT_ARQUIVO.search(extrair_nome_kit_da_capa(self.paginas))
            titulo = m_kit.group(1) if m_kit else f"#{self.numero_aba}"
        else:
            titulo = f"#{self.numero_aba}"
        self._cache_titulo = titulo
        return titulo

    def obter_caminho_pasta_kit(self):
        if self.ultimo_arquivo_salvo and os.path.isfile(self.ultimo_arquivo_salvo):
            return self.ultimo_arquivo_salvo
        if self.pasta_origem and os.path.isdir(self.pasta_origem):
            return self.pasta_origem
        for p in self.paginas:
            if not p.get("gerada_auto") and p.get("caminho"):
                pasta_p = os.path.dirname(p["caminho"])
                if os.path.isdir(pasta_p):
                    return pasta_p
        return ""

    def abrir_pasta_kit(self):
        caminho = self.obter_caminho_pasta_kit()
        ok, erro = abrir_pasta_no_explorador(caminho)
        if not ok:
            messagebox.showinfo("Pasta do Kit", erro, parent=self.root.winfo_toplevel())
        else:
            pasta_exib = os.path.dirname(caminho) if os.path.isfile(caminho) else caminho
            self.lbl_status.config(text=f"Pasta aberta no explorador: {pasta_exib}")

    # =========================================================================
    # PERSISTÊNCIA EM DISCO (.kit_config.json) COM DEBOUNCE E SINCRONIZAÇÃO
    # =========================================================================
    def agendar_salvar_estado_local(self, delay_ms=250):
        """Agrupa múltiplas edições rápidas em uma única escrita segura no disco."""
        if self._carregando_estado or not self.pasta_origem:
            return
        if self._job_salvar_estado:
            with suppress(Exception):
                self.root.after_cancel(self._job_salvar_estado)
        self._job_salvar_estado = self.root.after(delay_ms, self.salvar_estado_local)

    def _normalizar_chave_config(self, arq_cfg):
        s = str(arq_cfg or "").strip()
        if not s:
            return ""
        if os.path.isabs(s):
            if self._esta_na_pasta_kit(s):
                return os.path.basename(s).lower()
            return normalizar_caminho(s)
        return os.path.basename(s).lower()

    def _aplicar_config_estado(self, estado):
        """Aplica metadados, opções e filtros de .kit_config.json e retorna (mapa_salvas, mtimes_salvos, estava_salvo)."""
        self.var_capa_auto.set(bool(estado.get("capa_auto", self.app.config.get("capa_auto", True))))
        self.var_padronizar_a4.set(bool(estado.get("padronizar_a4", True)))
        comp_salva = estado.get("compactacao", "")
        if comp_salva in NIVEIS_COMPACTACAO:
            self.var_compactacao_diario.set(comp_salva)
        self.capa_removida_pelo_usuario = bool(estado.get("capa_removida_pelo_usuario", False))
        self.capa_dados_manuais = (
            dict(estado["capa_dados_manuais"])
            if isinstance(estado.get("capa_dados_manuais"), dict)
            else {}
        )
        self.capa_status_manuais = (
            dict(estado["capa_status_manuais"])
            if isinstance(estado.get("capa_status_manuais"), dict)
            else {}
        )
        mtimes_salvos = (
            {self._normalizar_chave_config(k): float(v) for k, v in estado["arquivos_mtime"].items()}
            if isinstance(estado.get("arquivos_mtime"), dict)
            else {}
        )

        self.ultimo_arquivo_salvo = ""
        self.arquivos_ignorados = set()
        ult = estado.get("ultimo_arquivo_salvo") or ""
        if ult:
            cam_ult = ult if os.path.isabs(ult) else os.path.join(self.pasta_origem, ult)
            if os.path.isfile(cam_ult):
                self.ultimo_arquivo_salvo = cam_ult
                if self._esta_na_pasta_kit(cam_ult):
                    self.arquivos_ignorados.add(os.path.basename(cam_ult).lower())

        for ign in estado.get("arquivos_ignorados") or ():
            if isinstance(ign, str) and ign.strip():
                self.arquivos_ignorados.add(os.path.basename(ign).lower())

        if "salvo_recentemente" in estado:
            estava_salvo = bool(estado.get("salvo_recentemente"))
        elif self.ultimo_arquivo_salvo:
            estava_salvo = True
        else:
            estava_salvo = False

        self.paginas_removidas = set()
        for rem in estado.get("paginas_removidas") or ():
            if isinstance(rem, dict) and "arquivo" in rem and "num_pagina" in rem:
                ch_rem = self._normalizar_chave_config(rem["arquivo"])
                if ch_rem:
                    self.paginas_removidas.add((ch_rem, int(rem["num_pagina"])))

        mapa_salvas = {}
        for pos_idx, p_cfg in enumerate(estado.get("paginas") or ()):
            if isinstance(p_cfg, dict) and "arquivo" in p_cfg and "num_pagina" in p_cfg:
                ch_p = self._normalizar_chave_config(p_cfg["arquivo"])
                if ch_p:
                    mapa_salvas[(ch_p, int(p_cfg["num_pagina"]))] = (pos_idx, p_cfg)

        self._invalidar_cache()
        return mapa_salvas, mtimes_salvos, estava_salvo

    def salvar_estado_local(self):
        if self._job_salvar_estado:
            with suppress(Exception):
                self.root.after_cancel(self._job_salvar_estado)
            self._job_salvar_estado = None

        if self._carregando_estado or not self.pasta_origem or not os.path.isdir(self.pasta_origem):
            return

        paginas_salvas = [
            {
                "arquivo": self._nome_relativo_ou_caminho(p["caminho"]),
                "num_pagina": int(p["num_pagina"]),
                "rotacao": int(p["rotacao"]) % 360,
                "ordem": int(p["ordem"]),
                "sub_ordem": int(p["sub_ordem"]),
                "criterio": str(p["criterio"]),
                "eh_capa": bool(p["eh_capa"]),
            }
            for p in self.paginas
            if not p.get("gerada_auto")
        ]

        removidas_lista = [
            {"arquivo": arq, "num_pagina": int(num_p)}
            for arq, num_p in sorted(self.paginas_removidas)
        ]

        estado = {
            "versao": 2,
            "salvo_recentemente": bool(self.salvo_recentemente),
            "capa_auto": bool(self.var_capa_auto.get()),
            "padronizar_a4": bool(self.var_padronizar_a4.get()),
            "compactacao": str(self.var_compactacao_diario.get()),
            "capa_removida_pelo_usuario": bool(self.capa_removida_pelo_usuario),
            "capa_dados_manuais": dict(self.capa_dados_manuais),
            "capa_status_manuais": dict(self.capa_status_manuais),
            "ultimo_arquivo_salvo": (
                self._nome_relativo_ou_caminho(self.ultimo_arquivo_salvo)
                if self.ultimo_arquivo_salvo
                else ""
            ),
            "arquivos_ignorados": sorted(self.arquivos_ignorados),
            "arquivos_mtime": dict(self.arquivos_mtime),
            "paginas_removidas": removidas_lista,
            "paginas": paginas_salvas,
        }
        if salvar_estado_pasta_kit(self.pasta_origem, estado):
            self._ultimo_estado_config = estado

    # =========================================================================
    # CONSTRUÇÃO DA INTERFACE DARK MODE (TOOLBAR AGRUPADA E SCROLL OTIMIZADO)
    # =========================================================================
    def _construir_interface(self):
        toolbar = tk.Frame(self.frame, bg=TEMA["bg_toolbar"], padx=12, pady=6)
        toolbar.pack(fill=tk.X)

        def _criar_grupo(pai, titulo, side=tk.LEFT, padx=(0, 10), anchor="w"):
            grp = tk.Frame(pai, bg=TEMA["bg_toolbar"])
            grp.pack(side=side, padx=padx)
            tk.Label(
                grp,
                text=titulo,
                bg=TEMA["bg_toolbar"],
                fg=TEMA["text_muted"],
                font=("Segoe UI", 7, "bold"),
                anchor=anchor,
            ).pack(anchor=anchor, pady=(0, 3))
            linha = tk.Frame(grp, bg=TEMA["bg_toolbar"])
            linha.pack(anchor=anchor)
            return linha

        def _divisoria(pai, side=tk.LEFT):
            tk.Frame(pai, bg=TEMA["border"], width=1).pack(
                side=side, fill=tk.Y, padx=(0, 10), pady=4
            )

        # --- Grupo 1: Kit e Pasta ---
        linha_kit = _criar_grupo(toolbar, "KIT E PASTA")

        b_pdf = criar_botao(
            linha_kit, "📄 + PDFs", self.adicionar_pdfs,
            TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"],
            padx=8, pady=5, font_size=8, border_color=TEMA["border_strong"]
        )
        b_pdf.pack(side=tk.LEFT, padx=(0, 4))
        vincular_tooltip(b_pdf, "Adicionar arquivos PDF ao kit (copia para a pasta do kit)")

        b_pasta = criar_botao(
            linha_kit, "📁 Carregar", self.adicionar_pasta,
            TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"],
            padx=8, pady=5, font_size=8, border_color=TEMA["border_strong"]
        )
        b_pasta.pack(side=tk.LEFT, padx=(0, 4))
        vincular_tooltip(b_pasta, "Carregar uma pasta de kit nesta aba")

        b_atu = criar_botao(
            linha_kit, "🔄 Atualizar", self.atualizar_arquivos_pasta,
            TEMA["blue_soft"], TEMA["sky"], "#243A5E",
            padx=8, pady=5, font_size=8, bold=True, border_color=TEMA["blue_btn"]
        )
        b_atu.pack(side=tk.LEFT, padx=(0, 4))
        vincular_tooltip(
            b_atu,
            "Sincronizar documentos e configurações (.kit_config.json) da pasta do kit (F5)",
        )

        b_exp = criar_botao(
            linha_kit, "📂 Abrir", self.abrir_pasta_kit,
            TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"],
            padx=8, pady=5, font_size=8, border_color=TEMA["border_strong"]
        )
        b_exp.pack(side=tk.LEFT)
        vincular_tooltip(b_exp, "Abrir pasta do kit no Explorador de Arquivos")

        _divisoria(toolbar)

        # --- Grupo 2: Páginas (rotação e remover mantidos na toolbar) ---
        linha_ed = _criar_grupo(toolbar, "PÁGINAS")

        b_ord = criar_botao(
            linha_ed, "⇅ Ordenar", self.auto_ordenar_kit,
            TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"],
            padx=8, pady=5, font_size=8, border_color=TEMA["border_strong"]
        )
        b_ord.pack(side=tk.LEFT, padx=(0, 4))
        vincular_tooltip(b_ord, "Ordenar páginas conforme critérios oficiais (01–15)")

        b_ori = criar_botao(
            linha_ed, "🧭 Orientar", self.auto_orientar_todas,
            TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"],
            padx=8, pady=5, font_size=8, border_color=TEMA["border_strong"]
        )
        b_ori.pack(side=tk.LEFT, padx=(0, 6))
        vincular_tooltip(b_ori, "Corrigir orientação automática de todas as páginas")

        b_gl = criar_botao(
            linha_ed, "↶ Esq -90°", lambda: self.girar_selecionada(-90),
            TEMA["btn_dark"], TEMA["sky"], TEMA["btn_dark_hover"],
            padx=8, pady=5, font_size=8, bold=True, border_color=TEMA["border_strong"]
        )
        b_gl.pack(side=tk.LEFT, padx=(0, 3))
        vincular_tooltip(b_gl, "Girar páginas selecionadas para a esquerda / anti-horário (-90° • tecla L)")

        b_gr = criar_botao(
            linha_ed, "↷ Dir +90°", lambda: self.girar_selecionada(90),
            TEMA["btn_dark"], TEMA["teal"], TEMA["btn_dark_hover"],
            padx=8, pady=5, font_size=8, bold=True, border_color=TEMA["border_strong"]
        )
        b_gr.pack(side=tk.LEFT, padx=(0, 6))
        vincular_tooltip(b_gr, "Girar páginas selecionadas para a direita / horário (+90° • tecla R)")

        b_del = criar_botao(
            linha_ed, "🗑", self.remover_selecionada,
            TEMA["red_soft"], TEMA["red"], "#4D242B",
            padx=8, pady=5, font_size=8, border_color=TEMA["red_btn"]
        )
        b_del.pack(side=tk.LEFT, padx=(0, 4))
        vincular_tooltip(b_del, "Remover selecionadas / Enviar para a Lixeira (Delete)")

        b_lim = criar_botao(
            linha_ed, "✕ Limpar", self.limpar_tudo,
            TEMA["btn_dark"], TEMA["text_secondary"], TEMA["btn_dark_hover"],
            padx=7, pady=5, font_size=8, border_color=TEMA["border_strong"]
        )
        b_lim.pack(side=tk.LEFT)
        vincular_tooltip(b_lim, "Limpar todas as páginas e edições desta aba")

        _divisoria(toolbar)

        # --- Grupo 3: Capa ---
        linha_capa = _criar_grupo(toolbar, "CAPA")

        b_capa = criar_botao(
            linha_capa, "📝 Editar", self.abrir_editor_capa,
            TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"],
            padx=8, pady=5, font_size=8, border_color=TEMA["border_strong"]
        )
        b_capa.pack(side=tk.LEFT, padx=(0, 4))
        vincular_tooltip(b_capa, "Abrir editor visual da Capa do Kit")

        chk_capa = tk.Checkbutton(
            linha_capa, text="Auto", variable=self.var_capa_auto,
            command=self._ao_alternar_capa_auto,
            bg=TEMA["bg_toolbar"], fg=TEMA["text_primary"], selectcolor=TEMA["bg_input"],
            activebackground=TEMA["bg_toolbar"], activeforeground=TEMA["text_primary"],
            font=("Segoe UI", 8), cursor="hand2"
        )
        chk_capa.pack(side=tk.LEFT)
        vincular_tooltip(chk_capa, "Gerar e atualizar Capa Automática")

        # --- Grupo 4 (Direita): Exportar PDF ---
        linha_exp = _criar_grupo(toolbar, "EXPORTAR PDF", side=tk.RIGHT, padx=(10, 0), anchor="e")

        chk_a4 = tk.Checkbutton(
            linha_exp, text="A4", variable=self.var_padronizar_a4,
            command=self.agendar_salvar_estado_local,
            bg=TEMA["bg_toolbar"], fg=TEMA["text_primary"], selectcolor=TEMA["bg_input"],
            activebackground=TEMA["bg_toolbar"], activeforeground=TEMA["text_primary"],
            font=("Segoe UI", 8), cursor="hand2"
        )
        chk_a4.pack(side=tk.LEFT, padx=(0, 6))
        vincular_tooltip(chk_a4, "Padronizar todas as páginas para A4 ao salvar")

        cb_comp = ttk.Combobox(
            linha_exp, textvariable=self.var_compactacao_diario,
            values=list(NIVEIS_COMPACTACAO.keys()), state="readonly",
            width=20, style="Dark.TCombobox", font=("Segoe UI", 8),
        )
        cb_comp.pack(side=tk.LEFT, padx=(0, 6))
        cb_comp.bind("<<ComboboxSelected>>", lambda e: self.agendar_salvar_estado_local())

        b_sal = criar_botao(
            linha_exp, "💾 Salvar", self.salvar_kit,
            TEMA["teal_btn"], "#FFFFFF", TEMA["teal_hover"],
            padx=13, pady=5, font_size=8, bold=True, border_color=TEMA["teal"]
        )
        b_sal.pack(side=tk.LEFT)
        vincular_tooltip(b_sal, "Salvar PDF final deste kit (Ctrl+S)")

        tk.Frame(self.frame, bg=TEMA["border"], height=1).pack(fill=tk.X)

        # Corpo Principal: Sidebar + Área da Grade
        corpo = tk.Frame(self.frame, bg=TEMA["bg_app"])
        corpo.pack(fill=tk.BOTH, expand=True)

        # --- Sidebar Dark (somente checklist) ---
        sidebar = tk.Frame(corpo, bg=TEMA["bg_sidebar"], width=258, padx=12, pady=12)
        sidebar.pack(side=tk.LEFT, fill=tk.Y)
        sidebar.pack_propagate(False)

        cab_side = tk.Frame(sidebar, bg=TEMA["bg_sidebar"])
        cab_side.pack(fill=tk.X, pady=(0, 6))
        tk.Label(
            cab_side, text="ITENS DO KIT", bg=TEMA["bg_sidebar"], fg=TEMA["text_primary"],
            font=("Segoe UI", 9, "bold"), anchor="w"
        ).pack(side=tk.LEFT)
        self.lbl_progresso_kit = tk.Label(
            cab_side, text="0/14", bg=TEMA["bg_sidebar"], fg=TEMA["text_secondary"],
            font=("Segoe UI", 9, "bold"), anchor="e"
        )
        self.lbl_progresso_kit.pack(side=tk.RIGHT)

        self.pb_kit = ttk.Progressbar(
            sidebar, orient=tk.HORIZONTAL, mode="determinate", maximum=14,
            style="Kit.Horizontal.TProgressbar"
        )
        self.pb_kit.pack(fill=tk.X, pady=(0, 10))

        lista_itens_wrap = tk.Frame(sidebar, bg=TEMA["bg_sidebar"])
        lista_itens_wrap.pack(fill=tk.BOTH, expand=True)

        for ordem, titulo, _ in CRITERIOS_KIT:
            sufixo = " (opc.)" if ordem == 15 else ""
            lbl = tk.Label(
                lista_itens_wrap,
                text=f"○  {ordem:02d} - {titulo}{sufixo}",
                bg=TEMA["bg_sidebar"], fg=TEMA["text_muted"],
                font=("Segoe UI", 8), anchor="w", padx=8, pady=4,
            )
            lbl._clicavel = False
            lbl._bg_normal = TEMA["bg_sidebar"]
            lbl._ordem = ordem
            lbl.pack(fill=tk.X, pady=1)
            lbl.bind("<Button-1>", lambda e, o=ordem: self._ir_para_secao(o))
            lbl.bind("<Enter>", lambda e, w=lbl: self._hover_checklist(w, True))
            lbl.bind("<Leave>", lambda e, w=lbl: self._hover_checklist(w, False))
            self.itens_checklist[ordem] = lbl

        tk.Frame(corpo, bg=TEMA["border"], width=1).pack(side=tk.LEFT, fill=tk.Y)

        # --- Área Direita ---
        direita = tk.Frame(corpo, bg=TEMA["bg_app"])
        direita.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        faixa_info = tk.Frame(direita, bg=TEMA["bg_subtle"], padx=14, pady=4)
        faixa_info.pack(fill=tk.X)

        tk.Label(
            faixa_info, text="ARQUIVO FINAL:", bg=TEMA["bg_subtle"], fg=TEMA["text_muted"],
            font=("Segoe UI", 8, "bold")
        ).pack(side=tk.LEFT)

        self.lbl_nome_final = tk.Label(
            faixa_info, text="Aguardando arquivos / capa...", bg=TEMA["bg_subtle"],
            fg=TEMA["text_secondary"], font=("Segoe UI", 8, "bold"), anchor="w"
        )
        self.lbl_nome_final.pack(side=tk.LEFT, padx=(6, 12))

        self.lbl_alerta_capas = tk.Label(
            faixa_info, text="", bg=TEMA["bg_subtle"], fg=TEMA["amber_text"],
            font=("Segoe UI", 8, "bold"), anchor="w"
        )
        self.lbl_alerta_capas.pack(side=tk.LEFT, padx=(0, 10))

        self.lbl_sel_badge = tk.Label(
            faixa_info, text="", bg=TEMA["bg_subtle"], fg=TEMA["sky"],
            font=("Segoe UI", 8, "bold"), anchor="w"
        )
        self.lbl_sel_badge.pack(side=tk.LEFT, padx=(0, 10))

        # Zoom das miniaturas posicionado junto à área da grade
        b_zp = criar_botao(
            faixa_info, "🔍+", lambda: self.alterar_tamanho_miniaturas(1),
            TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"],
            padx=6, pady=2, font_size=8, border_color=TEMA["border_strong"]
        )
        b_zp.pack(side=tk.RIGHT)
        vincular_tooltip(b_zp, "Aumentar tamanho das miniaturas (Ctrl+Scroll ↑)")

        b_zm = criar_botao(
            faixa_info, "🔍−", lambda: self.alterar_tamanho_miniaturas(-1),
            TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"],
            padx=6, pady=2, font_size=8, border_color=TEMA["border_strong"]
        )
        b_zm.pack(side=tk.RIGHT, padx=(0, 3))
        vincular_tooltip(b_zm, "Diminuir tamanho das miniaturas (Ctrl+Scroll ↓)")

        tk.Frame(faixa_info, bg=TEMA["border"], width=1).pack(
            side=tk.RIGHT, fill=tk.Y, padx=8, pady=2
        )

        self.lbl_pasta_kit = tk.Label(
            faixa_info, text="Pasta: (nenhuma vinculada)", bg=TEMA["bg_subtle"],
            fg=TEMA["text_muted"], font=("Segoe UI", 8), anchor="e"
        )
        self.lbl_pasta_kit.pack(side=tk.RIGHT, fill=tk.X, expand=True)

        tk.Frame(direita, bg=TEMA["border"], height=1).pack(fill=tk.X)

        container = tk.Frame(direita, bg=TEMA["bg_app"])
        container.pack(fill=tk.BOTH, expand=True)

        self.canvas = tk.Canvas(container, bg=TEMA["bg_app"], highlightthickness=0, bd=0)
        self.scroll_ctrl = ControladorScrollCanvas(
            self.canvas, None, passo_px=24, linhas_por_tick=3, horizontal=False
        )
        self.scrollbar = tk.Scrollbar(
            container, orient=tk.VERTICAL, command=self.scroll_ctrl.comando_scrollbar,
            bg=TEMA["bg_sidebar"], troughcolor=TEMA["bg_app"],
            activebackground=TEMA["border_strong"], bd=0, highlightthickness=0
        )

        self.canvas.bind("<Configure>", self._ao_redimensionar)
        self.canvas.bind("<Button-1>", self._ao_clicar_canvas)
        self.canvas.bind("<B1-Motion>", self._mover_drag)
        self.canvas.bind("<ButtonRelease-1>", self._finalizar_drag)
        self.canvas.bind("<Double-Button-1>", self._ao_duplo_clique_canvas)
        self.canvas.bind("<Button-3>", self._ao_clique_direito_canvas)
        self.canvas.bind("<Motion>", self._ao_mover_mouse_canvas)
        self.canvas.bind("<Leave>", self._ao_sair_canvas)
        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=12, pady=10)
        self.scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Rodapé (status à esquerda + legenda das cores das abas no canto inferior direito)
        tk.Frame(self.frame, bg=TEMA["border"], height=1).pack(fill=tk.X)
        rodape = tk.Frame(self.frame, bg=TEMA["bg_header"], pady=5, padx=14)
        rodape.pack(fill=tk.X)

        bloco_legenda_abas = tk.Frame(rodape, bg=TEMA["bg_header"])
        bloco_legenda_abas.pack(side=tk.RIGHT)

        for cor_leg, txt_leg in (
            (TEMA["white"], "Vazia"),
            (TEMA["amber"], "Pend."),
            (TEMA["red"], "Atraso >7d"),
            (TEMA["blue"], "Pronto"),
            (TEMA["green"], "Salvo"),
        ):
            tk.Label(
                bloco_legenda_abas, text="●", bg=TEMA["bg_header"], fg=cor_leg,
                font=("Segoe UI", 8)
            ).pack(side=tk.LEFT, padx=(6, 2))
            tk.Label(
                bloco_legenda_abas, text=txt_leg, bg=TEMA["bg_header"], fg=TEMA["text_secondary"],
                font=("Segoe UI", 7)
            ).pack(side=tk.LEFT)

        tk.Frame(rodape, bg=TEMA["border"], width=1).pack(side=tk.RIGHT, fill=tk.Y, padx=(10, 6), pady=1)

        self.lbl_status = tk.Label(
            rodape,
            text="Ctrl/Shift+Clique: selecionar várias • Arraste abas ou páginas • Setas ←/→: mover • F5: atualizar • Delete: Lixeira.",
            bg=TEMA["bg_header"], fg=TEMA["text_secondary"], font=("Segoe UI", 8), anchor="w"
        )
        self.lbl_status.pack(side=tk.LEFT, fill=tk.X, expand=True)

    def _encontrar_botao_canvas(self, cx, cy):
        for btn in self._botoes_canvas:
            x0, y0, x1, y1 = btn["bbox"]
            if x0 <= cx <= x1 and y0 <= cy <= y1:
                return btn
        return None

    def _encontrar_card_em_canvas(self, cx, cy):
        for x0, y0, x1, y1, idx in self._card_rects:
            if x0 <= cx <= x1 and y0 <= cy <= y1:
                return idx
        return None

    def _mostrar_tooltip_canvas(self, texto):
        if not hasattr(self, "lbl_status") or not self.lbl_status.winfo_exists():
            return
        if self._tooltip_status_orig is None:
            self._tooltip_status_orig = self.lbl_status.cget("text")
        self.lbl_status.config(text=texto)

    def _restaurar_tooltip_canvas(self):
        if self._tooltip_status_orig is not None:
            if hasattr(self, "lbl_status") and self.lbl_status.winfo_exists():
                self.lbl_status.config(text=self._tooltip_status_orig)
            self._tooltip_status_orig = None

    def _limpar_hover_canvas(self, restaurar_status=True):
        if self._btn_canvas_hover is not None:
            if hasattr(self, "canvas") and self.canvas.winfo_exists():
                with suppress(tk.TclError):
                    self.canvas.itemconfig(
                        self._btn_canvas_hover["rect_id"],
                        fill=self._btn_canvas_hover["bg_base"],
                    )
            self._btn_canvas_hover = None
        if restaurar_status:
            self._restaurar_tooltip_canvas()

    def _ao_mover_mouse_canvas(self, event):
        if self.drag_ativo or not self.paginas:
            return
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)

        btn = self._encontrar_botao_canvas(cx, cy)
        if btn is not None:
            if btn is not self._btn_canvas_hover:
                self._limpar_hover_canvas(restaurar_status=False)
                self._btn_canvas_hover = btn
                with suppress(tk.TclError):
                    self.canvas.itemconfig(btn["rect_id"], fill=btn["bg_hover"])
                self._mostrar_tooltip_canvas(btn["tooltip"])
            self.canvas.config(cursor="hand2")
            return

        if self._btn_canvas_hover is not None:
            self._limpar_hover_canvas(restaurar_status=True)

        idx = self._encontrar_card_em_canvas(cx, cy)
        self.canvas.config(cursor="fleur" if idx is not None else "")

    def _ao_sair_canvas(self, _event=None):
        self._limpar_hover_canvas(restaurar_status=True)
        if self.canvas.winfo_exists():
            self.canvas.config(cursor="")

    def _ao_clicar_canvas(self, event):
        if not self.paginas:
            return
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)

        btn = self._encontrar_botao_canvas(cx, cy)
        if btn is not None:
            self._limpar_hover_canvas(restaurar_status=True)
            btn["comando"]()
            return "break"

        idx = self._encontrar_card_em_canvas(cx, cy)
        if idx is not None:
            self._iniciar_drag(event, idx)
        else:
            self.limpar_selecao()

    def _ao_duplo_clique_canvas(self, event):
        if not self.paginas:
            return
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)
        if self._encontrar_botao_canvas(cx, cy) is not None:
            return "break"
        idx = self._encontrar_card_em_canvas(cx, cy)
        if idx is not None:
            self.abrir_zoom(idx)

    def _ao_clique_direito_canvas(self, event):
        if not self.paginas:
            return
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)
        idx = self._encontrar_card_em_canvas(cx, cy)
        if idx is not None:
            self._abrir_menu_contexto(event, idx)

    def _hover_checklist(self, lbl, entrando):
        if lbl._ordem == self.ordem_ativa_sidebar:
            return
        lbl.config(bg=TEMA["bg_section"] if (entrando and lbl._clicavel) else lbl._bg_normal)

    def _atualizar_badge_selecao(self):
        qtd = len(self.indices_selecionados)
        if qtd > 1:
            self.lbl_sel_badge.config(text=f"☑ {qtd} página(s) selecionada(s)")
            self.lbl_status.config(
                text=f"☑ {qtd} página(s) selecionada(s)  |  Arraste para mover em bloco • Setas ←/→ • R/L: girar • Botão direito: classificar • Esc: limpar seleção"
            )
        else:
            self.lbl_sel_badge.config(text="")

    def _atualizar_faixa_topo(self, atualizar_tabs=True):
        if not self.paginas:
            if self.esta_em_atraso():
                dias_at = self.obter_dias_atraso()
                self.lbl_nome_final.config(
                    text=f"Aguardando arquivos / capa...  [ATRASADO: {dias_at}d]",
                    fg=TEMA["red"],
                )
            else:
                self.lbl_nome_final.config(text="Aguardando arquivos / capa...", fg=TEMA["text_muted"])
            self.lbl_alerta_capas.config(text="")
        else:
            nome_final = self.obter_nome_final_kit()
            if self.salvo_recentemente:
                cor, suf = TEMA["green"], "  [SALVO]"
            elif self.esta_em_atraso():
                dias_at = self.obter_dias_atraso()
                cor, suf = TEMA["red"], f"  [ATRASADO: {dias_at}d]"
            elif not self.eh_pasta_vazia() and not self.tem_pendencias():
                cor, suf = TEMA["blue"], "  [PRONTO P/ SALVAR]"
            else:
                cor, suf = TEMA["text_primary"], ""
            self.lbl_nome_final.config(text=f"{nome_final}{suf}", fg=cor)

            analise = self.obter_analise()
            qtd_sc = sum(1 for info in analise.values() if info["estado"] == "apenas_capa")
            self.lbl_alerta_capas.config(
                text=f"⚠ {qtd_sc} item(ns) somente com capa" if qtd_sc else "",
                fg=TEMA["amber_text"],
            )

        self._atualizar_badge_selecao()

        caminho_pasta = self.obter_caminho_pasta_kit()
        if caminho_pasta:
            pasta_exib = os.path.dirname(caminho_pasta) if os.path.isfile(caminho_pasta) else caminho_pasta
            if len(pasta_exib) > 52:
                pasta_exib = "…" + pasta_exib[-51:]
            self.lbl_pasta_kit.config(text=f"📁 {pasta_exib}", fg=TEMA["text_secondary"])
        else:
            self.lbl_pasta_kit.config(text="Pasta: (nenhuma vinculada)", fg=TEMA["text_muted"])

        if atualizar_tabs:
            self.app.atualizar_barra_abas()

    def _ir_para_secao(self, ordem):
        if self._grade_pendente:
            self.renderizar_grade(forcar=True, manter_scroll=False)

        alvo_info = self.secoes_renderizadas.get(ordem)
        redirecionado_cbuq = False

        if alvo_info is None and ordem == 6 and 7 in self.secoes_renderizadas:
            if any((not p.get("eh_capa")) and p.get("contem_eq_areia") for p in self.paginas):
                alvo_info = self.secoes_renderizadas.get(7)
                redirecionado_cbuq = True

        if alvo_info is None:
            titulo = MAPA_TITULOS_CRITERIO.get(ordem, "")
            self.lbl_status.config(text=f"Item {ordem:02d} - {titulo} ainda não foi adicionado ao kit.")
            return

        self.ordem_ativa_sidebar = ordem
        self._atualizar_checklist_lateral()

        y_secao = alvo_info["y"]
        bar_id = alvo_info["bar_id"]
        cor_orig = alvo_info["cor_orig"]

        altura_total = max(1, self._altura_grade_px)
        altura_visivel = max(1, self.canvas.winfo_height())

        if altura_total > altura_visivel:
            y_alvo = max(0, y_secao - 6)
            max_frac = max(0.0, (altura_total - altura_visivel) / float(altura_total))
            frac = min(max_frac, y_alvo / float(altura_total))
            self.scroll_ctrl.rolar_para_fracao(frac)
        else:
            self.scroll_ctrl.parar_animacao()
            self.canvas.yview_moveto(0.0)

        if self.canvas.winfo_exists():
            with suppress(tk.TclError):
                self.canvas.itemconfig(bar_id, fill=TEMA["blue_btn"])

            def _restaurar_cor(bid=bar_id, cor=cor_orig):
                if self.canvas.winfo_exists():
                    with suppress(tk.TclError):
                        self.canvas.itemconfig(bid, fill=cor)

            self.root.after(600, _restaurar_cor)

        self.lbl_status.config(
            text="Equivalente de areia consta APROVADO dentro de 07 - Ensaios de CBUQ."
            if redirecionado_cbuq
            else f"Navegado para {ordem:02d} — {MAPA_TITULOS_CRITERIO.get(ordem, '')}."
        )

    def _ao_redimensionar(self, event):
        self.largura_canvas_atual = max(1, event.width)

        if not self.esta_ativa():
            if self.paginas and abs(event.width - self._largura_grade_renderizada) >= 10:
                self._grade_pendente = True
            return

        if not self.paginas:
            if self._vazio_win_id is not None and self.canvas.winfo_exists():
                self.canvas.coords(self._vazio_win_id, max(20, event.width // 2), 64)
                self.canvas.configure(scrollregion=(0, 0, max(1, event.width), max(1, event.height)))
            return

        self.canvas.configure(
            scrollregion=(0, 0, max(1, event.width), max(event.height, self._altura_grade_px))
        )
        self.scroll_ctrl.agendar_scrollregion()

        if abs(event.width - self._largura_grade_renderizada) < 10:
            return

        self.colunas_atuais = max(1, (event.width - 12) // self.largura_card)
        if self._job_resize:
            with suppress(Exception):
                self.root.after_cancel(self._job_resize)
        self._job_resize = self.root.after(70, self._reconstruir_apos_resize)

    def _reconstruir_apos_resize(self):
        self._job_resize = None
        if self.paginas and self.esta_ativa():
            self.renderizar_grade(forcar=True, manter_scroll=True)

    # =========================================================================
    # CAPA AUTOMÁTICA (INCLUSIVE PASTA VAZIA) E EDITOR VISUAL
    # =========================================================================
    def _ao_alternar_capa_auto(self):
        self.app.config["capa_auto"] = bool(self.var_capa_auto.get())
        self.app._persistir_config()
        tem_pasta = bool(self.pasta_origem and os.path.isdir(self.pasta_origem))
        if self.var_capa_auto.get() and (self.paginas or tem_pasta) and not self._tem_capa_externa():
            self.capa_removida_pelo_usuario = False
            self._gerar_ou_atualizar_capa_automatica()
            self.auto_ordenar_kit()
        self.agendar_salvar_estado_local()

    def _tem_capa_externa(self):
        return any(p["ordem"] == 1 and not p.get("gerada_auto") for p in self.paginas)

    def _coletar_dados_capa_combinados(self, ignorar_manuais=False):
        detectados = extrair_metadados_do_kit(self.paginas)

        meta_p = extrair_metadados_nome_pasta(self.pasta_origem)
        self.meta_pasta = meta_p

        if meta_p["id_kit"]:
            detectados["id_kit"] = meta_p["id_kit"]
            detectados["origem_id"] = "Nome da Pasta"
        if meta_p["data"]:
            detectados["data"] = meta_p["data"]
            detectados["origem_data"] = "Nome da Pasta"
        if meta_p["equipe"]:
            detectados["equipe"] = meta_p["equipe"]
            detectados["origem_equipe"] = "Nome da Pasta"
        if meta_p["rodovia"] and not detectados.get("origem_rodovia"):
            detectados["rodovia"] = meta_p["rodovia"]
            detectados["origem_rodovia"] = "Nome da Pasta"

        if not detectados["id_kit"]:
            id_existente = "" if ignorar_manuais else self.obter_id_capa_atual()
            detectados["id_kit"] = id_existente or self.app.sugerir_id_para_aba(self)

        if not detectados["data"]:
            detectados["data"] = date.today().strftime("%d/%m/%Y")

        status = calcular_status_ensaios_capa(
            self.paginas, padrao_ausente=self.app.ausente_padrao, analise=self.obter_analise()
        )
        if not ignorar_manuais and self.capa_status_manuais:
            status.update(self.capa_status_manuais)

        detectados["observacoes"] = OBS_PADRAO_CAPA if status.get(CHAVE_TAXA_CAPA) == "NA" else ""
        detectados["logo_esq"] = self.app.logo_esq
        detectados["logo_dir"] = self.app.logo_dir

        dados = dict(detectados)
        if not ignorar_manuais and self.capa_dados_manuais:
            for k, v in self.capa_dados_manuais.items():
                if v is not None:
                    dados[k] = v

            obs_salva = (dados.get("observacoes") or "").strip()
            if obs_salva in ("", OBS_PADRAO_CAPA):
                dados["observacoes"] = OBS_PADRAO_CAPA if status.get(CHAVE_TAXA_CAPA) == "NA" else ""

        return dados, status

    def _inserir_capa_nativa_no_kit(self, dados, status_ensaios, gerar_thumb=False):
        os.makedirs(self.capa_pasta_tmp, exist_ok=True)
        capas_antigas = [p["caminho"] for p in self.paginas if p["ordem"] == 1 and p.get("gerada_auto")]

        pdf_tmp = os.path.join(self.capa_pasta_tmp, f"01_CAPA_KIT_{self.contador_docs + 1}.pdf")
        doc_capa = criar_documento_capa_pdf(dados, status_ensaios)
        doc_capa.save(pdf_tmp, deflate=True)
        doc_capa.close()

        self.paginas = [p for p in self.paginas if p["ordem"] != 1]
        for arq_antigo in capas_antigas:
            if arq_antigo != pdf_tmp:
                with suppress(OSError):
                    os.remove(arq_antigo)

        self.contador_docs += 1
        with fitz.open(pdf_tmp) as doc_aberto:
            item_capa = self._criar_item_pagina(
                doc_aberto.load_page(0), 0, self.contador_docs, pdf_tmp,
                "01 CAPA RESUMO KIT.pdf", 1, 0, "Capa", True, False,
                gerada_auto=True, dados_capa=dict(dados), gerar_thumb=gerar_thumb,
            )
            self.paginas.insert(0, item_capa)
        self._invalidar_cache()

    def _gerar_ou_atualizar_capa_automatica(self, gerar_thumb=False):
        if not self.var_capa_auto.get() or self.capa_removida_pelo_usuario or self._tem_capa_externa():
            return
        tem_pasta = bool(self.pasta_origem and os.path.isdir(self.pasta_origem))
        if not self.paginas and not tem_pasta:
            return
        dados, status_ensaios = self._coletar_dados_capa_combinados()
        self._inserir_capa_nativa_no_kit(dados, status_ensaios, gerar_thumb=gerar_thumb)

    def abrir_editor_capa(self):
        dados_ini, status_ini = self._coletar_dados_capa_combinados()
        topo_pai = self.root.winfo_toplevel()

        win = tk.Toplevel(topo_pai)
        win.withdraw()
        win.title("Editor de Capa do Kit — Pré-visualização em Tempo Real")
        posicionar_janela(win, 1220, 750, pai=topo_pai)
        win.minsize(980, 620)
        win.configure(bg=TEMA["bg_app"])
        win.transient(topo_pai)

        var_id = tk.StringVar(value=dados_ini["id_kit"])
        var_data = tk.StringVar(value=dados_ini["data"])
        var_segmento = tk.StringVar(value=dados_ini["segmento"])
        var_rod = tk.StringVar(value=dados_ini["rodovia"] if dados_ini["rodovia"] in ("SP-280", "SP-255") else "SP-280")
        var_turno = tk.StringVar(value=dados_ini["turno"] if dados_ini["turno"] in ("DIURNO", "NOTURNO") else "DIURNO")
        var_logo_esq = tk.StringVar(value=dados_ini.get("logo_esq", ""))
        var_logo_dir = tk.StringVar(value=dados_ini.get("logo_dir", ""))

        eq_ini = (dados_ini["equipe"] or "RODRIGO").upper()
        var_eq_radio = tk.StringVar(value=eq_ini if eq_ini in EQUIPES_PADRAO else "__OUTRA__")
        var_eq_outra = tk.StringVar(value="" if eq_ini in EQUIPES_PADRAO else eq_ini)

        var_ausente = tk.StringVar(value=self.app.ausente_padrao)
        vars_ensaios = {
            chave: tk.StringVar(value=status_ini.get(chave, "NA"))
            for _, itens_sec in SECOES_CAPA
            for chave, _ in itens_sec
        }
        estado_preview = {"job_id": None}

        barra_topo = tk.Frame(win, bg=TEMA["bg_header"], pady=11, padx=18)
        barra_topo.pack(fill=tk.X)
        tk.Label(barra_topo, text="📝  EDITOR DE CAPA DO KIT", bg=TEMA["bg_header"], fg="white", font=("Segoe UI", 11, "bold")).pack(side=tk.LEFT)
        tk.Label(barra_topo, text="Geração nativa em PDF • Pré-visualização em tempo real", bg=TEMA["bg_header"], fg=TEMA["text_secondary"], font=("Segoe UI", 9)).pack(side=tk.LEFT, padx=(14, 0))

        corpo = tk.Frame(win, bg=TEMA["bg_app"])
        corpo.pack(fill=tk.BOTH, expand=True, padx=14, pady=12)

        col_esq_wrap = tk.Frame(corpo, bg=TEMA["bg_app"], width=600)
        col_esq_wrap.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 12))

        canvas_form = tk.Canvas(col_esq_wrap, bg=TEMA["bg_app"], highlightthickness=0, bd=0)
        frame_form = tk.Frame(canvas_form, bg=TEMA["bg_app"])
        ctrl_form = vincular_scroll_canvas(win, canvas_form, frame_interno=frame_form)
        scroll_form = tk.Scrollbar(col_esq_wrap, orient=tk.VERTICAL, command=ctrl_form.comando_scrollbar)
        frame_form.bind("<Configure>", lambda e: ctrl_form.agendar_scrollregion())
        form_win_id = canvas_form.create_window((0, 0), window=frame_form, anchor="nw")
        canvas_form.bind(
            "<Configure>",
            lambda e: (canvas_form.itemconfig(form_win_id, width=e.width), ctrl_form.agendar_scrollregion()),
        )
        canvas_form.configure(yscrollcommand=scroll_form.set)
        canvas_form.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_form.pack(side=tk.RIGHT, fill=tk.Y)

        col_dir = tk.Frame(
            corpo, bg=TEMA["bg_sidebar"], width=465, padx=14, pady=12,
            highlightbackground=TEMA["border"], highlightthickness=1
        )
        col_dir.pack(side=tk.RIGHT, fill=tk.BOTH)
        col_dir.pack_propagate(False)

        topo_prev = tk.Frame(col_dir, bg=TEMA["bg_sidebar"])
        topo_prev.pack(fill=tk.X, pady=(0, 8))
        tk.Label(topo_prev, text="PRÉ-VISUALIZAÇÃO (A4)", bg=TEMA["bg_sidebar"], fg=TEMA["text_primary"], font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        lbl_nome_prev = tk.Label(topo_prev, text="", bg=TEMA["bg_sidebar"], fg=TEMA["teal"], font=("Segoe UI", 8, "bold"))
        lbl_nome_prev.pack(side=tk.RIGHT)

        lbl_preview_img = tk.Label(col_dir, bg=TEMA["bg_header"], text="Gerando pré-visualização...", fg=TEMA["text_secondary"])
        lbl_preview_img.pack(fill=tk.BOTH, expand=True)

        def coletar_formulario():
            eq_atual = var_eq_outra.get().strip().upper() if var_eq_radio.get() == "__OUTRA__" else var_eq_radio.get().strip().upper()
            return (
                {
                    "id_kit": var_id.get().strip(),
                    "data": var_data.get().strip(),
                    "segmento": var_segmento.get().strip(),
                    "rodovia": var_rod.get().strip(),
                    "turno": var_turno.get().strip(),
                    "equipe": eq_atual,
                    "observacoes": txt_obs.get("1.0", tk.END).strip(),
                    "logo_esq": var_logo_esq.get().strip(),
                    "logo_dir": var_logo_dir.get().strip(),
                },
                {k: v.get() for k, v in vars_ensaios.items()},
            )

        def atualizar_preview_agora():
            estado_preview["job_id"] = None
            if not win.winfo_exists():
                return
            dados_f, status_f = coletar_formulario()
            lbl_nome_prev.config(
                text=_montar_nome_arquivo_kit(dados_f["id_kit"], dados_f["data"], dados_f["equipe"], dados_f["rodovia"])
            )
            try:
                doc_prev = criar_documento_capa_pdf(dados_f, status_f)
                pix = doc_prev[0].get_pixmap(matrix=fitz.Matrix(1.2, 1.2))
                doc_prev.close()

                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                img.thumbnail((max(340, col_dir.winfo_width() - 32), max(460, col_dir.winfo_height() - 60)), _RESAMPLE_LANCZOS)
                foto = ImageTk.PhotoImage(img)
                win._preview_foto = foto
                lbl_preview_img.config(image=foto, text="")
            except Exception as e:
                lbl_preview_img.config(text=f"Erro na pré-visualização:\n{e}", image="")

        def agendar_preview(*_):
            if estado_preview["job_id"]:
                with suppress(Exception):
                    win.after_cancel(estado_preview["job_id"])
            estado_preview["job_id"] = win.after(140, atualizar_preview_agora)

        def sincronizar_obs_com_taxa():
            taxa_na = vars_ensaios[CHAVE_TAXA_CAPA].get() == "NA"
            obs_atual = txt_obs.get("1.0", tk.END).strip()
            if taxa_na and not obs_atual:
                txt_obs.delete("1.0", tk.END)
                txt_obs.insert("1.0", OBS_PADRAO_CAPA)
            elif not taxa_na and obs_atual == OBS_PADRAO_CAPA:
                txt_obs.delete("1.0", tk.END)
            agendar_preview()

        def criar_card_secao(titulo_card):
            outer = tk.Frame(frame_form, bg=TEMA["bg_card"], highlightbackground=TEMA["border"], highlightthickness=1, padx=14, pady=11)
            outer.pack(fill=tk.X, pady=(0, 10), padx=2)
            tk.Label(outer, text=titulo_card, bg=TEMA["bg_card"], fg=TEMA["teal"], font=("Segoe UI", 9, "bold"), anchor="w").pack(fill=tk.X, pady=(0, 8))
            return outer

        estilo_entry = {
            "bg": TEMA["bg_input"], "fg": TEMA["text_primary"], "insertbackground": TEMA["text_primary"],
            "relief": tk.FLAT, "highlightthickness": 1, "highlightbackground": TEMA["border_strong"],
            "highlightcolor": TEMA["blue"],
        }
        estilo_radio = {
            "bg": TEMA["bg_card"], "activebackground": TEMA["bg_card"],
            "fg": TEMA["text_primary"], "activeforeground": TEMA["text_primary"],
            "selectcolor": TEMA["bg_input"], "font": ("Segoe UI", 9, "bold"), "cursor": "hand2",
        }

        # BLOCO 0: LOGOS
        card_logos = criar_card_secao("LOGOS DO CABEÇALHO (OPCIONAL)")

        def _texto_logo(caminho):
            return os.path.basename(caminho) if (caminho and os.path.isfile(caminho)) else "Padrão vetorial embutido"

        def _selecionar_logo(var_alvo, lbl_alvo, titulo_dlg):
            arq = filedialog.askopenfilename(parent=win, title=titulo_dlg, filetypes=[("Imagens", "*.png *.jpg *.jpeg *.bmp *.webp")])
            if arq:
                var_alvo.set(arq)
                lbl_alvo.config(text=_texto_logo(arq), fg=TEMA["teal"])
                agendar_preview()

        def _limpar_logo(var_alvo, lbl_alvo):
            var_alvo.set("")
            lbl_alvo.config(text="Padrão vetorial embutido", fg=TEMA["text_muted"])
            agendar_preview()

        for rotulo_l, var_l, tit_l in (
            ("Logo Esquerda:", var_logo_esq, "Selecionar Logo Esquerda (Neovia)"),
            ("Logo Direita:", var_logo_dir, "Selecionar Logo Direita (Motiva / SPVias)"),
        ):
            lin_l = tk.Frame(card_logos, bg=TEMA["bg_card"])
            lin_l.pack(fill=tk.X, pady=(0, 5))
            tk.Label(lin_l, text=rotulo_l, bg=TEMA["bg_card"], fg=TEMA["text_primary"], font=("Segoe UI", 9, "bold"), width=14, anchor="w").pack(side=tk.LEFT)
            lbl_l = tk.Label(
                lin_l, text=_texto_logo(var_l.get()), bg=TEMA["bg_input"],
                fg=TEMA["teal"] if os.path.isfile(var_l.get()) else TEMA["text_muted"],
                font=("Segoe UI", 8), anchor="w", padx=8, pady=4,
            )
            lbl_l.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))
            criar_botao(lin_l, "Selecionar...", lambda v=var_l, l=lbl_l, t=tit_l: _selecionar_logo(v, l, t), TEMA["blue_btn"], "#FFFFFF", TEMA["blue_hover"], padx=9, pady=4, font_size=8).pack(side=tk.LEFT, padx=(0, 4))
            criar_botao(lin_l, "Padrão", lambda v=var_l, l=lbl_l: _limpar_logo(v, l), TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], padx=9, pady=4, font_size=8).pack(side=tk.LEFT)

        # BLOCO 1: IDENTIFICAÇÃO
        card_id = criar_card_secao("1. IDENTIFICAÇÃO E SEGMENTO")
        lin1 = tk.Frame(card_id, bg=TEMA["bg_card"])
        lin1.pack(fill=tk.X, pady=(0, 6))
        tk.Label(lin1, text="Nº do Kit (ID):", bg=TEMA["bg_card"], fg=TEMA["text_primary"], font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)

        def ajustar_id(delta):
            atual = var_id.get().strip()
            base_id = atual if atual.isdigit() else self.app.ultimo_id_kit
            if base_id.isdigit():
                var_id.set(sugerir_proximo_id(base_id, delta))

        criar_botao(lin1, "−", lambda: ajustar_id(-1), TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], padx=8, pady=3).pack(side=tk.LEFT, padx=(6, 2))
        tk.Entry(lin1, textvariable=var_id, width=9, font=("Segoe UI", 11, "bold"), justify="center", **estilo_entry).pack(side=tk.LEFT, padx=2, ipady=2)
        criar_botao(lin1, "+", lambda: ajustar_id(1), TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], padx=8, pady=3).pack(side=tk.LEFT, padx=(2, 6))

        tk.Label(lin1, text="Produção:", bg=TEMA["bg_card"], fg=TEMA["text_primary"], font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(8, 4))
        tk.Entry(lin1, textvariable=var_data, width=12, font=("Segoe UI", 10), justify="center", **estilo_entry).pack(side=tk.LEFT, ipady=2)
        criar_botao(lin1, "Hoje", lambda: var_data.set(date.today().strftime("%d/%m/%Y")), TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], padx=9, pady=4, font_size=8).pack(side=tk.LEFT, padx=(5, 0))

        origens_pasta = [
            rot for campo, rot in (("origem_id", "ID"), ("origem_data", "Data"), ("origem_equipe", "Equipe"))
            if dados_ini.get(campo) == "Nome da Pasta"
        ]
        if origens_pasta:
            tk.Label(card_id, text=f"✓ Carregado do nome da pasta: {', '.join(origens_pasta)}", bg=TEMA["bg_card"], fg=TEMA["green"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill=tk.X, pady=(0, 6))

        lin_seg_tit = tk.Frame(card_id, bg=TEMA["bg_card"])
        lin_seg_tit.pack(fill=tk.X)
        tk.Label(lin_seg_tit, text="Segmento Atuado:", bg=TEMA["bg_card"], fg=TEMA["text_primary"], font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        if dados_ini.get("origem_segmento"):
            tk.Label(lin_seg_tit, text=f"✓ Detectado via {dados_ini['origem_segmento']}", bg=TEMA["bg_card"], fg=TEMA["green"], font=("Segoe UI", 8, "bold")).pack(side=tk.RIGHT)

        tk.Entry(card_id, textvariable=var_segmento, font=("Segoe UI", 9), **estilo_entry).pack(fill=tk.X, pady=(4, 0), ipady=4)

        # BLOCO 2: RODOVIA, TURNO E EQUIPE
        card_op = criar_card_secao("2. RODOVIA, TURNO E EQUIPE")
        lin_rt = tk.Frame(card_op, bg=TEMA["bg_card"])
        lin_rt.pack(fill=tk.X, pady=(0, 6))

        tk.Label(lin_rt, text="Rodovia:", bg=TEMA["bg_card"], fg=TEMA["text_primary"], font=("Segoe UI", 9, "bold"), width=9, anchor="w").pack(side=tk.LEFT)
        for op_rod in ("SP-280", "SP-255"):
            tk.Radiobutton(lin_rt, text=op_rod, variable=var_rod, value=op_rod, **estilo_radio).pack(side=tk.LEFT, padx=(0, 12))

        tk.Label(lin_rt, text="|", bg=TEMA["bg_card"], fg=TEMA["border_strong"]).pack(side=tk.LEFT, padx=8)
        tk.Label(lin_rt, text="Turno:", bg=TEMA["bg_card"], fg=TEMA["text_primary"], font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(4, 6))
        for op_tur in ("DIURNO", "NOTURNO"):
            tk.Radiobutton(lin_rt, text=op_tur, variable=var_turno, value=op_tur, **estilo_radio).pack(side=tk.LEFT, padx=(0, 10))

        if dados_ini.get("origem_rodovia"):
            tk.Label(lin_rt, text=f"✓ {dados_ini['origem_rodovia']}", bg=TEMA["bg_card"], fg=TEMA["green"], font=("Segoe UI", 8, "bold")).pack(side=tk.RIGHT)

        lin_eq = tk.Frame(card_op, bg=TEMA["bg_card"])
        lin_eq.pack(fill=tk.X)
        tk.Label(lin_eq, text="Equipe:", bg=TEMA["bg_card"], fg=TEMA["text_primary"], font=("Segoe UI", 9, "bold"), width=9, anchor="w").pack(side=tk.LEFT)
        for nome_eq in EQUIPES_PADRAO:
            tk.Radiobutton(lin_eq, text=nome_eq, variable=var_eq_radio, value=nome_eq, **estilo_radio).pack(side=tk.LEFT, padx=(0, 10))
        tk.Radiobutton(lin_eq, text="Outra:", variable=var_eq_radio, value="__OUTRA__", **estilo_radio).pack(side=tk.LEFT, padx=(2, 2))
        ent_outra_eq = tk.Entry(lin_eq, textvariable=var_eq_outra, width=13, font=("Segoe UI", 9), **estilo_entry)
        ent_outra_eq.pack(side=tk.LEFT, ipady=2)
        ent_outra_eq.bind("<KeyRelease>", lambda e: (var_eq_radio.set("__OUTRA__"), agendar_preview()))

        if dados_ini.get("origem_equipe"):
            tk.Label(card_op, text=f"✓ Detectado via {dados_ini['origem_equipe']}", bg=TEMA["bg_card"], fg=TEMA["green"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill=tk.X, padx=(70, 0), pady=(3, 0))

        # BLOCO 3: ENSAIOS APRESENTADOS
        card_ens = criar_card_secao("3. ENSAIOS APRESENTADOS (S / N / NA)")
        barra_ens = tk.Frame(card_ens, bg=TEMA["bg_card"])
        barra_ens.pack(fill=tk.X, pady=(0, 8))

        def redetectar_tudo_dos_pdfs():
            novos_dados, novos_st = self._coletar_dados_capa_combinados(ignorar_manuais=True)
            if novos_dados["id_kit"]:
                var_id.set(novos_dados["id_kit"])
            if novos_dados["data"]:
                var_data.set(novos_dados["data"])
            if novos_dados["segmento"]:
                var_segmento.set(novos_dados["segmento"])
            var_rod.set(novos_dados["rodovia"])
            var_turno.set(novos_dados["turno"])
            eq_det = novos_dados["equipe"].upper()
            var_eq_radio.set(eq_det if eq_det in EQUIPES_PADRAO else "__OUTRA__")
            var_eq_outra.set("" if eq_det in EQUIPES_PADRAO else eq_det)
            for k, st_val in novos_st.items():
                if k in vars_ensaios:
                    vars_ensaios[k].set(st_val)
            sincronizar_obs_com_taxa()

        def aplicar_ausente_padrao(*_):
            self.app.ausente_padrao = var_ausente.get()
            novos_st = calcular_status_ensaios_capa(
                self.paginas, padrao_ausente=self.app.ausente_padrao, analise=self.obter_analise()
            )
            for k, st_val in novos_st.items():
                if k in vars_ensaios and vars_ensaios[k].get() != "S":
                    vars_ensaios[k].set(st_val)
            sincronizar_obs_com_taxa()

        def marcar_todos_s():
            for v in vars_ensaios.values():
                v.set("S")
            sincronizar_obs_com_taxa()

        criar_botao(barra_ens, "↻ Reler Pasta / PDFs", redetectar_tudo_dos_pdfs, TEMA["blue_btn"], "#FFFFFF", TEMA["blue_hover"], padx=10, pady=4, font_size=8).pack(side=tk.LEFT)
        criar_botao(barra_ens, "Marcar Todos S", marcar_todos_s, TEMA["green_soft"], TEMA["green"], TEMA["green_hover"], padx=9, pady=4, font_size=8).pack(side=tk.LEFT, padx=(6, 0))

        cb_aus = ttk.Combobox(barra_ens, textvariable=var_ausente, values=["NA", "N"], state="readonly", width=4, style="Dark.TCombobox", font=("Segoe UI", 8))
        cb_aus.pack(side=tk.RIGHT)
        cb_aus.bind("<<ComboboxSelected>>", aplicar_ausente_padrao)
        tk.Label(barra_ens, text="Ausentes como:", bg=TEMA["bg_card"], fg=TEMA["text_secondary"], font=("Segoe UI", 8, "bold")).pack(side=tk.RIGHT, padx=(0, 4))

        grid_ens = tk.Frame(card_ens, bg=TEMA["bg_card"])
        grid_ens.pack(fill=tk.X)
        grid_ens.columnconfigure(0, weight=1)

        row_idx = 0
        for tit_sec, itens_sec in SECOES_CAPA:
            faixa = tk.Frame(grid_ens, bg=TEMA["bg_section"], padx=8, pady=3)
            faixa.grid(row=row_idx, column=0, columnspan=4, sticky="ew", pady=(6, 2))
            tk.Label(faixa, text=tit_sec, bg=TEMA["bg_section"], fg=TEMA["teal"], font=("Segoe UI", 8, "bold"), anchor="w").pack(side=tk.LEFT)
            if row_idx == 0:
                for col_txt in ("NA", "N", "S"):
                    tk.Label(faixa, text=col_txt, bg=TEMA["bg_section"], fg=TEMA["text_secondary"], font=("Segoe UI", 8, "bold"), width=4).pack(side=tk.RIGHT)
            row_idx += 1

            for chave, rotulo_item in itens_sec:
                tk.Label(grid_ens, text=rotulo_item, bg=TEMA["bg_card"], fg=TEMA["text_primary"], font=("Segoe UI", 8), anchor="w").grid(row=row_idx, column=0, sticky="w", padx=(6, 4), pady=1)
                v_item = vars_ensaios[chave]
                cmd_radio = sincronizar_obs_com_taxa if chave == CHAVE_TAXA_CAPA else agendar_preview
                for c_idx, val_st in enumerate(("S", "N", "NA"), start=1):
                    tk.Radiobutton(
                        grid_ens, text=val_st, variable=v_item, value=val_st,
                        bg=TEMA["bg_card"], activebackground=TEMA["bg_card"],
                        fg=TEMA["text_primary"], activeforeground=TEMA["text_primary"],
                        selectcolor=TEMA["bg_input"], font=("Segoe UI", 7, "bold"),
                        cursor="hand2", command=cmd_radio,
                    ).grid(row=row_idx, column=c_idx, padx=2, pady=1)
                row_idx += 1

        # BLOCO 4: OBSERVAÇÕES
        card_obs = criar_card_secao("4. OBSERVAÇÕES")
        lin_obs_btn = tk.Frame(card_obs, bg=TEMA["bg_card"])
        lin_obs_btn.pack(fill=tk.X, pady=(0, 5))
        tk.Label(lin_obs_btn, text='Automático quando Taxa = "NA":', bg=TEMA["bg_card"], fg=TEMA["text_secondary"], font=("Segoe UI", 8)).pack(side=tk.LEFT)
        criar_botao(lin_obs_btn, "Limpar", lambda: (txt_obs.delete("1.0", tk.END), agendar_preview()), TEMA["btn_dark"], TEMA["text_secondary"], TEMA["btn_dark_hover"], padx=8, pady=3, font_size=8).pack(side=tk.RIGHT, padx=(4, 0))
        criar_botao(lin_obs_btn, "Texto Padrão", lambda: (txt_obs.delete("1.0", tk.END), txt_obs.insert("1.0", OBS_PADRAO_CAPA), agendar_preview()), TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], padx=8, pady=3, font_size=8).pack(side=tk.RIGHT)

        txt_obs = tk.Text(
            card_obs, height=4, font=("Segoe UI", 9), wrap=tk.WORD,
            bg=TEMA["bg_input"], fg=TEMA["text_primary"], insertbackground=TEMA["text_primary"],
            relief=tk.FLAT, highlightthickness=1, highlightbackground=TEMA["border_strong"]
        )
        txt_obs.pack(fill=tk.X)
        txt_obs.insert("1.0", dados_ini["observacoes"])
        txt_obs.bind("<KeyRelease>", agendar_preview)

        for v_trace in (var_id, var_data, var_segmento, var_rod, var_turno, var_eq_radio):
            v_trace.trace_add("write", agendar_preview)

        win.bind("<Escape>", lambda e: win.destroy())

        tk.Frame(win, bg=TEMA["border"], height=1).pack(fill=tk.X)
        rod_btn = tk.Frame(win, bg=TEMA["bg_toolbar"], pady=10, padx=18)
        rod_btn.pack(fill=tk.X)

        def salvar_capa_avulsa():
            dados_f, status_f = coletar_formulario()
            destino = filedialog.asksaveasfilename(
                parent=win, title="Salvar somente a Capa como PDF...", defaultextension=".pdf",
                initialdir=self.pasta_origem or None,
                initialfile=f"01 CAPA RESUMO KIT-{dados_f['id_kit'] or 'NOVO'}.pdf",
                filetypes=[("Arquivos PDF", "*.pdf")],
            )
            if not destino:
                return
            try:
                doc_avulso = criar_documento_capa_pdf(dados_f, status_f)
                doc_avulso.save(destino, deflate=True)
                doc_avulso.close()
                messagebox.showinfo("Sucesso", f"Capa salva em:\n{destino}", parent=win)
            except Exception as e:
                messagebox.showerror("Erro", f"Não foi possível salvar a capa:\n{e}", parent=win)

        def confirmar_capa():
            dados_f, status_f = coletar_formulario()
            self.capa_dados_manuais = dict(dados_f)
            self.capa_status_manuais = dict(status_f)
            self.capa_removida_pelo_usuario = False
            self.salvo_recentemente = False

            self.app.ausente_padrao = var_ausente.get()
            self.app.logo_esq = dados_f["logo_esq"]
            self.app.logo_dir = dados_f["logo_dir"]
            self.app._persistir_config()

            try:
                self._inserir_capa_nativa_no_kit(dados_f, status_f, gerar_thumb=True)
                self.renderizar_grade(forcar=True, manter_scroll=True)
                self.salvar_estado_local()
                win.destroy()
                self.lbl_status.config(text=f"Capa KIT-{dados_f['id_kit'] or '---'} aplicada e salva.")
            except Exception as e:
                messagebox.showerror("Erro ao gerar capa", str(e), parent=win)

        criar_botao(rod_btn, "💾 Salvar Capa Separada (.pdf)", salvar_capa_avulsa, TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], padx=13, pady=7).pack(side=tk.LEFT)
        criar_botao(rod_btn, "Cancelar", win.destroy, TEMA["btn_dark"], TEMA["text_secondary"], TEMA["btn_dark_hover"], padx=15, pady=7).pack(side=tk.RIGHT, padx=(8, 0))
        criar_botao(rod_btn, "✔ Aplicar Capa no Kit", confirmar_capa, TEMA["green_btn"], "#FFFFFF", TEMA["green_hover"], padx=18, pady=7, font_size=9, bold=True).pack(side=tk.RIGHT)

        win.update_idletasks()
        win.deiconify()
        win.lift()
        win.focus_force()
        win.grab_set()
        win.after(80, atualizar_preview_agora)

# === FIM DA PARTE 2 DE 4 — COLE A PARTE 3 LOGO ABAIXO ===
# === INÍCIO DA PARTE 3 DE 4 ===

    # =========================================================================
    # MINIATURAS SOB DEMANDA (LAZY), CÓPIA AUTOMÁTICA E ATUALIZAÇÃO DA PASTA
    # =========================================================================
    def _obter_pil_rotacionada(self, item):
        rot = item["rotacao"] % 360
        img = item["pil_img_orig"]
        return img.rotate(-rot, expand=True) if rot else img.copy()

    def _obter_thumb(self, item):
        rot = item["rotacao"] % 360
        chave = (rot, self.thumb_dim)
        cache_t = item.get("thumb_cache")
        if cache_t is None:
            cache_t = {}
            item["thumb_cache"] = cache_t
        foto = cache_t.get(chave)
        if foto is None:
            img = self._obter_pil_rotacionada(item)
            img.thumbnail(self.thumb_dim, _RESAMPLE_LANCZOS)
            foto = ImageTk.PhotoImage(img)
            cache_t[chave] = foto
        item["thumb"] = foto
        item["thumb_dim"] = self.thumb_dim
        return foto

    def alterar_tamanho_miniaturas(self, delta):
        novo_idx = self.nivel_thumb_idx + delta
        if 0 <= novo_idx < len(self.niveis_thumb):
            self.nivel_thumb_idx = novo_idx
            for item in self.paginas:
                item["thumb"] = None
                cache_t = item.get("thumb_cache")
                if isinstance(cache_t, dict):
                    cache_t.clear()
            self.colunas_atuais = max(1, (self.largura_canvas_atual - 20) // self.largura_card)
            self.renderizar_grade(forcar=True, manter_scroll=True)

    def _copiar_pdf_para_pasta_kit(self, caminho_origem):
        if not self.pasta_origem or not os.path.isdir(self.pasta_origem):
            return caminho_origem, False

        origem_abs = os.path.abspath(caminho_origem)
        pasta_abs = os.path.abspath(self.pasta_origem)
        if normalizar_caminho(os.path.dirname(origem_abs)) == normalizar_caminho(pasta_abs):
            return origem_abs, False

        base, ext = os.path.splitext(os.path.basename(origem_abs))
        destino = os.path.join(pasta_abs, f"{base}{ext}")
        contador = 2
        while os.path.exists(destino):
            destino = os.path.join(pasta_abs, f"{base}_{contador}{ext}")
            contador += 1

        shutil.copy2(origem_abs, destino)
        return destino, True

    def adicionar_pdfs(self):
        arquivos = filedialog.askopenfilenames(
            title="Selecione os arquivos PDF para adicionar ao Kit",
            initialdir=self.pasta_origem or None,
            filetypes=[("Arquivos PDF", "*.pdf")],
        )
        if not arquivos:
            return

        if not self.pasta_origem or not os.path.isdir(self.pasta_origem):
            pasta_escolhida = filedialog.askdirectory(
                title="Selecione a pasta do Kit onde as cópias serão salvas (Cancelar usa a pasta original)",
                initialdir=os.path.dirname(arquivos[0]),
            )
            self.pasta_origem = pasta_escolhida or os.path.dirname(arquivos[0])
            self.meta_pasta = extrair_metadados_nome_pasta(self.pasta_origem)
            self._invalidar_cache()

        novas = []
        copiados = 0

        for caminho in arquivos:
            try:
                caminho_uso, foi_copiado = self._copiar_pdf_para_pasta_kit(caminho)
                if foi_copiado:
                    copiados += 1
            except OSError as e:
                messagebox.showerror(
                    "Erro ao copiar arquivo",
                    f"Não foi possível copiar '{os.path.basename(caminho)}' para a pasta do kit:\n{e}\n\n"
                    "O arquivo será carregado do local original.",
                    parent=self.root.winfo_toplevel(),
                )
                caminho_uso = caminho

            chave = self._chave_arquivo(caminho_uso)
            self.arquivos_ignorados.discard(os.path.basename(caminho_uso).lower())
            self.paginas_removidas = {(a, n) for (a, n) in self.paginas_removidas if a != chave}

            ja_carregadas = {
                int(p["num_pagina"])
                for p in self.paginas
                if not p.get("gerada_auto") and self._chave_arquivo(p["caminho"]) == chave
            }
            pags_doc = [
                p for p in self._processar_pdf_em_lista(caminho_uso, gerar_thumb=False)
                if int(p["num_pagina"]) not in ja_carregadas
            ]
            novas.extend(pags_doc)
            with suppress(OSError):
                self.arquivos_mtime[chave] = os.path.getmtime(caminho_uso)

        self._inserir_novas_paginas(novas)
        self.salvo_recentemente = False
        self._finalizar_carga_e_salvar(renderizar_agora=True)

        self.lbl_status.config(
            text=f"{copiados} documento(s) copiado(s) para a pasta do kit e identificado(s)."
            if copiados
            else f"{len(arquivos)} documento(s) adicionado(s) ao kit."
        )

    def adicionar_pasta(self):
        pasta = filedialog.askdirectory(
            title="Selecione a pasta com os PDFs do Kit",
            initialdir=self.pasta_origem or None,
        )
        if not pasta:
            return

        # Evita abrir a mesma pasta em duas abas diferentes
        aba_existente = self.app.encontrar_aba_por_pasta(pasta, ignorar_aba=self)
        if aba_existente is not None:
            self.app.selecionar_aba(aba_existente)
            aba_existente.lbl_status.config(
                text=f"Este kit já estava aberto na aba '{aba_existente.obter_titulo_aba()}' (duplicidade evitada)."
            )
            return

        self.carregar_pasta(pasta, exibir_aviso_vazio=True, renderizar_agora=True)

    def _inserir_novas_paginas(self, novas_paginas):
        for nova in novas_paginas:
            pos_ins = len(self.paginas)
            chave_nova = (obter_ordem_grupo(nova["ordem"]), nova["sub_ordem"])
            for idx, p in enumerate(self.paginas):
                if (obter_ordem_grupo(p["ordem"]), p["sub_ordem"]) > chave_nova:
                    pos_ins = idx
                    break
            self.paginas.insert(pos_ins, nova)
        self._invalidar_cache()

    def _finalizar_carga_e_salvar(self, renderizar_agora=True):
        if self._tem_capa_externa():
            self.paginas = [p for p in self.paginas if not (p["ordem"] == 1 and p.get("gerada_auto"))]
            self._invalidar_cache()
        else:
            self._gerar_ou_atualizar_capa_automatica(gerar_thumb=False)
        self.renderizar_grade(forcar=renderizar_agora, manter_scroll=True)
        self.salvar_estado_local()

    def carregar_pasta(self, pasta, exibir_aviso_vazio=False, renderizar_agora=True):
        if not pasta or not os.path.isdir(pasta):
            return 0

        self._carregando_estado = True
        estado = None
        restauradas = []
        novas = []
        arquivos_info = []
        teve_mudanca = False

        try:
            self.pasta_origem = pasta
            self.meta_pasta = extrair_metadados_nome_pasta(pasta)
            self._liberar_imagens_paginas()
            self.paginas.clear()
            self.contador_docs = 0
            self.indice_selecionado = None
            self.indices_selecionados.clear()
            self.ordem_ativa_sidebar = None
            self.arquivos_mtime.clear()
            self.paginas_removidas.clear()
            self.arquivos_ignorados.clear()
            self.capa_dados_manuais.clear()
            self.capa_status_manuais.clear()
            self.capa_removida_pelo_usuario = False
            self.ultimo_arquivo_salvo = ""
            self.salvo_recentemente = False
            self.var_compactacao_diario.set(COMPACTACAO_PADRAO)
            self._ultimo_estado_config = None
            self._invalidar_cache()

            estado = carregar_estado_pasta_kit(pasta)
            mapa_salvas = {}
            mtimes_salvos = {}
            estava_salvo = False

            if estado:
                mapa_salvas, mtimes_salvos, estava_salvo = self._aplicar_config_estado(estado)
                self._ultimo_estado_config = estado

            arquivos_info = listar_pdfs_pasta(pasta, self.arquivos_ignorados)
            total = len(arquivos_info)
            ultimo_flush = 0.0

            for i, (nome_arq, caminho, mtime) in enumerate(arquivos_info, start=1):
                if renderizar_agora:
                    agora = time.monotonic()
                    if agora - ultimo_flush >= 0.08 or i == total:
                        self.lbl_status.config(text=f"Carregando ({i}/{total}): {nome_arq}...")
                        self.root.update_idletasks()
                        ultimo_flush = agora

                chave_arq = nome_arq.lower()
                self.arquivos_mtime[chave_arq] = mtime

                for item in self._processar_pdf_em_lista(caminho, gerar_thumb=False):
                    chave_pag = (chave_arq, int(item["num_pagina"]))
                    if chave_pag in self.paginas_removidas:
                        continue
                    if chave_pag in mapa_salvas:
                        pos_idx, cfg = mapa_salvas[chave_pag]
                        item["ordem"] = int(cfg.get("ordem", item["ordem"]))
                        item["sub_ordem"] = int(cfg.get("sub_ordem", item["sub_ordem"]))
                        item["criterio"] = str(cfg.get("criterio", item["criterio"]))
                        item["eh_capa"] = bool(cfg.get("eh_capa", item["eh_capa"]))
                        item["rotacao"] = int(cfg.get("rotacao", item["rotacao"])) % 360
                        restauradas.append((pos_idx, item))
                    else:
                        novas.append(item)

            if restauradas:
                restauradas.sort(key=lambda x: x[0])
                self.paginas = [item for _, item in restauradas]
                if novas:
                    self._inserir_novas_paginas(novas)
            else:
                self.paginas = novas
                self.paginas.sort(key=lambda p: (p["ordem"], p["sub_ordem"], p["doc_id"], p["num_pagina"]))

            self._invalidar_cache()

            if self._tem_capa_externa():
                self.paginas = [p for p in self.paginas if not (p["ordem"] == 1 and p.get("gerada_auto"))]
                self._invalidar_cache()
            else:
                self._gerar_ou_atualizar_capa_automatica(gerar_thumb=False)

            teve_mudanca = bool(novas)
            if not teve_mudanca and mtimes_salvos:
                if set(mtimes_salvos.keys()) != set(self.arquivos_mtime.keys()):
                    teve_mudanca = True
                else:
                    for k_mt, v_mt in mtimes_salvos.items():
                        if abs(self.arquivos_mtime.get(k_mt, 0.0) - float(v_mt)) > 0.5:
                            teve_mudanca = True
                            break

            self.salvo_recentemente = bool(estava_salvo and not teve_mudanca)
        finally:
            self._carregando_estado = False

        self.renderizar_grade(forcar=renderizar_agora, manter_scroll=False)
        if estado is None or teve_mudanca:
            self.salvar_estado_local()

        if self.salvo_recentemente:
            nome_salvo = os.path.basename(self.ultimo_arquivo_salvo) if self.ultimo_arquivo_salvo else "PDF salvo"
            self.lbl_status.config(text=f"✔ Kit já salvo anteriormente ({nome_salvo}) — edições restauradas.")
        elif not arquivos_info:
            if exibir_aviso_vazio:
                messagebox.showinfo(
                    "Pasta vazia",
                    "Nenhum PDF encontrado na pasta ainda.\n"
                    "A Capa Automática já foi gerada com os dados do nome da pasta.",
                    parent=self.root.winfo_toplevel(),
                )
            self.lbl_status.config(text="Pasta vazia vinculada — Capa Automática gerada com os dados do nome da pasta.")
        elif estado and restauradas:
            extra_novas = f" (+{len(novas)} página(s) nova(s))" if novas else ""
            self.lbl_status.config(text=f"Alterações anteriores restauradas de {NOME_ARQUIVO_CONFIG_KIT}{extra_novas}.")

        return len(arquivos_info)

    def atualizar_arquivos_pasta(self):
        if not self.pasta_origem or not os.path.isdir(self.pasta_origem):
            messagebox.showinfo(
                "Atualizar Pasta",
                "Nenhuma pasta vinculada a este kit ainda.\nUse '📁 Carregar' para carregar a pasta do kit primeiro.",
                parent=self.root.winfo_toplevel(),
            )
            return

        # 1. Lê o .kit_config.json do disco antes de qualquer gravação para capturar edições de outro PC
        estado_disco = carregar_estado_pasta_kit(self.pasta_origem)
        config_alterada = (
            estado_disco is not None
            and estado_disco != self._ultimo_estado_config
        )

        if config_alterada:
            if self._job_salvar_estado:
                with suppress(Exception):
                    self.root.after_cancel(self._job_salvar_estado)
                self._job_salvar_estado = None
        elif self._job_salvar_estado is not None:
            self.salvar_estado_local()
            estado_disco = self._ultimo_estado_config

        antigas_removidas = set(self.paginas_removidas)
        mapa_salvas = {}
        mtimes_config = {}
        estava_salvo_config = self.salvo_recentemente

        if config_alterada:
            self._carregando_estado = True
            try:
                mapa_salvas, mtimes_config, estava_salvo_config = self._aplicar_config_estado(estado_disco)
            finally:
                self._carregando_estado = False

        # 2. Varre os PDFs da pasta (já respeitando arquivos_ignorados vindos da config)
        arquivos_disco = listar_pdfs_pasta(self.pasta_origem, self.arquivos_ignorados)
        mapa_disco = {nome.lower(): (caminho, mtime) for nome, caminho, mtime in arquivos_disco}

        # Remove páginas de arquivos apagados da pasta ou adicionados aos ignorados
        arqs_removidos = set(self.arquivos_mtime.keys()) - set(mapa_disco.keys())
        qtd_removidos = len(arqs_removidos)
        if arqs_removidos:
            self.paginas = [
                p for p in self.paginas
                if p.get("gerada_auto") or self._chave_arquivo(p["caminho"]) not in arqs_removidos
            ]
            for ch in arqs_removidos:
                self.arquivos_mtime.pop(ch, None)
            if not config_alterada:
                self.paginas_removidas = {
                    (a, n) for (a, n) in self.paginas_removidas if a not in arqs_removidos
                }

        # Se houve atualização externa na config, remove páginas que foram removidas no outro PC
        if config_alterada:
            self.paginas = [
                p for p in self.paginas
                if p.get("gerada_auto")
                or (
                    self._chave_arquivo(p["caminho"]) not in self.arquivos_ignorados
                    and (self._chave_arquivo(p["caminho"]), int(p["num_pagina"])) not in self.paginas_removidas
                )
            ]

        # 3. Separa PDFs novos, modificados no disco e arquivos que tiveram páginas restauradas pela config
        arqs_novos = []
        arqs_modificados = []
        arqs_restaurados = []

        chaves_em_memoria = {
            (self._chave_arquivo(p["caminho"]), int(p["num_pagina"]))
            for p in self.paginas
            if not p.get("gerada_auto")
        }
        arqs_com_pag_restaurada = set()
        if config_alterada:
            for ch_r, _np in (antigas_removidas - self.paginas_removidas):
                arqs_com_pag_restaurada.add(ch_r)
            for ch_s, np_s in mapa_salvas:
                if (ch_s, np_s) not in chaves_em_memoria and (ch_s, np_s) not in self.paginas_removidas:
                    arqs_com_pag_restaurada.add(ch_s)

        for chave, (caminho, mtime_atual) in mapa_disco.items():
            if chave not in self.arquivos_mtime:
                arqs_novos.append((chave, caminho, mtime_atual))
            elif abs(mtime_atual - self.arquivos_mtime[chave]) > 0.5:
                arqs_modificados.append((chave, caminho, mtime_atual))
            elif chave in arqs_com_pag_restaurada:
                arqs_restaurados.append((chave, caminho, mtime_atual))

        if not config_alterada and not arqs_removidos and not arqs_novos and not arqs_modificados:
            self.lbl_status.config(
                text="Pasta já está atualizada — nenhuma alteração em documentos ou configurações encontrada."
            )
            return

        novas_paginas = []

        # 4. Reprocessa apenas PDFs modificados no disco
        for chave, caminho, mtime_atual in arqs_modificados:
            antigas_arq = {
                int(p["num_pagina"]): p
                for p in self.paginas
                if not p.get("gerada_auto") and self._chave_arquivo(p["caminho"]) == chave
            }
            self.paginas = [
                p for p in self.paginas
                if p.get("gerada_auto") or self._chave_arquivo(p["caminho"]) != chave
            ]
            if not config_alterada:
                self.paginas_removidas = {(a, n) for (a, n) in self.paginas_removidas if a != chave}
            self.arquivos_mtime[chave] = mtime_atual

            for item in self._processar_pdf_em_lista(caminho, gerar_thumb=False):
                chave_pag = (chave, int(item["num_pagina"]))
                if chave_pag in self.paginas_removidas:
                    continue
                if not config_alterada:
                    ant = antigas_arq.get(int(item["num_pagina"]))
                    if ant:
                        item["ordem"] = ant["ordem"]
                        item["sub_ordem"] = ant["sub_ordem"]
                        item["criterio"] = ant["criterio"]
                        item["eh_capa"] = ant["eh_capa"]
                        item["rotacao"] = ant["rotacao"]
                novas_paginas.append(item)

        # 5. Restaura somente páginas faltantes (sem recarregar páginas já em memória)
        for chave, caminho, _mtime_atual in arqs_restaurados:
            ja_carregadas = {
                int(p["num_pagina"])
                for p in self.paginas
                if not p.get("gerada_auto") and self._chave_arquivo(p["caminho"]) == chave
            }
            for item in self._processar_pdf_em_lista(caminho, gerar_thumb=False):
                np_i = int(item["num_pagina"])
                if np_i in ja_carregadas or (chave, np_i) in self.paginas_removidas:
                    continue
                novas_paginas.append(item)

        # 6. Processa apenas PDFs novos adicionados na pasta
        ultimo_flush = 0.0
        total_novos = len(arqs_novos)
        for i, (chave, caminho, mtime_atual) in enumerate(arqs_novos, start=1):
            agora = time.monotonic()
            if agora - ultimo_flush >= 0.08 or i == total_novos:
                self.lbl_status.config(
                    text=f"Identificando novo documento ({i}/{total_novos}): {os.path.basename(caminho)}..."
                )
                self.root.update_idletasks()
                ultimo_flush = agora
            self.arquivos_mtime[chave] = mtime_atual
            for item in self._processar_pdf_em_lista(caminho, gerar_thumb=False):
                if (chave, int(item["num_pagina"])) in self.paginas_removidas:
                    continue
                novas_paginas.append(item)

        # 7. Aplica ordem/rotação/classificação da config sem reler os PDFs inalterados
        sem_cfg = []
        if config_alterada:
            pags_reais = [p for p in self.paginas if not p.get("gerada_auto")] + novas_paginas
            ordenadas_cfg = []
            for item in pags_reais:
                chave_pag = (self._chave_arquivo(item["caminho"]), int(item["num_pagina"]))
                if chave_pag in mapa_salvas:
                    pos_idx, cfg = mapa_salvas[chave_pag]
                    nova_rot = int(cfg.get("rotacao", item["rotacao"])) % 360
                    if nova_rot != item["rotacao"]:
                        item["rotacao"] = nova_rot
                        item["thumb"] = None
                    item["ordem"] = int(cfg.get("ordem", item["ordem"]))
                    item["sub_ordem"] = int(cfg.get("sub_ordem", item["sub_ordem"]))
                    item["criterio"] = str(cfg.get("criterio", item["criterio"]))
                    item["eh_capa"] = bool(cfg.get("eh_capa", item["eh_capa"]))
                    ordenadas_cfg.append((pos_idx, item))
                else:
                    sem_cfg.append(item)

            ordenadas_cfg.sort(key=lambda x: x[0])
            self.paginas = [item for _, item in ordenadas_cfg]
            if sem_cfg:
                sem_cfg.sort(key=lambda p: (p["ordem"], p["sub_ordem"], p["doc_id"], p["num_pagina"]))
                self._inserir_novas_paginas(sem_cfg)
            else:
                self._invalidar_cache()
        else:
            if novas_paginas:
                self._inserir_novas_paginas(novas_paginas)
            else:
                self._invalidar_cache()

        # 8. Atualiza ou remove Capa Automática conforme estado sincronizado
        if self._tem_capa_externa() or not self.var_capa_auto.get() or self.capa_removida_pelo_usuario:
            self.paginas = [p for p in self.paginas if not (p["ordem"] == 1 and p.get("gerada_auto"))]
            self._invalidar_cache()
        else:
            self._gerar_ou_atualizar_capa_automatica(gerar_thumb=False)

        self.indices_selecionados.clear()
        self.indice_selecionado = None

        # 9. Mantém status salvo se não houve arquivos novos/alterados fora da config sincronizada
        houve_mudanca_fora_config = not config_alterada
        if config_alterada:
            chaves_cfg = set(mtimes_config.keys())
            chaves_atuais = set(self.arquivos_mtime.keys())
            if (mtimes_config and chaves_cfg != chaves_atuais) or bool(sem_cfg):
                houve_mudanca_fora_config = True
            elif any(
                mtime_atual > float(mtimes_config.get(ch, 0.0)) + 2.0
                for ch, _cam, mtime_atual in arqs_modificados
            ):
                houve_mudanca_fora_config = True

        if config_alterada and not houve_mudanca_fora_config:
            self.salvo_recentemente = bool(estava_salvo_config)
            self._ultimo_estado_config = estado_disco
            self.renderizar_grade(forcar=True, manter_scroll=True)
        else:
            self.salvo_recentemente = False
            self.renderizar_grade(forcar=True, manter_scroll=True)
            self.salvar_estado_local()

        partes = []
        if config_alterada:
            partes.append("configurações sincronizadas")
        if arqs_novos:
            partes.append(f"+{len(arqs_novos)} novo(s)")
        if arqs_modificados:
            partes.append(f"{len(arqs_modificados)} atualizado(s)")
        if qtd_removidos:
            partes.append(f"{qtd_removidos} removido(s)")
        self.lbl_status.config(text=f"Pasta atualizada com sucesso: {', '.join(partes)}.")

    def _ja_possui_capa_campo(self, ordem, lista_extra=None):
        if any(p["ordem"] == ordem and p["eh_capa"] for p in self.paginas):
            return True
        return bool(lista_extra and any(p["ordem"] == ordem and p["eh_capa"] for p in lista_extra))

    def _processar_pdf_em_lista(self, caminho, gerar_thumb=False):
        itens = []
        try:
            with fitz.open(caminho) as doc:
                nome_arquivo = os.path.basename(caminho)
                nome_norm = normalizar_texto(RX_SEPARADORES.sub(" ", nome_arquivo))
                self.contador_docs += 1
                doc_id = self.contador_docs

                total_pags = len(doc)
                if total_pags == 0:
                    return itens

                pags_fitz = [doc.load_page(p) for p in range(total_pags)]
                textos_brutos = [pag.get_text("text") or "" for pag in pags_fitz]
                textos_norm = [normalizar_texto(t) for t in textos_brutos]
                texto_completo_norm = "\n".join(textos_norm)

                if eh_relatorio_cap(nome_norm, texto_completo_norm):
                    return [
                        self._criar_item_pagina(
                            pags_fitz[i], i, doc_id, caminho, nome_arquivo, 4, 1, "Relatorio de CAP",
                            False, False, texto_bruto=textos_brutos[i], gerar_thumb=gerar_thumb
                        )
                        for i in range(total_pags)
                    ]

                if eh_ensaio_cbuq(texto_completo_norm):
                    eq_ok = verificar_equivalente_aprovado(texto_completo_norm)
                    return [
                        self._criar_item_pagina(
                            pags_fitz[i], i, doc_id, caminho, nome_arquivo, 7, 1, "Ensaios de CBUQ",
                            False, eq_ok, texto_bruto=textos_brutos[i], gerar_thumb=gerar_thumb
                        )
                        for i in range(total_pags)
                    ]

                criterios_campo = {
                    pontuar_criterio(t, ignorar_capa=True)[0]
                    for t in textos_norm
                    if not eh_capa_principal_kit(t)
                } & ENSAIOS_CAMPO

                media_chars = sum(len(t.strip()) for t in textos_norm) / total_pags
                eh_pacote_capas = total_pags > 1 and (
                    ("capa" in nome_norm and "resumo" not in nome_norm)
                    or (len(criterios_campo) >= 2 and media_chars < 900)
                )

                if eh_pacote_capas:
                    for i, txt_pag in enumerate(textos_norm):
                        if eh_capa_principal_kit(txt_pag):
                            itens.append(self._criar_item_pagina(
                                pags_fitz[i], i, doc_id, caminho, nome_arquivo, 1, 0, "Capa",
                                True, False, texto_bruto=textos_brutos[i], gerar_thumb=gerar_thumb
                            ))
                            continue

                        ordem, titulo, _ = pontuar_criterio(txt_pag, ignorar_capa=True)
                        if RX_MACRO.search(txt_pag):
                            ordem, titulo = 12, "Mancha"
                        elif RX_MICRO.search(txt_pag):
                            ordem, titulo = 13, "Pêndulo"

                        if ordem in ENSAIOS_CAMPO:
                            eh_capa = not self._ja_possui_capa_campo(ordem, itens)
                            sub, label = (0, f"Capa: {titulo}") if eh_capa else (1, titulo)
                        elif ordem != 99:
                            eh_capa, sub, label = True, 0, f"Capa: {titulo}"
                        elif "capa" in txt_pag or "capa" in nome_norm:
                            ordem, eh_capa, sub, label = 1, True, 0, "Capa"
                        else:
                            ordem, eh_capa, sub, label = 99, False, 1, "Não identificado"

                        itens.append(self._criar_item_pagina(
                            pags_fitz[i], i, doc_id, caminho, nome_arquivo, ordem, sub, label,
                            eh_capa, False, texto_bruto=textos_brutos[i], gerar_thumb=gerar_thumb
                        ))
                    return itens

                tem_imagens = any(len(pags_fitz[p].get_images()) > 0 for p in range(min(total_pags, 3)))
                texto_inicio = "\n".join(textos_norm[:10])
                ordem, criterio = identificar_documento(nome_norm, texto_inicio, tem_imagens)

                combinado_inicio = f"{nome_norm} {texto_inicio}"
                if ordem not in (1, 4, 7):
                    if RX_MACRO.search(combinado_inicio):
                        ordem, criterio = 12, "Mancha"
                    elif RX_MICRO.search(combinado_inicio):
                        ordem, criterio = 13, "Pêndulo"

                eq_no_cbuq = verificar_equivalente_aprovado(texto_completo_norm) and (ordem == 7)

                for i in range(total_pags):
                    if ordem == 1:
                        eh_capa, sub, label = True, 0, "Capa"
                    elif ordem in ENSAIOS_CAMPO:
                        if not self._ja_possui_capa_campo(ordem, itens) and eh_capa_de_campo(ordem, textos_norm[i]):
                            eh_capa, sub, label = True, 0, f"Capa: {MAPA_TITULOS_CRITERIO[ordem]}"
                        else:
                            eh_capa, sub, label = False, 1, MAPA_TITULOS_CRITERIO[ordem]
                    else:
                        eh_capa, sub, label = False, 1, criterio

                    itens.append(self._criar_item_pagina(
                        pags_fitz[i], i, doc_id, caminho, nome_arquivo, ordem, sub, label,
                        eh_capa, eq_no_cbuq, texto_bruto=textos_brutos[i], gerar_thumb=gerar_thumb
                    ))
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível abrir {caminho}:\n{e}")
        return itens

    def _criar_item_pagina(
        self, pagina, num_pagina, doc_id, caminho, nome_arquivo,
        ordem, sub_ordem, criterio, eh_capa, contem_eq_areia,
        gerada_auto=False, dados_capa=None, texto_bruto=None, gerar_thumb=False
    ):
        rect = pagina.rect
        maior_lado = max(rect.width, rect.height, 1.0)
        escala = max(0.12, min(0.50, 420.0 / maior_lado))
        pix = pagina.get_pixmap(matrix=fitz.Matrix(escala, escala), alpha=False)
        img_orig = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        txt_len = len(texto_bruto.strip()) if isinstance(texto_bruto, str) else None
        rotacao_inicial = (
            0
            if gerada_auto
            else detectar_rotacao_pagina(pagina, img_orig, ordem=ordem, texto_len=txt_len)
        )

        item = {
            "doc_id": doc_id,
            "caminho": caminho,
            "num_pagina": num_pagina,
            "rotacao": rotacao_inicial,
            "pil_img_orig": img_orig,
            "thumb": None,
            "thumb_dim": None,
            "thumb_cache": {},
            "nome": f"{nome_arquivo[:24]} (p.{num_pagina + 1})",
            "ordem": ordem,
            "sub_ordem": sub_ordem,
            "criterio": criterio,
            "eh_capa": eh_capa,
            "contem_eq_areia": contem_eq_areia,
            "gerada_auto": gerada_auto,
            "dados_capa": dados_capa,
            "texto_bruto": texto_bruto,
        }
        if gerar_thumb:
            self._obter_thumb(item)
        return item

    # =========================================================================
    # SELEÇÃO MÚLTIPLA, DRAG & DROP EM BLOCO COM AUTO-SCROLL, EDIÇÃO E LIXEIRA
    # =========================================================================
    def selecionar_todas_paginas(self):
        if not self.paginas:
            return
        self.indices_selecionados = set(range(len(self.paginas)))
        self.indice_selecionado = 0
        self._atualizar_estilos_cards()
        self._atualizar_badge_selecao()

    def limpar_selecao(self):
        if not self.indices_selecionados and self.indice_selecionado is None:
            return
        self.indices_selecionados.clear()
        self.indice_selecionado = None
        self._atualizar_estilos_cards()
        self._atualizar_badge_selecao()
        self.lbl_status.config(text="Seleção limpa.")

    def auto_orientar_todas(self):
        if not self.paginas:
            return
        cache_docs = {}
        alteradas = 0
        try:
            for item in self.paginas:
                if item.get("gerada_auto"):
                    continue
                caminho = item["caminho"]
                doc = cache_docs.get(caminho)
                if doc is None:
                    doc = fitz.open(caminho)
                    cache_docs[caminho] = doc
                txt_b = item.get("texto_bruto")
                txt_len = len(txt_b.strip()) if isinstance(txt_b, str) else None
                nova_rot = detectar_rotacao_pagina(
                    doc.load_page(item["num_pagina"]), item["pil_img_orig"],
                    ordem=item["ordem"], texto_len=txt_len
                )
                if nova_rot != item["rotacao"]:
                    item["rotacao"] = nova_rot
                    item["thumb"] = None
                    alteradas += 1
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível auto-orientar as páginas:\n{e}")
        finally:
            for d in cache_docs.values():
                with suppress(Exception):
                    d.close()

        if alteradas:
            self.salvo_recentemente = False
            self.agendar_salvar_estado_local()
        self.renderizar_grade(forcar=True, manter_scroll=True)
        self.lbl_status.config(
            text=f"Auto-orientação concluída: {alteradas} página(s) ajustada(s)."
            if alteradas
            else "Auto-orientação concluída: todas as páginas já estavam corretas."
        )

    def _abrir_menu_contexto(self, event, idx):
        if idx not in self.indices_selecionados:
            self.indices_selecionados = {idx}
            self.indice_selecionado = idx
            self._atualizar_estilos_cards()
            self._atualizar_badge_selecao()

        qtd_sel = len(self.indices_selecionados)
        multi = qtd_sel > 1

        menu = tk.Menu(
            self.root, tearoff=0,
            bg=TEMA["bg_card"], fg=TEMA["text_primary"],
            activebackground=TEMA["blue_btn"], activeforeground="#FFFFFF", bd=0
        )

        if not multi and self.paginas[idx]["ordem"] == 1:
            menu.add_command(label="📝 Editar Capa do Kit...", command=self.abrir_editor_capa)
            menu.add_separator()

        if multi:
            sub_multi = tk.Menu(
                menu, tearoff=0, bg=TEMA["bg_card"], fg=TEMA["text_primary"],
                activebackground=TEMA["blue_btn"], activeforeground="#FFFFFF", bd=0
            )
            for ordem, titulo, _ in CRITERIOS_KIT:
                sub_multi.add_command(
                    label=f"{ordem:02d} - {titulo}",
                    command=lambda o=ordem, t=titulo: self.reclassificar_selecionadas(o, t),
                )
            menu.add_cascade(label=f"Classificar as {qtd_sel} páginas selecionadas como...", menu=sub_multi)
            menu.add_separator()
            menu.add_command(label=f"◀ Mover {qtd_sel} páginas para trás", command=lambda: self.mover_teclado(-1))
            menu.add_command(label=f"▶ Mover {qtd_sel} páginas para frente", command=lambda: self.mover_teclado(1))
            menu.add_command(label=f"↻ Girar {qtd_sel} selecionadas (+90°)", command=lambda: self.girar_selecionada(90))
            menu.add_command(label=f"↺ Girar {qtd_sel} selecionadas (-90°)", command=lambda: self.girar_selecionada(-90))
            menu.add_command(label=f"🗑 Remover {qtd_sel} páginas selecionadas", command=self.remover_selecionada)
            menu.add_separator()
            menu.add_command(label="✕ Limpar seleção (Esc)", command=self.limpar_selecao)
        else:
            for rotulo, doc_inteiro, como_capa in (
                ("Classificar só esta página como...", False, False),
                ("Classificar documento inteiro como...", True, False),
                ("Definir como Capa de...", False, True),
            ):
                sub = tk.Menu(
                    menu, tearoff=0, bg=TEMA["bg_card"], fg=TEMA["text_primary"],
                    activebackground=TEMA["blue_btn"], activeforeground="#FFFFFF", bd=0
                )
                for ordem, titulo, _ in CRITERIOS_KIT:
                    if como_capa and ordem == 1:
                        continue
                    txt_item = f"{ordem:02d} - Capa: {titulo}" if como_capa else f"{ordem:02d} - {titulo}"
                    sub.add_command(
                        label=txt_item,
                        command=lambda o=ordem, t=titulo, di=doc_inteiro, cc=como_capa: self.reclassificar(
                            idx, o, t, aplicar_doc_inteiro=di, como_capa=cc
                        ),
                    )
                menu.add_cascade(label=rotulo, menu=sub)

            menu.add_separator()
            menu.add_command(label="🔍 Ampliar (Zoom)", command=lambda: self.abrir_zoom(idx))
            menu.add_command(label="↻ Girar +90° (Horário)", command=lambda: self.girar_pagina(idx, 90))
            menu.add_command(label="↺ Girar -90° (Anti-horário)", command=lambda: self.girar_pagina(idx, -90))
            menu.add_command(label="⟳ Girar 180°", command=lambda: self.girar_pagina(idx, 180))
            menu.add_command(label="🗑 Remover página", command=lambda: self.remover_pagina(idx))
            if not self.paginas[idx].get("gerada_auto"):
                menu.add_command(
                    label="🗑 Enviar documento inteiro para a Lixeira",
                    command=lambda: self.apagar_documento_da_pasta(idx),
                )

        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def reclassificar_selecionadas(self, ordem, titulo):
        if not self.indices_selecionados:
            return
        eh_capa = (ordem == 1)
        sub_ordem = 0 if eh_capa else 1
        for idx in sorted(self.indices_selecionados):
            if 0 <= idx < len(self.paginas):
                item = self.paginas[idx]
                item["ordem"] = ordem
                item["sub_ordem"] = sub_ordem
                item["criterio"] = titulo
                item["eh_capa"] = eh_capa

        self.salvo_recentemente = False
        self._invalidar_cache()
        self._gerar_ou_atualizar_capa_automatica(gerar_thumb=False)
        self.auto_ordenar_kit()

    def reclassificar(self, idx, ordem, titulo, aplicar_doc_inteiro=False, como_capa=False):
        doc_id_alvo = self.paginas[idx]["doc_id"]
        eh_capa = como_capa or (ordem == 1)
        sub_ordem = 0 if eh_capa else 1
        criterio_label = f"Capa: {titulo}" if (como_capa and ordem != 1) else titulo

        if como_capa and ordem in ENSAIOS_CAMPO:
            for p in self.paginas:
                if p["ordem"] == ordem and p["eh_capa"]:
                    p["eh_capa"] = False
                    p["sub_ordem"] = 1
                    p["criterio"] = MAPA_TITULOS_CRITERIO[ordem]

        alvos = [p for p in self.paginas if p["doc_id"] == doc_id_alvo] if aplicar_doc_inteiro else [self.paginas[idx]]
        for item in alvos:
            item["ordem"] = ordem
            item["sub_ordem"] = sub_ordem
            item["criterio"] = criterio_label
            item["eh_capa"] = eh_capa

        self.salvo_recentemente = False
        self._invalidar_cache()
        self._gerar_ou_atualizar_capa_automatica(gerar_thumb=False)
        self.auto_ordenar_kit()

    def auto_ordenar_kit(self, renderizar_agora=True):
        def _chave_ord(p):
            if p["ordem"] in ORDENS_EXTRACAO_VAZIOS:
                # Mantém a sequência alternada entre Ficha de Extração (09) e Relatório Vazios (10)
                return (9, p["sub_ordem"], 0, 0)
            return (p["ordem"], p["sub_ordem"], p["doc_id"], p["num_pagina"])

        self.paginas.sort(key=_chave_ord)
        self.indice_selecionado = None
        self.indices_selecionados.clear()
        self.renderizar_grade(forcar=renderizar_agora, manter_scroll=True)
        self.agendar_salvar_estado_local()

    def _atualizar_checklist_lateral(self):
        analise = self.obter_analise()
        obrigatorios_ok = 0

        for ordem, titulo, _ in CRITERIOS_KIT:
            lbl = self.itens_checklist[ordem]
            info = analise[ordem]
            estado = info["estado"]
            sufixo = " (opc.)" if ordem == 15 else ""
            eh_selecionado = (ordem == self.ordem_ativa_sidebar)

            if estado == "ok":
                if ordem != 15:
                    obrigatorios_ok += 1
                qtd_exib = info["qtd_total"] if ordem == 1 else info["qtd_conteudo"]
                texto, fg_cor, bg_cor, peso, clicavel = (
                    f"✔  {ordem:02d} - {titulo} ({qtd_exib})", TEMA["green"], TEMA["bg_sidebar"], "bold", True
                )
            elif estado == "aprovado":
                if ordem != 15:
                    obrigatorios_ok += 1
                texto, fg_cor, bg_cor, peso, clicavel = (
                    f"✔  {ordem:02d} - {titulo} (APROV.)", TEMA["green"], TEMA["bg_sidebar"], "bold", True
                )
            elif estado == "apenas_capa":
                texto, fg_cor, bg_cor, peso, clicavel = (
                    f"⚠  {ordem:02d} - {titulo} (Só capa)", TEMA["amber_text"], TEMA["amber_soft"], "bold", True
                )
            else:
                texto, fg_cor, bg_cor, peso, clicavel = (
                    f"○  {ordem:02d} - {titulo}{sufixo}", TEMA["text_muted"], TEMA["bg_sidebar"], "normal", False
                )

            lbl._clicavel = clicavel
            lbl._bg_normal = bg_cor

            if eh_selecionado and clicavel:
                lbl.config(text=texto, bg=TEMA["blue_btn"], fg="#FFFFFF", font=("Segoe UI", 8, "bold"), cursor="hand2")
            else:
                lbl.config(text=texto, bg=bg_cor, fg=fg_cor, font=("Segoe UI", 8, peso), cursor="hand2" if clicavel else "")

        self.pb_kit["value"] = obrigatorios_ok
        self.lbl_progresso_kit.config(
            text=f"{obrigatorios_ok}/14",
            fg=TEMA["green"] if obrigatorios_ok == 14 else TEMA["text_primary"],
        )

    def _renderizar_estado_vazio(self):
        vazio = tk.Frame(
            self.canvas, bg=TEMA["bg_card"],
            highlightbackground=TEMA["border"], highlightthickness=1, padx=44, pady=42
        )
        self._frame_vazio = vazio

        tk.Label(vazio, text="🗂️", bg=TEMA["bg_card"], font=("Segoe UI", 34)).pack(pady=(0, 8))
        tk.Label(vazio, text="Nenhum arquivo PDF carregado nesta aba", bg=TEMA["bg_card"], fg=TEMA["text_primary"], font=("Segoe UI", 13, "bold")).pack()
        tk.Label(
            vazio,
            text="Carregue a pasta do kit (Nº, data e equipe são lidos do nome da pasta)\n"
                 "ou adicione PDFs — uma cópia é salva automaticamente dentro da pasta do kit.",
            bg=TEMA["bg_card"], fg=TEMA["text_secondary"], font=("Segoe UI", 9), justify="center",
        ).pack(pady=(6, 20))

        linha_acoes = tk.Frame(vazio, bg=TEMA["bg_card"])
        linha_acoes.pack()
        criar_botao(linha_acoes, "📄 Selecionar PDFs", self.adicionar_pdfs, TEMA["blue_btn"], "#FFFFFF", TEMA["blue_hover"], padx=14, pady=8, bold=True).pack(side=tk.LEFT, padx=5)
        criar_botao(linha_acoes, "📁 Carregar Pasta do Kit", self.adicionar_pasta, TEMA["teal_btn"], "#FFFFFF", TEMA["teal_hover"], padx=14, pady=8, bold=True).pack(side=tk.LEFT, padx=5)
        criar_botao(linha_acoes, "📂 Abrir Vários Kits (Lote)", self.app.abrir_varios_kits_lote, TEMA["amber_soft"], TEMA["amber_text"], "#4A3818", padx=14, pady=8, bold=True, border_color=TEMA["amber_hover"]).pack(side=tk.LEFT, padx=5)

        cw = max(560, self.canvas.winfo_width() or self.largura_canvas_atual)
        ch = max(420, self.canvas.winfo_height())
        self._vazio_win_id = self.canvas.create_window((cw // 2, 64), window=vazio, anchor="n")
        self._altura_grade_px = ch
        self.canvas.configure(scrollregion=(0, 0, cw, ch))

    def _desenhar_mini_btn_canvas(self, x0, y0, x1, y1, texto, comando, tooltip, fg=None, bg_hover=None):
        fg = fg or TEMA["text_primary"]
        bg_base = TEMA["btn_dark"]
        bg_hover = bg_hover or TEMA["btn_dark_hover"]
        rect_id = self.canvas.create_rectangle(
            x0, y0, x1, y1, fill=bg_base, outline="", width=0
        )
        txt_id = self.canvas.create_text(
            (x0 + x1) / 2.0, (y0 + y1) / 2.0,
            text=texto, fill=fg, font=("Segoe UI", 8), anchor="center"
        )
        self._botoes_canvas.append({
            "bbox": (x0, y0, x1, y1),
            "rect_id": rect_id,
            "txt_id": txt_id,
            "bg_base": bg_base,
            "bg_hover": bg_hover,
            "comando": comando,
            "tooltip": tooltip,
        })

    def renderizar_grade(self, forcar=False, manter_scroll=True):
        if not forcar and not self.esta_ativa():
            self._grade_pendente = True
            self._atualizar_checklist_lateral()
            self._atualizar_faixa_topo(atualizar_tabs=False)
            return

        y_frac_antes = self.canvas.yview()[0] if (manter_scroll and self.cards_por_idx) else 0.0

        self._grade_pendente = False
        self.scroll_ctrl.cancelar()
        self._limpar_hover_canvas(restaurar_status=False)
        self._tooltip_status_orig = None
        if self._frame_vazio is not None:
            with suppress(Exception):
                self._frame_vazio.destroy()
            self._frame_vazio = None
            self._vazio_win_id = None
        if self.canvas.winfo_exists():
            self.canvas.delete("all")
            self.canvas.config(cursor="")
        self.cards.clear()
        self.cards_por_idx.clear()
        self._card_rects.clear()
        self._botoes_canvas.clear()
        self.secoes_renderizadas.clear()
        self._ultimo_drop_destaque = None

        total_p = len(self.paginas)
        self.indices_selecionados = {i for i in self.indices_selecionados if 0 <= i < total_p}
        if self.indice_selecionado is not None and not (0 <= self.indice_selecionado < total_p):
            self.indice_selecionado = min(self.indices_selecionados) if self.indices_selecionados else None
        self._ultimo_sel_renderizada = set(self.indices_selecionados)

        if not self.paginas:
            self._renderizar_estado_vazio()
            self._atualizar_checklist_lateral()
            self._atualizar_faixa_topo()
            self.canvas.yview_moveto(0.0)
            self.lbl_status.config(text="Nenhuma página carregada nesta aba.")
            return

        cw_real = self.canvas.winfo_width()
        if cw_real > 100:
            self.largura_canvas_atual = cw_real
        self._largura_grade_renderizada = self.largura_canvas_atual

        tw, th = self.thumb_dim
        pad_x, pad_y = 10, 8
        h_tit = 28
        gap_img = 6
        gap_foot = 8
        h_foot = 24
        card_w = tw + (pad_x * 2)
        card_h = pad_y + h_tit + gap_img + th + gap_foot + h_foot + pad_y
        gap_x, gap_y = 14, 14
        margem_x = 6
        bar_h = 30
        w_btn, h_btn, gap_btn = 24, 22, 4

        largura_area = max(card_w + margem_x * 2, self.largura_canvas_atual - 4)
        self.colunas_atuais = max(1, (largura_area - margem_x * 2 + gap_x) // (card_w + gap_x))
        analise = self.obter_analise()

        grupos = []
        for idx, item in enumerate(self.paginas):
            chave_g = obter_grupo_visual_ordem(item["ordem"])
            if not grupos or grupos[-1]["chave"] != chave_g:
                grupos.append({"chave": chave_g, "ordem": item["ordem"], "itens": []})
            grupos[-1]["itens"].append((idx, item))

        y_cursor = 4
        wrap_texto = tw + 2

        for grupo in grupos:
            chave_g = grupo["chave"]
            ordem_g = grupo["ordem"]
            itens_g = grupo["itens"]
            eh_grupo_ext_vaz = (chave_g == GRUPO_EXTRACAO_VAZIOS)

            if eh_grupo_ext_vaz:
                eh_alerta_secao = any(
                    analise.get(o, {}).get("estado", "") == "apenas_capa"
                    for o in ORDENS_EXTRACAO_VAZIOS
                )
                if eh_alerta_secao:
                    titulo_secao = (
                        f"⚠  {TITULO_GRUPO_EXTRACAO_VAZIOS.upper()}   •   "
                        "ATENÇÃO: SOMENTE CAPA (FALTA O ENSAIO)"
                    )
                    cor_barra, cor_tit = TEMA["amber_soft"], TEMA["amber_text"]
                else:
                    titulo_secao = TITULO_GRUPO_EXTRACAO_VAZIOS.upper()
                    cor_barra, cor_tit = TEMA["bg_section"], TEMA["text_primary"]
            else:
                estado_g = analise.get(ordem_g, {}).get("estado", "")
                eh_alerta_secao = (estado_g == "apenas_capa")
                if ordem_g == 99:
                    titulo_secao = "? NÃO IDENTIFICADO (arraste ou clique com o botão direito para classificar)"
                    cor_barra, cor_tit = TEMA["red_soft"], TEMA["red"]
                elif eh_alerta_secao:
                    titulo_secao = f"⚠  {ordem_g:02d} - {MAPA_TITULOS_CRITERIO.get(ordem_g, 'Outro').upper()}   •   ATENÇÃO: SOMENTE CAPA (FALTA O ENSAIO)"
                    cor_barra, cor_tit = TEMA["amber_soft"], TEMA["amber_text"]
                else:
                    titulo_secao = f"{ordem_g:02d} - {MAPA_TITULOS_CRITERIO.get(ordem_g, 'Outro').upper()}"
                    cor_barra, cor_tit = TEMA["bg_section"], TEMA["text_primary"]

            bx0, bx1 = 2, largura_area - 4
            by0, by1 = y_cursor, y_cursor + bar_h
            bar_id = self.canvas.create_rectangle(
                bx0, by0, bx1, by1,
                fill=cor_barra,
                outline=TEMA["amber"] if eh_alerta_secao else TEMA["border"],
                width=1,
            )

            info_sec = {"y": by0, "bar_id": bar_id, "cor_orig": cor_barra}
            if eh_grupo_ext_vaz:
                for o_sub in ORDENS_EXTRACAO_VAZIOS:
                    if o_sub not in self.secoes_renderizadas:
                        self.secoes_renderizadas[o_sub] = info_sec
            elif ordem_g not in self.secoes_renderizadas:
                self.secoes_renderizadas[ordem_g] = info_sec

            self.canvas.create_text(
                bx0 + 14, (by0 + by1) / 2.0,
                text=titulo_secao, fill=cor_tit,
                font=("Segoe UI", 9, "bold"), anchor="w",
            )

            qtd = len(itens_g)
            base_qtd = "1 página" if qtd == 1 else f"{qtd} páginas"
            if eh_grupo_ext_vaz:
                qtd_ext = sum(1 for _, it in itens_g if it["ordem"] == 9)
                qtd_vaz = sum(1 for _, it in itens_g if it["ordem"] == 10)
                txt_qtd = f"{base_qtd}  ({qtd_ext} extração • {qtd_vaz} vazios)"
            else:
                txt_qtd = base_qtd
            self.canvas.create_text(
                bx1 - 14, (by0 + by1) / 2.0,
                text=txt_qtd, fill=TEMA["text_secondary"],
                font=("Segoe UI", 8), anchor="e",
            )

            y_cards_ini = by1 + 10
            colunas_grupo = obter_colunas_grupo(ordem_g, self.colunas_atuais)
            total_linhas = (len(itens_g) + colunas_grupo - 1) // colunas_grupo

            for pos_local, (idx, item) in enumerate(itens_g):
                linha, coluna = divmod(pos_local, colunas_grupo)
                cx0 = margem_x + coluna * (card_w + gap_x)
                cy0 = y_cards_ini + linha * (card_h + gap_y)
                cx1 = cx0 + card_w
                cy1 = cy0 + card_h

                selecionado = idx in self.indices_selecionados
                eh_so_capa_card = (analise.get(item["ordem"], {}).get("estado", "") == "apenas_capa")

                cor_fundo = TEMA["bg_card_sel"] if selecionado else TEMA["bg_card"]
                cor_borda, esp_borda = (
                    (TEMA["blue"], 2)
                    if selecionado
                    else (TEMA["amber"] if eh_so_capa_card else TEMA["border_strong"], 1)
                )

                rect_id = self.canvas.create_rectangle(
                    cx0, cy0, cx1, cy1,
                    fill=cor_fundo, outline=cor_borda, width=esp_borda,
                )

                if item["ordem"] == 99:
                    fg_tit_card, txt_tit_card = TEMA["red"], f"Pág. #{idx + 1} - Não identificado"
                elif item["ordem"] == 1 and item.get("gerada_auto"):
                    fg_tit_card, txt_tit_card = TEMA["teal"], f"★ Pág. #{idx + 1} - Capa Automática"
                elif item["eh_capa"] and item["ordem"] != 1:
                    nome_limpo = item["criterio"].replace("Capa: ", "")
                    fg_tit_card = TEMA["amber_text"]
                    txt_tit_card = f"⚠ CAPA • {nome_limpo}" if eh_so_capa_card else f"CAPA • {nome_limpo}"
                else:
                    fg_tit_card, txt_tit_card = TEMA["text_primary"], f"Pág. #{idx + 1} - {item['criterio']}"

                self.canvas.create_text(
                    cx0 + pad_x, cy0 + pad_y,
                    text=txt_tit_card, fill=fg_tit_card,
                    font=("Segoe UI", 8, "bold"), anchor="nw", width=wrap_texto,
                )

                foto = self._obter_thumb(item)
                img_cx = cx0 + pad_x + (tw / 2.0)
                img_cy = cy0 + pad_y + h_tit + gap_img + (th / 2.0)
                iw = foto.width()
                ih = foto.height()

                img_bg_id = self.canvas.create_rectangle(
                    img_cx - (iw / 2.0), img_cy - (ih / 2.0),
                    img_cx + (iw / 2.0), img_cy + (ih / 2.0),
                    fill="#FFFFFF", outline="", width=0,
                )
                img_id = self.canvas.create_image(img_cx, img_cy, image=foto, anchor="center")

                y_foot_top = cy0 + pad_y + h_tit + gap_img + th + gap_foot
                y_foot_mid = y_foot_top + (h_foot / 2.0)

                rot = item["rotacao"] % 360
                rot_id = self.canvas.create_text(
                    cx0 + pad_x, y_foot_mid,
                    text=f"↻ {rot}°" if rot else "",
                    fill=TEMA["text_secondary"],
                    font=("Segoe UI", 7, "bold"), anchor="w",
                )

                bx_dir = cx1 - pad_x
                by_btn0 = y_foot_mid - (h_btn / 2.0)
                by_btn1 = by_btn0 + h_btn

                for simb, cmd_btn, tip_btn, fg_b, hov_b in (
                    ("🗑", lambda i=idx: self.remover_pagina(i), "Remover página / Enviar para a Lixeira", TEMA["text_secondary"], TEMA["red_soft"]),
                    ("↷", lambda i=idx: self.girar_pagina(i, 90, selecionar=True), "Girar página para a direita (+90°)", TEMA["teal"], None),
                    ("↶", lambda i=idx: self.girar_pagina(i, -90, selecionar=True), "Girar página para a esquerda (-90°)", TEMA["sky"], None),
                    ("🔍", lambda i=idx: self.abrir_zoom(i), "Ampliar página (Zoom)", TEMA["text_primary"], None),
                ):
                    bx_esq = bx_dir - w_btn
                    self._desenhar_mini_btn_canvas(
                        bx_esq, by_btn0, bx_dir, by_btn1,
                        simb, cmd_btn, tip_btn, fg=fg_b, bg_hover=hov_b
                    )
                    bx_dir = bx_esq - gap_btn

                card_info = {
                    "idx": idx,
                    "rect_id": rect_id,
                    "img_bg_id": img_bg_id,
                    "img_id": img_id,
                    "rot_id": rot_id,
                    "img_cx": img_cx,
                    "img_cy": img_cy,
                    "eh_so_capa": eh_so_capa_card,
                    "bbox": (cx0, cy0, cx1, cy1),
                }
                self.cards.append(card_info)
                self.cards_por_idx[idx] = card_info
                self._card_rects.append((cx0, cy0, cx1, cy1, idx))

            y_cursor = y_cards_ini + total_linhas * (card_h + gap_y) + 10

        self._atualizar_checklist_lateral()
        self._atualizar_faixa_topo()

        altura_vis = max(1, self.canvas.winfo_height())
        self._altura_grade_px = max(altura_vis, int(y_cursor + 12))
        self.canvas.configure(scrollregion=(0, 0, largura_area, self._altura_grade_px))
        if manter_scroll and y_frac_antes > 0.0:
            ini, fim = self.canvas.yview()
            max_frac = max(0.0, 1.0 - (fim - ini))
            self.canvas.yview_moveto(min(max_frac, y_frac_antes))
        else:
            self.canvas.yview_moveto(0.0)

        if len(self.indices_selecionados) <= 1:
            nao_id = sum(1 for p in self.paginas if p["ordem"] == 99)
            so_capa = sum(1 for info in analise.values() if info["estado"] == "apenas_capa")
            extras = ([f"{nao_id} não identificada(s)"] if nao_id else []) + ([f"⚠ {so_capa} item(ns) somente com capa"] if so_capa else [])
            resumo_extra = f" ({' • '.join(extras)})" if extras else " (Tudo validado!)"
            self.lbl_status.config(
                text=f"Total: {len(self.paginas)} página(s){resumo_extra}  |  Ctrl/Shift+Clique: selecionar várias • Arraste ou setas ←/→: mover • F5: atualizar"
            )

    def abrir_zoom(self, idx):
        self._parar_autoscroll()
        if self.ghost_window:
            self.ghost_window.destroy()
            self.ghost_window = None
        self.drag_origem = None
        self.drag_ativo = False

        item = self.paginas[idx]
        topo_pai = self.root.winfo_toplevel()

        try:
            with fitz.open(item["caminho"]) as doc_dim:
                rect_pag = doc_dim.load_page(item["num_pagina"]).rect
                pag_w_pt = max(1.0, float(rect_pag.width))
                pag_h_pt = max(1.0, float(rect_pag.height))
        except Exception as e:
            messagebox.showerror(
                "Erro", f"Não foi possível abrir a página:\n{e}", parent=topo_pai
            )
            return

        janela = tk.Toplevel(topo_pai)
        janela.withdraw()
        janela.title(f"Visualizar — Pág. #{idx + 1} [{item['criterio']}] | {item['nome']}")
        janela.configure(bg=TEMA["bg_app"])
        janela.transient(topo_pai)
        posicionar_janela(janela, 1080, 820, pai=topo_pai)

        estado_zoom = {
            "escala": 1.0,
            "ajustar_auto": True,
            "job_render": None,
            "job_resize": None,
            "foco": None,
            "img_w": 0,
            "img_h": 0,
            "img_id": None,
            "ultimo_cw": 0,
            "ultimo_ch": 0,
        }

        barra = tk.Frame(janela, bg=TEMA["bg_header"], pady=8, padx=14)
        barra.pack(fill=tk.X)
        lbl_escala = tk.Label(barra, text="100%", bg=TEMA["bg_header"], fg="white", font=("Segoe UI", 9, "bold"))

        frame_view = tk.Frame(janela, bg=TEMA["bg_app"])
        frame_view.pack(fill=tk.BOTH, expand=True)

        canvas_z = tk.Canvas(frame_view, bg=TEMA["bg_app"], highlightthickness=0, bd=0)
        ctrl_zy = ControladorScrollCanvas(canvas_z, None, passo_px=24, linhas_por_tick=3, horizontal=False)
        ctrl_zx = ControladorScrollCanvas(canvas_z, None, passo_px=24, linhas_por_tick=3, horizontal=True)
        sy = tk.Scrollbar(frame_view, orient=tk.VERTICAL, command=ctrl_zy.comando_scrollbar)
        sx = tk.Scrollbar(frame_view, orient=tk.HORIZONTAL, command=ctrl_zx.comando_scrollbar)
        canvas_z.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sy.pack(side=tk.RIGHT, fill=tk.Y)
        sx.pack(side=tk.BOTTOM, fill=tk.X)
        canvas_z.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        margem_z = 16

        def _atualizar_rotulo_escala():
            rot = item["rotacao"] % 360
            lbl_escala.config(
                text=f"{int(round(estado_zoom['escala'] * 100))}%{f'  •  ↻ {rot}°' if rot else ''}"
            )

        def calcular_escala_ajuste():
            cw = max(200, canvas_z.winfo_width())
            ch = max(200, canvas_z.winfo_height())
            rot = item["rotacao"] % 360
            base_w, base_h = (pag_h_pt, pag_w_pt) if rot in (90, 270) else (pag_w_pt, pag_h_pt)
            escala_fit = min(
                max(60.0, cw - margem_z * 2) / base_w,
                max(60.0, ch - margem_z * 2) / base_h,
            )
            return round(max(0.25, min(3.5, escala_fit)), 3)

        def _capturar_foco(view_x=None, view_y=None):
            cw = max(1, canvas_z.winfo_width())
            ch = max(1, canvas_z.winfo_height())
            iw = estado_zoom["img_w"]
            ih = estado_zoom["img_h"]
            if iw <= 0 or ih <= 0:
                return None
            vx = (cw / 2.0) if view_x is None else float(view_x)
            vy = (ch / 2.0) if view_y is None else float(view_y)
            total_w = max(cw, iw + margem_z * 2)
            total_h = max(ch, ih + margem_z * 2)
            img_x0 = (total_w - iw) / 2.0
            img_y0 = (total_h - ih) / 2.0
            fx = (canvas_z.canvasx(vx) - img_x0) / float(iw)
            fy = (canvas_z.canvasy(vy) - img_y0) / float(ih)
            return (max(0.0, min(1.0, fx)), max(0.0, min(1.0, fy)), vx, vy)

        def renderizar_zoom():
            estado_zoom["job_render"] = None
            if not janela.winfo_exists() or not canvas_z.winfo_exists():
                return
            try:
                with fitz.open(item["caminho"]) as doc:
                    pix = doc.load_page(item["num_pagina"]).get_pixmap(
                        matrix=fitz.Matrix(estado_zoom["escala"], estado_zoom["escala"]), alpha=False
                    )
                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                rot = item["rotacao"] % 360
                if rot:
                    img = img.rotate(-rot, expand=True)

                foto = ImageTk.PhotoImage(img)
                janela._foto_ref = foto

                cw = max(1, canvas_z.winfo_width())
                ch = max(1, canvas_z.winfo_height())
                total_w = max(cw, img.width + margem_z * 2)
                total_h = max(ch, img.height + margem_z * 2)

                canvas_z.delete("all")
                img_id = canvas_z.create_image(total_w / 2.0, total_h / 2.0, anchor="center", image=foto)
                canvas_z.configure(scrollregion=(0, 0, total_w, total_h))

                estado_zoom["img_w"] = img.width
                estado_zoom["img_h"] = img.height
                estado_zoom["img_id"] = img_id
                estado_zoom["ultimo_cw"] = cw
                estado_zoom["ultimo_ch"] = ch

                ctrl_zy.parar_animacao()
                ctrl_zx.parar_animacao()

                foco = estado_zoom["foco"]
                estado_zoom["foco"] = None
                if foco is not None and (total_w > cw or total_h > ch):
                    fx, fy, vx, vy = foco
                    img_x0 = (total_w - img.width) / 2.0
                    img_y0 = (total_h - img.height) / 2.0
                    alvo_x0 = (img_x0 + fx * img.width) - vx
                    alvo_y0 = (img_y0 + fy * img.height) - vy
                    max_x = max(0.0, total_w - cw)
                    max_y = max(0.0, total_h - ch)
                    canvas_z.xview_moveto(max(0.0, min(max_x, alvo_x0)) / float(total_w) if max_x > 0 else 0.0)
                    canvas_z.yview_moveto(max(0.0, min(max_y, alvo_y0)) / float(total_h) if max_y > 0 else 0.0)
                else:
                    canvas_z.xview_moveto(0.0)
                    canvas_z.yview_moveto(0.0)

                canvas_z.config(cursor="fleur" if (total_w > cw or total_h > ch) else "")
                _atualizar_rotulo_escala()
            except Exception as e:
                messagebox.showerror("Erro", f"Não foi possível ampliar a página:\n{e}", parent=janela)
                with suppress(Exception):
                    janela.destroy()

        def agendar_render_zoom(delay_ms=22):
            if estado_zoom["job_render"] is not None:
                with suppress(Exception):
                    janela.after_cancel(estado_zoom["job_render"])
            estado_zoom["job_render"] = janela.after(delay_ms, renderizar_zoom)

        def definir_escala(nova_escala, view_x=None, view_y=None, imediato=True):
            nova = round(max(0.25, min(4.0, float(nova_escala))), 3)
            if abs(nova - estado_zoom["escala"]) < 1e-4 and estado_zoom["img_w"] > 0:
                return
            if estado_zoom["foco"] is None:
                estado_zoom["foco"] = _capturar_foco(view_x, view_y)
            estado_zoom["ajustar_auto"] = False
            estado_zoom["escala"] = nova
            _atualizar_rotulo_escala()
            if imediato:
                if estado_zoom["job_render"] is not None:
                    with suppress(Exception):
                        janela.after_cancel(estado_zoom["job_render"])
                    estado_zoom["job_render"] = None
                renderizar_zoom()
            else:
                agendar_render_zoom(22)

        def alterar_zoom(delta):
            definir_escala(estado_zoom["escala"] + delta, imediato=True)

        def alterar_zoom_fator(fator, view_x=None, view_y=None):
            definir_escala(estado_zoom["escala"] * fator, view_x=view_x, view_y=view_y, imediato=False)

        def ajustar_a_tela():
            estado_zoom["ajustar_auto"] = True
            estado_zoom["foco"] = None
            estado_zoom["escala"] = calcular_escala_ajuste()
            if estado_zoom["job_render"] is not None:
                with suppress(Exception):
                    janela.after_cancel(estado_zoom["job_render"])
                estado_zoom["job_render"] = None
            renderizar_zoom()

        def girar_no_zoom(delta):
            self.girar_pagina(idx, delta)
            if estado_zoom["ajustar_auto"]:
                ajustar_a_tela()
            else:
                renderizar_zoom()

        def _ao_rolar_zoom(event):
            delta = getattr(event, "delta", 0) or 0
            if not delta:
                return
            ctrl = bool(event.state & 0x0004)
            shift = bool(event.state & 0x0001)
            if ctrl:
                passos_z = (float(delta) / 120.0) if sys.platform != "darwin" else (float(delta) / 2.0)
                fator = 1.15 ** passos_z
                vx = event.x_root - canvas_z.winfo_rootx()
                vy = event.y_root - canvas_z.winfo_rooty()
                alterar_zoom_fator(fator, view_x=vx, view_y=vy)
                return "break"
            if shift:
                ctrl_zx.rolar_evento(event)
            else:
                ctrl_zy.rolar_evento(event)

        def _ao_rolar_zoom_linux(event, direcao):
            ctrl = bool(event.state & 0x0004)
            shift = bool(event.state & 0x0001)
            if ctrl:
                fator = 1.15 if direcao < 0 else (1.0 / 1.15)
                vx = event.x_root - canvas_z.winfo_rootx()
                vy = event.y_root - canvas_z.winfo_rooty()
                alterar_zoom_fator(fator, view_x=vx, view_y=vy)
                return "break"
            if shift:
                ctrl_zx.rolar_passos(direcao)
            else:
                ctrl_zy.rolar_passos(direcao)

        def _iniciar_pan(event):
            ctrl_zy.parar_animacao()
            ctrl_zx.parar_animacao()
            canvas_z.scan_mark(event.x, event.y)

        def _mover_pan(event):
            canvas_z.scan_dragto(event.x, event.y, gain=1)

        def _ao_redimensionar_zoom(event):
            if abs(event.width - estado_zoom["ultimo_cw"]) < 4 and abs(event.height - estado_zoom["ultimo_ch"]) < 4:
                return
            estado_zoom["ultimo_cw"] = event.width
            estado_zoom["ultimo_ch"] = event.height
            if estado_zoom["ajustar_auto"]:
                if estado_zoom["job_resize"] is not None:
                    with suppress(Exception):
                        janela.after_cancel(estado_zoom["job_resize"])
                estado_zoom["job_resize"] = janela.after(60, ajustar_a_tela)
            elif estado_zoom["img_id"] is not None and estado_zoom["img_w"] > 0:
                total_w = max(event.width, estado_zoom["img_w"] + margem_z * 2)
                total_h = max(event.height, estado_zoom["img_h"] + margem_z * 2)
                canvas_z.coords(estado_zoom["img_id"], total_w / 2.0, total_h / 2.0)
                canvas_z.configure(scrollregion=(0, 0, total_w, total_h))

        def _ao_fechar_zoom(_event=None):
            ctrl_zy.cancelar()
            ctrl_zx.cancelar()
            for chave_j in ("job_render", "job_resize"):
                jid = estado_zoom.get(chave_j)
                if jid is not None:
                    with suppress(Exception):
                        janela.after_cancel(jid)
                    estado_zoom[chave_j] = None

        criar_botao(barra, "−", lambda: alterar_zoom(-0.2), TEMA["btn_dark"], "#FFFFFF", TEMA["btn_dark_hover"], padx=10, pady=4).pack(side=tk.LEFT, padx=3)
        lbl_escala.pack(side=tk.LEFT, padx=8)
        criar_botao(barra, "+", lambda: alterar_zoom(0.2), TEMA["btn_dark"], "#FFFFFF", TEMA["btn_dark_hover"], padx=10, pady=4).pack(side=tk.LEFT, padx=3)
        criar_botao(barra, "🔍 Ajustar", ajustar_a_tela, TEMA["blue_soft"], TEMA["sky"], "#243A5E", padx=10, pady=4, bold=True, border_color=TEMA["blue_btn"]).pack(side=tk.LEFT, padx=(8, 4))
        criar_botao(barra, "100%", lambda: definir_escala(1.0, imediato=True), TEMA["btn_dark"], "#FFFFFF", TEMA["btn_dark_hover"], padx=10, pady=4).pack(side=tk.LEFT, padx=3)
        criar_botao(barra, "↺ -90°", lambda: girar_no_zoom(-90), TEMA["btn_dark"], "#FFFFFF", TEMA["btn_dark_hover"], padx=10, pady=4).pack(side=tk.LEFT, padx=(8, 3))
        criar_botao(barra, "↻ +90°", lambda: girar_no_zoom(90), TEMA["btn_dark"], "#FFFFFF", TEMA["btn_dark_hover"], padx=10, pady=4).pack(side=tk.LEFT, padx=3)

        tk.Label(
            barra, text="Ctrl+Scroll: zoom  •  Arraste: mover",
            bg=TEMA["bg_header"], fg=TEMA["text_muted"], font=("Segoe UI", 8)
        ).pack(side=tk.LEFT, padx=(14, 0))

        criar_botao(barra, "Fechar (Esc)", janela.destroy, TEMA["red_btn"], "#FFFFFF", TEMA["red_hover"], padx=11, pady=4).pack(side=tk.RIGHT)

        janela.bind("<MouseWheel>", _ao_rolar_zoom)
        janela.bind("<Button-4>", lambda e: _ao_rolar_zoom_linux(e, -1))
        janela.bind("<Button-5>", lambda e: _ao_rolar_zoom_linux(e, 1))
        janela.bind("<Escape>", lambda e: janela.destroy())
        janela.bind("<Control-0>", lambda e: ajustar_a_tela())
        janela.bind("<plus>", lambda e: alterar_zoom(0.2))
        janela.bind("<minus>", lambda e: alterar_zoom(-0.2))
        janela.bind("r", lambda e: girar_no_zoom(90))
        janela.bind("l", lambda e: girar_no_zoom(-90))
        janela.bind("<Destroy>", _ao_fechar_zoom)
        canvas_z.bind("<ButtonPress-1>", _iniciar_pan)
        canvas_z.bind("<B1-Motion>", _mover_pan)
        canvas_z.bind("<Configure>", _ao_redimensionar_zoom)

        janela.deiconify()
        janela.update_idletasks()
        janela.lift()
        janela.focus_force()
        ajustar_a_tela()

    def _iniciar_drag(self, event, idx):
        ctrl = bool(event.state & 0x0004)
        shift = bool(event.state & 0x0001)
        self._drag_colapsar_no_release = False

        if shift and self.indice_selecionado is not None:
            lo, hi = sorted((self.indice_selecionado, idx))
            intervalo = set(range(lo, hi + 1))
            if ctrl:
                self.indices_selecionados.update(intervalo)
            else:
                self.indices_selecionados = intervalo
        elif ctrl:
            if idx in self.indices_selecionados:
                self.indices_selecionados.remove(idx)
                if self.indice_selecionado == idx:
                    self.indice_selecionado = max(self.indices_selecionados) if self.indices_selecionados else None
            else:
                self.indices_selecionados.add(idx)
                self.indice_selecionado = idx
        else:
            if idx in self.indices_selecionados and len(self.indices_selecionados) > 1:
                self._drag_colapsar_no_release = True
            else:
                self.indices_selecionados = {idx}
                self.indice_selecionado = idx

        self.drag_origem = idx
        self.drag_destino = idx
        self.drag_ativo = False
        self.drag_inicio = (event.x_root, event.y_root)

        self._atualizar_estilos_cards()
        self._atualizar_badge_selecao()

    def _executar_autoscroll(self):
        self._job_autoscroll = None
        if not self.drag_ativo or self._autoscroll_dir == 0 or not self.canvas.winfo_exists():
            return
        self.scroll_ctrl.parar_animacao()
        ini, fim = self.canvas.yview()
        if (self._autoscroll_dir < 0 and ini > 0.0) or (self._autoscroll_dir > 0 and fim < 1.0):
            self.canvas.yview_scroll(self._autoscroll_dir * 18, "units")
        self._job_autoscroll = self.root.after(25, self._executar_autoscroll)

    def _mover_drag(self, event):
        if self.drag_origem is None or self.drag_origem not in self.indices_selecionados:
            return
        if not self.drag_ativo and (
            abs(event.x_root - self.drag_inicio[0]) > 8 or abs(event.y_root - self.drag_inicio[1]) > 8
        ):
            self.drag_ativo = True
            self._criar_ghost(self.drag_origem)

        if self.drag_ativo and self.ghost_window:
            self.ghost_window.geometry(f"+{event.x_root + 15}+{event.y_root + 15}")

            # Auto-scroll suave quando o cursor chega perto das bordas da área de miniaturas
            y_rel = event.y_root - self.canvas.winfo_rooty()
            h_vis = self.canvas.winfo_height()
            nova_dir = -1 if y_rel < 46 else (1 if y_rel > (h_vis - 46) else 0)
            if nova_dir != self._autoscroll_dir:
                self._autoscroll_dir = nova_dir
                if nova_dir != 0 and self._job_autoscroll is None:
                    self._job_autoscroll = self.root.after(32, self._executar_autoscroll)
                elif nova_dir == 0:
                    self._parar_autoscroll()

            alvo = self._encontrar_card_sob_cursor(event.x_root, event.y_root)
            if alvo is not None and alvo != self.drag_destino:
                self.drag_destino = alvo
                self._atualizar_estilos_cards(destaque_drop=alvo)

    def _finalizar_drag(self, _event):
        self._parar_autoscroll()
        if self.ghost_window:
            self.ghost_window.destroy()
            self.ghost_window = None

        origem = self.drag_origem
        destino = self.drag_destino
        ativo = self.drag_ativo
        colapsar = self._drag_colapsar_no_release

        self.drag_origem = self.drag_destino = None
        self.drag_ativo = False
        self._drag_colapsar_no_release = False

        if ativo and origem is not None and destino is not None and destino not in self.indices_selecionados:
            indices_ord = sorted(self.indices_selecionados)
            alvo_item = self.paginas[destino]
            bloco_sel = [self.paginas[i] for i in indices_ord]
            restantes = [p for i, p in enumerate(self.paginas) if i not in self.indices_selecionados]

            pos_alvo = restantes.index(alvo_item)
            pos_ins = pos_alvo + 1 if destino > origem else pos_alvo

            self.paginas = restantes[:pos_ins] + bloco_sel + restantes[pos_ins:]
            self.indices_selecionados = set(range(pos_ins, pos_ins + len(bloco_sel)))
            self.indice_selecionado = pos_ins
            self.salvo_recentemente = False
            self.renderizar_grade(forcar=True, manter_scroll=True)
            self.agendar_salvar_estado_local()
        elif not ativo and colapsar and origem is not None:
            self.indices_selecionados = {origem}
            self.indice_selecionado = origem
            self._atualizar_estilos_cards()
            self._atualizar_badge_selecao()
        elif ativo:
            self._atualizar_estilos_cards(destaque_drop=None)

    def _criar_ghost(self, idx):
        self.ghost_window = tk.Toplevel(self.root)
        self.ghost_window.overrideredirect(True)
        self.ghost_window.attributes("-alpha", 0.88)
        self.ghost_window.attributes("-topmost", True)

        img = self._obter_pil_rotacionada(self.paginas[idx])
        img.thumbnail((120, 165), _RESAMPLE_LANCZOS)
        foto = ImageTk.PhotoImage(img)
        self.ghost_window._foto_ref = foto

        frame = tk.Frame(self.ghost_window, bg=TEMA["blue"], padx=3, pady=3)
        frame.pack()

        qtd = len(self.indices_selecionados)
        if qtd > 1:
            tk.Label(
                frame, text=f"⇄ {qtd} páginas", bg=TEMA["blue_btn"], fg="#FFFFFF",
                font=("Segoe UI", 8, "bold"), pady=2
            ).pack(fill=tk.X)

        tk.Label(frame, image=foto, bg="white").pack()

    def _encontrar_card_sob_cursor(self, x_root, y_root):
        if not self.canvas.winfo_exists():
            return None
        x_local = x_root - self.canvas.winfo_rootx()
        y_local = y_root - self.canvas.winfo_rooty()
        if not (0 <= x_local <= self.canvas.winfo_width() and 0 <= y_local <= self.canvas.winfo_height()):
            return None
        cx = self.canvas.canvasx(x_local)
        cy = self.canvas.canvasy(y_local)
        return self._encontrar_card_em_canvas(cx, cy)

    def _aplicar_estilo_card(self, card, selecionado, eh_drop):
        if not card or not self.canvas.winfo_exists():
            return
        rect_id = card["rect_id"]
        if eh_drop and not selecionado:
            with suppress(tk.TclError):
                self.canvas.itemconfig(rect_id, outline=TEMA["green"], width=3)
        elif selecionado:
            with suppress(tk.TclError):
                self.canvas.itemconfig(rect_id, fill=TEMA["bg_card_sel"], outline=TEMA["blue"], width=2)
        else:
            borda = TEMA["amber"] if card.get("eh_so_capa", False) else TEMA["border_strong"]
            with suppress(tk.TclError):
                self.canvas.itemconfig(rect_id, fill=TEMA["bg_card"], outline=borda, width=1)

    def _atualizar_estilos_cards(self, destaque_drop=None):
        """Atualiza apenas os cards cujo estado visual realmente mudou (O(1) no drag)."""
        alterados = self._ultimo_sel_renderizada ^ self.indices_selecionados
        if self._ultimo_drop_destaque is not None:
            alterados = alterados | {self._ultimo_drop_destaque}
        if destaque_drop is not None:
            alterados = alterados | {destaque_drop}

        for idx in alterados:
            card = self.cards_por_idx.get(idx)
            if card is not None:
                self._aplicar_estilo_card(
                    card,
                    selecionado=(idx in self.indices_selecionados),
                    eh_drop=(idx == destaque_drop),
                )

        self._ultimo_sel_renderizada = set(self.indices_selecionados)
        self._ultimo_drop_destaque = destaque_drop

    def mover_teclado(self, deslocamento):
        if not self.indices_selecionados:
            return

        if deslocamento < 0:
            ordenados = sorted(self.indices_selecionados)
            if ordenados[0] == 0:
                return
            novos = set()
            for i in ordenados:
                self.paginas[i - 1], self.paginas[i] = self.paginas[i], self.paginas[i - 1]
                novos.add(i - 1)
        elif deslocamento > 0:
            ordenados = sorted(self.indices_selecionados, reverse=True)
            if ordenados[0] >= len(self.paginas) - 1:
                return
            novos = set()
            for i in ordenados:
                self.paginas[i + 1], self.paginas[i] = self.paginas[i], self.paginas[i + 1]
                novos.add(i + 1)
        else:
            return

        self.indices_selecionados = novos
        if self.indice_selecionado is not None:
            self.indice_selecionado = max(0, min(len(self.paginas) - 1, self.indice_selecionado + deslocamento))
        self.salvo_recentemente = False
        self.renderizar_grade(forcar=True, manter_scroll=True)
        self.agendar_salvar_estado_local()

    def girar_pagina(self, idx, delta=90, selecionar=False):
        if not (0 <= idx < len(self.paginas)):
            return
        if selecionar and idx not in self.indices_selecionados:
            self.indices_selecionados = {idx}
            self.indice_selecionado = idx
            self._atualizar_estilos_cards()
            self._atualizar_badge_selecao()

        item = self.paginas[idx]
        item["rotacao"] = (item["rotacao"] + delta) % 360
        item["thumb"] = None
        era_salvo = self.salvo_recentemente
        self.salvo_recentemente = False
        self.agendar_salvar_estado_local()

        card_alvo = self.cards_por_idx.get(idx)
        if card_alvo and self.canvas.winfo_exists():
            foto = self._obter_thumb(item)
            iw, ih = foto.width(), foto.height()
            cx, cy = card_alvo["img_cx"], card_alvo["img_cy"]
            with suppress(tk.TclError):
                self.canvas.coords(
                    card_alvo["img_bg_id"],
                    cx - (iw / 2.0), cy - (ih / 2.0),
                    cx + (iw / 2.0), cy + (ih / 2.0),
                )
                self.canvas.itemconfig(card_alvo["img_id"], image=foto)
                rot = item["rotacao"] % 360
                self.canvas.itemconfig(card_alvo["rot_id"], text=f"↻ {rot}°" if rot else "")
            if era_salvo:
                self._atualizar_faixa_topo(atualizar_tabs=True)
        else:
            self.renderizar_grade(forcar=True, manter_scroll=True)

    def girar_selecionada(self, delta=90):
        if not self.indices_selecionados:
            return
        if len(self.indices_selecionados) == 1:
            self.girar_pagina(next(iter(self.indices_selecionados)), delta)
            return

        era_salvo = self.salvo_recentemente
        self.salvo_recentemente = False
        reconstruir = False

        for idx in sorted(self.indices_selecionados):
            if not (0 <= idx < len(self.paginas)):
                continue
            item = self.paginas[idx]
            item["rotacao"] = (item["rotacao"] + delta) % 360
            item["thumb"] = None
            card = self.cards_por_idx.get(idx)
            if card and self.canvas.winfo_exists():
                foto = self._obter_thumb(item)
                iw, ih = foto.width(), foto.height()
                cx, cy = card["img_cx"], card["img_cy"]
                with suppress(tk.TclError):
                    self.canvas.coords(
                        card["img_bg_id"],
                        cx - (iw / 2.0), cy - (ih / 2.0),
                        cx + (iw / 2.0), cy + (ih / 2.0),
                    )
                    self.canvas.itemconfig(card["img_id"], image=foto)
                    rot = item["rotacao"] % 360
                    self.canvas.itemconfig(card["rot_id"], text=f"↻ {rot}°" if rot else "")
            else:
                reconstruir = True

        self.agendar_salvar_estado_local()
        if reconstruir:
            self.renderizar_grade(forcar=True, manter_scroll=True)
        else:
            self.scroll_ctrl.agendar_scrollregion()
            if era_salvo:
                self._atualizar_faixa_topo(atualizar_tabs=True)

    def _apagar_arquivo_do_kit_e_pasta(self, caminho):
        """Remove todas as páginas do arquivo no kit e envia o PDF da pasta para a Lixeira."""
        chave = self._chave_arquivo(caminho)
        nome_arq = os.path.basename(caminho)

        if self._esta_na_pasta_kit(caminho) and os.path.isfile(caminho):
            try:
                enviar_para_lixeira(caminho)
            except OSError as e:
                messagebox.showerror(
                    "Erro ao enviar para a Lixeira",
                    f"Não foi possível mover '{nome_arq}' para a Lixeira:\n{e}\n\n"
                    "Verifique se o PDF não está aberto em outro programa.",
                    parent=self.root.winfo_toplevel(),
                )
                return False

        era_capa_externa = any(
            (not p.get("gerada_auto")) and self._chave_arquivo(p["caminho"]) == chave and p["ordem"] == 1
            for p in self.paginas
        )

        self.paginas = [
            p for p in self.paginas
            if p.get("gerada_auto") or self._chave_arquivo(p["caminho"]) != chave
        ]
        self.arquivos_mtime.pop(chave, None)
        self.paginas_removidas = {(a, n) for (a, n) in self.paginas_removidas if a != chave}
        self.indices_selecionados.clear()
        self.indice_selecionado = None
        self.salvo_recentemente = False
        self._invalidar_cache()

        if era_capa_externa:
            self.capa_removida_pelo_usuario = False
        self._gerar_ou_atualizar_capa_automatica(gerar_thumb=False)

        self.renderizar_grade(forcar=True, manter_scroll=True)
        self.salvar_estado_local()
        self.lbl_status.config(text=f"Documento '{nome_arq}' enviado para a Lixeira.")
        return True

    def apagar_documento_da_pasta(self, idx):
        if not (0 <= idx < len(self.paginas)):
            return
        alvo = self.paginas[idx]
        if alvo.get("gerada_auto"):
            self.remover_pagina(idx)
            return

        caminho = alvo["caminho"]
        nome_arq = os.path.basename(caminho)
        if not (self._esta_na_pasta_kit(caminho) and os.path.isfile(caminho)):
            messagebox.showwarning(
                "Arquivo fora da pasta do kit",
                f"O arquivo '{nome_arq}' não está dentro da pasta do kit e será apenas removido da lista.",
                parent=self.root.winfo_toplevel(),
            )
            self._apagar_arquivo_do_kit_e_pasta(caminho)
            return

        if messagebox.askyesno(
            "Enviar para a Lixeira",
            f"Deseja enviar '{nome_arq}' para a Lixeira do Windows?",
            parent=self.root.winfo_toplevel(),
        ):
            self._apagar_arquivo_do_kit_e_pasta(caminho)

    def remover_pagina(self, idx):
        if not (0 <= idx < len(self.paginas)):
            return

        alvo = self.paginas[idx]

        if alvo.get("gerada_auto"):
            self.paginas.pop(idx)
            self.capa_removida_pelo_usuario = True
            self.salvo_recentemente = False
            self.indices_selecionados.clear()
            self.indice_selecionado = None if not self.paginas else min(idx, len(self.paginas) - 1)
            self._invalidar_cache()
            self.renderizar_grade(forcar=True, manter_scroll=True)
            self.salvar_estado_local()
            return

        caminho = alvo["caminho"]
        chave = self._chave_arquivo(caminho)
        nome_arq = os.path.basename(caminho)
        esta_na_pasta = self._esta_na_pasta_kit(caminho) and os.path.isfile(caminho)

        pags_do_doc = [
            p for p in self.paginas
            if not p.get("gerada_auto") and self._chave_arquivo(p["caminho"]) == chave
        ]

        if esta_na_pasta:
            if len(pags_do_doc) > 1:
                resp = messagebox.askyesnocancel(
                    "Enviar documento para a Lixeira",
                    f"O arquivo '{nome_arq}' possui {len(pags_do_doc)} páginas no kit.\n\n"
                    "• Sim: Enviar o documento inteiro (todas as páginas) para a Lixeira.\n"
                    "• Não: Remover apenas esta página do kit (mantém o PDF na pasta).\n"
                    "• Cancelar: Não fazer nada.",
                    parent=self.root.winfo_toplevel(),
                )
                if resp is None:
                    return
                if resp is True:
                    self._apagar_arquivo_do_kit_e_pasta(caminho)
                    return
            else:
                if not messagebox.askyesno(
                    "Enviar para a Lixeira",
                    f"Deseja enviar '{nome_arq}' para a Lixeira do Windows?",
                    parent=self.root.winfo_toplevel(),
                ):
                    return
                self._apagar_arquivo_do_kit_e_pasta(caminho)
                return

        removida = self.paginas.pop(idx)
        self.salvo_recentemente = False
        self._invalidar_cache()
        self.paginas_removidas.add((chave, int(removida["num_pagina"])))
        self.indices_selecionados.clear()

        if removida["ordem"] == 1:
            self.capa_removida_pelo_usuario = True
        else:
            self._gerar_ou_atualizar_capa_automatica(gerar_thumb=False)

        self.indice_selecionado = None if not self.paginas else min(idx, len(self.paginas) - 1)
        self.renderizar_grade(forcar=True, manter_scroll=True)
        self.salvar_estado_local()

    def remover_varias_paginas(self, indices):
        indices_set = {i for i in indices if 0 <= i < len(self.paginas)}
        if not indices_set:
            return

        pags_por_chave = {}
        sel_por_chave = {}
        caminhos_por_chave = {}
        for i, p in enumerate(self.paginas):
            if p.get("gerada_auto"):
                continue
            ch = self._chave_arquivo(p["caminho"])
            pags_por_chave[ch] = pags_por_chave.get(ch, 0) + 1
            caminhos_por_chave[ch] = p["caminho"]
            if i in indices_set:
                sel_por_chave[ch] = sel_por_chave.get(ch, 0) + 1

        arqs_completos = [
            caminhos_por_chave[ch]
            for ch, qtd_sel in sel_por_chave.items()
            if qtd_sel >= pags_por_chave.get(ch, 0)
            and self._esta_na_pasta_kit(caminhos_por_chave[ch])
            and os.path.isfile(caminhos_por_chave[ch])
        ]

        enviar_lixeira_completos = False
        if arqs_completos:
            resp = messagebox.askyesnocancel(
                "Remover páginas selecionadas",
                f"Você selecionou {len(indices_set)} página(s) ({len(arqs_completos)} arquivo(s) completo(s) da pasta).\n\n"
                "• Sim: Remover do kit e enviar os arquivo(s) completo(s) para a Lixeira.\n"
                "• Não: Remover apenas do kit (mantém os PDFs na pasta).\n"
                "• Cancelar: Não fazer nada.",
                parent=self.root.winfo_toplevel(),
            )
            if resp is None:
                return
            enviar_lixeira_completos = bool(resp)
        else:
            if not messagebox.askyesno(
                "Remover páginas selecionadas",
                f"Deseja remover as {len(indices_set)} páginas selecionadas do kit?",
                parent=self.root.winfo_toplevel(),
            ):
                return

        erros_lixeira = []
        chaves_apagadas = set()
        if enviar_lixeira_completos:
            for cam in arqs_completos:
                try:
                    enviar_para_lixeira(cam)
                    chaves_apagadas.add(self._chave_arquivo(cam))
                except OSError as e:
                    erros_lixeira.append(f"{os.path.basename(cam)}: {e}")

        for i in sorted(indices_set, reverse=True):
            rem = self.paginas.pop(i)
            if rem.get("gerada_auto"):
                self.capa_removida_pelo_usuario = True
            else:
                ch = self._chave_arquivo(rem["caminho"])
                if ch in chaves_apagadas:
                    self.arquivos_mtime.pop(ch, None)
                    self.paginas_removidas = {(a, n) for (a, n) in self.paginas_removidas if a != ch}
                else:
                    self.paginas_removidas.add((ch, int(rem["num_pagina"])))
                if rem["ordem"] == 1 and ch not in chaves_apagadas:
                    self.capa_removida_pelo_usuario = True

        self.indices_selecionados.clear()
        self.indice_selecionado = None
        self.salvo_recentemente = False
        self._invalidar_cache()
        self._gerar_ou_atualizar_capa_automatica(gerar_thumb=False)
        self.renderizar_grade(forcar=True, manter_scroll=True)
        self.salvar_estado_local()

        if erros_lixeira:
            messagebox.showerror(
                "Erro ao enviar para a Lixeira",
                "Alguns arquivos não puderam ser movidos para a Lixeira:\n\n" + "\n".join(erros_lixeira),
                parent=self.root.winfo_toplevel(),
            )
        elif chaves_apagadas:
            self.lbl_status.config(
                text=f"{len(indices_set)} página(s) removida(s) e {len(chaves_apagadas)} arquivo(s) enviado(s) para a Lixeira."
            )
        else:
            self.lbl_status.config(text=f"{len(indices_set)} página(s) removida(s) do kit.")

    def remover_selecionada(self):
        if not self.indices_selecionados:
            return
        if len(self.indices_selecionados) == 1:
            self.remover_pagina(next(iter(self.indices_selecionados)))
        else:
            self.remover_varias_paginas(sorted(self.indices_selecionados))

    def limpar_tudo(self):
        if self.paginas and messagebox.askyesno(
            "Confirmar",
            "Deseja remover todas as páginas e limpar as edições salvas deste kit?"
        ):
            self._liberar_imagens_paginas()
            self.paginas.clear()
            self.contador_docs = 0
            self.indice_selecionado = None
            self.indices_selecionados.clear()
            self.ordem_ativa_sidebar = None
            self.arquivos_mtime.clear()
            self.paginas_removidas.clear()
            self.capa_dados_manuais.clear()
            self.capa_status_manuais.clear()
            self.capa_removida_pelo_usuario = False
            self.salvo_recentemente = False
            self.ultimo_arquivo_salvo = ""
            self._ultimo_estado_config = None
            self._invalidar_cache()
            cfg_path = obter_caminho_estado_pasta(self.pasta_origem)
            if cfg_path and os.path.isfile(cfg_path):
                with suppress(OSError):
                    os.remove(cfg_path)
            self.renderizar_grade(forcar=True, manter_scroll=False)

    def obter_pendencias_kit(self):
        analise = self.obter_analise()
        pendencias = []
        for ordem, titulo, _ in CRITERIOS_KIT:
            estado = analise[ordem]["estado"]
            if estado == "apenas_capa" or (ordem != 15 and estado == "faltando"):
                pendencias.append(f"• {ordem:02d} - {titulo}")
        return pendencias

    def obter_resumo_pendencias(self):
        """
        Retorna Kit, Data Execução, Encarregado, todos os documentos pendentes
        e Status de cada kit aberto na sessão para o relatório de pendências em PDF.
        """
        if not self.pasta_origem and not self.paginas:
            return None

        analise = self.obter_analise()
        lista_faltantes = []
        for ordem, titulo, _ in CRITERIOS_KIT:
            estado = analise[ordem]["estado"]
            if estado == "apenas_capa" or (ordem != 15 and estado == "faltando"):
                lista_faltantes.append(titulo)

        tem_pendencia = bool(lista_faltantes)
        if tem_pendencia:
            texto_pendencias = ", ".join(lista_faltantes)
            status_kit = "Pendente"
        elif self.salvo_recentemente:
            texto_pendencias = "Sem pendências"
            status_kit = "Concluído"
        else:
            texto_pendencias = "Sem pendências (falta salvar PDF)"
            status_kit = "Em Andamento"

        item_capa = next((p for p in self.paginas if p["ordem"] == 1), None)
        dados_capa = (
            item_capa.get("dados_capa")
            if (item_capa and isinstance(item_capa.get("dados_capa"), dict))
            else {}
        )

        id_kit = self.obter_id_capa_atual() or self.obter_titulo_aba()
        data_str = (
            self.capa_dados_manuais.get("data")
            or dados_capa.get("data")
            or self.meta_pasta.get("data")
            or ""
        ).strip()
        equipe = (
            self.capa_dados_manuais.get("equipe")
            or dados_capa.get("equipe")
            or self.meta_pasta.get("equipe")
            or ""
        ).strip().upper()

        if (not data_str or not equipe) and self.paginas:
            meta_pdf = extrair_metadados_do_kit(self.paginas)
            if not data_str:
                data_str = (meta_pdf.get("data") or "").strip()
            if not equipe:
                equipe = (meta_pdf.get("equipe") or "").strip().upper()

        data_obj = parsear_data_kit(data_str)
        if data_obj is not None:
            data_str = data_obj.strftime("%d/%m/%Y")

        dias_atraso = (date.today() - data_obj).days if data_obj is not None else None
        em_atraso = (
            (not self.salvo_recentemente)
            and (dias_atraso is not None)
            and (dias_atraso > DIAS_ATRASO_KIT)
        )

        return {
            "kit": id_kit,
            "data_obj": data_obj,
            "data_str": data_str,
            "encarregado": equipe,
            "pendencias": texto_pendencias,
            "status": status_kit,
            "tem_pendencia": tem_pendencia,
            "dias_atraso": dias_atraso,
            "em_atraso": em_atraso,
        }

    def extrair_itens_para_salvar(self):
        return [
            (p["caminho"], p["num_pagina"], p["rotacao"] % 360, p["ordem"], p["criterio"])
            for p in self.paginas
        ]

    def registrar_kit_salvo(self, arquivo_saida, tamanho_mb):
        self.ultimo_arquivo_salvo = arquivo_saida
        self.salvo_recentemente = True
        if self._esta_na_pasta_kit(arquivo_saida):
            self.arquivos_ignorados.add(os.path.basename(arquivo_saida).lower())
        self.app.registrar_id_salvo_do_arquivo(arquivo_saida)
        self.salvar_estado_local()
        self.lbl_status.config(text=f"Kit salvo ({tamanho_mb:.2f} MB): {os.path.basename(arquivo_saida)}")
        self._atualizar_faixa_topo()

    def salvar_kit(self):
        if not self.paginas:
            messagebox.showwarning("Aviso", "Adicione pelo menos uma página para salvar.")
            return

        pendencias = self.obter_pendencias_kit()
        if pendencias and not messagebox.askyesno(
            "Itens pendentes",
            "Os seguintes itens estão pendentes:\n\n"
            + "\n".join(pendencias)
            + "\n\nDeseja salvar o PDF mesmo assim?",
        ):
            return

        nome_sugerido = extrair_nome_kit_da_capa(self.paginas)
        pasta_ini = self.pasta_origem if os.path.isdir(self.pasta_origem) else None
        arquivo_saida = filedialog.asksaveasfilename(
            title="Salvar Kit PDF como...",
            defaultextension=".pdf",
            initialdir=pasta_ini,
            initialfile=nome_sugerido,
            filetypes=[("Arquivos PDF", "*.pdf")],
        )
        if not arquivo_saida:
            return

        padronizar_a4 = self.var_padronizar_a4.get()
        nivel_comp = self.var_compactacao_diario.get()
        itens_salvar = self.extrair_itens_para_salvar()

        self.lbl_status.config(text="Montando e compactando PDF final... aguarde.")

        def worker(_estado, atualizar_etapa):
            return montar_e_salvar_pdf_kit(
                itens_salvar, arquivo_saida,
                padronizar_a4=padronizar_a4, nivel_comp=nivel_comp,
                callback_progresso=atualizar_etapa,
            )

        def ao_sucesso(tamanho_mb):
            self.registrar_kit_salvo(arquivo_saida, tamanho_mb)
            modo = " (padronizado em A4)" if padronizar_a4 else ""
            if messagebox.askyesno(
                "Kit salvo com sucesso",
                f"Kit salvo com sucesso{modo}!\n\n"
                f"Arquivo: {arquivo_saida}\n"
                f"Compactação: {nivel_comp}\n"
                f"Tamanho final: {tamanho_mb:.2f} MB\n\n"
                "Deseja abrir a pasta do kit agora?",
            ):
                self.abrir_pasta_kit()

        def ao_erro(erro):
            self.lbl_status.config(text="Erro ao salvar o kit.")
            messagebox.showerror("Erro", f"Não foi possível salvar o kit:\n{erro}")

        self.app._executar_tarefa_com_progresso(
            "💾 Salvando Kit PDF...",
            "Iniciando montagem do Kit...",
            "Concluído! Kit salvo com sucesso.",
            worker,
            ao_sucesso,
            ao_erro,
        )

# === FIM DA PARTE 3 DE 4 — COLE A PARTE 4 LOGO ABAIXO ===
# === INÍCIO DA PARTE 4 DE 4 ===

# =============================================================================
# APLICAÇÃO PRINCIPAL
# (ABAS ARRASTÁVEIS COM SCROLL HORIZONTAL + LOTE + PENDÊNCIAS PDF + MENSAL)
# =============================================================================
class MontadorKitPDF:
    _ATALHOS_ROOT = (
        "<MouseWheel>",
        "<Button-4>",
        "<Button-5>",
        "<Delete>",
        "<Left>",
        "<Right>",
        "<F5>",
        "<Escape>",
        "r",
        "R",
        "l",
        "L",
        "<Control-a>",
        "<Control-A>",
        "<Control-t>",
        "<Control-T>",
        "<Control-w>",
        "<Control-W>",
        "<Control-s>",
        "<Control-S>",
    )

    def __init__(self, root, voltar_menu_callback=None):
        self.root = root
        self.root._modulo_ativo = self
        self.voltar_menu_callback = voltar_menu_callback
        self._binds_topo = []
        self._frame_raiz = None

        topo = self.root.winfo_toplevel()
        eh_standalone = (not self.voltar_menu_callback) and (topo == self.root)
        with suppress(tk.TclError):
            self.root.configure(bg=TEMA["bg_app"])
        with suppress(tk.TclError):
            topo.title("Preparatório Kit de Ensaios — Múltiplos Kits em Abas e Consolidado Mensal")
        if eh_standalone:
            posicionar_janela(self.root, 1460, 840)
            sw = self.root.winfo_screenwidth()
            self.root.minsize(min(1260, max(960, sw - 60)), 640)

        self.config = carregar_config()
        self.ultimo_id_kit = self.config.get("ultimo_id_kit", "")
        self.ausente_padrao = self.config.get("ausente_padrao", "NA")
        self.logo_esq = self.config.get("logo_esq", "")
        self.logo_dir = self.config.get("logo_dir", "")

        self.abas_kits = []
        self.aba_ativa = None
        self.seq_abas = 0
        self.modo_atual = "diario"

        # Estado de arraste das abas (Drag & Drop) e atualização in-place sem flicker
        self._tab_widgets = []  # [(frame_tab, aba), ...]
        self._ordem_ids_abas = ()
        self._assinatura_abas = None
        self._tab_drag_aba = None
        self._tab_drag_alvo = None
        self._tab_drag_ativo = False
        self._tab_drag_inicio_x = 0
        self._tab_ghost = None
        self._zoom_scroll_accum = 0.0

        # Estado do Consolidado Mensal
        self.kits_mes = []
        self.ultimo_mensal_salvo = ""
        self.var_compactacao_mes = tk.StringVar(value=COMPACTACAO_PADRAO)

        with congelar_redesenho(self.root):
            self._configurar_estilos_ttk()
            self._construir_interface()
            self._configurar_atalhos()

            # Garante gravação imediata de todos os .kit_config.json ao fechar janela standalone
            if eh_standalone:
                self.root.protocol("WM_DELETE_WINDOW", self._ao_fechar_janela)

            self.nova_aba_kit(selecionar=True)
            self._frame_raiz.pack(fill=tk.BOTH, expand=True)

    def _configurar_estilos_ttk(self):
        estilo = ttk.Style()
        with suppress(tk.TclError):
            estilo.theme_use("clam")

        estilo.configure(
            "Kit.Horizontal.TProgressbar",
            troughcolor=TEMA["bg_section"],
            background=TEMA["teal"],
            bordercolor=TEMA["bg_section"],
            lightcolor=TEMA["teal"],
            darkcolor=TEMA["teal"],
            thickness=5,
        )

        estilo.configure(
            "Dark.TCombobox",
            fieldbackground=TEMA["bg_input"],
            background=TEMA["btn_dark"],
            foreground=TEMA["text_primary"],
            arrowcolor=TEMA["text_primary"],
            bordercolor=TEMA["border_strong"],
            lightcolor=TEMA["border_strong"],
            darkcolor=TEMA["border_strong"],
        )
        estilo.map(
            "Dark.TCombobox",
            fieldbackground=[("readonly", TEMA["bg_input"])],
            foreground=[("readonly", TEMA["text_primary"])],
            selectbackground=[("readonly", TEMA["blue_btn"])],
            selectforeground=[("readonly", "#FFFFFF")],
        )

        estilo.configure(
            "Modern.Treeview",
            background=TEMA["bg_card"],
            foreground=TEMA["text_primary"],
            fieldbackground=TEMA["bg_card"],
            rowheight=32,
            font=("Segoe UI", 9),
            borderwidth=0,
        )
        estilo.configure(
            "Modern.Treeview.Heading",
            background=TEMA["bg_section"],
            foreground=TEMA["text_secondary"],
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padding=[8, 6],
        )
        estilo.map(
            "Modern.Treeview",
            background=[("selected", TEMA["blue_btn"])],
            foreground=[("selected", "#FFFFFF")],
        )

    def _persistir_config(self):
        self.config["ultimo_id_kit"] = self.ultimo_id_kit
        self.config["ausente_padrao"] = self.ausente_padrao
        self.config["logo_esq"] = self.logo_esq
        self.config["logo_dir"] = self.logo_dir
        salvar_config(self.config)

    def encontrar_aba_por_pasta(self, pasta, ignorar_aba=None):
        """Retorna a aba já aberta para a pasta informada (evita abas duplicadas do mesmo kit)."""
        alvo = normalizar_caminho(pasta)
        if not alvo:
            return None
        for aba in self.abas_kits:
            if aba is ignorar_aba:
                continue
            if aba.pasta_origem and normalizar_caminho(aba.pasta_origem) == alvo:
                return aba
        return None

    def obter_pastas_abertas(self):
        """Conjunto normalizado de todas as pastas de kits atualmente abertas em abas."""
        return {
            normalizar_caminho(aba.pasta_origem)
            for aba in self.abas_kits
            if aba.pasta_origem
        }

    def sugerir_id_para_aba(self, aba_alvo):
        candidatos = []
        if self.ultimo_id_kit and self.ultimo_id_kit.isdigit():
            candidatos.append((int(self.ultimo_id_kit), len(self.ultimo_id_kit)))

        for aba in self.abas_kits:
            if aba is aba_alvo:
                continue
            id_outra = aba.obter_id_capa_atual()
            if id_outra.isdigit():
                candidatos.append((int(id_outra), len(id_outra)))

        if not candidatos:
            return ""
        maior_val, largura = max(candidatos, key=lambda x: x[0])
        return str(maior_val + 1).zfill(largura)

    def registrar_id_salvo_do_arquivo(self, arquivo_saida):
        m_kit_salvo = RX_KIT_ARQUIVO.search(os.path.basename(arquivo_saida))
        if m_kit_salvo:
            novo_id = m_kit_salvo.group(1)
            if not self.ultimo_id_kit.isdigit() or (novo_id.isdigit() and int(novo_id) >= int(self.ultimo_id_kit)):
                self.ultimo_id_kit = novo_id
            self._persistir_config()

    def _encerrar_recursos(self):
        if hasattr(self, "scroll_tabs_ctrl") and self.scroll_tabs_ctrl is not None:
            self.scroll_tabs_ctrl.cancelar()
        if self._tab_ghost:
            with suppress(Exception):
                self._tab_ghost.destroy()
            self._tab_ghost = None

        for aba in list(self.abas_kits):
            aba.limpar_recursos()

    def _ao_fechar_janela(self):
        self._encerrar_recursos()
        with suppress(Exception):
            self.root.destroy()

    def obter_largura_canvas_estimada(self):
        if self.aba_ativa is not None and hasattr(self.aba_ativa, "canvas"):
            with suppress(Exception):
                cw = self.aba_ativa.canvas.winfo_width()
                if cw > 150:
                    return cw
        if hasattr(self, "container_kits") and self.container_kits.winfo_exists():
            with suppress(Exception):
                w_cont = self.container_kits.winfo_width()
                if w_cont > 360:
                    return max(260, w_cont - 258 - 1 - 24 - 18)
        with suppress(Exception):
            w_root = self.root.winfo_width()
            if w_root > 360:
                return max(260, w_root - 258 - 1 - 24 - 18)
        return 1120

    def _voltar_ao_menu(self):
        self._limpar_atalhos_topo()
        with congelar_redesenho(self.root):
            self._encerrar_recursos()
            if getattr(self.root, "_modulo_ativo", None) is self:
                self.root._modulo_ativo = None
            if self._frame_raiz is not None:
                with suppress(tk.TclError):
                    self._frame_raiz.pack_forget()
                    self._frame_raiz.destroy()
                self._frame_raiz = None
            if self.voltar_menu_callback:
                self.voltar_menu_callback()

    def _construir_interface(self):
        self._frame_raiz = tk.Frame(self.root, bg=TEMA["bg_app"])

        # 1. Cabeçalho Superior Dark (Ações Globais com destaque colorido discreto)
        header = tk.Frame(self._frame_raiz, bg=TEMA["bg_header"], height=50, padx=14)
        header.pack(fill=tk.X)
        header.pack_propagate(False)

        bloco_tit = tk.Frame(header, bg=TEMA["bg_header"])
        bloco_tit.pack(side=tk.LEFT, pady=6)

        tk.Label(
            bloco_tit, text="🗂️", bg=TEMA["bg_header"], fg=TEMA["text_primary"],
            font=("Segoe UI", 14)
        ).pack(side=tk.LEFT, padx=(0, 8))

        tk.Label(
            bloco_tit, text="PREPARATÓRIO KIT DE ENSAIOS",
            bg=TEMA["bg_header"], fg=TEMA["text_primary"],
            font=("Segoe UI", 11, "bold"), anchor="w"
        ).pack(side=tk.LEFT)

        frame_dir = tk.Frame(header, bg=TEMA["bg_header"])
        frame_dir.pack(side=tk.RIGHT, pady=9)

        # Ações globais em lote (exibidas somente no modo Kits Diários)
        self.frame_acoes_lote_header = tk.Frame(frame_dir, bg=TEMA["bg_header"])
        self.frame_acoes_lote_header.pack(side=tk.LEFT)

        b_lote = criar_botao(
            self.frame_acoes_lote_header, "📂 Abrir Lote", self.abrir_varios_kits_lote,
            TEMA["amber_soft"], TEMA["amber_text"], "#4A3818",
            padx=10, pady=5, font_size=8, bold=True, border_color=TEMA["amber_hover"]
        )
        b_lote.pack(side=tk.LEFT, padx=(0, 6))
        vincular_tooltip(b_lote, "Abrir várias pastas de kits em abas simultâneas")

        b_sal_todos = criar_botao(
            self.frame_acoes_lote_header, "💾 Salvar Todos", self.salvar_todos_kits_lote,
            TEMA["green_soft"], TEMA["green"], "#1F4536",
            padx=11, pady=5, font_size=8, bold=True, border_color=TEMA["green_btn"]
        )
        b_sal_todos.pack(side=tk.LEFT, padx=(0, 6))
        vincular_tooltip(b_sal_todos, "Exportar todos os kits abertos em lote")

        b_pend = criar_botao(
            self.frame_acoes_lote_header, "📋 Pendências", self.exportar_relatorio_pendencias_pdf,
            TEMA["red_soft"], TEMA["red"], "#4D242B",
            padx=10, pady=5, font_size=8, bold=True, border_color=TEMA["red_btn"]
        )
        b_pend.pack(side=tk.LEFT)
        vincular_tooltip(b_pend, "Gerar relatório de pendências dos kits abertos (.pdf)")

        tk.Frame(self.frame_acoes_lote_header, bg=TEMA["border"], width=1).pack(
            side=tk.LEFT, fill=tk.Y, padx=10, pady=2
        )

        self.btn_alternar_modo = criar_botao(
            frame_dir, "📚 Mensal", self._alternar_modo_visao,
            TEMA["blue_soft"], TEMA["sky"], "#243A5E",
            padx=12, pady=5, font_size=8, bold=True, border_color=TEMA["blue_btn"]
        )
        self.btn_alternar_modo.pack(side=tk.LEFT)
        vincular_tooltip(self.btn_alternar_modo, "Alternar entre Kits Diários e Consolidado Mensal")

        if self.voltar_menu_callback:
            criar_botao(
                frame_dir, "← Menu", self._voltar_ao_menu,
                TEMA["btn_dark"], TEMA["text_secondary"], TEMA["btn_dark_hover"],
                padx=10, pady=5, font_size=8, border_color=TEMA["border_strong"]
            ).pack(side=tk.LEFT, padx=(6, 0))

        tk.Frame(self._frame_raiz, bg=TEMA["border"], height=1).pack(fill=tk.X)

        self.wrap_visoes = tk.Frame(self._frame_raiz, bg=TEMA["bg_app"])
        self.wrap_visoes.pack(fill=tk.BOTH, expand=True)

        self.view_diario = tk.Frame(self.wrap_visoes, bg=TEMA["bg_app"])
        self.view_mensal = tk.Frame(self.wrap_visoes, bg=TEMA["bg_app"])

        self._construir_area_kits_em_abas()
        self._construir_aba_mensal()

        self.view_mensal.place(relx=0, rely=0, relwidth=1.0, relheight=1.0)
        self.view_diario.place(relx=0, rely=0, relwidth=1.0, relheight=1.0)
        self.view_diario.tkraise()

    def _alternar_modo_visao(self):
        alvo_freeze = self._frame_raiz or self.root
        with congelar_redesenho(alvo_freeze):
            if self.modo_atual == "diario":
                self.modo_atual = "mensal"
                self.frame_acoes_lote_header.pack_forget()
                self.view_mensal.tkraise()
                self.btn_alternar_modo.config(text="📄 Kits Diários")
            else:
                self.modo_atual = "diario"
                self.frame_acoes_lote_header.pack(side=tk.LEFT, before=self.btn_alternar_modo)
                self.view_diario.tkraise()
                self.btn_alternar_modo.config(text="📚 Mensal")
                if self.aba_ativa is not None:
                    self.aba_ativa.scroll_ctrl.agendar_scrollregion()

    def exportar_relatorio_pendencias_pdf(self):
        """Gera o PDF de levantamento abrangendo kits abertos com mais de 3 dias e seus documentos pendentes."""
        hoje = date.today()
        registros = []
        qtd_ignorados_recentes = 0
        for aba in self.abas_kits:
            resumo = aba.obter_resumo_pendencias()
            if resumo is None:
                continue
            if kit_em_carencia_pendencia(resumo, data_ref=hoje):
                qtd_ignorados_recentes += 1
                continue
            registros.append(resumo)

        if not registros:
            if qtd_ignorados_recentes > 0:
                messagebox.showinfo(
                    "Nenhum kit para o relatório",
                    f"Nenhum kit aberto possui mais de {DIAS_CARENCIA_PENDENCIA} dias para entrar no PDF de pendências.\n\n"
                    f"{qtd_ignorados_recentes} kit(s) com {DIAS_CARENCIA_PENDENCIA} dias ou menos foram desconsiderado(s).",
                    parent=self.root.winfo_toplevel(),
                )
            else:
                messagebox.showinfo(
                    "Nenhum kit aberto",
                    "Abra pelo menos um kit (pasta ou PDFs) na sessão para gerar o PDF de pendências.",
                    parent=self.root.winfo_toplevel(),
                )
            return

        def _chave_kit(r):
            k = str(r["kit"]).strip()
            return (0, int(k), "") if k.isdigit() else (1, 0, k.lower())

        registros.sort(key=_chave_kit)

        pasta_ini = None
        for aba in self.abas_kits:
            if aba.pasta_origem and os.path.isdir(aba.pasta_origem):
                pasta_ini = os.path.dirname(os.path.normpath(aba.pasta_origem))
                break

        nome_padrao = f"Levantamento_Pendencias_Kits_{date.today().strftime('%d-%m-%Y')}.pdf"
        arquivo_saida = filedialog.asksaveasfilename(
            parent=self.root.winfo_toplevel(),
            title="Salvar Relatório de Pendências em PDF...",
            defaultextension=".pdf",
            initialdir=pasta_ini,
            initialfile=nome_padrao,
            filetypes=[("Arquivo PDF", "*.pdf")],
        )
        if not arquivo_saida:
            return

        try:
            gerar_relatorio_pendencias_pdf(registros, arquivo_saida)
        except Exception as e:
            messagebox.showerror(
                "Erro ao gerar PDF",
                f"Não foi possível salvar o relatório de pendências:\n{e}",
                parent=self.root.winfo_toplevel(),
            )
            return

        qtd_pendentes = sum(1 for r in registros if r["tem_pendencia"])
        qtd_atrasados = sum(1 for r in registros if r.get("em_atraso"))
        linha_ign = (
            f"Kits omitidos (≤{DIAS_CARENCIA_PENDENCIA} dias): {qtd_ignorados_recentes}\n"
            if qtd_ignorados_recentes
            else ""
        )
        if messagebox.askyesno(
            "PDF gerado com sucesso",
            f"Relatório de pendências salvo em PDF!\n\n"
            f"Kits listados no PDF: {len(registros)}\n"
            f"Kits com pendências: {qtd_pendentes}\n"
            f"Kits em atraso (>{DIAS_ATRASO_KIT} dias): {qtd_atrasados}\n"
            f"{linha_ign}"
            f"Arquivo: {arquivo_saida}\n\n"
            "Deseja abrir o PDF agora?",
            parent=self.root.winfo_toplevel(),
        ):
            try:
                if sys.platform.startswith("win"):
                    os.startfile(arquivo_saida)
                elif sys.platform == "darwin":
                    subprocess.Popen(["open", arquivo_saida])
                else:
                    subprocess.Popen(["xdg-open", arquivo_saida])
            except Exception:
                abrir_pasta_no_explorador(arquivo_saida)

    # =========================================================================
    # BARRA DE ABAS COMPACTA ARRASTÁVEL (SCROLL HORIZONTAL + "+" + LEGENDA)
    # =========================================================================
    def _construir_area_kits_em_abas(self):
        self.tabbar_outer = tk.Frame(self.view_diario, bg=TEMA["bg_tabbar"], height=34)
        self.tabbar_outer.pack(fill=tk.X)
        self.tabbar_outer.pack_propagate(False)

        # Linha inferior contínua da barra de guias (interrompida sob a guia aberta para mesclar com a toolbar)
        tk.Frame(self.tabbar_outer, bg=TEMA["border"], height=1).place(
            relx=0, rely=1.0, relwidth=1.0, anchor="sw"
        )

        criar_botao(
            self.tabbar_outer, "‹", lambda: self.scroll_tabs_ctrl.rolar_passos(-2),
            TEMA["bg_tabbar"], TEMA["text_secondary"], TEMA["bg_tab_hover"],
            padx=6, pady=2, font_size=10, bold=True
        ).pack(side=tk.LEFT, fill=tk.Y, pady=(0, 1))

        b_nova = criar_botao(
            self.tabbar_outer, "+", lambda: self.nova_aba_kit(selecionar=True),
            TEMA["teal_soft"], TEMA["green"], TEMA["teal_hover"],
            padx=8, pady=1, font_size=10, bold=True, border_color=TEMA["teal_btn"]
        )
        b_nova.pack(side=tk.LEFT, padx=(2, 6), pady=(3, 4))
        vincular_tooltip(b_nova, "Nova aba de kit (Ctrl+T)")

        # Direita: contador compacto de abas (legenda das cores fica no canto inferior direito)
        bloco_status_tabs = tk.Frame(self.tabbar_outer, bg=TEMA["bg_tabbar"])
        bloco_status_tabs.pack(side=tk.RIGHT, padx=(6, 12), pady=(0, 1))

        self.lbl_resumo_abas = tk.Label(
            bloco_status_tabs, text="1 aba", bg=TEMA["bg_tabbar"], fg=TEMA["text_secondary"],
            font=("Segoe UI", 8), anchor="e"
        )
        self.lbl_resumo_abas.pack(side=tk.LEFT)

        tk.Frame(self.tabbar_outer, bg=TEMA["border"], width=1).pack(side=tk.RIGHT, fill=tk.Y, pady=(5, 6))

        criar_botao(
            self.tabbar_outer, "›", lambda: self.scroll_tabs_ctrl.rolar_passos(2),
            TEMA["bg_tabbar"], TEMA["text_secondary"], TEMA["bg_tab_hover"],
            padx=6, pady=2, font_size=10, bold=True
        ).pack(side=tk.RIGHT, fill=tk.Y, pady=(0, 1))

        self.canvas_tabs = tk.Canvas(
            self.tabbar_outer, bg=TEMA["bg_tabbar"], height=34, highlightthickness=0, bd=0
        )
        self.frame_tabs = tk.Frame(self.canvas_tabs, bg=TEMA["bg_tabbar"])
        self.scroll_tabs_ctrl = ControladorScrollCanvas(
            self.canvas_tabs, self.frame_tabs, passo_px=28, linhas_por_tick=2, horizontal=True
        )
        self._linha_base_tabs_id = self.canvas_tabs.create_line(
            0, 33, 4000, 33, fill=TEMA["border"], width=1
        )
        self._canvas_tabs_win_id = self.canvas_tabs.create_window(
            (0, 0), window=self.frame_tabs, anchor="nw", height=34
        )
        self.frame_tabs.bind("<Configure>", self._sincronizar_linha_base_tabs)
        self.canvas_tabs.bind("<Configure>", self._sincronizar_linha_base_tabs)
        self.canvas_tabs.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.container_kits = tk.Frame(self.view_diario, bg=TEMA["bg_app"])
        self.container_kits.pack(fill=tk.BOTH, expand=True)

    def _sincronizar_linha_base_tabs(self, _event=None):
        if not self.canvas_tabs.winfo_exists():
            return
        cw = max(1, self.canvas_tabs.winfo_width())
        ch = max(1, self.canvas_tabs.winfo_height())
        req_w = max(cw, self.frame_tabs.winfo_reqwidth())
        self.canvas_tabs.itemconfig(self._canvas_tabs_win_id, height=ch)
        self.canvas_tabs.coords(self._linha_base_tabs_id, 0, ch - 1, req_w, ch - 1)
        self.scroll_tabs_ctrl.agendar_scrollregion()

    def _iniciar_drag_tab(self, event, aba):
        """Inicia seleção ou arraste da aba atualizando o destaque in-place sem destruir widgets."""
        self._tab_drag_aba = aba
        self._tab_drag_alvo = aba
        self._tab_drag_ativo = False
        self._tab_drag_inicio_x = event.x_root
        self._exibir_conteudo_aba(aba)
        self.atualizar_barra_abas()

    def _mover_drag_tab(self, event):
        if self._tab_drag_aba is None:
            return

        if not self._tab_drag_ativo and abs(event.x_root - self._tab_drag_inicio_x) > 6:
            self._tab_drag_ativo = True
            self._criar_ghost_tab(self._tab_drag_aba)

        if not self._tab_drag_ativo:
            return

        if self._tab_ghost and self._tab_ghost.winfo_exists():
            self._tab_ghost.geometry(f"+{event.x_root + 10}+{event.y_root + 12}")

        alvo_encontrado = None
        for w_tab, aba_w in self._tab_widgets:
            if not w_tab.winfo_exists():
                continue
            if event.x_root <= (w_tab.winfo_rootx() + w_tab.winfo_width()):
                alvo_encontrado = aba_w
                break

        if alvo_encontrado is None and self._tab_widgets:
            alvo_encontrado = self._tab_widgets[-1][1]

        if alvo_encontrado is not None and alvo_encontrado is not self._tab_drag_alvo:
            self._tab_drag_alvo = alvo_encontrado
            self._destacar_drop_tab(alvo_encontrado)

    def _finalizar_drag_tab(self, _event):
        if self._tab_ghost:
            with suppress(Exception):
                self._tab_ghost.destroy()
            self._tab_ghost = None

        origem = self._tab_drag_aba
        destino = self._tab_drag_alvo
        ativo = self._tab_drag_ativo

        self._tab_drag_aba = None
        self._tab_drag_alvo = None
        self._tab_drag_ativo = False

        if origem is None:
            return

        if (
            ativo
            and destino is not None
            and origem is not destino
            and origem in self.abas_kits
            and destino in self.abas_kits
        ):
            idx_orig = self.abas_kits.index(origem)
            idx_dest = self.abas_kits.index(destino)
            self.abas_kits.insert(idx_dest, self.abas_kits.pop(idx_orig))

        self.selecionar_aba(origem)

    def _criar_ghost_tab(self, aba):
        if self._tab_ghost:
            with suppress(Exception):
                self._tab_ghost.destroy()
        self._tab_ghost = tk.Toplevel(self.root)
        self._tab_ghost.overrideredirect(True)
        self._tab_ghost.attributes("-alpha", 0.90)
        self._tab_ghost.attributes("-topmost", True)

        pill = tk.Frame(
            self._tab_ghost, bg=TEMA["blue_btn"], padx=10, pady=3,
            highlightbackground=TEMA["teal"], highlightthickness=1
        )
        pill.pack()
        tk.Label(
            pill, text=f"⇄ {aba.obter_titulo_aba()}",
            bg=TEMA["blue_btn"], fg="#FFFFFF", font=("Segoe UI", 8, "bold")
        ).pack()

    def _destacar_drop_tab(self, aba_alvo):
        for w_tab, aba_w in self._tab_widgets:
            if not w_tab.winfo_exists():
                continue
            b_esq = getattr(w_tab, "_borda_esq", None)
            b_dir = getattr(w_tab, "_borda_dir", None)
            if not (b_esq and b_dir and b_esq.winfo_exists() and b_dir.winfo_exists()):
                continue
            if aba_w is aba_alvo and aba_w is not self._tab_drag_aba:
                b_esq.config(bg=TEMA["teal"], width=2)
                b_dir.config(bg=TEMA["teal"], width=2)
            else:
                cor_b = TEMA["border_strong"] if (aba_w is self.aba_ativa) else TEMA["border"]
                b_esq.config(bg=cor_b, width=1)
                b_dir.config(bg=cor_b, width=1)

    def _aplicar_estilo_guia(self, tab, aba, ativa, titulo, cor_status, em_atraso, dias_atraso):
        bg_tab = TEMA["bg_tab_active"] if ativa else TEMA["bg_tab_inactive"]
        fg_tab = TEMA["text_primary"] if ativa else TEMA["text_secondary"]
        cor_borda = TEMA["border_strong"] if ativa else TEMA["border"]
        cor_x = TEMA["text_secondary"] if ativa else TEMA["text_muted"]

        tab.config(bg=bg_tab)
        tab.pack_configure(pady=(2, 0) if ativa else (5, 1))
        tab._borda_esq.config(bg=cor_borda, width=1)
        tab._borda_dir.config(bg=cor_borda, width=1)
        tab._corpo_tab.config(bg=bg_tab)
        tab._faixa_topo.config(bg=cor_status)
        tab._linha_tab.config(bg=bg_tab)
        tab._lbl_t.config(
            text=titulo, bg=bg_tab, fg=fg_tab,
            font=("Segoe UI", 8, "bold" if ativa else "normal"),
        )
        tab._lbl_t.pack_configure(pady=(1, 2) if ativa else (0, 1))
        tab._btn_x.config(bg=bg_tab, fg=cor_x)
        tab._btn_x._cor_normal = cor_x
        tab._btn_x.pack_configure(pady=(0, 2) if ativa else (0, 1))

        tip_atraso = ""
        if em_atraso and dias_atraso is not None:
            dt_kit = aba.obter_data_kit()
            dt_txt = dt_kit.strftime("%d/%m/%Y") if dt_kit else ""
            tip_atraso = f"⚠ Kit {titulo} em atraso há {dias_atraso} dias" + (f" (data: {dt_txt})" if dt_txt else "")
        for w in tab._alvos_drag:
            vincular_tooltip(w, tip_atraso)

    def _garantir_tab_visivel(self, aba_alvo):
        if aba_alvo is None or not self.canvas_tabs.winfo_exists():
            return
        tab_alvo = next((w for w, a in self._tab_widgets if a is aba_alvo and w.winfo_exists()), None)
        if tab_alvo is None:
            return
        total_w = self.frame_tabs.winfo_reqwidth()
        vis_w = self.canvas_tabs.winfo_width()
        if total_w <= vis_w or vis_w <= 1:
            return
        x0 = tab_alvo.winfo_x()
        x1 = x0 + tab_alvo.winfo_width()
        ini, fim = self.canvas_tabs.xview()
        vis_x0 = ini * total_w
        vis_x1 = fim * total_w
        if x0 < vis_x0:
            self.scroll_tabs_ctrl.rolar_para_fracao(max(0.0, (x0 - 8) / float(total_w)))
        elif x1 > vis_x1:
            self.scroll_tabs_ctrl.rolar_para_fracao(min(1.0, (x1 - vis_w + 8) / float(total_w)))

    def atualizar_barra_abas(self, forcar=False):
        if not self.frame_tabs.winfo_exists():
            return

        estado_abas = []
        for aba in self.abas_kits:
            ativa = (aba is self.aba_ativa)
            em_atraso = aba.esta_em_atraso()
            dias_atraso = aba.obter_dias_atraso() if em_atraso else None
            cor_status = aba.obter_cor_status_aba()
            titulo = aba.obter_titulo_aba()
            estado_abas.append((aba, ativa, titulo, cor_status, em_atraso, dias_atraso))

        assinatura = tuple(
            (id(aba), ativa, titulo, cor_status, em_atraso, dias_atraso)
            for aba, ativa, titulo, cor_status, em_atraso, dias_atraso in estado_abas
        )
        if not forcar and assinatura == self._assinatura_abas and self._tab_widgets:
            self._atualizar_contador_abas()
            return
        self._assinatura_abas = assinatura

        ordem_ids = tuple(id(aba) for aba in self.abas_kits)
        pode_atualizar_inplace = (
            not forcar
            and ordem_ids == self._ordem_ids_abas
            and len(self._tab_widgets) == len(estado_abas)
            and all(w.winfo_exists() for w, _ in self._tab_widgets)
        )

        if pode_atualizar_inplace:
            for (tab, _), (aba, ativa, titulo, cor_status, em_atraso, dias_atraso) in zip(
                self._tab_widgets, estado_abas
            ):
                self._aplicar_estilo_guia(tab, aba, ativa, titulo, cor_status, em_atraso, dias_atraso)
            self._atualizar_contador_abas()
            self.frame_tabs.after_idle(lambda a=self.aba_ativa: self._garantir_tab_visivel(a))
            return

        x_scroll_antes = self.canvas_tabs.xview()[0] if self._tab_widgets else 0.0
        self._ordem_ids_abas = ordem_ids

        with congelar_redesenho(self.canvas_tabs):
            for w in self.frame_tabs.winfo_children():
                w.destroy()
            self._tab_widgets.clear()

            # Linha divisória inferior sob guias inativas e intervalos; a guia ativa sobrepõe esta linha
            tk.Frame(self.frame_tabs, bg=TEMA["border"], height=1).place(
                relx=0, rely=1.0, relwidth=1.0, anchor="sw"
            )

            for aba, ativa, titulo, cor_status, em_atraso, dias_atraso in estado_abas:
                bg_tab = TEMA["bg_tab_active"] if ativa else TEMA["bg_tab_inactive"]
                fg_tab = TEMA["text_primary"] if ativa else TEMA["text_secondary"]
                cor_borda = TEMA["border_strong"] if ativa else TEMA["border"]
                cor_x = TEMA["text_secondary"] if ativa else TEMA["text_muted"]

                tab = tk.Frame(self.frame_tabs, bg=bg_tab, bd=0, highlightthickness=0)
                tab.pack(
                    side=tk.LEFT,
                    fill=tk.Y,
                    padx=(0, 2),
                    pady=(2, 0) if ativa else (5, 1),
                )

                borda_esq = tk.Frame(tab, bg=cor_borda, width=1)
                borda_esq.pack(side=tk.LEFT, fill=tk.Y)
                borda_dir = tk.Frame(tab, bg=cor_borda, width=1)
                borda_dir.pack(side=tk.RIGHT, fill=tk.Y)

                corpo_tab = tk.Frame(tab, bg=bg_tab, bd=0, highlightthickness=0)
                corpo_tab.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

                # Faixa superior de 3px indicando o estado da aba (única cor na guia):
                # Branca = vazia | Amarela = pendências | Vermelha = atraso > 7 dias
                # Azul = pronto (não salvo) | Verde = salvo
                faixa_topo = tk.Frame(corpo_tab, bg=cor_status, height=3)
                faixa_topo.pack(side=tk.TOP, fill=tk.X)

                linha_tab = tk.Frame(corpo_tab, bg=bg_tab, padx=7)
                linha_tab.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

                lbl_t = tk.Label(
                    linha_tab, text=titulo, bg=bg_tab, fg=fg_tab,
                    font=("Segoe UI", 8, "bold" if ativa else "normal"), cursor="hand2"
                )
                lbl_t.pack(side=tk.LEFT, padx=(1, 5), pady=(1, 2) if ativa else (0, 1))

                btn_x = tk.Label(
                    linha_tab, text="×", bg=bg_tab, fg=cor_x,
                    font=("Segoe UI", 9, "bold"), cursor="hand2", padx=2
                )
                btn_x._cor_normal = cor_x
                btn_x.pack(side=tk.RIGHT, pady=(0, 2) if ativa else (0, 1))

                alvos_drag = (tab, corpo_tab, faixa_topo, linha_tab, lbl_t)
                tab._borda_esq = borda_esq
                tab._borda_dir = borda_dir
                tab._corpo_tab = corpo_tab
                tab._faixa_topo = faixa_topo
                tab._linha_tab = linha_tab
                tab._lbl_t = lbl_t
                tab._btn_x = btn_x
                tab._alvos_drag = alvos_drag

                for w in alvos_drag:
                    w.bind("<Button-1>", lambda e, a=aba: self._iniciar_drag_tab(e, a))
                    w.bind("<B1-Motion>", self._mover_drag_tab)
                    w.bind("<ButtonRelease-1>", self._finalizar_drag_tab)
                    w.bind("<Button-2>", lambda e, a=aba: self.fechar_aba(a))

                tip_atraso = ""
                if em_atraso and dias_atraso is not None:
                    dt_kit = aba.obter_data_kit()
                    dt_txt = dt_kit.strftime("%d/%m/%Y") if dt_kit else ""
                    tip_atraso = f"⚠ Kit {titulo} em atraso há {dias_atraso} dias" + (f" (data: {dt_txt})" if dt_txt else "")
                for w in alvos_drag:
                    vincular_tooltip(w, tip_atraso)

                btn_x.bind("<Button-1>", lambda e, a=aba: self.fechar_aba(a))
                btn_x.bind("<Enter>", lambda e, b=btn_x: b.config(fg=TEMA["red"]))
                btn_x.bind("<Leave>", lambda e, b=btn_x: b.config(fg=getattr(b, "_cor_normal", TEMA["text_muted"])))

                self._tab_widgets.append((tab, aba))

            self._atualizar_contador_abas()
            self._sincronizar_linha_base_tabs()
            if x_scroll_antes > 0.0:
                with suppress(tk.TclError):
                    self.canvas_tabs.xview_moveto(x_scroll_antes)

        self.frame_tabs.after_idle(lambda a=self.aba_ativa: self._garantir_tab_visivel(a))

    def _atualizar_contador_abas(self):
        qtd = len(self.abas_kits)
        atrasados = sum(1 for a in self.abas_kits if a.esta_em_atraso())
        prontos = sum(
            1 for a in self.abas_kits
            if (not a.salvo_recentemente) and (not a.eh_pasta_vazia()) and (not a.tem_pendencias())
        )
        salvos = sum(1 for a in self.abas_kits if a.salvo_recentemente)

        partes = [f"{qtd} aba" if qtd == 1 else f"{qtd} abas"]
        if atrasados:
            partes.append(f"{atrasados} atrasado(s)")
        if prontos:
            partes.append(f"{prontos} pronto(s)")
        if salvos:
            partes.append(f"{salvos} salvo(s)")
        self.lbl_resumo_abas.config(text=" • ".join(partes))

    def obter_aba_ativa(self):
        return self.aba_ativa

    def _ativar_aba_visual(self, aba):
        """Alterna o conteúdo visível da aba usando place() + tkraise() e congelamento de pintura (zero glitch)."""
        if aba not in self.abas_kits:
            return

        aba_anterior = self.aba_ativa
        if aba_anterior is not None and aba_anterior is not aba:
            aba_anterior.scroll_ctrl.parar_animacao()

        larg_ref = self.obter_largura_canvas_estimada()
        self.aba_ativa = aba

        with congelar_redesenho(self.container_kits):
            if not aba._posicionado_no_container:
                aba.frame.place(relx=0, rely=0, relwidth=1.0, relheight=1.0)
                aba._posicionado_no_container = True

            if larg_ref > 150:
                aba.largura_canvas_atual = larg_ref

            precisa_render = aba._grade_pendente or (
                bool(aba.paginas) and abs(aba.largura_canvas_atual - aba._largura_grade_renderizada) >= 10
            )
            if precisa_render:
                aba.renderizar_grade(forcar=True, manter_scroll=bool(aba.cards_por_idx))
            else:
                aba.scroll_ctrl.agendar_scrollregion()

            aba.frame.tkraise()

    def _exibir_conteudo_aba(self, aba):
        if aba not in self.abas_kits or aba is self.aba_ativa:
            return
        self._ativar_aba_visual(aba)

    def selecionar_aba(self, aba):
        if aba not in self.abas_kits:
            return
        if aba is not self.aba_ativa or not aba._posicionado_no_container or aba._grade_pendente:
            self._ativar_aba_visual(aba)
        self.atualizar_barra_abas()

    def nova_aba_kit(self, selecionar=True):
        self.seq_abas += 1
        aba = AbaKitDiario(self, self.container_kits, self.seq_abas)
        self.abas_kits.append(aba)
        if selecionar or self.aba_ativa is None:
            self.selecionar_aba(aba)
        else:
            self.atualizar_barra_abas()
        return aba

    def fechar_aba_atual(self):
        if self.aba_ativa:
            self.fechar_aba(self.aba_ativa)

    def fechar_aba(self, aba):
        if aba.paginas and not aba.salvo_recentemente and not aba.pasta_origem:
            if not messagebox.askyesno(
                "Fechar aba do kit",
                "Esta aba possui páginas carregadas sem pasta vinculada.\n"
                "Deseja fechar mesmo assim?",
            ):
                return

        idx = self.abas_kits.index(aba) if aba in self.abas_kits else 0
        era_ativa = (aba is self.aba_ativa)

        with congelar_redesenho(self.container_kits):
            aba.limpar_recursos()
            if aba in self.abas_kits:
                self.abas_kits.remove(aba)
            with suppress(tk.TclError):
                aba.frame.place_forget()
                aba.frame.pack_forget()
                aba.frame.destroy()

            if not self.abas_kits:
                self.aba_ativa = None
                self.nova_aba_kit(selecionar=True)
            elif era_ativa:
                prox_idx = min(idx, len(self.abas_kits) - 1)
                self.aba_ativa = None
                self.selecionar_aba(self.abas_kits[prox_idx])
            else:
                self.atualizar_barra_abas()

    # =========================================================================
    # ABERTURA EM LOTE (FILTRO 'KIT' + SEM DUPLICIDADE + PASTAS VAZIAS + SALVOS)
    # =========================================================================
    def abrir_varios_kits_lote(self):
        pasta_raiz = filedialog.askdirectory(
            title="Selecione a pasta contendo as subpastas dos Kits"
        )
        if not pasta_raiz:
            return

        pastas_abertas = self.obter_pastas_abertas()
        subpastas_validas = []

        try:
            entradas = sorted(os.scandir(pasta_raiz), key=lambda e: e.name.lower())
        except OSError as e:
            messagebox.showerror("Erro", f"Não foi possível ler a pasta selecionada:\n{e}")
            return

        for entry in entradas:
            if not entry.name.upper().startswith("KIT"):
                continue
            try:
                if not entry.is_dir():
                    continue
            except OSError:
                continue

            caminho_sub = entry.path
            ja_aberta = normalizar_caminho(caminho_sub) in pastas_abertas
            cfg_sub = carregar_estado_pasta_kit(caminho_sub)
            ja_salvo = False
            tem_cfg = cfg_sub is not None
            ignorados_sub = set()

            if cfg_sub:
                for ign in cfg_sub.get("arquivos_ignorados") or ():
                    if isinstance(ign, str) and ign.strip():
                        ignorados_sub.add(os.path.basename(ign).lower())

                ult_sub = cfg_sub.get("ultimo_arquivo_salvo") or ""
                cam_sub = (ult_sub if os.path.isabs(ult_sub) else os.path.join(caminho_sub, ult_sub)) if ult_sub else ""
                if cam_sub and os.path.isfile(cam_sub):
                    if normalizar_caminho(os.path.dirname(os.path.abspath(cam_sub))) == normalizar_caminho(caminho_sub):
                        ignorados_sub.add(os.path.basename(cam_sub).lower())

                if "salvo_recentemente" in cfg_sub:
                    ja_salvo = bool(cfg_sub.get("salvo_recentemente"))
                elif cam_sub:
                    ja_salvo = os.path.isfile(cam_sub)

            qtd_pdfs = len(listar_pdfs_pasta(caminho_sub, ignorados_sub))
            subpastas_validas.append((entry.name, caminho_sub, qtd_pdfs, ja_salvo, tem_cfg, ja_aberta))

        if not subpastas_validas:
            nome_raiz = os.path.basename(os.path.normpath(pasta_raiz))
            if nome_raiz.upper().startswith("KIT"):
                aba_existente = self.encontrar_aba_por_pasta(pasta_raiz)
                if aba_existente is not None:
                    self.selecionar_aba(aba_existente)
                    aba_existente.lbl_status.config(
                        text=f"A pasta '{nome_raiz}' já estava aberta nesta aba (duplicidade evitada)."
                    )
                    return

                aba_alvo = self.obter_aba_ativa()
                if not aba_alvo or aba_alvo.paginas or aba_alvo.pasta_origem:
                    aba_alvo = self.nova_aba_kit(selecionar=True)
                aba_alvo.carregar_pasta(pasta_raiz, exibir_aviso_vazio=False, renderizar_agora=True)
                self.atualizar_barra_abas()
                return

            messagebox.showwarning(
                "Nenhum kit encontrado",
                "Nenhuma pasta iniciada exatamente com 'KIT' foi encontrada.",
            )
            return

        qtd_novas_disponiveis = sum(1 for item in subpastas_validas if not item[5])
        if qtd_novas_disponiveis == 0:
            messagebox.showinfo(
                "Kits já abertos",
                f"Todas as {len(subpastas_validas)} pasta(s) de kit encontradas já estão abertas em abas.",
            )
            return

        topo_pai = self.root.winfo_toplevel()
        win = tk.Toplevel(topo_pai)
        win.withdraw()
        win.title(f"Abrir Vários Kits — {qtd_novas_disponiveis} novo(s) de {len(subpastas_validas)} pasta(s)")
        posicionar_janela(win, 680, 520, pai=topo_pai)
        win.configure(bg=TEMA["bg_app"])
        win.transient(topo_pai)

        topo = tk.Frame(win, bg=TEMA["bg_header"], pady=11, padx=16)
        topo.pack(fill=tk.X)
        tk.Label(
            topo, text="📂  SELECIONE OS KITS PARA ABRIR EM ABAS",
            bg=TEMA["bg_header"], fg="white", font=("Segoe UI", 10, "bold"),
        ).pack(side=tk.LEFT)

        corpo = tk.Frame(win, bg=TEMA["bg_app"], padx=16, pady=12)
        corpo.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            corpo, text=f"Pasta raiz: {pasta_raiz}", bg=TEMA["bg_app"],
            fg=TEMA["text_secondary"], font=("Segoe UI", 8), anchor="w",
        ).pack(fill=tk.X, pady=(0, 8))

        barra_sel = tk.Frame(corpo, bg=TEMA["bg_app"])
        barra_sel.pack(fill=tk.X, pady=(0, 6))

        vars_chk = []

        def marcar_todos(valor):
            for v, _, _, ja_ab in vars_chk:
                if not ja_ab:
                    v.set(valor)

        def marcar_somente_pendentes():
            for v, _, salvo, ja_ab in vars_chk:
                if not ja_ab:
                    v.set(not salvo)

        criar_botao(barra_sel, "Marcar Novos", lambda: marcar_todos(True), TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], padx=9, pady=3, font_size=8).pack(side=tk.LEFT, padx=(0, 6))
        criar_botao(barra_sel, "Somente Pendentes", marcar_somente_pendentes, TEMA["teal_soft"], TEMA["green"], TEMA["teal_hover"], padx=9, pady=3, font_size=8, bold=True).pack(side=tk.LEFT, padx=(0, 6))
        criar_botao(barra_sel, "Desmarcar Todos", lambda: marcar_todos(False), TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], padx=9, pady=3, font_size=8).pack(side=tk.LEFT)

        wrap_lista = tk.Frame(corpo, bg=TEMA["bg_card"], highlightbackground=TEMA["border"], highlightthickness=1)
        wrap_lista.pack(fill=tk.BOTH, expand=True)

        cv_l = tk.Canvas(wrap_lista, bg=TEMA["bg_card"], highlightthickness=0, bd=0)
        fr_l = tk.Frame(cv_l, bg=TEMA["bg_card"], padx=10, pady=8)

        ctrl_l = vincular_scroll_canvas(win, cv_l, frame_interno=fr_l)
        sb_l = tk.Scrollbar(wrap_lista, orient=tk.VERTICAL, command=ctrl_l.comando_scrollbar)
        fr_l.bind("<Configure>", lambda e: ctrl_l.agendar_scrollregion())
        win_l_id = cv_l.create_window((0, 0), window=fr_l, anchor="nw")
        cv_l.bind(
            "<Configure>",
            lambda e: (cv_l.itemconfig(win_l_id, width=e.width), ctrl_l.agendar_scrollregion()),
        )
        cv_l.configure(yscrollcommand=sb_l.set)

        cv_l.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_l.pack(side=tk.RIGHT, fill=tk.Y)

        for nome_sub, caminho_sub, qtd_pdfs, ja_salvo, tem_cfg, ja_aberta in subpastas_validas:
            var_c = tk.BooleanVar(value=(not ja_aberta))
            vars_chk.append((var_c, caminho_sub, ja_salvo, ja_aberta))

            info_pdfs = "vazia" if qtd_pdfs == 0 else ("1 PDF" if qtd_pdfs == 1 else f"{qtd_pdfs} PDFs")
            if ja_aberta:
                marca_status, cor_texto = "  •  já aberta em aba", TEMA["text_muted"]
            elif ja_salvo:
                marca_status, cor_texto = "  •  ✔ KIT JÁ SALVO", TEMA["green"]
            elif tem_cfg:
                marca_status, cor_texto = "  •  ✎ em andamento", TEMA["sky"]
            else:
                marca_status, cor_texto = "", TEMA["text_primary"]

            chk = tk.Checkbutton(
                fr_l,
                text=f"📁  {nome_sub}   ({info_pdfs}){marca_status}",
                variable=var_c, bg=TEMA["bg_card"], activebackground=TEMA["bg_card"],
                fg=cor_texto, activeforeground=cor_texto,
                disabledforeground=TEMA["text_muted"],
                selectcolor=TEMA["bg_input"], font=("Segoe UI", 9, "bold"),
                anchor="w", cursor="arrow" if ja_aberta else "hand2",
                state=tk.DISABLED if ja_aberta else tk.NORMAL,
            )
            chk.pack(fill=tk.X, pady=3)

        rod = tk.Frame(win, bg=TEMA["bg_toolbar"], pady=10, padx=16)
        rod.pack(fill=tk.X)

        def confirmar_abertura():
            selecionadas = [cam for v, cam, _, ja_ab in vars_chk if v.get() and not ja_ab]
            if not selecionadas:
                messagebox.showwarning("Aviso", "Selecione pelo menos uma pasta de kit que ainda não esteja aberta.", parent=win)
                return
            win.destroy()
            self._carregar_lote_em_abas(selecionadas)

        win.bind("<Escape>", lambda e: win.destroy())
        criar_botao(rod, "Cancelar", win.destroy, TEMA["btn_dark"], TEMA["text_secondary"], TEMA["btn_dark_hover"], padx=14, pady=6).pack(side=tk.RIGHT, padx=(8, 0))
        criar_botao(rod, "✔ Abrir Kits Selecionados", confirmar_abertura, TEMA["green_btn"], "#FFFFFF", TEMA["green_hover"], padx=16, pady=6, bold=True).pack(side=tk.RIGHT)

        win.update_idletasks()
        win.deiconify()
        win.lift()
        win.focus_force()
        win.grab_set()

    def _carregar_lote_em_abas(self, lista_pastas):
        """Carrega apenas pastas que ainda não estejam abertas, evitando abas duplicadas."""
        pastas_abertas = self.obter_pastas_abertas()
        pastas_filtradas = []
        vistas_lote = set()

        for pasta in lista_pastas:
            chave = normalizar_caminho(pasta)
            if not chave or chave in pastas_abertas or chave in vistas_lote:
                continue
            vistas_lote.add(chave)
            pastas_filtradas.append(pasta)

        if not pastas_filtradas:
            return

        primeira_aba_aberta = None
        total = len(pastas_filtradas)
        ultimo_flush = 0.0

        for idx, pasta in enumerate(pastas_filtradas, start=1):
            aba_atual = self.obter_aba_ativa()
            if idx == 1 and aba_atual and not aba_atual.paginas and not aba_atual.pasta_origem:
                aba = aba_atual
            else:
                aba = self.nova_aba_kit(selecionar=False)

            if primeira_aba_aberta is None:
                primeira_aba_aberta = aba

            agora = time.monotonic()
            if agora - ultimo_flush >= 0.08 or idx == total:
                self.lbl_resumo_abas.config(text=f"Carregando {idx}/{total}...")
                self.root.update_idletasks()
                ultimo_flush = agora
            aba.carregar_pasta(pasta, exibir_aviso_vazio=False, renderizar_agora=(idx == 1))

        if primeira_aba_aberta:
            self.selecionar_aba(primeira_aba_aberta)
        else:
            self.atualizar_barra_abas()

    def salvar_todos_kits_lote(self):
        abas_validas = [a for a in self.abas_kits if a.paginas]
        if not abas_validas:
            messagebox.showwarning("Aviso", "Nenhuma aba possui páginas carregadas para salvar.")
            return

        qtd_ja_salvos = sum(1 for a in abas_validas if a.salvo_recentemente)

        topo_pai = self.root.winfo_toplevel()
        win = tk.Toplevel(topo_pai)
        win.withdraw()
        win.title(f"Salvar Todos os Kits em Lote ({len(abas_validas)} kit(s))")
        posicionar_janela(win, 780, 560, pai=topo_pai)
        win.configure(bg=TEMA["bg_app"])
        win.transient(topo_pai)

        topo = tk.Frame(win, bg=TEMA["bg_header"], pady=11, padx=16)
        topo.pack(fill=tk.X)
        tk.Label(topo, text=f"💾  SALVAR TODOS OS KITS EM LOTE ({len(abas_validas)})", bg=TEMA["bg_header"], fg="white", font=("Segoe UI", 10, "bold")).pack(side=tk.LEFT)

        corpo = tk.Frame(win, bg=TEMA["bg_app"], padx=16, pady=12)
        corpo.pack(fill=tk.BOTH, expand=True)

        card_dest = tk.Frame(corpo, bg=TEMA["bg_card"], highlightbackground=TEMA["border"], highlightthickness=1, padx=12, pady=10)
        card_dest.pack(fill=tk.X, pady=(0, 10))

        var_modo_dest = tk.StringVar(value="origem")
        var_pasta_unica = tk.StringVar(value=abas_validas[0].pasta_origem or "")
        var_enviar_mensal = tk.BooleanVar(value=True)
        var_pular_salvos = tk.BooleanVar(value=(0 < qtd_ja_salvos < len(abas_validas)))

        estilo_rad_lote = {
            "bg": TEMA["bg_card"], "activebackground": TEMA["bg_card"],
            "fg": TEMA["text_primary"], "activeforeground": TEMA["text_primary"],
            "selectcolor": TEMA["bg_input"], "font": ("Segoe UI", 9, "bold"), "cursor": "hand2",
        }

        tk.Radiobutton(card_dest, text="Salvar cada kit dentro da sua própria pasta de origem", variable=var_modo_dest, value="origem", **estilo_rad_lote).pack(anchor="w")

        lin_unica = tk.Frame(card_dest, bg=TEMA["bg_card"])
        lin_unica.pack(fill=tk.X, pady=(4, 4))
        tk.Radiobutton(lin_unica, text="Salvar todos em uma única pasta:", variable=var_modo_dest, value="unica", **estilo_rad_lote).pack(side=tk.LEFT)

        tk.Entry(
            lin_unica, textvariable=var_pasta_unica, font=("Segoe UI", 8),
            bg=TEMA["bg_input"], fg=TEMA["text_primary"], insertbackground=TEMA["text_primary"],
            relief=tk.FLAT, highlightthickness=1, highlightbackground=TEMA["border_strong"]
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=6, ipady=3)

        def escolher_pasta_unica():
            p = filedialog.askdirectory(parent=win, title="Selecione a pasta de destino para todos os kits")
            if p:
                var_pasta_unica.set(p)
                var_modo_dest.set("unica")

        criar_botao(lin_unica, "Escolher...", escolher_pasta_unica, TEMA["blue_btn"], "#FFFFFF", TEMA["blue_hover"], padx=9, pady=4, font_size=8).pack(side=tk.RIGHT)

        def obter_abas_alvo():
            return [a for a in abas_validas if not a.salvo_recentemente] if var_pular_salvos.get() else list(abas_validas)

        tk.Checkbutton(
            card_dest, text="Adicionar os kits salvos automaticamente no Consolidado Mensal",
            variable=var_enviar_mensal, bg=TEMA["bg_card"], activebackground=TEMA["bg_card"],
            fg=TEMA["teal"], activeforeground=TEMA["teal"], selectcolor=TEMA["bg_input"],
            font=("Segoe UI", 8, "bold"), cursor="hand2",
        ).pack(anchor="w", pady=(4, 0))

        chk_pular = tk.Checkbutton(
            card_dest, text=f"Pular kits que já foram salvos ({qtd_ja_salvos} já salvo(s))",
            variable=var_pular_salvos, bg=TEMA["bg_card"], activebackground=TEMA["bg_card"],
            fg=TEMA["green"], activeforeground=TEMA["green"], selectcolor=TEMA["bg_input"],
            font=("Segoe UI", 8, "bold"), cursor="hand2",
        )
        chk_pular.pack(anchor="w", pady=(2, 0))

        card_res = tk.Frame(corpo, bg=TEMA["bg_card"], highlightbackground=TEMA["border"], highlightthickness=1, padx=10, pady=10)
        card_res.pack(fill=tk.BOTH, expand=True)

        tk.Label(card_res, text="Kits abertos:", bg=TEMA["bg_card"], fg=TEMA["text_primary"], font=("Segoe UI", 9, "bold"), anchor="w").pack(fill=tk.X, pady=(0, 6))

        tree_lote = ttk.Treeview(card_res, columns=("arquivo", "pags", "status"), show="headings", style="Modern.Treeview")
        tree_lote.heading("arquivo", text="Nome do PDF Final")
        tree_lote.heading("pags", text="Páginas")
        tree_lote.heading("status", text="Validação / Status")
        tree_lote.column("arquivo", width=360, anchor="w")
        tree_lote.column("pags", width=70, anchor="center", stretch=False)
        tree_lote.column("status", width=255, anchor="center", stretch=False)

        sb_lt = tk.Scrollbar(card_res, orient=tk.VERTICAL, command=tree_lote.yview)
        tree_lote.configure(yscrollcommand=sb_lt.set)
        tree_lote.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_lt.pack(side=tk.RIGHT, fill=tk.Y)

        for aba in abas_validas:
            nome_pdf = extrair_nome_kit_da_capa(aba.paginas)
            qtd_pend = len(aba.obter_pendencias_kit())
            if aba.eh_pasta_vazia():
                st_txt = "Pasta vazia"
            elif qtd_pend == 0:
                st_txt = "✔ Completo (14/14)"
            else:
                st_txt = f"Faltam {qtd_pend} item(ns)"
            if aba.salvo_recentemente:
                st_txt = f"[JÁ SALVO]  {st_txt}"
            tree_lote.insert("", tk.END, values=(nome_pdf, len(aba.paginas), st_txt))

        rod = tk.Frame(win, bg=TEMA["bg_toolbar"], pady=10, padx=16)
        rod.pack(fill=tk.X)

        def iniciar_salvamento_lote():
            abas_alvo = obter_abas_alvo()
            if not abas_alvo:
                messagebox.showinfo(
                    "Nada a salvar",
                    "Todos os kits abertos já foram salvos.\n"
                    "Desmarque 'Pular kits que já foram salvos' para exportá-los novamente.",
                    parent=win,
                )
                return

            modo = var_modo_dest.get()
            pasta_dest_unica = var_pasta_unica.get().strip()
            if modo == "unica" and (not pasta_dest_unica or not os.path.isdir(pasta_dest_unica)):
                messagebox.showwarning("Aviso", "Selecione uma pasta de destino válida.", parent=win)
                return

            pasta_fallback = pasta_dest_unica if os.path.isdir(pasta_dest_unica) else ""
            if modo == "origem":
                sem_pasta = [a for a in abas_alvo if not (a.pasta_origem and os.path.isdir(a.pasta_origem))]
                if sem_pasta and not pasta_fallback:
                    pasta_fallback = filedialog.askdirectory(
                        parent=win,
                        title="Alguns kits não têm pasta de origem. Escolha a pasta onde salvá-los:"
                    )
                    if not pasta_fallback:
                        return

            tarefas = []
            caminhos_usados = set()
            for aba in abas_alvo:
                nome_pdf = extrair_nome_kit_da_capa(aba.paginas)
                pasta_alvo = pasta_dest_unica if modo == "unica" else (
                    aba.pasta_origem if (aba.pasta_origem and os.path.isdir(aba.pasta_origem)) else pasta_fallback
                )
                caminho_final = os.path.join(pasta_alvo, nome_pdf)
                base, ext = os.path.splitext(caminho_final)
                cont = 2
                while caminho_final.lower() in caminhos_usados:
                    caminho_final = f"{base}_{cont}{ext}"
                    cont += 1
                caminhos_usados.add(caminho_final.lower())

                tarefas.append({
                    "aba": aba,
                    "arquivo_saida": caminho_final,
                    "itens": aba.extrair_itens_para_salvar(),
                    "a4": aba.var_padronizar_a4.get(),
                    "comp": aba.var_compactacao_diario.get(),
                })

            enviar_mensal = var_enviar_mensal.get()
            win.destroy()

            def worker(_estado, atualizar_etapa):
                resultados = []
                total_t = len(tarefas)
                for i, t in enumerate(tarefas):
                    tam_mb = montar_e_salvar_pdf_kit(
                        t["itens"], t["arquivo_saida"],
                        padronizar_a4=t["a4"], nivel_comp=t["comp"],
                        callback_progresso=atualizar_etapa,
                        pct_inicio=(i / total_t) * 100.0,
                        pct_fim=((i + 1) / total_t) * 100.0,
                        prefixo_msg=f"[Kit {i + 1}/{total_t}] ",
                    )
                    resultados.append((t["aba"], t["arquivo_saida"], tam_mb))
                return resultados

            def ao_sucesso(resultados):
                caminhos_salvos = []
                linhas_resumo = []
                for aba_r, arq_r, mb_r in resultados:
                    aba_r.registrar_kit_salvo(arq_r, mb_r)
                    caminhos_salvos.append(arq_r)
                    linhas_resumo.append(f"• {os.path.basename(arq_r)} ({mb_r:.2f} MB)")

                if enviar_mensal and caminhos_salvos:
                    self._mensal_carregar_lista(caminhos_salvos)

                self.atualizar_barra_abas()
                msg_extra = "\n\nOs kits também foram adicionados no Consolidado Mensal." if enviar_mensal else ""
                if messagebox.askyesno(
                    "Lote salvo com sucesso",
                    f"{len(resultados)} kit(s) salvo(s) com sucesso!\n\n"
                    + "\n".join(linhas_resumo[:15])
                    + ("\n..." if len(linhas_resumo) > 15 else "")
                    + msg_extra
                    + "\n\nDeseja abrir a pasta do último kit salvo?",
                ):
                    abrir_pasta_no_explorador(caminhos_salvos[-1])

            def ao_erro(erro):
                messagebox.showerror("Erro no salvamento em lote", f"Ocorreu um erro durante o lote:\n{erro}")

            self._executar_tarefa_com_progresso(
                f"💾 Salvando {len(tarefas)} Kits em Lote...",
                "Iniciando processamento em lote...",
                "Concluído! Todos os kits foram salvos.",
                worker, ao_sucesso, ao_erro,
            )

        win.bind("<Escape>", lambda e: win.destroy())
        criar_botao(rod, "Cancelar", win.destroy, TEMA["btn_dark"], TEMA["text_secondary"], TEMA["btn_dark_hover"], padx=14, pady=7).pack(side=tk.RIGHT, padx=(8, 0))

        btn_confirmar_lote = criar_botao(
            rod, f"💾 Salvar {len(obter_abas_alvo())} Kit(s) Agora", iniciar_salvamento_lote,
            TEMA["green_btn"], "#FFFFFF", TEMA["green_hover"], padx=16, pady=7, bold=True
        )
        btn_confirmar_lote.pack(side=tk.RIGHT)
        chk_pular.config(command=lambda: btn_confirmar_lote.config(text=f"💾 Salvar {len(obter_abas_alvo())} Kit(s) Agora"))

        win.update_idletasks()
        win.deiconify()
        win.lift()
        win.focus_force()
        win.grab_set()

    # =========================================================================
    # TELA DE CARREGAMENTO E EXECUTOR ASSÍNCRONO
    # =========================================================================
    def _abrir_tela_carregamento(self, titulo, msg_inicial):
        topo_pai = self.root.winfo_toplevel()
        win = tk.Toplevel(topo_pai)
        win.withdraw()
        win.title(titulo)
        win.resizable(False, False)
        win.configure(bg=TEMA["bg_card"])
        win.transient(topo_pai)
        win.protocol("WM_DELETE_WINDOW", lambda: None)

        w, h = 480, 185
        topo_pai.update_idletasks()
        x = topo_pai.winfo_rootx() + max(0, (topo_pai.winfo_width() - w) // 2)
        y = topo_pai.winfo_rooty() + max(0, (topo_pai.winfo_height() - h) // 2)
        win.geometry(f"{w}x{h}+{x}+{y}")

        topo = tk.Frame(win, bg=TEMA["bg_header"], pady=12, padx=18)
        topo.pack(fill=tk.X)
        tk.Label(topo, text=titulo, bg=TEMA["bg_header"], fg="white", font=("Segoe UI", 10, "bold")).pack(side=tk.LEFT)

        corpo = tk.Frame(win, bg=TEMA["bg_card"], padx=22, pady=16)
        corpo.pack(fill=tk.BOTH, expand=True)

        var_pct = tk.StringVar(value="0%")
        var_msg = tk.StringVar(value=msg_inicial)

        lin_info = tk.Frame(corpo, bg=TEMA["bg_card"])
        lin_info.pack(fill=tk.X, pady=(0, 10))
        tk.Label(lin_info, textvariable=var_msg, bg=TEMA["bg_card"], fg=TEMA["text_secondary"], font=("Segoe UI", 9), anchor="w").pack(side=tk.LEFT, fill=tk.X, expand=True)
        tk.Label(lin_info, textvariable=var_pct, bg=TEMA["bg_card"], fg=TEMA["teal"], font=("Segoe UI", 13, "bold"), anchor="e").pack(side=tk.RIGHT, padx=(8, 0))

        pb = ttk.Progressbar(corpo, orient=tk.HORIZONTAL, mode="determinate", maximum=100, length=436, style="Kit.Horizontal.TProgressbar")
        pb.pack(fill=tk.X, pady=(2, 10))
        pb["value"] = 0

        tk.Label(corpo, text="Aguarde enquanto os arquivos PDF são montados e otimizados...", bg=TEMA["bg_card"], fg=TEMA["text_muted"], font=("Segoe UI", 8), anchor="w").pack(fill=tk.X)
        win.update_idletasks()
        win.deiconify()
        win.lift()
        win.grab_set()
        return win, var_msg, var_pct, pb

    def _executar_tarefa_com_progresso(self, titulo, msg_inicial, msg_fim, worker_fn, ao_sucesso, ao_erro):
        win_load, var_msg, var_pct, pb = self._abrir_tela_carregamento(titulo, msg_inicial)
        estado = {
            "pct": 0.0,
            "alvo_anim": 0.0,
            "msg": msg_inicial,
            "concluido": False,
            "erro": None,
            "resultado": None,
        }

        def atualizar_etapa(pct_base, pct_alvo, msg_etapa):
            estado["pct"] = max(estado["pct"], pct_base)
            estado["alvo_anim"] = pct_alvo
            estado["msg"] = msg_etapa

        def _run():
            try:
                estado["resultado"] = worker_fn(estado, atualizar_etapa)
                estado["alvo_anim"] = 0.0
                estado["pct"] = 100.0
                estado["msg"] = msg_fim
            except Exception as e:
                estado["erro"] = str(e)
            finally:
                estado["concluido"] = True

        def _finalizar_ok():
            with suppress(Exception):
                win_load.destroy()
            ao_sucesso(estado["resultado"])

        def _acompanhar():
            if not estado["concluido"] and estado["alvo_anim"] > estado["pct"]:
                estado["pct"] = min(estado["alvo_anim"], estado["pct"] + 0.4)

            pct_val = min(100.0, max(0.0, estado["pct"]))
            pb["value"] = pct_val
            var_pct.set(f"{int(round(pct_val))}%")
            var_msg.set(estado["msg"])

            if estado["concluido"]:
                if estado["erro"]:
                    with suppress(Exception):
                        win_load.destroy()
                    ao_erro(estado["erro"])
                else:
                    pb["value"] = 100
                    var_pct.set("100%")
                    var_msg.set(msg_fim)
                    self.root.after(220, _finalizar_ok)
            else:
                self.root.after(55, _acompanhar)

        threading.Thread(target=_run, daemon=True).start()
        self.root.after(55, _acompanhar)

    # =========================================================================
    # VISÃO 2: CONSOLIDADO MENSAL (TOOLBAR AGRUPADA DARK MODE)
    # =========================================================================
    def _construir_aba_mensal(self):
        topo = tk.Frame(self.view_mensal, bg=TEMA["bg_toolbar"], pady=6, padx=14)
        topo.pack(fill=tk.X)

        def _criar_grupo_m(titulo, side=tk.LEFT, padx=(0, 12), anchor="w"):
            grp = tk.Frame(topo, bg=TEMA["bg_toolbar"])
            grp.pack(side=side, padx=padx)
            tk.Label(
                grp, text=titulo, bg=TEMA["bg_toolbar"], fg=TEMA["text_muted"],
                font=("Segoe UI", 7, "bold"), anchor=anchor
            ).pack(anchor=anchor, pady=(0, 3))
            lin = tk.Frame(grp, bg=TEMA["bg_toolbar"])
            lin.pack(anchor=anchor)
            return lin

        # Grupo 1: Adicionar Kits
        lin_add = _criar_grupo_m("ADICIONAR KITS")
        criar_botao(lin_add, "📄 + PDFs", self.mensal_adicionar_pdfs, TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], padx=10, pady=5, font_size=8, border_color=TEMA["border_strong"]).pack(side=tk.LEFT, padx=(0, 4))
        criar_botao(lin_add, "📁 Pasta do Mês", self.mensal_adicionar_pasta, TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], padx=10, pady=5, font_size=8, border_color=TEMA["border_strong"]).pack(side=tk.LEFT, padx=(0, 4))
        criar_botao(lin_add, "📥 Das Abas Salvas", self.mensal_importar_das_abas, TEMA["teal_soft"], TEMA["green"], TEMA["teal_hover"], padx=10, pady=5, font_size=8, bold=True, border_color=TEMA["teal_btn"]).pack(side=tk.LEFT)

        tk.Frame(topo, bg=TEMA["border"], width=1).pack(side=tk.LEFT, fill=tk.Y, padx=(0, 12), pady=4)

        # Grupo 2: Lista
        lin_lst = _criar_grupo_m("LISTA")
        criar_botao(lin_lst, "⇅ Ordenar", self.mensal_ordenar_auto, TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], padx=10, pady=5, font_size=8, border_color=TEMA["border_strong"]).pack(side=tk.LEFT, padx=(0, 4))
        criar_botao(lin_lst, "📂 Abrir Pasta", self.mensal_abrir_pasta, TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], padx=10, pady=5, font_size=8, border_color=TEMA["border_strong"]).pack(side=tk.LEFT, padx=(0, 4))
        criar_botao(lin_lst, "✕ Limpar", self.mensal_limpar, TEMA["btn_dark"], TEMA["text_secondary"], TEMA["btn_dark_hover"], padx=9, pady=5, font_size=8, border_color=TEMA["border_strong"]).pack(side=tk.LEFT)

        # Grupo 3 (Direita): Exportar Mensal
        lin_exp = _criar_grupo_m("EXPORTAR MENSAL", side=tk.RIGHT, padx=(12, 0), anchor="e")
        ttk.Combobox(
            lin_exp, textvariable=self.var_compactacao_mes,
            values=list(NIVEIS_COMPACTACAO.keys()), state="readonly",
            width=21, style="Dark.TCombobox", font=("Segoe UI", 8),
        ).pack(side=tk.LEFT, padx=(0, 8))
        criar_botao(lin_exp, "💾 Juntar e Salvar", self.mensal_salvar, TEMA["green_btn"], "#FFFFFF", TEMA["green_hover"], padx=14, pady=5, font_size=8, bold=True, border_color=TEMA["green"]).pack(side=tk.LEFT)

        tk.Frame(self.view_mensal, bg=TEMA["border"], height=1).pack(fill=tk.X)

        corpo = tk.Frame(self.view_mensal, bg=TEMA["bg_app"], padx=20, pady=16)
        corpo.pack(fill=tk.BOTH, expand=True)

        faixa_metricas = tk.Frame(corpo, bg=TEMA["bg_app"])
        faixa_metricas.pack(fill=tk.X, pady=(0, 12))

        def _criar_metrica(pai, titulo, valor_ini):
            card_m = tk.Frame(pai, bg=TEMA["bg_card"], highlightbackground=TEMA["border"], highlightthickness=1, padx=16, pady=10)
            card_m.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
            tk.Label(card_m, text=titulo, bg=TEMA["bg_card"], fg=TEMA["text_muted"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill=tk.X)
            lbl_v = tk.Label(card_m, text=valor_ini, bg=TEMA["bg_card"], fg=TEMA["text_primary"], font=("Segoe UI", 14, "bold"), anchor="w")
            lbl_v.pack(fill=tk.X, pady=(2, 0))
            return lbl_v

        self.lbl_met_kits = _criar_metrica(faixa_metricas, "KITS SELECIONADOS", "0")
        self.lbl_met_pags = _criar_metrica(faixa_metricas, "TOTAL DE PÁGINAS", "0")
        self.lbl_met_peso = _criar_metrica(faixa_metricas, "PESO ORIGINAL SOMADO", "0.00 MB")

        card_tabela = tk.Frame(corpo, bg=TEMA["bg_card"], highlightbackground=TEMA["border"], highlightthickness=1, padx=14, pady=14)
        card_tabela.pack(fill=tk.BOTH, expand=True)

        tk.Label(card_tabela, text="Ordem de Junção dos Kits Diários", bg=TEMA["bg_card"], fg=TEMA["text_primary"], font=("Segoe UI", 10, "bold"), anchor="w").pack(fill=tk.X, pady=(0, 10))

        frame_lista = tk.Frame(card_tabela, bg=TEMA["bg_card"])
        frame_lista.pack(fill=tk.BOTH, expand=True)

        self.tree_mes = ttk.Treeview(
            frame_lista, columns=("pos", "arquivo", "paginas", "tamanho"),
            show="headings", selectmode="browse", style="Modern.Treeview"
        )
        self.tree_mes.heading("pos", text="#")
        self.tree_mes.heading("arquivo", text="Nome do Kit Diário")
        self.tree_mes.heading("paginas", text="Páginas")
        self.tree_mes.heading("tamanho", text="Tamanho")
        self.tree_mes.column("pos", width=55, anchor="center", stretch=False)
        self.tree_mes.column("arquivo", width=650, anchor="w")
        self.tree_mes.column("paginas", width=100, anchor="center", stretch=False)
        self.tree_mes.column("tamanho", width=110, anchor="center", stretch=False)

        scroll_mes = tk.Scrollbar(frame_lista, orient=tk.VERTICAL, command=self.tree_mes.yview)
        self.tree_mes.configure(yscrollcommand=scroll_mes.set)
        self.tree_mes.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_mes.pack(side=tk.LEFT, fill=tk.Y)

        painel_acoes = tk.Frame(frame_lista, bg=TEMA["bg_card"], padx=14)
        painel_acoes.pack(side=tk.RIGHT, fill=tk.Y)
        criar_botao(painel_acoes, "▲ Subir", lambda: self.mensal_mover(-1), TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], width=13, border_color=TEMA["border_strong"]).pack(pady=(12, 6))
        criar_botao(painel_acoes, "▼ Descer", lambda: self.mensal_mover(1), TEMA["btn_dark"], TEMA["text_primary"], TEMA["btn_dark_hover"], width=13, border_color=TEMA["border_strong"]).pack(pady=6)
        criar_botao(painel_acoes, "✕ Remover", self.mensal_remover, TEMA["red_soft"], TEMA["red"], TEMA["red_hover"], width=13).pack(pady=(18, 6))

        tk.Frame(self.view_mensal, bg=TEMA["border"], height=1).pack(fill=tk.X)
        rodape_mes = tk.Frame(self.view_mensal, bg=TEMA["bg_header"], pady=6, padx=14)
        rodape_mes.pack(fill=tk.X)
        self.lbl_status_mes = tk.Label(
            rodape_mes,
            text="Adicione os PDFs dos kits diários, selecione a pasta do mês ou puxe das abas salvas.",
            bg=TEMA["bg_header"], fg=TEMA["text_secondary"], font=("Segoe UI", 8), anchor="w"
        )
        self.lbl_status_mes.pack(side=tk.LEFT, fill=tk.X, expand=True)

    # =========================================================================
    # ATALHOS GLOBAIS E ROTEAMENTO INTELIGENTE DE SCROLL
    # =========================================================================
    def _aba_diario_ativa(self):
        return self.modo_atual == "diario"

    def _pode_disparar_atalho(self, event):
        if event.widget.winfo_toplevel() != self.root.winfo_toplevel():
            return False
        return not isinstance(event.widget, (tk.Entry, tk.Text, ttk.Entry, ttk.Combobox))

    @staticmethod
    def _widget_dentro_de(widget, ancestral):
        atual = widget
        while atual is not None:
            if atual is ancestral:
                return True
            atual = getattr(atual, "master", None)
        return False

    def _registrar_atalho_topo(self, seq, callback):
        topo = self.root.winfo_toplevel()
        funcid = topo.bind(seq, callback, add="+")
        if funcid:
            self._binds_topo.append((topo, seq, funcid))
        return funcid

    def _limpar_atalhos_topo(self):
        for topo, seq, funcid in self._binds_topo:
            with suppress(Exception):
                if topo.winfo_exists():
                    script = topo.bind(seq) or ""
                    if funcid in script:
                        linhas = [ln for ln in script.splitlines() if funcid not in ln]
                        topo.bind(seq, "\n".join(linhas))
                    topo.deletecommand(funcid)
        self._binds_topo.clear()

    def _configurar_atalhos(self):
        self._registrar_atalho_topo("<MouseWheel>", self._ao_rolar_mouse)
        self._registrar_atalho_topo("<Button-4>", lambda e: self._ao_rolar_mouse_linux(e, -1))
        self._registrar_atalho_topo("<Button-5>", lambda e: self._ao_rolar_mouse_linux(e, 1))

        def _acao_aba_ativa(fn_aba, fn_mensal=None):
            def _handler(e):
                if not self._pode_disparar_atalho(e):
                    return
                if self._aba_diario_ativa():
                    aba = self.obter_aba_ativa()
                    if aba:
                        fn_aba(aba)
                elif fn_mensal:
                    fn_mensal()
            return _handler

        self._registrar_atalho_topo("<Delete>", _acao_aba_ativa(lambda a: a.remover_selecionada(), self.mensal_remover))
        self._registrar_atalho_topo("<Left>", _acao_aba_ativa(lambda a: a.mover_teclado(-1)))
        self._registrar_atalho_topo("<Right>", _acao_aba_ativa(lambda a: a.mover_teclado(1)))
        self._registrar_atalho_topo("<F5>", _acao_aba_ativa(lambda a: a.atualizar_arquivos_pasta()))
        self._registrar_atalho_topo("<Escape>", _acao_aba_ativa(lambda a: a.limpar_selecao()))
        self._registrar_atalho_topo("r", _acao_aba_ativa(lambda a: a.girar_selecionada(90)))
        self._registrar_atalho_topo("R", _acao_aba_ativa(lambda a: a.girar_selecionada(90)))
        self._registrar_atalho_topo("l", _acao_aba_ativa(lambda a: a.girar_selecionada(-90)))
        self._registrar_atalho_topo("L", _acao_aba_ativa(lambda a: a.girar_selecionada(-90)))

        for seq in ("<Control-a>", "<Control-A>"):
            self._registrar_atalho_topo(seq, _acao_aba_ativa(lambda a: a.selecionar_todas_paginas()))
        for seq in ("<Control-t>", "<Control-T>"):
            self._registrar_atalho_topo(seq, lambda e: self.nova_aba_kit(selecionar=True) if self._aba_diario_ativa() else None)
        for seq in ("<Control-w>", "<Control-W>"):
            self._registrar_atalho_topo(seq, lambda e: self.fechar_aba_atual() if self._aba_diario_ativa() else None)
        for seq in ("<Control-s>", "<Control-S>"):
            self._registrar_atalho_topo(seq, _acao_aba_ativa(lambda a: a.salvar_kit(), self.mensal_salvar))

    def _ao_rolar_mouse(self, event):
        if event.widget.winfo_toplevel() != self.root.winfo_toplevel() or not self._aba_diario_ativa():
            return
        if isinstance(event.widget, _WIDGETS_SCROLL_PROPRIO):
            return
        if self._widget_dentro_de(event.widget, self.tabbar_outer):
            self.scroll_tabs_ctrl.rolar_evento(event)
            return
        aba = self.obter_aba_ativa()
        if aba is None:
            return
        if bool(event.state & 0x0004):
            delta = getattr(event, "delta", 0) or 0
            if not delta:
                return
            if abs(delta) < 120:
                self._zoom_scroll_accum += delta
                if abs(self._zoom_scroll_accum) < 120:
                    return
                passo_z = 1 if self._zoom_scroll_accum > 0 else -1
                self._zoom_scroll_accum = 0.0
            else:
                self._zoom_scroll_accum = 0.0
                passo_z = 1 if delta > 0 else -1
            aba.alterar_tamanho_miniaturas(passo_z)
            return "break"
        aba.scroll_ctrl.rolar_evento(event)

    def _ao_rolar_mouse_linux(self, event, passos):
        if event.widget.winfo_toplevel() != self.root.winfo_toplevel() or not self._aba_diario_ativa():
            return
        if isinstance(event.widget, _WIDGETS_SCROLL_PROPRIO):
            return
        if self._widget_dentro_de(event.widget, self.tabbar_outer):
            self.scroll_tabs_ctrl.rolar_passos(passos)
            return
        aba = self.obter_aba_ativa()
        if aba is None:
            return
        if bool(event.state & 0x0004):
            aba.alterar_tamanho_miniaturas(1 if passos < 0 else -1)
            return "break"
        aba.scroll_ctrl.rolar_passos(passos)

    # =========================================================================
    # FUNÇÕES DO CONSOLIDADO MENSAL
    # =========================================================================
    def mensal_importar_das_abas(self):
        salvos = [
            a.ultimo_arquivo_salvo
            for a in self.abas_kits
            if a.ultimo_arquivo_salvo and os.path.isfile(a.ultimo_arquivo_salvo)
        ]
        if not salvos:
            messagebox.showinfo(
                "Nenhum kit salvo",
                "Ainda não há kits salvos nas abas abertas.\n"
                "Salve os kits primeiro (individualmente ou via 'Salvar Todos').",
            )
            return
        self._mensal_carregar_lista(salvos)

    def mensal_abrir_pasta(self):
        alvo = ""
        if self.ultimo_mensal_salvo and os.path.isfile(self.ultimo_mensal_salvo):
            alvo = self.ultimo_mensal_salvo
        elif self.kits_mes:
            sel = self.tree_mes.selection()
            alvo = self.kits_mes[int(sel[0]) if sel else 0]["caminho"]
        ok, erro = abrir_pasta_no_explorador(alvo)
        if not ok:
            messagebox.showinfo("Abrir Pasta", erro)

    def mensal_adicionar_pdfs(self):
        arquivos = filedialog.askopenfilenames(
            title="Selecione os Kits Diários (PDF)",
            filetypes=[("Arquivos PDF", "*.pdf")],
        )
        if arquivos:
            self._mensal_carregar_lista(arquivos)

    def mensal_adicionar_pasta(self):
        pasta = filedialog.askdirectory(title="Selecione a pasta com os Kits do Mês")
        if not pasta:
            return
        arquivos = [caminho for _, caminho, _ in listar_pdfs_pasta(pasta)]
        if not arquivos:
            messagebox.showwarning("Aviso", "Nenhum arquivo PDF encontrado na pasta selecionada.")
            return
        self._mensal_carregar_lista(arquivos)

    def _mensal_carregar_lista(self, arquivos):
        existentes = {k["caminho"] for k in self.kits_mes}
        for caminho in arquivos:
            if caminho in existentes:
                continue
            try:
                with fitz.open(caminho) as doc:
                    num_pags = len(doc)
                self.kits_mes.append({
                    "caminho": caminho,
                    "nome": os.path.basename(caminho),
                    "num_paginas": num_pags,
                    "tamanho_mb": os.path.getsize(caminho) / (1024 * 1024),
                })
                existentes.add(caminho)
            except Exception as e:
                messagebox.showerror("Erro", f"Não foi possível ler {caminho}:\n{e}")

        self.mensal_ordenar_auto()

    def mensal_ordenar_auto(self):
        self.kits_mes.sort(key=lambda k: chave_ordenacao_kit_mensal(k["caminho"]))
        self._mensal_atualizar_tabela()

    def _mensal_atualizar_tabela(self, selecionar_idx=None):
        self.tree_mes.delete(*self.tree_mes.get_children())

        for idx, kit in enumerate(self.kits_mes):
            self.tree_mes.insert(
                "", tk.END, iid=str(idx),
                values=(f"{idx + 1:02d}", kit["nome"], f"{kit['num_paginas']}", f"{kit['tamanho_mb']:.2f} MB"),
            )

        if selecionar_idx is not None and 0 <= selecionar_idx < len(self.kits_mes):
            self.tree_mes.selection_set(str(selecionar_idx))
            self.tree_mes.see(str(selecionar_idx))

        total_kits = len(self.kits_mes)
        total_pags = sum(k["num_paginas"] for k in self.kits_mes)
        total_mb = sum(k["tamanho_mb"] for k in self.kits_mes)

        self.lbl_met_kits.config(text=str(total_kits))
        self.lbl_met_pags.config(text=str(total_pags))
        self.lbl_met_peso.config(text=f"{total_mb:.2f} MB")

        self.lbl_status_mes.config(
            text="Adicione os PDFs dos kits diários ou selecione a pasta do mês."
            if total_kits == 0
            else f"Total: {total_kits} kit(s) | {total_pags} páginas | Peso original somado: {total_mb:.2f} MB"
        )

    def mensal_mover(self, deslocamento):
        sel = self.tree_mes.selection()
        if not sel:
            return
        idx = int(sel[0])
        novo_idx = idx + deslocamento
        if 0 <= novo_idx < len(self.kits_mes):
            self.kits_mes.insert(novo_idx, self.kits_mes.pop(idx))
            self._mensal_atualizar_tabela(selecionar_idx=novo_idx)

    def mensal_remover(self):
        sel = self.tree_mes.selection()
        if not sel:
            return
        idx = int(sel[0])
        self.kits_mes.pop(idx)
        self._mensal_atualizar_tabela(selecionar_idx=min(idx, len(self.kits_mes) - 1) if self.kits_mes else None)

    def mensal_limpar(self):
        if self.kits_mes and messagebox.askyesno("Confirmar", "Deseja limpar a lista de kits do mês?"):
            self.kits_mes.clear()
            self.ultimo_mensal_salvo = ""
            self._mensal_atualizar_tabela()

    def mensal_salvar(self):
        if len(self.kits_mes) < 2:
            messagebox.showwarning("Aviso", "Adicione pelo menos 2 kits para juntar o consolidado do mês.")
            return

        nome_padrao = "KITS_MENSAL.pdf"
        m_data = RX_DATA_GENERICA.search(self.kits_mes[0]["nome"])
        if m_data:
            mes, ano = m_data.group(2), m_data.group(3)
            nome_padrao = f"KITS_MENSAL_{mes}-{f'20{ano}' if len(ano) == 2 else ano}.pdf"

        arquivo_saida = filedialog.asksaveasfilename(
            title="Salvar Consolidado Mensal como...",
            defaultextension=".pdf",
            initialdir=os.path.dirname(self.kits_mes[0]["caminho"]),
            initialfile=nome_padrao,
            filetypes=[("Arquivos PDF", "*.pdf")],
        )
        if not arquivo_saida:
            return

        nivel_comp = self.var_compactacao_mes.get()
        kits_salvar = [(k["caminho"], k["nome"], k["tamanho_mb"]) for k in self.kits_mes]
        total_orig = sum(k[2] for k in kits_salvar)
        self.lbl_status_mes.config(text="Juntando e compactando todos os kits do mês... aguarde.")

        def worker(estado, atualizar_etapa):
            doc_mensal = None
            try:
                doc_mensal = fitz.open()
                toc_mensal = []
                pagina_atual = 1
                total_kits = max(1, len(kits_salvar))

                for idx_k, (caminho, nome, _) in enumerate(kits_salvar, start=1):
                    toc_mensal.append([1, os.path.splitext(nome)[0], pagina_atual])
                    with fitz.open(caminho) as doc_kit:
                        doc_mensal.insert_pdf(doc_kit)
                        pagina_atual += len(doc_kit)
                    estado["pct"] = (idx_k / total_kits) * 75.0
                    estado["msg"] = f"Juntando kit {idx_k} de {total_kits}..."

                if toc_mensal:
                    estado["pct"] = 78.0
                    estado["msg"] = "Gerando sumário mensal..."
                    doc_mensal.set_toc(toc_mensal)

                return salvar_pdf_compactado(doc_mensal, arquivo_saida, nivel_comp, callback_progresso=atualizar_etapa)
            finally:
                if doc_mensal is not None:
                    with suppress(Exception):
                        doc_mensal.close()

        def ao_sucesso(tamanho_mb):
            self.ultimo_mensal_salvo = arquivo_saida
            self.lbl_status_mes.config(text=f"Consolidado salvo: {tamanho_mb:.2f} MB (antes: {total_orig:.2f} MB)")
            if messagebox.askyesno(
                "Sucesso",
                f"Kits do mês consolidados com sucesso!\n\n"
                f"Arquivo: {arquivo_saida}\n"
                f"Total de kits: {len(kits_salvar)}\n"
                f"Tamanho somado original: {total_orig:.2f} MB\n"
                f"Tamanho final compactado: {tamanho_mb:.2f} MB\n\n"
                "Deseja abrir a pasta do arquivo salvo?",
            ):
                abrir_pasta_no_explorador(arquivo_saida)

        def ao_erro(erro):
            self.lbl_status_mes.config(text="Erro ao gerar consolidado mensal.")
            messagebox.showerror("Erro", f"Não foi possível gerar o consolidado mensal:\n{erro}")

        self._executar_tarefa_com_progresso(
            "📚 Salvando Consolidado Mensal...",
            "Iniciando junção dos kits...",
            "Concluído! Consolidado mensal salvo.",
            worker, ao_sucesso, ao_erro,
        )


def iniciar(root, voltar_menu_callback=None):
    """Ponto de entrada integrado chamado pela Central Modular."""
    if _ERRO_DEPS is not None:
        raise ImportError(
            f"Bibliotecas necessárias não encontradas: {_ERRO_DEPS}\n\n"
            "Instale com: pip install pymupdf pillow"
        )
    app = MontadorKitPDF(root, voltar_menu_callback=voltar_menu_callback)
    root._modulo_ativo = app
    return app


def main():
    if _ERRO_DEPS is not None:
        root_err = tk.Tk()
        root_err.withdraw()
        messagebox.showerror(
            "Biblioteca faltando",
            f"Erro ao importar bibliotecas: {_ERRO_DEPS}\n\n"
            "Execute no terminal:\npip install pymupdf pillow",
        )
        raise SystemExit(1)

    root = tk.Tk()
    root.withdraw()
    iniciar(root)
    root.update_idletasks()
    root.deiconify()
    root.mainloop()


if __name__ == "__main__":
    main()

# === FIM DA PARTE 4 DE 4 ===
