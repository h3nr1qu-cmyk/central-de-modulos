import os
import re
import sys
import time
import ctypes
import traceback
import threading
import subprocess
import unicodedata
from datetime import datetime, date, time as dt_time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# =============================================================================
# VERIFICAÇÃO AUTOMÁTICA DE BIBLIOTECAS (evita fechar sem mostrar erro)
# =============================================================================
BIBLIOTECAS_OBRIGATORIAS = [
    ("openpyxl", "openpyxl"),
    ("pyautogui", "pyautogui"),
    ("pyperclip", "pyperclip"),
]


def verificar_e_importar_bibliotecas():
    faltando = []
    for modulo, pacote in BIBLIOTECAS_OBRIGATORIAS:
        try:
            __import__(modulo)
        except Exception:
            faltando.append(pacote)

    if not faltando:
        return True

    raiz_tmp = tk.Tk()
    raiz_tmp.withdraw()
    lista_str = ", ".join(faltando)
    instalar = messagebox.askyesno(
        "Bibliotecas faltando",
        f"Para abrir o programa, faltam estas bibliotecas no Python:\n\n"
        f"  {lista_str}\n\n"
        f"Python em uso:\n  {sys.executable}\n\n"
        f"Deseja instalar automaticamente agora?",
    )
    if not instalar:
        raiz_tmp.destroy()
        return False

    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", *faltando])
        messagebox.showinfo("Instalado", "Bibliotecas instaladas com sucesso! O programa vai abrir agora.")
        raiz_tmp.destroy()
        return True
    except Exception as erro:
        messagebox.showerror(
            "Erro ao instalar",
            f"Não foi possível instalar automaticamente.\n\n"
            f"Abra o Prompt de Comando (CMD) e execute:\n"
            f'"{sys.executable}" -m pip install {" ".join(faltando)}\n\n'
            f"Detalhes: {erro}",
        )
        raiz_tmp.destroy()
        return False


if not verificar_e_importar_bibliotecas():
    sys.exit(1)

import openpyxl
import pyautogui
import pyperclip

# Parada de emergência: jogue o mouse no canto superior esquerdo da tela para cancelar tudo
pyautogui.FAILSAFE = True

# Compatibilidade com diferentes versões do Tk/Python
SpinboxWidget = getattr(ttk, "Spinbox", tk.Spinbox)

# =============================================================================
# SEQUÊNCIA EXATA DE ENTERS A PARTIR DE 'DATA E HORA'
# Parte 1: vai de Data e Hora até Placa
# Transição no Romaneio:
#   - Com Romaneio preenchido na interface: 3 Enters -> preenche -> 3 Enters (1+2) -> Largura
#   - Sem Romaneio + pausa manual ativada:  3 Enters -> você digita e aperta Enter -> +2 Enters -> Largura
#   - Sem Romaneio + sem pausa manual:      6 Enters direto -> Largura
# Parte 2: preenche Largura em diante até Equipe
# =============================================================================
PASSOS_ATE_PLACA = [
    (0, "Data", "texto"),           # Já está selecionado
    (1, "Producao", "texto"),       # 1 Enter  -> Data Produção
    (3, "Km Inicial", "texto"),     # 3 Enters -> KM Inicial
    (1, "Km Final", "texto"),       # 1 Enter  -> KM Final
    (3, "Lado", "lista"),           # 3 Enters -> Pista
    (1, "Faixa", "lista"),          # 1 Enter  -> Faixa
    (5, "Produto", "lista"),        # 5 Enters -> Produto / Projeto
    (1, "Placa", "placa"),          # 1 Enter  -> Placa (caminhão pré-listado)
]

ENTERS_NOVO_ATE_DATA = 3            # No Automático: até 3 Enters após F2 (ou para antes se detectar Data)
ENTERS_PLACA_ATE_ROMANEIO = 3       # 3 Enters depois da Placa -> cai no Romaneio/Rg
ENTERS_ROMANEIO_ATE_LARGURA = 2     # +2 Enters depois do Enter do Romaneio -> cai em Largura
ENTERS_DIRETO_ATE_LARGURA = 6       # Pular Romaneio direto (3 + 1 + 2 = 6)

PASSOS_APOS_ROMANEIO = [
    (0, "Largura (m)", "texto"),    # Já está em Largura
    (1, "Espessura (cm)", "texto"), # 1 Enter  -> Espessura
    (2, "Peso (t)", "texto"),       # 2 Enters -> Peso
    (4, "Chegada", "fixo"),         # 4 Enters -> Temperatura chegada (160)
    (1, "Aplicacao", "fixo"),       # 1 Enter  -> Aplicação (159)
    (1, "Rolagem", "fixo"),         # 1 Enter  -> Rolagem (158)
    (2, "Equipe", "texto"),         # 2 Enters -> Equipe
]

REGEX_DATA_HORA_CHEIA = re.compile(r"^\d{1,2}/\d{1,2}/\d{4}\s+\d{1,2}:\d{2}(?::\d{2})?$")
REGEX_DATA_HORA_MASCARA = re.compile(
    r"^[\d\s_]{0,2}/[\d\s_]{0,2}/[\d\s_]{0,4}\s+[\d\s_]{0,2}:[\d\s_]{0,2}(?::[\d\s_]{0,2})?$"
)


# =============================================================================
# DETECÇÃO DE 'DATA E HORA', TECLA ENTER DO USUÁRIO E LISTAS (WIN32 ISOLADO)
# =============================================================================
def remover_acentos(texto):
    return unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode("ascii")


def normalizar_chave(texto):
    """Remove acentos, hífens, espaços e pontuação para comparar itens de lista."""
    return re.sub(r"[^A-Z0-9]", "", remover_acentos(texto).upper())


def eh_texto_data_hora(texto):
    """Verifica se o texto lido corresponde ao campo Data e Hora (ex.: 24/02/2026 06:53:00)."""
    if not texto:
        return False
    s = str(texto).strip()
    if not s or "01/01/1999" in s:
        return False
    if REGEX_DATA_HORA_CHEIA.match(s):
        return True
    if s.count("/") == 2 and s.count(":") >= 1 and REGEX_DATA_HORA_MASCARA.match(s):
        return True
    return False


def apertar_tecla_funcao(tecla, duracao=0.10):
    """Pressiona F2/F3 segurando brevemente (mais confiável em sistemas Windows/Delphi)."""
    pyautogui.keyDown(tecla)
    time.sleep(duracao)
    pyautogui.keyUp(tecla)


def aguardar_segundos(segundos, parar_evento):
    """Aguarda o tempo especificado permitindo interromper imediatamente se clicar em Parar."""
    fim = time.monotonic() + max(0.0, float(segundos))
    while time.monotonic() < fim:
        if parar_evento.is_set():
            return False
        restante = fim - time.monotonic()
        time.sleep(min(0.10, max(0.01, restante)))
    return not parar_evento.is_set()


def _configurar_win32():
    if sys.platform != "win32":
        return None
    try:
        from ctypes import wintypes

        class GUITHREADINFO(ctypes.Structure):
            _fields_ = [
                ("cbSize", wintypes.DWORD),
                ("flags", wintypes.DWORD),
                ("hwndActive", wintypes.HWND),
                ("hwndFocus", wintypes.HWND),
                ("hwndCapture", wintypes.HWND),
                ("hwndMenuOwner", wintypes.HWND),
                ("hwndMoveSize", wintypes.HWND),
                ("hwndCaret", wintypes.HWND),
                ("rcCaret", wintypes.RECT),
            ]

        # Instância isolada de user32 para nunca conflitar com pyautogui/pyperclip
        user32 = ctypes.WinDLL("user32")
        user32.GetForegroundWindow.restype = wintypes.HWND
        user32.GetWindowTextLengthW.argtypes = [wintypes.HWND]
        user32.GetWindowTextLengthW.restype = ctypes.c_int
        user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
        user32.GetWindowTextW.restype = ctypes.c_int
        user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
        user32.GetWindowThreadProcessId.restype = wintypes.DWORD
        user32.GetGUIThreadInfo.argtypes = [wintypes.DWORD, ctypes.POINTER(GUITHREADINFO)]
        user32.GetGUIThreadInfo.restype = wintypes.BOOL
        user32.GetParent.argtypes = [wintypes.HWND]
        user32.GetParent.restype = wintypes.HWND
        user32.GetDlgCtrlID.argtypes = [wintypes.HWND]
        user32.GetDlgCtrlID.restype = ctypes.c_int
        user32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        user32.SendMessageW.restype = wintypes.LPARAM
        user32.GetAsyncKeyState.argtypes = [ctypes.c_int]
        user32.GetAsyncKeyState.restype = ctypes.c_short
        return user32, GUITHREADINFO, wintypes
    except Exception:
        return None


_WIN32 = _configurar_win32()

VK_RETURN = 0x0D
WM_GETTEXT = 0x000D
WM_GETTEXTLENGTH = 0x000E
CB_GETCOUNT = 0x0146
CB_GETLBTEXT = 0x0148
CB_GETLBTEXTLEN = 0x0149
CB_SETCURSEL = 0x014E
WM_COMMAND = 0x0111
CBN_SELCHANGE = 1
CBN_SELENDOK = 9


def obter_janela_e_foco():
    """Retorna (hwnd_janela_ativa, titulo_janela_ativa, hwnd_controle_focado)."""
    if _WIN32 is None:
        return None, "", None
    user32, GUITHREADINFO, wintypes = _WIN32
    fg = user32.GetForegroundWindow()
    if not fg:
        return None, "", None

    tam_titulo = user32.GetWindowTextLengthW(fg)
    titulo = ""
    if tam_titulo > 0:
        buf = ctypes.create_unicode_buffer(tam_titulo + 1)
        user32.GetWindowTextW(fg, buf, tam_titulo + 1)
        titulo = buf.value

    pid = wintypes.DWORD()
    tid = user32.GetWindowThreadProcessId(fg, ctypes.byref(pid))
    info = GUITHREADINFO()
    info.cbSize = ctypes.sizeof(GUITHREADINFO)
    hwnd_focus = info.hwndFocus if user32.GetGUIThreadInfo(tid, ctypes.byref(info)) else None
    return fg, titulo, hwnd_focus


def ler_texto_controle(hwnd):
    """Lê o texto atual de um controle do Windows via WM_GETTEXT (sem mexer no teclado)."""
    if _WIN32 is None or not hwnd:
        return ""
    user32, _, _ = _WIN32
    tam = user32.SendMessageW(hwnd, WM_GETTEXTLENGTH, 0, 0)
    if tam <= 0 or tam > 200:
        return ""
    buf = ctypes.create_unicode_buffer(tam + 1)
    user32.SendMessageW(hwnd, WM_GETTEXT, tam + 1, ctypes.addressof(buf))
    return buf.value.strip()


def verificar_data_hora_selecionada(permitir_ctrl_c=False, ignorar_texto=None):
    """
    Detecta se o campo 'Data e Hora' está selecionado/focado no programa.
    Retorna (True, texto_encontrado) ou (False, "").
    """
    fg, titulo, hwnd_focus = obter_janela_e_foco()

    if "automacao pdc" in remover_acentos(titulo).lower():
        return False, ""

    if hwnd_focus:
        for candidato in (hwnd_focus, _WIN32[0].GetParent(hwnd_focus) if _WIN32 else None):
            txt = ler_texto_controle(candidato)
            if eh_texto_data_hora(txt):
                if ignorar_texto and txt == ignorar_texto:
                    return False, ""
                return True, txt

    if permitir_ctrl_c and fg:
        marcador = "__CHK_DATA_HORA__"
        try:
            pyperclip.copy(marcador)
            pyautogui.hotkey("ctrl", "c")
            time.sleep(0.08)
            copiado = pyperclip.paste().strip()
            if copiado != marcador and eh_texto_data_hora(copiado):
                if ignorar_texto and copiado == ignorar_texto:
                    return False, ""
                return True, copiado
        except Exception:
            pass

    return False, ""


def aguardar_enter_usuario(parar_evento):
    """
    Aguarda o usuário terminar de digitar o Romaneio/Rg e apertar ENTER no programa.
    Funciona tanto com o Enter principal quanto com o Enter do teclado numérico.
    """
    if _WIN32 is None:
        return False

    user32, _, _ = _WIN32

    time.sleep(0.20)
    while (user32.GetAsyncKeyState(VK_RETURN) & 0x8000) and not parar_evento.is_set():
        time.sleep(0.02)
    user32.GetAsyncKeyState(VK_RETURN)

    while not parar_evento.is_set():
        estado = user32.GetAsyncKeyState(VK_RETURN)
        if (estado & 0x8000) or (estado & 0x0001):
            _, titulo, _ = obter_janela_e_foco()
            if "automacao pdc" in remover_acentos(titulo).lower():
                while (user32.GetAsyncKeyState(VK_RETURN) & 0x8000) and not parar_evento.is_set():
                    time.sleep(0.02)
                user32.GetAsyncKeyState(VK_RETURN)
                time.sleep(0.05)
                continue

            while (user32.GetAsyncKeyState(VK_RETURN) & 0x8000) and not parar_evento.is_set():
                time.sleep(0.02)
            time.sleep(0.18)
            return True

        time.sleep(0.02)

    return False


def selecionar_em_combobox_focado(valor_procurado):
    """
    Lê os itens pré-listados do menu suspenso em foco, encontra o correspondente
    (ignorando hífen, espaço e acento) e seleciona no programa.
    """
    if _WIN32 is None or not valor_procurado:
        return ("nao_suportado", None)

    user32, _, _ = _WIN32
    _, _, hwnd_focus = obter_janela_e_foco()
    if not hwnd_focus:
        return ("nao_suportado", None)

    hwnd_combo = None
    qtd = 0
    for candidato in (hwnd_focus, user32.GetParent(hwnd_focus)):
        if not candidato:
            continue
        c = user32.SendMessageW(candidato, CB_GETCOUNT, 0, 0)
        if c > 0:
            hwnd_combo = candidato
            qtd = c
            break

    if not hwnd_combo or qtd <= 0:
        return ("nao_suportado", None)

    alvo = normalizar_chave(valor_procurado)
    itens = []
    for i in range(qtd):
        tam = user32.SendMessageW(hwnd_combo, CB_GETLBTEXTLEN, i, 0)
        if tam <= 0:
            itens.append("")
            continue
        buf = ctypes.create_unicode_buffer(tam + 1)
        user32.SendMessageW(hwnd_combo, CB_GETLBTEXT, i, ctypes.addressof(buf))
        itens.append(buf.value)

    idx_escolhido = None
    for i, texto in enumerate(itens):
        if normalizar_chave(texto) == alvo:
            idx_escolhido = i
            break
    if idx_escolhido is None:
        for i, texto in enumerate(itens):
            if normalizar_chave(texto).startswith(alvo):
                idx_escolhido = i
                break
    if idx_escolhido is None:
        for i, texto in enumerate(itens):
            if alvo in normalizar_chave(texto):
                idx_escolhido = i
                break

    if idx_escolhido is None:
        return ("nao_encontrado", qtd)

    user32.SendMessageW(hwnd_combo, CB_SETCURSEL, idx_escolhido, 0)
    parent = user32.GetParent(hwnd_combo)
    ctrl_id = user32.GetDlgCtrlID(hwnd_combo)
    if parent:
        user32.SendMessageW(parent, WM_COMMAND, (CBN_SELENDOK << 16) | (ctrl_id & 0xFFFF), hwnd_combo)
        user32.SendMessageW(parent, WM_COMMAND, (CBN_SELCHANGE << 16) | (ctrl_id & 0xFFFF), hwnd_combo)

    return ("ok", itens[idx_escolhido])


# =============================================================================
# LEITURA E CONVERSÃO DA PLANILHA PDC (.xlsx)
# =============================================================================
def formatar_decimal_br(valor, casas_max=3):
    if valor is None or str(valor).strip() == "":
        return ""
    if isinstance(valor, (int, float)):
        num = round(float(valor), casas_max)
        if num.is_integer():
            return str(int(num))
        return f"{num:.{casas_max}f}".rstrip("0").rstrip(".").replace(".", ",")
    texto = str(valor).strip()
    if "," not in texto and "." in texto:
        texto = texto.replace(".", ",")
    return texto


def formatar_km(km, dist):
    if km is None or str(km).strip() == "":
        return ""
    km_str = str(int(float(str(km).replace(",", "."))))
    if dist is None or str(dist).strip() == "":
        return km_str
    dist_limpo = re.sub(r"\D", "", str(dist))
    if not dist_limpo:
        return km_str
    return f"{km_str},{dist_limpo.zfill(3)}"


def formatar_lado(sentido):
    if not sentido:
        return ""
    s = str(sentido).strip().upper()
    if s.startswith("PISTA"):
        return s
    mapa = {
        "LESTE": "PISTA LESTE",
        "OESTE": "PISTA OESTE",
        "NORTE": "PISTA NORTE",
        "SUL": "PISTA SUL",
    }
    return mapa.get(s, f"PISTA {s}")


def formatar_faixa(faixa):
    if not faixa:
        return ""
    f = str(faixa).strip().upper()
    if "ACOST" in f:
        return "ACOSTAMENTO"
    m = re.match(r"^(?:FAIXA\s*|F)?0?(\d+)$", f)
    if m:
        return f"FAIXA {int(m.group(1)):02d}"
    return f


def formatar_placa(placa, usar_hifen=True):
    if not placa:
        return ""
    p = re.sub(r"[^A-Za-z0-9]", "", str(placa).strip().upper())
    if usar_hifen and len(p) == 7:
        return f"{p[:3]}-{p[3:]}"
    return p


def formatar_data_execucao(val):
    if val is None:
        return ""
    if isinstance(val, (datetime, date)):
        return val.strftime("%d/%m/%Y")
    return str(val).strip()


def formatar_hora(val):
    if val is None or str(val).strip() == "":
        return ""
    if isinstance(val, (datetime, dt_time)):
        return val.strftime("%H:%M:%S")
    s = str(val).strip()
    m = re.match(r"^(\d{1,2}):(\d{2})(?::(\d{2}))?$", s)
    if m:
        hh, mm, ss = int(m.group(1)), int(m.group(2)), int(m.group(3) or 0)
        return f"{hh:02d}:{mm:02d}:{ss:02d}"
    return s


def ler_planilha_pdc(caminho, usar_hifen_placa=True):
    """Lê a aba 'PDC - Descarga CBUQ' no formato padrão da planilha de descarga."""
    wb = openpyxl.load_workbook(caminho, data_only=True)
    ws = None
    for nome in wb.sheetnames:
        if "pdc" in nome.lower() or "descarga" in nome.lower():
            ws = wb[nome]
            break
    if ws is None:
        ws = wb.active

    data_exec = formatar_data_execucao(ws["P2"].value)
    encarregado = str(ws["C5"].value).strip().upper() if ws["C5"].value else ""

    if not data_exec:
        for r in range(1, 7):
            for c in range(1, ws.max_column + 1):
                if "DATA DE EXECU" in str(ws.cell(r, c).value or "").upper():
                    data_exec = formatar_data_execucao(ws.cell(r + 1, c).value)
                    break

    if not encarregado:
        for r in range(1, 8):
            for c in range(1, ws.max_column + 1):
                if "ENCARREGADO" in str(ws.cell(r, c).value or "").upper():
                    for offset in (1, 2, 3):
                        cand = ws.cell(r, c + offset).value
                        if cand is not None and str(cand).strip():
                            encarregado = str(cand).strip().upper()
                            break

    linha_inicio = 9
    for r in range(1, 15):
        if str(ws.cell(r, 1).value or "").strip().upper() in ("Nº", "N°", "NO", "N."):
            linha_inicio = r + 2
            break

    linhas_rodape = set()
    for rng in ws.merged_cells.ranges:
        if rng.min_row >= linha_inicio and rng.min_col <= 6 and rng.max_col > rng.min_col:
            linhas_rodape.add(rng.min_row)

    registros = []
    anteriores = {}

    for r in range(linha_inicio, ws.max_row + 1):
        if r in linhas_rodape:
            break

        val_a = ws.cell(r, 1).value   # Nº
        val_b = ws.cell(r, 2).value   # Desc. (ton)
        val_c = ws.cell(r, 3).value   # Km Inicial
        val_d = ws.cell(r, 4).value   # Dist. Fixa Inicial
        val_e = ws.cell(r, 5).value   # Km Final
        val_f = ws.cell(r, 6).value   # Dist. Fixa Final
        val_h = ws.cell(r, 8).value   # Largura (m)
        val_i = ws.cell(r, 9).value   # Espessura (m)
        val_k = ws.cell(r, 11).value  # Sentido
        val_l = ws.cell(r, 12).value  # Faixa
        val_n = ws.cell(r, 14).value  # Placa
        val_o = ws.cell(r, 15).value  # Hora Saída
        val_p = ws.cell(r, 16).value  # Hora Descarga

        if isinstance(val_a, str) and any(p in val_a.upper() for p in ("TOTAL", "OBS", "ASSIN")):
            break

        if all(x is None or str(x).strip() == "" for x in (val_b, val_c, val_e, val_n)):
            continue

        def resolver_aspas(chave, valor):
            if isinstance(valor, str) and valor.strip() in ('"', "''", "”", "“"):
                return anteriores.get(chave, "")
            if valor is not None and str(valor).strip() != "":
                anteriores[chave] = valor
            return valor

        val_h = resolver_aspas("largura", val_h)
        val_i = resolver_aspas("espessura", val_i)
        val_k = resolver_aspas("sentido", val_k)
        val_l = resolver_aspas("faixa", val_l)
        val_n = resolver_aspas("placa", val_n)
        val_p = resolver_aspas("hora_desc", val_p)

        hora_str = formatar_hora(val_p) or formatar_hora(val_o) or "00:00:00"
        data_completa = f"{data_exec} {hora_str}".strip() if data_exec else ""

        esp_cm_str = ""
        if val_i is not None and str(val_i).strip() != "":
            esp_num = float(str(val_i).replace(",", "."))
            if esp_num < 1:
                esp_num *= 100
            esp_cm_str = formatar_decimal_br(esp_num, casas_max=2)

        registros.append({
            "Data": data_completa,
            "Producao": data_exec,
            "Km Inicial": formatar_km(val_c, val_d),
            "Km Final": formatar_km(val_e, val_f),
            "Lado": formatar_lado(val_k),
            "Faixa": formatar_faixa(val_l),
            "Placa": formatar_placa(val_n, usar_hifen=usar_hifen_placa),
            "Romaneio": "",  # Definido por lançamento específico na interface
            "Largura (m)": formatar_decimal_br(val_h, casas_max=2),
            "Espessura (cm)": esp_cm_str,
            "Peso (t)": formatar_decimal_br(val_b, casas_max=2),
            "Equipe": encarregado,
        })

    return registros, encarregado, data_exec


# =============================================================================
# INTERFACE GRÁFICA (TKINTER)
# =============================================================================
class AppAutomacaoPDC:
    def __init__(self, root):
        self.root = root
        self.root.title("Automação PDC -> Apontamento da Qualidade")

        # Adapta o tamanho da janela à resolução do monitor (não corta em notebooks)
        larg_tela = self.root.winfo_screenwidth()
        alt_tela = self.root.winfo_screenheight()
        larg = min(1000, max(820, larg_tela - 40))
        alt = min(760, max(600, alt_tela - 80))
        pos_x = max(0, (larg_tela - larg) // 2)
        pos_y = max(0, (alt_tela - alt) // 2 - 20)
        self.root.geometry(f"{larg}x{alt}+{pos_x}+{pos_y}")
        self.root.minsize(820, 580)

        self.registros = []
        self.caminho_atual = None

        self.pos_novo = None
        self.pos_salvar = None

        self.caminho_arquivo = tk.StringVar(value="Nenhum arquivo selecionado")
        self.info_arquivo = tk.StringVar(value="Selecione a planilha PDC (.xlsx) para carregar os lançamentos.")

        # Modo padrão: Semiautomático com salvamento manual
        self.modo_operacao = tk.StringVar(value="semiautomatico")
        self.desc_modo = tk.StringVar(value="")
        self.salvar_no_semiauto = tk.BooleanVar(value=False)
        self.pausar_romaneio_vazio = tk.BooleanVar(value=True)
        self.status_execucao = tk.StringVar(value="Pronto para iniciar.")

        # Editor de Romaneio por lançamento específico
        self.item_romaneio_label = tk.StringVar(value="Selecione um lançamento na tabela acima:")
        self.valor_romaneio_edit = tk.StringVar(value="")
        self.indice_editando = None

        self.produto_fixo = tk.StringVar(value="")
        self.equipe_fixa = tk.StringVar(value="")
        self.espera_inicial = tk.IntVar(value=5)
        self.espera_pos_f2 = tk.DoubleVar(value=1.0)
        self.tempo_salvamento = tk.DoubleVar(value=4.5)  # Tempo de salvamento (3 a 5 segundos)
        self.pausa_acoes = tk.DoubleVar(value=0.18)
        self.linha_inicial = tk.IntVar(value=1)
        self.modo_lista = tk.StringVar(value="buscar na lista")
        self.usar_hifen_placa = tk.BooleanVar(value=True)
        self.pausar_placa_ausente = tk.BooleanVar(value=True)
        self.aviso_ao_salvar = tk.BooleanVar(value=False)

        self.status_posicoes = tk.StringVar(value="Novo: tecla F2 | Salvar: tecla F3")

        # Temperaturas fixas padrão
        self.temp_chegada = tk.StringVar(value="160")
        self.temp_aplicacao = tk.StringVar(value="159")
        self.temp_rolagem = tk.StringVar(value="158")

        self.parar_evento = threading.Event()
        self.rodando = False

        self._montar_interface()
        self._ao_mudar_modo()

        # Garante que a janela apareça na frente ao abrir
        self.root.lift()
        self.root.after(150, self.root.focus_force)

    def _montar_interface(self):
        pad = {"padx": 10, "pady": 3}

        # 1. Seleção da planilha PDC
        frame_arq = ttk.LabelFrame(self.root, text="1. Planilha PDC de Descarga de CBUQ", padding=6)
        frame_arq.pack(fill="x", **pad)

        linha_arq = ttk.Frame(frame_arq)
        linha_arq.pack(fill="x")
        ttk.Entry(linha_arq, textvariable=self.caminho_arquivo, state="readonly").pack(
            side="left", fill="x", expand=True, padx=(0, 8)
        )
        ttk.Button(linha_arq, text="Selecionar Planilha PDC...", command=self.selecionar_arquivo).pack(side="left")
        ttk.Label(frame_arq, textvariable=self.info_arquivo, foreground="#333").pack(anchor="w", pady=(3, 0))

        # 2. Seletor de Modo (Semiautomático x Automático) e Romaneio
        frame_modo = ttk.LabelFrame(self.root, text="2. Modo de Operação e Comportamento do Romaneio", padding=6)
        frame_modo.pack(fill="x", **pad)

        linha_modo = ttk.Frame(frame_modo)
        linha_modo.pack(fill="x")
        ttk.Radiobutton(
            linha_modo,
            text="Semiautomático / Manual (você abre Novo, seleciona Data e salva manualmente)",
            variable=self.modo_operacao,
            value="semiautomatico",
            command=self._ao_mudar_modo,
        ).pack(side="left", padx=(0, 14))

        ttk.Radiobutton(
            linha_modo,
            text="Automático (F2 -> até 3 Enters/Data -> preenche -> F3 e aguarda salvamento)",
            variable=self.modo_operacao,
            value="automatico",
            command=self._ao_mudar_modo,
        ).pack(side="left")

        linha_opcoes_modo = ttk.Frame(frame_modo)
        linha_opcoes_modo.pack(fill="x", pady=(3, 0))
        ttk.Checkbutton(
            linha_opcoes_modo,
            text="Se o Romaneio de um lançamento estiver vazio na tabela, pausar para digitar manualmente (+ Enter -> +2 Enters)",
            variable=self.pausar_romaneio_vazio,
            command=self._ao_mudar_modo,
        ).pack(side="left")

        linha_semi_opt = ttk.Frame(frame_modo)
        linha_semi_opt.pack(fill="x", pady=(1, 0))
        self.chk_salvar_semi = ttk.Checkbutton(
            linha_semi_opt,
            text="Salvar automaticamente com F3 no modo Semiautomático (desmarcado = você salva manualmente)",
            variable=self.salvar_no_semiauto,
            command=self._ao_mudar_modo,
        )
        self.chk_salvar_semi.pack(side="left")

        ttk.Label(frame_modo, textvariable=self.desc_modo, foreground="#00529B").pack(anchor="w", pady=(3, 0))

        # 3. Campos complementares e tempos
        frame_cfg = ttk.LabelFrame(self.root, text="3. Configurações, Temperaturas e Tempos", padding=6)
        frame_cfg.pack(fill="x", **pad)

        linha1 = ttk.Frame(frame_cfg)
        linha1.pack(fill="x", pady=2)
        ttk.Label(linha1, text="Produto / Projeto (código ou nome):").pack(side="left")
        ttk.Entry(linha1, textvariable=self.produto_fixo, width=30).pack(side="left", padx=(6, 14))
        ttk.Label(linha1, text="Equipe (Encarregado):").pack(side="left")
        ttk.Entry(linha1, textvariable=self.equipe_fixa, width=20).pack(side="left", padx=(6, 0))

        linha2 = ttk.Frame(frame_cfg)
        linha2.pack(fill="x", pady=2)
        ttk.Label(linha2, text="Temperaturas fixas (°C):").pack(side="left")
        ttk.Label(linha2, text="Chegada:").pack(side="left", padx=(8, 4))
        ttk.Entry(linha2, textvariable=self.temp_chegada, width=5).pack(side="left")
        ttk.Label(linha2, text="Aplicação:").pack(side="left", padx=(8, 4))
        ttk.Entry(linha2, textvariable=self.temp_aplicacao, width=5).pack(side="left")
        ttk.Label(linha2, text="Rolagem:").pack(side="left", padx=(8, 4))
        ttk.Entry(linha2, textvariable=self.temp_rolagem, width=5).pack(side="left")

        ttk.Label(linha2, text="Menus suspensos:").pack(side="left", padx=(14, 4))
        ttk.Combobox(
            linha2,
            textvariable=self.modo_lista,
            values=("buscar na lista", "digitar rápido", "colar"),
            state="readonly",
            width=14,
        ).pack(side="left")

        linha3 = ttk.Frame(frame_cfg)
        linha3.pack(fill="x", pady=2)
        ttk.Label(linha3, text="Espera inicial (s):").pack(side="left")
        self.spin_espera = SpinboxWidget(linha3, from_=2, to=30, width=4, textvariable=self.espera_inicial)
        self.spin_espera.pack(side="left", padx=(4, 10))
        ttk.Label(linha3, text="Após F2 (s):").pack(side="left")
        self.spin_f2 = SpinboxWidget(linha3, from_=0.3, to=5.0, increment=0.1, width=4, textvariable=self.espera_pos_f2)
        self.spin_f2.pack(side="left", padx=(4, 10))
        ttk.Label(linha3, text="Tempo salvamento F3 (s):").pack(side="left")
        SpinboxWidget(linha3, from_=1.0, to=15.0, increment=0.5, width=4, textvariable=self.tempo_salvamento).pack(
            side="left", padx=(4, 10)
        )
        ttk.Label(linha3, text="Entre teclas (s):").pack(side="left")
        SpinboxWidget(linha3, from_=0.05, to=2.0, increment=0.05, width=4, textvariable=self.pausa_acoes).pack(
            side="left", padx=(4, 10)
        )
        ttk.Label(linha3, text="Começar no item:").pack(side="left")
        self.spin_linha = SpinboxWidget(linha3, from_=1, to=999, width=4, textvariable=self.linha_inicial)
        self.spin_linha.pack(side="left", padx=(4, 0))

        linha4 = ttk.Frame(frame_cfg)
        linha4.pack(fill="x", pady=(2, 0))
        ttk.Checkbutton(
            linha4,
            text="Pausar se caminhão não estiver na lista",
            variable=self.pausar_placa_ausente,
        ).pack(side="left", padx=(0, 12))
        ttk.Checkbutton(
            linha4,
            text="Placa com hífen",
            variable=self.usar_hifen_placa,
            command=self._recarregar_preview,
        ).pack(side="left", padx=(0, 12))
        ttk.Checkbutton(
            linha4,
            text="Enter após Salvar (F3)",
            variable=self.aviso_ao_salvar,
        ).pack(side="left")

        # 3B. Calibração opcional de cliques (Novo - F2 / Salvar - F3)
        frame_pos = ttk.LabelFrame(
            self.root, text="3B. Clique opcional em 'Novo - F2' e 'Salvar - F3' (use apenas se F2/F3 falharem)", padding=5
        )
        frame_pos.pack(fill="x", **pad)

        linha_pos = ttk.Frame(frame_pos)
        linha_pos.pack(fill="x")
        ttk.Button(
            linha_pos, text="Capturar 'Novo - F2'", command=lambda: self.capturar_posicao("novo")
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            linha_pos, text="Capturar 'Salvar - F3'", command=lambda: self.capturar_posicao("salvar")
        ).pack(side="left", padx=(0, 6))
        ttk.Label(linha_pos, textvariable=self.status_posicoes, foreground="#444").pack(side="left", padx=(8, 0))
        ttk.Button(
            linha_pos, text="Voltar para F2 / F3", command=self.limpar_posicoes
        ).pack(side="right")

        # 4. Pré-visualização dos lançamentos + Editor de Romaneio por item específico
        frame_prev = ttk.LabelFrame(
            self.root,
            text="4. Lançamentos extraídos — clique em um lançamento para informar o Romaneio específico",
            padding=5,
        )
        frame_prev.pack(fill="both", expand=True, **pad)

        topo_tree = ttk.Frame(frame_prev)
        topo_tree.pack(fill="both", expand=True)

        colunas_prev = (
            "Item", "Data", "Produção", "Km Inicial", "Km Final",
            "Pista", "Faixa", "Placa", "Romaneio", "Largura", "Esp.(cm)", "Peso(t)"
        )
        self.tree = ttk.Treeview(topo_tree, columns=colunas_prev, show="headings", height=6, selectmode="browse")
        larguras = {
            "Item": 36, "Data": 124, "Produção": 76, "Km Inicial": 68, "Km Final": 68,
            "Pista": 84, "Faixa": 88, "Placa": 74, "Romaneio": 80, "Largura": 56, "Esp.(cm)": 58, "Peso(t)": 58
        }
        for col in colunas_prev:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=larguras[col], anchor="center")

        scroll_prev = ttk.Scrollbar(topo_tree, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_prev.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll_prev.pack(side="right", fill="y")

        self.tree.bind("<<TreeviewSelect>>", self._ao_selecionar_item_tabela)
        self.tree.bind("<Double-1>", self._ao_duplo_clique_tabela)

        # Barra de edição de Romaneio para lançamentos específicos
        barra_rom = ttk.Frame(frame_prev, padding=(0, 5, 0, 0))
        barra_rom.pack(fill="x")

        ttk.Label(barra_rom, textvariable=self.item_romaneio_label, font=("Segoe UI", 9, "bold")).pack(
            side="left", padx=(0, 8)
        )
        ttk.Label(barra_rom, text="Romaneio/Rg:").pack(side="left")
        self.entry_romaneio = ttk.Entry(barra_rom, textvariable=self.valor_romaneio_edit, width=14)
        self.entry_romaneio.pack(side="left", padx=(4, 6))
        self.entry_romaneio.bind("<Return>", lambda e: self.salvar_romaneio_item(avancar=True))

        ttk.Button(
            barra_rom, text="Definir Romaneio (Enter)", command=lambda: self.salvar_romaneio_item(avancar=True)
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            barra_rom, text="Limpar Item", command=self.limpar_romaneio_item
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            barra_rom, text="Limpar Todos", command=self.limpar_todos_romaneios
        ).pack(side="right")

        # 5. Controles, status em destaque e barra de progresso
        frame_acao = ttk.Frame(self.root, padding=(10, 3))
        frame_acao.pack(fill="x")
        self.btn_iniciar = ttk.Button(
            frame_acao, text="Iniciar Preenchimento", command=self.iniciar, state="disabled"
        )
        self.btn_iniciar.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self.btn_parar = ttk.Button(frame_acao, text="Parar", command=self.parar, state="disabled")
        self.btn_parar.pack(side="left", fill="x", expand=True, padx=(6, 0))

        self.lbl_status = ttk.Label(
            self.root, textvariable=self.status_execucao, font=("Segoe UI", 9, "bold"), foreground="#1B5E20"
        )
        self.lbl_status.pack(anchor="w", padx=12, pady=(1, 1))

        self.progresso = ttk.Progressbar(self.root, mode="determinate")
        self.progresso.pack(fill="x", padx=10, pady=(1, 3))

        # 6. Log
        frame_log = ttk.LabelFrame(
            self.root, text="Acompanhamento (Emergência: jogue o mouse no canto superior esquerdo)", padding=5
        )
        frame_log.pack(fill="x", **pad)
        self.txt_log = tk.Text(frame_log, height=5, state="disabled", font=("Consolas", 9))
        scroll_log = ttk.Scrollbar(frame_log, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=scroll_log.set)
        self.txt_log.pack(side="left", fill="both", expand=True)
        scroll_log.pack(side="right", fill="y")

    def _definir_status(self, texto, cor="#1B5E20"):
        def _upd():
            self.status_execucao.set(texto)
            self.lbl_status.configure(foreground=cor)

        self.root.after(0, _upd)

    def _ao_mudar_modo(self):
        eh_semi = self.modo_operacao.get() == "semiautomatico"
        vazio_acao = "pausa para digitar manualmente" if self.pausar_romaneio_vazio.get() else "pula direto (6 Enters)"
        try:
            tempo_s = float(self.tempo_salvamento.get())
        except Exception:
            tempo_s = 4.5

        if eh_semi:
            self.chk_salvar_semi.configure(state="normal")
            self.spin_espera.configure(state="disabled")
            self.spin_f2.configure(state="disabled")
            acao_final = (
                f"salva com F3 (espera {tempo_s:.1f}s)"
                if self.salvar_no_semiauto.get()
                else "para em Equipe para você salvar manualmente"
            )
            self.desc_modo.set(
                f"Semiautomático: aguarda 'Data e Hora' | Romaneio preenchido na tabela vai automático; vazio {vazio_acao} | {acao_final}."
            )
            self.btn_iniciar.configure(text="Iniciar Modo Semiautomático / Manual")
        else:
            self.chk_salvar_semi.configure(state="disabled")
            self.spin_espera.configure(state="normal")
            self.spin_f2.configure(state="normal")
            self.desc_modo.set(
                f"Automático: Novo (F2) -> até 3 Enters/Data | Romaneio na tabela vai automático; vazio {vazio_acao} | Salvar (F3) com espera configurada."
            )
            self.btn_iniciar.configure(text="Iniciar Modo Automático")

        if self.registros:
            self._atualizar_tabela(manter_selecao=True)

    # --- Edição de Romaneio por lançamento específico ---
    def _ao_selecionar_item_tabela(self, _event=None):
        selecao = self.tree.selection()
        if not selecao or not self.registros:
            return
        idx = self.tree.index(selecao[0])
        if 0 <= idx < len(self.registros):
            self.indice_editando = idx
            reg = self.registros[idx]
            self.item_romaneio_label.set(f"Item #{idx + 1} (Placa {reg['Placa'] or '-'}):")
            self.valor_romaneio_edit.set(reg.get("Romaneio", ""))

    def _ao_duplo_clique_tabela(self, _event=None):
        self._ao_selecionar_item_tabela()
        self.entry_romaneio.focus_set()
        self.entry_romaneio.select_range(0, "end")

    def salvar_romaneio_item(self, avancar=False):
        if self.rodando:
            messagebox.showinfo("Em execução", "Pare a automação antes de alterar os Romaneios.")
            return
        if self.indice_editando is None or not (0 <= self.indice_editando < len(self.registros)):
            messagebox.showwarning("Selecione um item", "Clique primeiro em um lançamento na tabela acima.")
            return

        idx = self.indice_editando
        novo_val = self.valor_romaneio_edit.get().strip()
        self.registros[idx]["Romaneio"] = novo_val
        self._atualizar_linha_tabela(idx)

        if novo_val:
            self.log(f"Romaneio do Item #{idx + 1} definido como '{novo_val}'.")
        else:
            self.log(f"Romaneio do Item #{idx + 1} limpo (sem valor fixo).")

        if avancar and idx + 1 < len(self.registros):
            prox = idx + 1
            filhos = self.tree.get_children()
            if prox < len(filhos):
                self.tree.selection_set(filhos[prox])
                self.tree.see(filhos[prox])
                self._ao_selecionar_item_tabela()
                self.entry_romaneio.focus_set()
                self.entry_romaneio.select_range(0, "end")

    def limpar_romaneio_item(self):
        if self.indice_editando is None or self.rodando:
            return
        self.valor_romaneio_edit.set("")
        self.salvar_romaneio_item(avancar=False)

    def limpar_todos_romaneios(self):
        if not self.registros or self.rodando:
            return
        for r in self.registros:
            r["Romaneio"] = ""
        self.valor_romaneio_edit.set("")
        self._atualizar_tabela(manter_selecao=True)
        self.log("Todos os Romaneios específicos foram limpos.")

    def _texto_coluna_romaneio(self, valor):
        if valor:
            return valor
        return "(manual)" if self.pausar_romaneio_vazio.get() else "(pular)"

    def _atualizar_linha_tabela(self, idx):
        filhos = self.tree.get_children()
        if 0 <= idx < len(filhos):
            r = self.registros[idx]
            self.tree.item(
                filhos[idx],
                values=(
                    idx + 1,
                    r["Data"],
                    r["Producao"],
                    r["Km Inicial"],
                    r["Km Final"],
                    r["Lado"],
                    r["Faixa"],
                    r["Placa"],
                    self._texto_coluna_romaneio(r.get("Romaneio", "")),
                    r["Largura (m)"],
                    r["Espessura (cm)"],
                    r["Peso (t)"],
                ),
            )

    def log(self, mensagem):
        def _escrever():
            self.txt_log.configure(state="normal")
            self.txt_log.insert("end", f"{mensagem}\n")
            self.txt_log.see("end")
            self.txt_log.configure(state="disabled")

        self.root.after(0, _escrever)

    def _destacar_item_tabela(self, indice):
        def _sel():
            filhos = self.tree.get_children()
            if 0 <= indice < len(filhos):
                item_id = filhos[indice]
                self.tree.selection_set(item_id)
                self.tree.see(item_id)

        self.root.after(0, _sel)

    def _atualizar_status_posicoes(self):
        p_novo = f"clique {self.pos_novo}" if self.pos_novo else "tecla F2"
        p_salvar = f"clique {self.pos_salvar}" if self.pos_salvar else "tecla F3"
        self.status_posicoes.set(f"Novo: {p_novo} | Salvar: {p_salvar}")

    def capturar_posicao(self, alvo):
        if self.rodando:
            return
        nomes = {"novo": "botão 'Novo - F2'", "salvar": "botão 'Salvar - F3'"}
        self.log(f"Posicione o mouse sobre o {nomes[alvo]} em 3 segundos...")

        def _contar():
            for seg in (3, 2, 1):
                self.log(f"   Capturando em {seg}...")
                time.sleep(1)
            pos = pyautogui.position()
            coord = (int(pos.x), int(pos.y))
            if alvo == "novo":
                self.pos_novo = coord
            elif alvo == "salvar":
                self.pos_salvar = coord
            self.log(f"   Posição de {nomes[alvo]} salva em {coord}.")
            self.root.after(0, self._atualizar_status_posicoes)

        threading.Thread(target=_contar, daemon=True).start()

    def limpar_posicoes(self):
        self.pos_novo = None
        self.pos_salvar = None
        self._atualizar_status_posicoes()
        self.log("Capturas limpas: usando teclas F2 e F3.")

    def _perguntar_na_tela(self, titulo, mensagem):
        evento = threading.Event()
        resposta = {"continuar": False}

        def _abrir():
            resposta["continuar"] = messagebox.askokcancel(titulo, mensagem)
            evento.set()

        self.root.after(0, _abrir)
        evento.wait()
        return resposta["continuar"]

    def selecionar_arquivo(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a planilha PDC (.xlsx)",
            filetypes=[("Planilha Excel PDC", "*.xlsx *.xlsm")],
        )
        if not caminho:
            return
        self.caminho_atual = caminho
        self._carregar_arquivo(caminho)

    def _recarregar_preview(self):
        if self.caminho_atual:
            romaneios_salvos = [r.get("Romaneio", "") for r in self.registros]
            self._carregar_arquivo(self.caminho_atual, silencioso=True, romaneios_anteriores=romaneios_salvos)

    def _carregar_arquivo(self, caminho, silencioso=False, romaneios_anteriores=None):
        try:
            registros, encarregado, data_exec = ler_planilha_pdc(
                caminho, usar_hifen_placa=self.usar_hifen_placa.get()
            )
            if not registros:
                messagebox.showwarning(
                    "Nenhum lançamento",
                    "Nenhum registro preenchido foi encontrado na tabela da planilha PDC.",
                )
                return

            if romaneios_anteriores:
                for i, r in enumerate(registros):
                    if i < len(romaneios_anteriores):
                        r["Romaneio"] = romaneios_anteriores[i]

            self.registros = registros
            self.caminho_arquivo.set(caminho)
            if not silencioso:
                self.equipe_fixa.set(encarregado)
            self.info_arquivo.set(
                f"{len(registros)} lançamento(s) encontrado(s) | Data: {data_exec or '-'} | Encarregado: {encarregado or '-'}"
            )
            self.linha_inicial.set(1)
            self.spin_linha.configure(to=len(registros))
            self.btn_iniciar.configure(state="normal")
            self._atualizar_tabela(manter_selecao=silencioso)

            if not silencioso and self.tree.get_children():
                self.tree.selection_set(self.tree.get_children()[0])
                self._ao_selecionar_item_tabela()

            if not silencioso:
                self.log(f"PDC carregada: {os.path.basename(caminho)} ({len(registros)} lançamento(s)).")
                self.log("Dica: clique em qualquer linha da tabela para preencher o Romaneio daquele lançamento específico.")

        except Exception as erro:
            messagebox.showerror("Erro ao ler PDC", f"Não foi possível ler a planilha:\n{erro}")

    def _atualizar_tabela(self, manter_selecao=False):
        idx_ant = self.indice_editando if manter_selecao else None
        for item in self.tree.get_children():
            self.tree.delete(item)
        for i, r in enumerate(self.registros, start=1):
            self.tree.insert(
                "",
                "end",
                values=(
                    i,
                    r["Data"],
                    r["Producao"],
                    r["Km Inicial"],
                    r["Km Final"],
                    r["Lado"],
                    r["Faixa"],
                    r["Placa"],
                    self._texto_coluna_romaneio(r.get("Romaneio", "")),
                    r["Largura (m)"],
                    r["Espessura (cm)"],
                    r["Peso (t)"],
                ),
            )
        if idx_ant is not None:
            filhos = self.tree.get_children()
            if 0 <= idx_ant < len(filhos):
                self.tree.selection_set(filhos[idx_ant])

    def iniciar(self):
        if not self.registros or self.rodando:
            return

        inicio = self.linha_inicial.get()
        if inicio < 1 or inicio > len(self.registros):
            messagebox.showwarning("Item inválido", f"Escolha um item inicial entre 1 e {len(self.registros)}.")
            return

        registros_copia = [dict(r) for r in self.registros]

        config = {
            "registros": registros_copia,
            "modo": self.modo_operacao.get(),
            "salvar_no_semiauto": self.salvar_no_semiauto.get(),
            "pausar_romaneio_vazio": self.pausar_romaneio_vazio.get(),
            "indice_inicial": inicio - 1,
            "espera": int(self.espera_inicial.get()),
            "espera_pos_f2": float(self.espera_pos_f2.get()),
            "tempo_salvamento": float(self.tempo_salvamento.get()),
            "pausa": float(self.pausa_acoes.get()),
            "modo_lista": self.modo_lista.get(),
            "aviso_ao_salvar": self.aviso_ao_salvar.get(),
            "pausar_placa_ausente": self.pausar_placa_ausente.get(),
            "produto": self.produto_fixo.get().strip(),
            "equipe": self.equipe_fixa.get().strip(),
            "pos_novo": self.pos_novo,
            "pos_salvar": self.pos_salvar,
            "fixos": {
                "Chegada": self.temp_chegada.get().strip(),
                "Aplicacao": self.temp_aplicacao.get().strip(),
                "Rolagem": self.temp_rolagem.get().strip(),
            },
        }

        self.rodando = True
        self.parar_evento.clear()
        self.btn_iniciar.configure(state="disabled")
        self.btn_parar.configure(state="normal")
        self.progresso.configure(maximum=len(registros_copia) - config["indice_inicial"], value=0)

        threading.Thread(target=self._executar_automacao, args=(config,), daemon=True).start()

    def parar(self):
        if self.rodando:
            self.parar_evento.set()
            self._definir_status("Parando execução...", "#B71C1C")
            self.log("Parada solicitada...")

    def _pressionar_enters(self, quantidade):
        for _ in range(quantidade):
            if self.parar_evento.is_set():
                return False
            pyautogui.press("enter")
        return True

    def _localizar_data_automatico(self):
        """
        No modo Automático (após apertar Novo / F2):
        - Verifica se 'Data e Hora' já está selecionada.
        - Caso não esteja, aperta Enter até no máximo 3 vezes, parando imediatamente
          se identificar que o campo 'Data e Hora' ficou selecionado antes disso.
        - Se concluir os 3 Enters sem leitura direta, prossegue normalmente no campo Data.
        """
        achou, texto = verificar_data_hora_selecionada(permitir_ctrl_c=True)
        if achou:
            self.log(f"   -> 'Data e Hora' já selecionada ({texto})! Iniciando preenchimento...")
            return True

        for tentativa in range(1, ENTERS_NOVO_ATE_DATA + 1):
            if self.parar_evento.is_set():
                return False
            pyautogui.press("enter")
            if not aguardar_segundos(0.22, self.parar_evento):
                return False
            achou, texto = verificar_data_hora_selecionada(permitir_ctrl_c=True)
            if achou:
                self.log(
                    f"   -> 'Data e Hora' identificada após {tentativa} Enter(s) ({texto})! Seguindo..."
                )
                return True

        self.log(f"   -> {ENTERS_NOVO_ATE_DATA} Enters enviados após Novo (F2). Prosseguindo no campo Data...")
        return True

    def _aguardar_data_semiautomatico(self, ignorar_texto=None):
        """No modo Semiautomático/Manual, aguarda silenciosamente você selecionar 'Data e Hora'."""
        self._definir_status("AGUARDANDO: clique em Novo (F2) e selecione o campo 'Data e Hora'...", "#00529B")
        self.log("   >> Aguardando você selecionar o campo 'Data e Hora' no programa...")
        ultimo_foco = None
        while not self.parar_evento.is_set():
            _, _, hwnd_atual = obter_janela_e_foco()
            mudou_foco = hwnd_atual is not None and hwnd_atual != ultimo_foco
            ultimo_foco = hwnd_atual

            achou, texto = verificar_data_hora_selecionada(
                permitir_ctrl_c=mudou_foco,
                ignorar_texto=ignorar_texto,
            )
            if achou:
                self.log(f"   -> 'Data e Hora' detectada ({texto})! Iniciando preenchimento...")
                time.sleep(0.15)
                return True
            time.sleep(0.18)

        return False

    def _preencher_campo(self, texto, tipo, config):
        if not texto:
            return True

        modo_lista = config["modo_lista"]

        if tipo in ("lista", "placa"):
            if modo_lista == "buscar na lista":
                status, info = selecionar_em_combobox_focado(texto)
                if status == "ok":
                    if tipo == "placa":
                        self.log(f"   -> Caminhão selecionado: {info}")
                    return True
                elif status == "nao_encontrado":
                    self.log(f"   AVISO: '{texto}' não encontrado entre os {info} itens da lista!")
                    if tipo == "placa" and config["pausar_placa_ausente"]:
                        continuar = self._perguntar_na_tela(
                            "Caminhão não encontrado na lista",
                            f"A placa '{texto}' não foi encontrada na lista pré-cadastrada ({info} itens).\n\n"
                            "Selecione o caminhão manualmente no programa, deixe o foco no campo 'Placa'\n"
                            "e clique em OK para continuar (ou Cancelar para interromper).",
                        )
                        if not continuar:
                            self.parar_evento.set()
                            return False
                        self.log("Retomando em 3 segundos... clique no campo Placa se necessário.")
                        if not aguardar_segundos(3.0, self.parar_evento):
                            return False
                    return True
                pyautogui.write(remover_acentos(texto), interval=0.01)
                return True

            if modo_lista == "digitar rápido":
                pyautogui.write(remover_acentos(texto), interval=0.01)
                return True

        pyperclip.copy(texto)
        pyautogui.hotkey("ctrl", "a")
        pyautogui.hotkey("ctrl", "v")
        return True

    def _executar_blocos(self, lista_passos, reg, config):
        fixos = config["fixos"]
        for qtd_enters, nome_campo, tipo in lista_passos:
            if qtd_enters > 0 and not self._pressionar_enters(qtd_enters):
                return False

            if tipo == "fixo":
                valor = fixos.get(nome_campo, "")
                ok = self._preencher_campo(valor, "texto", config)
            elif nome_campo == "Produto":
                ok = self._preencher_campo(config["produto"], "lista", config) if config["produto"] else True
            elif nome_campo == "Equipe":
                equipe_val = config["equipe"] or reg.get("Equipe", "")
                ok = self._preencher_campo(equipe_val, "texto", config)
            else:
                ok = self._preencher_campo(reg.get(nome_campo, ""), tipo, config)

            if not ok or self.parar_evento.is_set():
                return False

        return True

    def _executar_automacao(self, config):
        pyautogui.PAUSE = config["pausa"]
        registros = config["registros"]
        eh_automatico = config["modo"] == "automatico"
        deve_salvar = eh_automatico or config["salvar_no_semiauto"]
        indice_inicial = config["indice_inicial"]
        aviso_ao_salvar = config["aviso_ao_salvar"]
        tempo_salvamento = config["tempo_salvamento"]

        try:
            if eh_automatico:
                self._definir_status("Clique na janela 'APONTAMENTO DA QUALIDADE'...", "#00529B")
                self.log("MODO AUTOMÁTICO — Clique na janela 'APONTAMENTO DA QUALIDADE' agora!")
                for seg in range(config["espera"], 0, -1):
                    if self.parar_evento.is_set():
                        self.log("Cancelado antes de iniciar.")
                        return
                    self.log(f"Iniciando em {seg}...")
                    if not aguardar_segundos(1.0, self.parar_evento):
                        return
            else:
                self.log("MODO SEMIAUTOMÁTICO / MANUAL ATIVO!")
                self.log("Vá para o programa, clique em Novo (F2) e selecione o campo 'Data e Hora'.")
                time.sleep(0.4)

            feitos = 0
            total = len(registros)
            ultima_data_colada = None

            for idx in range(indice_inicial, total):
                if self.parar_evento.is_set():
                    self.log(f"Interrompido antes do item {idx + 1}.")
                    return

                reg = registros[idx]
                romaneio_item = reg.get("Romaneio", "").strip()
                self._destacar_item_tabela(idx)
                info_rom = f" | Romaneio: {romaneio_item}" if romaneio_item else ""
                self.log(
                    f"Item {idx + 1}/{total} — Placa {reg['Placa']} | "
                    f"Km {reg['Km Inicial']} -> {reg['Km Final']}{info_rom}"
                )

                # 1. Posiciona em 'Data e Hora'
                if eh_automatico:
                    self._definir_status(f"Item {idx + 1}/{total}: criando Novo (F2)...", "#1B5E20")
                    if config["pos_novo"]:
                        pyautogui.click(config["pos_novo"][0], config["pos_novo"][1])
                    else:
                        apertar_tecla_funcao("f2", duracao=0.10)
                    if not aguardar_segundos(config["espera_pos_f2"], self.parar_evento):
                        return
                    if not self._localizar_data_automatico():
                        self.log(f"Interrompido no item {idx + 1}.")
                        return
                else:
                    if not self._aguardar_data_semiautomatico(ignorar_texto=ultima_data_colada):
                        self.log(f"Interrompido no item {idx + 1}.")
                        return

                # 2. Parte 1: Preenche de 'Data' até 'Placa'
                self._definir_status(f"Item {idx + 1}/{total}: preenchendo Data até Placa...", "#1B5E20")
                if not self._executar_blocos(PASSOS_ATE_PLACA, reg, config):
                    self.log(f"Interrompido no item {idx + 1}. Aperte F4 no programa para cancelar.")
                    return

                # 3. Transição Placa -> Romaneio/Rg -> Largura (vale no Manual e no Automático)
                if romaneio_item:
                    if not self._pressionar_enters(ENTERS_PLACA_ATE_ROMANEIO):
                        self.log(f"Interrompido no item {idx + 1}.")
                        return
                    self._definir_status(
                        f"Item {idx + 1}/{total}: preenchendo Romaneio '{romaneio_item}'...", "#1B5E20"
                    )
                    self.log(f"   -> Preenchendo Romaneio específico da interface: {romaneio_item}")
                    self._preencher_campo(romaneio_item, "texto", config)
                    # 1 Enter para confirmar Romaneio + 2 Enters até Largura = 3 Enters
                    if not self._pressionar_enters(1 + ENTERS_ROMANEIO_ATE_LARGURA):
                        self.log(f"Interrompido no item {idx + 1}.")
                        return
                elif config["pausar_romaneio_vazio"]:
                    if not self._pressionar_enters(ENTERS_PLACA_ATE_ROMANEIO):
                        self.log(f"Interrompido no item {idx + 1}.")
                        return

                    self._definir_status(
                        f"Item {idx + 1}/{total} — PAUSA NO ROMANEIO: digite o Romaneio/Rg e aperte ENTER!",
                        "#E65100",
                    )
                    self.log("   >> PAUSA NO ROMANEIO/RG: digite o valor manualmente e aperte ENTER para continuar...")

                    if not aguardar_enter_usuario(self.parar_evento):
                        self.log(f"Interrompido aguardando Romaneio no item {idx + 1}.")
                        return

                    self._definir_status(
                        f"Item {idx + 1}/{total}: avançando +2 Enters e finalizando até Equipe...",
                        "#1B5E20",
                    )
                    self.log("   -> Enter detectado! Enviando +2 Enters e preenchendo Largura até Equipe...")
                    if not self._pressionar_enters(ENTERS_ROMANEIO_ATE_LARGURA):
                        self.log(f"Interrompido no item {idx + 1}.")
                        return
                else:
                    if not self._pressionar_enters(ENTERS_DIRETO_ATE_LARGURA):
                        self.log(f"Interrompido no item {idx + 1}.")
                        return

                # 4. Parte 2: Preenche de 'Largura' até 'Equipe'
                self._definir_status(f"Item {idx + 1}/{total}: preenchendo Largura até Equipe...", "#1B5E20")
                if not self._executar_blocos(PASSOS_APOS_ROMANEIO, reg, config):
                    self.log(f"Interrompido no item {idx + 1}. Aperte F4 no programa para cancelar.")
                    return

                ultima_data_colada = reg.get("Data", "")

                # 5. Finalização: Salva (F3) aguardando o tempo de salvamento (3 a 5s) ou deixa manual
                if deve_salvar:
                    pyautogui.press("enter")
                    time.sleep(0.3)
                    if config["pos_salvar"]:
                        pyautogui.click(config["pos_salvar"][0], config["pos_salvar"][1])
                    else:
                        apertar_tecla_funcao("f3", duracao=0.10)

                    self._definir_status(
                        f"Item {idx + 1}/{total}: salvando... aguardando {tempo_salvamento:.1f}s",
                        "#00529B",
                    )
                    self.log(f"   -> Salvar (F3) acionado. Aguardando {tempo_salvamento:.1f}s de salvamento...")
                    if not aguardar_segundos(tempo_salvamento, self.parar_evento):
                        return

                    if aviso_ao_salvar:
                        pyautogui.press("enter")
                        if not aguardar_segundos(0.5, self.parar_evento):
                            return

                    if not eh_automatico and idx + 1 < total:
                        self.log(
                            f"Item {idx + 1} salvo! Abra o próximo (F2) e selecione 'Data e Hora' para o item {idx + 2}."
                        )
                else:
                    self._definir_status(
                        f"Item {idx + 1}/{total} concluído! Salve manualmente (F3) e abra o próximo (F2).",
                        "#00529B",
                    )
                    self.log(
                        f"Item {idx + 1} finalizado até Equipe! Salve manualmente (F3), depois abra Novo (F2) e selecione 'Data e Hora'."
                    )
                    if not aguardar_segundos(0.6, self.parar_evento):
                        return

                feitos += 1
                self.root.after(0, lambda v=feitos: self.progresso.configure(value=v))

            self._definir_status("Concluído! Todos os lançamentos da PDC foram preenchidos.", "#1B5E20")
            self.log("Concluído! Todos os lançamentos da PDC foram processados.")
            self.root.after(0, lambda: messagebox.showinfo("Finalizado", "Todos os lançamentos foram concluídos!"))

        except pyautogui.FailSafeException:
            self._definir_status("PARADA DE EMERGÊNCIA acionada.", "#B71C1C")
            self.log("PARADA DE EMERGÊNCIA acionada (mouse no canto superior esquerdo).")
            self.root.after(
                0,
                lambda: messagebox.showwarning(
                    "Parada de emergência",
                    "Automação interrompida.\nSe o registro ficou pela metade, aperte F4 no programa.",
                ),
            )
        except Exception as erro:
            self._definir_status(f"Erro: {erro}", "#B71C1C")
            self.log(f"Erro durante a execução: {erro}")
            self.root.after(0, lambda e=erro: messagebox.showerror("Erro", f"Ocorreu um erro:\n{e}"))
        finally:
            self.root.after(0, self._finalizar_estado)

    def _finalizar_estado(self):
        self.rodando = False
        self.btn_iniciar.configure(state="normal" if self.registros else "disabled")
        self.btn_parar.configure(state="disabled")


if __name__ == "__main__":
    try:
        janela = tk.Tk()
        AppAutomacaoPDC(janela)
        janela.mainloop()
    except Exception:
        detalhe = traceback.format_exc()
        try:
            with open("erro_automacao.log", "w", encoding="utf-8") as f:
                f.write(detalhe)
        except Exception:
            pass
        try:
            r = tk.Tk()
            r.withdraw()
            messagebox.showerror(
                "Erro ao abrir o programa",
                f"Ocorreu um erro ao iniciar:\n\n{detalhe}\n\n"
                "(O erro também foi salvo em 'erro_automacao.log'.)",
            )
            r.destroy()
        except Exception:
            print(detalhe)
            input("Pressione Enter para sair...")