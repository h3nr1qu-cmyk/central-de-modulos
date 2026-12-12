import os
import re
import csv
import sys
import json
import time
import ctypes
import socket
import traceback
import threading
import subprocess
import unicodedata
from datetime import datetime, date, time as dt_time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# =============================================================================
# METADADOS LIDOS AUTOMATICAMENTE PELA CENTRAL MODULAR (CARD EM TONS DE VERMELHO)
# =============================================================================
MODULO_INFO = {
    "nome": "Apontamento Auto PDC",
    "descricao": "Automação de leitura de planilhas PDC e preenchimento no Apontamento da Qualidade.",
    "cor": "#C81E1E",
    "icone": "🚛",
    "ordem": 10,
}

# =============================================================================
# VERIFICAÇÃO SOB DEMANDA DE BIBLIOTECAS (SEGURA PARA EXECUÇÃO EM ABA)
# =============================================================================
BIBLIOTECAS_OBRIGATORIAS = [
    ("openpyxl", "openpyxl"),
    ("pyautogui", "pyautogui"),
    ("pyperclip", "pyperclip"),
]

openpyxl = None
pyautogui = None
pyperclip = None


def _resolver_janela_pai(widget):
    """Retorna a janela toplevel para usar em messagebox/filedialog com segurança."""
    if widget is None:
        return None
    try:
        if widget.winfo_exists():
            return widget.winfo_toplevel()
    except Exception:
        pass
    return None


def garantir_bibliotecas_carregadas(parent=None):
    """Importa as bibliotecas necessárias sem derrubar a Central caso falte alguma."""
    global openpyxl, pyautogui, pyperclip
    janela_pai = _resolver_janela_pai(parent)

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
            parent=janela_pai,
        )
        if not instalar:
            return False, f"Bibliotecas ausentes: {lista_str}"

        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", *faltando])
            messagebox.showinfo(
                "Instalado",
                "Bibliotecas instaladas com sucesso! O módulo vai abrir agora.",
                parent=janela_pai,
            )
        except Exception as erro:
            msg = (
                f"Não foi possível instalar automaticamente.\n\n"
                f"Abra o Prompt de Comando (CMD) e execute:\n"
                f'"{sys.executable}" -m pip install {" ".join(faltando)}\n\n'
                f"Detalhes: {erro}"
            )
            messagebox.showerror("Erro ao instalar", msg, parent=janela_pai)
            return False, str(erro)

    try:
        import openpyxl as _openpyxl
        import pyautogui as _pyautogui
        import pyperclip as _pyperclip

        openpyxl = _openpyxl
        pyautogui = _pyautogui
        pyperclip = _pyperclip
        # Parada de emergência: jogue o mouse no canto superior esquerdo da tela para cancelar tudo
        pyautogui.FAILSAFE = True
        return True, ""
    except Exception as erro:
        return False, f"Erro ao importar dependências: {erro}"


# =============================================================================
# INTEGRAÇÃO COM USUÁRIO DA CENTRAL E HISTÓRICO AUTOMÁTICO (CSV)
# =============================================================================
_HISTORICO_LOCK = threading.Lock()

COLUNAS_HISTORICO_CSV = (
    "data_inicio",
    "data_fim",
    "duracao_seg",
    "usuario_nome",
    "usuario_id",
    "usuario_cargo",
    "computador",
    "planilha",
    "aba",
    "projeto",
    "equipe",
    "modo",
    "item_inicial",
    "itens_concluidos",
    "total_previsto",
    "status",
    "detalhes",
)


def _obter_pasta_base_modulos():
    """Retorna a pasta do módulo (normalmente Documentos\\MODULOS)."""
    try:
        return os.path.dirname(os.path.abspath(__file__))
    except Exception:
        return os.path.join(os.path.expanduser("~"), "Documents", "MODULOS")


def obter_pasta_historico():
    """Retorna a subpasta onde o histórico CSV é armazenado (ignorada na grade da Central)."""
    return os.path.join(_obter_pasta_base_modulos(), "_historico_apontamento")


def obter_caminho_historico_csv():
    return os.path.join(obter_pasta_historico(), "historico_apontamento_pdc.csv")


def obter_usuario_central_atual():
    """
    Lê dinamicamente o usuário logado na Central (variáveis de ambiente + fallback
    para _usuario_ativo.json), acompanhando trocas de conta feitas sem reiniciar a aba.
    """
    nome = os.environ.get("CENTRAL_USUARIO_NOME", "").strip()
    uid = os.environ.get("CENTRAL_USUARIO_ID", "").strip()
    cargo = os.environ.get("CENTRAL_USUARIO_CARGO", "").strip()

    if not nome:
        arq_sessao = os.path.join(_obter_pasta_base_modulos(), "_usuario_ativo.json")
        if os.path.isfile(arq_sessao):
            try:
                with open(arq_sessao, "r", encoding="utf-8") as f:
                    dados = json.load(f)
                if isinstance(dados, dict):
                    nome = str(dados.get("nome_completo") or "").strip()
                    uid = str(dados.get("id") or "").strip()
                    cargo = str(dados.get("cargo") or "").strip()
            except Exception:
                pass

    if not nome:
        return {
            "id": "",
            "nome_completo": "Visitante (não logado)",
            "cargo": "visitante",
            "logado": False,
        }

    return {
        "id": uid,
        "nome_completo": nome,
        "cargo": cargo or "comum",
        "logado": True,
    }


def registrar_historico_execucao(registro):
    """
    Grava uma linha de histórico no CSV (UTF-8 BOM, separador ';' para abrir direto no Excel).
    Se o arquivo estiver aberto/bloqueado no Excel, grava em um CSV contingência.
    """
    pasta = obter_pasta_historico()
    caminho_csv = obter_caminho_historico_csv()
    linha = [str(registro.get(col, "")).replace("\r", " ").replace("\n", " ") for col in COLUNAS_HISTORICO_CSV]

    with _HISTORICO_LOCK:
        os.makedirs(pasta, exist_ok=True)
        try:
            escrever_cabecalho = (not os.path.isfile(caminho_csv)) or os.path.getsize(caminho_csv) == 0
            with open(caminho_csv, "a", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f, delimiter=";")
                if escrever_cabecalho:
                    writer.writerow(COLUNAS_HISTORICO_CSV)
                writer.writerow(linha)
            return True, caminho_csv
        except PermissionError:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            contingencia = os.path.join(pasta, f"historico_apontamento_pdc_pendente_{ts}.csv")
            try:
                with open(contingencia, "w", encoding="utf-8-sig", newline="") as f:
                    writer = csv.writer(f, delimiter=";")
                    writer.writerow(COLUNAS_HISTORICO_CSV)
                    writer.writerow(linha)
                return False, f"CSV principal aberto no Excel; registro salvo em '{os.path.basename(contingencia)}'."
            except Exception as erro:
                return False, f"Não foi possível gravar histórico: {erro}"
        except Exception as erro:
            return False, f"Erro ao gravar histórico: {erro}"


def carregar_historico_execucoes(limite=500):
    """Lê os registros mais recentes do CSV principal (e eventuais arquivos pendentes)."""
    pasta = obter_pasta_historico()
    if not os.path.isdir(pasta):
        return []

    arquivos = []
    principal = obter_caminho_historico_csv()
    if os.path.isfile(principal):
        arquivos.append(principal)
    try:
        for nome in sorted(os.listdir(pasta)):
            if nome.startswith("historico_apontamento_pdc_pendente_") and nome.endswith(".csv"):
                arquivos.append(os.path.join(pasta, nome))
    except OSError:
        pass

    registros = []
    with _HISTORICO_LOCK:
        for arq in arquivos:
            try:
                with open(arq, "r", encoding="utf-8-sig", newline="") as f:
                    reader = csv.DictReader(f, delimiter=";")
                    for row in reader:
                        if row:
                            registros.append(row)
            except Exception:
                continue

    registros.reverse()
    return registros[:limite]


def abrir_no_sistema(caminho):
    """Abre um arquivo ou pasta no programa padrão do sistema operacional."""
    if sys.platform == "win32":
        os.startfile(caminho)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", caminho])
    else:
        subprocess.Popen(["xdg-open", caminho])


SpinboxWidget = getattr(ttk, "Spinbox", tk.Spinbox)
OPCAO_TODAS_ABAS = "(Todas as abas PDC)"

# =============================================================================
# PALETA AZUL-ESCURO IDÊNTICA À CENTRAL DE FERRAMENTAS (TEMAS["escuro"])
# =============================================================================
CORES = {
    "bg_main": "#1B1F27",
    "bg_card": "#222731",
    "bg_card_alt": "#14171E",
    "bg_input": "#262C38",
    "bg_input_disabled": "#1C212B",
    "bg_subtle": "#29303D",
    "bg_subtle_hover": "#353E4F",
    "bg_zebra": "#1F2530",
    "bg_log": "#14171E",
    "border": "#2F3646",
    "border_strong": "#3E4759",
    "fg_text": "#F8FAFC",
    "fg_secondary": "#CBD5E1",
    "fg_muted": "#8B97AD",
    "accent": "#2563EB",
    "accent_hover": "#1D4ED8",
    "success": "#22C55E",
    "success_hover": "#16A34A",
    "danger": "#DC2626",
    "danger_hover": "#B91C1C",
    "warn_bg": "#451A03",
    "warn_border": "#D97706",
    "warn_fg": "#FDE68A",
    "ok_fg": "#86EFAC",
    "info_fg": "#7DD3FC",
    "err_fg": "#FCA5A5",
}

# =============================================================================
# SEQUÊNCIA EXATA DE ENTERS A PARTIR DE 'DATA E HORA'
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

ENTERS_PRIMEIRO_AUTO = 1            # No Automático (1º lançamento): dá 1 clique no Enter antes de iniciar
ENTERS_POS_F2_AUTO = 3              # No Automático (próximos): após F2 dá 3 cliques no Enter (se não clicar na Data)
ENTERS_NOVO_ATE_DATA = 3            # No Semiautomático: após F2 envia até 3 Enters até o campo Data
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

# Aceita qualquer Data válida (com ou sem hora), ex.: "12/12/2026", "12/12/2026 10:00", "12/12/26"
REGEX_DATA_QUALQUER = re.compile(
    r"(?<!\d)(\d{1,2})([/-])(\d{1,2})\2(\d{2}|\d{4})(?!\d)"
)
REGEX_DATA_MASCARA = re.compile(
    r"^[\d\s_]{0,2}/[\d\s_]{0,2}/[\d\s_]{0,4}(?:\s*[\d\s_]{0,2}:[\d\s_]{0,2}(?::[\d\s_]{0,2})?)?$"
)

CLASSES_JANELA_SISTEMA = {
    "progman",
    "workerw",
    "shell_traywnd",
    "shell_secondarytraywnd",
    "notifyiconoverflowwindow",
    "windows.ui.core.corewindow",
    "multitaskingviewframe",
    "tasklistthumbnailwnd",
}

TITULOS_JANELA_SISTEMA = {
    "",
    "program manager",
    "task switching",
    "alternancia de tarefas",
    "pesquisar",
    "search",
    "iniciar",
    "start",
    "barra de tarefas",
}


# =============================================================================
# DETECÇÃO DE 'DATA E HORA', JANELA ATIVA, TECLAS F2 / ENTER E LISTAS (WIN32)
# =============================================================================
def remover_acentos(texto):
    return unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode("ascii")


def _eh_janela_propria(titulo):
    """Ignora eventos quando o foco estiver na janela da Central ou do próprio módulo."""
    norm = remover_acentos(titulo).lower()
    return (
        "automacao pdc" in norm
        or "apontamento auto pdc" in norm
        or "central modular de ferramentas" in norm
        or "historico de execucoes" in norm
    )


def _janela_externa_valida(fg, titulo, classe="", pid=None):
    """
    Retorna True somente quando o foco está na janela de outro programa
    (não no próprio app/Central, nem na área de trabalho ou barra de tarefas).
    """
    if not fg:
        return False
    if pid is not None and pid == os.getpid():
        return False
    if _eh_janela_propria(titulo):
        return False
    classe_low = str(classe or "").strip().lower()
    if classe_low in CLASSES_JANELA_SISTEMA:
        return False
    titulo_norm = remover_acentos(titulo).strip().lower()
    if titulo_norm in TITULOS_JANELA_SISTEMA:
        return False
    return True


def normalizar_chave(texto):
    """Remove acentos, hífens, espaços e pontuação para comparar itens de lista."""
    return re.sub(r"[^A-Z0-9]", "", remover_acentos(texto).upper())


def normalizar_cabecalho(texto):
    """Normaliza textos de cabeçalho do Excel para detecção automática de colunas."""
    return re.sub(r"\s+", " ", remover_acentos(texto or "")).strip().lower()


def eh_texto_data(texto):
    """
    Verifica se o texto lido corresponde a uma Data (com ou sem hora),
    ex.: '12/12/2026', '12/12/2026 10:00', '12/12/2026 10:00:00', '12/12/26' ou máscara de data.
    Ignora apenas vazio, textos longos que não são campo de data e a data sentinela '01/01/1999'.
    """
    if not texto:
        return False
    s = str(texto).strip()
    if not s or len(s) > 40 or "01/01/1999" in s:
        return False

    m = REGEX_DATA_QUALQUER.search(s)
    if m:
        dia = int(m.group(1))
        mes = int(m.group(3))
        ano_str = m.group(4)
        ano = int(ano_str) if len(ano_str) == 4 else (2000 + int(ano_str))
        if 1 <= dia <= 31 and 1 <= mes <= 12 and 1900 <= ano <= 2100:
            return True
        return False

    # Aceita também máscara de campo de data (ex.: "  /  /    " ou "__/__/____")
    if s.count("/") == 2 and REGEX_DATA_MASCARA.match(s):
        return True

    return False


# Alias mantido por compatibilidade
eh_texto_data_hora = eh_texto_data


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


def incrementar_romaneio(base, passo):
    """Incrementa a parte numérica final de um Romaneio (ex.: '005' + 1 -> '006', 'R10' + 2 -> 'R12')."""
    if passo == 0:
        return base
    m = re.search(r"(\d+)$", base)
    if not m:
        return base
    num_str = m.group(1)
    novo_num = int(num_str) + passo
    prefixo = base[:m.start(1)]
    return f"{prefixo}{str(novo_num).zfill(len(num_str))}"


def aplicar_barra_titulo_escura_windows(janela):
    """Ativa a barra de título escura no Windows 10/11 (apenas quando janela raiz ou Toplevel)."""
    if sys.platform != "win32" or not isinstance(janela, (tk.Tk, tk.Toplevel)):
        return
    try:
        janela.update()
        hwnd = ctypes.windll.user32.GetParent(janela.winfo_id()) or janela.winfo_id()
        valor = ctypes.c_int(1)
        for atributo in (20, 19):
            ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, atributo, ctypes.byref(valor), ctypes.sizeof(valor)
            )
    except Exception:
        pass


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

        user32 = ctypes.WinDLL("user32")
        user32.GetForegroundWindow.restype = wintypes.HWND
        user32.GetWindowTextLengthW.argtypes = [wintypes.HWND]
        user32.GetWindowTextLengthW.restype = ctypes.c_int
        user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
        user32.GetWindowTextW.restype = ctypes.c_int
        user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
        user32.GetClassNameW.restype = ctypes.c_int
        user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
        user32.GetWindowThreadProcessId.restype = wintypes.DWORD
        user32.GetGUIThreadInfo.argtypes = [wintypes.DWORD, ctypes.POINTER(GUITHREADINFO)]
        user32.GetGUIThreadInfo.restype = wintypes.BOOL
        user32.GetParent.argtypes = [wintypes.HWND]
        user32.GetParent.restype = wintypes.HWND
        user32.GetDlgCtrlID.argtypes = [wintypes.HWND]
        user32.GetDlgCtrlID.restype = ctypes.c_int
        user32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        user32.SendMessageW.restype = ctypes.LPARAM
        user32.GetAsyncKeyState.argtypes = [ctypes.c_int]
        user32.GetAsyncKeyState.restype = ctypes.c_short
        user32.GetCursorPos.argtypes = [ctypes.POINTER(wintypes.POINT)]
        user32.GetCursorPos.restype = wintypes.BOOL
        return user32, GUITHREADINFO, wintypes
    except Exception:
        return None


_WIN32 = _configurar_win32()

VK_LBUTTON = 0x01
VK_RETURN = 0x0D
VK_F2 = 0x71
WM_NCHITTEST = 0x0084
NCHITTEST_AREAS_IGNORADAS = {
    2,   # HTCAPTION (barra de título)
    3,   # HTSYSMENU
    8,   # HTMINBUTTON
    9,   # HTMAXBUTTON
    10,  # HTLEFT
    11,  # HTRIGHT
    12,  # HTTOP
    13,  # HTTOPLEFT
    14,  # HTTOPRIGHT
    15,  # HTBOTTOM
    16,  # HTBOTTOMLEFT
    17,  # HTBOTTOMRIGHT
    20,  # HTCLOSE
}
WM_GETTEXT = 0x000D
WM_GETTEXTLENGTH = 0x000E
EM_GETSEL = 0x00B0
EM_SETSEL = 0x00B1
CB_GETCOUNT = 0x0146
CB_GETLBTEXT = 0x0148
CB_GETLBTEXTLEN = 0x0149
CB_SETCURSEL = 0x014E
WM_COMMAND = 0x0111
CBN_SELCHANGE = 1
CBN_SELENDOK = 9


def obter_info_janela_ativa():
    """Retorna (hwnd_fg, titulo, classe, pid, hwnd_focus) da janela em foco no Windows."""
    if _WIN32 is None:
        return None, "", "", None, None
    user32, GUITHREADINFO, wintypes = _WIN32
    fg = user32.GetForegroundWindow()
    if not fg:
        return None, "", "", None, None

    tam_titulo = user32.GetWindowTextLengthW(fg)
    titulo = ""
    if tam_titulo > 0:
        buf = ctypes.create_unicode_buffer(tam_titulo + 1)
        user32.GetWindowTextW(fg, buf, tam_titulo + 1)
        titulo = buf.value

    buf_cls = ctypes.create_unicode_buffer(256)
    tam_cls = user32.GetClassNameW(fg, buf_cls, 256)
    classe = buf_cls.value if tam_cls > 0 else ""

    pid = wintypes.DWORD()
    tid = user32.GetWindowThreadProcessId(fg, ctypes.byref(pid))
    info = GUITHREADINFO()
    info.cbSize = ctypes.sizeof(GUITHREADINFO)
    hwnd_focus = info.hwndFocus if user32.GetGUIThreadInfo(tid, ctypes.byref(info)) else None
    return fg, titulo, classe, int(pid.value), hwnd_focus


def obter_janela_e_foco():
    fg, titulo, _, _, hwnd_focus = obter_info_janela_ativa()
    return fg, titulo, hwnd_focus


def ler_texto_controle(hwnd):
    if _WIN32 is None or not hwnd:
        return ""
    user32, _, _ = _WIN32
    tam = user32.SendMessageW(hwnd, WM_GETTEXTLENGTH, 0, 0)
    if tam > 200:
        return ""
    cap = (tam + 1) if tam > 0 else 128
    buf = ctypes.create_unicode_buffer(cap)
    copiados = user32.SendMessageW(hwnd, WM_GETTEXT, cap, ctypes.addressof(buf))
    if copiados <= 0:
        return ""
    return buf.value.strip()


def limpar_estado_tecla(vk_code, parar_evento):
    if _WIN32 is None:
        return
    user32, _, _ = _WIN32
    while (user32.GetAsyncKeyState(vk_code) & 0x8000) and not parar_evento.is_set():
        time.sleep(0.02)
    user32.GetAsyncKeyState(vk_code)


def obter_posicao_cursor():
    """Retorna a coordenada atual (x, y) do mouse na tela."""
    if _WIN32 is not None:
        user32, _, wintypes = _WIN32
        pt = wintypes.POINT()
        if user32.GetCursorPos(ctypes.byref(pt)):
            return (int(pt.x), int(pt.y))
    if pyautogui is not None:
        pos = pyautogui.position()
        return (int(pos.x), int(pos.y))
    return (0, 0)


def _clique_em_barra_titulo_ou_borda(hwnd, x, y):
    """
    Usa WM_NCHITTEST para identificar se o clique em (x, y) atingiu a barra de título,
    bordas ou botões de janela (minimizar/maximizar/fechar), evitando disparos acidentais.
    """
    if _WIN32 is None or not hwnd:
        return False
    user32, _, _ = _WIN32
    try:
        lparam = ((int(y) & 0xFFFF) << 16) | (int(x) & 0xFFFF)
        hit = int(user32.SendMessageW(hwnd, WM_NCHITTEST, 0, lparam))
        return hit in NCHITTEST_AREAS_IGNORADAS
    except Exception:
        return False


def _copiar_texto_selecionado_seguro(usar_ctrl_a=False):
    """Copia o texto selecionado no controle em foco aguardando a área de transferência atualizar."""
    marcador = f"__CHK_DH_{time.monotonic_ns()}__"
    try:
        pyperclip.copy(marcador)
        time.sleep(0.02)
        if usar_ctrl_a:
            pyautogui.hotkey("ctrl", "a")
            time.sleep(0.04)
        pyautogui.hotkey("ctrl", "c")
        for _ in range(4):
            time.sleep(0.05)
            copiado = pyperclip.paste().strip()
            if copiado != marcador:
                return copiado
    except Exception:
        pass
    return ""


def _eh_classe_editavel(hwnd):
    """Verifica se a classe Win32 do controle em foco é um campo de texto/edição."""
    if _WIN32 is None or not hwnd:
        return False
    user32, _, _ = _WIN32
    try:
        buf = ctypes.create_unicode_buffer(128)
        tam = user32.GetClassNameW(hwnd, buf, 128)
        if tam <= 0:
            return False
        cls = buf.value.lower()
        return any(k in cls for k in ("edit", "mask", "text", "date", "memo", "rich", "spin"))
    except Exception:
        return False


def _ler_selecao_win32(hwnd):
    """
    Consulta via EM_GETSEL se o controle em foco possui texto selecionado (destacado).
    Retorna (True, texto_selecionado) se houver seleção ativa, ou (False, "").
    """
    if _WIN32 is None or not hwnd or not _eh_classe_editavel(hwnd):
        return False, ""
    user32, _, _ = _WIN32
    try:
        ini = ctypes.c_uint32(0)
        fim = ctypes.c_uint32(0)
        user32.SendMessageW(hwnd, EM_GETSEL, ctypes.addressof(ini), ctypes.addressof(fim))
        a, b = int(ini.value), int(fim.value)
        if b > a and (b - a) <= 200:
            texto_total = ler_texto_controle(hwnd)
            if texto_total:
                if "01/01/1999" in texto_total:
                    return False, ""
                trecho = texto_total[a:b].strip()
                if trecho:
                    return True, trecho
            else:
                return True, f"(seleção {a}:{b})"
    except Exception:
        pass
    return False, ""


def verificar_selecao_ativa(permitir_ctrl_c=True, ignorar_texto=None):
    """
    Detecta se há QUALQUER texto selecionado no campo em foco da janela externa
    (SEM usar Ctrl+A, para não forçar seleção em campos não selecionados):
    1) Verifica via Win32 EM_GETSEL em controles editáveis;
    2) Caso não detecte via Win32, testa Ctrl+C puro verificando se algo foi copiado.
    """
    fg, titulo, classe, pid, hwnd_focus = obter_info_janela_ativa()

    if not _janela_externa_valida(fg, titulo, classe, pid):
        return False, ""

    if hwnd_focus:
        achou_w32, trecho_w32 = _ler_selecao_win32(hwnd_focus)
        if achou_w32:
            if ignorar_texto and trecho_w32 == ignorar_texto:
                return False, ""
            return True, trecho_w32

    if permitir_ctrl_c and fg:
        copiado = _copiar_texto_selecionado_seguro(usar_ctrl_a=False)
        if copiado and "01/01/1999" not in copiado:
            if ignorar_texto and copiado == ignorar_texto:
                return False, ""
            return True, copiado

    return False, ""


def ler_selecao_com_rechecagem(parar_evento=None, ignorar_texto=None):
    """
    Verifica se existe texto selecionado no campo focado; se não detectar na primeira
    leitura (tela ainda terminando de focar após Enter), recheca uma vez após 0.15s.
    """
    achou, lido = verificar_selecao_ativa(permitir_ctrl_c=True, ignorar_texto=ignorar_texto)
    if achou:
        return True, lido

    if parar_evento is not None:
        if not aguardar_segundos(0.15, parar_evento):
            return False, ""
    else:
        time.sleep(0.15)

    return verificar_selecao_ativa(permitir_ctrl_c=True, ignorar_texto=ignorar_texto)


def verificar_data_hora_selecionada(
    permitir_ctrl_c=False, ignorar_texto=None, tentar_ctrl_a=False, retornar_lido=False
):
    """
    Verifica se o campo atualmente selecionado/focado no programa externo contém
    uma Data (com ou sem hora, ex.: '12/12/2026' ou '12/12/2026 10:00').
    Quando retornar_lido=True e não encontrar Data, devolve (False, ultimo_texto_lido)
    para diagnóstico no log.
    """
    fg, titulo, classe, pid, hwnd_focus = obter_info_janela_ativa()

    if not _janela_externa_valida(fg, titulo, classe, pid):
        return False, ""

    ultimo_lido = ""

    if hwnd_focus:
        for candidato in (hwnd_focus, _WIN32[0].GetParent(hwnd_focus) if _WIN32 else None):
            txt = ler_texto_controle(candidato)
            if txt and not ultimo_lido:
                ultimo_lido = txt
            if eh_texto_data_hora(txt):
                if ignorar_texto and txt == ignorar_texto:
                    return False, (txt if retornar_lido else "")
                return True, txt

    if permitir_ctrl_c and fg:
        copiado = _copiar_texto_selecionado_seguro(usar_ctrl_a=False)
        if copiado:
            ultimo_lido = copiado
        if copiado and eh_texto_data_hora(copiado):
            if ignorar_texto and copiado == ignorar_texto:
                return False, (copiado if retornar_lido else "")
            return True, copiado

        # Se nada estava selecionado (ou só parte da data, ex.: o dia '12'), tenta selecionar tudo
        if tentar_ctrl_a and (not copiado or (len(copiado) <= 10 and any(ch.isdigit() for ch in copiado))):
            if _WIN32 is not None and hwnd_focus:
                try:
                    _WIN32[0].SendMessageW(hwnd_focus, EM_SETSEL, 0, -1)
                    time.sleep(0.03)
                    copiado_em = _copiar_texto_selecionado_seguro(usar_ctrl_a=False)
                    if copiado_em:
                        ultimo_lido = copiado_em
                    if copiado_em and eh_texto_data_hora(copiado_em):
                        if ignorar_texto and copiado_em == ignorar_texto:
                            return False, (copiado_em if retornar_lido else "")
                        return True, copiado_em
                except Exception:
                    pass

            copiado_all = _copiar_texto_selecionado_seguro(usar_ctrl_a=True)
            if copiado_all:
                ultimo_lido = copiado_all
            if copiado_all and eh_texto_data_hora(copiado_all):
                if ignorar_texto and copiado_all == ignorar_texto:
                    return False, (copiado_all if retornar_lido else "")
                return True, copiado_all

    return False, (ultimo_lido if retornar_lido else "")


def ler_data_hora_com_rechecagem(tentar_ctrl_a=True, parar_evento=None):
    """
    Lê o campo atual buscando qualquer Data válida (com ou sem hora).
    Se a primeira leitura vier vazia (campo ainda terminando de carregar após Enter),
    faz uma rechecagem curta após 0.20s antes de decidir enviar outro Enter.
    """
    achou, lido = verificar_data_hora_selecionada(
        permitir_ctrl_c=True,
        tentar_ctrl_a=tentar_ctrl_a,
        retornar_lido=True,
    )
    if achou:
        return True, lido

    if not lido:
        if parar_evento is not None:
            if not aguardar_segundos(0.20, parar_evento):
                return False, ""
        else:
            time.sleep(0.20)
        achou, lido = verificar_data_hora_selecionada(
            permitir_ctrl_c=True,
            tentar_ctrl_a=tentar_ctrl_a,
            retornar_lido=True,
        )
    return achou, lido


def aguardar_enter_usuario(parar_evento):
    if _WIN32 is None:
        return False

    user32, _, _ = _WIN32

    time.sleep(0.20)
    limpar_estado_tecla(VK_RETURN, parar_evento)

    while not parar_evento.is_set():
        estado = user32.GetAsyncKeyState(VK_RETURN)
        if (estado & 0x8000) or (estado & 0x0001):
            fg, titulo, classe, pid, _ = obter_info_janela_ativa()
            if not _janela_externa_valida(fg, titulo, classe, pid):
                limpar_estado_tecla(VK_RETURN, parar_evento)
                time.sleep(0.05)
                continue

            while (user32.GetAsyncKeyState(VK_RETURN) & 0x8000) and not parar_evento.is_set():
                time.sleep(0.02)
            time.sleep(0.18)
            return True

        time.sleep(0.02)

    return False


def selecionar_em_combobox_focado(valor_procurado):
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
# LEITURA UNIVERSAL DA PLANILHA PDC (MODELO ANTIGO + MODELO MEZENGA / MULTIABAS)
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
    if faixa is None or str(faixa).strip() == "":
        return ""
    f = str(faixa).strip().upper()
    if f in ("AC", "AC.", "ACOST", "ACOST.", "ACOSTAMENTO") or "ACOST" in f:
        return "ACOSTAMENTO"
    m = re.match(r"^(?:FAIXA\s*|F)?0?(\d+)$", f)
    if m:
        num = int(m.group(1))
        if 1 <= num <= 10:
            return f"FAIXA {num:02d}"
        return str(num)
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
    s = str(val).strip()
    m = re.search(r"(\d{1,2}/\d{1,2}/\d{2,4})", s)
    if m:
        return m.group(1)
    return s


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


def listar_abas_excel(caminho):
    wb = openpyxl.load_workbook(caminho, data_only=True, read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def _extrair_metadados_cabecalho(ws, limite_linha_cabecalho):
    data_exec = ""
    equipe = ""

    max_r_scan = min(ws.max_row, max(limite_linha_cabecalho - 1, 8))
    for r in range(1, max_r_scan + 1):
        for c in range(1, ws.max_column + 1):
            val = ws.cell(r, c).value
            if val is None:
                continue
            txt = str(val).strip()
            norm = normalizar_cabecalho(txt)

            if not data_exec and "data" in norm:
                m = re.search(r"(\d{1,2}/\d{1,2}/\d{2,4})", txt)
                if m:
                    data_exec = m.group(1)
                else:
                    abaixo = ws.cell(r + 1, c).value if r + 1 <= ws.max_row else None
                    cand_dt = formatar_data_execucao(abaixo)
                    if re.search(r"\d{1,2}/\d{1,2}/\d{2,4}", cand_dt):
                        data_exec = cand_dt
                    else:
                        for off in (1, 2, 3):
                            if c + off <= ws.max_column:
                                cand_dt = formatar_data_execucao(ws.cell(r, c + off).value)
                                if re.search(r"\d{1,2}/\d{1,2}/\d{2,4}", cand_dt):
                                    data_exec = cand_dt
                                    break

            if not equipe and ("equipe" in norm or "encarregado" in norm):
                if ":" in txt:
                    depois = txt.split(":", 1)[1].strip()
                    if depois:
                        equipe = depois.upper()
                if not equipe:
                    for off in (1, 2, 3):
                        if c + off <= ws.max_column:
                            cand = ws.cell(r, c + off).value
                            if cand is not None and str(cand).strip():
                                equipe = str(cand).strip().upper()
                                break

    if not equipe:
        for r in range(limite_linha_cabecalho + 1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if not isinstance(val, str):
                    continue
                norm = normalizar_cabecalho(val)
                if "encarregado" in norm or "equipe" in norm:
                    if ":" in val:
                        depois = val.split(":", 1)[1].strip()
                        if depois:
                            equipe = depois.upper()
                            break
            if equipe:
                break

    return data_exec, equipe


def _mapear_colunas_pdc(ws):
    linha_sub = None
    for r in range(1, min(ws.max_row, 18) + 1):
        for c in range(1, ws.max_column + 1):
            norm = normalizar_cabecalho(ws.cell(r, c).value)
            if "km" in norm and "inicial" in norm:
                linha_sub = r
                break
        if linha_sub:
            break

    if linha_sub is None:
        return None, None

    linha_top = max(1, linha_sub - 1)
    cols = {
        "num": None,
        "peso": None,
        "km_ini": None,
        "dist_ini": None,
        "km_fim": None,
        "dist_fim": None,
        "largura": None,
        "espessuras": [],
        "sentido": None,
        "faixa": None,
        "placa": None,
        "horas": [],
    }

    for c in range(1, ws.max_column + 1):
        top_txt = normalizar_cabecalho(ws.cell(linha_top, c).value)
        sub_txt = normalizar_cabecalho(ws.cell(linha_sub, c).value)
        comb = f"{top_txt} {sub_txt}".strip()

        if sub_txt in ("n", "no", "nº", "n°") or top_txt in ("n", "no", "nº", "n°", "n."):
            if cols["num"] is None:
                cols["num"] = c
        elif "ton" in comb or "quant" in top_txt or "desc." in top_txt:
            if cols["peso"] is None:
                cols["peso"] = c
        elif "km" in sub_txt and "inicial" in sub_txt:
            cols["km_ini"] = c
        elif "km" in sub_txt and "final" in sub_txt:
            cols["km_fim"] = c
        elif "dist" in sub_txt and "fixa" in sub_txt:
            if cols["km_ini"] is not None and cols["km_fim"] is None and cols["dist_ini"] is None:
                cols["dist_ini"] = c
            elif cols["km_fim"] is not None and cols["dist_fim"] is None:
                cols["dist_fim"] = c
        elif "largura" in comb:
            cols["largura"] = c
        elif "espessura" in comb:
            cols["espessuras"].append(c)
        elif "sentido" in comb:
            cols["sentido"] = c
        elif "faixa" in comb:
            cols["faixa"] = c
        elif "placa" in comb:
            cols["placa"] = c
        elif any(k in sub_txt for k in ("descarga", "inicio", "fim", "saida")):
            if "temp" not in top_txt and c < (cols["placa"] or 999) + 4:
                cols["horas"].append((sub_txt, c))

    prioridade = {"descarga": 1, "inicio": 2, "fim": 3, "saida": 4}
    cols["horas"].sort(key=lambda item: next((v for k, v in prioridade.items() if k in item[0]), 9))
    cols["horas"] = [c for _, c in cols["horas"]]

    return linha_sub + 1, cols


def _ler_worksheet_pdc(ws, usar_hifen_placa=True, usar_hora_pc=True, hora_padrao=""):
    linha_inicio, cols = _mapear_colunas_pdc(ws)
    if linha_inicio is None:
        return [], "", "", False

    data_exec, equipe = _extrair_metadados_cabecalho(ws, linha_inicio - 1)

    linhas_rodape = set()
    col_ref_esq = cols["num"] or cols["peso"] or cols["km_ini"] or 1
    for rng in ws.merged_cells.ranges:
        if rng.min_row >= linha_inicio and rng.min_col <= col_ref_esq + 5 and rng.max_col > rng.min_col:
            linhas_rodape.add(rng.min_row)

    def pegar(r, col_idx):
        return ws.cell(r, col_idx).value if col_idx else None

    registros = []
    anteriores = {}

    for r in range(linha_inicio, ws.max_row + 1):
        if r in linhas_rodape:
            break

        val_num = pegar(r, cols["num"])
        val_peso = pegar(r, cols["peso"])
        val_km_ini = pegar(r, cols["km_ini"])
        val_dist_ini = pegar(r, cols["dist_ini"])
        val_km_fim = pegar(r, cols["km_fim"])
        val_dist_fim = pegar(r, cols["dist_fim"])
        val_larg = pegar(r, cols["largura"])
        val_sent = pegar(r, cols["sentido"])
        val_faixa = pegar(r, cols["faixa"])
        val_placa = pegar(r, cols["placa"])

        if isinstance(val_num, str) and any(
            p in normalizar_cabecalho(val_num) for p in ("total", "obs", "assin", "nome do", "ass:")
        ):
            break

        if all(x is None or str(x).strip() == "" for x in (val_peso, val_km_ini, val_km_fim, val_placa)):
            continue

        val_esp = None
        for c_esp in reversed(cols["espessuras"]):
            v = ws.cell(r, c_esp).value
            if v is not None and str(v).strip() != "":
                val_esp = v
                break

        val_hora = None
        for c_h in cols["horas"]:
            v = ws.cell(r, c_h).value
            if v is not None and str(v).strip() != "":
                val_hora = v
                break

        def resolver_aspas(chave, valor):
            if isinstance(valor, str) and valor.strip() in ('"', "''", "”", "“"):
                return anteriores.get(chave, "")
            if valor is not None and str(valor).strip() != "":
                anteriores[chave] = valor
            return valor

        val_larg = resolver_aspas("largura", val_larg)
        val_esp = resolver_aspas("espessura", val_esp)
        val_sent = resolver_aspas("sentido", val_sent)
        val_faixa = resolver_aspas("faixa", val_faixa)
        val_placa = resolver_aspas("placa", val_placa)
        val_hora = resolver_aspas("hora", val_hora)

        hora_pdc = formatar_hora(val_hora)
        hora_vazia_na_pdc = not bool(hora_pdc)

        if hora_pdc:
            data_completa = f"{data_exec} {hora_pdc}".strip() if data_exec else ""
        elif usar_hora_pc:
            data_completa = f"{data_exec} (Relógio PC)".strip() if data_exec else "(Relógio PC)"
        else:
            hora_fixa = formatar_hora(hora_padrao) or datetime.now().strftime("%H:%M:%S")
            data_completa = f"{data_exec} {hora_fixa}".strip() if data_exec else ""

        esp_cm_str = ""
        if val_esp is not None and str(val_esp).strip() != "":
            esp_num = float(str(val_esp).replace(",", "."))
            if esp_num < 1:
                esp_num *= 100
            esp_cm_str = formatar_decimal_br(esp_num, casas_max=2)

        registros.append({
            "Aba": ws.title,
            "Data": data_completa,
            "_hora_vazia": hora_vazia_na_pdc,
            "Producao": data_exec,
            "Km Inicial": formatar_km(val_km_ini, val_dist_ini),
            "Km Final": formatar_km(val_km_fim, val_dist_fim),
            "Lado": formatar_lado(val_sent),
            "Faixa": formatar_faixa(val_faixa),
            "Placa": formatar_placa(val_placa, usar_hifen=usar_hifen_placa),
            "Romaneio": "",
            "Largura (m)": formatar_decimal_br(val_larg, casas_max=2),
            "Espessura (cm)": esp_cm_str,
            "Peso (t)": formatar_decimal_br(val_peso, casas_max=2),
            "Equipe": equipe,
        })

    return registros, equipe, data_exec, True


def ler_planilha_pdc(caminho, nome_aba=None, usar_hifen_placa=True, usar_hora_pc=True, hora_padrao=""):
    wb = openpyxl.load_workbook(caminho, data_only=True)
    try:
        if nome_aba == OPCAO_TODAS_ABAS:
            todos = []
            equipes = []
            datas = []
            for sname in wb.sheetnames:
                regs, eq, dt, eh_pdc = _ler_worksheet_pdc(
                    wb[sname],
                    usar_hifen_placa=usar_hifen_placa,
                    usar_hora_pc=usar_hora_pc,
                    hora_padrao=hora_padrao,
                )
                if eh_pdc and regs:
                    todos.extend(regs)
                    if eq and eq not in equipes:
                        equipes.append(eq)
                    if dt and dt not in datas:
                        datas.append(dt)
            eq_resumo = equipes[0] if len(equipes) == 1 else ", ".join(equipes)
            dt_resumo = datas[0] if len(datas) == 1 else (f"{datas[0]} a {datas[-1]}" if datas else "")
            return todos, eq_resumo, dt_resumo, OPCAO_TODAS_ABAS

        ws = None
        if nome_aba and nome_aba in wb.sheetnames:
            ws = wb[nome_aba]
        else:
            for sname in wb.sheetnames:
                if "pdc" in sname.lower() or "descarga" in sname.lower():
                    ws = wb[sname]
                    break
            if ws is None:
                ws = wb[wb.sheetnames[0]]

        regs, eq, dt, _ = _ler_worksheet_pdc(
            ws,
            usar_hifen_placa=usar_hifen_placa,
            usar_hora_pc=usar_hora_pc,
            hora_padrao=hora_padrao,
        )
        return regs, eq, dt, ws.title
    finally:
        wb.close()


# =============================================================================
# MODAL VISUALIZADOR DO HISTÓRICO DE EXECUÇÕES
# =============================================================================
class DialogHistoricoExecucoes(tk.Toplevel):
    def __init__(self, parent_widget):
        top = parent_widget.winfo_toplevel()
        super().__init__(top)
        self.title("Histórico de Execuções — Apontamento Auto PDC")
        self.configure(bg=CORES["bg_main"])
        self.transient(top)

        sw = max(800, self.winfo_screenwidth())
        sh = max(540, self.winfo_screenheight())
        w = min(1140, int(sw * 0.90))
        h = min(620, int(sh * 0.80))
        x = max(12, (sw - w) // 2)
        y = max(12, (sh - h) // 2 - 20)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(760, 420)
        aplicar_barra_titulo_escura_windows(self)

        self._dados = []
        self.var_busca = tk.StringVar(self, value="")
        self.var_resumo = tk.StringVar(self, value="")

        self._montar()
        self._carregar()

    def _montar(self):
        topo = ttk.Frame(self, style="Apont.Header.TFrame", padding=(14, 10))
        topo.pack(fill="x")

        ttk.Label(
            topo,
            text="📜  Histórico Automático de Execuções (com Usuário da Central)",
            style="Apont.HeaderTitle.TLabel",
        ).pack(side="left")

        ttk.Button(topo, text="↻ Atualizar", style="Apont.TButton", command=self._carregar).pack(side="right")

        tk.Frame(self, bg=CORES["border"], height=1).pack(fill="x")

        corpo = ttk.Frame(self, style="Apont.TFrame", padding=12)
        corpo.pack(fill="both", expand=True)

        barra = ttk.Frame(corpo, style="Apont.TFrame")
        barra.pack(fill="x", pady=(0, 8))

        ttk.Label(barra, text="Filtrar (usuário, projeto, planilha, status):", style="Apont.TLabel").pack(
            side="left", padx=(0, 8)
        )
        ent = ttk.Entry(barra, textvariable=self.var_busca, style="Apont.TEntry")
        ent.pack(side="left", fill="x", expand=True, padx=(0, 10))
        ent.bind("<KeyRelease>", lambda _e: self._filtrar())

        ttk.Button(barra, text="📊 Abrir CSV no Excel", style="Apont.Primary.TButton", command=self._abrir_csv).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(barra, text="📂 Abrir Pasta", style="Apont.TButton", command=self._abrir_pasta).pack(side="left")

        box_tv = ttk.Frame(corpo, style="Apont.Card.TFrame")
        box_tv.pack(fill="both", expand=True)

        cols = ("inicio", "usuario", "cargo", "planilha", "aba", "projeto", "modo", "itens", "duracao", "status", "detalhes")
        self.tv = ttk.Treeview(box_tv, columns=cols, show="headings", style="Apont.Treeview")

        defs = (
            ("inicio", "Início", 128, "center"),
            ("usuario", "Usuário", 155, "w"),
            ("cargo", "Cargo", 68, "center"),
            ("planilha", "Planilha", 150, "w"),
            ("aba", "Aba", 88, "center"),
            ("projeto", "Projeto", 105, "w"),
            ("modo", "Modo", 95, "center"),
            ("itens", "Itens", 62, "center"),
            ("duracao", "Tempo", 58, "center"),
            ("status", "Status", 120, "center"),
            ("detalhes", "Detalhes", 220, "w"),
        )
        for cid, titulo, larg, anc in defs:
            self.tv.heading(cid, text=titulo)
            self.tv.column(cid, width=larg, anchor=anc, minwidth=48)

        self.tv.tag_configure("ok", foreground=CORES["ok_fg"])
        self.tv.tag_configure("aviso", foreground=CORES["warn_fg"])
        self.tv.tag_configure("erro", foreground=CORES["err_fg"])

        sy = ttk.Scrollbar(box_tv, orient="vertical", command=self.tv.yview, style="Apont.Vertical.TScrollbar")
        sx = ttk.Scrollbar(corpo, orient="horizontal", command=self.tv.xview, style="Apont.Horizontal.TScrollbar")
        self.tv.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        self.tv.pack(side="left", fill="both", expand=True)
        sy.pack(side="right", fill="y")
        sx.pack(fill="x", pady=(2, 6))

        rodape = ttk.Frame(corpo, style="Apont.TFrame")
        rodape.pack(fill="x")
        ttk.Label(rodape, textvariable=self.var_resumo, style="Apont.TLabel").pack(side="left")
        ttk.Button(rodape, text="Fechar", style="Apont.TButton", command=self.destroy).pack(side="right")

    def _carregar(self):
        self._dados = carregar_historico_execucoes(limite=500)
        self._filtrar()

    def _filtrar(self):
        termo = remover_acentos(self.var_busca.get().strip()).lower()
        for item in self.tv.get_children():
            self.tv.delete(item)

        exibidos = 0
        for r in self._dados:
            texto_busca = remover_acentos(
                " ".join(
                    str(r.get(k, ""))
                    for k in ("data_inicio", "usuario_nome", "usuario_cargo", "planilha", "aba", "projeto", "equipe", "modo", "status", "detalhes")
                )
            ).lower()
            if termo and termo not in texto_busca:
                continue

            status = str(r.get("status", ""))
            st_low = status.lower()
            if "conclu" in st_low:
                tag = ("ok",)
            elif "erro" in st_low or "emerg" in st_low:
                tag = ("erro",)
            else:
                tag = ("aviso",)

            concl = r.get("itens_concluidos", "0")
            prev = r.get("total_previsto", "0")
            dur = r.get("duracao_seg", "0")

            self.tv.insert(
                "",
                "end",
                values=(
                    r.get("data_inicio", ""),
                    r.get("usuario_nome", ""),
                    r.get("usuario_cargo", ""),
                    r.get("planilha", ""),
                    r.get("aba", ""),
                    r.get("projeto", "") or "(padrão)",
                    r.get("modo", ""),
                    f"{concl}/{prev}",
                    f"{dur}s",
                    status,
                    r.get("detalhes", ""),
                ),
                tags=tag,
            )
            exibidos += 1

        caminho = obter_caminho_historico_csv()
        self.var_resumo.set(f"{exibidos} registro(s) exibido(s)  •  Arquivo: {caminho}")

    def _abrir_csv(self):
        caminho = obter_caminho_historico_csv()
        if not os.path.isfile(caminho):
            messagebox.showinfo(
                "Sem histórico",
                "Ainda não existe arquivo de histórico gravado.\nExecute ao menos um lançamento para gerar o CSV.",
                parent=self,
            )
            return
        try:
            abrir_no_sistema(caminho)
        except Exception as erro:
            messagebox.showerror("Erro ao abrir CSV", f"Não foi possível abrir o arquivo:\n{erro}", parent=self)

    def _abrir_pasta(self):
        pasta = obter_pasta_historico()
        try:
            os.makedirs(pasta, exist_ok=True)
            abrir_no_sistema(pasta)
        except Exception as erro:
            messagebox.showerror("Erro ao abrir pasta", f"Não foi possível abrir a pasta:\n{erro}", parent=self)


# =============================================================================
# INTERFACE GRÁFICA INTEGRADA À CENTRAL (PALETA AZUL-ESCURO IGUAL À CENTRAL)
# =============================================================================
class AppAutomacaoPDC:
    def __init__(self, root, voltar_menu_callback=None):
        self.root = root
        self.voltar_menu_callback = voltar_menu_callback
        self._standalone = isinstance(root, tk.Tk)
        self._fechado = False
        self._usuario_info = obter_usuario_central_atual()

        self.root.title("Automação PDC -> Apontamento da Qualidade")
        self.root.configure(bg=CORES["bg_main"])

        if self._standalone:
            larg_tela = self.root.winfo_screenwidth()
            alt_tela = self.root.winfo_screenheight()
            larg = min(1320, max(1040, larg_tela - 40))
            alt = min(860, max(680, alt_tela - 70))
            pos_x = max(0, (larg_tela - larg) // 2)
            pos_y = max(0, (alt_tela - alt) // 2 - 15)
            self.root.geometry(f"{larg}x{alt}+{pos_x}+{pos_y}")
            self.root.minsize(1000, 650)

        self._configurar_tema_escuro()
        if self._standalone:
            aplicar_barra_titulo_escura_windows(self.root)

        self.registros = []
        self.caminho_atual = None
        self.abas_disponiveis = []
        self.romaneios_salvos = {}
        self.indices_selecionados = []
        self.projeto_confirmado_nesta_aba = False

        self.pos_novo = None
        self.pos_salvar = None
        self.pos_data = None

        self.usuario_header_var = tk.StringVar(self.root, value=self._texto_badge_usuario(self._usuario_info))
        self.caminho_arquivo = tk.StringVar(self.root, value="Nenhum arquivo selecionado")
        self.aba_selecionada = tk.StringVar(self.root, value="")
        self.info_arquivo = tk.StringVar(self.root, value="Selecione uma planilha PDC (.xlsx) para começar.")

        self.usar_hora_pc = tk.BooleanVar(self.root, value=True)
        self.hora_padrao = tk.StringVar(self.root, value=datetime.now().strftime("%H:%M:%S"))

        self.modo_operacao = tk.StringVar(self.root, value="semiautomatico")
        self.desc_modo = tk.StringVar(self.root, value="")
        self.salvar_no_semiauto = tk.BooleanVar(self.root, value=False)
        self.pausar_romaneio_vazio = tk.BooleanVar(self.root, value=True)
        self.verificar_janela_automatico = tk.BooleanVar(self.root, value=True)
        self.iniciar_ao_clicar_data = tk.BooleanVar(self.root, value=True)
        self.clicar_data_proximos = tk.BooleanVar(self.root, value=True)
        self.status_execucao = tk.StringVar(
            self.root, value="Pronto — selecione a planilha PDC e confira o Projeto."
        )

        self.item_romaneio_label = tk.StringVar(self.root, value="Selecione 1 ou mais itens:")
        self.valor_romaneio_edit = tk.StringVar(self.root, value="")
        self.romaneio_sequencial = tk.BooleanVar(self.root, value=False)

        self.produto_fixo = tk.StringVar(self.root, value="")
        self.lembrar_projeto = tk.BooleanVar(self.root, value=True)
        self.aviso_projeto_var = tk.StringVar(
            self.root,
            value="⚠ ATENÇÃO: Projeto em branco! Informe o código/nome ou confirme antes de iniciar.",
        )
        self.produto_fixo.trace_add("write", self._ao_editar_projeto)

        self.equipe_fixa = tk.StringVar(self.root, value="")
        self.espera_inicial = tk.IntVar(self.root, value=5)
        self.espera_pos_f2 = tk.DoubleVar(self.root, value=1.0)
        self.enters_primeiro_auto = tk.IntVar(self.root, value=ENTERS_PRIMEIRO_AUTO)
        self.enters_pos_f2_auto = tk.IntVar(self.root, value=ENTERS_POS_F2_AUTO)
        self.tempo_salvamento = tk.DoubleVar(self.root, value=4.5)
        self.pausa_acoes = tk.DoubleVar(self.root, value=0.18)
        self.linha_inicial = tk.IntVar(self.root, value=1)
        self.modo_lista = tk.StringVar(self.root, value="buscar na lista")
        self.usar_hifen_placa = tk.BooleanVar(self.root, value=True)
        self.pausar_placa_ausente = tk.BooleanVar(self.root, value=True)
        self.aviso_ao_salvar = tk.BooleanVar(self.root, value=False)

        self.status_posicoes = tk.StringVar(self.root, value="Novo: F2  |  Salvar: F3  |  Data: clique ao iniciar")

        self.temp_chegada = tk.StringVar(self.root, value="160")
        self.temp_aplicacao = tk.StringVar(self.root, value="159")
        self.temp_rolagem = tk.StringVar(self.root, value="158")

        self.parar_evento = threading.Event()
        self.rodando = False

        self.container = tk.Frame(self.root, bg=CORES["bg_main"])
        self.container.pack(fill="both", expand=True)
        self.container.bind("<Destroy>", self._ao_destruir_container)

        self._montar_interface()
        self._ao_mudar_hora_pc(recarregar=False)
        self._ao_mudar_modo()
        self._ao_editar_projeto()

        self.root.protocol("WM_DELETE_WINDOW", self._ao_fechar)

        if self._standalone:
            self.root.lift()
            self.root.after(150, self.root.focus_force)

    def _janela_pai(self):
        return _resolver_janela_pai(self.root)

    @staticmethod
    def _texto_badge_usuario(info):
        if info.get("logado"):
            cargo_txt = "ADM" if str(info.get("cargo", "")).lower() == "adm" else "Usuário"
            return f"   •   👤 {info['nome_completo']} ({cargo_txt})"
        return "   •   👤 Visitante (sem login na Central)"

    def _atualizar_usuario_ativo(self):
        self._usuario_info = obter_usuario_central_atual()
        self._ui_after(lambda: self.usuario_header_var.set(self._texto_badge_usuario(self._usuario_info)))
        return self._usuario_info

    def abrir_historico(self):
        DialogHistoricoExecucoes(self.container)

    def _ui_after(self, callback):
        """Agenda atualização na thread da UI de forma segura caso a aba seja fechada."""
        if self._fechado:
            return
        try:
            if self.root.winfo_exists():
                self.root.after(0, self._executar_se_vivo, callback)
        except Exception:
            pass

    def _executar_se_vivo(self, callback):
        if self._fechado:
            return
        try:
            if self.root.winfo_exists() and self.container.winfo_exists():
                callback()
        except Exception:
            pass

    def _ao_destruir_container(self, event):
        if event.widget is self.container:
            self._fechado = True
            self.parar_evento.set()

    def _ao_fechar(self):
        self._fechado = True
        self.parar_evento.set()
        if self._standalone:
            try:
                self.root.destroy()
            except Exception:
                pass

    def _criar_spinbox(self, parent, **kwargs):
        if SpinboxWidget is getattr(ttk, "Spinbox", None):
            return SpinboxWidget(parent, style="Apont.TSpinbox", **kwargs)
        return SpinboxWidget(
            parent,
            bg=CORES["bg_input"],
            fg=CORES["fg_text"],
            insertbackground=CORES["fg_text"],
            buttonbackground=CORES["bg_subtle"],
            relief="solid",
            bd=1,
            **kwargs,
        )

    def _configurar_tema_escuro(self):
        style = ttk.Style(self.root)
        try:
            if style.theme_use() != "clam" and "clam" in style.theme_names():
                style.theme_use("clam")
        except Exception:
            pass

        if self._standalone:
            self.root.option_add("*TCombobox*Listbox.background", CORES["bg_log"])
            self.root.option_add("*TCombobox*Listbox.foreground", CORES["fg_text"])
            self.root.option_add("*TCombobox*Listbox.selectBackground", CORES["accent"])
            self.root.option_add("*TCombobox*Listbox.selectForeground", "#FFFFFF")

        # Estilos prefixados com 'Apont.' para não interferir na Central nem em outras abas
        style.configure("Apont.TFrame", background=CORES["bg_main"])
        style.configure("Apont.Card.TFrame", background=CORES["bg_card"])
        style.configure("Apont.Header.TFrame", background=CORES["bg_card_alt"])

        style.configure("Apont.TLabel", background=CORES["bg_main"], foreground=CORES["fg_text"], font=("Segoe UI", 9))
        style.configure("Apont.Card.TLabel", background=CORES["bg_card"], foreground=CORES["fg_text"], font=("Segoe UI", 9))
        style.configure("Apont.Muted.TLabel", background=CORES["bg_card"], foreground=CORES["fg_muted"], font=("Segoe UI", 8))
        style.configure(
            "Apont.HeaderTitle.TLabel",
            background=CORES["bg_card_alt"],
            foreground=CORES["fg_text"],
            font=("Segoe UI", 12, "bold"),
        )
        style.configure(
            "Apont.HeaderMuted.TLabel",
            background=CORES["bg_card_alt"],
            foreground=CORES["info_fg"],
            font=("Segoe UI", 8, "bold"),
        )

        style.configure(
            "Apont.TLabelframe",
            background=CORES["bg_card"],
            bordercolor=CORES["border_strong"],
            lightcolor=CORES["border_strong"],
            darkcolor=CORES["border_strong"],
            relief="solid",
            borderwidth=1,
        )
        style.configure(
            "Apont.TLabelframe.Label",
            background=CORES["bg_card"],
            foreground="#93C5FD",
            font=("Segoe UI", 9, "bold"),
        )

        style.configure("Apont.TNotebook", background=CORES["bg_main"], borderwidth=0)
        style.configure(
            "Apont.TNotebook.Tab",
            background=CORES["bg_card_alt"],
            foreground=CORES["fg_muted"],
            padding=(12, 6),
            font=("Segoe UI", 9, "bold"),
            borderwidth=0,
        )
        style.map(
            "Apont.TNotebook.Tab",
            background=[("selected", CORES["bg_card"]), ("active", CORES["bg_subtle"])],
            foreground=[("selected", "#60A5FA"), ("active", CORES["fg_text"])],
        )

        style.configure(
            "Apont.TEntry",
            fieldbackground=CORES["bg_log"],
            foreground=CORES["fg_text"],
            insertcolor=CORES["fg_text"],
            bordercolor=CORES["border_strong"],
            lightcolor=CORES["border_strong"],
            darkcolor=CORES["border_strong"],
            padding=4,
            font=("Segoe UI", 9),
        )
        style.map(
            "Apont.TEntry",
            fieldbackground=[("readonly", CORES["bg_input_disabled"]), ("disabled", CORES["bg_input_disabled"])],
            foreground=[("disabled", CORES["fg_muted"])],
        )

        style.configure(
            "Apont.TCombobox",
            fieldbackground=CORES["bg_log"],
            background=CORES["bg_subtle"],
            foreground=CORES["fg_text"],
            arrowcolor=CORES["fg_secondary"],
            bordercolor=CORES["border_strong"],
            padding=4,
            font=("Segoe UI", 9),
        )
        style.map(
            "Apont.TCombobox",
            fieldbackground=[("readonly", CORES["bg_log"]), ("disabled", CORES["bg_input_disabled"])],
            foreground=[("readonly", CORES["fg_text"]), ("disabled", CORES["fg_muted"])],
            background=[("active", CORES["bg_subtle_hover"])],
            selectbackground=[("readonly", CORES["bg_log"])],
            selectforeground=[("readonly", CORES["fg_text"])],
        )

        style.configure(
            "Apont.TSpinbox",
            fieldbackground=CORES["bg_log"],
            background=CORES["bg_subtle"],
            foreground=CORES["fg_text"],
            arrowcolor=CORES["fg_secondary"],
            bordercolor=CORES["border_strong"],
            padding=3,
            font=("Segoe UI", 9),
        )
        style.map(
            "Apont.TSpinbox",
            fieldbackground=[("disabled", CORES["bg_input_disabled"])],
            foreground=[("disabled", CORES["fg_muted"])],
        )

        for cls in ("Apont.TCheckbutton", "Apont.TRadiobutton"):
            style.configure(
                cls,
                background=CORES["bg_card"],
                foreground=CORES["fg_text"],
                indicatorcolor=CORES["bg_log"],
                indicatorrelief="flat",
                font=("Segoe UI", 9),
            )
            style.map(
                cls,
                background=[("active", CORES["bg_card"])],
                foreground=[("disabled", CORES["fg_muted"])],
                indicatorcolor=[("selected", CORES["accent"]), ("active", CORES["accent_hover"])],
            )

        style.configure(
            "Apont.TButton",
            background=CORES["bg_subtle"],
            foreground=CORES["fg_text"],
            bordercolor=CORES["border_strong"],
            padding=(10, 5),
            font=("Segoe UI", 9),
        )
        style.map(
            "Apont.TButton",
            background=[("active", CORES["bg_subtle_hover"]), ("disabled", CORES["bg_input_disabled"])],
            foreground=[("disabled", CORES["fg_muted"])],
        )

        style.configure(
            "Apont.Primary.TButton",
            background=CORES["accent"],
            foreground="#FFFFFF",
            bordercolor=CORES["accent"],
            padding=(12, 6),
            font=("Segoe UI", 9, "bold"),
        )
        style.map(
            "Apont.Primary.TButton",
            background=[("active", CORES["accent_hover"]), ("disabled", CORES["bg_input_disabled"])],
            foreground=[("disabled", CORES["fg_muted"])],
        )

        style.configure(
            "Apont.Start.TButton",
            background=CORES["success"],
            foreground="#FFFFFF",
            bordercolor=CORES["success"],
            padding=(16, 7),
            font=("Segoe UI", 10, "bold"),
        )
        style.map(
            "Apont.Start.TButton",
            background=[("active", CORES["success_hover"]), ("disabled", CORES["bg_input_disabled"])],
            foreground=[("disabled", CORES["fg_muted"])],
        )

        style.configure(
            "Apont.Stop.TButton",
            background=CORES["danger"],
            foreground="#FFFFFF",
            bordercolor=CORES["danger"],
            padding=(14, 7),
            font=("Segoe UI", 10, "bold"),
        )
        style.map(
            "Apont.Stop.TButton",
            background=[("active", CORES["danger_hover"]), ("disabled", CORES["bg_input_disabled"])],
            foreground=[("disabled", CORES["fg_muted"])],
        )

        style.configure(
            "Apont.Treeview",
            background=CORES["bg_log"],
            fieldbackground=CORES["bg_log"],
            foreground=CORES["fg_text"],
            bordercolor=CORES["border_strong"],
            rowheight=24,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Apont.Treeview.Heading",
            background=CORES["bg_subtle"],
            foreground=CORES["fg_secondary"],
            bordercolor=CORES["border_strong"],
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padding=(4, 5),
        )
        style.map(
            "Apont.Treeview",
            background=[("selected", "#1E3A8A")],
            foreground=[("selected", "#FFFFFF")],
        )
        style.map("Apont.Treeview.Heading", background=[("active", CORES["bg_subtle_hover"])])

        style.configure(
            "Apont.Vertical.TScrollbar",
            background="#3B4457",
            troughcolor=CORES["bg_main"],
            bordercolor=CORES["bg_main"],
            arrowcolor="#94A3B8",
            lightcolor="#3B4457",
            darkcolor="#3B4457",
        )
        style.configure(
            "Apont.Horizontal.TScrollbar",
            background="#3B4457",
            troughcolor=CORES["bg_main"],
            bordercolor=CORES["bg_main"],
            arrowcolor="#94A3B8",
            lightcolor="#3B4457",
            darkcolor="#3B4457",
        )
        style.configure(
            "Apont.Horizontal.TProgressbar",
            background="#3B82F6",
            troughcolor=CORES["bg_subtle"],
            bordercolor=CORES["border_strong"],
            thickness=10,
        )
        style.configure("Apont.TPanedwindow", background=CORES["bg_main"])

    def _montar_interface(self):
        # =====================================================================
        # BARRA SUPERIOR: VOLTAR AO MENU + TÍTULO + STATUS + HISTÓRICO + INICIAR
        # =====================================================================
        header = ttk.Frame(self.container, style="Apont.Header.TFrame", padding=(14, 10))
        header.pack(fill="x")

        if callable(self.voltar_menu_callback):
            tk.Button(
                header,
                text="← Menu",
                bg=CORES["bg_subtle"],
                fg=CORES["fg_text"],
                activebackground=CORES["bg_subtle_hover"],
                activeforeground="#FFFFFF",
                font=("Segoe UI", 8, "bold"),
                relief="flat",
                bd=0,
                padx=10,
                pady=6,
                cursor="hand2",
                command=self.voltar_menu_callback,
            ).pack(side="left", padx=(0, 12))

        esq_header = ttk.Frame(header, style="Apont.Header.TFrame")
        esq_header.pack(side="left", fill="x", expand=True)

        titulo_linha = ttk.Frame(esq_header, style="Apont.Header.TFrame")
        titulo_linha.pack(anchor="w")

        ttk.Label(
            titulo_linha,
            text="Automação PDC  →  Apontamento da Qualidade",
            style="Apont.HeaderTitle.TLabel",
        ).pack(side="left")

        ttk.Label(
            titulo_linha,
            textvariable=self.usuario_header_var,
            style="Apont.HeaderMuted.TLabel",
        ).pack(side="left", pady=(3, 0))

        self.lbl_status = tk.Label(
            esq_header,
            textvariable=self.status_execucao,
            bg=CORES["bg_card_alt"],
            fg=CORES["ok_fg"],
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        )
        self.lbl_status.pack(anchor="w", pady=(2, 0))

        dir_header = ttk.Frame(header, style="Apont.Header.TFrame")
        dir_header.pack(side="right")

        ttk.Button(
            dir_header,
            text="📜  Histórico",
            style="Apont.TButton",
            command=self.abrir_historico,
        ).pack(side="left", padx=(0, 8))

        self.btn_iniciar = ttk.Button(
            dir_header,
            text="▶  Iniciar Preenchimento",
            style="Apont.Start.TButton",
            command=self.iniciar,
            state="disabled",
        )
        self.btn_iniciar.pack(side="left", padx=(0, 8))

        self.btn_parar = ttk.Button(
            dir_header,
            text="■  Parar",
            style="Apont.Stop.TButton",
            command=self.parar,
            state="disabled",
        )
        self.btn_parar.pack(side="left")

        tk.Frame(self.container, bg=CORES["border"], height=1).pack(fill="x")

        # =====================================================================
        # CORPO PRINCIPAL: COLUNA ESQUERDA (CONFIGS) + COLUNA DIREITA (LISTA + LOG)
        # =====================================================================
        corpo = ttk.Frame(self.container, style="Apont.TFrame", padding=(10, 8))
        corpo.pack(fill="both", expand=True)

        painel_esq = ttk.Frame(corpo, style="Apont.TFrame", width=385)
        painel_esq.pack(side="left", fill="y", padx=(0, 10))
        painel_esq.pack_propagate(False)

        self.notebook = ttk.Notebook(painel_esq, style="Apont.TNotebook")
        self.notebook.pack(fill="both", expand=True)

        aba_principal = ttk.Frame(self.notebook, style="Apont.Card.TFrame", padding=8)
        aba_avancado = ttk.Frame(self.notebook, style="Apont.Card.TFrame", padding=8)
        self.notebook.add(aba_principal, text="  1. Planilha & Projeto  ")
        self.notebook.add(aba_avancado, text="  2. Ajustes & Tempos  ")

        # ---------- ABA 1: PLANILHA, PROJETO (COM AVISO) E MODO ----------
        box_arq = ttk.LabelFrame(aba_principal, text="Planilha PDC e Aba", style="Apont.TLabelframe", padding=7)
        box_arq.pack(fill="x", pady=(0, 6))

        ttk.Button(
            box_arq,
            text="📂  Selecionar Planilha PDC (.xlsx)...",
            style="Apont.Primary.TButton",
            command=self.selecionar_arquivo,
        ).pack(fill="x")

        ttk.Entry(box_arq, textvariable=self.caminho_arquivo, state="readonly", style="Apont.TEntry").pack(
            fill="x", pady=(6, 4)
        )

        linha_aba = ttk.Frame(box_arq, style="Apont.Card.TFrame")
        linha_aba.pack(fill="x", pady=(2, 2))
        ttk.Label(linha_aba, text="Aba:", style="Apont.Card.TLabel").pack(side="left")
        self.combo_aba = ttk.Combobox(
            linha_aba, textvariable=self.aba_selecionada, state="disabled", style="Apont.TCombobox"
        )
        self.combo_aba.pack(side="left", fill="x", expand=True, padx=(6, 4))
        self.combo_aba.bind("<<ComboboxSelected>>", self._ao_trocar_aba)
        ttk.Button(linha_aba, text="↻", width=3, style="Apont.TButton", command=self._recarregar_aba_atual).pack(
            side="left"
        )

        ttk.Label(box_arq, textvariable=self.info_arquivo, style="Apont.Muted.TLabel", wraplength=335).pack(
            anchor="w", pady=(4, 0)
        )

        # BLOCO DE AVISO DO PROJETO / PRODUTO
        self.box_projeto = tk.Frame(
            aba_principal,
            bg=CORES["warn_bg"],
            highlightbackground=CORES["warn_border"],
            highlightcolor=CORES["warn_border"],
            highlightthickness=2,
            padx=9,
            pady=8,
        )
        self.box_projeto.pack(fill="x", pady=(0, 6))

        tk.Label(
            self.box_projeto,
            text="⚠  PROJETO / PRODUTO — NÃO ESQUEÇA DE MUDAR!",
            bg=CORES["warn_bg"],
            fg=CORES["warn_fg"],
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        ).pack(fill="x")

        self.entry_projeto = ttk.Entry(
            self.box_projeto, textvariable=self.produto_fixo, style="Apont.TEntry", font=("Segoe UI", 10, "bold")
        )
        self.entry_projeto.pack(fill="x", pady=(6, 4))

        self.lbl_aviso_projeto = tk.Label(
            self.box_projeto,
            textvariable=self.aviso_projeto_var,
            bg=CORES["warn_bg"],
            fg=CORES["warn_fg"],
            font=("Segoe UI", 8),
            justify="left",
            wraplength=335,
            anchor="w",
        )
        self.lbl_aviso_projeto.pack(fill="x")

        tk.Checkbutton(
            self.box_projeto,
            text="Sempre pedir confirmação do Projeto ao Iniciar",
            variable=self.lembrar_projeto,
            bg=CORES["warn_bg"],
            fg=CORES["fg_text"],
            selectcolor=CORES["bg_log"],
            activebackground=CORES["warn_bg"],
            activeforeground=CORES["fg_text"],
            font=("Segoe UI", 8),
            anchor="w",
        ).pack(fill="x", pady=(4, 0))

        # Equipe e Horário Padrão
        box_eq = ttk.LabelFrame(aba_principal, text="Equipe e Horário Padrão", style="Apont.TLabelframe", padding=7)
        box_eq.pack(fill="x", pady=(0, 6))

        linha_eq = ttk.Frame(box_eq, style="Apont.Card.TFrame")
        linha_eq.pack(fill="x", pady=(0, 5))
        ttk.Label(linha_eq, text="Equipe:", style="Apont.Card.TLabel").pack(side="left")
        ttk.Entry(linha_eq, textvariable=self.equipe_fixa, style="Apont.TEntry").pack(
            side="left", fill="x", expand=True, padx=(8, 0)
        )

        ttk.Checkbutton(
            box_eq,
            text="Horário padrão: Relógio do PC (ao vivo)",
            variable=self.usar_hora_pc,
            style="Apont.TCheckbutton",
            command=lambda: self._ao_mudar_hora_pc(recarregar=True),
        ).pack(anchor="w")

        linha_hr = ttk.Frame(box_eq, style="Apont.Card.TFrame")
        linha_hr.pack(fill="x", pady=(4, 0))
        ttk.Label(linha_hr, text="Hora fixa (se desmarcado):", style="Apont.Muted.TLabel").pack(side="left")
        self.entry_hora = ttk.Entry(linha_hr, textvariable=self.hora_padrao, width=10, style="Apont.TEntry")
        self.entry_hora.pack(side="left", padx=(6, 4))
        self.entry_hora.bind("<Return>", lambda _e: self._recarregar_aba_atual())

        # Modo de Operação
        box_modo = ttk.LabelFrame(aba_principal, text="Modo de Operação", style="Apont.TLabelframe", padding=7)
        box_modo.pack(fill="x", pady=(0, 4))

        ttk.Radiobutton(
            box_modo,
            text="Semiautomático (aperta F2 -> até 3 Enters -> você salva)",
            variable=self.modo_operacao,
            value="semiautomatico",
            style="Apont.TRadiobutton",
            command=self._ao_mudar_modo,
        ).pack(anchor="w", pady=(0, 2))

        ttk.Radiobutton(
            box_modo,
            text="Automático (clique na Data -> preenche e salva F3 em lote)",
            variable=self.modo_operacao,
            value="automatico",
            style="Apont.TRadiobutton",
            command=self._ao_mudar_modo,
        ).pack(anchor="w", pady=(0, 4))

        self.chk_iniciar_clique_data = ttk.Checkbutton(
            box_modo,
            text="Iniciar ao clicar no campo Data (sem contagem)",
            variable=self.iniciar_ao_clicar_data,
            style="Apont.TCheckbutton",
            command=self._ao_mudar_modo,
        )
        self.chk_iniciar_clique_data.pack(anchor="w", pady=(0, 1))

        self.chk_clicar_data_prox = ttk.Checkbutton(
            box_modo,
            text="Próximos itens: clicar no mesmo ponto da Data após F2",
            variable=self.clicar_data_proximos,
            style="Apont.TCheckbutton",
            command=self._ao_mudar_modo,
        )
        self.chk_clicar_data_prox.pack(anchor="w", pady=(0, 1))

        ttk.Checkbutton(
            box_modo,
            text="Pausar p/ digitar Romaneio se estiver vazio na lista",
            variable=self.pausar_romaneio_vazio,
            style="Apont.TCheckbutton",
            command=self._ao_mudar_modo,
        ).pack(anchor="w", pady=(0, 1))

        self.chk_salvar_semi = ttk.Checkbutton(
            box_modo,
            text="Salvar com F3 no Semiautomático (desm. = manual)",
            variable=self.salvar_no_semiauto,
            style="Apont.TCheckbutton",
            command=self._ao_mudar_modo,
        )
        self.chk_salvar_semi.pack(anchor="w", pady=(0, 1))

        self.chk_verificar_janela_auto = ttk.Checkbutton(
            box_modo,
            text="Aguardar clique na janela alvo se perder foco (Automático)",
            variable=self.verificar_janela_automatico,
            style="Apont.TCheckbutton",
            command=self._ao_mudar_modo,
        )
        self.chk_verificar_janela_auto.pack(anchor="w", pady=(0, 3))

        ttk.Label(box_modo, textvariable=self.desc_modo, style="Apont.Muted.TLabel", wraplength=335).pack(anchor="w")

        # ---------- ABA 2: AJUSTES, TEMPERATURAS, TEMPOS E CLIQUES ----------
        box_temp = ttk.LabelFrame(aba_avancado, text="Temperaturas Fixas (°C)", style="Apont.TLabelframe", padding=8)
        box_temp.pack(fill="x", pady=(0, 8))

        grid_t = ttk.Frame(box_temp, style="Apont.Card.TFrame")
        grid_t.pack(fill="x")
        for col_i, (rotulo, var) in enumerate([
            ("Chegada:", self.temp_chegada),
            ("Aplicação:", self.temp_aplicacao),
            ("Rolagem:", self.temp_rolagem),
        ]):
            ttk.Label(grid_t, text=rotulo, style="Apont.Card.TLabel").grid(row=0, column=col_i * 2, sticky="w", padx=(0, 4))
            ttk.Entry(grid_t, textvariable=var, width=6, style="Apont.TEntry").grid(
                row=0, column=col_i * 2 + 1, sticky="w", padx=(0, 10)
            )

        box_tempos = ttk.LabelFrame(aba_avancado, text="Tempos e Início", style="Apont.TLabelframe", padding=8)
        box_tempos.pack(fill="x", pady=(0, 8))

        g = ttk.Frame(box_tempos, style="Apont.Card.TFrame")
        g.pack(fill="x")

        ttk.Label(g, text="Começar no item nº:", style="Apont.Card.TLabel").grid(row=0, column=0, sticky="w", pady=3)
        self.spin_linha = self._criar_spinbox(g, from_=1, to=999, width=7, textvariable=self.linha_inicial)
        self.spin_linha.grid(row=0, column=1, sticky="e", pady=3)

        ttk.Label(g, text="Espera inicial no Automático (s):", style="Apont.Card.TLabel").grid(
            row=1, column=0, sticky="w", pady=3
        )
        self.spin_espera = self._criar_spinbox(g, from_=2, to=30, width=7, textvariable=self.espera_inicial)
        self.spin_espera.grid(row=1, column=1, sticky="e", pady=3)

        ttk.Label(g, text="Espera após F2 (s):", style="Apont.Card.TLabel").grid(row=2, column=0, sticky="w", pady=3)
        self.spin_f2 = self._criar_spinbox(
            g, from_=0.3, to=5.0, increment=0.1, width=7, textvariable=self.espera_pos_f2
        )
        self.spin_f2.grid(row=2, column=1, sticky="e", pady=3)

        ttk.Label(g, text="Tempo de salvamento F3 (s):", style="Apont.Card.TLabel").grid(
            row=3, column=0, sticky="w", pady=3
        )
        self._criar_spinbox(g, from_=1.0, to=15.0, increment=0.5, width=7, textvariable=self.tempo_salvamento).grid(
            row=3, column=1, sticky="e", pady=3
        )

        ttk.Label(g, text="Pausa entre teclas (s):", style="Apont.Card.TLabel").grid(
            row=4, column=0, sticky="w", pady=3
        )
        self._criar_spinbox(g, from_=0.05, to=2.0, increment=0.05, width=7, textvariable=self.pausa_acoes).grid(
            row=4, column=1, sticky="e", pady=3
        )

        ttk.Label(g, text="Enters Automático (1º / próx.):", style="Apont.Card.TLabel").grid(
            row=5, column=0, sticky="w", pady=3
        )
        box_ent_auto = ttk.Frame(g, style="Apont.Card.TFrame")
        box_ent_auto.grid(row=5, column=1, sticky="e", pady=3)
        self._criar_spinbox(box_ent_auto, from_=0, to=10, width=3, textvariable=self.enters_primeiro_auto).pack(
            side="left"
        )
        ttk.Label(box_ent_auto, text=" / ", style="Apont.Card.TLabel").pack(side="left")
        self._criar_spinbox(box_ent_auto, from_=0, to=10, width=3, textvariable=self.enters_pos_f2_auto).pack(
            side="left"
        )
        g.columnconfigure(0, weight=1)

        box_opts = ttk.LabelFrame(aba_avancado, text="Listas e Comportamento", style="Apont.TLabelframe", padding=8)
        box_opts.pack(fill="x", pady=(0, 8))

        linha_ml = ttk.Frame(box_opts, style="Apont.Card.TFrame")
        linha_ml.pack(fill="x", pady=(0, 6))
        ttk.Label(linha_ml, text="Menus suspensos:", style="Apont.Card.TLabel").pack(side="left")
        ttk.Combobox(
            linha_ml,
            textvariable=self.modo_lista,
            values=("buscar na lista", "digitar rápido", "colar"),
            state="readonly",
            width=16,
            style="Apont.TCombobox",
        ).pack(side="right")

        ttk.Checkbutton(
            box_opts,
            text="Pausar se caminhão não estiver pré-listado",
            variable=self.pausar_placa_ausente,
            style="Apont.TCheckbutton",
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            box_opts,
            text="Formatar placa com hífen (BWO-5H66)",
            variable=self.usar_hifen_placa,
            style="Apont.TCheckbutton",
            command=self._recarregar_aba_atual,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            box_opts,
            text="Apertar Enter após Salvar (F3) (para janela OK)",
            variable=self.aviso_ao_salvar,
            style="Apont.TCheckbutton",
        ).pack(anchor="w", pady=2)

        box_pos = ttk.LabelFrame(
            aba_avancado, text="Cliques Opcionais (se F2/F3 falharem)", style="Apont.TLabelframe", padding=8
        )
        box_pos.pack(fill="x")

        b_pos = ttk.Frame(box_pos, style="Apont.Card.TFrame")
        b_pos.pack(fill="x")
        ttk.Button(
            b_pos, text="Capturar 'Novo - F2'", style="Apont.TButton", command=lambda: self.capturar_posicao("novo")
        ).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(
            b_pos, text="Capturar 'Salvar - F3'", style="Apont.TButton", command=lambda: self.capturar_posicao("salvar")
        ).pack(side="left", fill="x", expand=True, padx=(4, 0))
        ttk.Button(
            box_pos,
            text="Capturar posição fixa do 'Campo Data'",
            style="Apont.TButton",
            command=lambda: self.capturar_posicao("data"),
        ).pack(fill="x", pady=(6, 0))
        ttk.Button(
            box_pos, text="Limpar capturas (voltar para F2 / F3)", style="Apont.TButton", command=self.limpar_posicoes
        ).pack(fill="x", pady=(6, 4))
        ttk.Label(box_pos, textvariable=self.status_posicoes, style="Apont.Muted.TLabel").pack(anchor="w")

        # =====================================================================
        # COLUNA DIREITA: ÁREA PRINCIPAL AMPLA (LISTA DE LANÇAMENTOS + LOG GRANDES)
        # =====================================================================
        painel_dir = ttk.Frame(corpo, style="Apont.TFrame")
        painel_dir.pack(side="left", fill="both", expand=True)

        self.paned = ttk.PanedWindow(painel_dir, orient="vertical", style="Apont.TPanedwindow")
        self.paned.pack(fill="both", expand=True)

        # --- PARTE SUPERIOR: LISTA DE LANÇAMENTOS BEM GRANDE ---
        frame_lista = ttk.LabelFrame(
            self.paned,
            text="  Lista de Lançamentos Extraídos  (Ctrl ou Shift + clique para selecionar vários Romaneios)",
            style="Apont.TLabelframe",
            padding=8,
        )

        topo_tree = ttk.Frame(frame_lista, style="Apont.Card.TFrame")
        topo_tree.pack(fill="both", expand=True)

        colunas_prev = (
            "Item", "Aba", "Data", "Produção", "Km Inicial", "Km Final",
            "Pista", "Faixa", "Placa", "Romaneio", "Largura", "Esp.(cm)", "Peso(t)"
        )
        self.tree = ttk.Treeview(
            topo_tree,
            columns=colunas_prev,
            show="headings",
            height=13,
            selectmode="extended",
            style="Apont.Treeview",
        )
        larguras = {
            "Item": 40, "Aba": 74, "Data": 144, "Produção": 78, "Km Inicial": 72, "Km Final": 72,
            "Pista": 86, "Faixa": 92, "Placa": 78, "Romaneio": 82, "Largura": 58, "Esp.(cm)": 60, "Peso(t)": 60
        }
        for col in colunas_prev:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=larguras[col], anchor="center", minwidth=36)

        self.tree.tag_configure("par", background=CORES["bg_log"])
        self.tree.tag_configure("impar", background=CORES["bg_zebra"])
        self.tree.tag_configure("com_romaneio", foreground=CORES["ok_fg"])

        scroll_y = ttk.Scrollbar(topo_tree, orient="vertical", command=self.tree.yview, style="Apont.Vertical.TScrollbar")
        scroll_x = ttk.Scrollbar(frame_lista, orient="horizontal", command=self.tree.xview, style="Apont.Horizontal.TScrollbar")
        self.tree.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll_y.pack(side="right", fill="y")
        scroll_x.pack(fill="x", pady=(2, 4))

        self.tree.bind("<<TreeviewSelect>>", self._ao_selecionar_item_tabela)
        self.tree.bind("<Double-1>", self._ao_duplo_clique_tabela)

        # Barra de edição rápida de Romaneios em lote
        barra_rom = ttk.Frame(frame_lista, style="Apont.Card.TFrame", padding=(0, 4, 0, 0))
        barra_rom.pack(fill="x")

        ttk.Label(
            barra_rom, textvariable=self.item_romaneio_label, style="Apont.Card.TLabel", font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=(0, 8))
        self.entry_romaneio = ttk.Entry(barra_rom, textvariable=self.valor_romaneio_edit, width=20, style="Apont.TEntry")
        self.entry_romaneio.pack(side="left", padx=(0, 6))
        self.entry_romaneio.bind("<Return>", lambda _e: self.salvar_romaneio_selecionados(avancar=True))

        ttk.Checkbutton(
            barra_rom, text="Seq. (+1)", variable=self.romaneio_sequencial, style="Apont.TCheckbutton"
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            barra_rom,
            text="Aplicar (Enter)",
            style="Apont.Primary.TButton",
            command=lambda: self.salvar_romaneio_selecionados(avancar=True),
        ).pack(side="left", padx=(0, 4))
        ttk.Button(barra_rom, text="Limpar Sel.", style="Apont.TButton", command=self.limpar_romaneio_selecionados).pack(
            side="left", padx=(0, 4)
        )
        ttk.Button(barra_rom, text="Sel. Todos", style="Apont.TButton", command=self.selecionar_todos_tabela).pack(
            side="left", padx=(0, 4)
        )
        ttk.Button(barra_rom, text="Limpar Todos", style="Apont.TButton", command=self.limpar_todos_romaneios).pack(
            side="right"
        )

        ttk.Label(
            frame_lista,
            text="Dica Romaneios: 1 valor igual p/ selecionados | marque 'Seq. (+1)' p/ 101, 102, 103... | ou separe por vírgula (ex.: 101, 105, 110).",
            style="Apont.Muted.TLabel",
        ).pack(anchor="w", pady=(3, 0))

        # --- PARTE INFERIOR: ÁREA DE LOG BEM GRANDE + PROGRESSO ---
        frame_log = ttk.LabelFrame(
            self.paned,
            text="  Log / Acompanhamento em Tempo Real  (Emergência: jogue o mouse no canto superior esquerdo)",
            style="Apont.TLabelframe",
            padding=8,
        )

        topo_log = ttk.Frame(frame_log, style="Apont.Card.TFrame")
        topo_log.pack(fill="x", pady=(0, 6))

        self.progresso = ttk.Progressbar(
            topo_log,
            orient="horizontal",
            mode="determinate",
            style="Apont.Horizontal.TProgressbar",
        )
        self.progresso.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.lbl_progresso_txt = ttk.Label(topo_log, text="0 / 0", style="Apont.Card.TLabel", font=("Segoe UI", 8, "bold"))
        self.lbl_progresso_txt.pack(side="left", padx=(0, 10))

        ttk.Button(topo_log, text="Limpar Log", style="Apont.TButton", command=self.limpar_log).pack(side="right")

        box_txt_log = ttk.Frame(frame_log, style="Apont.Card.TFrame")
        box_txt_log.pack(fill="both", expand=True)

        self.txt_log = tk.Text(
            box_txt_log,
            height=12,
            state="disabled",
            bg=CORES["bg_log"],
            fg=CORES["fg_text"],
            insertbackground=CORES["fg_text"],
            selectbackground=CORES["accent"],
            selectforeground="#FFFFFF",
            relief="flat",
            borderwidth=0,
            padx=8,
            pady=6,
            font=("Consolas", 10),
            wrap="word",
        )
        self.txt_log.tag_configure("hora", foreground="#7C879C")
        self.txt_log.tag_configure("info", foreground=CORES["fg_text"])
        self.txt_log.tag_configure("ok", foreground=CORES["ok_fg"])
        self.txt_log.tag_configure("aviso", foreground=CORES["warn_fg"])
        self.txt_log.tag_configure("erro", foreground=CORES["err_fg"])
        self.txt_log.tag_configure("destaque", foreground=CORES["info_fg"], font=("Consolas", 10, "bold"))

        scroll_log = ttk.Scrollbar(
            box_txt_log, orient="vertical", command=self.txt_log.yview, style="Apont.Vertical.TScrollbar"
        )
        self.txt_log.configure(yscrollcommand=scroll_log.set)
        self.txt_log.pack(side="left", fill="both", expand=True)
        scroll_log.pack(side="right", fill="y")

        self.paned.add(frame_lista, weight=3)
        self.paned.add(frame_log, weight=2)

    # =========================================================================
    # CONTROLES VISUAIS, AVISO DE PROJETO E LOG COLORIDO
    # =========================================================================
    def _ao_editar_projeto(self, *_args):
        valor = self.produto_fixo.get().strip()
        self.projeto_confirmado_nesta_aba = False
        if not hasattr(self, "box_projeto"):
            return
        if valor:
            self.box_projeto.configure(highlightbackground=CORES["ok_fg"], highlightcolor=CORES["ok_fg"])
            self.aviso_projeto_var.set(
                f"✓ Projeto definido: '{valor}' — confira sempre ao trocar de obra ou aba!"
            )
            self.lbl_aviso_projeto.configure(fg=CORES["ok_fg"])
        else:
            self.box_projeto.configure(highlightbackground=CORES["warn_border"], highlightcolor=CORES["warn_border"])
            self.aviso_projeto_var.set(
                "⚠ ATENÇÃO: Projeto em branco! Informe o código/nome ou confira se o sistema já está no projeto certo."
            )
            self.lbl_aviso_projeto.configure(fg=CORES["warn_fg"])

    def _definir_status(self, texto, cor=None):
        cor_final = cor or CORES["ok_fg"]

        def _upd():
            self.status_execucao.set(texto)
            self.lbl_status.configure(fg=cor_final)

        self._ui_after(_upd)

    def _atualizar_progresso(self, atual, total):
        def _upd():
            self.progresso.configure(maximum=max(1, total), value=atual)
            self.lbl_progresso_txt.configure(text=f"{atual} / {total}")

        self._ui_after(_upd)

    def limpar_log(self):
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0", "end")
        self.txt_log.configure(state="disabled")

    def log(self, mensagem, tag=None):
        hora = datetime.now().strftime("%H:%M:%S")
        if tag is None:
            low = mensagem.lower()
            if "erro" in low or "emergência" in low or "interrompido" in low:
                tag = "erro"
            elif "aviso" in low or "pausa" in low or "aguardando" in low or "atenção" in low:
                tag = "aviso"
            elif "concluído" in low or "selecionado" in low or "definido" in low or "salvo" in low:
                tag = "ok"
            elif mensagem.startswith("Item ") or mensagem.startswith("MODO "):
                tag = "destaque"
            else:
                tag = "info"

        def _escrever():
            self.txt_log.configure(state="normal")
            self.txt_log.insert("end", f"[{hora}] ", "hora")
            self.txt_log.insert("end", f"{mensagem}\n", tag)
            self.txt_log.see("end")
            self.txt_log.configure(state="disabled")

        self._ui_after(_escrever)

    def _ao_mudar_hora_pc(self, recarregar=True):
        if self.usar_hora_pc.get():
            self.entry_hora.configure(state="disabled")
        else:
            self.entry_hora.configure(state="normal")
            if not self.hora_padrao.get().strip():
                self.hora_padrao.set(datetime.now().strftime("%H:%M:%S"))
        if recarregar and self.caminho_atual and not self.rodando:
            self._recarregar_aba_atual()

    def _ao_mudar_modo(self):
        eh_semi = self.modo_operacao.get() == "semiautomatico"
        vazio_acao = "pausa manual" if self.pausar_romaneio_vazio.get() else "pula (6 Enters)"
        try:
            tempo_s = float(self.tempo_salvamento.get())
        except Exception:
            tempo_s = 4.5

        self.spin_f2.configure(state="normal")

        if eh_semi:
            self.chk_salvar_semi.configure(state="normal")
            self.chk_verificar_janela_auto.configure(state="disabled")
            self.chk_iniciar_clique_data.configure(state="disabled")
            self.chk_clicar_data_prox.configure(state="disabled")
            self.spin_espera.configure(state="disabled")
            acao_final = f"salva F3 ({tempo_s:.1f}s)" if self.salvar_no_semiauto.get() else "salvamento manual"
            self.desc_modo.set(
                f"Ao apertar F2 no programa: até 3 Enters até Data → preenche | Romaneio vazio: {vazio_acao} | {acao_final}."
            )
            self.btn_iniciar.configure(text="▶  Iniciar Semiautomático")
        else:
            self.chk_salvar_semi.configure(state="disabled")
            self.chk_verificar_janela_auto.configure(state="normal")
            self.chk_iniciar_clique_data.configure(state="normal")
            self.chk_clicar_data_prox.configure(state="normal")
            try:
                qtd_ent_1 = int(self.enters_primeiro_auto.get())
            except Exception:
                qtd_ent_1 = ENTERS_PRIMEIRO_AUTO
            try:
                qtd_ent = int(self.enters_pos_f2_auto.get())
            except Exception:
                qtd_ent = ENTERS_POS_F2_AUTO

            if self.iniciar_ao_clicar_data.get():
                self.spin_espera.configure(state="disabled")
                prox_txt = "clica no mesmo ponto da Data" if self.clicar_data_proximos.get() else f"{qtd_ent} Enters"
                ent1_txt = f"→ {qtd_ent_1} Enter " if qtd_ent_1 > 0 else ""
                self.desc_modo.set(
                    f"1º item: clique na Data {ent1_txt}→ inicia | Próximos: F2 → {prox_txt} | Romaneio: {vazio_acao} | F3 ({tempo_s:.1f}s)."
                )
            else:
                self.spin_espera.configure(state="normal")
                prox_txt = "clica na Data salva" if (self.clicar_data_proximos.get() and self.pos_data) else f"{qtd_ent} Enters"
                self.desc_modo.set(
                    f"Automático: 1º item F2 → {qtd_ent_1} Enter | Próximos: F2 → {prox_txt} | Romaneio: {vazio_acao} | F3 ({tempo_s:.1f}s)."
                )
            self.btn_iniciar.configure(text="▶  Iniciar Automático")

        if self.registros:
            self._atualizar_tabela(manter_selecao=True)

    # =========================================================================
    # SELEÇÃO MÚLTIPLA E EDIÇÃO DE ROMANEIOS
    # =========================================================================
    def _chave_romaneio(self, reg, idx_fallback):
        return (reg.get("Aba", ""), reg.get("_idx_aba", idx_fallback))

    def selecionar_todos_tabela(self):
        if self.rodando:
            return
        filhos = self.tree.get_children()
        if filhos:
            self.tree.selection_set(filhos)
            self._ao_selecionar_item_tabela()
            self.entry_romaneio.focus_set()

    def _ao_selecionar_item_tabela(self, _event=None):
        selecao = self.tree.selection()
        if not selecao or not self.registros:
            self.indices_selecionados = []
            self.item_romaneio_label.set("Selecione 1 ou mais itens:")
            return

        indices = sorted(self.tree.index(item_id) for item_id in selecao)
        indices = [i for i in indices if 0 <= i < len(self.registros)]
        self.indices_selecionados = indices

        if len(indices) == 1:
            idx = indices[0]
            reg = self.registros[idx]
            self.item_romaneio_label.set(f"Item #{idx + 1} ({reg['Placa'] or '-'}):")
            self.valor_romaneio_edit.set(reg.get("Romaneio", ""))
        else:
            numeros = ", ".join(f"#{i + 1}" for i in indices[:3])
            if len(indices) > 3:
                numeros += f"... (+{len(indices) - 3})"
            self.item_romaneio_label.set(f"{len(indices)} selecionados ({numeros}):")
            valores = {self.registros[i].get("Romaneio", "") for i in indices}
            self.valor_romaneio_edit.set(next(iter(valores)) if len(valores) == 1 else "")

    def _ao_duplo_clique_tabela(self, _event=None):
        self._ao_selecionar_item_tabela()
        self.entry_romaneio.focus_set()
        self.entry_romaneio.select_range(0, "end")

    def salvar_romaneio_selecionados(self, avancar=False):
        if self.rodando:
            messagebox.showinfo(
                "Em execução", "Pare a automação antes de alterar os Romaneios.", parent=self._janela_pai()
            )
            return
        if not self.indices_selecionados:
            messagebox.showwarning(
                "Selecione lançamentos",
                "Selecione 1 ou mais lançamentos na tabela acima.",
                parent=self._janela_pai(),
            )
            return

        entrada = self.valor_romaneio_edit.get().strip()
        indices = list(self.indices_selecionados)

        if ("," in entrada or ";" in entrada) and len(indices) > 1:
            lista_vals = [v.strip() for v in re.split(r"[,;]+", entrada)]
            aplicados = 0
            for pos, idx in enumerate(indices):
                if pos >= len(lista_vals):
                    break
                val = lista_vals[pos]
                reg = self.registros[idx]
                reg["Romaneio"] = val
                self.romaneios_salvos[self._chave_romaneio(reg, idx)] = val
                self._atualizar_linha_tabela(idx)
                aplicados += 1
            self.log(f"Romaneios individuais aplicados em {aplicados} lançamento(s) selecionado(s).", "ok")
            return

        if self.romaneio_sequencial.get() and len(indices) > 1 and entrada:
            if not re.search(r"\d+$", entrada):
                messagebox.showwarning(
                    "Formato inválido para Sequencial",
                    "Para usar 'Seq. (+1)', o Romaneio precisa terminar com números (ex.: 101 ou R001).",
                    parent=self._janela_pai(),
                )
                return
            for passo, idx in enumerate(indices):
                val = incrementar_romaneio(entrada, passo)
                reg = self.registros[idx]
                reg["Romaneio"] = val
                self.romaneios_salvos[self._chave_romaneio(reg, idx)] = val
                self._atualizar_linha_tabela(idx)
            ultimo_val = incrementar_romaneio(entrada, len(indices) - 1)
            self.log(f"Romaneios sequenciais '{entrada}' até '{ultimo_val}' aplicados em {len(indices)} itens.", "ok")
            return

        for idx in indices:
            reg = self.registros[idx]
            reg["Romaneio"] = entrada
            self.romaneios_salvos[self._chave_romaneio(reg, idx)] = entrada
            self._atualizar_linha_tabela(idx)

        if len(indices) == 1:
            idx = indices[0]
            if entrada:
                self.log(f"Romaneio do Item #{idx + 1} definido como '{entrada}'.", "ok")
            else:
                self.log(f"Romaneio do Item #{idx + 1} limpo.", "info")

            if avancar and idx + 1 < len(self.registros):
                prox = idx + 1
                filhos = self.tree.get_children()
                if prox < len(filhos):
                    self.tree.selection_set(filhos[prox])
                    self.tree.see(filhos[prox])
                    self._ao_selecionar_item_tabela()
                    self.entry_romaneio.focus_set()
                    self.entry_romaneio.select_range(0, "end")
        else:
            if entrada:
                self.log(f"Romaneio '{entrada}' aplicado em {len(indices)} lançamentos selecionados.", "ok")
            else:
                self.log(f"Romaneio limpo em {len(indices)} lançamentos selecionados.", "info")

    def limpar_romaneio_selecionados(self):
        if not self.indices_selecionados or self.rodando:
            return
        self.valor_romaneio_edit.set("")
        self.salvar_romaneio_selecionados(avancar=False)

    def limpar_todos_romaneios(self):
        if not self.registros or self.rodando:
            return
        for idx, r in enumerate(self.registros):
            r["Romaneio"] = ""
            self.romaneios_salvos[self._chave_romaneio(r, idx)] = ""
        self.valor_romaneio_edit.set("")
        self._atualizar_tabela(manter_selecao=True)
        self.log("Todos os Romaneios desta visualização foram limpos.", "info")

    def _texto_coluna_romaneio(self, valor):
        if valor:
            return valor
        return "(manual)" if self.pausar_romaneio_vazio.get() else "(pular)"

    def _tags_linha(self, idx, reg):
        base = "par" if idx % 2 == 0 else "impar"
        if reg.get("Romaneio", "").strip():
            return (base, "com_romaneio")
        return (base,)

    def _atualizar_linha_tabela(self, idx):
        filhos = self.tree.get_children()
        if 0 <= idx < len(filhos):
            r = self.registros[idx]
            self.tree.item(
                filhos[idx],
                values=(
                    idx + 1,
                    r.get("Aba", ""),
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
                tags=self._tags_linha(idx, r),
            )

    def _destacar_item_tabela(self, indice):
        def _sel():
            filhos = self.tree.get_children()
            if 0 <= indice < len(filhos):
                item_id = filhos[indice]
                self.tree.selection_set(item_id)
                self.tree.see(item_id)

        self._ui_after(_sel)

    # =========================================================================
    # CAPTURA DE CLIQUES E ARQUIVO EXCEL
    # =========================================================================
    def _atualizar_status_posicoes(self):
        p_novo = f"{self.pos_novo}" if self.pos_novo else "F2"
        p_salvar = f"{self.pos_salvar}" if self.pos_salvar else "F3"
        p_data = f"{self.pos_data}" if self.pos_data else "clique ao iniciar"
        self.status_posicoes.set(f"Novo: {p_novo}  |  Salvar: {p_salvar}  |  Data: {p_data}")

    def capturar_posicao(self, alvo):
        if self.rodando:
            return
        nomes = {
            "novo": "botão 'Novo - F2'",
            "salvar": "botão 'Salvar - F3'",
            "data": "campo 'Data'",
        }
        self.log(f"Posicione o mouse sobre o {nomes[alvo]} em 3 segundos...", "aviso")

        def _contar():
            for seg in (3, 2, 1):
                if self._fechado:
                    return
                self.log(f"   Capturando em {seg}...", "aviso")
                time.sleep(1)
            if self._fechado:
                return
            pos = pyautogui.position()
            coord = (int(pos.x), int(pos.y))
            if alvo == "novo":
                self.pos_novo = coord
            elif alvo == "salvar":
                self.pos_salvar = coord
            elif alvo == "data":
                self.pos_data = coord
            self.log(f"   Posição de {nomes[alvo]} salva em {coord}.", "ok")
            self._ui_after(self._atualizar_status_posicoes)

        threading.Thread(target=_contar, daemon=True).start()

    def limpar_posicoes(self):
        self.pos_novo = None
        self.pos_salvar = None
        self.pos_data = None
        self._atualizar_status_posicoes()
        self.log("Capturas limpas: usando teclas F2/F3 e clique na Data ao iniciar.", "info")

    def _perguntar_na_tela(self, titulo, mensagem):
        if self._fechado:
            return False
        evento = threading.Event()
        resposta = {"continuar": False}

        def _abrir():
            try:
                resposta["continuar"] = messagebox.askokcancel(titulo, mensagem, parent=self._janela_pai())
            finally:
                evento.set()

        self._ui_after(_abrir)
        while not evento.is_set():
            if self._fechado or self.parar_evento.is_set():
                return False
            evento.wait(0.1)
        return resposta["continuar"]

    def selecionar_arquivo(self):
        if self.rodando:
            messagebox.showinfo(
                "Em execução", "Pare a automação antes de trocar de planilha.", parent=self._janela_pai()
            )
            return

        caminho = filedialog.askopenfilename(
            title="Selecione a planilha PDC (.xlsx)",
            filetypes=[("Planilha Excel PDC", "*.xlsx *.xlsm")],
            parent=self._janela_pai(),
        )
        if not caminho:
            return

        try:
            abas = listar_abas_excel(caminho)
            if not abas:
                messagebox.showwarning(
                    "Arquivo vazio", "Nenhuma aba foi encontrada neste arquivo Excel.", parent=self._janela_pai()
                )
                return

            self.caminho_atual = caminho
            self.caminho_arquivo.set(os.path.basename(caminho))
            self.abas_disponiveis = abas
            self.romaneios_salvos = {}
            self.projeto_confirmado_nesta_aba = False

            opcoes_combo = list(abas)
            if len(abas) > 1:
                opcoes_combo.append(OPCAO_TODAS_ABAS)

            self.combo_aba.configure(values=opcoes_combo, state="readonly")

            aba_inicial = abas[0]
            for s in abas:
                if "pdc" in s.lower() or "descarga" in s.lower():
                    aba_inicial = s
                    break

            self.aba_selecionada.set(aba_inicial)
            self._carregar_aba(aba_inicial, silencioso=False)

        except Exception as erro:
            messagebox.showerror(
                "Erro ao abrir arquivo",
                f"Não foi possível abrir o arquivo Excel:\n{erro}",
                parent=self._janela_pai(),
            )

    def _ao_trocar_aba(self, _event=None):
        if not self.caminho_atual or self.rodando:
            return
        self.projeto_confirmado_nesta_aba = False
        self._carregar_aba(self.aba_selecionada.get(), silencioso=False)

    def _recarregar_aba_atual(self):
        if self.caminho_atual and not self.rodando:
            self._carregar_aba(self.aba_selecionada.get(), silencioso=True)

    def _carregar_aba(self, nome_aba, silencioso=False):
        try:
            registros, encarregado, data_exec, aba_usada = ler_planilha_pdc(
                self.caminho_atual,
                nome_aba=nome_aba,
                usar_hifen_placa=self.usar_hifen_placa.get(),
                usar_hora_pc=self.usar_hora_pc.get(),
                hora_padrao=self.hora_padrao.get().strip(),
            )

            contadores_aba = {}
            for r in registros:
                aba_r = r.get("Aba", "")
                idx_na_aba = contadores_aba.get(aba_r, 0)
                contadores_aba[aba_r] = idx_na_aba + 1
                r["_idx_aba"] = idx_na_aba
                r["Romaneio"] = self.romaneios_salvos.get((aba_r, idx_na_aba), "")

            self.registros = registros
            self.indices_selecionados = []
            self.valor_romaneio_edit.set("")

            if not registros:
                self._atualizar_tabela(manter_selecao=False)
                self._atualizar_progresso(0, 0)
                self.btn_iniciar.configure(state="disabled")
                self.info_arquivo.set(f"Aba '{aba_usada}': nenhum lançamento PDC encontrado.")
                self.item_romaneio_label.set("Nenhum lançamento nesta aba.")
                if not silencioso:
                    self.log(f"Aba '{aba_usada}' não possui lançamentos no formato PDC.", "aviso")
                return

            if not silencioso:
                self.equipe_fixa.set(encarregado)

            self.info_arquivo.set(
                f"{len(registros)} lançamento(s) | Data: {data_exec or '-'} | Equipe: {encarregado or '-'}"
            )
            self.linha_inicial.set(1)
            self.spin_linha.configure(to=len(registros))
            self.btn_iniciar.configure(state="normal")
            self._atualizar_tabela(manter_selecao=silencioso)
            self._atualizar_progresso(0, len(registros))

            if self.tree.get_children() and not self.tree.selection():
                self.tree.selection_set(self.tree.get_children()[0])
                self._ao_selecionar_item_tabela()

            if not silencioso:
                self.log(
                    f"Planilha carregada: {os.path.basename(self.caminho_atual)} -> Aba '{aba_usada}' ({len(registros)} lançamento(s)).",
                    "ok",
                )
                proj_atual = self.produto_fixo.get().strip()
                if proj_atual:
                    self.log(
                        f"ATENÇÃO: Projeto atual é '{proj_atual}'. Confira se precisa mudar para esta aba!",
                        "aviso",
                    )
                else:
                    self.log(
                        "ATENÇÃO: Não esqueça de conferir/informar o Projeto / Produto antes de iniciar!",
                        "aviso",
                    )
                self._definir_status(
                    f"Carregado ({len(registros)} itens) — confira o Projeto / Produto antes de iniciar!",
                    CORES["warn_fg"],
                )

        except Exception as erro:
            messagebox.showerror(
                "Erro ao ler aba",
                f"Não foi possível ler a aba '{nome_aba}':\n{erro}",
                parent=self._janela_pai(),
            )

    def _atualizar_tabela(self, manter_selecao=False):
        sel_ant = list(self.indices_selecionados) if manter_selecao else []
        for item in self.tree.get_children():
            self.tree.delete(item)
        for i, r in enumerate(self.registros):
            self.tree.insert(
                "",
                "end",
                values=(
                    i + 1,
                    r.get("Aba", ""),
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
                tags=self._tags_linha(i, r),
            )
        if sel_ant:
            filhos = self.tree.get_children()
            ids_validos = [filhos[i] for i in sel_ant if 0 <= i < len(filhos)]
            if ids_validos:
                self.tree.selection_set(ids_validos)

    # =========================================================================
    # CONFIRMAÇÃO DE PROJETO E EXECUÇÃO DA AUTOMAÇÃO
    # =========================================================================
    def _confirmar_projeto_antes_de_iniciar(self):
        if not self.lembrar_projeto.get() or self.projeto_confirmado_nesta_aba:
            return True

        proj = self.produto_fixo.get().strip()
        aba = self.aba_selecionada.get()

        if not proj:
            ok = messagebox.askyesno(
                "⚠ ATENÇÃO — Projeto / Produto em branco",
                f"Você ainda NÃO informou o Projeto / Produto para a aba '{aba}'.\n\n"
                "Se continuar em branco, o robô vai manter o último Projeto selecionado no programa.\n\n"
                "Deseja iniciar mesmo assim? (Clique em 'Não' para informar o Projeto agora)",
                icon="warning",
                parent=self._janela_pai(),
            )
        else:
            ok = messagebox.askyesno(
                "⚠ Confirme o Projeto / Produto",
                f"Antes de iniciar a aba '{aba}', confirme o Projeto / Produto:\n\n"
                f"   PROJETO ATUAL:  {proj}\n\n"
                "Este é o Projeto correto? (Clique em 'Não' para alterar)",
                icon="warning",
                parent=self._janela_pai(),
            )

        if not ok:
            self.notebook.select(0)
            self.entry_projeto.focus_set()
            self.entry_projeto.select_range(0, "end")
            self.log("Início cancelado para alteração do Projeto / Produto.", "aviso")
            return False

        self.projeto_confirmado_nesta_aba = True
        return True

    def iniciar(self):
        if not self.registros or self.rodando:
            return

        inicio = self.linha_inicial.get()
        if inicio < 1 or inicio > len(self.registros):
            messagebox.showwarning(
                "Item inválido",
                f"Escolha um item inicial entre 1 e {len(self.registros)}.",
                parent=self._janela_pai(),
            )
            return

        if not self._confirmar_projeto_antes_de_iniciar():
            return

        usuario_atual = self._atualizar_usuario_ativo()
        registros_copia = [dict(r) for r in self.registros]

        config = {
            "registros": registros_copia,
            "planilha": os.path.basename(self.caminho_atual) if self.caminho_atual else "",
            "aba": self.aba_selecionada.get(),
            "usuario": dict(usuario_atual),
            "modo": self.modo_operacao.get(),
            "salvar_no_semiauto": self.salvar_no_semiauto.get(),
            "pausar_romaneio_vazio": self.pausar_romaneio_vazio.get(),
            "verificar_janela_automatico": self.verificar_janela_automatico.get(),
            "iniciar_ao_clicar_data": self.iniciar_ao_clicar_data.get(),
            "clicar_data_proximos": self.clicar_data_proximos.get(),
            "usar_hora_pc": self.usar_hora_pc.get(),
            "hora_padrao": self.hora_padrao.get().strip(),
            "indice_inicial": inicio - 1,
            "espera": int(self.espera_inicial.get()),
            "espera_pos_f2": float(self.espera_pos_f2.get()),
            "enters_primeiro_auto": max(0, int(self.enters_primeiro_auto.get())),
            "enters_pos_f2_auto": max(0, int(self.enters_pos_f2_auto.get())),
            "tempo_salvamento": float(self.tempo_salvamento.get()),
            "pausa": float(self.pausa_acoes.get()),
            "modo_lista": self.modo_lista.get(),
            "aviso_ao_salvar": self.aviso_ao_salvar.get(),
            "pausar_placa_ausente": self.pausar_placa_ausente.get(),
            "produto": self.produto_fixo.get().strip(),
            "equipe": self.equipe_fixa.get().strip(),
            "pos_novo": self.pos_novo,
            "pos_salvar": self.pos_salvar,
            "pos_data": self.pos_data,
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
        self.combo_aba.configure(state="disabled")
        total_a_fazer = len(registros_copia) - config["indice_inicial"]
        self._atualizar_progresso(0, total_a_fazer)

        threading.Thread(target=self._executar_automacao, args=(config,), daemon=True).start()

    def parar(self):
        if self.rodando:
            self.parar_evento.set()
            self._definir_status("Parando execução...", CORES["err_fg"])
            self.log("Parada solicitada pelo usuário...", "erro")

    def _pressionar_enters(self, quantidade):
        for _ in range(quantidade):
            if self.parar_evento.is_set():
                return False
            pyautogui.press("enter")
        return True

    def _aguardar_janela_externa_automatico(self, config, contexto="iniciar"):
        """
        No Modo Automático, identifica caso o usuário NÃO tenha clicado na janela
        do outro programa (ou caso o foco tenha voltado para o próprio app/desktop)
        e aguarda até detectar o clique na janela externa antes de continuar.
        """
        if not config.get("verificar_janela_automatico", True) or _WIN32 is None:
            return True

        fg, titulo, classe, pid, _ = obter_info_janela_ativa()
        if _janela_externa_valida(fg, titulo, classe, pid):
            if contexto == "iniciar":
                self.log(f"✓ Janela externa ativa detectada: '{titulo}'.", "ok")
            return True

        self._definir_status(
            "⚠ AGUARDANDO CLIQUE: clique na janela do outro programa para iniciar o Automático!",
            CORES["warn_fg"],
        )
        self.log(
            "⚠ AVISO: Você ainda não clicou na janela do outro programa! "
            "Clique na janela do 'Apontamento da Qualidade' para liberar o Modo Automático...",
            "aviso",
        )

        while not self.parar_evento.is_set():
            fg, titulo, classe, pid, _ = obter_info_janela_ativa()
            if _janela_externa_valida(fg, titulo, classe, pid):
                self.log(
                    f"✓ Clique na janela externa detectado ('{titulo}')! Aguardando 0.6s e continuando...",
                    "ok",
                )
                self._definir_status(f"Janela '{titulo}' detectada! Iniciando...", CORES["ok_fg"])
                return aguardar_segundos(0.6, self.parar_evento)
            time.sleep(0.10)

        return False

    def _aguardar_clique_na_data(self):
        """
        Aguarda o usuário clicar com o botão esquerdo do mouse sobre o campo DATA
        na janela do outro programa.
        - Ignora cliques na própria janela/Central, na barra de tarefas e na barra de título/bordas.
        - Trata clique simples ou duplo clique sem atropelar o preenchimento.
        - Retorna a coordenada (x, y) clicada ou None se cancelado.
        """
        if _WIN32 is None:
            return None

        user32, _, _ = _WIN32

        self._definir_status(
            "👆 AGUARDANDO CLIQUE NA DATA: clique no campo DATA no programa para iniciar o lançamento!",
            CORES["warn_fg"],
        )
        self.log(
            ">> AGUARDANDO SEU CLIQUE NA DATA: vá ao 'Apontamento da Qualidade' e clique sobre o campo DATA "
            "para iniciar o lançamento imediatamente...",
            "aviso",
        )

        # Limpa o clique usado no botão "Iniciar Automático" antes de começar a escutar
        time.sleep(0.18)
        limpar_estado_tecla(VK_LBUTTON, self.parar_evento)

        while not self.parar_evento.is_set():
            estado = user32.GetAsyncKeyState(VK_LBUTTON)
            if (estado & 0x8000) or (estado & 0x0001):
                coord = obter_posicao_cursor()

                # Aguarda soltar o botão esquerdo do mouse
                while (user32.GetAsyncKeyState(VK_LBUTTON) & 0x8000) and not self.parar_evento.is_set():
                    time.sleep(0.015)

                if self.parar_evento.is_set():
                    return None

                # Pequena pausa para o Windows ativar a janela e o campo clicado
                if not aguardar_segundos(0.08, self.parar_evento):
                    return None

                fg, titulo, classe, pid, _ = obter_info_janela_ativa()
                if not _janela_externa_valida(fg, titulo, classe, pid):
                    limpar_estado_tecla(VK_LBUTTON, self.parar_evento)
                    continue

                # Ignora clique na barra de título / bordas (permite focar ou mover a janela sem disparar)
                if _clique_em_barra_titulo_ou_borda(fg, coord[0], coord[1]):
                    self.log(
                        f"   (Clique na barra de título/borda de '{titulo}' ignorado — clique dentro do campo DATA.)",
                        "info",
                    )
                    limpar_estado_tecla(VK_LBUTTON, self.parar_evento)
                    continue

                # Se o usuário deu duplo clique para selecionar a data, aguarda o 2º clique terminar
                fim_duplo = time.monotonic() + 0.18
                while time.monotonic() < fim_duplo and not self.parar_evento.is_set():
                    if user32.GetAsyncKeyState(VK_LBUTTON) & 0x8000:
                        coord = obter_posicao_cursor()
                        while (user32.GetAsyncKeyState(VK_LBUTTON) & 0x8000) and not self.parar_evento.is_set():
                            time.sleep(0.015)
                        if not aguardar_segundos(0.08, self.parar_evento):
                            return None
                        break
                    time.sleep(0.015)

                self.log(
                    f"✓ Clique no campo DATA detectado em {coord} na janela '{titulo}'! Dando continuidade ao lançamento...",
                    "ok",
                )
                self._definir_status(
                    f"Clique na Data detectado ({coord[0]}, {coord[1]})! Iniciando lançamento...",
                    CORES["ok_fg"],
                )
                if not aguardar_segundos(0.12, self.parar_evento):
                    return None
                return coord

            time.sleep(0.015)

        return None

    def _ir_para_data_pos_f2_automatico(self, config, pos_data_alvo=None, eh_primeiro_item=False):
        """
        No Modo Automático (após F2):
        - No 1º lançamento (quando sem clique inicial na Data): envia apenas 1 Enter (configurável)
          — ou clica em pos_data_alvo se posição fixa da Data foi capturada.
        - Nos lançamentos seguintes: continua da mesma forma (clica no ponto da Data se ativo,
          ou envia os 3 Enters após F2).
        """
        if config.get("clicar_data_proximos", True) and pos_data_alvo:
            if not self._aguardar_janela_externa_automatico(config, contexto="item"):
                return False
            pyautogui.click(pos_data_alvo[0], pos_data_alvo[1])
            if not aguardar_segundos(0.20, self.parar_evento):
                return False
            self.log(f"   -> Clique automático no campo DATA em {pos_data_alvo}. Iniciando apontamento...", "ok")
            return True

        if eh_primeiro_item:
            qtd_enters = max(0, int(config.get("enters_primeiro_auto", ENTERS_PRIMEIRO_AUTO)))
        else:
            qtd_enters = max(0, int(config.get("enters_pos_f2_auto", ENTERS_POS_F2_AUTO)))

        for i in range(1, qtd_enters + 1):
            if self.parar_evento.is_set():
                return False
            if not self._aguardar_janela_externa_automatico(config, contexto="item"):
                return False
            pyautogui.press("enter")
            if i < qtd_enters:
                if not aguardar_segundos(0.15, self.parar_evento):
                    return False

        if not aguardar_segundos(0.15, self.parar_evento):
            return False

        if eh_primeiro_item:
            self.log(f"   -> 1º lançamento: {qtd_enters} Enter(s) enviado(s) após F2. Iniciando apontamento...", "ok")
        else:
            self.log(f"   -> {qtd_enters} Enter(s) enviados após F2. Iniciando apontamento...", "ok")
        return True

    def _localizar_data_com_enters(self, config):
        """
        Usado no Modo Semiautomático após F2: envia até 3 Enters parando se detectar Data,
        ou prossegue normalmente após os 3 Enters sem travar.
        """
        achou, texto = verificar_data_hora_selecionada(permitir_ctrl_c=True)
        if achou:
            self.log(f"   -> Data já selecionada ({texto})! Iniciando preenchimento...", "ok")
            return True

        for tentativa in range(1, ENTERS_NOVO_ATE_DATA + 1):
            if self.parar_evento.is_set():
                return False
            pyautogui.press("enter")
            if not aguardar_segundos(0.22, self.parar_evento):
                return False
            achou, texto = verificar_data_hora_selecionada(permitir_ctrl_c=True)
            if achou:
                self.log(f"   -> Data identificada após {tentativa} Enter(s) ({texto})!", "ok")
                return True

        self.log(f"   -> {ENTERS_NOVO_ATE_DATA} Enters enviados após F2. Prosseguindo com o apontamento...", "info")
        return True

    def _aguardar_f2_ou_data_semiautomatico(self, config, ignorar_texto=None):
        self._definir_status(
            "AGUARDANDO: aperte F2 no programa ou selecione o campo Data...",
            CORES["info_fg"],
        )
        self.log("   >> Aguardando você apertar F2 no programa (ou selecionar o campo Data)...", "aviso")

        limpar_estado_tecla(VK_F2, self.parar_evento)
        ultimo_foco = None
        ultimo_check_data = 0.0

        while not self.parar_evento.is_set():
            if _WIN32 is not None:
                user32, _, _ = _WIN32
                estado_f2 = user32.GetAsyncKeyState(VK_F2)
                if (estado_f2 & 0x8000) or (estado_f2 & 0x0001):
                    fg, titulo, classe, pid, _ = obter_info_janela_ativa()
                    if not _janela_externa_valida(fg, titulo, classe, pid):
                        limpar_estado_tecla(VK_F2, self.parar_evento)
                    else:
                        while (user32.GetAsyncKeyState(VK_F2) & 0x8000) and not self.parar_evento.is_set():
                            time.sleep(0.02)
                        self.log(
                            f"   -> F2 detectado! Aguardando {config['espera_pos_f2']:.1f}s e localizando Data...",
                            "ok",
                        )
                        if not aguardar_segundos(config["espera_pos_f2"], self.parar_evento):
                            return False
                        return self._localizar_data_com_enters(config)

            agora = time.monotonic()
            if agora - ultimo_check_data >= 0.18:
                ultimo_check_data = agora
                fg, titulo, classe, pid, hwnd_atual = obter_info_janela_ativa()
                if _janela_externa_valida(fg, titulo, classe, pid):
                    mudou_foco = hwnd_atual is not None and hwnd_atual != ultimo_foco
                    ultimo_foco = hwnd_atual

                    achou, texto = verificar_data_hora_selecionada(
                        permitir_ctrl_c=mudou_foco,
                        ignorar_texto=ignorar_texto,
                        tentar_ctrl_a=False,
                    )
                    if achou:
                        self.log(f"   -> Data encontrada ({texto})! Iniciando preenchimento...", "ok")
                        time.sleep(0.15)
                        return True

            time.sleep(0.03)

        return False

    def _resolver_data_para_preenchimento(self, reg, config):
        if reg.get("_hora_vazia") and config["usar_hora_pc"]:
            hora_atual = datetime.now().strftime("%H:%M:%S")
            prod = reg.get("Producao", "").strip()
            data_final = f"{prod} {hora_atual}".strip() if prod else hora_atual
            self.log(f"   -> Horário do relógio do PC aplicado: {data_final}", "info")
            return data_final
        return reg.get("Data", "")

    def _preencher_campo(self, texto, tipo, config):
        if not texto:
            return True

        modo_lista = config["modo_lista"]

        if tipo in ("lista", "placa"):
            if modo_lista == "buscar na lista":
                status, info = selecionar_em_combobox_focado(texto)
                if status == "ok":
                    if tipo == "placa":
                        self.log(f"   -> Caminhão selecionado: {info}", "ok")
                    return True
                elif status == "nao_encontrado":
                    self.log(f"   AVISO: '{texto}' não encontrado entre os {info} itens da lista!", "aviso")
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
                        self.log("Retomando em 3 segundos... clique no campo Placa se necessário.", "aviso")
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

    def _executar_blocos(self, lista_passos, reg, config, data_atual_item=None):
        fixos = config["fixos"]
        for qtd_enters, nome_campo, tipo in lista_passos:
            if qtd_enters > 0 and not self._pressionar_enters(qtd_enters):
                return False

            if tipo == "fixo":
                valor = fixos.get(nome_campo, "")
                ok = self._preencher_campo(valor, "texto", config)
            elif nome_campo == "Data" and data_atual_item is not None:
                ok = self._preencher_campo(data_atual_item, "texto", config)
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
        total_a_fazer = len(registros) - indice_inicial
        usuario = config.get("usuario") or obter_usuario_central_atual()

        inicio_dt = datetime.now()
        t_inicio = time.monotonic()
        feitos = 0
        placas_feitas = []
        status_final = "Interrompido pelo usuário"
        detalhe_final = ""

        try:
            proj_info = config["produto"] or "(mantendo padrão do sistema)"
            usr_label = usuario.get("nome_completo") or "Visitante (não logado)"
            pos_data_alvo = config.get("pos_data")
            primeiro_item_ja_na_data = False

            if eh_automatico:
                self.log(f"MODO AUTOMÁTICO INICIADO | Usuário: {usr_label} | Projeto: {proj_info}", "destaque")
                if config.get("iniciar_ao_clicar_data", True) and _WIN32 is not None:
                    coord_clicada = self._aguardar_clique_na_data()
                    if coord_clicada is None:
                        detalhe_final = "Cancelado aguardando clique no campo Data."
                        self.log("Cancelado enquanto aguardava o clique no campo Data.", "erro")
                        return
                    pos_data_alvo = coord_clicada
                    primeiro_item_ja_na_data = True
                else:
                    self._definir_status("Clique na janela 'APONTAMENTO DA QUALIDADE'...", CORES["info_fg"])
                    for seg in range(config["espera"], 0, -1):
                        if self.parar_evento.is_set():
                            detalhe_final = "Cancelado na contagem inicial."
                            self.log("Cancelado antes de iniciar.", "erro")
                            return
                        self.log(f"Iniciando em {seg}...", "aviso")
                        if not aguardar_segundos(1.0, self.parar_evento):
                            detalhe_final = "Cancelado na contagem inicial."
                            return

                    if not self._aguardar_janela_externa_automatico(config, contexto="iniciar"):
                        detalhe_final = "Cancelado aguardando clique na janela do outro programa."
                        self.log("Cancelado enquanto aguardava clique na janela do outro programa.", "erro")
                        return
            else:
                self.log(
                    f"MODO SEMIAUTOMÁTICO / MANUAL ATIVO | Usuário: {usr_label} | Projeto: {proj_info}",
                    "destaque",
                )
                self.log("Vá para o programa e aperte F2 para criar Novo (ou selecione 'Data e Hora').", "info")
                time.sleep(0.3)

            total = len(registros)
            ultima_data_colada = None

            for idx in range(indice_inicial, total):
                if self.parar_evento.is_set():
                    detalhe_final = f"Parado antes do item {idx + 1}."
                    self.log(f"Interrompido antes do item {idx + 1}.", "erro")
                    return

                reg = registros[idx]
                romaneio_item = reg.get("Romaneio", "").strip()
                self._destacar_item_tabela(idx)
                info_rom = f" | Romaneio: {romaneio_item}" if romaneio_item else ""
                self.log(
                    f"Item {idx + 1}/{total} [{reg.get('Aba', '')}] — Placa {reg['Placa']} | "
                    f"Km {reg['Km Inicial']} -> {reg['Km Final']}{info_rom}",
                    "destaque",
                )

                if eh_automatico:
                    eh_primeiro_item = (idx == indice_inicial)
                    if primeiro_item_ja_na_data:
                        primeiro_item_ja_na_data = False
                        qtd_ent_1 = max(0, int(config.get("enters_primeiro_auto", ENTERS_PRIMEIRO_AUTO)))
                        if qtd_ent_1 > 0:
                            if not self._aguardar_janela_externa_automatico(config, contexto="item"):
                                detalhe_final = f"Parado aguardando janela externa no item {idx + 1}."
                                self.log(f"Interrompido aguardando janela externa no item {idx + 1}.", "erro")
                                return
                            for i_ent in range(1, qtd_ent_1 + 1):
                                if self.parar_evento.is_set():
                                    detalhe_final = f"Parado antes do Enter inicial no item {idx + 1}."
                                    return
                                pyautogui.press("enter")
                                if i_ent < qtd_ent_1 and not aguardar_segundos(0.15, self.parar_evento):
                                    detalhe_final = f"Parado no Enter inicial do item {idx + 1}."
                                    return
                            if not aguardar_segundos(0.15, self.parar_evento):
                                detalhe_final = f"Parado após Enter inicial no item {idx + 1}."
                                return
                            self.log(
                                f"   -> 1º lançamento: {qtd_ent_1} Enter(s) enviado(s) após o clique. Iniciando apontamento...",
                                "ok",
                            )
                        else:
                            self.log(
                                "   -> Campo DATA já focado pelo seu clique! Dando continuidade direto no lançamento...",
                                "ok",
                            )
                    else:
                        if not self._aguardar_janela_externa_automatico(config, contexto="item"):
                            detalhe_final = f"Parado aguardando janela externa no item {idx + 1}."
                            self.log(f"Interrompido aguardando janela externa no item {idx + 1}.", "erro")
                            return

                        self._definir_status(f"Item {idx + 1}/{total}: criando Novo (F2)...", CORES["ok_fg"])
                        if config["pos_novo"]:
                            pyautogui.click(config["pos_novo"][0], config["pos_novo"][1])
                        else:
                            apertar_tecla_funcao("f2", duracao=0.10)
                        if not aguardar_segundos(config["espera_pos_f2"], self.parar_evento):
                            detalhe_final = f"Parado após F2 no item {idx + 1}."
                            return
                        if not self._ir_para_data_pos_f2_automatico(
                            config, pos_data_alvo=pos_data_alvo, eh_primeiro_item=eh_primeiro_item
                        ):
                            detalhe_final = f"Parado ao posicionar no campo Data no item {idx + 1}."
                            self.log(f"Interrompido no item {idx + 1}.", "erro")
                            return
                else:
                    if not self._aguardar_f2_ou_data_semiautomatico(config, ignorar_texto=ultima_data_colada):
                        detalhe_final = f"Parado aguardando F2/Data no item {idx + 1}."
                        self.log(f"Interrompido no item {idx + 1}.", "erro")
                        return

                data_para_preencher = self._resolver_data_para_preenchimento(reg, config)

                self._definir_status(f"Item {idx + 1}/{total}: preenchendo Data até Placa...", CORES["ok_fg"])
                if not self._executar_blocos(PASSOS_ATE_PLACA, reg, config, data_atual_item=data_para_preencher):
                    detalhe_final = f"Parado entre Data e Placa no item {idx + 1}."
                    self.log(f"Interrompido no item {idx + 1}. Aperte F4 no programa para cancelar.", "erro")
                    return

                if romaneio_item:
                    if not self._pressionar_enters(ENTERS_PLACA_ATE_ROMANEIO):
                        detalhe_final = f"Parado antes do Romaneio no item {idx + 1}."
                        self.log(f"Interrompido no item {idx + 1}.", "erro")
                        return
                    self._definir_status(
                        f"Item {idx + 1}/{total}: preenchendo Romaneio '{romaneio_item}'...", CORES["ok_fg"]
                    )
                    self.log(f"   -> Preenchendo Romaneio da tabela: {romaneio_item}", "ok")
                    self._preencher_campo(romaneio_item, "texto", config)
                    if not self._pressionar_enters(1 + ENTERS_ROMANEIO_ATE_LARGURA):
                        detalhe_final = f"Parado após Romaneio no item {idx + 1}."
                        self.log(f"Interrompido no item {idx + 1}.", "erro")
                        return
                elif config["pausar_romaneio_vazio"]:
                    if not self._pressionar_enters(ENTERS_PLACA_ATE_ROMANEIO):
                        detalhe_final = f"Parado antes do Romaneio no item {idx + 1}."
                        self.log(f"Interrompido no item {idx + 1}.", "erro")
                        return

                    self._definir_status(
                        f"Item {idx + 1}/{total} — PAUSA NO ROMANEIO: digite o Romaneio/Rg e aperte ENTER!",
                        CORES["warn_fg"],
                    )
                    self.log("   >> PAUSA NO ROMANEIO/RG: digite manualmente e aperte ENTER para continuar...", "aviso")

                    if not aguardar_enter_usuario(self.parar_evento):
                        detalhe_final = f"Parado aguardando Romaneio manual no item {idx + 1}."
                        self.log(f"Interrompido aguardando Romaneio no item {idx + 1}.", "erro")
                        return

                    self._definir_status(
                        f"Item {idx + 1}/{total}: enviando +2 Enters e preenchendo Largura até Equipe...",
                        CORES["ok_fg"],
                    )
                    self.log("   -> Enter detectado! Enviando +2 Enters e preenchendo Largura até Equipe...", "ok")
                    if not self._pressionar_enters(ENTERS_ROMANEIO_ATE_LARGURA):
                        detalhe_final = f"Parado após Romaneio manual no item {idx + 1}."
                        self.log(f"Interrompido no item {idx + 1}.", "erro")
                        return
                else:
                    if not self._pressionar_enters(ENTERS_DIRETO_ATE_LARGURA):
                        detalhe_final = f"Parado ao pular Romaneio no item {idx + 1}."
                        self.log(f"Interrompido no item {idx + 1}.", "erro")
                        return

                self._definir_status(f"Item {idx + 1}/{total}: preenchendo Largura até Equipe...", CORES["ok_fg"])
                if not self._executar_blocos(PASSOS_APOS_ROMANEIO, reg, config):
                    detalhe_final = f"Parado entre Largura e Equipe no item {idx + 1}."
                    self.log(f"Interrompido no item {idx + 1}. Aperte F4 no programa para cancelar.", "erro")
                    return

                ultima_data_colada = data_para_preencher

                if deve_salvar:
                    pyautogui.press("enter")
                    time.sleep(0.3)
                    if config["pos_salvar"]:
                        pyautogui.click(config["pos_salvar"][0], config["pos_salvar"][1])
                    else:
                        apertar_tecla_funcao("f3", duracao=0.10)

                    self._definir_status(
                        f"Item {idx + 1}/{total}: salvando... aguardando {tempo_salvamento:.1f}s",
                        CORES["info_fg"],
                    )
                    self.log(f"   -> Salvar (F3) acionado. Aguardando {tempo_salvamento:.1f}s de salvamento...", "info")
                    if not aguardar_segundos(tempo_salvamento, self.parar_evento):
                        detalhe_final = f"Parado durante salvamento do item {idx + 1}."
                        return

                    if aviso_ao_salvar:
                        pyautogui.press("enter")
                        if not aguardar_segundos(0.5, self.parar_evento):
                            detalhe_final = f"Parado após confirmação de salvamento do item {idx + 1}."
                            return

                    if not eh_automatico and idx + 1 < total:
                        self.log(f"Item {idx + 1} salvo! Aperte F2 no programa para iniciar o item {idx + 2}.", "ok")
                else:
                    self._definir_status(
                        f"Item {idx + 1}/{total} preenchido! Salve manualmente (F3) e aperte F2 para o próximo.",
                        CORES["info_fg"],
                    )
                    self.log(
                        f"Item {idx + 1} finalizado até Equipe! Salve manualmente (F3) e depois aperte F2 para o próximo.",
                        "ok",
                    )
                    if not aguardar_segundos(0.6, self.parar_evento):
                        detalhe_final = f"Parado após item {idx + 1}."
                        return

                feitos += 1
                placa_txt = reg.get("Placa", "").strip()
                if placa_txt:
                    placas_feitas.append(placa_txt)
                self._atualizar_progresso(feitos, total_a_fazer)

            status_final = "Concluído"
            self._definir_status("Concluído! Todos os lançamentos foram preenchidos.", CORES["ok_fg"])
            self.log("Concluído! Todos os lançamentos foram processados com sucesso.", "ok")
            self._ui_after(
                lambda: messagebox.showinfo(
                    "Finalizado", "Todos os lançamentos foram concluídos!", parent=self._janela_pai()
                )
            )

        except pyautogui.FailSafeException:
            status_final = "Parada de emergência"
            detalhe_final = "Mouse movido para o canto superior esquerdo (FAILSAFE)."
            self._definir_status("PARADA DE EMERGÊNCIA acionada.", CORES["err_fg"])
            self.log("PARADA DE EMERGÊNCIA acionada (mouse no canto superior esquerdo).", "erro")
            self._ui_after(
                lambda: messagebox.showwarning(
                    "Parada de emergência",
                    "Automação interrompida.\nSe o registro ficou pela metade, aperte F4 no programa.",
                    parent=self._janela_pai(),
                )
            )
        except Exception as erro:
            status_final = "Erro"
            detalhe_final = str(erro)
            self._definir_status(f"Erro: {erro}", CORES["err_fg"])
            self.log(f"Erro durante a execução: {erro}", "erro")
            self._ui_after(
                lambda e=erro: messagebox.showerror("Erro", f"Ocorreu um erro:\n{e}", parent=self._janela_pai())
            )
        finally:
            fim_dt = datetime.now()
            duracao_seg = round(time.monotonic() - t_inicio, 1)
            placas_unicas = list(dict.fromkeys(placas_feitas))
            resumo_placas = f"Placas ({len(placas_unicas)}): {', '.join(placas_unicas[:8])}" if placas_unicas else ""
            if len(placas_unicas) > 8:
                resumo_placas += f" (+{len(placas_unicas) - 8})"

            partes_detalhe = [p for p in (detalhe_final, resumo_placas) if p]
            registro_hist = {
                "data_inicio": inicio_dt.strftime("%d/%m/%Y %H:%M:%S"),
                "data_fim": fim_dt.strftime("%d/%m/%Y %H:%M:%S"),
                "duracao_seg": duracao_seg,
                "usuario_nome": usuario.get("nome_completo", "Visitante (não logado)"),
                "usuario_id": usuario.get("id", ""),
                "usuario_cargo": usuario.get("cargo", "visitante"),
                "computador": os.environ.get("COMPUTERNAME") or socket.gethostname(),
                "planilha": config.get("planilha", ""),
                "aba": config.get("aba", ""),
                "projeto": config.get("produto", ""),
                "equipe": config.get("equipe", ""),
                "modo": "Automático" if eh_automatico else "Semiautomático",
                "item_inicial": indice_inicial + 1,
                "itens_concluidos": feitos,
                "total_previsto": total_a_fazer,
                "status": status_final,
                "detalhes": " | ".join(partes_detalhe),
            }
            ok_hist, info_hist = registrar_historico_execucao(registro_hist)
            if ok_hist:
                self.log(
                    f"Histórico salvo ({status_final} • {feitos}/{total_a_fazer} • usuário: {registro_hist['usuario_nome']}).",
                    "ok",
                )
            else:
                self.log(f"Aviso histórico: {info_hist}", "aviso")

            self._ui_after(self._finalizar_estado)

    def _finalizar_estado(self):
        self.rodando = False
        self.btn_iniciar.configure(state="normal" if self.registros else "disabled")
        self.btn_parar.configure(state="disabled")
        if self.abas_disponiveis:
            self.combo_aba.configure(state="readonly")


# =============================================================================
# PONTO DE ENTRADA CHAMADO PELA CENTRAL MODULAR
# =============================================================================
def iniciar(root, voltar_menu_callback=None):
    """Inicializa o módulo integrado dentro da aba da Central (ou em janela própria)."""
    root.title("Automação PDC -> Apontamento da Qualidade")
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
        tk.Button(
            btns,
            text="↻ Tentar novamente",
            bg=CORES["accent"],
            fg="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
            command=lambda: (aviso.destroy(), iniciar(root, voltar_menu_callback)),
        ).pack(side="left", padx=6)
        if callable(voltar_menu_callback):
            tk.Button(
                btns,
                text="← Voltar ao Menu",
                bg=CORES["bg_subtle"],
                fg=CORES["fg_text"],
                font=("Segoe UI", 9, "bold"),
                relief="flat",
                padx=14,
                pady=6,
                cursor="hand2",
                command=voltar_menu_callback,
            ).pack(side="left", padx=6)
        return None

    return AppAutomacaoPDC(root, voltar_menu_callback=voltar_menu_callback)


if __name__ == "__main__":
    try:
        janela = tk.Tk()
        iniciar(janela)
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
