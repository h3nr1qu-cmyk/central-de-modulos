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
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
from datetime import datetime, date, time as dt_time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# =============================================================================
# METADADOS LIDOS AUTOMATICAMENTE PELA CENTRAL MODULAR (CARD EM TONS DE VERMELHO)
# =============================================================================
MODULO_INFO = {
    'nome': 'Apontamento Auto PDC',
    'descricao': 'Automação de leitura de planilhas PDC e preenchimento no Apontamento da Qualidade.',
    'cor': '#000000',
    'icone': '🚛',
    'ordem': 10,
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


# =============================================================================
# DENSIDADES DOS PROJETOS E CÁLCULO DE PESO TEÓRICO POR SEGMENTO
# =============================================================================
DENSIDADES_PROJETOS_PADRAO = {
    "804": {"densidade": 2.495, "descricao": "EGL 16-19 (sem RAP)"},
    "818": {"densidade": 2.465, "descricao": "GAP GRADED FX-2 (sem RAP)"},
    "866": {"densidade": 2.517, "descricao": "EGL BN25 (sem RAP)"},
    "889": {"densidade": 2.524, "descricao": "EGL 16/19 (25% RAP)"},
    "915": {"densidade": 2.470, "descricao": "GAP GRADED FX-2 (25% RAP)"},
}


def obter_caminho_densidades_json():
    """Arquivo JSON de densidades customizadas (prefixo '_' para a Central ignorar na grade)."""
    return os.path.join(_obter_pasta_base_modulos(), "_densidades_projetos.json")


def carregar_densidades_projetos():
    """Retorna o dicionário de projetos -> {'densidade': float, 'descricao': str}."""
    mapa = {k: dict(v) for k, v in DENSIDADES_PROJETOS_PADRAO.items()}
    caminho = obter_caminho_densidades_json()
    if os.path.isfile(caminho):
        try:
            with open(caminho, "r", encoding="utf-8") as f:
                dados = json.load(f)
            if isinstance(dados, dict):
                for cod, info in dados.items():
                    cod_limpo = str(cod).strip().upper()
                    if not cod_limpo:
                        continue
                    if isinstance(info, (int, float)):
                        dens = float(info)
                        desc = mapa.get(cod_limpo, {}).get("descricao", "")
                    elif isinstance(info, dict):
                        dens = float(info.get("densidade", 0))
                        desc = str(info.get("descricao", "")).strip()
                    else:
                        continue
                    if dens > 0:
                        mapa[cod_limpo] = {"densidade": round(dens, 4), "descricao": desc}
        except Exception:
            pass
    return mapa


def salvar_densidades_projetos(mapa):
    """Persiste o mapa de densidades por projeto em JSON."""
    caminho = obter_caminho_densidades_json()
    try:
        os.makedirs(os.path.dirname(caminho), exist_ok=True)
        limpo = {}
        for cod, info in sorted(mapa.items()):
            cod_s = str(cod).strip().upper()
            if not cod_s:
                continue
            dens = float(info["densidade"]) if isinstance(info, dict) else float(info)
            desc = str(info.get("descricao", "")).strip() if isinstance(info, dict) else ""
            if dens > 0:
                limpo[cod_s] = {"densidade": round(dens, 4), "descricao": desc}
        with open(caminho, "w", encoding="utf-8") as f:
            json.dump(limpo, f, ensure_ascii=False, indent=2)
        return True, caminho
    except Exception as erro:
        return False, str(erro)


def _to_decimal_br(valor):
    """Converte número ou texto numérico BR/EN (inclusive formato KM '201+666') para Decimal."""
    if valor is None:
        return None
    if isinstance(valor, Decimal):
        return valor
    if isinstance(valor, (int, float)):
        try:
            return Decimal(str(valor))
        except InvalidOperation:
            return None
    txt = str(valor).strip()
    if not txt:
        return None
    if "+" in txt:
        partes = txt.split("+", 1)
        try:
            km_p = Decimal(re.sub(r"[^0-9\-]", "", partes[0]) or "0")
            m_p = Decimal(re.sub(r"[^0-9.,]", "", partes[1]).replace(",", ".") or "0")
            return km_p + (m_p / Decimal("1000"))
        except InvalidOperation:
            return None
    txt = re.sub(r"[^0-9.,\-]", "", txt)
    if not txt:
        return None
    if "," in txt and "." in txt:
        txt = txt.replace(".", "").replace(",", ".")
    elif "," in txt:
        txt = txt.replace(",", ".")
    try:
        return Decimal(txt)
    except InvalidOperation:
        return None


def obter_densidade_projeto(texto_projeto, mapa_densidades=None):
    """
    Identifica a densidade aparente compactada (g/cm³) do projeto informado.
    Aceita tanto apenas o código ('818', '915') quanto a descrição completa do produto
    ('818 - v1.0 - NEOVIA - MOTIVA - ...' ou '01-915_v1.0_...').
    Retorna (codigo_projeto, densidade_float) ou (None, None).
    """
    if not texto_projeto or not str(texto_projeto).strip():
        return None, None

    mapa = mapa_densidades if mapa_densidades is not None else DENSIDADES_PROJETOS_PADRAO
    bruto = str(texto_projeto).strip()
    chave_upper = bruto.upper()

    # 1) Correspondência exata pelo código
    if chave_upper in mapa:
        info = mapa[chave_upper]
        dens = float(info["densidade"]) if isinstance(info, dict) else float(info)
        return chave_upper, dens

    # 2) Procura algum código cadastrado como token isolado no texto (priorizando códigos mais longos)
    codigos_ordenados = sorted(mapa.keys(), key=len, reverse=True)
    for cod in codigos_ordenados:
        padrao = r"(?<![A-Z0-9])" + re.escape(cod.upper()) + r"(?![A-Z0-9])"
        if re.search(padrao, chave_upper):
            info = mapa[cod]
            dens = float(info["densidade"]) if isinstance(info, dict) else float(info)
            return cod, dens

    # 3) Fallback por palavras-chave da faixa/mistura (caso o operador digite o nome da faixa)
    norm = remover_acentos(bruto).upper()
    tem_rap = ("RAP" in norm) or ("25%" in norm)
    if "BN25" in norm or "BN-25" in norm or "BN 25" in norm:
        cod_fb = "866"
    elif "GAP" in norm:
        cod_fb = "915" if tem_rap else "818"
    elif "EGL" in norm and ("16" in norm or "19" in norm):
        cod_fb = "889" if tem_rap else "804"
    else:
        cod_fb = None

    if cod_fb and cod_fb in mapa:
        info = mapa[cod_fb]
        dens = float(info["densidade"]) if isinstance(info, dict) else float(info)
        return cod_fb, dens

    return None, None


def calcular_comprimento_segmento_m(km_ini, km_fim):
    """Calcula o comprimento do segmento em metros: |Km Inicial - Km Final| * 1000."""
    d_ini = _to_decimal_br(km_ini)
    d_fim = _to_decimal_br(km_fim)
    if d_ini is None or d_fim is None:
        return None
    comp = (abs(d_ini - d_fim) * Decimal("1000")).quantize(Decimal("0.001"), rounding=ROUND_HALF_UP)
    if comp <= 0:
        return None
    return comp


def calcular_peso_teorico_segmento(km_ini, km_fim, largura_m, espessura_cm, projeto, mapa_densidades=None):
    """
    Calcula o peso teórico (t) do lançamento a partir do segmento e do projeto:
        Peso (t) = Comprimento (m) * Largura (m) * (Espessura (cm) / 100) * Densidade (g/cm³)
    Usa Decimal com arredondamento padrão (ROUND_HALF_UP) para bater com o sistema.
    """
    comp_d = calcular_comprimento_segmento_m(km_ini, km_fim)
    comp_str = formatar_decimal_br(float(comp_d), casas_max=2) if comp_d is not None else ""
    cod_proj, dens_float = obter_densidade_projeto(projeto, mapa_densidades)

    res_base = {
        "ok": False,
        "peso_t": None,
        "peso_str": "",
        "comprimento_m": float(comp_d) if comp_d is not None else None,
        "comprimento_str": comp_str,
        "volume_m3": None,
        "codigo_projeto": cod_proj,
        "densidade": dens_float,
        "motivo": "",
    }

    if comp_d is None:
        res_base["motivo"] = "KM inicial/final inválido ou comprimento zero"
        return res_base

    larg_d = _to_decimal_br(largura_m)
    if larg_d is None or larg_d <= 0:
        res_base["motivo"] = "Largura inválida"
        return res_base

    esp_cm_d = _to_decimal_br(espessura_cm)
    if esp_cm_d is None or esp_cm_d <= 0:
        res_base["motivo"] = "Espessura inválida"
        return res_base

    if dens_float is None or dens_float <= 0:
        res_base["motivo"] = "Projeto sem densidade cadastrada"
        return res_base

    esp_m_d = esp_cm_d / Decimal("100")
    dens_d = Decimal(str(dens_float))
    vol_d = comp_d * larg_d * esp_m_d
    peso_d = (vol_d * dens_d).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    res_base["ok"] = True
    res_base["peso_t"] = float(peso_d)
    res_base["peso_str"] = f"{peso_d:.2f}".replace(".", ",")
    res_base["volume_m3"] = float(vol_d.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))
    return res_base


SpinboxWidget = getattr(ttk, "Spinbox", tk.Spinbox)
OPCAO_TODAS_ABAS = "(Todas as abas PDC)"

# =============================================================================
# PALETA MODERNA NAVY-SLATE + EMERALD / CYAN (DASHBOARD OPERACIONAL)
# =============================================================================
CORES = {
    "bg_main": "#0E1520",
    "bg_header": "#131C2B",
    "bg_toolbar": "#111927",
    "bg_card": "#16202F",
    "bg_card_alt": "#111826",
    "bg_card_elev": "#1B273A",
    "bg_input": "#0F1724",
    "bg_input_disabled": "#131C2B",
    "bg_subtle": "#1E2B40",
    "bg_subtle_hover": "#263650",
    "bg_zebra": "#141E2D",
    "bg_log": "#0B111B",
    "border": "#223045",
    "border_strong": "#2E405B",
    "fg_text": "#F1F5F9",
    "fg_secondary": "#CBD5E1",
    "fg_muted": "#7D90AA",
    "brand_red": "#C81E1E",
    "brand_red_soft": "#321820",
    "brand_red_border": "#7F1D1D",
    "accent": "#0284C7",
    "accent_hover": "#0369A1",
    "accent_soft": "#122944",
    "accent_border": "#38BDF8",
    "cyan": "#22D3EE",
    "emerald": "#10B981",
    "emerald_hover": "#059669",
    "emerald_bg": "#0D2B26",
    "emerald_border": "#15803D",
    "success": "#10B981",
    "success_hover": "#059669",
    "success_bg": "#0D2B26",
    "success_border": "#10B981",
    "danger": "#DC2626",
    "danger_hover": "#B91C1C",
    "warn_bg": "#321D09",
    "warn_border": "#F59E0B",
    "warn_fg": "#FDE68A",
    "ok_fg": "#34D399",
    "info_fg": "#38BDF8",
    "err_fg": "#FCA5A5",
    "disabled_bg": "#141D2C",
    "disabled_fg": "#4F5F78",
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


def inspecionar_abas_pdc(caminho):
    """
    Analisa todas as abas do Excel e retorna:
    (lista_todas_abas, lista_resumo_pdc)
    onde lista_resumo_pdc contém dicts {'aba', 'qtd', 'equipe', 'data'} apenas das abas com lançamentos PDC.
    """
    wb = openpyxl.load_workbook(caminho, data_only=True)
    try:
        todas = list(wb.sheetnames)
        resumo_pdc = []
        for sname in todas:
            regs, eq, dt, eh_pdc = _ler_worksheet_pdc(
                wb[sname],
                usar_hifen_placa=True,
                usar_hora_pc=True,
                hora_padrao="",
            )
            if eh_pdc and regs:
                resumo_pdc.append({
                    "aba": sname,
                    "qtd": len(regs),
                    "equipe": eq,
                    "data": dt,
                })
        return todas, resumo_pdc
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

        km_ini_str = formatar_km(val_km_ini, val_dist_ini)
        km_fim_str = formatar_km(val_km_fim, val_dist_fim)
        comp_seg = calcular_comprimento_segmento_m(km_ini_str, km_fim_str)
        peso_pdc_str = formatar_decimal_br(val_peso, casas_max=2)

        registros.append({
            "Aba": ws.title,
            "Data": data_completa,
            "_hora_vazia": hora_vazia_na_pdc,
            "Producao": data_exec,
            "Km Inicial": km_ini_str,
            "Km Final": km_fim_str,
            "Comprimento (m)": formatar_decimal_br(float(comp_seg), casas_max=2) if comp_seg is not None else "",
            "Lado": formatar_lado(val_sent),
            "Faixa": formatar_faixa(val_faixa),
            "Placa": formatar_placa(val_placa, usar_hifen=usar_hifen_placa),
            "Romaneio": "",
            "Largura (m)": formatar_decimal_br(val_larg, casas_max=2),
            "Espessura (cm)": esp_cm_str,
            "Peso (t)": peso_pdc_str,
            "Peso PDC (t)": peso_pdc_str,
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
# COMPONENTES VISUAIS MODERNOS (BOTÕES, TOGGLE SWITCHES, PROGRESS BAR, CARDS)
# =============================================================================
class BotaoModerno(tk.Button):
    """Botão flat moderno com hover suave e estilo consistente quando desabilitado."""

    def __init__(
        self,
        parent,
        bg_normal,
        bg_hover,
        fg_normal="#FFFFFF",
        border_color=None,
        **kwargs,
    ):
        self._bg_normal = bg_normal
        self._bg_hover = bg_hover
        self._fg_normal = fg_normal
        self._border_color = border_color or bg_normal
        self._hover = False

        estado_inicial = kwargs.pop("state", "normal")
        kwargs.setdefault("font", ("Segoe UI", 8, "bold"))
        kwargs.setdefault("relief", "flat")
        kwargs.setdefault("bd", 0)
        kwargs.setdefault("padx", 10)
        kwargs.setdefault("pady", 4)
        kwargs.setdefault("cursor", "hand2")
        kwargs.setdefault("activebackground", bg_hover)
        kwargs.setdefault("activeforeground", fg_normal)
        kwargs.setdefault("highlightthickness", 1)

        super().__init__(
            parent,
            bg=bg_normal,
            fg=fg_normal,
            disabledforeground=CORES["disabled_fg"],
            highlightbackground=self._border_color,
            highlightcolor=self._border_color,
            state=estado_inicial,
            **kwargs,
        )

        self.bind("<Enter>", self._ao_entrar)
        self.bind("<Leave>", self._ao_sair)
        self._sincronizar_estilo()

    def _esta_desabilitado(self):
        return str(self.cget("state")) == "disabled"

    def _sincronizar_estilo(self):
        if self._esta_desabilitado():
            super().configure(
                bg=CORES["disabled_bg"],
                fg=CORES["disabled_fg"],
                highlightbackground=CORES["border"],
                cursor="arrow",
            )
        else:
            bg = self._bg_hover if self._hover else self._bg_normal
            super().configure(
                bg=bg,
                fg=self._fg_normal,
                highlightbackground=self._border_color,
                cursor="hand2",
            )

    def _ao_entrar(self, _e=None):
        self._hover = True
        self._sincronizar_estilo()

    def _ao_sair(self, _e=None):
        self._hover = False
        self._sincronizar_estilo()

    def definir_cores(self, bg_normal, bg_hover, fg_normal=None, border_color=None):
        self._bg_normal = bg_normal
        self._bg_hover = bg_hover
        if fg_normal is not None:
            self._fg_normal = fg_normal
        self._border_color = border_color or bg_normal
        super().configure(activebackground=bg_hover, activeforeground=self._fg_normal)
        self._sincronizar_estilo()

    def configure(self, cnf=None, **kw):
        res = super().configure(cnf, **kw)
        if kw and ("state" in kw):
            self._sincronizar_estilo()
        elif isinstance(cnf, dict) and "state" in cnf:
            self._sincronizar_estilo()
        return res

    config = configure


class ToggleSwitch(tk.Frame):
    """Switch pill compacto estilo dashboard web, vinculado a um tk.BooleanVar."""

    def __init__(self, parent, text, variable, command=None, bg=None, font=("Segoe UI", 8)):
        cor_bg = bg or CORES["bg_card"]
        super().__init__(parent, bg=cor_bg)
        self._var = variable
        self._command = command
        self._bg = cor_bg
        self._disabled = False

        self._canvas = tk.Canvas(
            self,
            width=28,
            height=14,
            bg=cor_bg,
            highlightthickness=0,
            bd=0,
            cursor="hand2",
        )
        self._canvas.pack(side="left", padx=(0, 7))

        self._label = tk.Label(
            self,
            text=text,
            bg=cor_bg,
            fg=CORES["fg_secondary"],
            font=font,
            anchor="w",
            cursor="hand2",
        )
        self._label.pack(side="left", fill="x", expand=True)

        self._canvas.bind("<Button-1>", self._alternar)
        self._label.bind("<Button-1>", self._alternar)
        self._var.trace_add("write", lambda *_a: self._desenhar())
        self._desenhar()

    def _alternar(self, _event=None):
        if self._disabled:
            return
        self._var.set(not bool(self._var.get()))
        if callable(self._command):
            self._command()

    def _desenhar(self):
        c = self._canvas
        if not c.winfo_exists():
            return
        c.delete("all")
        ligado = bool(self._var.get())
        if self._disabled:
            cor_trilha = CORES["disabled_bg"]
            cor_borda = CORES["border"]
            cor_bola = CORES["disabled_fg"]
            self._label.configure(fg=CORES["disabled_fg"], cursor="arrow")
            c.configure(cursor="arrow")
        elif ligado:
            cor_trilha = "#0EA5E9"
            cor_borda = "#38BDF8"
            cor_bola = "#FFFFFF"
            self._label.configure(fg=CORES["fg_text"], cursor="hand2")
            c.configure(cursor="hand2")
        else:
            cor_trilha = "#111927"
            cor_borda = CORES["border_strong"]
            cor_bola = "#64748B"
            self._label.configure(fg=CORES["fg_secondary"], cursor="hand2")
            c.configure(cursor="hand2")

        c.create_oval(1, 1, 13, 13, fill=cor_trilha, outline=cor_borda, width=1)
        c.create_oval(15, 1, 27, 13, fill=cor_trilha, outline=cor_borda, width=1)
        c.create_rectangle(7, 1, 21, 13, fill=cor_trilha, outline="")
        c.create_line(7, 1, 21, 1, fill=cor_borda, width=1)
        c.create_line(7, 13, 21, 13, fill=cor_borda, width=1)

        if ligado:
            c.create_oval(16, 2, 26, 12, fill=cor_bola, outline="")
        else:
            c.create_oval(2, 2, 12, 12, fill=cor_bola, outline="")

    def definir_estado(self, state):
        self._disabled = (str(state) == "disabled")
        self._desenhar()

    def definir_fundo(self, cor_bg):
        self._bg = cor_bg
        super().configure(bg=cor_bg)
        self._canvas.configure(bg=cor_bg)
        self._label.configure(bg=cor_bg)
        self._desenhar()


class BarraProgressoModerna(tk.Canvas):
    """Barra de progresso pill fina com cor ciano/esmeralda estilo dashboard moderno."""

    def __init__(self, parent, height=6, bg=None):
        cor_bg = bg or CORES["bg_card"]
        super().__init__(parent, height=height, bg=cor_bg, highlightthickness=0, bd=0)
        self._max = 1
        self._val = 0
        self._h = height
        self.bind("<Configure>", lambda _e: self._desenhar())

    def atualizar(self, atual, total):
        self._max = max(1, int(total))
        self._val = max(0, min(int(atual), self._max))
        self._desenhar()

    def _desenhar(self):
        if not self.winfo_exists():
            return
        w = max(20, self.winfo_width())
        h = self._h
        r = h // 2
        self.delete("all")

        self.create_oval(0, 0, h, h, fill=CORES["bg_input"], outline="")
        self.create_oval(w - h, 0, w, h, fill=CORES["bg_input"], outline="")
        self.create_rectangle(r, 0, w - r, h, fill=CORES["bg_input"], outline="")

        frac = self._val / self._max if self._max > 0 else 0.0
        if frac > 0:
            pw = max(h, int(w * frac))
            cor_fill = CORES["emerald"] if frac >= 1.0 else "#14B8A6"
            self.create_oval(0, 0, h, h, fill=cor_fill, outline="")
            self.create_oval(pw - h, 0, pw, h, fill=cor_fill, outline="")
            if pw > h:
                self.create_rectangle(r, 0, pw - r, h, fill=cor_fill, outline="")


def _parse_float_br(valor):
    if valor is None:
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    txt = str(valor).strip()
    if not txt:
        return 0.0
    if "," in txt and "." in txt:
        txt = txt.replace(".", "").replace(",", ".")
    elif "," in txt:
        txt = txt.replace(",", ".")
    try:
        return float(txt)
    except Exception:
        return 0.0


def _formatar_peso_total_br(valor):
    return f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".") + " t"


def _calcular_peso_total_sem_repeticao(registros):
    """
    Soma o peso (t) dos lançamentos considerando cada caminhão (placa) apenas uma vez.
    - Placas iguais (mesmo com diferença de hífen/espaço/maiúsculas) só entram na soma
      na primeira ocorrência com peso > 0.
    - Registros sem placa informada têm seu peso somado normalmente.
    Retorna (soma_peso, qtd_placas_unicas).
    """
    soma_peso = 0.0
    placas_vistas = set()
    placas_pesadas = set()

    for r in registros:
        peso = _parse_float_br(r.get("Peso (t)", ""))
        placa_norm = normalizar_chave(r.get("Placa", ""))

        if placa_norm:
            placas_vistas.add(placa_norm)
            if placa_norm in placas_pesadas:
                continue
            if peso > 0:
                soma_peso += peso
                placas_pesadas.add(placa_norm)
        else:
            soma_peso += peso

    return soma_peso, len(placas_vistas)


# =============================================================================
# MODAL VISUALIZADOR DO HISTÓRICO DE EXECUÇÕES (ESTILO DASHBOARD MODERNO)
# =============================================================================
class DialogHistoricoExecucoes(tk.Toplevel):
    def __init__(self, parent_widget):
        top = parent_widget.winfo_toplevel()
        super().__init__(top)
        self.title("Histórico de Execuções — Apontamento Auto PDC")
        self.configure(bg=CORES["bg_main"])
        self.transient(top)

        sw = max(860, self.winfo_screenwidth())
        sh = max(560, self.winfo_screenheight())
        w = min(1200, int(sw * 0.90))
        h = min(660, int(sh * 0.82))
        x = max(12, (sw - w) // 2)
        y = max(12, (sh - h) // 2 - 20)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(780, 440)
        aplicar_barra_titulo_escura_windows(self)

        self._dados = []
        self.var_busca = tk.StringVar(self, value="")
        self.var_resumo = tk.StringVar(self, value="")
        self.var_kpi_exec = tk.StringVar(self, value="0")
        self.var_kpi_itens = tk.StringVar(self, value="0")
        self.var_kpi_ok = tk.StringVar(self, value="0")

        self._montar()
        self._carregar()

    def _montar(self):
        topo = tk.Frame(self, bg=CORES["bg_header"], padx=14, pady=10)
        topo.pack(fill="x")

        tk.Label(
            topo,
            text="🕒",
            bg=CORES["accent_soft"],
            fg=CORES["cyan"],
            font=("Segoe UI", 12),
            padx=8,
            pady=3,
            highlightbackground=CORES["border_strong"],
            highlightthickness=1,
        ).pack(side="left", padx=(0, 10))

        bloco_t = tk.Frame(topo, bg=CORES["bg_header"])
        bloco_t.pack(side="left", fill="x", expand=True)
        tk.Label(
            bloco_t,
            text="HISTÓRICO DE EXECUÇÕES",
            bg=CORES["bg_header"],
            fg=CORES["fg_text"],
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w")
        tk.Label(
            bloco_t,
            text="Auditoria automática por usuário da Central, planilha, aba, projeto e tempo",
            bg=CORES["bg_header"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 8),
        ).pack(anchor="w")

        BotaoModerno(
            topo,
            text="↻  Atualizar",
            bg_normal=CORES["bg_subtle"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            command=self._carregar,
        ).pack(side="right")

        tk.Frame(self, bg=CORES["border"], height=1).pack(fill="x")

        corpo = tk.Frame(self, bg=CORES["bg_main"], padx=12, pady=10)
        corpo.pack(fill="both", expand=True)

        barra_topo = tk.Frame(corpo, bg=CORES["bg_main"])
        barra_topo.pack(fill="x", pady=(0, 8))

        for titulo, var_kpi, cor_val in (
            ("EXECUÇÕES", self.var_kpi_exec, CORES["fg_text"]),
            ("CONCLUÍDAS", self.var_kpi_ok, CORES["emerald"]),
            ("ITENS PROCESSADOS", self.var_kpi_itens, CORES["cyan"]),
        ):
            card_k = tk.Frame(
                barra_topo,
                bg=CORES["bg_card"],
                highlightbackground=CORES["border"],
                highlightthickness=1,
                padx=12,
                pady=5,
            )
            card_k.pack(side="left", padx=(0, 8))
            tk.Label(
                card_k,
                text=titulo,
                bg=CORES["bg_card"],
                fg=CORES["fg_muted"],
                font=("Segoe UI", 7, "bold"),
            ).pack(anchor="w")
            tk.Label(
                card_k,
                textvariable=var_kpi,
                bg=CORES["bg_card"],
                fg=cor_val,
                font=("Segoe UI", 11, "bold"),
            ).pack(anchor="w")

        box_busca = tk.Frame(
            barra_topo,
            bg=CORES["bg_card"],
            highlightbackground=CORES["border"],
            highlightthickness=1,
            padx=10,
            pady=5,
        )
        box_busca.pack(side="left", fill="both", expand=True, padx=(2, 8))
        tk.Label(
            box_busca,
            text="🔍  FILTRAR POR USUÁRIO, PROJETO, PLANILHA OU STATUS",
            bg=CORES["bg_card"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 7, "bold"),
        ).pack(anchor="w")
        ent = ttk.Entry(box_busca, textvariable=self.var_busca, style="Apont.TEntry")
        ent.pack(fill="x", pady=(2, 0))
        ent.bind("<KeyRelease>", lambda _e: self._filtrar())

        acoes_csv = tk.Frame(barra_topo, bg=CORES["bg_main"])
        acoes_csv.pack(side="right", fill="y")
        BotaoModerno(
            acoes_csv,
            text="📊  Abrir no Excel",
            bg_normal=CORES["accent"],
            bg_hover=CORES["accent_hover"],
            border_color=CORES["accent_border"],
            command=self._abrir_csv,
            pady=9,
        ).pack(side="left", padx=(0, 6))
        BotaoModerno(
            acoes_csv,
            text="📂  Pasta",
            bg_normal=CORES["bg_subtle"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            command=self._abrir_pasta,
            pady=9,
        ).pack(side="left")

        card_tv = tk.Frame(
            corpo,
            bg=CORES["bg_card"],
            highlightbackground=CORES["border"],
            highlightthickness=1,
            padx=6,
            pady=6,
        )
        card_tv.pack(fill="both", expand=True)

        box_tv = tk.Frame(card_tv, bg=CORES["bg_card"])
        box_tv.pack(fill="both", expand=True)

        cols = ("inicio", "usuario", "cargo", "planilha", "aba", "projeto", "modo", "itens", "duracao", "status", "detalhes")
        self.tv = ttk.Treeview(box_tv, columns=cols, show="headings", style="Apont.Treeview")

        defs = (
            ("inicio", "Início", 130, "center"),
            ("usuario", "Usuário", 155, "w"),
            ("cargo", "Cargo", 68, "center"),
            ("planilha", "Planilha", 150, "w"),
            ("aba", "Aba", 85, "center"),
            ("projeto", "Projeto", 105, "w"),
            ("modo", "Modo", 95, "center"),
            ("itens", "Itens", 62, "center"),
            ("duracao", "Tempo", 58, "center"),
            ("status", "Status", 120, "center"),
            ("detalhes", "Detalhes", 220, "w"),
        )
        for cid, titulo, larg, anc in defs:
            self.tv.heading(cid, text=titulo)
            self.tv.column(cid, width=larg, anchor=anc, minwidth=46)

        self.tv.tag_configure("ok", foreground=CORES["ok_fg"])
        self.tv.tag_configure("aviso", foreground=CORES["warn_fg"])
        self.tv.tag_configure("erro", foreground=CORES["err_fg"])

        sy = ttk.Scrollbar(box_tv, orient="vertical", command=self.tv.yview, style="Apont.Vertical.TScrollbar")
        sx = ttk.Scrollbar(card_tv, orient="horizontal", command=self.tv.xview, style="Apont.Horizontal.TScrollbar")
        self.tv.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        self.tv.pack(side="left", fill="both", expand=True)
        sy.pack(side="right", fill="y")
        sx.pack(fill="x", pady=(3, 0))

        rodape = tk.Frame(corpo, bg=CORES["bg_main"], pady=6)
        rodape.pack(fill="x")
        tk.Label(
            rodape,
            textvariable=self.var_resumo,
            bg=CORES["bg_main"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 8),
        ).pack(side="left")
        BotaoModerno(
            rodape,
            text="Fechar",
            bg_normal=CORES["bg_subtle"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            command=self.destroy,
            padx=16,
        ).pack(side="right")

    def _carregar(self):
        self._dados = carregar_historico_execucoes(limite=500)
        self._filtrar()

    def _filtrar(self):
        termo = remover_acentos(self.var_busca.get().strip()).lower()
        for item in self.tv.get_children():
            self.tv.delete(item)

        exibidos = 0
        concluidas = 0
        soma_itens = 0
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
                concluidas += 1
            elif "erro" in st_low or "emerg" in st_low:
                tag = ("erro",)
            else:
                tag = ("aviso",)

            concl = r.get("itens_concluidos", "0")
            prev = r.get("total_previsto", "0")
            dur = r.get("duracao_seg", "0")
            try:
                soma_itens += int(float(concl))
            except Exception:
                pass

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

        self.var_kpi_exec.set(str(exibidos))
        self.var_kpi_ok.set(str(concluidas))
        self.var_kpi_itens.set(str(soma_itens))
        caminho = obter_caminho_historico_csv()
        self.var_resumo.set(f"{exibidos} registro(s) exibido(s)  •  Arquivo CSV: {caminho}")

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
# MODAL CONFIGURAÇÃO DE PROJETO INDIVIDUAL POR ABA (MODO AUTOMÁTICO MULTIABAS)
# =============================================================================
class DialogProjetosPorAba(tk.Toplevel):
    def __init__(
        self,
        parent_widget,
        resumo_abas,
        projetos_iniciais,
        callback_salvar,
        mostrar_botao_juntar=True,
        densidades_projetos=None,
    ):
        top = parent_widget.winfo_toplevel()
        super().__init__(top)
        self.title("Projetos Individuais por Aba — Apontamento Auto PDC")
        self.configure(bg=CORES["bg_main"])
        self.transient(top)
        self.grab_set()

        self._resumo_abas = list(resumo_abas)
        self._projetos_iniciais = dict(projetos_iniciais or {})
        self._callback_salvar = callback_salvar
        self._mostrar_botao_juntar = bool(mostrar_botao_juntar)
        self._densidades_projetos = dict(densidades_projetos) if densidades_projetos else carregar_densidades_projetos()

        self._vars_por_aba = {}
        self._pills_por_aba = {}
        self._entries_ordem = []
        self.var_lote = tk.StringVar(self, value="")
        self.var_resumo = tk.StringVar(self, value="")

        sw = max(820, self.winfo_screenwidth())
        sh = max(560, self.winfo_screenheight())
        w = min(760, int(sw * 0.85))
        alt_calc = min(620, max(350, 220 + len(self._resumo_abas) * 42))
        h = min(alt_calc, int(sh * 0.82))
        x = max(12, (sw - w) // 2)
        y = max(12, (sh - h) // 2 - 20)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(600, 320)
        aplicar_barra_titulo_escura_windows(self)

        self._montar()
        self._atualizar_status_geral()
        if self._entries_ordem:
            self._entries_ordem[0].focus_set()
            self._entries_ordem[0].select_range(0, "end")

    def _montar(self):
        topo = tk.Frame(self, bg=CORES["bg_header"], padx=14, pady=10)
        topo.pack(fill="x")

        tk.Label(
            topo,
            text="📋",
            bg=CORES["accent_soft"],
            fg=CORES["cyan"],
            font=("Segoe UI", 12),
            padx=8,
            pady=3,
            highlightbackground=CORES["border_strong"],
            highlightthickness=1,
        ).pack(side="left", padx=(0, 10))

        bloco_t = tk.Frame(topo, bg=CORES["bg_header"])
        bloco_t.pack(side="left", fill="x", expand=True)
        tk.Label(
            bloco_t,
            text="PROJETO INDIVIDUAL POR ABA",
            bg=CORES["bg_header"],
            fg=CORES["fg_text"],
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w")
        tk.Label(
            bloco_t,
            text="Defina o Projeto / Produto de cada aba PDC — usado automaticamente ao rodar todas as abas juntas",
            bg=CORES["bg_header"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 8),
        ).pack(anchor="w")

        tk.Frame(self, bg=CORES["border"], height=1).pack(fill="x")

        corpo = tk.Frame(self, bg=CORES["bg_main"], padx=12, pady=10)
        corpo.pack(fill="both", expand=True)

        # Barra de preenchimento rápido em lote
        barra_lote = tk.Frame(
            corpo,
            bg=CORES["bg_card"],
            highlightbackground=CORES["border"],
            highlightthickness=1,
            padx=10,
            pady=7,
        )
        barra_lote.pack(fill="x", pady=(0, 8))

        tk.Label(
            barra_lote,
            text="Preenchimento rápido:",
            bg=CORES["bg_card"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left", padx=(0, 6))

        ent_lote = ttk.Entry(barra_lote, textvariable=self.var_lote, width=20, style="Apont.TEntry")
        ent_lote.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ent_lote.bind("<Return>", lambda _e: self._aplicar_em_vazias())

        BotaoModerno(
            barra_lote,
            text="Aplicar em vazias",
            bg_normal=CORES["accent_soft"],
            bg_hover=CORES["accent"],
            fg_normal=CORES["cyan"],
            border_color=CORES["accent_border"],
            font=("Segoe UI", 8, "bold"),
            padx=9,
            pady=3,
            command=self._aplicar_em_vazias,
        ).pack(side="left", padx=(0, 5))

        BotaoModerno(
            barra_lote,
            text="Aplicar em todas",
            bg_normal=CORES["bg_card_elev"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            font=("Segoe UI", 8, "bold"),
            padx=9,
            pady=3,
            command=self._aplicar_em_todas,
        ).pack(side="left", padx=(0, 5))

        BotaoModerno(
            barra_lote,
            text="Limpar",
            bg_normal=CORES["brand_red_soft"],
            bg_hover=CORES["danger"],
            fg_normal=CORES["err_fg"],
            border_color=CORES["brand_red_border"],
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=3,
            command=self._limpar_todos,
        ).pack(side="left")

        # Card scrollável com a lista de abas
        card_lista = tk.Frame(
            corpo,
            bg=CORES["bg_card"],
            highlightbackground=CORES["border"],
            highlightthickness=1,
            padx=8,
            pady=6,
        )
        card_lista.pack(fill="both", expand=True)

        # Cabeçalho das colunas
        hdr_cols = tk.Frame(card_lista, bg=CORES["bg_card_elev"], padx=8, pady=5)
        hdr_cols.pack(fill="x", pady=(0, 4))
        tk.Label(hdr_cols, text="#", width=3, bg=CORES["bg_card_elev"], fg=CORES["fg_muted"], font=("Segoe UI", 8, "bold"), anchor="w").pack(side="left")
        tk.Label(hdr_cols, text="ABA DA PLANILHA", width=24, bg=CORES["bg_card_elev"], fg=CORES["fg_text"], font=("Segoe UI", 8, "bold"), anchor="w").pack(side="left")
        tk.Label(hdr_cols, text="PROJETO / PRODUTO INDIVIDUAL", bg=CORES["bg_card_elev"], fg=CORES["cyan"], font=("Segoe UI", 8, "bold"), anchor="w").pack(side="left", fill="x", expand=True, padx=(6, 6))
        tk.Label(hdr_cols, text="STATUS", width=11, bg=CORES["bg_card_elev"], fg=CORES["fg_muted"], font=("Segoe UI", 8, "bold"), anchor="center").pack(side="right")

        wrap_scroll = tk.Frame(card_lista, bg=CORES["bg_card"])
        wrap_scroll.pack(fill="both", expand=True)

        self._canvas = tk.Canvas(wrap_scroll, bg=CORES["bg_card"], highlightthickness=0, bd=0)
        sy = ttk.Scrollbar(wrap_scroll, orient="vertical", command=self._canvas.yview, style="Apont.Vertical.TScrollbar")
        self._canvas.configure(yscrollcommand=sy.set)
        self._canvas.pack(side="left", fill="both", expand=True)
        sy.pack(side="right", fill="y")

        self._inner = tk.Frame(self._canvas, bg=CORES["bg_card"])
        self._win_id = self._canvas.create_window((0, 0), window=self._inner, anchor="nw")
        self._inner.bind("<Configure>", lambda _e: self._canvas.configure(scrollregion=self._canvas.bbox("all")))
        self._canvas.bind("<Configure>", lambda e: self._canvas.itemconfigure(self._win_id, width=e.width))

        for idx, info in enumerate(self._resumo_abas):
            aba = info["aba"]
            qtd = info.get("qtd", 0)
            eq = info.get("equipe", "") or "—"
            bg_row = CORES["bg_card"] if idx % 2 == 0 else CORES["bg_zebra"]

            row = tk.Frame(self._inner, bg=bg_row, padx=8, pady=5)
            row.pack(fill="x", pady=1)

            tk.Label(
                row,
                text=f"{idx + 1}",
                width=3,
                bg=bg_row,
                fg=CORES["cyan"],
                font=("Segoe UI", 8, "bold"),
                anchor="w",
            ).pack(side="left")

            bloco_aba = tk.Frame(row, bg=bg_row, width=190)
            bloco_aba.pack(side="left", fill="y")
            bloco_aba.pack_propagate(False)

            tk.Label(
                bloco_aba,
                text=aba,
                bg=bg_row,
                fg=CORES["fg_text"],
                font=("Segoe UI", 8, "bold"),
                anchor="w",
            ).pack(fill="x")
            tk.Label(
                bloco_aba,
                text=f"{qtd} lançamento(s) • Eq: {eq}",
                bg=bg_row,
                fg=CORES["fg_muted"],
                font=("Segoe UI", 7),
                anchor="w",
            ).pack(fill="x")

            var_p = tk.StringVar(self, value=self._projetos_iniciais.get(aba, ""))
            self._vars_por_aba[aba] = var_p

            ent = ttk.Entry(row, textvariable=var_p, style="Apont.TEntry")
            ent.pack(side="left", fill="x", expand=True, padx=(6, 8))
            self._entries_ordem.append(ent)

            pill = tk.Label(
                row,
                text="⚠ Vazio",
                width=11,
                bg=CORES["warn_bg"],
                fg=CORES["warn_fg"],
                font=("Segoe UI", 7, "bold"),
                pady=3,
                highlightbackground=CORES["warn_border"],
                highlightthickness=1,
            )
            pill.pack(side="right")
            self._pills_por_aba[aba] = pill

            var_p.trace_add("write", lambda *_a, a=aba: self._atualizar_linha(a))
            ent.bind("<Return>", lambda _e, i=idx: self._avancar_foco(i))
            self._atualizar_linha(aba)

        # Rodapé com ações
        rodape = tk.Frame(corpo, bg=CORES["bg_main"], pady=8)
        rodape.pack(fill="x")

        tk.Label(
            rodape,
            textvariable=self.var_resumo,
            bg=CORES["bg_main"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")

        BotaoModerno(
            rodape,
            text="Cancelar",
            bg_normal=CORES["bg_subtle"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            padx=12,
            pady=5,
            command=self.destroy,
        ).pack(side="right")

        BotaoModerno(
            rodape,
            text="✓  Salvar Projetos",
            bg_normal="#0EA5E9",
            bg_hover="#0284C7",
            fg_normal="#FFFFFF",
            border_color="#38BDF8",
            padx=14,
            pady=5,
            command=lambda: self._confirmar(ativar_todas=False),
        ).pack(side="right", padx=(0, 6))

        if self._mostrar_botao_juntar and len(self._resumo_abas) > 1:
            BotaoModerno(
                rodape,
                text="⚡  Salvar e Juntar Todas as Abas",
                bg_normal=CORES["emerald"],
                bg_hover=CORES["emerald_hover"],
                fg_normal="#FFFFFF",
                border_color="#34D399",
                padx=14,
                pady=5,
                command=lambda: self._confirmar(ativar_todas=True),
            ).pack(side="right", padx=(0, 6))

    def _avancar_foco(self, idx_atual):
        if idx_atual + 1 < len(self._entries_ordem):
            prox = self._entries_ordem[idx_atual + 1]
            prox.focus_set()
            prox.select_range(0, "end")
        else:
            self._confirmar(ativar_todas=False)

    def _atualizar_linha(self, aba):
        pill = self._pills_por_aba.get(aba)
        if not pill or not pill.winfo_exists():
            return
        val = self._vars_por_aba[aba].get().strip()
        if val:
            _, dens = obter_densidade_projeto(val, self._densidades_projetos)
            if dens:
                dens_br = f"{dens:.3f}".replace(".", ",")
                pill.configure(
                    text=f"✓ d={dens_br}",
                    bg=CORES["emerald_bg"],
                    fg=CORES["ok_fg"],
                    highlightbackground=CORES["emerald_border"],
                )
            else:
                pill.configure(
                    text="✓ s/ dens.",
                    bg=CORES["accent_soft"],
                    fg=CORES["info_fg"],
                    highlightbackground=CORES["accent_border"],
                )
        else:
            pill.configure(
                text="⚠ Em branco",
                bg=CORES["warn_bg"],
                fg=CORES["warn_fg"],
                highlightbackground=CORES["warn_border"],
            )
        self._atualizar_status_geral()

    def _atualizar_status_geral(self):
        tot = len(self._resumo_abas)
        def_count = sum(1 for v in self._vars_por_aba.values() if v.get().strip())
        self.var_resumo.set(f"{def_count} de {tot} aba(s) com projeto definido")

    def _aplicar_em_vazias(self):
        val = self.var_lote.get().strip()
        if not val:
            return
        for aba, var in self._vars_por_aba.items():
            if not var.get().strip():
                var.set(val)

    def _aplicar_em_todas(self):
        val = self.var_lote.get().strip()
        if not val:
            return
        for aba, var in self._vars_por_aba.items():
            var.set(val)

    def _limpar_todos(self):
        for var in self._vars_por_aba.values():
            var.set("")

    def _confirmar(self, ativar_todas=False):
        mapa = {aba: var.get().strip() for aba, var in self._vars_por_aba.items()}
        self.destroy()
        if callable(self._callback_salvar):
            self._callback_salvar(mapa, ativar_todas)


# =============================================================================
# MODAL GERENCIADOR DE DENSIDADES POR PROJETO (CÁLCULO DE PESO POR SEGMENTO)
# =============================================================================
class DialogDensidadesProjetos(tk.Toplevel):
    def __init__(self, parent_widget, densidades_atuais, callback_salvar):
        top = parent_widget.winfo_toplevel()
        super().__init__(top)
        self.title("Densidades por Projeto — Cálculo de Peso por Segmento")
        self.configure(bg=CORES["bg_main"])
        self.transient(top)
        self.grab_set()

        self._mapa = {k: dict(v) for k, v in (densidades_atuais or carregar_densidades_projetos()).items()}
        self._callback_salvar = callback_salvar

        self.var_cod = tk.StringVar(self, value="")
        self.var_dens = tk.StringVar(self, value="")
        self.var_desc = tk.StringVar(self, value="")
        self.var_info = tk.StringVar(self, value="Fórmula: Comp.(m) × Larg.(m) × (Esp.(cm)/100) × Densidade (g/cm³)")

        sw = max(820, self.winfo_screenwidth())
        sh = max(560, self.winfo_screenheight())
        w = min(680, int(sw * 0.80))
        h = min(470, int(sh * 0.75))
        x = max(12, (sw - w) // 2)
        y = max(12, (sh - h) // 2 - 20)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(560, 380)
        aplicar_barra_titulo_escura_windows(self)

        self._montar()
        self._atualizar_lista()

    def _montar(self):
        topo = tk.Frame(self, bg=CORES["bg_header"], padx=14, pady=10)
        topo.pack(fill="x")

        tk.Label(
            topo,
            text="⚖",
            bg=CORES["accent_soft"],
            fg=CORES["cyan"],
            font=("Segoe UI", 12, "bold"),
            padx=8,
            pady=3,
            highlightbackground=CORES["border_strong"],
            highlightthickness=1,
        ).pack(side="left", padx=(0, 10))

        bloco_t = tk.Frame(topo, bg=CORES["bg_header"])
        bloco_t.pack(side="left", fill="x", expand=True)
        tk.Label(
            bloco_t,
            text="DENSIDADES DOS PROJETOS (TRAÇOS)",
            bg=CORES["bg_header"],
            fg=CORES["fg_text"],
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w")
        tk.Label(
            bloco_t,
            textvariable=self.var_info,
            bg=CORES["bg_header"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 8),
        ).pack(anchor="w")

        tk.Frame(self, bg=CORES["border"], height=1).pack(fill="x")

        corpo = tk.Frame(self, bg=CORES["bg_main"], padx=12, pady=10)
        corpo.pack(fill="both", expand=True)

        # Formulário compacto para adicionar / editar projeto
        card_form = tk.Frame(
            corpo,
            bg=CORES["bg_card"],
            highlightbackground=CORES["border"],
            highlightthickness=1,
            padx=10,
            pady=8,
        )
        card_form.pack(fill="x", pady=(0, 8))

        g = tk.Frame(card_form, bg=CORES["bg_card"])
        g.pack(fill="x")

        tk.Label(g, text="Código:", bg=CORES["bg_card"], fg=CORES["fg_muted"], font=("Segoe UI", 8, "bold")).pack(
            side="left", padx=(0, 4)
        )
        self.ent_cod = ttk.Entry(g, textvariable=self.var_cod, width=8, style="Apont.TEntry")
        self.ent_cod.pack(side="left", padx=(0, 8))

        tk.Label(g, text="Densidade (g/cm³):", bg=CORES["bg_card"], fg=CORES["fg_muted"], font=("Segoe UI", 8, "bold")).pack(
            side="left", padx=(0, 4)
        )
        self.ent_dens = ttk.Entry(g, textvariable=self.var_dens, width=9, style="Apont.TEntry")
        self.ent_dens.pack(side="left", padx=(0, 8))

        tk.Label(g, text="Faixa / Mistura:", bg=CORES["bg_card"], fg=CORES["fg_muted"], font=("Segoe UI", 8, "bold")).pack(
            side="left", padx=(0, 4)
        )
        self.ent_desc = ttk.Entry(g, textvariable=self.var_desc, style="Apont.TEntry")
        self.ent_desc.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.ent_desc.bind("<Return>", lambda _e: self._adicionar_ou_atualizar())
        self.ent_dens.bind("<Return>", lambda _e: self._adicionar_ou_atualizar())

        BotaoModerno(
            g,
            text="+ Salvar",
            bg_normal="#0EA5E9",
            bg_hover="#0284C7",
            fg_normal="#FFFFFF",
            border_color="#38BDF8",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=3,
            command=self._adicionar_ou_atualizar,
        ).pack(side="right")

        # Tabela dos projetos cadastrados
        card_tv = tk.Frame(
            corpo,
            bg=CORES["bg_card"],
            highlightbackground=CORES["border"],
            highlightthickness=1,
            padx=6,
            pady=6,
        )
        card_tv.pack(fill="both", expand=True)

        self.tv = ttk.Treeview(
            card_tv,
            columns=("codigo", "densidade", "descricao"),
            show="headings",
            style="Apont.Treeview",
        )
        self.tv.heading("codigo", text="Projeto")
        self.tv.heading("densidade", text="Densidade (g/cm³)")
        self.tv.heading("descricao", text="Faixa / Mistura")
        self.tv.column("codigo", width=90, anchor="center")
        self.tv.column("densidade", width=130, anchor="center")
        self.tv.column("descricao", width=360, anchor="w")

        sy = ttk.Scrollbar(card_tv, orient="vertical", command=self.tv.yview, style="Apont.Vertical.TScrollbar")
        self.tv.configure(yscrollcommand=sy.set)
        self.tv.pack(side="left", fill="both", expand=True)
        sy.pack(side="right", fill="y")
        self.tv.bind("<<TreeviewSelect>>", self._ao_selecionar)

        # Rodapé
        rodape = tk.Frame(corpo, bg=CORES["bg_main"], pady=8)
        rodape.pack(fill="x")

        BotaoModerno(
            rodape,
            text="✕ Remover Selecionado",
            bg_normal=CORES["brand_red_soft"],
            bg_hover=CORES["danger"],
            fg_normal=CORES["err_fg"],
            border_color=CORES["brand_red_border"],
            padx=10,
            pady=4,
            command=self._remover_selecionado,
        ).pack(side="left", padx=(0, 6))

        BotaoModerno(
            rodape,
            text="↻ Restaurar Padrões",
            bg_normal=CORES["bg_subtle"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            padx=10,
            pady=4,
            command=self._restaurar_padroes,
        ).pack(side="left")

        BotaoModerno(
            rodape,
            text="Cancelar",
            bg_normal=CORES["bg_subtle"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            padx=12,
            pady=4,
            command=self.destroy,
        ).pack(side="right")

        BotaoModerno(
            rodape,
            text="✓  Aplicar e Fechar",
            bg_normal=CORES["emerald"],
            bg_hover=CORES["emerald_hover"],
            fg_normal="#FFFFFF",
            border_color="#34D399",
            padx=14,
            pady=4,
            command=self._confirmar,
        ).pack(side="right", padx=(0, 6))

    def _atualizar_lista(self):
        for item in self.tv.get_children():
            self.tv.delete(item)
        for cod in sorted(self._mapa.keys()):
            info = self._mapa[cod]
            dens_str = f"{float(info['densidade']):.3f}".replace(".", ",")
            self.tv.insert("", "end", iid=cod, values=(cod, dens_str, info.get("descricao", "")))

    def _ao_selecionar(self, _e=None):
        sel = self.tv.selection()
        if not sel:
            return
        cod = sel[0]
        info = self._mapa.get(cod)
        if not info:
            return
        self.var_cod.set(cod)
        self.var_dens.set(f"{float(info['densidade']):.3f}".replace(".", ","))
        self.var_desc.set(info.get("descricao", ""))

    def _adicionar_ou_atualizar(self):
        cod = self.var_cod.get().strip().upper()
        dens_d = _to_decimal_br(self.var_dens.get().strip())
        desc = self.var_desc.get().strip()
        if not cod:
            messagebox.showwarning("Código obrigatório", "Informe o código do projeto (ex.: 915).", parent=self)
            return
        if dens_d is None or dens_d <= 0 or dens_d > Decimal("10"):
            messagebox.showwarning(
                "Densidade inválida", "Informe uma densidade válida em g/cm³ (ex.: 2,470).", parent=self
            )
            return
        self._mapa[cod] = {"densidade": float(dens_d.quantize(Decimal("0.0001"))), "descricao": desc}
        self._atualizar_lista()
        if self.tv.exists(cod):
            self.tv.selection_set(cod)
            self.tv.see(cod)

    def _remover_selecionado(self):
        sel = self.tv.selection()
        if not sel:
            return
        cod = sel[0]
        if cod in self._mapa:
            del self._mapa[cod]
            self._atualizar_lista()
            self.var_cod.set("")
            self.var_dens.set("")
            self.var_desc.set("")

    def _restaurar_padroes(self):
        self._mapa = {k: dict(v) for k, v in DENSIDADES_PROJETOS_PADRAO.items()}
        self._atualizar_lista()

    def _confirmar(self):
        ok, info = salvar_densidades_projetos(self._mapa)
        if not ok:
            messagebox.showwarning("Aviso ao salvar", f"Aplicado na sessão, mas não foi possível salvar JSON:\n{info}", parent=self)
        mapa_copia = {k: dict(v) for k, v in self._mapa.items()}
        self.destroy()
        if callable(self._callback_salvar):
            self._callback_salvar(mapa_copia)

# =============================================================================
# INTERFACE GRÁFICA COMPACTA & MODERNA (TUDO NA TELA SEM ROLAGEM + TABELA AMPLA)
# =============================================================================
class AppAutomacaoPDC:
    def __init__(self, root, voltar_menu_callback=None):
        self.root = root
        self.voltar_menu_callback = voltar_menu_callback
        self._standalone = isinstance(root, tk.Tk)
        self._fechado = False
        self._usuario_info = obter_usuario_central_atual()
        self._secao_ativa = "config"
        self._filtro_placeholder_ativo = True
        self._after_relogio_id = None
        self._after_focus_id = None

        self.root.title("APONTAMENTO AUTO PDC — Central Modular de Ferramentas")
        self.root.configure(bg=CORES["bg_main"])

        if self._standalone:
            larg_tela = self.root.winfo_screenwidth()
            alt_tela = self.root.winfo_screenheight()
            larg = min(1420, max(1120, larg_tela - 36))
            alt = min(840, max(670, alt_tela - 68))
            pos_x = max(0, (larg_tela - larg) // 2)
            pos_y = max(0, (alt_tela - alt) // 2 - 15)
            self.root.geometry(f"{larg}x{alt}+{pos_x}+{pos_y}")
            self.root.minsize(1040, 640)

        self._configurar_tema_escuro()
        if self._standalone:
            aplicar_barra_titulo_escura_windows(self.root)

        self.registros = []
        self.caminho_atual = None
        self.abas_disponiveis = []
        self.resumo_abas_pdc = []
        self.projetos_por_aba = {}
        self.projeto_padrao_todas_abas = ""
        self._ultima_aba_individual = ""
        self._atualizando_campo_projeto = False
        self._sincronizando_todas_abas = False
        self._equipe_auto_carregada = ""
        self._mapa_sep_aba = {}
        self._aba_para_sep_iid = {}
        self._aba_ativa_tabela = ""
        self._editor_inline_proj = None
        self.romaneios_salvos = {}
        self.indices_selecionados = []
        self.projeto_confirmado_nesta_aba = False

        self.pos_novo = None
        self.pos_salvar = None
        self.pos_data = None

        self.usuario_header_var = tk.StringVar(self.root, value=self._texto_badge_usuario(self._usuario_info))
        self.caminho_arquivo = tk.StringVar(self.root, value="Selecionar planilha PDC (.xlsx)...")
        self.aba_selecionada = tk.StringVar(self.root, value="")
        self.info_arquivo = tk.StringVar(self.root, value="0 lançamentos • Equipe: —")
        self.relogio_rodape_var = tk.StringVar(self.root, value=datetime.now().strftime("🕒 %H:%M:%S"))
        self.var_filtro_tabela = tk.StringVar(self.root, value="")

        # KPIs compactos da faixa superior direita
        self.kpi_lancamentos_var = tk.StringVar(self.root, value="0")
        self.kpi_lancamentos_sub_var = tk.StringVar(self.root, value="Aba: —")
        self.kpi_peso_var = tk.StringVar(self.root, value="0,00 t")
        self.kpi_peso_sub_var = tk.StringVar(self.root, value="0 placas")
        self.kpi_romaneios_var = tk.StringVar(self.root, value="0 / 0")
        self.kpi_romaneios_sub_var = tk.StringVar(self.root, value="Aguardando")
        self.kpi_progresso_pct_var = tk.StringVar(self.root, value="0%")
        self.kpi_progresso_sub_var = tk.StringVar(self.root, value="0/0 itens")
        self.kpi_progresso_estado_var = tk.StringVar(self.root, value="Pronto")

        self.usar_hora_pc = tk.BooleanVar(self.root, value=True)
        self.hora_padrao = tk.StringVar(self.root, value=datetime.now().strftime("%H:%M:%S"))

        self.modo_operacao = tk.StringVar(self.root, value="automatico")
        self.desc_modo = tk.StringVar(self.root, value="")
        self.salvar_no_semiauto = tk.BooleanVar(self.root, value=False)
        self.pausar_romaneio_vazio = tk.BooleanVar(self.root, value=True)
        self.verificar_janela_automatico = tk.BooleanVar(self.root, value=True)
        self.processar_todas_abas_auto = tk.BooleanVar(self.root, value=False)
        self.iniciar_ao_clicar_data = tk.BooleanVar(self.root, value=True)
        self.clicar_data_proximos = tk.BooleanVar(self.root, value=True)
        self.status_execucao = tk.StringVar(
            self.root, value="Pronto — selecione a planilha PDC e confira o Projeto."
        )

        self.item_romaneio_label = tk.StringVar(self.root, value="Nenhum item")
        self.valor_romaneio_edit = tk.StringVar(self.root, value="")
        self.romaneio_sequencial = tk.BooleanVar(self.root, value=False)

        self.lbl_aba_proj_tabela = tk.StringVar(self.root, value="Aba: —")
        self.var_proj_aba_tabela = tk.StringVar(self.root, value="")

        self.densidades_projetos = carregar_densidades_projetos()
        self.usar_peso_calculado = tk.BooleanVar(self.root, value=True)

        self.produto_fixo = tk.StringVar(self.root, value="")
        self.lembrar_projeto = tk.BooleanVar(self.root, value=True)
        self.produto_fixo.trace_add("write", self._ao_editar_projeto)

        self.equipe_fixa = tk.StringVar(self.root, value="")
        self.espera_inicial = tk.IntVar(self.root, value=5)
        self.espera_pos_f2 = tk.DoubleVar(self.root, value=1.0)
        self.enters_primeiro_auto = tk.IntVar(self.root, value=ENTERS_PRIMEIRO_AUTO)
        self.enters_pos_f2_auto = tk.IntVar(self.root, value=ENTERS_POS_F2_AUTO)
        self.tempo_salvamento = tk.DoubleVar(self.root, value=4.5)
        for _v_fluxo in (self.enters_primeiro_auto, self.enters_pos_f2_auto, self.tempo_salvamento):
            _v_fluxo.trace_add("write", lambda *_a: self._atualizar_resumo_fluxo_seguro())
        self.pausa_acoes = tk.DoubleVar(self.root, value=0.18)
        self.linha_inicial = tk.IntVar(self.root, value=1)
        self.linha_inicial.trace_add("write", self._ao_mudar_linha_inicial)
        self.modo_lista = tk.StringVar(self.root, value="buscar na lista")
        self.usar_hifen_placa = tk.BooleanVar(self.root, value=True)
        self.pausar_placa_ausente = tk.BooleanVar(self.root, value=True)
        self.aviso_ao_salvar = tk.BooleanVar(self.root, value=False)

        self.status_posicoes = tk.StringVar(self.root, value="Novo: F2 • Salvar: F3 • Data: clique inicial")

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
        self._atualizar_kpis()
        self._agendar_relogio_rodape()

        self.root.protocol("WM_DELETE_WINDOW", self._ao_fechar)

        if self._standalone:
            self.root.lift()
            self._after_focus_id = self.root.after(150, self._focar_se_vivo)

    def _janela_pai(self):
        return _resolver_janela_pai(self.root)

    @staticmethod
    def _texto_badge_usuario(info):
        if info.get("logado"):
            cargo_txt = "ADM" if str(info.get("cargo", "")).lower() == "adm" else "Usuário"
            return f"👤 {info['nome_completo']} ({cargo_txt})"
        return "👤 Visitante"

    def _atualizar_usuario_ativo(self):
        self._usuario_info = obter_usuario_central_atual()
        self._ui_after(lambda: self.usuario_header_var.set(self._texto_badge_usuario(self._usuario_info)))
        return self._usuario_info

    def _focar_se_vivo(self):
        self._after_focus_id = None
        if not self._fechado:
            try:
                if self.root.winfo_exists():
                    self.root.focus_force()
            except Exception:
                pass

    def _cancelar_relogio(self):
        for attr in ("_after_relogio_id", "_after_focus_id"):
            tid = getattr(self, attr, None)
            if tid is not None:
                try:
                    self.root.after_cancel(tid)
                except Exception:
                    pass
                setattr(self, attr, None)

    def _agendar_relogio_rodape(self):
        if self._fechado:
            return
        try:
            if self.root.winfo_exists() and self.container.winfo_exists():
                self.relogio_rodape_var.set(datetime.now().strftime("🕒 %H:%M:%S"))
                self._after_relogio_id = self.root.after(1000, self._agendar_relogio_rodape)
        except Exception:
            pass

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
            self._cancelar_relogio()

    def _ao_fechar(self):
        self._fechado = True
        self.parar_evento.set()
        self._cancelar_relogio()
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

    def _criar_secao_numerada(self, parent, numero, titulo, pady=(0, 3)):
        """Cria um card compacto estilo '01 | Planilha PDC  ⌃' que cabe sem rolagem."""
        card = tk.Frame(
            parent,
            bg=CORES["bg_card"],
            highlightbackground=CORES["border"],
            highlightcolor=CORES["border"],
            highlightthickness=1,
            padx=8,
            pady=4,
        )
        card.pack(fill="x", pady=pady)

        hdr = tk.Frame(card, bg=CORES["bg_card"], cursor="hand2")
        hdr.pack(fill="x")

        lbl_num = tk.Label(
            hdr,
            text=numero,
            bg=CORES["bg_card"],
            fg=CORES["cyan"],
            font=("Segoe UI", 8, "bold"),
            cursor="hand2",
        )
        lbl_num.pack(side="left")

        lbl_sep = tk.Label(
            hdr,
            text=" | ",
            bg=CORES["bg_card"],
            fg=CORES["border_strong"],
            font=("Segoe UI", 8),
            cursor="hand2",
        )
        lbl_sep.pack(side="left")

        lbl_tit = tk.Label(
            hdr,
            text=titulo,
            bg=CORES["bg_card"],
            fg=CORES["fg_text"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            cursor="hand2",
        )
        lbl_tit.pack(side="left", fill="x", expand=True)

        lbl_chev = tk.Label(
            hdr,
            text="⌃",
            bg=CORES["bg_card"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 9, "bold"),
            cursor="hand2",
        )
        lbl_chev.pack(side="right")

        body = tk.Frame(card, bg=CORES["bg_card"])
        body.pack(fill="x", pady=(2, 0))

        estado = {"aberto": True}

        def _toggle(_e=None):
            if estado["aberto"]:
                body.pack_forget()
                lbl_chev.configure(text="⌄")
                estado["aberto"] = False
            else:
                body.pack(fill="x", pady=(5, 0))
                lbl_chev.configure(text="⌃")
                estado["aberto"] = True

        for w in (hdr, lbl_num, lbl_sep, lbl_tit, lbl_chev):
            w.bind("<Button-1>", _toggle)

        return card, body, lbl_tit, estado, _toggle

    def _configurar_tema_escuro(self):
        style = ttk.Style(self.root)
        try:
            if style.theme_use() != "clam" and "clam" in style.theme_names():
                style.theme_use("clam")
        except Exception:
            pass

        if self._standalone:
            self.root.option_add("*TCombobox*Listbox.background", CORES["bg_input"])
            self.root.option_add("*TCombobox*Listbox.foreground", CORES["fg_text"])
            self.root.option_add("*TCombobox*Listbox.selectBackground", CORES["accent"])
            self.root.option_add("*TCombobox*Listbox.selectForeground", "#FFFFFF")

        style.configure("Apont.TFrame", background=CORES["bg_main"])
        style.configure("Apont.Card.TFrame", background=CORES["bg_card"])
        style.configure("Apont.Header.TFrame", background=CORES["bg_header"])

        style.configure("Apont.TLabel", background=CORES["bg_main"], foreground=CORES["fg_text"], font=("Segoe UI", 8))
        style.configure("Apont.Card.TLabel", background=CORES["bg_card"], foreground=CORES["fg_text"], font=("Segoe UI", 8))
        style.configure("Apont.Muted.TLabel", background=CORES["bg_card"], foreground=CORES["fg_muted"], font=("Segoe UI", 8))

        style.configure(
            "Apont.TEntry",
            fieldbackground=CORES["bg_input"],
            foreground=CORES["fg_text"],
            insertcolor=CORES["fg_text"],
            bordercolor=CORES["border_strong"],
            lightcolor=CORES["border_strong"],
            darkcolor=CORES["border_strong"],
            padding=(5, 2),
            font=("Segoe UI", 8),
        )
        style.map(
            "Apont.TEntry",
            bordercolor=[("focus", CORES["accent_border"])],
            fieldbackground=[("readonly", CORES["bg_input_disabled"]), ("disabled", CORES["bg_input_disabled"])],
            foreground=[("disabled", CORES["fg_muted"])],
        )

        style.configure(
            "Apont.TCombobox",
            fieldbackground=CORES["bg_input"],
            background=CORES["bg_subtle"],
            foreground=CORES["fg_text"],
            arrowcolor=CORES["fg_secondary"],
            bordercolor=CORES["border_strong"],
            padding=(6, 3),
            font=("Segoe UI", 8),
        )
        style.map(
            "Apont.TCombobox",
            bordercolor=[("focus", CORES["accent_border"])],
            fieldbackground=[("readonly", CORES["bg_input"]), ("disabled", CORES["bg_input_disabled"])],
            foreground=[("readonly", CORES["fg_text"]), ("disabled", CORES["fg_muted"])],
            background=[("active", CORES["bg_subtle_hover"])],
            selectbackground=[("readonly", CORES["bg_input"])],
            selectforeground=[("readonly", CORES["fg_text"])],
        )

        style.configure(
            "Apont.TSpinbox",
            fieldbackground=CORES["bg_input"],
            background=CORES["bg_subtle"],
            foreground=CORES["fg_text"],
            arrowcolor=CORES["fg_secondary"],
            bordercolor=CORES["border_strong"],
            padding=(4, 2),
            font=("Segoe UI", 8),
        )
        style.map(
            "Apont.TSpinbox",
            bordercolor=[("focus", CORES["accent_border"])],
            fieldbackground=[("disabled", CORES["bg_input_disabled"])],
            foreground=[("disabled", CORES["fg_muted"])],
        )

        style.configure(
            "Apont.TCheckbutton",
            background=CORES["bg_card"],
            foreground=CORES["fg_secondary"],
            indicatorcolor=CORES["bg_input"],
            indicatorrelief="flat",
            font=("Segoe UI", 8),
        )
        style.map(
            "Apont.TCheckbutton",
            background=[("active", CORES["bg_card"])],
            foreground=[("active", CORES["fg_text"]), ("disabled", CORES["disabled_fg"])],
            indicatorcolor=[("selected", "#0EA5E9"), ("active", CORES["accent_border"])],
        )

        style.configure(
            "Apont.Treeview",
            background=CORES["bg_card"],
            fieldbackground=CORES["bg_card"],
            foreground=CORES["fg_secondary"],
            bordercolor=CORES["border"],
            rowheight=25,
            font=("Segoe UI", 8),
        )
        style.configure(
            "Apont.Treeview.Heading",
            background=CORES["bg_card_elev"],
            foreground=CORES["fg_text"],
            bordercolor=CORES["border"],
            relief="flat",
            font=("Segoe UI", 8, "bold"),
            padding=(4, 5),
        )
        style.map(
            "Apont.Treeview",
            background=[("selected", "#1A3556")],
            foreground=[("selected", "#FFFFFF")],
        )
        style.map("Apont.Treeview.Heading", background=[("active", CORES["bg_subtle_hover"])])

        for orient in ("Vertical", "Horizontal"):
            style.configure(
                f"Apont.{orient}.TScrollbar",
                background="#2B3B55",
                troughcolor=CORES["bg_main"],
                bordercolor=CORES["bg_main"],
                arrowcolor="#8896AE",
                lightcolor="#2B3B55",
                darkcolor="#2B3B55",
                gripcount=0,
            )

        style.configure("Apont.TPanedwindow", background=CORES["bg_main"])

    # =========================================================================
    # MONTAGEM DA INTERFACE COMPACTA (ZERO ROLAGEM + TABELA PRINCIPAL AMPLIADA)
    # =========================================================================
    def _montar_interface(self):
        # ---------------------------------------------------------------------
        # 1. FAIXA SUPERIOR COMPACTA: IDENTIDADE + USUÁRIO + PILL ONLINE
        # ---------------------------------------------------------------------
        top_bar = tk.Frame(self.container, bg=CORES["bg_header"], padx=12, pady=4)
        top_bar.pack(fill="x")

        ico_box = tk.Label(
            top_bar,
            text="🚛",
            bg="#102938",
            fg=CORES["cyan"],
            font=("Segoe UI", 12),
            padx=7,
            pady=1,
            highlightbackground="#1E4A5F",
            highlightthickness=1,
        )
        ico_box.pack(side="left", padx=(0, 10))

        bloco_brand = tk.Frame(top_bar, bg=CORES["bg_header"])
        bloco_brand.pack(side="left", fill="x", expand=True)

        tk.Label(
            bloco_brand,
            text="APONTAMENTO AUTO PDC",
            bg=CORES["bg_header"],
            fg=CORES["fg_text"],
            font=("Segoe UI", 10, "bold"),
        ).pack(side="left")

        tk.Label(
            bloco_brand,
            text="  •  Central Modular de Ferramentas",
            bg=CORES["bg_header"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 8),
        ).pack(side="left")

        dir_top = tk.Frame(top_bar, bg=CORES["bg_header"])
        dir_top.pack(side="right")

        pill_user = tk.Frame(
            dir_top,
            bg=CORES["bg_card_elev"],
            highlightbackground=CORES["border_strong"],
            highlightthickness=1,
            padx=9,
            pady=3,
        )
        pill_user.pack(side="left", padx=(0, 6))

        tk.Label(
            pill_user,
            textvariable=self.usuario_header_var,
            bg=CORES["bg_card_elev"],
            fg=CORES["fg_text"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")

        self.pill_online = tk.Frame(
            dir_top,
            bg=CORES["emerald_bg"],
            highlightbackground=CORES["emerald_border"],
            highlightthickness=1,
            padx=8,
            pady=3,
        )
        self.pill_online.pack(side="left")

        self.lbl_online_dot = tk.Label(
            self.pill_online,
            text="●",
            bg=CORES["emerald_bg"],
            fg=CORES["emerald"],
            font=("Segoe UI", 8),
        )
        self.lbl_online_dot.pack(side="left", padx=(0, 4))

        self.lbl_online_txt = tk.Label(
            self.pill_online,
            text="Online",
            bg=CORES["emerald_bg"],
            fg=CORES["ok_fg"],
            font=("Segoe UI", 8, "bold"),
        )
        self.lbl_online_txt.pack(side="left")

        tk.Label(
            dir_top,
            textvariable=self.relogio_rodape_var,
            bg=CORES["bg_header"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 8),
        ).pack(side="left", padx=(8, 0))

        tk.Frame(self.container, bg=CORES["border"], height=1).pack(fill="x")

        # ---------------------------------------------------------------------
        # 2. BARRA DE COMANDOS COMPACTA (MENU + STATUS + HISTÓRICO + INICIAR + PARAR)
        # ---------------------------------------------------------------------
        toolbar = tk.Frame(self.container, bg=CORES["bg_toolbar"], padx=12, pady=4)
        toolbar.pack(fill="x")

        esq_tb = tk.Frame(toolbar, bg=CORES["bg_toolbar"])
        esq_tb.pack(side="left", fill="x", expand=True)

        if callable(self.voltar_menu_callback):
            BotaoModerno(
                esq_tb,
                text="☰ Menu",
                bg_normal=CORES["bg_card_elev"],
                bg_hover=CORES["bg_subtle_hover"],
                fg_normal=CORES["fg_text"],
                border_color=CORES["border_strong"],
                font=("Segoe UI", 8, "bold"),
                padx=10,
                pady=4,
                command=self.voltar_menu_callback,
            ).pack(side="left", padx=(0, 8))

        self.lbl_status_dot = tk.Label(
            esq_tb,
            text="●",
            bg=CORES["bg_toolbar"],
            fg=CORES["ok_fg"],
            font=("Segoe UI", 8),
        )
        self.lbl_status_dot.pack(side="left", padx=(0, 5))

        self.lbl_status = tk.Label(
            esq_tb,
            textvariable=self.status_execucao,
            bg=CORES["bg_toolbar"],
            fg=CORES["fg_secondary"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.lbl_status.pack(side="left", fill="x", expand=True)

        dir_tb = tk.Frame(toolbar, bg=CORES["bg_toolbar"])
        dir_tb.pack(side="right")

        BotaoModerno(
            dir_tb,
            text="🕒 Histórico",
            bg_normal=CORES["bg_card_elev"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            font=("Segoe UI", 8, "bold"),
            padx=11,
            pady=4,
            command=self.abrir_historico,
        ).pack(side="left", padx=(0, 6))

        self.btn_iniciar = BotaoModerno(
            dir_tb,
            text="▶  Iniciar Automático",
            bg_normal=CORES["emerald"],
            bg_hover=CORES["emerald_hover"],
            fg_normal="#FFFFFF",
            border_color="#34D399",
            font=("Segoe UI", 8, "bold"),
            padx=14,
            pady=4,
            command=self.iniciar,
            state="disabled",
        )
        self.btn_iniciar.pack(side="left", padx=(0, 6))

        self.btn_parar = BotaoModerno(
            dir_tb,
            text="■  Parar",
            bg_normal=CORES["brand_red_soft"],
            bg_hover=CORES["danger"],
            fg_normal="#FCA5A5",
            border_color=CORES["brand_red_border"],
            font=("Segoe UI", 8, "bold"),
            padx=11,
            pady=4,
            command=self.parar,
            state="disabled",
        )
        self.btn_parar.pack(side="left")

        tk.Frame(self.container, bg=CORES["border"], height=1).pack(fill="x")

        # ---------------------------------------------------------------------
        # 3. CORPO PRINCIPAL: SIDEBAR SEM ROLAGEM (318px) + WORKSPACE AMPLO
        # ---------------------------------------------------------------------
        corpo = tk.Frame(self.container, bg=CORES["bg_main"], padx=10, pady=6)
        corpo.pack(fill="both", expand=True)

        # ==================== SIDEBAR ESQUERDA (318px, TUDO VISÍVEL SEM SCROLL) ====================
        sidebar_wrap = tk.Frame(corpo, bg=CORES["bg_main"], width=318)
        sidebar_wrap.pack(side="left", fill="y", padx=(0, 10))
        sidebar_wrap.pack_propagate(False)

        seg_bar = tk.Frame(
            sidebar_wrap,
            bg=CORES["bg_card_alt"],
            highlightbackground=CORES["border"],
            highlightthickness=1,
            padx=3,
            pady=3,
        )
        seg_bar.pack(fill="x", pady=(0, 5))

        self.btn_tab_config = BotaoModerno(
            seg_bar,
            text="⚙ Configuração",
            bg_normal=CORES["bg_card_elev"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            font=("Segoe UI", 8, "bold"),
            padx=6,
            pady=4,
            command=lambda: self._trocar_secao("config"),
        )
        self.btn_tab_config.pack(side="left", fill="x", expand=True, padx=(0, 2))

        self.btn_tab_ajustes = BotaoModerno(
            seg_bar,
            text="🕒 Ajustes & Tempos",
            bg_normal=CORES["bg_card_alt"],
            bg_hover=CORES["bg_subtle"],
            fg_normal=CORES["fg_muted"],
            border_color=CORES["bg_card_alt"],
            font=("Segoe UI", 8, "bold"),
            padx=6,
            pady=4,
            command=lambda: self._trocar_secao("ajustes"),
        )
        self.btn_tab_ajustes.pack(side="left", fill="x", expand=True, padx=(2, 0))

        # Container direto (sem Canvas/Scrollbar!) porque todo o conteúdo cabe na tela
        self.sidebar_body = tk.Frame(sidebar_wrap, bg=CORES["bg_main"])
        self.sidebar_body.pack(fill="both", expand=True)

        self.frame_secao_config = tk.Frame(self.sidebar_body, bg=CORES["bg_main"])
        self.frame_secao_ajustes = tk.Frame(self.sidebar_body, bg=CORES["bg_main"])

        self._montar_secao_config(self.frame_secao_config)
        self._montar_secao_ajustes(self.frame_secao_ajustes)
        self.frame_secao_config.pack(fill="x")



        # ==================== WORKSPACE DIREITO (KPIs SLIM + TABELA GRANDE + CONSOLE) ====================
        painel_dir = tk.Frame(corpo, bg=CORES["bg_main"])
        painel_dir.pack(side="left", fill="both", expand=True)

        self._montar_faixa_kpis(painel_dir)

        self.paned = ttk.PanedWindow(painel_dir, orient="vertical", style="Apont.TPanedwindow")
        self.paned.pack(fill="both", expand=True)

        self._montar_card_tabela(self.paned)
        self._montar_card_log(self.paned)

    def _trocar_secao(self, nome):
        self._secao_ativa = nome
        if nome == "config":
            self.frame_secao_ajustes.pack_forget()
            self.frame_secao_config.pack(fill="x")
            self.btn_tab_config.definir_cores(
                CORES["bg_card_elev"], CORES["bg_subtle_hover"], CORES["fg_text"], CORES["border_strong"]
            )
            self.btn_tab_ajustes.definir_cores(
                CORES["bg_card_alt"], CORES["bg_subtle"], CORES["fg_muted"], CORES["bg_card_alt"]
            )
        else:
            self.frame_secao_config.pack_forget()
            self.frame_secao_ajustes.pack(fill="x")
            self.btn_tab_ajustes.definir_cores(
                CORES["bg_card_elev"], CORES["bg_subtle_hover"], CORES["fg_text"], CORES["border_strong"]
            )
            self.btn_tab_config.definir_cores(
                CORES["bg_card_alt"], CORES["bg_subtle"], CORES["fg_muted"], CORES["bg_card_alt"]
            )

    # =========================================================================
    # SEÇÃO 1 DA SIDEBAR: 01 | PLANILHA, 02 | PROJETO, 03 | MODO, 04 | EQUIPE
    # =========================================================================
    def _montar_secao_config(self, parent):
        # --- 01 | PLANILHA PDC ---
        _, body_01, _, _, _ = self._criar_secao_numerada(parent, "01", "Planilha PDC")

        file_bar = tk.Frame(
            body_01,
            bg=CORES["bg_input"],
            highlightbackground=CORES["border_strong"],
            highlightthickness=1,
            padx=7,
            pady=3,
            cursor="hand2",
        )
        file_bar.pack(fill="x")

        ico_xls = tk.Label(
            file_bar,
            text="X",
            bg="#15803D",
            fg="#FFFFFF",
            font=("Segoe UI", 7, "bold"),
            width=2,
            cursor="hand2",
        )
        ico_xls.pack(side="left", padx=(0, 6))

        lbl_arq = tk.Label(
            file_bar,
            textvariable=self.caminho_arquivo,
            bg=CORES["bg_input"],
            fg=CORES["fg_text"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            cursor="hand2",
        )
        lbl_arq.pack(side="left", fill="x", expand=True)

        lbl_open = tk.Label(
            file_bar,
            text="📂",
            bg=CORES["bg_input"],
            fg=CORES["cyan"],
            font=("Segoe UI", 8),
            cursor="hand2",
        )
        lbl_open.pack(side="right", padx=(4, 0))

        for w in (file_bar, ico_xls, lbl_arq, lbl_open):
            w.bind("<Button-1>", lambda _e: self.selecionar_arquivo())

        linha_aba = tk.Frame(body_01, bg=CORES["bg_card"])
        linha_aba.pack(fill="x", pady=(4, 0))
        tk.Label(
            linha_aba,
            text="Aba:",
            bg=CORES["bg_card"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 8),
        ).pack(side="left", padx=(0, 5))
        self.combo_aba = ttk.Combobox(
            linha_aba, textvariable=self.aba_selecionada, state="disabled", style="Apont.TCombobox"
        )
        self.combo_aba.pack(side="left", fill="x", expand=True, padx=(0, 4))
        self.combo_aba.bind("<<ComboboxSelected>>", self._ao_trocar_aba)

        BotaoModerno(
            linha_aba,
            text="↻",
            bg_normal=CORES["bg_subtle"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            padx=7,
            pady=2,
            command=self._recarregar_aba_atual,
        ).pack(side="left")

        tk.Label(
            body_01,
            textvariable=self.info_arquivo,
            bg=CORES["bg_card"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 7),
            anchor="w",
        ).pack(fill="x", pady=(2, 0))

        # --- 02 | PROJETO / PRODUTO ---
        _, body_02, _, _, _ = self._criar_secao_numerada(parent, "02", "Projeto / Produto")

        self.box_projeto = tk.Frame(
            body_02,
            bg=CORES["warn_bg"],
            highlightbackground=CORES["warn_border"],
            highlightcolor=CORES["warn_border"],
            highlightthickness=1,
            padx=7,
            pady=3,
        )
        self.box_projeto.pack(fill="x")

        self.entry_projeto = tk.Entry(
            self.box_projeto,
            textvariable=self.produto_fixo,
            bg=CORES["warn_bg"],
            fg=CORES["warn_fg"],
            insertbackground="#FFFFFF",
            relief="flat",
            bd=0,
            font=("Segoe UI", 9, "bold"),
        )
        self.entry_projeto.pack(side="left", fill="x", expand=True)

        self.lbl_status_projeto_pill = tk.Label(
            self.box_projeto,
            text="⚠ Em branco",
            bg=CORES["warn_bg"],
            fg=CORES["warn_fg"],
            font=("Segoe UI", 7, "bold"),
        )
        self.lbl_status_projeto_pill.pack(side="right", padx=(4, 0))

        linha_proj_acoes = tk.Frame(body_02, bg=CORES["bg_card"])
        linha_proj_acoes.pack(fill="x", pady=(2, 0))
        ttk.Checkbutton(
            linha_proj_acoes,
            text="Confirmar ao iniciar",
            variable=self.lembrar_projeto,
            style="Apont.TCheckbutton",
        ).pack(side="left")

        self.btn_projetos_aba = BotaoModerno(
            linha_proj_acoes,
            text="📋 Por Aba",
            bg_normal=CORES["accent_soft"],
            bg_hover=CORES["accent"],
            fg_normal=CORES["cyan"],
            border_color=CORES["accent_border"],
            font=("Segoe UI", 7, "bold"),
            padx=8,
            pady=1,
            command=self.abrir_projetos_por_aba,
            state="disabled",
        )
        self.btn_projetos_aba.pack(side="right")

        linha_peso_calc = tk.Frame(body_02, bg=CORES["bg_card"])
        linha_peso_calc.pack(fill="x", pady=(3, 0))
        self.sw_peso_calculado = ToggleSwitch(
            linha_peso_calc,
            text="Calcular peso (seg. × proj.)",
            variable=self.usar_peso_calculado,
            command=self._ao_alternar_peso_calculado,
        )
        self.sw_peso_calculado.pack(side="left", fill="x", expand=True)

        self.btn_densidades = BotaoModerno(
            linha_peso_calc,
            text="⚖ Dens.",
            bg_normal=CORES["bg_card_elev"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["cyan"],
            border_color=CORES["border_strong"],
            font=("Segoe UI", 7, "bold"),
            padx=7,
            pady=1,
            command=self.abrir_densidades_projetos,
        )
        self.btn_densidades.pack(side="right")

        # --- 03 | MODO DE EXECUÇÃO ---
        _, body_03, _, _, _ = self._criar_secao_numerada(parent, "03", "Modo de Execução")

        grid_modos = tk.Frame(body_03, bg=CORES["bg_card"])
        grid_modos.pack(fill="x", pady=(0, 4))
        grid_modos.columnconfigure(0, weight=1, uniform="m")
        grid_modos.columnconfigure(1, weight=1, uniform="m")

        self._card_modo_semi = self._criar_card_seletor_modo(
            grid_modos,
            col=0,
            padx=(0, 3),
            valor="semiautomatico",
            icone="⇄",
            titulo="Semiautomático",
            subtitulo="Você aperta F2",
        )
        self._card_modo_auto = self._criar_card_seletor_modo(
            grid_modos,
            col=1,
            padx=(3, 0),
            valor="automatico",
            icone="⚡",
            titulo="Automático",
            subtitulo="Lote contínuo F3",
        )

        self.slot_opts_modo = tk.Frame(body_03, bg=CORES["bg_card"])
        self.slot_opts_modo.pack(fill="x")

        self.box_opts_auto = tk.Frame(self.slot_opts_modo, bg=CORES["bg_card"])
        self.sw_todas_abas = ToggleSwitch(
            self.box_opts_auto,
            text="Fazer todas as abas juntas (lote)",
            variable=self.processar_todas_abas_auto,
            command=self._ao_alternar_todas_abas,
        )
        self.sw_todas_abas.pack(fill="x", pady=0)

        self.sw_iniciar_clique = ToggleSwitch(
            self.box_opts_auto,
            text="Iniciar ao clicar no campo Data",
            variable=self.iniciar_ao_clicar_data,
            command=self._ao_mudar_modo,
        )
        self.sw_iniciar_clique.pack(fill="x", pady=0)

        self.sw_clicar_prox = ToggleSwitch(
            self.box_opts_auto,
            text="Próximos: clicar no mesmo ponto",
            variable=self.clicar_data_proximos,
            command=self._ao_mudar_modo,
        )
        self.sw_clicar_prox.pack(fill="x", pady=0)

        ttk.Checkbutton(
            self.box_opts_auto,
            text="Aguardar janela alvo se perder foco",
            variable=self.verificar_janela_automatico,
            style="Apont.TCheckbutton",
            command=self._ao_mudar_modo,
        ).pack(anchor="w", pady=(0, 0))

        self.box_opts_semi = tk.Frame(self.slot_opts_modo, bg=CORES["bg_card"])
        self.sw_salvar_semi = ToggleSwitch(
            self.box_opts_semi,
            text="Salvar com F3 no Semiautomático",
            variable=self.salvar_no_semiauto,
            command=self._ao_mudar_modo,
        )
        self.sw_salvar_semi.pack(fill="x", pady=1)

        ttk.Checkbutton(
            body_03,
            text="Pausar p/ digitar Romaneio se vazio",
            variable=self.pausar_romaneio_vazio,
            style="Apont.TCheckbutton",
            command=self._ao_mudar_modo,
        ).pack(anchor="w", pady=(0, 1))

        tk.Label(
            body_03,
            textvariable=self.desc_modo,
            bg=CORES["bg_card"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 7),
            anchor="w",
        ).pack(fill="x", pady=(0, 0))

        # --- 04 | EQUIPE E HORÁRIO ---
        _, body_04, _, _, _ = self._criar_secao_numerada(parent, "04", "Equipe e Horário", pady=(0, 0))

        linha_eq = tk.Frame(body_04, bg=CORES["bg_card"])
        linha_eq.pack(fill="x", pady=(0, 4))
        tk.Label(
            linha_eq,
            text="Equipe:",
            bg=CORES["bg_card"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 8),
        ).pack(side="left", padx=(0, 6))
        ttk.Entry(linha_eq, textvariable=self.equipe_fixa, style="Apont.TEntry").pack(
            side="left", fill="x", expand=True
        )

        # Relógio PC + Hora fixa na mesma linha (ultra compacto e limpo)
        linha_hr = tk.Frame(body_04, bg=CORES["bg_card"])
        linha_hr.pack(fill="x")
        self.sw_hora_pc = ToggleSwitch(
            linha_hr,
            text="Relógio PC",
            variable=self.usar_hora_pc,
            command=lambda: self._ao_mudar_hora_pc(recarregar=True),
        )
        self.sw_hora_pc.pack(side="left")

        self.entry_hora = ttk.Entry(linha_hr, textvariable=self.hora_padrao, width=9, style="Apont.TEntry")
        self.entry_hora.pack(side="right")
        self.entry_hora.bind("<Return>", lambda _e: self._recarregar_aba_atual())
        tk.Label(
            linha_hr,
            text="Fixa:",
            bg=CORES["bg_card"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 7),
        ).pack(side="right", padx=(0, 4))

    def _criar_card_seletor_modo(self, parent, col, padx, valor, icone, titulo, subtitulo):
        frame = tk.Frame(
            parent,
            bg=CORES["bg_input"],
            highlightbackground=CORES["border_strong"],
            highlightthickness=1,
            padx=7,
            pady=4,
            cursor="hand2",
        )
        frame.grid(row=0, column=col, sticky="nsew", padx=padx)

        lbl_top = tk.Label(
            frame,
            text=f"{icone} {titulo}",
            bg=CORES["bg_input"],
            fg=CORES["fg_text"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            cursor="hand2",
        )
        lbl_top.pack(fill="x")

        lbl_sub = tk.Label(
            frame,
            text=subtitulo,
            bg=CORES["bg_input"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 7),
            anchor="w",
            cursor="hand2",
        )
        lbl_sub.pack(fill="x", pady=(1, 0))

        def _selecionar(_e=None):
            if not self.rodando:
                self.modo_operacao.set(valor)
                self._ao_mudar_modo()

        for w in (frame, lbl_top, lbl_sub):
            w.bind("<Button-1>", _selecionar)

        return (frame, lbl_top, lbl_sub)

    # =========================================================================
    # SEÇÃO 2 DA SIDEBAR: AJUSTES & TEMPOS (COMPACTO EM GRADE, ZERO ROLAGEM)
    # =========================================================================
    def _montar_secao_ajustes(self, parent):
        # 01 | Temperaturas Fixas (°C)
        _, b_temp, _, _, _ = self._criar_secao_numerada(parent, "01", "Temperaturas Fixas (°C)")
        grid_t = tk.Frame(b_temp, bg=CORES["bg_card"])
        grid_t.pack(fill="x")
        for idx_c, (rotulo, var) in enumerate([
            ("Chegada", self.temp_chegada),
            ("Aplicação", self.temp_aplicacao),
            ("Rolagem", self.temp_rolagem),
        ]):
            grid_t.columnconfigure(idx_c, weight=1, uniform="t")
            col_f = tk.Frame(grid_t, bg=CORES["bg_card"])
            col_f.grid(row=0, column=idx_c, sticky="ew", padx=(0 if idx_c == 0 else 3, 0 if idx_c == 2 else 3))
            tk.Label(
                col_f,
                text=rotulo.upper(),
                bg=CORES["bg_card"],
                fg=CORES["fg_muted"],
                font=("Segoe UI", 7, "bold"),
            ).pack(anchor="w", pady=(0, 2))
            ttk.Entry(col_f, textvariable=var, style="Apont.TEntry", justify="center").pack(fill="x")

        # 02 | Tempos, Início & Enters (Grade 2 colunas ultra limpa)
        _, b_tempos, _, _, _ = self._criar_secao_numerada(parent, "02", "Tempos, Início & Enters")
        g = tk.Frame(b_tempos, bg=CORES["bg_card"])
        g.pack(fill="x")
        g.columnconfigure(0, weight=1, uniform="gcol")
        g.columnconfigure(1, weight=1, uniform="gcol")

        def _cel_spin(row, col, rotulo, **spin_kw):
            cell = tk.Frame(g, bg=CORES["bg_card"])
            cell.grid(row=row, column=col, sticky="ew", padx=(0 if col == 0 else 4, 4 if col == 0 else 0), pady=2)
            tk.Label(
                cell, text=rotulo, bg=CORES["bg_card"], fg=CORES["fg_muted"], font=("Segoe UI", 7, "bold")
            ).pack(anchor="w")
            sp = self._criar_spinbox(cell, **spin_kw)
            sp.pack(fill="x", pady=(1, 0))
            return sp

        self.spin_linha = _cel_spin(0, 0, "ITEM INICIAL", from_=1, to=999, textvariable=self.linha_inicial)
        self.spin_espera = _cel_spin(0, 1, "ESPERA AUTO (s)", from_=2, to=30, textvariable=self.espera_inicial)
        self.spin_f2 = _cel_spin(1, 0, "APÓS F2 (s)", from_=0.3, to=5.0, increment=0.1, textvariable=self.espera_pos_f2)
        _cel_spin(1, 1, "SALVAR F3 (s)", from_=1.0, to=15.0, increment=0.5, textvariable=self.tempo_salvamento)
        _cel_spin(2, 0, "PAUSA TECLAS (s)", from_=0.05, to=2.0, increment=0.05, textvariable=self.pausa_acoes)

        # Célula Enters (1º / próx.)
        cel_ent = tk.Frame(g, bg=CORES["bg_card"])
        cel_ent.grid(row=2, column=1, sticky="ew", padx=(4, 0), pady=2)
        tk.Label(
            cel_ent, text="ENTERS AUTO (1º / PRÓX)", bg=CORES["bg_card"], fg=CORES["fg_muted"], font=("Segoe UI", 7, "bold")
        ).pack(anchor="w")
        box_ent = tk.Frame(cel_ent, bg=CORES["bg_card"])
        box_ent.pack(fill="x", pady=(1, 0))
        self._criar_spinbox(box_ent, from_=0, to=10, width=4, textvariable=self.enters_primeiro_auto).pack(
            side="left", fill="x", expand=True
        )
        tk.Label(box_ent, text="/", bg=CORES["bg_card"], fg=CORES["fg_muted"], font=("Segoe UI", 8)).pack(
            side="left", padx=3
        )
        self._criar_spinbox(box_ent, from_=0, to=10, width=4, textvariable=self.enters_pos_f2_auto).pack(
            side="left", fill="x", expand=True
        )

        # 03 | Listas & Comportamento
        _, b_opts, _, _, _ = self._criar_secao_numerada(parent, "03", "Listas & Comportamento")

        linha_ml = tk.Frame(b_opts, bg=CORES["bg_card"])
        linha_ml.pack(fill="x", pady=(0, 5))
        tk.Label(
            linha_ml, text="Menus suspensos:", bg=CORES["bg_card"], fg=CORES["fg_secondary"], font=("Segoe UI", 8)
        ).pack(side="left")
        ttk.Combobox(
            linha_ml,
            textvariable=self.modo_lista,
            values=("buscar na lista", "digitar rápido", "colar"),
            state="readonly",
            width=14,
            style="Apont.TCombobox",
        ).pack(side="right")

        ToggleSwitch(
            b_opts, text="Pausar se placa não estiver na lista", variable=self.pausar_placa_ausente
        ).pack(fill="x", pady=1)
        ToggleSwitch(
            b_opts,
            text="Formatar placa com hífen (BWO-5H66)",
            variable=self.usar_hifen_placa,
            command=self._recarregar_aba_atual,
        ).pack(fill="x", pady=1)
        ToggleSwitch(
            b_opts, text="Apertar Enter após Salvar (F3)", variable=self.aviso_ao_salvar
        ).pack(fill="x", pady=1)

        # 04 | Cliques Opcionais (compacto em 2 linhas)
        _, b_pos_root, _, _, _ = self._criar_secao_numerada(parent, "04", "Cliques Opcionais", pady=(0, 0))

        b_pos = tk.Frame(b_pos_root, bg=CORES["bg_card"])
        b_pos.pack(fill="x")
        BotaoModerno(
            b_pos,
            text="Novo F2",
            bg_normal=CORES["bg_subtle"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            font=("Segoe UI", 7, "bold"),
            padx=6,
            pady=4,
            command=lambda: self.capturar_posicao("novo"),
        ).pack(side="left", fill="x", expand=True, padx=(0, 3))
        BotaoModerno(
            b_pos,
            text="Salvar F3",
            bg_normal=CORES["bg_subtle"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            font=("Segoe UI", 7, "bold"),
            padx=6,
            pady=4,
            command=lambda: self.capturar_posicao("salvar"),
        ).pack(side="left", fill="x", expand=True, padx=3)
        BotaoModerno(
            b_pos,
            text="🎯 Data",
            bg_normal=CORES["accent_soft"],
            bg_hover=CORES["accent"],
            fg_normal=CORES["cyan"],
            border_color=CORES["accent_border"],
            font=("Segoe UI", 7, "bold"),
            padx=6,
            pady=4,
            command=lambda: self.capturar_posicao("data"),
        ).pack(side="left", fill="x", expand=True, padx=(3, 0))

        linha_limp = tk.Frame(b_pos_root, bg=CORES["bg_card"])
        linha_limp.pack(fill="x", pady=(5, 0))
        tk.Label(
            linha_limp,
            textvariable=self.status_posicoes,
            bg=CORES["bg_input"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 7),
            padx=6,
            pady=3,
            anchor="w",
        ).pack(side="left", fill="x", expand=True, padx=(0, 4))
        BotaoModerno(
            linha_limp,
            text="Limpar",
            bg_normal=CORES["bg_input"],
            bg_hover=CORES["bg_subtle"],
            fg_normal=CORES["fg_muted"],
            border_color=CORES["border"],
            font=("Segoe UI", 7),
            padx=7,
            pady=2,
            command=self.limpar_posicoes,
        ).pack(side="right")

    # =========================================================================
    # WORKSPACE DIREITO: FAIXA KPI SLIM (~52px) + TABELA AMPLA + CONSOLE COMPACTO
    # =========================================================================
    def _montar_faixa_kpis(self, parent):
        faixa = tk.Frame(parent, bg=CORES["bg_main"])
        faixa.pack(fill="x", pady=(0, 6))
        for i in range(4):
            faixa.columnconfigure(i, weight=1, uniform="kpi")

        cards_def = [
            ("LANÇAMENTOS", "📄", CORES["fg_muted"], self.kpi_lancamentos_var, self.kpi_lancamentos_sub_var, CORES["fg_text"]),
            ("PESO TOTAL", "⚖", CORES["fg_muted"], self.kpi_peso_var, self.kpi_peso_sub_var, CORES["cyan"]),
            ("ROMANEIOS", "✓", CORES["emerald"], self.kpi_romaneios_var, self.kpi_romaneios_sub_var, CORES["emerald"]),
        ]
        for idx_k, (titulo, icone, cor_ico, var_val, var_sub, cor_val) in enumerate(cards_def):
            c = tk.Frame(
                faixa,
                bg=CORES["bg_card"],
                highlightbackground=CORES["border"],
                highlightthickness=1,
                padx=9,
                pady=4,
            )
            c.grid(row=0, column=idx_k, sticky="nsew", padx=(0, 7))

            topo_c = tk.Frame(c, bg=CORES["bg_card"])
            topo_c.pack(fill="x")
            tk.Label(
                topo_c, text=titulo, bg=CORES["bg_card"], fg=CORES["fg_muted"], font=("Segoe UI", 7, "bold")
            ).pack(side="left")
            tk.Label(
                topo_c, text=icone, bg=CORES["bg_card"], fg=cor_ico, font=("Segoe UI", 8, "bold")
            ).pack(side="right")

            linha_v = tk.Frame(c, bg=CORES["bg_card"])
            linha_v.pack(fill="x", pady=(1, 0))
            tk.Label(linha_v, textvariable=var_val, bg=CORES["bg_card"], fg=cor_val, font=("Segoe UI", 11, "bold")).pack(
                side="left"
            )
            tk.Label(
                linha_v, textvariable=var_sub, bg=CORES["bg_card"], fg=CORES["fg_muted"], font=("Segoe UI", 7)
            ).pack(side="right", anchor="s", pady=(0, 1))

        # 4º KPI Card: PROGRESSO slim (~48px)
        c_prog = tk.Frame(
            faixa,
            bg=CORES["bg_card"],
            highlightbackground=CORES["border"],
            highlightthickness=1,
            padx=9,
            pady=4,
        )
        c_prog.grid(row=0, column=3, sticky="nsew")

        topo_p = tk.Frame(c_prog, bg=CORES["bg_card"])
        topo_p.pack(fill="x")
        tk.Label(
            topo_p, text="PROGRESSO", bg=CORES["bg_card"], fg=CORES["fg_muted"], font=("Segoe UI", 7, "bold")
        ).pack(side="left")
        tk.Label(
            topo_p,
            textvariable=self.kpi_progresso_pct_var,
            bg=CORES["bg_card"],
            fg=CORES["emerald"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="right")

        self.barra_progresso = BarraProgressoModerna(c_prog, height=5, bg=CORES["bg_card"])
        self.barra_progresso.pack(fill="x", pady=(3, 2))

        rod_p = tk.Frame(c_prog, bg=CORES["bg_card"])
        rod_p.pack(fill="x")
        tk.Label(
            rod_p,
            textvariable=self.kpi_progresso_sub_var,
            bg=CORES["bg_card"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 7),
        ).pack(side="left")
        tk.Label(
            rod_p,
            textvariable=self.kpi_progresso_estado_var,
            bg=CORES["bg_card"],
            fg=CORES["ok_fg"],
            font=("Segoe UI", 7, "bold"),
        ).pack(side="right")

    def _montar_card_tabela(self, paned):
        frame_lista = tk.Frame(
            paned,
            bg=CORES["bg_card"],
            highlightbackground=CORES["border"],
            highlightthickness=1,
            padx=10,
            pady=8,
        )

        # Cabeçalho da tabela: título + pill + filtro + "Começar no selecionado"
        hdr_tbl = tk.Frame(frame_lista, bg=CORES["bg_card"])
        hdr_tbl.pack(fill="x", pady=(0, 6))

        tk.Label(
            hdr_tbl,
            text="📋 Lançamentos Extraídos da Planilha",
            bg=CORES["bg_card"],
            fg=CORES["fg_text"],
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left")

        tk.Label(
            hdr_tbl,
            text="ⓘ 2x clique na faixa da Aba p/ definir Projeto",
            bg=CORES["accent_soft"],
            fg=CORES["info_fg"],
            font=("Segoe UI", 7),
            padx=6,
            pady=2,
            highlightbackground="#1E4068",
            highlightthickness=1,
        ).pack(side="left", padx=(8, 0))

        BotaoModerno(
            hdr_tbl,
            text="⏩ Começar no selecionado",
            bg_normal=CORES["bg_card_elev"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            font=("Segoe UI", 8, "bold"),
            padx=9,
            pady=3,
            command=self.definir_inicio_no_selecionado,
        ).pack(side="right")

        box_filtro = tk.Frame(
            hdr_tbl,
            bg=CORES["bg_input"],
            highlightbackground=CORES["border_strong"],
            highlightthickness=1,
            padx=6,
            pady=2,
        )
        box_filtro.pack(side="right", padx=(0, 6))

        tk.Label(
            box_filtro,
            text="🔍",
            bg=CORES["bg_input"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 8),
        ).pack(side="left", padx=(0, 3))

        self.entry_filtro = tk.Entry(
            box_filtro,
            textvariable=self.var_filtro_tabela,
            width=15,
            bg=CORES["bg_input"],
            fg=CORES["fg_muted"],
            insertbackground=CORES["fg_text"],
            relief="flat",
            bd=0,
            font=("Segoe UI", 8),
        )
        self.entry_filtro.pack(side="left")
        self.entry_filtro.insert(0, "Filtrar...")
        self.entry_filtro.bind("<FocusIn>", self._ao_focar_filtro)
        self.entry_filtro.bind("<FocusOut>", self._ao_sair_filtro)
        self.entry_filtro.bind("<KeyRelease>", lambda _e: self._atualizar_tabela(manter_selecao=True))

        # Barra integrada de separação por Abas + adição rápida de Projeto direto na tabela
        self.barra_abas_proj = tk.Frame(
            frame_lista,
            bg=CORES["bg_card_alt"],
            highlightbackground=CORES["border"],
            highlightthickness=1,
            padx=7,
            pady=3,
        )
        self.barra_abas_proj.pack(fill="x", pady=(0, 5))

        self.frame_chips_abas = tk.Frame(self.barra_abas_proj, bg=CORES["bg_card_alt"])
        self.frame_chips_abas.pack(side="left", fill="x", expand=True)

        tk.Label(
            self.frame_chips_abas,
            text="Nenhuma aba carregada",
            bg=CORES["bg_card_alt"],
            fg=CORES["fg_muted"],
            font=("Segoe UI", 7),
        ).pack(side="left")

        box_proj_inline = tk.Frame(self.barra_abas_proj, bg=CORES["bg_card_alt"])
        box_proj_inline.pack(side="right")

        tk.Label(
            box_proj_inline,
            textvariable=self.lbl_aba_proj_tabela,
            bg=CORES["bg_card_elev"],
            fg=CORES["cyan"],
            font=("Segoe UI", 7, "bold"),
            padx=6,
            pady=2,
            highlightbackground=CORES["border_strong"],
            highlightthickness=1,
        ).pack(side="left", padx=(6, 5))

        self.entry_proj_tabela = ttk.Entry(
            box_proj_inline,
            textvariable=self.var_proj_aba_tabela,
            width=15,
            style="Apont.TEntry",
            state="disabled",
        )
        self.entry_proj_tabela.pack(side="left", padx=(0, 4))
        self.entry_proj_tabela.bind("<Return>", lambda _e: self.aplicar_projeto_aba_tabela(avancar_proxima=True))

        self.btn_aplicar_proj_tabela = BotaoModerno(
            box_proj_inline,
            text="✓ Projeto",
            bg_normal=CORES["emerald"],
            bg_hover=CORES["emerald_hover"],
            fg_normal="#FFFFFF",
            border_color="#34D399",
            font=("Segoe UI", 7, "bold"),
            padx=8,
            pady=2,
            command=lambda: self.aplicar_projeto_aba_tabela(avancar_proxima=True),
            state="disabled",
        )
        self.btn_aplicar_proj_tabela.pack(side="left")

        # Dock inferior integrado para Romaneios — empacotado PRIMEIRO com side="bottom"
        # para NUNCA ser cortado quando a janela for redimensionada
        barra_rom = tk.Frame(frame_lista, bg=CORES["bg_card"])
        barra_rom.pack(side="bottom", fill="x")

        tk.Frame(frame_lista, bg=CORES["border"], height=1).pack(side="bottom", fill="x", pady=(6, 6))

        # Treeview AMPLIADA ocupando todo o espaço restante da tabela
        topo_tree = tk.Frame(frame_lista, bg=CORES["bg_card"])
        topo_tree.pack(fill="both", expand=True)

        colunas_prev = (
            "Item", "Aba", "Projeto", "Data / Hora", "Produção", "Km Ini", "Km Fim", "Comp.",
            "Pista", "Faixa", "Placa", "Rom.", "Larg.", "Esp.", "Peso(t)", "Status"
        )
        self.tree = ttk.Treeview(
            topo_tree,
            columns=colunas_prev,
            show="headings",
            height=12,
            selectmode="extended",
            style="Apont.Treeview",
        )
        larguras = {
            "Item": 30, "Aba": 50, "Projeto": 62, "Data / Hora": 110, "Produção": 60, "Km Ini": 48, "Km Fim": 48,
            "Comp.": 42, "Pista": 64, "Faixa": 58, "Placa": 62, "Rom.": 44, "Larg.": 38, "Esp.": 36,
            "Peso(t)": 52, "Status": 62,
        }
        for col in colunas_prev:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=larguras[col], anchor="center", minwidth=32, stretch=True)

        self.tree.tag_configure("par", background=CORES["bg_card"])
        self.tree.tag_configure("impar", background=CORES["bg_zebra"])
        self.tree.tag_configure("com_romaneio", foreground=CORES["fg_text"])
        self.tree.tag_configure("status_concluido", foreground=CORES["ok_fg"])
        self.tree.tag_configure("status_andamento", foreground=CORES["cyan"])
        self.tree.tag_configure(
            "sep_aba_ok",
            background="#102938",
            foreground="#34D399",
            font=("Segoe UI", 8, "bold"),
        )
        self.tree.tag_configure(
            "sep_aba_warn",
            background="#2B1F10",
            foreground="#FDE68A",
            font=("Segoe UI", 8, "bold"),
        )

        scroll_y = ttk.Scrollbar(topo_tree, orient="vertical", command=self.tree.yview, style="Apont.Vertical.TScrollbar")
        self.tree.configure(yscrollcommand=scroll_y.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll_y.pack(side="right", fill="y")

        self.tree.bind("<<TreeviewSelect>>", self._ao_selecionar_item_tabela)
        self.tree.bind("<Double-1>", self._ao_duplo_clique_tabela)

        tk.Label(
            barra_rom,
            textvariable=self.item_romaneio_label,
            bg=CORES["bg_card_alt"],
            fg=CORES["fg_secondary"],
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=4,
            highlightbackground=CORES["border"],
            highlightthickness=1,
        ).pack(side="left", padx=(0, 6))

        self.entry_romaneio = ttk.Entry(barra_rom, textvariable=self.valor_romaneio_edit, width=13, style="Apont.TEntry")
        self.entry_romaneio.pack(side="left", padx=(0, 6))
        self.entry_romaneio.bind("<Return>", lambda _e: self.salvar_romaneio_selecionados(avancar=True))

        self.btn_seq = BotaoModerno(
            barra_rom,
            text="⇄ Seq. (+1)",
            bg_normal=CORES["bg_card_elev"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_secondary"],
            border_color=CORES["border_strong"],
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=4,
            command=self._alternar_seq_romaneio,
        )
        self.btn_seq.pack(side="left", padx=(0, 5))

        BotaoModerno(
            barra_rom,
            text="✓ Aplicar",
            bg_normal="#0EA5E9",
            bg_hover="#0284C7",
            fg_normal="#FFFFFF",
            border_color="#38BDF8",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
            command=lambda: self.salvar_romaneio_selecionados(avancar=True),
        ).pack(side="left", padx=(0, 5))

        BotaoModerno(
            barra_rom,
            text="✕ Limpar Sel.",
            bg_normal=CORES["bg_card_elev"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_secondary"],
            border_color=CORES["border_strong"],
            font=("Segoe UI", 8),
            padx=8,
            pady=4,
            command=self.limpar_romaneio_selecionados,
        ).pack(side="left")

        BotaoModerno(
            barra_rom,
            text="Limpar Todos",
            bg_normal=CORES["brand_red_soft"],
            bg_hover=CORES["danger"],
            fg_normal=CORES["err_fg"],
            border_color=CORES["brand_red_border"],
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=4,
            command=self.limpar_todos_romaneios,
        ).pack(side="right")

        BotaoModerno(
            barra_rom,
            text="☰ Sel. Todos",
            bg_normal=CORES["bg_card_elev"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_text"],
            border_color=CORES["border_strong"],
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=4,
            command=self.selecionar_todos_tabela,
        ).pack(side="right", padx=(0, 5))

        paned.add(frame_lista, weight=6)

    def _montar_card_log(self, paned):
        frame_log = tk.Frame(
            paned,
            bg=CORES["bg_card"],
            highlightbackground=CORES["border"],
            highlightthickness=1,
            padx=10,
            pady=6,
        )

        topo_log = tk.Frame(frame_log, bg=CORES["bg_card"])
        topo_log.pack(fill="x", pady=(0, 5))

        tk.Label(
            topo_log,
            text="⚡ Console em Tempo Real",
            bg=CORES["bg_card"],
            fg=CORES["fg_text"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")

        tk.Label(
            topo_log,
            text="⚠ Emergência: mouse no canto superior esquerdo para parar",
            bg=CORES["brand_red_soft"],
            fg=CORES["err_fg"],
            font=("Segoe UI", 7, "bold"),
            padx=7,
            pady=2,
            highlightbackground=CORES["brand_red_border"],
            highlightthickness=1,
        ).pack(side="left", padx=(8, 0))

        BotaoModerno(
            topo_log,
            text="🗑 Limpar Log",
            bg_normal=CORES["bg_card_elev"],
            bg_hover=CORES["bg_subtle_hover"],
            fg_normal=CORES["fg_secondary"],
            border_color=CORES["border_strong"],
            font=("Segoe UI", 7),
            padx=8,
            pady=2,
            command=self.limpar_log,
        ).pack(side="right")

        box_txt_log = tk.Frame(
            frame_log,
            bg=CORES["bg_log"],
            highlightbackground=CORES["border"],
            highlightthickness=1,
        )
        box_txt_log.pack(fill="both", expand=True)

        self.txt_log = tk.Text(
            box_txt_log,
            height=4,
            state="disabled",
            bg=CORES["bg_log"],
            fg=CORES["fg_text"],
            insertbackground=CORES["fg_text"],
            selectbackground=CORES["accent"],
            selectforeground="#FFFFFF",
            relief="flat",
            borderwidth=0,
            padx=8,
            pady=5,
            font=("Consolas", 8),
            wrap="word",
        )
        self.txt_log.tag_configure("hora", foreground="#22C55E")
        self.txt_log.tag_configure("info", foreground=CORES["fg_secondary"])
        self.txt_log.tag_configure("ok", foreground=CORES["ok_fg"])
        self.txt_log.tag_configure("aviso", foreground=CORES["warn_fg"])
        self.txt_log.tag_configure("erro", foreground=CORES["err_fg"])
        self.txt_log.tag_configure("destaque", foreground=CORES["cyan"], font=("Consolas", 8, "bold"))

        scroll_log = ttk.Scrollbar(
            box_txt_log, orient="vertical", command=self.txt_log.yview, style="Apont.Vertical.TScrollbar"
        )
        self.txt_log.configure(yscrollcommand=scroll_log.set)
        self.txt_log.pack(side="left", fill="both", expand=True)
        scroll_log.pack(side="right", fill="y")

        paned.add(frame_log, weight=1)

    # =========================================================================
    # FILTRO DA TABELA, KPIs, STATUS, PROJETO E LOG COLORIDO
    # =========================================================================
    def _ao_focar_filtro(self, _e=None):
        if self._filtro_placeholder_ativo:
            self._filtro_placeholder_ativo = False
            self.entry_filtro.delete(0, "end")
            self.entry_filtro.configure(fg=CORES["fg_text"])

    def _ao_sair_filtro(self, _e=None):
        if not self.var_filtro_tabela.get().strip():
            self._filtro_placeholder_ativo = True
            self.entry_filtro.delete(0, "end")
            self.entry_filtro.insert(0, "Filtrar...")
            self.entry_filtro.configure(fg=CORES["fg_muted"])

    def _obter_termo_filtro(self):
        if self._filtro_placeholder_ativo:
            return ""
        return remover_acentos(self.var_filtro_tabela.get().strip()).lower()

    def _alternar_seq_romaneio(self):
        novo = not self.romaneio_sequencial.get()
        self.romaneio_sequencial.set(novo)
        if novo:
            self.btn_seq.definir_cores(CORES["accent_soft"], CORES["accent"], CORES["cyan"], CORES["accent_border"])
        else:
            self.btn_seq.definir_cores(
                CORES["bg_card_elev"], CORES["bg_subtle_hover"], CORES["fg_secondary"], CORES["border_strong"]
            )

    def _atualizar_badge_online(self, texto, cor_dot, cor_bg, cor_borda):
        def _upd():
            if hasattr(self, "pill_online"):
                self.pill_online.configure(bg=cor_bg, highlightbackground=cor_borda)
                self.lbl_online_dot.configure(bg=cor_bg, fg=cor_dot)
                self.lbl_online_txt.configure(bg=cor_bg, fg=cor_dot, text=texto)

        self._ui_after(_upd)

    def _definir_status_item(self, idx, status_txt):
        if 0 <= idx < len(self.registros):
            self.registros[idx]["_status"] = status_txt
            self._ui_after(lambda i=idx: self._atualizar_linha_tabela(i))

    def _ao_mudar_linha_inicial(self, *_args):
        try:
            ini = int(self.linha_inicial.get())
        except Exception:
            ini = 1
        if hasattr(self, "kpi_progresso_estado_var") and not self.rodando:
            self.kpi_progresso_estado_var.set(f"Início #{max(1, ini)}")

    def _calcular_peso_registro_ui(self, r):
        """Retorna (peso_str_ativo, calc_dict) para um registro conforme configuração da tela."""
        proj = self._obter_projeto_da_aba(r.get("Aba", ""))
        calc = calcular_peso_teorico_segmento(
            r.get("Km Inicial", ""),
            r.get("Km Final", ""),
            r.get("Largura (m)", ""),
            r.get("Espessura (cm)", ""),
            proj,
            self.densidades_projetos,
        )
        peso_pdc = r.get("Peso PDC (t)", r.get("Peso (t)", ""))
        if self.usar_peso_calculado.get() and calc["ok"]:
            return calc["peso_str"], calc
        return peso_pdc, calc

    def _resumo_peso_registros_ui(self, registros):
        """
        Calcula (soma_peso, qtd_placas_unicas, qtd_calculados, soma_comp_m).
        - Com cálculo automático ativo: soma cada segmento calculado (e faz fallback
          sem repetição de placa apenas para eventuais linhas não calculáveis).
        - Com cálculo automático desligado: mantém soma sem repetição de placas da PDC.
        """
        placas_vistas = set()
        soma_comp = 0.0
        for r in registros:
            p_norm = normalizar_chave(r.get("Placa", ""))
            if p_norm:
                placas_vistas.add(p_norm)
            comp_d = calcular_comprimento_segmento_m(r.get("Km Inicial", ""), r.get("Km Final", ""))
            if comp_d is not None:
                soma_comp += float(comp_d)

        if not self.usar_peso_calculado.get():
            regs_pdc = [
                {"Placa": r.get("Placa", ""), "Peso (t)": r.get("Peso PDC (t)", r.get("Peso (t)", ""))}
                for r in registros
            ]
            soma_p, n_pl = _calcular_peso_total_sem_repeticao(regs_pdc)
            return soma_p, n_pl, 0, soma_comp

        soma_calc = 0.0
        qtd_calc = 0
        nao_calc = []
        for r in registros:
            _, calc = self._calcular_peso_registro_ui(r)
            if calc["ok"]:
                soma_calc += calc["peso_t"]
                qtd_calc += 1
            else:
                nao_calc.append({"Placa": r.get("Placa", ""), "Peso (t)": r.get("Peso PDC (t)", r.get("Peso (t)", ""))})

        if nao_calc:
            soma_fb, _ = _calcular_peso_total_sem_repeticao(nao_calc)
            soma_calc += soma_fb

        return round(soma_calc, 2), len(placas_vistas), qtd_calc, soma_comp

    def _ao_alternar_peso_calculado(self):
        if self.registros and hasattr(self, "tree"):
            for i in range(len(self.registros)):
                self._atualizar_linha_tabela(i)
            self._atualizar_todos_separadores_tabela()
        self._atualizar_visual_projeto()
        self._atualizar_kpis()
        if self.usar_peso_calculado.get():
            self.log("Cálculo automático de peso por segmento e projeto ATIVADO.", "ok")
        else:
            self.log("Cálculo automático de peso DESATIVADO (usando peso original da planilha PDC).", "info")

    def abrir_densidades_projetos(self):
        if self.rodando:
            messagebox.showinfo(
                "Em execução", "Pare a automação antes de alterar as densidades dos projetos.", parent=self._janela_pai()
            )
            return

        def _ao_salvar_dens(novo_mapa):
            self.densidades_projetos = dict(novo_mapa)
            if self.registros and hasattr(self, "tree"):
                for i in range(len(self.registros)):
                    self._atualizar_linha_tabela(i)
                self._atualizar_todos_separadores_tabela()
            self._atualizar_visual_projeto()
            self._atualizar_kpis()
            self.log(f"Tabela de densidades atualizada ({len(self.densidades_projetos)} projeto(s)).", "ok")

        DialogDensidadesProjetos(self.container, self.densidades_projetos, _ao_salvar_dens)

    def _atualizar_kpis(self):
        total = len(self.registros)
        if total == 0:
            self.kpi_lancamentos_var.set("0")
            self.kpi_lancamentos_sub_var.set("Aba: —")
            self.kpi_peso_var.set("0,00 t")
            self.kpi_peso_sub_var.set("0 placas")
            self.kpi_romaneios_var.set("0 / 0")
            self.kpi_romaneios_sub_var.set("Aguardando")
            return

        aba_txt = self.aba_selecionada.get() or "Única"
        self.kpi_lancamentos_var.set(str(total))
        self.kpi_lancamentos_sub_var.set(f"Aba: {aba_txt}")

        soma_peso, placas_unicas, qtd_calc, _ = self._resumo_peso_registros_ui(self.registros)
        self.kpi_peso_var.set(_formatar_peso_total_br(soma_peso))
        if self.usar_peso_calculado.get():
            if qtd_calc == total:
                self.kpi_peso_sub_var.set(f"Calc. ({qtd_calc}/{total}) • {placas_unicas} pl.")
            elif qtd_calc > 0:
                self.kpi_peso_sub_var.set(f"Parcial ({qtd_calc}/{total}) • {placas_unicas} pl.")
            else:
                self.kpi_peso_sub_var.set(f"PDC (defina Proj.) • {placas_unicas} pl.")
        else:
            self.kpi_peso_sub_var.set(f"PDC • {placas_unicas} placa(s) única(s)")

        com_rom = sum(1 for r in self.registros if r.get("Romaneio", "").strip())
        self.kpi_romaneios_var.set(f"{com_rom} / {total}")
        faltam = total - com_rom
        if faltam == 0:
            self.kpi_romaneios_sub_var.set("Todos ✓")
        else:
            acao = "manual" if self.pausar_romaneio_vazio.get() else "pular"
            self.kpi_romaneios_sub_var.set(f"{faltam} vazio • {acao}")

    def definir_inicio_no_selecionado(self):
        if self.rodando or not self.registros:
            return
        if not self.indices_selecionados:
            # Se o usuário selecionou uma faixa separadora de aba, começa no 1º item daquela aba
            sel = self.tree.selection()
            aba_sel = self._mapa_sep_aba.get(sel[0]) if sel else None
            if aba_sel:
                idx_aba = next((i for i, r in enumerate(self.registros) if r.get("Aba", "") == aba_sel), None)
                if idx_aba is not None:
                    self.linha_inicial.set(idx_aba + 1)
                    self.log(f"Início da automação ajustado para a aba '{aba_sel}' (Item #{idx_aba + 1}).", "ok")
                    self._definir_status(
                        f"Início definido na aba '{aba_sel}' (Item #{idx_aba + 1} de {len(self.registros)}).",
                        CORES["info_fg"],
                    )
                    return
            messagebox.showinfo(
                "Selecione um item",
                "Clique primeiro no item (ou na faixa da aba) onde deseja começar.",
                parent=self._janela_pai(),
            )
            return
        primeiro_sel = self.indices_selecionados[0] + 1
        self.linha_inicial.set(primeiro_sel)
        self.log(f"Início da automação ajustado para o Item #{primeiro_sel}.", "ok")
        self._definir_status(f"Início definido no Item #{primeiro_sel} de {len(self.registros)}.", CORES["info_fg"])

    def _abas_pdc_ativas_para_projetos(self):
        """Retorna a lista de abas PDC relevantes para configuração individual de projetos."""
        if self.resumo_abas_pdc:
            return [item["aba"] for item in self.resumo_abas_pdc]
        abas_regs = list(dict.fromkeys(r.get("Aba", "") for r in self.registros if r.get("Aba", "")))
        if abas_regs:
            return abas_regs
        return list(self.abas_disponiveis)

    def _obter_projeto_da_aba(self, nome_aba):
        """Retorna o projeto individual da aba ou, se vazio, o projeto padrão global."""
        proj_ind = self.projetos_por_aba.get(nome_aba, "").strip()
        if proj_ind:
            return proj_ind
        if self.aba_selecionada.get() == OPCAO_TODAS_ABAS:
            return self.projeto_padrao_todas_abas.strip()
        return self.produto_fixo.get().strip()

    def _definir_texto_campo_projeto(self, texto):
        self._atualizando_campo_projeto = True
        try:
            self.produto_fixo.set(texto)
        finally:
            self._atualizando_campo_projeto = False
        self._atualizar_visual_projeto()

    def _atualizar_visual_projeto(self):
        if not hasattr(self, "box_projeto"):
            return
        aba_atual = self.aba_selecionada.get()
        eh_todas = (aba_atual == OPCAO_TODAS_ABAS)
        abas_pdc = self._abas_pdc_ativas_para_projetos()
        qtd_abas = len(abas_pdc)
        qtd_def = sum(1 for a in abas_pdc if self.projetos_por_aba.get(a, "").strip())

        if hasattr(self, "btn_projetos_aba"):
            if qtd_abas >= 1 and not self.rodando:
                self.btn_projetos_aba.configure(
                    state="normal",
                    text=f"📋 Por Aba ({qtd_def}/{qtd_abas})" if qtd_abas > 1 else "📋 Por Aba",
                )
            else:
                self.btn_projetos_aba.configure(state="disabled", text="📋 Por Aba")

        valor = self.produto_fixo.get().strip()
        if eh_todas and qtd_abas > 0:
            if qtd_def == qtd_abas:
                bg_c = CORES["emerald_bg"]
                bd_c = CORES["emerald_border"]
                fg_c = CORES["ok_fg"]
                pill_txt = f"{qtd_def}/{qtd_abas} abas ✓"
            elif valor:
                bg_c = CORES["emerald_bg"]
                bd_c = CORES["emerald_border"]
                fg_c = CORES["ok_fg"]
                pill_txt = f"Padrão + {qtd_def}/{qtd_abas} ✓"
            elif qtd_def > 0:
                bg_c = CORES["warn_bg"]
                bd_c = CORES["warn_border"]
                fg_c = CORES["warn_fg"]
                pill_txt = f"⚠ {qtd_def}/{qtd_abas} abas"
            else:
                bg_c = CORES["warn_bg"]
                bd_c = CORES["warn_border"]
                fg_c = CORES["warn_fg"]
                pill_txt = "⚠ Definir abas"
        elif valor:
            _, dens_v = obter_densidade_projeto(valor, self.densidades_projetos)
            bg_c = CORES["emerald_bg"]
            bd_c = CORES["emerald_border"]
            fg_c = CORES["ok_fg"]
            if self.usar_peso_calculado.get():
                if dens_v:
                    pill_txt = f"d={dens_v:.3f} ✓".replace(".", ",")
                else:
                    pill_txt = "Pronto (s/ dens.)"
            else:
                pill_txt = "Pronto ✓"
        else:
            bg_c = CORES["warn_bg"]
            bd_c = CORES["warn_border"]
            fg_c = CORES["warn_fg"]
            pill_txt = "⚠ Em branco"

        self.box_projeto.configure(bg=bg_c, highlightbackground=bd_c, highlightcolor=bd_c)
        self.entry_projeto.configure(bg=bg_c, fg=fg_c)
        self.lbl_status_projeto_pill.configure(bg=bg_c, fg=fg_c, text=pill_txt)

    def _ao_editar_projeto(self, *_args):
        valor = self.produto_fixo.get().strip()
        if not self._atualizando_campo_projeto:
            aba_atual = self.aba_selecionada.get()
            if aba_atual and aba_atual != OPCAO_TODAS_ABAS:
                self.projetos_por_aba[aba_atual] = valor
            else:
                self.projeto_padrao_todas_abas = valor
            self.projeto_confirmado_nesta_aba = False
            if self.registros and hasattr(self, "tree"):
                for i in range(len(self.registros)):
                    self._atualizar_linha_tabela(i)
                self._atualizar_todos_separadores_tabela()
                self._atualizar_barra_abas_tabela()
                self._atualizar_kpis()
        self._atualizar_visual_projeto()

    def abrir_projetos_por_aba(self):
        if self.rodando:
            messagebox.showinfo(
                "Em execução", "Pare a automação antes de alterar os Projetos por aba.", parent=self._janela_pai()
            )
            return
        if not self.caminho_atual and not self.registros:
            messagebox.showinfo(
                "Selecione uma planilha",
                "Carregue primeiro uma planilha PDC (.xlsx) para configurar os projetos por aba.",
                parent=self._janela_pai(),
            )
            return

        resumo = list(self.resumo_abas_pdc)
        if not resumo:
            abas_unicas = list(dict.fromkeys(r.get("Aba", "") for r in self.registros if r.get("Aba", "")))
            for a in abas_unicas:
                regs_a = [r for r in self.registros if r.get("Aba", "") == a]
                resumo.append({"aba": a, "qtd": len(regs_a), "equipe": regs_a[0].get("Equipe", "") if regs_a else ""})

        if not resumo:
            messagebox.showwarning(
                "Sem abas PDC", "Nenhuma aba com lançamentos PDC foi encontrada nesta planilha.", parent=self._janela_pai()
            )
            return

        def _ao_salvar_modal(mapa_novo, ativar_todas):
            self.projetos_por_aba.update(mapa_novo)
            self.projeto_confirmado_nesta_aba = False

            aba_atual = self.aba_selecionada.get()
            if ativar_todas and len(self.abas_disponiveis) > 1:
                self.modo_operacao.set("automatico")
                self._sincronizando_todas_abas = True
                self.processar_todas_abas_auto.set(True)
                self._sincronizando_todas_abas = False
                if aba_atual != OPCAO_TODAS_ABAS:
                    self._ultima_aba_individual = aba_atual
                    self.aba_selecionada.set(OPCAO_TODAS_ABAS)
                    self._carregar_aba(OPCAO_TODAS_ABAS, silencioso=False)
                self._ao_mudar_modo()
            else:
                if aba_atual and aba_atual != OPCAO_TODAS_ABAS:
                    self._definir_texto_campo_projeto(self.projetos_por_aba.get(aba_atual, ""))
                else:
                    self._atualizar_visual_projeto()
                for i in range(len(self.registros)):
                    self._atualizar_linha_tabela(i)
                self._atualizar_todos_separadores_tabela()
                self._atualizar_barra_abas_tabela()
                self._atualizar_kpis()

            definidos = [f"{a}: {p}" for a, p in mapa_novo.items() if p]
            if definidos:
                self.log(f"Projetos por aba salvos -> {' | '.join(definidos)}", "ok")
            else:
                self.log("Projetos individuais por aba limpos.", "info")

        DialogProjetosPorAba(
            self.container,
            resumo_abas=resumo,
            projetos_iniciais=self.projetos_por_aba,
            callback_salvar=_ao_salvar_modal,
            mostrar_botao_juntar=(len(self.abas_disponiveis) > 1),
            densidades_projetos=self.densidades_projetos,
        )

    def _ao_alternar_todas_abas(self):
        if self._sincronizando_todas_abas:
            return
        if self.rodando:
            self._sincronizando_todas_abas = True
            self.processar_todas_abas_auto.set(self.aba_selecionada.get() == OPCAO_TODAS_ABAS)
            self._sincronizando_todas_abas = False
            return

        quer_todas = bool(self.processar_todas_abas_auto.get())
        if not self.caminho_atual:
            self._ao_mudar_modo()
            return

        if quer_todas:
            if len(self.abas_disponiveis) <= 1:
                self._sincronizando_todas_abas = True
                self.processar_todas_abas_auto.set(False)
                self._sincronizando_todas_abas = False
                self.log("Esta planilha possui apenas 1 aba.", "info")
                self._ao_mudar_modo()
                return
            aba_atual = self.aba_selecionada.get()
            if aba_atual and aba_atual != OPCAO_TODAS_ABAS:
                self._ultima_aba_individual = aba_atual
            if aba_atual != OPCAO_TODAS_ABAS:
                self.aba_selecionada.set(OPCAO_TODAS_ABAS)
                self.projeto_confirmado_nesta_aba = False
                self._carregar_aba(OPCAO_TODAS_ABAS, silencioso=False)
        else:
            if self.aba_selecionada.get() == OPCAO_TODAS_ABAS:
                alvo = self._ultima_aba_individual if self._ultima_aba_individual in self.abas_disponiveis else (
                    self.abas_disponiveis[0] if self.abas_disponiveis else ""
                )
                if alvo:
                    self.aba_selecionada.set(alvo)
                    self.projeto_confirmado_nesta_aba = False
                    self._carregar_aba(alvo, silencioso=False)

        self._ao_mudar_modo()

    def _definir_status(self, texto, cor=None):
        cor_final = cor or CORES["ok_fg"]

        def _upd():
            self.status_execucao.set(texto)
            self.lbl_status_dot.configure(fg=cor_final)
            self.lbl_status.configure(fg=cor_final if cor_final != CORES["ok_fg"] else CORES["fg_secondary"])

        self._ui_after(_upd)

    def _atualizar_progresso(self, atual, total):
        def _upd():
            tot = max(0, int(total))
            at = max(0, min(int(atual), tot)) if tot > 0 else 0
            pct = int(round((at / tot) * 100)) if tot > 0 else 0
            self.kpi_progresso_pct_var.set(f"{pct}%")
            self.kpi_progresso_sub_var.set(f"{at}/{tot} itens")
            if tot > 0 and at >= tot:
                self.kpi_progresso_estado_var.set("Concluído")
            elif self.rodando:
                self.kpi_progresso_estado_var.set("Rodando")
            else:
                self.kpi_progresso_estado_var.set("Pronto")
            self.barra_progresso.atualizar(at, max(1, tot))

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

    def _estilizar_card_modo(self, trio, ativo):
        frame, lbl_top, lbl_sub = trio
        if ativo:
            frame.configure(bg=CORES["accent_soft"], highlightbackground=CORES["accent_border"], highlightthickness=2)
            lbl_top.configure(bg=CORES["accent_soft"], fg="#FFFFFF")
            lbl_sub.configure(bg=CORES["accent_soft"], fg=CORES["info_fg"])
        else:
            frame.configure(bg=CORES["bg_input"], highlightbackground=CORES["border"], highlightthickness=1)
            lbl_top.configure(bg=CORES["bg_input"], fg=CORES["fg_secondary"])
            lbl_sub.configure(bg=CORES["bg_input"], fg=CORES["fg_muted"])

    def _atualizar_resumo_fluxo_seguro(self):
        if hasattr(self, "box_opts_auto") and hasattr(self, "btn_iniciar"):
            self._ao_mudar_modo()

    def _ao_mudar_modo(self):
        eh_semi = self.modo_operacao.get() == "semiautomatico"
        vazio_acao = "pausa manual" if self.pausar_romaneio_vazio.get() else "pula (6 Enters)"
        try:
            tempo_s = float(self.tempo_salvamento.get())
        except Exception:
            tempo_s = 4.5

        self._estilizar_card_modo(self._card_modo_semi, eh_semi)
        self._estilizar_card_modo(self._card_modo_auto, not eh_semi)
        self.spin_f2.configure(state="normal")

        if eh_semi:
            self.box_opts_auto.pack_forget()
            self.box_opts_semi.pack(fill="x")
            self.spin_espera.configure(state="disabled")
            acao_final = f"F3 ({tempo_s:.1f}s)" if self.salvar_no_semiauto.get() else "salva manual"
            self.desc_modo.set(f"F2 → até 3 Enters → preenche • Rom.: {vazio_acao} • {acao_final}")
            self.btn_iniciar.configure(text="▶  Iniciar Semiautomático")
        else:
            self.box_opts_semi.pack_forget()
            self.box_opts_auto.pack(fill="x")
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
                prox_txt = "mesmo ponto" if self.clicar_data_proximos.get() else f"{qtd_ent} Enters"
                ent1_txt = f"+{qtd_ent_1} Enter" if qtd_ent_1 > 0 else "direto"
                self.desc_modo.set(f"1º: clique Data ({ent1_txt}) • Próx: F2→{prox_txt} • F3 ({tempo_s:.1f}s)")
            else:
                self.spin_espera.configure(state="normal")
                prox_txt = "Data salva" if (self.clicar_data_proximos.get() and self.pos_data) else f"{qtd_ent} Enters"
                self.desc_modo.set(f"1º: F2→{qtd_ent_1} Enter • Próx: F2→{prox_txt} • F3 ({tempo_s:.1f}s)")
            if self.aba_selecionada.get() == OPCAO_TODAS_ABAS and len(self.resumo_abas_pdc) > 1:
                self.btn_iniciar.configure(text=f"▶  Iniciar Auto ({len(self.resumo_abas_pdc)} Abas)")
            else:
                self.btn_iniciar.configure(text="▶  Iniciar Automático")

        if self.registros:
            self._atualizar_tabela(manter_selecao=True)
        self._atualizar_kpis()

    # =========================================================================
    # SELEÇÃO MÚLTIPLA E EDIÇÃO DE ROMANEIOS (COMPATÍVEL COM FILTRO ATIVO)
    # =========================================================================
    def _chave_romaneio(self, reg, idx_fallback):
        return (reg.get("Aba", ""), reg.get("_idx_aba", idx_fallback))

    def _fechar_editor_inline_projeto(self):
        if self._editor_inline_proj is not None:
            try:
                self._editor_inline_proj.destroy()
            except Exception:
                pass
            self._editor_inline_proj = None

    def _selecionar_aba_na_tabela(self, aba, rolar=True, focar_projeto=False):
        """Define a aba ativa na barra de Projeto da tabela e opcionalmente rola até ela."""
        if not aba:
            return
        self._aba_ativa_tabela = aba
        nome_curto = aba if len(aba) <= 14 else (aba[:12] + "…")
        self.lbl_aba_proj_tabela.set(f"Proj. [{nome_curto}]:")
        self.var_proj_aba_tabela.set(self.projetos_por_aba.get(aba, ""))
        self._atualizar_barra_abas_tabela()

        if rolar:
            sep_iid = self._aba_para_sep_iid.get(aba)
            if sep_iid and self.tree.exists(sep_iid):
                self.tree.see(sep_iid)
                self.tree.selection_set(sep_iid)

        if focar_projeto and not self.rodando:
            self.entry_proj_tabela.focus_set()
            self.entry_proj_tabela.select_range(0, "end")

    def _definir_projeto_para_aba(self, aba, valor):
        """Aplica o projeto informado para uma aba específica e atualiza tabela, separador e sidebar."""
        valor = str(valor or "").strip()
        if not aba:
            return
        self.projetos_por_aba[aba] = valor
        self.projeto_confirmado_nesta_aba = False

        if self.aba_selecionada.get() == aba:
            self._definir_texto_campo_projeto(valor)
        else:
            self._atualizar_visual_projeto()

        for i, r in enumerate(self.registros):
            if r.get("Aba", "") == aba:
                self._atualizar_linha_tabela(i)

        self._atualizar_separador_aba(aba)
        self._atualizar_barra_abas_tabela()
        self._atualizar_kpis()

        if valor:
            _, dens_aba = obter_densidade_projeto(valor, self.densidades_projetos)
            info_d = f" (densidade {dens_aba:.3f} g/cm³)".replace(".", ",") if dens_aba else ""
            self.log(f"Projeto da aba '{aba}' definido como '{valor}'{info_d}.", "ok")
        else:
            self.log(f"Projeto da aba '{aba}' limpo.", "info")

    def aplicar_projeto_aba_tabela(self, avancar_proxima=False):
        if self.rodando or not self.registros:
            return
        aba = self._aba_ativa_tabela
        if not aba:
            abas_vis = list(dict.fromkeys(r.get("Aba", "") for r in self.registros if r.get("Aba", "")))
            aba = abas_vis[0] if abas_vis else ""
        if not aba:
            return

        valor = self.var_proj_aba_tabela.get().strip()
        self._definir_projeto_para_aba(aba, valor)

        if avancar_proxima:
            abas_vis = list(dict.fromkeys(r.get("Aba", "") for r in self.registros if r.get("Aba", "")))
            if len(abas_vis) > 1 and aba in abas_vis:
                pos = abas_vis.index(aba)
                ordem_busca = abas_vis[pos + 1:] + abas_vis[:pos]
                prox_vazia = next((a for a in ordem_busca if not self.projetos_por_aba.get(a, "").strip()), None)
                prox_aba = prox_vazia or (abas_vis[pos + 1] if pos + 1 < len(abas_vis) else None)
                if prox_aba:
                    self._selecionar_aba_na_tabela(prox_aba, rolar=True, focar_projeto=True)

    def _abrir_editor_inline_projeto(self, iid_alvo, aba):
        """Abre um campo de edição flutuante diretamente sobre a coluna Projeto da faixa da aba."""
        if self.rodando or not aba or not self.tree.exists(iid_alvo):
            return
        self._fechar_editor_inline_projeto()
        self._selecionar_aba_na_tabela(aba, rolar=False, focar_projeto=False)

        bbox = self.tree.bbox(iid_alvo, column="Projeto")
        if not bbox:
            self._selecionar_aba_na_tabela(aba, rolar=True, focar_projeto=True)
            return

        x, y, w, h = bbox
        larg = max(w + 26, 130)
        var_inline = tk.StringVar(self.tree, value=self.projetos_por_aba.get(aba, ""))

        ent = tk.Entry(
            self.tree,
            textvariable=var_inline,
            bg="#0B1929",
            fg="#FFFFFF",
            insertbackground="#22D3EE",
            relief="solid",
            bd=1,
            highlightthickness=1,
            highlightbackground="#38BDF8",
            highlightcolor="#38BDF8",
            font=("Segoe UI", 8, "bold"),
        )
        ent.place(x=x, y=y, width=larg, height=h)
        ent.focus_set()
        ent.select_range(0, "end")
        self._editor_inline_proj = ent

        salvo = {"feito": False}

        def _salvar(_e=None):
            if salvo["feito"]:
                return
            salvo["feito"] = True
            val = var_inline.get().strip()
            self._fechar_editor_inline_projeto()
            self._definir_projeto_para_aba(aba, val)
            if self._aba_ativa_tabela == aba:
                self.var_proj_aba_tabela.set(val)

        def _cancelar(_e=None):
            salvo["feito"] = True
            self._fechar_editor_inline_projeto()

        ent.bind("<Return>", _salvar)
        ent.bind("<KP_Enter>", _salvar)
        ent.bind("<Escape>", _cancelar)
        ent.bind("<FocusOut>", _salvar)

    def _atualizar_barra_abas_tabela(self):
        if not hasattr(self, "frame_chips_abas") or not self.frame_chips_abas.winfo_exists():
            return
        for w in self.frame_chips_abas.winfo_children():
            w.destroy()

        abas_vis = list(dict.fromkeys(r.get("Aba", "") for r in self.registros if r.get("Aba", "")))
        if not abas_vis:
            self._aba_ativa_tabela = ""
            self.lbl_aba_proj_tabela.set("Aba: —")
            self.var_proj_aba_tabela.set("")
            self.entry_proj_tabela.configure(state="disabled")
            self.btn_aplicar_proj_tabela.configure(state="disabled")
            tk.Label(
                self.frame_chips_abas,
                text="Selecione uma planilha para ver as abas separadas aqui",
                bg=CORES["bg_card_alt"],
                fg=CORES["fg_muted"],
                font=("Segoe UI", 7),
            ).pack(side="left")
            return

        if self._aba_ativa_tabela not in abas_vis:
            self._aba_ativa_tabela = abas_vis[0]

        aba_cur = self._aba_ativa_tabela
        nome_curto = aba_cur if len(aba_cur) <= 14 else (aba_cur[:12] + "…")
        self.lbl_aba_proj_tabela.set(f"Proj. [{nome_curto}]:")
        if self.root.focus_get() is not self.entry_proj_tabela:
            self.var_proj_aba_tabela.set(self.projetos_por_aba.get(aba_cur, ""))

        estado_ed = "disabled" if self.rodando else "normal"
        self.entry_proj_tabela.configure(state=estado_ed)
        self.btn_aplicar_proj_tabela.configure(state=estado_ed)

        # Limitar chips visíveis para nunca estourar a largura em telas 1280px
        max_chips = 4
        if len(abas_vis) <= max_chips:
            abas_exibir = abas_vis
        else:
            abas_exibir = abas_vis[:max_chips]
            if aba_cur not in abas_exibir:
                abas_exibir = abas_vis[: max_chips - 1] + [aba_cur]

        for a in abas_exibir:
            tem_proj = bool(self._obter_projeto_da_aba(a))
            ativo = (a == aba_cur)
            icone = "✓" if tem_proj else "⚠"
            rot = a if len(a) <= 11 else (a[:9] + "…")

            if ativo:
                bg_n = CORES["accent_soft"]
                bg_h = CORES["accent"]
                fg_n = "#FFFFFF"
                bd_n = CORES["accent_border"]
            elif tem_proj:
                bg_n = CORES["emerald_bg"]
                bg_h = "#124036"
                fg_n = CORES["ok_fg"]
                bd_n = CORES["emerald_border"]
            else:
                bg_n = CORES["warn_bg"]
                bg_h = "#472B0E"
                fg_n = CORES["warn_fg"]
                bd_n = CORES["warn_border"]

            BotaoModerno(
                self.frame_chips_abas,
                text=f"{rot} {icone}",
                bg_normal=bg_n,
                bg_hover=bg_h,
                fg_normal=fg_n,
                border_color=bd_n,
                font=("Segoe UI", 7, "bold"),
                padx=7,
                pady=2,
                command=lambda nome_a=a: self._selecionar_aba_na_tabela(nome_a, rolar=True, focar_projeto=True),
            ).pack(side="left", padx=(0, 4))

        if len(abas_vis) > max_chips:
            BotaoModerno(
                self.frame_chips_abas,
                text=f"+{len(abas_vis) - max_chips} abas",
                bg_normal=CORES["bg_card_elev"],
                bg_hover=CORES["bg_subtle_hover"],
                fg_normal=CORES["cyan"],
                border_color=CORES["border_strong"],
                font=("Segoe UI", 7, "bold"),
                padx=7,
                pady=2,
                command=self.abrir_projetos_por_aba,
            ).pack(side="left", padx=(0, 4))

    def _valores_e_tag_separador_aba(self, aba, regs_aba):
        proj = self._obter_projeto_da_aba(aba)
        qtd = len(regs_aba)
        peso_aba, placas_aba, _, soma_comp = self._resumo_peso_registros_ui(regs_aba)
        roms_aba = sum(1 for r in regs_aba if r.get("Romaneio", "").strip())
        eq_aba = next((r.get("Equipe", "").strip() for r in regs_aba if r.get("Equipe", "").strip()), "")
        data_aba = next((r.get("Producao", "").strip() for r in regs_aba if r.get("Producao", "").strip()), "")
        peso_str = f"{peso_aba:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        comp_total_str = f"{formatar_decimal_br(soma_comp, casas_max=1)}m" if soma_comp > 0 else "—"

        if proj:
            _, dens_p = obter_densidade_projeto(proj, self.densidades_projetos)
            proj_col = f"✓ {proj}" + (f" ({dens_p:.3f})".replace(".", ",") if (self.usar_peso_calculado.get() and dens_p) else "")
            status_col = "✎ Projeto"
            tag = ("sep_aba_ok",)
        else:
            proj_col = "⚠ + Projeto"
            status_col = "✎ + Projeto"
            tag = ("sep_aba_warn",)

        vals = (
            "▾",
            f"ABA {aba}",
            proj_col,
            f"{qtd} lançamento(s)",
            data_aba or "—",
            "—",
            "—",
            comp_total_str,
            f"Eq: {eq_aba}" if eq_aba else "—",
            "",
            f"{placas_aba} pl.",
            f"{roms_aba}/{qtd}",
            "",
            "",
            peso_str,
            status_col,
        )
        return vals, tag

    def _atualizar_separador_aba(self, aba):
        sep_iid = self._aba_para_sep_iid.get(aba)
        if not sep_iid or not self.tree.exists(sep_iid):
            return
        regs_aba = [r for r in self.registros if r.get("Aba", "") == aba]
        if not regs_aba:
            return
        vals, tag = self._valores_e_tag_separador_aba(aba, regs_aba)
        self.tree.item(sep_iid, values=vals, tags=tag)

    def _atualizar_todos_separadores_tabela(self):
        for aba in list(self._aba_para_sep_iid.keys()):
            self._atualizar_separador_aba(aba)

    def selecionar_todos_tabela(self):
        if self.rodando:
            return
        filhos = [iid for iid in self.tree.get_children() if not str(iid).startswith("__ABA__")]
        if filhos:
            self.tree.selection_set(filhos)
            self._ao_selecionar_item_tabela()
            self.entry_romaneio.focus_set()

    def _ao_selecionar_item_tabela(self, _event=None):
        selecao = self.tree.selection()
        if not selecao or not self.registros:
            self.indices_selecionados = []
            self.item_romaneio_label.set("Nenhum item")
            return

        indices = []
        aba_sep_clicada = None
        for item_id in selecao:
            if item_id in self._mapa_sep_aba:
                aba_sep_clicada = self._mapa_sep_aba[item_id]
                continue
            try:
                i = int(item_id)
                if 0 <= i < len(self.registros):
                    indices.append(i)
            except Exception:
                pass
        indices.sort()
        self.indices_selecionados = indices

        if aba_sep_clicada and not indices:
            self.item_romaneio_label.set(f"Aba {aba_sep_clicada}")
            self._selecionar_aba_na_tabela(aba_sep_clicada, rolar=False, focar_projeto=False)
            return

        if not indices:
            self.item_romaneio_label.set("Nenhum item")
            return

        aba_do_item = self.registros[indices[0]].get("Aba", "")
        if aba_do_item and aba_do_item != self._aba_ativa_tabela:
            self._selecionar_aba_na_tabela(aba_do_item, rolar=False, focar_projeto=False)

        if len(indices) == 1:
            idx = indices[0]
            reg = self.registros[idx]
            self.item_romaneio_label.set(f"#{idx + 1} • {reg['Placa'] or '-'}")
            self.valor_romaneio_edit.set(reg.get("Romaneio", ""))
        else:
            numeros = ", ".join(f"#{i + 1}" for i in indices[:3])
            if len(indices) > 3:
                numeros += f"... (+{len(indices) - 3})"
            self.item_romaneio_label.set(f"{len(indices)} itens ({numeros})")
            valores = {self.registros[i].get("Romaneio", "") for i in indices}
            self.valor_romaneio_edit.set(next(iter(valores)) if len(valores) == 1 else "")

    def _ao_duplo_clique_tabela(self, event=None):
        if event is not None:
            row_id = self.tree.identify_row(event.y)
            col_id = self.tree.identify_column(event.x)
            # Duplo clique na faixa separadora da Aba -> edita o Projeto direto na faixa!
            if row_id in self._mapa_sep_aba:
                self._abrir_editor_inline_projeto(row_id, self._mapa_sep_aba[row_id])
                return
            # Duplo clique na coluna "Projeto" (#3) de qualquer linha -> edita o Projeto daquela aba!
            if row_id and col_id == "#3":
                try:
                    idx = int(row_id)
                    if 0 <= idx < len(self.registros):
                        aba_item = self.registros[idx].get("Aba", "")
                        sep_iid = self._aba_para_sep_iid.get(aba_item) or row_id
                        self._abrir_editor_inline_projeto(sep_iid, aba_item)
                        return
                except Exception:
                    pass

        self._ao_selecionar_item_tabela()
        if self.indices_selecionados:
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
            self._atualizar_kpis()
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
            self._atualizar_kpis()
            self.log(f"Romaneios sequenciais '{entrada}' até '{ultimo_val}' aplicados em {len(indices)} itens.", "ok")
            return

        for idx in indices:
            reg = self.registros[idx]
            reg["Romaneio"] = entrada
            self.romaneios_salvos[self._chave_romaneio(reg, idx)] = entrada
            self._atualizar_linha_tabela(idx)

        self._atualizar_kpis()

        if len(indices) == 1:
            idx = indices[0]
            if entrada:
                self.log(f"Romaneio do Item #{idx + 1} definido como '{entrada}'.", "ok")
            else:
                self.log(f"Romaneio do Item #{idx + 1} limpo.", "info")

            if avancar:
                filhos = [cid for cid in self.tree.get_children() if not str(cid).startswith("__ABA__")]
                iid_atual = str(idx)
                if iid_atual in filhos:
                    pos_atual = filhos.index(iid_atual)
                    if pos_atual + 1 < len(filhos):
                        prox_iid = filhos[pos_atual + 1]
                        self.tree.selection_set(prox_iid)
                        self.tree.see(prox_iid)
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
        self._atualizar_kpis()
        self.log("Todos os Romaneios desta visualização foram limpos.", "info")

    def _texto_coluna_romaneio(self, valor):
        if valor:
            return valor
        return "(manual)" if self.pausar_romaneio_vazio.get() else "(pular)"

    def _tags_linha(self, vis_idx, reg):
        base = "par" if vis_idx % 2 == 0 else "impar"
        st = reg.get("_status", "Pendente")
        if st == "Concluído":
            return (base, "status_concluido")
        if st == "Em andamento":
            return (base, "status_andamento")
        if reg.get("Romaneio", "").strip():
            return (base, "com_romaneio")
        return (base,)

    def _valores_linha(self, idx, r):
        proj_txt = self._obter_projeto_da_aba(r.get("Aba", "")) or "(padrão)"
        peso_exibir, calc = self._calcular_peso_registro_ui(r)
        comp_txt = f"{calc['comprimento_str']}m" if calc["comprimento_str"] else (
            f"{r.get('Comprimento (m)', '')}m" if r.get("Comprimento (m)", "") else "—"
        )
        return (
            idx + 1,
            r.get("Aba", ""),
            proj_txt,
            r["Data"],
            r["Producao"],
            r["Km Inicial"],
            r["Km Final"],
            comp_txt,
            r["Lado"],
            r["Faixa"],
            r["Placa"],
            self._texto_coluna_romaneio(r.get("Romaneio", "")),
            r["Largura (m)"],
            r["Espessura (cm)"],
            peso_exibir,
            r.get("_status", "Pendente"),
        )

    def _atualizar_linha_tabela(self, idx):
        iid = str(idx)
        if self.tree.exists(iid) and 0 <= idx < len(self.registros):
            r = self.registros[idx]
            vis_idx = self.tree.index(iid)
            self.tree.item(
                iid,
                values=self._valores_linha(idx, r),
                tags=self._tags_linha(vis_idx, r),
            )
            aba_r = r.get("Aba", "")
            if aba_r:
                self._atualizar_separador_aba(aba_r)

    def _destacar_item_tabela(self, indice):
        def _sel():
            iid = str(indice)
            if self.tree.exists(iid):
                self.tree.selection_set(iid)
                self.tree.see(iid)

        self._ui_after(_sel)

    # =========================================================================
    # CAPTURA DE CLIQUES E ARQUIVO EXCEL
    # =========================================================================
    def _atualizar_status_posicoes(self):
        p_novo = f"{self.pos_novo}" if self.pos_novo else "F2"
        p_salvar = f"{self.pos_salvar}" if self.pos_salvar else "F3"
        p_data = f"{self.pos_data}" if self.pos_data else "clique"
        self.status_posicoes.set(f"Novo: {p_novo} • Salvar: {p_salvar} • Data: {p_data}")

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
            abas, resumo_pdc = inspecionar_abas_pdc(caminho)
            if not abas:
                messagebox.showwarning(
                    "Arquivo vazio", "Nenhuma aba foi encontrada neste arquivo Excel.", parent=self._janela_pai()
                )
                return

            self.caminho_atual = caminho
            self.caminho_arquivo.set(os.path.basename(caminho))
            self.abas_disponiveis = abas
            self.resumo_abas_pdc = resumo_pdc
            self.projetos_por_aba = {}
            self.projeto_padrao_todas_abas = ""
            self.romaneios_salvos = {}
            self.projeto_confirmado_nesta_aba = False

            opcoes_combo = list(abas)
            if len(abas) > 1:
                opcoes_combo.append(OPCAO_TODAS_ABAS)

            self.combo_aba.configure(values=opcoes_combo, state="readonly")

            aba_inicial = resumo_pdc[0]["aba"] if resumo_pdc else abas[0]
            if not resumo_pdc:
                for s in abas:
                    if "pdc" in s.lower() or "descarga" in s.lower():
                        aba_inicial = s
                        break
            self._ultima_aba_individual = aba_inicial

            # Se o usuário já deixou "Fazer todas as abas juntas" ativo e há múltiplas abas, carrega todas juntas!
            if (
                self.modo_operacao.get() == "automatico"
                and self.processar_todas_abas_auto.get()
                and len(abas) > 1
            ):
                aba_abrir = OPCAO_TODAS_ABAS
            else:
                aba_abrir = aba_inicial
                self._sincronizando_todas_abas = True
                self.processar_todas_abas_auto.set(False)
                self._sincronizando_todas_abas = False

            self.aba_selecionada.set(aba_abrir)
            self._definir_texto_campo_projeto("")
            self._carregar_aba(aba_abrir, silencioso=False)

        except Exception as erro:
            messagebox.showerror(
                "Erro ao abrir arquivo",
                f"Não foi possível abrir o arquivo Excel:\n{erro}",
                parent=self._janela_pai(),
            )

    def _ao_trocar_aba(self, _event=None):
        if not self.caminho_atual or self.rodando:
            return
        aba_nova = self.aba_selecionada.get()
        eh_todas = (aba_nova == OPCAO_TODAS_ABAS)
        if not eh_todas:
            self._ultima_aba_individual = aba_nova

        self._sincronizando_todas_abas = True
        self.processar_todas_abas_auto.set(eh_todas)
        self._sincronizando_todas_abas = False

        self.projeto_confirmado_nesta_aba = False
        if eh_todas:
            self._definir_texto_campo_projeto(self.projeto_padrao_todas_abas)
        else:
            self._definir_texto_campo_projeto(self.projetos_por_aba.get(aba_nova, ""))

        self._carregar_aba(aba_nova, silencioso=False)
        self._ao_mudar_modo()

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
                r["_status"] = "Pendente"

            self.registros = registros
            self.indices_selecionados = []
            self.valor_romaneio_edit.set("")

            if not registros:
                self._atualizar_tabela(manter_selecao=False)
                self._atualizar_progresso(0, 0)
                self._atualizar_kpis()
                self.btn_iniciar.configure(state="disabled")
                self.info_arquivo.set(f"Aba '{aba_usada}': nenhum lançamento PDC.")
                self.item_romaneio_label.set("Nenhum item")
                if not silencioso:
                    self.log(f"Aba '{aba_usada}' não possui lançamentos no formato PDC.", "aviso")
                return

            abas_carregadas = list(dict.fromkeys(r.get("Aba", "") for r in registros if r.get("Aba", "")))
            if not silencioso:
                self._equipe_auto_carregada = encarregado
                self.equipe_fixa.set(encarregado)

            if aba_usada == OPCAO_TODAS_ABAS:
                self.info_arquivo.set(f"{len(registros)} lançamentos • {len(abas_carregadas)} aba(s) PDC")
            else:
                self.info_arquivo.set(f"{len(registros)} lançamentos • Equipe: {encarregado or '—'}")
            self.linha_inicial.set(1)
            self.spin_linha.configure(to=len(registros))
            self.btn_iniciar.configure(state="normal")
            self._atualizar_tabela(manter_selecao=silencioso)
            self._atualizar_progresso(0, len(registros))
            self._atualizar_kpis()

            filhos_itens = [cid for cid in self.tree.get_children() if not str(cid).startswith("__ABA__")]
            if filhos_itens and not self.tree.selection():
                self.tree.selection_set(filhos_itens[0])
                self._ao_selecionar_item_tabela()

            self._atualizar_visual_projeto()

            if not silencioso:
                self.log(
                    f"Planilha carregada: {os.path.basename(self.caminho_atual)} -> Aba '{aba_usada}' ({len(registros)} lançamento(s)).",
                    "ok",
                )
                if aba_usada == OPCAO_TODAS_ABAS and len(abas_carregadas) > 1:
                    self.log(
                        f"MODO TODAS AS ABAS ({len(abas_carregadas)} abas): clique em '📋 Por Aba' para definir o Projeto individual de cada aba!",
                        "aviso",
                    )
                    self._definir_status(
                        f"{len(abas_carregadas)} abas juntas ({len(registros)} itens) — confira os Projetos em '📋 Por Aba'!",
                        CORES["warn_fg"],
                    )
                else:
                    proj_atual = self._obter_projeto_da_aba(aba_usada)
                    if proj_atual:
                        self.log(
                            f"ATENÇÃO: Projeto atual da aba '{aba_usada}' é '{proj_atual}'. Confira antes de iniciar!",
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
        self._fechar_editor_inline_projeto()
        sel_ant = list(self.indices_selecionados) if manter_selecao else []
        termo = self._obter_termo_filtro()

        for item in self.tree.get_children():
            self.tree.delete(item)
        self._mapa_sep_aba = {}
        self._aba_para_sep_iid = {}

        # Agrupa mantendo a ordem original das abas para exibir separadores claros
        grupos_por_aba = {}
        ordem_abas = []
        for i, r in enumerate(self.registros):
            if termo:
                campos_busca = (
                    str(i + 1),
                    r.get("Aba", ""),
                    self._obter_projeto_da_aba(r.get("Aba", "")),
                    r.get("Data", ""),
                    r.get("Producao", ""),
                    r.get("Lado", ""),
                    r.get("Faixa", ""),
                    r.get("Placa", ""),
                    r.get("Romaneio", ""),
                    r.get("_status", ""),
                )
                if termo not in remover_acentos(" ".join(campos_busca)).lower():
                    continue
            aba_r = r.get("Aba", "") or "Planilha"
            if aba_r not in grupos_por_aba:
                grupos_por_aba[aba_r] = []
                ordem_abas.append(aba_r)
            grupos_por_aba[aba_r].append((i, r))

        for b_idx, aba_nome in enumerate(ordem_abas):
            itens_aba = grupos_por_aba[aba_nome]
            regs_totais_aba = [r for r in self.registros if (r.get("Aba", "") or "Planilha") == aba_nome]
            sep_iid = f"__ABA__{b_idx}"
            self._mapa_sep_aba[sep_iid] = aba_nome
            self._aba_para_sep_iid[aba_nome] = sep_iid

            vals_sep, tag_sep = self._valores_e_tag_separador_aba(aba_nome, regs_totais_aba)
            self.tree.insert("", "end", iid=sep_iid, values=vals_sep, tags=tag_sep)

            for vis_idx, (i, r) in enumerate(itens_aba):
                self.tree.insert(
                    "",
                    "end",
                    iid=str(i),
                    values=self._valores_linha(i, r),
                    tags=self._tags_linha(vis_idx, r),
                )

        if sel_ant:
            ids_validos = [str(i) for i in sel_ant if self.tree.exists(str(i))]
            if ids_validos:
                self.tree.selection_set(ids_validos)

        self._atualizar_barra_abas_tabela()

    # =========================================================================
    # CONFIRMAÇÃO DE PROJETO E EXECUÇÃO DA AUTOMAÇÃO
    # =========================================================================
    def _confirmar_projeto_antes_de_iniciar(self, indice_inicial=0):
        if not self.lembrar_projeto.get() or self.projeto_confirmado_nesta_aba:
            return True

        regs_lote = self.registros[indice_inicial:]
        abas_lote = list(dict.fromkeys(r.get("Aba", "") for r in regs_lote if r.get("Aba", "")))
        aba = self.aba_selecionada.get()

        # Confirmação detalhada quando há múltiplas abas juntas
        if len(abas_lote) > 1 or aba == OPCAO_TODAS_ABAS:
            linhas_resumo = []
            vazias = []
            for a in abas_lote:
                qtd_a = sum(1 for r in regs_lote if r.get("Aba", "") == a)
                p_a = self._obter_projeto_da_aba(a)
                if p_a:
                    linhas_resumo.append(f"  • {a} ({qtd_a} item/ns)  →  Projeto: {p_a}")
                else:
                    linhas_resumo.append(f"  • {a} ({qtd_a} item/ns)  →  ⚠ EM BRANCO (padrão do sistema)")
                    vazias.append(a)

            cabecalho = (
                "⚠ ATENÇÃO — Há aba(s) sem Projeto definido!"
                if vazias
                else "⚠ Confirme os Projetos Individuais por Aba"
            )
            aviso_vazio = (
                f"\n\n⚠ {len(vazias)} aba(s) está(ão) em branco e manterão o último Projeto do programa."
                if vazias
                else ""
            )
            msg = (
                f"Serão processadas {len(abas_lote)} abas juntas ({len(regs_lote)} lançamentos):\n\n"
                + "\n".join(linhas_resumo)
                + aviso_vazio
                + "\n\nDeseja iniciar assim? (Clique em 'Não' para editar os Projetos por Aba)"
            )
            ok = messagebox.askyesno(cabecalho, msg, icon="warning", parent=self._janela_pai())
            if not ok:
                self._trocar_secao("config")
                self.log("Início cancelado — abrindo editor de Projetos por Aba.", "aviso")
                self.abrir_projetos_por_aba()
                return False

            self.projeto_confirmado_nesta_aba = True
            return True

        # Confirmação padrão para 1 aba
        proj = self._obter_projeto_da_aba(aba)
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
            self._trocar_secao("config")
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

        if not self._confirmar_projeto_antes_de_iniciar(indice_inicial=inicio - 1):
            return

        for i in range(inicio - 1, len(self.registros)):
            self.registros[i]["_status"] = "Pendente"
            self._atualizar_linha_tabela(i)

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
            "produto": (
                self.projeto_padrao_todas_abas.strip()
                if self.aba_selecionada.get() == OPCAO_TODAS_ABAS
                else self.produto_fixo.get().strip()
            ),
            "projetos_por_aba": dict(self.projetos_por_aba),
            "usar_peso_calculado": self.usar_peso_calculado.get(),
            "densidades_projetos": {k: dict(v) for k, v in self.densidades_projetos.items()},
            "multi_aba": (
                self.aba_selecionada.get() == OPCAO_TODAS_ABAS
                or len({r.get("Aba", "") for r in registros_copia if r.get("Aba", "")}) > 1
            ),
            "equipe": self.equipe_fixa.get().strip(),
            "equipe_manual": (
                self.equipe_fixa.get().strip() != ""
                and self.equipe_fixa.get().strip() != self._equipe_auto_carregada.strip()
            ),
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
        if hasattr(self, "btn_projetos_aba"):
            self.btn_projetos_aba.configure(state="disabled")
        if hasattr(self, "sw_todas_abas"):
            self.sw_todas_abas.definir_estado("disabled")
        if hasattr(self, "sw_peso_calculado"):
            self.sw_peso_calculado.definir_estado("disabled")
        if hasattr(self, "btn_densidades"):
            self.btn_densidades.configure(state="disabled")
        self._fechar_editor_inline_projeto()
        if hasattr(self, "entry_proj_tabela"):
            self.entry_proj_tabela.configure(state="disabled")
            self.btn_aplicar_proj_tabela.configure(state="disabled")
        self._atualizar_badge_online("Executando", CORES["cyan"], CORES["accent_soft"], CORES["accent_border"])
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

    @staticmethod
    def _resolver_projeto_registro(reg, config):
        """Retorna o Projeto individual configurado para a aba do registro ou o Projeto padrão."""
        aba_item = reg.get("Aba", "")
        mapa = config.get("projetos_por_aba") or {}
        proj_aba = str(mapa.get(aba_item, "")).strip()
        if proj_aba:
            return proj_aba
        return str(config.get("produto", "")).strip()

    @staticmethod
    def _resolver_equipe_registro(reg, config):
        """
        Em modo multiaba, preserva a Equipe individual de cada aba (salvo se o usuário
        tiver editado manualmente o campo Equipe para sobrescrever todas).
        """
        if config.get("multi_aba") and not config.get("equipe_manual"):
            return reg.get("Equipe", "").strip() or config.get("equipe", "").strip()
        return config.get("equipe", "").strip() or reg.get("Equipe", "").strip()

    @classmethod
    def _resolver_peso_registro(cls, reg, config):
        """
        Resolve o Peso (t) a ser lançado:
        - Se 'usar_peso_calculado' estiver ativo, calcula pelo segmento e densidade do projeto da aba.
        - Se não for possível calcular (projeto sem densidade ou dimensões vazias), usa fallback da PDC.
        Retorna (peso_str, calc_dict, usou_calculado).
        """
        peso_pdc = reg.get("Peso PDC (t)", reg.get("Peso (t)", ""))
        if not config.get("usar_peso_calculado", False):
            return peso_pdc, None, False

        proj_item = cls._resolver_projeto_registro(reg, config)
        calc = calcular_peso_teorico_segmento(
            reg.get("Km Inicial", ""),
            reg.get("Km Final", ""),
            reg.get("Largura (m)", ""),
            reg.get("Espessura (cm)", ""),
            proj_item,
            config.get("densidades_projetos"),
        )
        if calc["ok"]:
            return calc["peso_str"], calc, True
        return peso_pdc, calc, False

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
                proj_item = self._resolver_projeto_registro(reg, config)
                ok = self._preencher_campo(proj_item, "lista", config) if proj_item else True
            elif nome_campo == "Peso (t)":
                peso_val, calc, usou_calc = self._resolver_peso_registro(reg, config)
                if usou_calc and calc:
                    dens_fmt = f"{calc['densidade']:.3f}".replace(".", ",")
                    self.log(
                        f"   -> Peso calculado [Proj {calc['codigo_projeto']} | d={dens_fmt}]: "
                        f"{calc['comprimento_str']}m × {reg.get('Largura (m)', '')}m × "
                        f"{reg.get('Espessura (cm)', '')}cm = {peso_val} t",
                        "ok",
                    )
                elif config.get("usar_peso_calculado", False) and calc:
                    self.log(
                        f"   -> AVISO peso ({calc['motivo']}): usando peso da planilha PDC ({peso_val or 'vazio'}).",
                        "aviso",
                    )
                ok = self._preencher_campo(peso_val, "texto", config)
            elif nome_campo == "Equipe":
                equipe_val = self._resolver_equipe_registro(reg, config)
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
            abas_do_lote = list(dict.fromkeys(r.get("Aba", "") for r in registros[indice_inicial:] if r.get("Aba", "")))
            projetos_usados_lote = {}
            for a_lote in abas_do_lote:
                projetos_usados_lote[a_lote] = self._resolver_projeto_registro({"Aba": a_lote}, config)
            if len(abas_do_lote) > 1:
                proj_info = " | ".join(
                    f"{a}: {p or '(padrão)'}" for a, p in projetos_usados_lote.items()
                )
            else:
                unico_p = next(iter(projetos_usados_lote.values()), config["produto"])
                proj_info = unico_p or "(mantendo padrão do sistema)"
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
            aba_em_execucao = None

            for idx in range(indice_inicial, total):
                if self.parar_evento.is_set():
                    detalhe_final = f"Parado antes do item {idx + 1}."
                    self.log(f"Interrompido antes do item {idx + 1}.", "erro")
                    return

                reg = registros[idx]
                aba_item = reg.get("Aba", "")
                proj_item = self._resolver_projeto_registro(reg, config)
                equipe_item = self._resolver_equipe_registro(reg, config)

                if aba_item != aba_em_execucao:
                    aba_em_execucao = aba_item
                    if len(abas_do_lote) > 1:
                        self.log(
                            f"━━━ ABA '{aba_item}' | Projeto: {proj_item or '(padrão)'} | Equipe: {equipe_item or '—'} ━━━",
                            "ok",
                        )

                romaneio_item = reg.get("Romaneio", "").strip()
                self._destacar_item_tabela(idx)
                info_rom = f" | Romaneio: {romaneio_item}" if romaneio_item else ""
                info_proj = f" | Proj: {proj_item}" if proj_item else ""
                self._definir_status_item(idx, "Em andamento")
                self.log(
                    f"Item {idx + 1}/{total} [{aba_item}{info_proj}] — Placa {reg['Placa']} | "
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
                self._definir_status_item(idx, "Concluído")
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
                "aba": (
                    f"Todas ({', '.join(abas_do_lote[:5])}{'...' if len(abas_do_lote) > 5 else ''})"
                    if config.get("aba") == OPCAO_TODAS_ABAS and abas_do_lote
                    else config.get("aba", "")
                ),
                "projeto": (
                    " | ".join(f"{a}: {p}" for a, p in projetos_usados_lote.items() if p)
                    if len(abas_do_lote) > 1
                    else (next(iter(projetos_usados_lote.values()), "") or config.get("produto", ""))
                ),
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
        self._atualizar_badge_online("Online", CORES["emerald"], CORES["emerald_bg"], CORES["emerald_border"])
        if self.abas_disponiveis:
            self.combo_aba.configure(state="readonly")
        if hasattr(self, "sw_todas_abas"):
            self.sw_todas_abas.definir_estado("normal")
        if hasattr(self, "sw_peso_calculado"):
            self.sw_peso_calculado.definir_estado("normal")
        if hasattr(self, "btn_densidades"):
            self.btn_densidades.configure(state="normal")
        self._atualizar_visual_projeto()
        self._atualizar_barra_abas_tabela()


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
