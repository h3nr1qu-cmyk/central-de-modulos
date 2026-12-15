import calendar
from contextlib import suppress
import csv
import os
import re
import sys
import json
import math
import time
import shutil
import zipfile
import threading
import unicodedata
import xml.etree.ElementTree as ET
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from xml.sax.saxutils import escape
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
import openpyxl


# ==============================================================================
# METADADOS PARA A CENTRAL MODULAR
# ==============================================================================

MODULO_INFO = {
    "nome": "4. Preenchimento de Vazios",
    "descricao": "Lançamento automático de CPs na aba DADOS via XML com leitor universal, tabelas responsivas em tela cheia, filtros de data independentes e listagem compacta de CPs.",
    "cor": "#2563EB",
    "icone": "📊",
    "ordem": 4,
}


# ==============================================================================
# CONFIGURAÇÕES E REGRAS DE MAPEAMENTO
# ==============================================================================

EXCEL_EPOCH = date(1899, 12, 30)
RODOVIA_PADRAO = "SP-280"
FATOR_TEMPERATURA_PADRAO = 0.9971
MAX_CPS_POR_LOTE = 21  # Lotes acima de 21 CPs são divididos automaticamente


def obter_caminho_prefs() -> str:
    """Salva preferências em pasta gravável do usuário (funciona mesmo em Arquivos de Programas)."""
    if sys.platform.startswith("win"):
        base_user = os.environ.get("APPDATA") or os.path.expanduser("~")
        pasta_cfg = os.path.join(base_user, "CentralFerramentas")
    else:
        pasta_cfg = os.path.join(os.path.expanduser("~"), ".central_ferramentas")
    with suppress(OSError):
        os.makedirs(pasta_cfg, exist_ok=True)
    return os.path.join(pasta_cfg, "preencher_dados_cp_prefs.json")


def _obter_caminho_prefs_legado() -> str:
    pasta_base = (
        os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    )
    return os.path.join(pasta_base, "preencher_dados_cp_prefs.json")


ARQ_PREFS = obter_caminho_prefs()

TURNOS_PADRAO = ["DIURNO", "NOTURNO"]
EQUIPES_PADRAO = ["MEZENGA", "EDER", "VANDERLEY", "DORIVAL"]

FAIXA_MAP = {
    "FAIXA 01": 1,
    "FAIXA 02": 2,
    "FAIXA 03": 3,
    "FAIXA 04": 4,
    "FAIXA DE SEGURANÇA": "FX. SEGURANÇA",
    "ACOSTAMENTO": "AC",
    "CABINE 01": "AVI",
}

CODIGOS_16_19_VALIDOS = {"804", "889"}

PRODUTO_MAP = {
    "818": ("GAP: NEOVIA-818", "GAP GRADED"),
    "915": ("GAP: NEOVIA-915", "GAP GRADED"),
    "889": ("16-19: NEOVIA-889", "16-19MM"),
    "804": ("16-19: NEOVIA-804", "16-19MM"),
    "866": ("BN-25-NEOVIA-866", "BN-25 MM"),
}

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_X14AC = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"

ET.register_namespace("", NS_MAIN)
ET.register_namespace("x14ac", NS_X14AC)

TAG_C = f"{{{NS_MAIN}}}c"
TAG_V = f"{{{NS_MAIN}}}v"
TAG_F = f"{{{NS_MAIN}}}f"
TAG_IS = f"{{{NS_MAIN}}}is"

# Paleta visual Dark Dashboard (idêntica ao módulo Extração de CP)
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
    "azul_hover": "#1D4ED8",
    "azul_claro": "#3B82F6",
    "indigo": "#4F46E5",
    "indigo_hover": "#4338CA",
    "vermelho": "#DC2626",
    "vermelho_hover": "#991B1B",
    "vermelho_bg": "#3A1B24",
    "vermelho_fg": "#FCA5A5",
    "verde_bg": "#123127",
    "verde_fg": "#4ADE80",
    "verde_borda": "#166534",
    "ambar_bg": "#352613",
    "ambar_fg": "#FBBF24",
    "azul_bg": "#172A4D",
    "azul_fg": "#60A5FA",
    "ciano": "#0D9488",
    "ciano_bg": "#113338",
    "ciano_fg": "#2DD4BF",
    "juncao_bg": "#21284D",
    "juncao_fg": "#C7D2FE",
    "cinza_btn": "#24324A",
    "cinza_hover": "#314361",
    "disabled_bg": "#151E30",
    "disabled_fg": "#4B5B78",
    "zebra": "#151F33",
    "selecao": "#1D4ED8",
    "console_bg": "#0B1120",
}

# Regras universais de reconhecimento de cabeçalhos (suporta múltiplos modelos de planilhas)
REGRAS_COLUNAS = {
    "cp": {
        "exact": {
            "NO CP", "N CP", "CP", "NUMERO", "NUMERO CP", "NUM CP", "NO DO CP",
            "N DO CP", "CORPO DE PROVA", "NO CORPO DE PROVA", "COD CP", "ID CP",
            "AMOSTRA", "NO AMOSTRA", "N AMOSTRA",
        },
        "contains": ["NO CP", "NUM CP", "NUMERO CP", "CORPO DE PROVA", "AMOSTRA"],
        "exclude": [
            "ESP", "ESPESS", "DATA", "LACRE", "CONTRATO", "RG",
            "ITEM", "QTD", "QNT", "MEDIA", "INTERVALO",
        ],
    },
    "data_exec": {
        "exact": {
            "DATA", "DATA PRODUCAO", "DATA DE PRODUCAO", "DATA EXECUCAO",
            "DATA DE EXECUCAO", "DATA APLICACAO", "DATA DE APLICACAO",
            "DATA EXEC", "DT EXEC", "DT PROD", "EXECUCAO", "PRODUCAO",
        },
        "contains": ["DATA PROD", "DATA EXEC", "DATA APLIC", "DT PROD", "DT EXEC"],
        "exclude": ["EXTRACAO", "SONDAGEM", "PROTOCOLO", "ENSAIO"],
    },
    "data_extr": {
        "exact": {
            "SONDAGEM", "DATA EXTRACAO", "DATA DE EXTRACAO", "DATA SONDAGEM",
            "DT EXTRACAO", "EXTRACAO", "DATA COLETA", "DT COLETA",
        },
        "contains": ["DATA EXTRAC", "DT EXTRAC", "SONDAGEM", "DATA COLETA", "DT COLETA"],
        "exclude": ["ESTACA"],
    },
    "data_prot": {
        "exact": {
            "PROTOCOLO", "DATA PROTOCOLO", "DATA DO PROTOCOLO",
            "DT PROTOCOLO", "DATA ENSAIO", "DT ENSAIO",
        },
        "contains": ["PROTOCOLO", "DATA ENSAIO"],
        "exclude": ["NO PROTOCOLO", "NUM PROTOCOLO"],
    },
    "pista": {
        "exact": {"LADO", "PISTA", "SENTIDO", "SENTIDO / PISTA", "PISTA / SENTIDO"},
        "contains": ["PISTA", "SENTIDO"],
        "exclude": [],
    },
    "faixa": {
        "exact": {"FAIXA", "FX", "FAIXA DE ROLAMENTO"},
        "contains": ["FAIXA"],
        "exclude": ["CP", "VAZIO", "GRANULOM"],
    },
    "estaca_ini": {
        "exact": {
            "ESTACA INICIAL", "EST INICIAL", "EST INI", "KM INICIAL",
            "KM INI", "INICIO", "ESTACA INI", "TRECHO INICIAL", "TRECHO INI",
        },
        "contains": ["ESTACA INI", "EST INI", "KM INI", "TRECHO INI", "SEG INI"],
        "exclude": [],
    },
    "estaca_fim": {
        "exact": {
            "ESTACA FINAL", "EST FINAL", "EST FIM", "KM FINAL",
            "KM FIM", "FIM", "ESTACA FIM", "TRECHO FINAL", "TRECHO FIM",
        },
        "contains": [
            "ESTACA FIM", "ESTACA FINAL", "EST FIM", "EST FINAL",
            "KM FIM", "KM FINAL", "TRECHO FIM", "TRECHO FINAL", "SEG FIM",
        ],
        "exclude": [],
    },
    "estaca": {
        "exact": {
            "ESTACA", "ESTACA EXTRACAO", "ESTACA DA EXTRACAO", "EST EXTRACAO",
            "KM", "KM EXTRACAO", "LOCALIZACAO", "ESTACA CP",
        },
        "contains": ["ESTACA EXTRAC", "EST EXTRAC", "KM EXTRAC", "ESTACA CP"],
        "exclude": ["INI", "FIM", "FINAL"],
    },
    "posicao": {
        "exact": {"POSICAO", "BORDO", "POS", "POSICAO EXTRACAO", "LOCAL"},
        "contains": ["POSICAO", "BORDO"],
        "exclude": [],
    },
    "espes_proj": {
        "exact": {
            "ESP PROJETO CM", "ESP PROJETO", "ESPESSURA PROJETO", "ESPESSURA PROJETO CM",
            "ESPES PROJETO", "ESPES PROJ", "ESP PROJ CM", "ESP PROJ",
            "ESPESSURA DE PROJETO", "ESP PROJETO MM", "ESPESSURA PROJETO MM",
        },
        "contains": ["ESP PROJ", "ESPES PROJ", "ESPESSURA PROJ", "ESPESSURA DE PROJ"],
        "exclude": ["MEDIA"],
    },
    "espes": {
        "exact": {
            "ESPES CM", "ESP CP CM", "ESP CP", "ESPESSURA", "ESPESSURA CM",
            "ESPESSURA CP", "ESPESSURA CP CM", "ESP CM", "ESPESSURA REAL",
            "ESPESSURA MEDIDA", "ESP MM", "ESP CP MM", "ESPESSURA MM",
        },
        "contains": ["ESP CP", "ESPES", "ESPESSURA"],
        "exclude": ["PROJ", "MEDIA", "RELACAO", "DESVIO", "DIFERENCA"],
    },
    "ms": {
        "exact": {
            "AO AR G", "PESO AO AR G", "PESO AO AR", "MASSA AO AR", "MASSA AO AR G",
            "PESO SECO G", "PESO SECO", "MASSA SECA", "MASSA SECA G",
            "MS", "MS G", "AO AR", "PESOS G AO AR", "MASSAS G AO AR",
        },
        "contains": ["AO AR", "PESO SECO", "MASSA SECA", "PESO AR", "MASSA AR"],
        "exclude": ["SAT", "SSS", "IMERS"],
    },
    "mss": {
        "exact": {
            "SATURADO G", "PESO SSS G", "PESO SSS", "MASSA SSS", "MASSA SSS G",
            "PESO SATURADO G", "PESO SATURADO", "MASSA SATURADA", "MASSA SATURADA G",
            "MASSA SAT", "PESO SAT", "SATURADO", "SSS", "MSS", "MSS G",
            "PESOS G SSS", "PESOS G SATURADO", "MASSAS G SSS", "MASSAS G SATURADO",
        },
        "contains": [
            "SATURAD", "MASSA SAT", "PESO SAT", "PESO SSS",
            "MASSA SSS", "SSS", "SUPERFICIE SECA",
        ],
        "exclude": ["IMERS", "AO AR"],
    },
    "mim": {
        "exact": {
            "IMERSO G", "PESO IMERSO G", "PESO IMERSO", "MASSA IMERSA", "MASSA IMERSA G",
            "PESO SUBMERSO", "PESO SUBMERSO G", "MASSA SUBMERSA", "MASSA SUBMERSA G",
            "IMERSO", "SUBMERSO", "MIM", "MIM G", "PESOS G IMERSO", "MASSAS G IMERSO",
        },
        "contains": ["IMERS", "SUBMERS"],
        "exclude": [],
    },
    "produto": {
        "exact": {
            "PRODUTO", "CODIGO PROJETO", "COD PROJETO", "TRACO", "TRACO / PRODUTO",
            "CODIGO TRACO", "MISTURA", "FAIXA GRANULOMETRICA",
        },
        "contains": ["CODIGO PROJ", "COD PROJ", "PRODUTO", "TRACO"],
        "exclude": ["ESP", "ESPESS"],
    },
    "material": {
        "exact": {
            "MATERIAL", "PROJETO", "TIPO MATERIAL", "TIPO DE MATERIAL",
            "TIPO MISTURA", "CAMADA", "REVESTIMENTO",
        },
        "contains": ["MATERIAL"],
        "exclude": [],
    },
    "fator": {
        "exact": {"FATOR DAP", "FATOR", "FATOR TEMP", "FATOR TEMPERATURA", "CORRECAO TEMP"},
        "contains": ["FATOR DAP", "FATOR TEMP"],
        "exclude": [],
    },
    "rice": {
        "exact": {
            "M RICE G/CM3", "M RICE", "RICE", "RICE G/CM3", "RICE KG/M3",
            "GMM", "DMT", "DENSIDADE MAXIMA", "DENSIDADE MAXIMA G/CM3",
            "MASSA ESPECIFICA MAXIMA",
        },
        "contains": ["RICE", "GMM", "DENSIDADE MAX", "DMT", "MASSA ESPECIFICA MAX"],
        "exclude": [],
    },
    "turno": {
        "exact": {"TURNO", "PERIODO"},
        "contains": ["TURNO"],
        "exclude": [],
    },
    "equipe": {
        "exact": {"EQUIPE", "ENCARREGADO", "FRENTE", "TURMA"},
        "contains": ["EQUIPE", "ENCARREGADO"],
        "exclude": [],
    },
    "rg": {
        "exact": {"NO RG", "N RG", "RG", "NUMERO RG", "NUM RG", "RELATORIO", "NO RELATORIO"},
        "contains": ["NO RG", "NUM RG"],
        "exclude": [],
    },
    "toneladas": {
        "exact": {
            "TONELADAS", "TON", "CBUQ T", "CBUQ TON",
            "MASSA APLICADA", "TONELADA", "QTD TON",
        },
        "contains": ["TONELAD", "CBUQ T"],
        "exclude": [],
    },
    "obra": {
        "exact": {"OBRA", "RODOVIA", "TRECHO / OBRA", "LOCAL / OBRA"},
        "contains": ["RODOVIA", "OBRA"],
        "exclude": [],
    },
    "lacre": {
        "exact": {"NO DO LACRE", "N DO LACRE", "NO LACRE", "LACRE", "NUMERO LACRE"},
        "contains": ["LACRE"],
        "exclude": [],
    },
}

CAMPOS_CHAVE = {
    "cp", "data_exec", "ms", "mss", "mim", "rice",
    "espes", "estaca", "faixa", "pista", "produto",
}


# ==============================================================================
# FUNÇÕES AUXILIARES DE CONVERSÃO, FORMATAÇÃO E JUNÇÃO DE LOTES
# ==============================================================================

def col_to_idx(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - 64)
    return n


def col_from_ref(ref: str) -> str:
    return re.match(r"([A-Z]+)", ref).group(1)


def remover_acentos(texto: str) -> str:
    nfkd = unicodedata.normalize("NFKD", str(texto or ""))
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def normalizar_cabecalho(texto) -> str:
    if texto is None:
        return ""
    s = remover_acentos(str(texto).replace("\xa0", " ").replace("\n", " "))
    s = s.upper().strip()
    s = re.sub(r"[°ºª]", "O", s)
    s = re.sub(r"[^A-Z0-9%/+]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def truncar_nome_arquivo(caminho: str, max_len: int = 20) -> str:
    if not caminho:
        return "Clique para escolher"
    nome = os.path.basename(caminho)
    if len(nome) <= max_len:
        return nome
    base, ext = os.path.splitext(nome)
    corte = max(4, max_len - len(ext) - 1)
    return f"{base[:corte]}…{ext}"


def parse_num(v):
    """Converte números em formatos BR/US, removendo unidades comuns e ignorando fórmulas/vazios."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        if math.isnan(v) or math.isinf(v):
            return None
        return float(v)
    txt = str(v).strip()
    if not txt or txt.startswith("=") or txt.upper() in ("-", "--", "N/A", "NA", "S/N", "NONE", "NULL"):
        return None
    txt = re.sub(
        r"(?i)\s*(?:g/cm3|g/cm³|kg/m3|kg/m³|toneladas?|ton|cm|mm|g|t|%)\b\.?$", "", txt
    ).strip()
    txt = txt.replace(" ", "")
    if "," in txt and "." in txt:
        if txt.rfind(",") > txt.rfind("."):
            txt = txt.replace(".", "").replace(",", ".")
        else:
            txt = txt.replace(",", "")
    elif "," in txt:
        txt = txt.replace(",", ".")
    try:
        return float(txt)
    except ValueError:
        m = re.search(r"-?\d+(?:\.\d+)?", txt)
        return float(m.group(0)) if m else None


def parse_cp_num(v) -> int | None:
    """Extrai o número inteiro do CP (aceita 4896, '4896', 'CP 4896', 'CP-4896'; rejeita TOTAL/MÉDIA)."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        if math.isnan(v) or math.isinf(v):
            return None
        if float(v).is_integer() and int(v) > 0:
            return int(v)
        return None
    txt = str(v).strip()
    if not txt or txt.startswith("="):
        return None
    up = remover_acentos(txt).upper()
    if any(p in up for p in ("TOTAL", "MEDIA", "SUBTOTAL", "RESUMO", "GERAL", "MIN", "MAX")):
        return None
    if re.fullmatch(r"\d+(?:[.,]0+)?", up):
        val = int(float(up.replace(",", ".")))
        return val if val > 0 else None
    m = re.fullmatch(r"(?:CP|N[Oº°]?|AM(?:OSTRA)?|#)?[\s\-_.:]*0*(\d+)", up)
    if m:
        val = int(m.group(1))
        return val if val > 0 else None
    return None


def parse_date(v) -> date | None:
    """Aceita datetime, date, serial numérico do Excel e múltiplos formatos de texto."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        if 20000 <= v <= 80000:
            return EXCEL_EPOCH + timedelta(days=int(round(v)))
        return None
    texto = str(v).strip()
    if not texto or texto.startswith("=") or texto in ("-", "--"):
        return None
    texto_data = texto.split(" ")[0].strip()
    for fmt in (
        "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d.%m.%Y",
        "%Y/%m/%d", "%d/%m/%y", "%d-%m-%y",
    ):
        try:
            return datetime.strptime(texto_data, fmt).date()
        except ValueError:
            continue
    return None


def excel_weeknum(d: date) -> int:
    jan1 = date(d.year, 1, 1)
    jan1_dow = (jan1.weekday() + 1) % 7
    return ((d - jan1).days + jan1_dow) // 7 + 1


def parse_estaca(v) -> int | None:
    """Aceita '225+970', 'KM 225+970', 225.97, '225,97', '225.970', 225970."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        if math.isnan(v) or math.isinf(v) or v < 0:
            return None
        return int(round(v * 1000)) if v < 1000 else int(round(v))
    txt = str(v).strip()
    if not txt or txt.startswith("=") or txt in ("-", "--"):
        return None
    txt_clean = re.sub(r"(?i)^(?:KM|EST\.?|ESTACA)\s*", "", txt).strip()
    if "+" in txt_clean:
        partes = txt_clean.split("+")
        if len(partes) == 2:
            km = parse_num(partes[0])
            metros = parse_num(partes[1])
            if km is not None and metros is not None and km >= 0 and metros >= 0:
                return int(round(km * 1000 + metros))
    txt_norm = txt_clean.replace(" ", "")
    n = parse_num(txt_norm)
    if n is None or n < 0:
        return None
    if ("," in txt_norm or "." in txt_norm) and n < 1000:
        return int(round(n * 1000))
    return int(round(n))


def parse_estaca_usuario(texto: str):
    """Aceita formatos como '214+540', '214,54', '214.540', '214540' ou vazio."""
    txt = str(texto or "").strip()
    if not txt:
        return None
    res = parse_estaca(txt)
    if res is None:
        raise ValueError(f"Estaca inválida: {texto!r}")
    return res


def formatar_estaca_exibicao(valor) -> str:
    if valor is None:
        return ""
    v = int(valor)
    return f"{v // 1000:03d}+{v % 1000:03d}"


def parse_rg_usuario(texto: str):
    txt = str(texto or "").strip()
    if not txt:
        return None
    if not txt.isdigit():
        raise ValueError(f"Nº RG deve ser um número inteiro: {texto!r}")
    return int(txt)


def parse_toneladas_usuario(texto: str):
    """Aceita formatos como '411,12', '1.124,78', '411.12', '0' ou vazio."""
    txt = str(texto or "").strip()
    if not txt:
        return None
    txt = re.sub(r"(?i)\s*(?:toneladas?|ton|t)\b", "", txt).strip()
    txt = txt.replace(" ", "")
    if not txt:
        return None

    if "," in txt and "." in txt:
        if txt.rfind(",") > txt.rfind("."):
            txt = txt.replace(".", "").replace(",", ".")
        else:
            txt = txt.replace(",", "")
    elif "," in txt:
        txt = txt.replace(",", ".")

    try:
        val = float(txt)
    except ValueError:
        raise ValueError(f"Toneladas inválidas: {texto!r}")

    if val < 0:
        raise ValueError(f"Toneladas não podem ser negativas: {texto!r}")
    if val == 0:
        return 0
    return round(val, 3)


def formatar_toneladas_exibicao(valor) -> str:
    if valor is None:
        return ""
    if valor == 0:
        return "0"
    if float(valor).is_integer():
        return str(int(valor))
    txt = f"{float(valor):.3f}".rstrip("0").rstrip(".")
    return txt.replace(".", ",")


def formatar_faixa_cps(cps: list) -> str:
    """Agrupa CPs em intervalos legíveis (ex.: '4655–4656, 4718–4722')."""
    if not cps:
        return ""
    ordenados = sorted(set(cps))
    grupos = []
    ini = fim = ordenados[0]
    for cp in ordenados[1:]:
        if cp == fim + 1:
            fim = cp
        else:
            grupos.append(f"{ini}–{fim}" if ini != fim else f"{ini}")
            ini = fim = cp
    grupos.append(f"{ini}–{fim}" if ini != fim else f"{ini}")
    return ", ".join(grupos)


def formatar_data_lote(lote: dict) -> str:
    datas = lote.get("datas_exec") or [lote["data_exec"]]
    unicas = sorted(set(datas))
    if len(unicas) == 1:
        return unicas[0].strftime("%d/%m/%y")
    return f"{unicas[0].strftime('%d/%m')}→{unicas[-1].strftime('%d/%m')}"


def resumir_campo_misto(valores: list, max_itens: int = 2) -> str:
    unicos = []
    for v in valores:
        s = str(v).strip()
        if s and s not in unicos:
            unicos.append(s)
    if not unicos:
        return ""
    if len(unicos) <= max_itens:
        return " + ".join(unicos)
    return f"MISTO ({len(unicos)})"


def aplicar_estacas_lote(lote: dict) -> None:
    """Calcula est_inicial (1º CP) e est_final (último CP) a partir das estacas por CP."""
    mapa_est = lote.get("estacas_por_cp") or {}
    cps = lote.get("cps") or []
    if not mapa_est or not cps:
        return
    est_ini = next((mapa_est[c][0] for c in cps if c in mapa_est and mapa_est[c][0] is not None), None)
    est_fim = next((mapa_est[c][1] for c in reversed(cps) if c in mapa_est and mapa_est[c][1] is not None), None)
    if est_ini is not None:
        lote["est_inicial"] = est_ini
    if est_fim is not None:
        lote["est_final"] = est_fim


def juntar_lotes(lista_lotes: list) -> dict:
    """Une 2 ou mais lotes em um único lote consolidado para receberem o mesmo Nº RG."""
    origens = []
    for lt in lista_lotes:
        if lt.get("eh_juncao") and lt.get("origem_lotes"):
            origens.extend(lt["origem_lotes"])
        else:
            origens.append(dict(lt))

    origens.sort(key=lambda l: (l["data_exec"], l["cps"][0]))

    cps_todos = sorted({cp for lt in origens for cp in lt["cps"]})
    datas_todas = sorted({lt["data_exec"] for lt in origens})
    pistas = [lt["pista"] for lt in origens]
    faixas = [lt["faixa"] for lt in origens]
    tracos = [lt["traco"] for lt in origens]

    estacas_por_cp = {}
    for lt in origens:
        estacas_por_cp.update(lt.get("estacas_por_cp") or {})

    tons_validas = [lt["toneladas"] for lt in lista_lotes if lt.get("toneladas") is not None]
    ton_soma = round(sum(tons_validas), 3) if tons_validas else None
    if ton_soma == 0:
        ton_soma = 0

    primeiro_com = lambda campo: next(
        (lt[campo] for lt in lista_lotes if lt.get(campo) not in (None, "")), None
    )
    ultimo_com = lambda campo: next(
        (lt[campo] for lt in reversed(lista_lotes) if lt.get(campo) not in (None, "")), None
    )

    return {
        "_chave": ("JUNCAO", tuple(cps_todos)),
        "cps": cps_todos,
        "data_exec": datas_todas[0],
        "datas_exec": datas_todas,
        "pista": resumir_campo_misto(pistas, max_itens=2),
        "faixa": resumir_campo_misto(faixas, max_itens=2),
        "traco": resumir_campo_misto(tracos, max_itens=1)
        if len(set(tracos)) > 1
        else tracos[0],
        "est_inicial": primeiro_com("est_inicial"),
        "est_final": ultimo_com("est_final"),
        "rg": primeiro_com("rg"),
        "turno": primeiro_com("turno") or "",
        "equipe": primeiro_com("equipe") or "",
        "toneladas": ton_soma,
        "eh_juncao": True,
        "origem_lotes": origens,
        "estacas_por_cp": estacas_por_cp,
        "marcado": any(lt.get("marcado") for lt in lista_lotes),
    }


def parse_rice(v) -> float | None:
    if v is None:
        return None
    if isinstance(v, str):
        txt = v.strip().replace(" ", "")
        if re.fullmatch(r"\d\.\d{3}", txt):
            n = float(txt)
        else:
            n = parse_num(txt)
    else:
        n = parse_num(v)
    if n is None or n <= 0:
        return None
    return round(n / 1000.0, 4) if n > 100 else round(n, 4)


def round_half_up(v: float) -> int:
    return int(Decimal(str(v)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def format_num(v) -> str:
    if isinstance(v, int):
        return str(v)
    return f"{v:.15g}"


def extrair_rodovia(texto) -> str:
    txt = str(texto or "").strip().upper()
    if not txt:
        return RODOVIA_PADRAO
    m = re.search(r"\b(SP|BR|MG|PR|RJ|SC|RS|BA|GO|MS|MT|ES)\s*[-/]?\s*(\d{2,4})\b", txt)
    if m:
        return f"{m.group(1)}-{m.group(2)}"
    return RODOVIA_PADRAO


def map_pista(pista_raw) -> str:
    txt = remover_acentos(str(pista_raw or "")).upper().strip()
    txt = re.sub(r"^(?:PISTA|SENTIDO|LADO)\s+", "", txt).strip()
    mapa_sigla = {
        "L": "LESTE",
        "O": "OESTE",
        "N": "NORTE",
        "S": "SUL",
        "INT": "INTERNA",
        "EXT": "EXTERNA",
    }
    return mapa_sigla.get(txt, txt)


def map_faixa(faixa_raw):
    if isinstance(faixa_raw, (int, float)) and not isinstance(faixa_raw, bool):
        if float(faixa_raw).is_integer() and int(faixa_raw) > 0:
            return int(faixa_raw)
    txt_orig = str(faixa_raw or "").strip().upper()
    if not txt_orig:
        return ""
    if txt_orig in FAIXA_MAP:
        return FAIXA_MAP[txt_orig]

    norm = remover_acentos(txt_orig)
    norm = re.sub(r"[.\-_/]+", " ", norm)
    norm = re.sub(r"\s+", " ", norm).strip()

    if norm in ("AC", "ACOST", "ACOSTAMENTO") or norm.startswith("ACOST"):
        return "AC"
    if "SEGURANCA" in norm or norm in ("FX SEG", "FAIXA SEG", "SEG"):
        return "FX. SEGURANÇA"
    if "CABINE" in norm or norm == "AVI" or "PEDAGIO" in norm:
        return "AVI"
    m = re.fullmatch(r"(?:FAIXA|FX|F)?\s*0*(\d+)", norm)
    if m:
        return int(m.group(1))
    return txt_orig


def map_produto(prod_raw, material_raw="", extras_raw=""):
    """Reconhece código em qualquer posição (ex.: '804', 'NEOVIA889', '818 - GAP').
    No projeto 16-19, aceita somente os códigos 804 e 889 (nunca gera 002)."""
    txt_prod = str(prod_raw or "").strip()
    txt_mat = str(material_raw or "").strip()
    txt_ext = str(extras_raw or "").strip()
    combinado = " ".join(p for p in (txt_prod, txt_mat, txt_ext) if p).strip()
    if not combinado:
        return "NÃO INFORMADO", "NÃO INFORMADO"

    # Reconhece códigos conhecidos mesmo colados em letras/símbolos (ex.: NEOVIA804, 16-19_889)
    for cod in re.findall(r"(?<!\d)(\d{3,4})(?!\d)", combinado):
        if cod in PRODUTO_MAP:
            return PRODUTO_MAP[cod]

    upper = remover_acentos(combinado).upper()

    # Para 16-19, somente 804 e 889 existem — nunca inventar '16-19: NEOVIA-002'
    if "16-19" in upper or "16/19" in upper or "16 19" in upper:
        return "16-19MM", "16-19MM"

    # Ignora números iniciados com 0 (ex.: 001, 002) no fallback de outros materiais
    m_cod = re.search(r"(?<!\d)([1-9]\d{2,3})(?!\d)", combinado)
    cod = m_cod.group(1) if m_cod else "NOVO"
    fab = "SANSON" if "SANSON" in upper else "NEOVIA"

    if "GAP" in upper:
        return f"GAP: {fab}-{cod}", "GAP GRADED"
    if "BN25" in upper or "BN 25" in upper or "BN-25" in upper:
        return f"BN-25-{fab}-{cod}", "BN-25 MM"
    if "SMA" in upper:
        return f"SMA: {fab}-{cod}", "SMA"

    traco_fb = txt_prod.upper() if txt_prod else txt_mat.upper()
    proj_fb = txt_mat.upper() if txt_mat else traco_fb
    return traco_fb, proj_fb


def dividir_lote_se_exceder(lote: dict, max_cps: int = MAX_CPS_POR_LOTE) -> list:
    cps = lote["cps"]
    total = len(cps)
    if total <= max_cps:
        return [lote]

    num_partes = math.ceil(total / max_cps)
    base, resto = divmod(total, num_partes)
    est_map = lote.get("estacas_por_cp") or {}

    sublotes = []
    inicio = 0
    for i in range(num_partes):
        tam = base + (1 if i < resto else 0)
        sub_cps = cps[inicio : inicio + tam]
        sub = dict(lote)
        sub["cps"] = sub_cps
        sub["rg"] = None
        sub["toneladas"] = None
        sub["eh_juncao"] = False
        sub["marcado"] = bool(lote.get("marcado", False))
        sub.pop("origem_lotes", None)
        sub["estacas_por_cp"] = {c: est_map[c] for c in sub_cps if c in est_map}
        aplicar_estacas_lote(sub)
        sublotes.append(sub)
        inicio += tam
    return sublotes


def carregar_preferencias(caminho_prefs: str = ARQ_PREFS) -> dict:
    padrao = {
        "caminho_planilha": "",
        "caminho_saida": "",
        "ultima_pasta_vazios": "",
        "est_inicial": "",
        "est_final": "",
        "rg": "",
        "turno": "",
        "equipe": "",
        "toneladas": "",
        "modo_salvamento": "copia",
        "replicar_dia": True,
        "backup_auto": False,
    }
    alvo = caminho_prefs
    if not os.path.isfile(alvo):
        legado = _obter_caminho_prefs_legado()
        if os.path.isfile(legado):
            alvo = legado
        else:
            return padrao
    try:
        with open(alvo, "r", encoding="utf-8") as f:
            dados = json.load(f)
        if isinstance(dados, dict):
            padrao.update({k: dados[k] for k in padrao if k in dados})
    except Exception:
        pass
    return padrao


def salvar_preferencias(dados: dict, caminho_prefs: str = ARQ_PREFS) -> None:
    try:
        os.makedirs(os.path.dirname(caminho_prefs), exist_ok=True)
        with open(caminho_prefs, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# ==============================================================================
# LEITOR UNIVERSAL DE PLANILHAS DE CPs (MÚLTIPLOS FORMATOS) E INSPEÇÃO XML
# ==============================================================================

def localizar_xml_aba(zin: zipfile.ZipFile, nome_aba: str) -> str:
    wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root}
    ns = {"m": NS_MAIN}
    for sh in wb_root.findall(".//m:sheet", ns):
        if sh.attrib.get("name") == nome_aba:
            rid = sh.attrib[f"{{{NS_REL}}}id"]
            target = rid_to_target[rid].lstrip("/")
            return target if target.startswith("xl/") else f"xl/{target}"
    raise ValueError(f"Aba '{nome_aba}' não encontrada na planilha.")


def _pontuar_celula_campo(norm_txt: str, campo: str) -> int:
    if not norm_txt:
        return 0
    regra = REGRAS_COLUNAS[campo]
    if norm_txt in regra["exact"]:
        return 100
    for exc in regra["exclude"]:
        if exc in norm_txt:
            return 0
    for pat in regra["contains"]:
        if pat in norm_txt:
            return 70
    return 0


def _mapear_linha_cabecalho(row_vals: list) -> tuple[dict, int]:
    candidatos = []
    for col_i, val in enumerate(row_vals):
        norm = normalizar_cabecalho(val)
        if not norm:
            continue
        for campo in REGRAS_COLUNAS:
            sc = _pontuar_celula_campo(norm, campo)
            if sc > 0:
                candidatos.append((sc, campo, col_i))

    candidatos.sort(key=lambda x: (-x[0], x[2]))
    mapa = {}
    cols_usadas = set()
    for sc, campo, col_i in candidatos:
        if campo not in mapa and col_i not in cols_usadas:
            mapa[campo] = col_i
            cols_usadas.add(col_i)

    chaves_hit = len(set(mapa.keys()) & CAMPOS_CHAVE)
    score_total = chaves_hit * 100 + len(mapa) * 10
    if "cp" in mapa:
        score_total += 200
    if {"ms", "mss", "mim"}.issubset(mapa.keys()):
        score_total += 250
    return mapa, score_total


def _combinar_duas_linhas_cabecalho(row_sup: list, row_inf: list) -> list:
    """Combina cabeçalhos mesclados de 2 linhas (ex.: linha superior 'PESOS (g)', inferior 'AO AR')."""
    nao_vazios_sup = [v for v in row_sup if v is not None and str(v).strip() != ""]
    if len(nao_vazios_sup) < 2:
        return row_inf
    tam = max(len(row_sup), len(row_inf))
    combinada = []
    ultimo_sup = ""
    for i in range(tam):
        v_sup = row_sup[i] if i < len(row_sup) else None
        v_inf = row_inf[i] if i < len(row_inf) else None
        if v_sup is not None and str(v_sup).strip() != "":
            ultimo_sup = str(v_sup).strip()
        s_inf = str(v_inf).strip() if v_inf is not None else ""
        if s_inf and ultimo_sup and s_inf.upper() != ultimo_sup.upper():
            combinada.append(f"{ultimo_sup} {s_inf}")
        elif s_inf:
            combinada.append(s_inf)
        else:
            combinada.append(v_sup)
    return combinada


def _ler_abas_planilha(caminho: str) -> list[tuple[str, list[list]]]:
    ext = os.path.splitext(caminho)[1].lower()
    if ext == ".csv":
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                with open(caminho, "r", encoding=enc, newline="") as f:
                    amostra = f.read(4096)
                    f.seek(0)
                    delim = ";" if amostra.count(";") >= amostra.count(",") else ","
                    if amostra.count("\t") > max(amostra.count(";"), amostra.count(",")):
                        delim = "\t"
                    linhas = list(csv.reader(f, delimiter=delim))
                    return [("CSV", linhas)]
            except UnicodeDecodeError:
                continue
        raise ValueError("Não foi possível decodificar o arquivo CSV.")

    if ext == ".xls":
        try:
            import xlrd
        except ImportError:
            raise ValueError(
                "Arquivo .xls legado detectado. Salve como .xlsx ou .csv (ou instale 'xlrd')."
            )
        wb_xls = xlrd.open_workbook(caminho)
        abas = []
        for sh in wb_xls.sheets():
            linhas = [sh.row_values(r) for r in range(sh.nrows)]
            abas.append((sh.name, linhas))
        return abas

    wb = openpyxl.load_workbook(caminho, data_only=True, read_only=True)
    abas = []
    try:
        for nome in wb.sheetnames:
            ws = wb[nome]
            linhas = [list(r) for r in ws.iter_rows(values_only=True)]
            abas.append((nome, linhas))
    finally:
        wb.close()
    return abas


def carregar_vazios(caminho_vazios: str):
    """
    Lê automaticamente planilhas de CPs em múltiplos formatos:
    - VAZIOS CP tradicional (cabeçalho na linha 1)
    - Extração de Corpos de Prova Consolidado (títulos mesclados + cabeçalho em qualquer linha)
    - Planilhas com múltiplas abas, cabeçalho de 2 linhas, CSV, etc.
    """
    abas = _ler_abas_planilha(caminho_vazios)
    melhor = None

    for nome_aba, linhas in abas:
        limite = min(len(linhas), 35)
        for idx_r in range(limite):
            row_cur = linhas[idx_r]
            mapa_s, score_s = _mapear_linha_cabecalho(row_cur)
            if "cp" in mapa_s and score_s >= 400:
                if melhor is None or score_s > melhor[0]:
                    melhor = (score_s, nome_aba, idx_r, mapa_s, row_cur, linhas)

            if idx_r > 0:
                comb = _combinar_duas_linhas_cabecalho(linhas[idx_r - 1], row_cur)
                mapa_c, score_c = _mapear_linha_cabecalho(comb)
                if "cp" in mapa_c and score_c >= 400 and score_c > score_s + 50:
                    if melhor is None or score_c > melhor[0]:
                        melhor = (score_c, nome_aba, idx_r, mapa_c, comb, linhas)

    if melhor is None:
        raise ValueError(
            "Não foi possível identificar automaticamente o cabeçalho da planilha de CPs.\n"
            "Verifique se o arquivo possui colunas como Nº CP/NÚMERO, Data, Pesos (Ao ar/SSS/Imerso) e RICE."
        )

    _, nome_aba, idx_header, mapa, cabecalho_efetivo, linhas = melhor

    def _cab_eh_mm(campo: str) -> bool:
        idx_c = mapa.get(campo)
        if idx_c is None or idx_c >= len(cabecalho_efetivo):
            return False
        norm = normalizar_cabecalho(cabecalho_efetivo[idx_c])
        return " MM" in f" {norm} " and " CM" not in f" {norm} "

    espes_em_mm = _cab_eh_mm("espes")
    espes_proj_em_mm = _cab_eh_mm("espes_proj")

    rodovia_cabecalho = RODOVIA_PADRAO
    for idx_top in range(idx_header):
        for val in linhas[idx_top]:
            if val:
                m_rod = re.search(
                    r"\b(SP|BR|MG|PR|RJ|SC|RS|BA|GO|MS|MT|ES)\s*[-/]?\s*(\d{2,4})\b",
                    str(val).upper(),
                )
                if m_rod:
                    rodovia_cabecalho = f"{m_rod.group(1)}-{m_rod.group(2)}"
                    break

    cols_extras_proj = []
    for idx_c, cab_val in enumerate(cabecalho_efetivo):
        if idx_c in (mapa.get("produto"), mapa.get("material")):
            continue
        norm_c = normalizar_cabecalho(cab_val)
        if (
            _pontuar_celula_campo(norm_c, "produto") > 0
            or _pontuar_celula_campo(norm_c, "material") > 0
        ):
            cols_extras_proj.append(idx_c)

    cod_16_19_cabecalho = ""
    for idx_top in range(idx_header):
        for val in linhas[idx_top]:
            if val:
                for c_top in re.findall(r"(?<!\d)(\d{3,4})(?!\d)", str(val)):
                    if c_top in CODIGOS_16_19_VALIDOS:
                        cod_16_19_cabecalho = c_top
                        break
            if cod_16_19_cabecalho:
                break
        if cod_16_19_cabecalho:
            break

    def pegar(row, campo):
        idx_c = mapa.get(campo)
        if idx_c is None or idx_c >= len(row):
            return None
        return row[idx_c]

    registros = {}
    duplicados = []
    avisos = []
    extras_auto = set()

    for num_linha_ex, row in enumerate(linhas[idx_header + 1 :], start=idx_header + 2):
        if not any(v is not None and str(v).strip() != "" for v in row):
            continue

        cp_int = parse_cp_num(pegar(row, "cp"))
        if cp_int is None:
            continue

        if cp_int in registros:
            duplicados.append(cp_int)
            continue

        d_exec = parse_date(pegar(row, "data_exec"))
        d_extr = parse_date(pegar(row, "data_extr"))
        d_prot = parse_date(pegar(row, "data_prot"))

        if d_exec is None:
            d_exec = d_extr or d_prot
        if d_extr is None:
            d_extr = d_exec or d_prot
        if d_prot is None:
            d_prot = d_extr or d_exec

        if d_exec is None:
            avisos.append(f"Linha {num_linha_ex} (CP {cp_int}): data ausente/inválida — ignorado.")
            continue

        pista = map_pista(pegar(row, "pista"))
        faixa = map_faixa(pegar(row, "faixa"))
        estaca = parse_estaca(pegar(row, "estaca"))
        est_ini = parse_estaca(pegar(row, "estaca_ini"))
        est_fim = parse_estaca(pegar(row, "estaca_fim"))
        if estaca is None and est_ini is not None:
            estaca = est_ini

        pos = str(pegar(row, "posicao") or "").strip().upper()
        extras_proj_vals = [
            str(row[ic]).strip()
            for ic in cols_extras_proj
            if ic < len(row) and row[ic] is not None and str(row[ic]).strip() != ""
        ]
        traco, projeto = map_produto(
            pegar(row, "produto"),
            pegar(row, "material"),
            " ".join(extras_proj_vals),
        )
        if traco == "16-19MM" and cod_16_19_cabecalho:
            traco, projeto = PRODUTO_MAP[cod_16_19_cabecalho]
        elif traco == "16-19MM":
            avisos.append(
                f"CP {cp_int}: projeto 16-19 sem código 804 ou 889 identificado na origem."
            )

        obra_raw = pegar(row, "obra")
        rodovia = extrair_rodovia(obra_raw) if obra_raw else rodovia_cabecalho

        espes = parse_num(pegar(row, "espes"))
        if espes is not None and espes_em_mm and espes >= 15:
            espes = round(espes / 10.0, 2)

        espes_proj_arq = parse_num(pegar(row, "espes_proj"))
        if espes_proj_arq is not None and espes_proj_em_mm and espes_proj_arq >= 15:
            espes_proj_arq = round(espes_proj_arq / 10.0, 2)

        if espes_proj_arq is not None and espes_proj_arq > 0:
            espes_proj = int(espes_proj_arq) if float(espes_proj_arq).is_integer() else espes_proj_arq
            extras_auto.add("Esp. Projeto")
        elif "818" in traco:
            espes_proj = 3
        elif espes is not None:
            espes_proj = round_half_up(espes)
        else:
            espes_proj = None

        rice = parse_rice(pegar(row, "rice"))
        ms = parse_num(pegar(row, "ms"))
        mss = parse_num(pegar(row, "mss"))
        mim = parse_num(pegar(row, "mim"))
        fator_raw = parse_num(pegar(row, "fator"))
        fator = fator_raw if (fator_raw is not None and fator_raw > 0) else FATOR_TEMPERATURA_PADRAO

        turno = str(pegar(row, "turno") or "").strip().upper()
        equipe = str(pegar(row, "equipe") or "").strip().upper()
        lacre = str(pegar(row, "lacre") or "").strip()
        rg_val = parse_cp_num(pegar(row, "rg"))
        ton_val = parse_num(pegar(row, "toneladas"))

        if est_ini is not None or est_fim is not None:
            extras_auto.add("Est. Ini/Fim")
        if turno:
            extras_auto.add("Turno")
        if equipe:
            extras_auto.add("Equipe")
        if rg_val is not None:
            extras_auto.add("Nº RG")
        if ton_val is not None:
            extras_auto.add("Toneladas")

        values = {
            "B": (d_exec - EXCEL_EPOCH).days,
            "C": (d_extr - EXCEL_EPOCH).days,
            "D": (d_prot - EXCEL_EPOCH).days,
            "F": pista,
            "G": faixa,
            "I": pos,
            "Y": rodovia,
            "AE": traco,
            "AF": projeto,
        }
        if estaca is not None:
            values["H"] = estaca
        if espes is not None:
            values["J"] = espes
            values["AB"] = espes
        else:
            avisos.append(f"CP {cp_int}: espessura (ESP. CP) em branco — gravado sem col. J/AB/L/BF/BG.")
        if espes_proj is not None:
            values["K"] = espes_proj
        if rice is not None:
            values["M"] = rice

        wn = excel_weeknum(d_extr)
        calc = {
            "BB": ("num", wn),
            "BE": ("num", wn),
        }

        if espes is not None and espes_proj is not None and espes_proj > 0:
            rel_ab = espes / espes_proj
            bg_val = -(1.0 - (espes / espes_proj))
            bf_val = 1 if (bg_val < -0.05 or bg_val > 0.05) else 0
            calc["L"] = ("num", rel_ab)
            calc["BF"] = ("num", bf_val)
            calc["BG"] = ("num", bg_val)

        gmb = None
        vv = None
        if ms is not None and mss is not None and mim is not None:
            vol = mss - mim
            if vol <= 0:
                avisos.append(
                    f"CP {cp_int}: volume inválido (SSS={mss} - Imerso={mim} = {vol}) — massas ignoradas."
                )
            else:
                gmb = (ms / vol) * fator
                values["N"] = ms
                values["O"] = mss
                values["P"] = mim
                values["AQ"] = ms
                values["AR"] = mss
                values["AS"] = mim
                values["AT"] = vol
                values["AU"] = gmb
                calc["Q"] = ("num", vol)
                calc["R"] = ("num", gmb)
                if rice is not None and rice > 0:
                    vv = 1.0 - (gmb / rice)
                    values["AV"] = vv
                    calc["S"] = ("num", vv)
        else:
            avisos.append(f"CP {cp_int}: pesos (ao ar/SSS/imerso) incompletos — vazios omitidos.")

        registros[cp_int] = {
            "meta": {
                "cp": cp_int,
                "data_exec": d_exec,
                "data_extr": d_extr,
                "pista": pista,
                "faixa": faixa,
                "traco": traco,
                "projeto": projeto,
                "estaca": estaca,
                "est_inicial": est_ini,
                "est_final": est_fim,
                "espes": espes,
                "espes_proj": espes_proj,
                "gmb": gmb,
                "vv": vv,
                "rice": rice,
                "turno": turno,
                "equipe": equipe,
                "rg": rg_val,
                "toneladas": ton_val,
                "lacre": lacre,
                "rodovia": rodovia,
            },
            "values": values,
            "calc": calc,
        }

    meta_leitura = {
        "aba": nome_aba,
        "linha_cabecalho": idx_header + 1,
        "colunas_mapeadas": sorted(mapa.keys()),
        "extras_auto": sorted(extras_auto),
        "avisos": avisos,
    }
    return registros, duplicados, meta_leitura


def inspecionar_lotes_pendentes(caminho_planilha: str, caminho_vazios: str) -> dict:
    vazios_by_cp, duplicados, meta_leitura = carregar_vazios(caminho_vazios)
    alvo_cps = set(vazios_by_cp.keys())

    cps_vazios_na_planilha = set()
    cps_ja_preenchidos = set()
    equipes_encontradas = set(EQUIPES_PADRAO)
    turnos_encontrados = set(TURNOS_PADRAO)
    ultimo_rg = 0

    for reg in vazios_by_cp.values():
        m = reg["meta"]
        if m.get("turno"):
            turnos_encontrados.add(m["turno"])
        if m.get("equipe"):
            equipes_encontradas.add(m["equipe"])

    with zipfile.ZipFile(caminho_planilha, "r") as zin:
        dados_path = localizar_xml_aba(zin, "DADOS")
        sheet_xml = zin.read(dados_path).decode("utf-8")
        ns = {"m": NS_MAIN}
        if "xl/sharedStrings.xml" in zin.namelist():
            ss_root = ET.fromstring(zin.read("xl/sharedStrings.xml"))
            ss_list = [
                "".join(t.text or "" for t in si.findall(".//m:t", ns))
                for si in ss_root.findall("m:si", ns)
            ]
        else:
            ss_list = []

    row_re = re.compile(r'<row\b[^>]*\br="(\d+)"[^>]*>.*?</row>', re.S)
    cell_a_re = re.compile(r'<c\b[^>]*\br="A\d+"[^>]*><v>(\d+)</v></c>')
    cell_b_re = re.compile(r'<c\b[^>]*\br="B\d+"[^>]*>(?:<v>|<is>)')
    cell_w_re = re.compile(r'<c\b[^>]*\br="W\d+"[^>]*><v>(\d+(?:\.0+)?)</v></c>')
    cell_z_re = re.compile(r'<c\b[^>]*\br="Z\d+"[^>]*\bt="s"[^>]*><v>(\d+)</v></c>')
    cell_aa_re = re.compile(r'<c\b[^>]*\br="AA\d+"[^>]*\bt="s"[^>]*><v>(\d+)</v></c>')

    for m in row_re.finditer(sheet_xml):
        r_num = int(m.group(1))
        if r_num == 1:
            continue
        r_xml = m.group(0)
        has_b = bool(cell_b_re.search(r_xml))

        if has_b:
            mw = cell_w_re.search(r_xml)
            if mw:
                rg = int(float(mw.group(1)))
                if rg > ultimo_rg:
                    ultimo_rg = rg
            mz = cell_z_re.search(r_xml)
            if mz and int(mz.group(1)) < len(ss_list):
                val = ss_list[int(mz.group(1))].strip().upper()
                if val and val != "-":
                    turnos_encontrados.add(val)
            maa = cell_aa_re.search(r_xml)
            if maa and int(maa.group(1)) < len(ss_list):
                val = ss_list[int(maa.group(1))].strip().upper()
                if val and val != "-":
                    equipes_encontradas.add(val)

        ma = cell_a_re.search(r_xml)
        if ma:
            cp_int = int(ma.group(1))
            if cp_int in alvo_cps:
                if has_b:
                    cps_ja_preenchidos.add(cp_int)
                else:
                    cps_vazios_na_planilha.add(cp_int)

    lotes_brutos = []
    lote_atual = None
    for cp_int in sorted(cps_vazios_na_planilha):
        meta = vazios_by_cp[cp_int]["meta"]
        chave = (
            meta["data_exec"],
            meta["pista"],
            str(meta["faixa"]),
            meta["traco"],
            meta.get("lacre", ""),
        )
        if lote_atual is None or lote_atual["_chave"] != chave:
            lote_atual = {
                "_chave": chave,
                "cps": [cp_int],
                "data_exec": meta["data_exec"],
                "datas_exec": [meta["data_exec"]],
                "pista": meta["pista"],
                "faixa": meta["faixa"],
                "traco": meta["traco"],
                "est_inicial": meta.get("est_inicial"),
                "est_final": meta.get("est_final"),
                "rg": meta.get("rg"),
                "turno": meta.get("turno", ""),
                "equipe": meta.get("equipe", ""),
                "toneladas": meta.get("toneladas"),
                "eh_juncao": False,
                "marcado": False,
                "estacas_por_cp": {
                    cp_int: (meta.get("est_inicial"), meta.get("est_final"))
                },
            }
            lotes_brutos.append(lote_atual)
        else:
            lote_atual["cps"].append(cp_int)
            lote_atual["estacas_por_cp"][cp_int] = (
                meta.get("est_inicial"),
                meta.get("est_final"),
            )
            if not lote_atual["turno"] and meta.get("turno"):
                lote_atual["turno"] = meta["turno"]
            if not lote_atual["equipe"] and meta.get("equipe"):
                lote_atual["equipe"] = meta["equipe"]
            if lote_atual["rg"] is None and meta.get("rg") is not None:
                lote_atual["rg"] = meta["rg"]
            if meta.get("toneladas") is not None:
                lote_atual["toneladas"] = meta["toneladas"]

    for lote in lotes_brutos:
        aplicar_estacas_lote(lote)

    lotes = []
    for lote in lotes_brutos:
        lotes.extend(dividir_lote_se_exceder(lote, MAX_CPS_POR_LOTE))

    lotes.sort(key=lambda l: (l["data_exec"], l["cps"][0]))
    nao_encontrados = sorted(alvo_cps - cps_vazios_na_planilha - cps_ja_preenchidos)

    todos_cps = []
    for cp_int in sorted(vazios_by_cp.keys()):
        m_cp = vazios_by_cp[cp_int]["meta"]
        if cp_int in cps_vazios_na_planilha:
            status_cp = "Pendente"
        elif cp_int in cps_ja_preenchidos:
            status_cp = "Lançado"
        else:
            status_cp = "Fora DADOS"
        todos_cps.append({
            "cp": cp_int,
            "data_exec": m_cp["data_exec"],
            "pista": m_cp["pista"],
            "faixa": m_cp["faixa"],
            "traco": m_cp["traco"],
            "estaca": m_cp.get("estaca"),
            "espes": m_cp.get("espes"),
            "vv": m_cp.get("vv"),
            "status": status_cp,
        })

    return {
        "lotes": lotes,
        "todos_cps": todos_cps,
        "total_pendentes": len(cps_vazios_na_planilha),
        "total_ja_preenchidos": len(cps_ja_preenchidos),
        "duplicados": sorted(duplicados),
        "nao_encontrados": nao_encontrados,
        "ultimo_rg": ultimo_rg,
        "equipes": sorted(equipes_encontradas),
        "turnos": sorted(turnos_encontrados),
        "meta_leitura": meta_leitura,
    }


def carregar_resumo_cps_vazios(caminho_vazios: str) -> tuple[list, dict]:
    """Carrega apenas a lista completa de CPs da planilha de vazios (útil antes de vincular Corpo de Prova)."""
    vazios_by_cp, _dups, meta_leitura = carregar_vazios(caminho_vazios)
    todos_cps = []
    for cp_int in sorted(vazios_by_cp.keys()):
        m_cp = vazios_by_cp[cp_int]["meta"]
        todos_cps.append({
            "cp": cp_int,
            "data_exec": m_cp["data_exec"],
            "pista": m_cp["pista"],
            "faixa": m_cp["faixa"],
            "traco": m_cp["traco"],
            "estaca": m_cp.get("estaca"),
            "espes": m_cp.get("espes"),
            "vv": m_cp.get("vv"),
            "status": "Carregado",
        })
    return todos_cps, meta_leitura


# ==============================================================================
# MOTOR DE GRAVAÇÃO XML (PRESERVA 100% DA INTEGRIDADE DO XLSX)
# ==============================================================================

def carregar_contraprovas(caminho_planilha: str) -> set:
    cps = set()
    try:
        wb = openpyxl.load_workbook(caminho_planilha, data_only=True, read_only=True)
        if "DADOS.C.P" in wb.sheetnames:
            ws = wb["DADOS.C.P"]
            for row in ws.iter_rows(min_row=2, values_only=True):
                if (
                    len(row) >= 3
                    and isinstance(row[1], (int, float))
                    and isinstance(row[2], (int, float))
                    and row[2] > 0
                ):
                    cps.add(int(row[1]))
        wb.close()
    except Exception:
        pass
    return cps


def extrair_estilos_com_borda(styles_xml: str) -> set[str]:
    """Retorna os índices de estilo (cellXfs) que possuem borda visível no styles.xml."""
    com_borda = set()
    if not styles_xml:
        return com_borda
    try:
        root = ET.fromstring(styles_xml.encode("utf-8"))
        ns = {"m": NS_MAIN}
        borders_visiveis = set()
        borders_el = root.find("m:borders", ns)
        if borders_el is not None:
            for idx_b, b_el in enumerate(borders_el.findall("m:border", ns)):
                for lado in ("left", "right", "top", "bottom"):
                    l_el = b_el.find(f"m:{lado}", ns)
                    if l_el is not None and l_el.attrib.get("style"):
                        borders_visiveis.add(str(idx_b))
                        break
        cell_xfs = root.find("m:cellXfs", ns)
        if cell_xfs is not None:
            for idx_xf, xf in enumerate(cell_xfs.findall("m:xf", ns)):
                if xf.attrib.get("borderId", "0") in borders_visiveis:
                    com_borda.add(str(idx_xf))
    except Exception:
        pass
    return com_borda


def extrair_estilos_colunas(sheet_xml: str) -> dict[int, str]:
    """Lê estilos definidos em nível de coluna (<cols><col style='...'/>)."""
    col_styles = {}
    m_cols = re.search(r"<cols\b[^>]*>.*?</cols>", sheet_xml, re.S)
    if not m_cols:
        return col_styles
    try:
        wrapped = f'<w xmlns="{NS_MAIN}">{m_cols.group(0)}</w>'
        cols_el = ET.fromstring(wrapped.encode("utf-8"))[0]
        for col_el in cols_el.findall(f"{{{NS_MAIN}}}col"):
            st = col_el.attrib.get("style")
            if st and st != "0":
                c_min = int(col_el.attrib.get("min", "0"))
                c_max = int(col_el.attrib.get("max", "0"))
                for ci in range(c_min, c_max + 1):
                    col_styles[ci] = st
    except Exception:
        pass
    return col_styles


def extrair_estilos_referencia(
    sheet_xml: str, estilos_com_borda: set[str] | None = None
) -> tuple[dict[str, str], dict[str, str]]:
    """Extrai o estilo predominante de cada coluna (priorizando estilos com borda)
    para usar APENAS quando a célula ainda não existe no XML da linha."""
    estilos_com_borda = estilos_com_borda or set()
    cont_borda: dict[str, dict[str, int]] = {}
    cont_geral: dict[str, dict[str, int]] = {}

    matches = list(re.finditer(r'<row\b[^>]*\br="(\d+)"[^>]*>.*?</row>', sheet_xml, re.S))
    amostradas = 0
    for m in reversed(matches):
        r_num = int(m.group(1))
        if r_num <= 1:
            continue
        row_xml = m.group(0)
        if 'r="A' not in row_xml:
            continue
        try:
            wrapped = f'<w xmlns="{NS_MAIN}" xmlns:x14ac="{NS_X14AC}">{row_xml}</w>'
            row_el = ET.fromstring(wrapped.encode("utf-8"))[0]
        except Exception:
            continue
        for c in row_el.findall(TAG_C):
            st = c.attrib.get("s")
            if not st or st == "0":
                continue
            col = col_from_ref(c.attrib["r"])
            d_g = cont_geral.setdefault(col, {})
            d_g[st] = d_g.get(st, 0) + 1
            if st in estilos_com_borda:
                d_b = cont_borda.setdefault(col, {})
                d_b[st] = d_b.get(st, 0) + 1
        amostradas += 1
        if amostradas >= 150:
            break

    estilos_borda = {
        col: max(cnts.items(), key=lambda kv: kv[1])[0]
        for col, cnts in cont_borda.items()
    }
    estilos_geral = {
        col: max(cnts.items(), key=lambda kv: kv[1])[0]
        for col, cnts in cont_geral.items()
    }
    return estilos_borda, estilos_geral


def preencher_planilha(
    caminho_planilha: str,
    caminho_vazios: str,
    caminho_saida: str,
    cps_permitidos: set | None = None,
    extras_por_cp: dict | None = None,
    replicar_segmento_dia: bool = True,
    log_fn=print,
) -> dict:
    t0 = time.time()
    extras_por_cp = extras_por_cp or {}

    log_fn("1/4 Lendo dados da planilha de CPs...")
    vazios_by_cp, duplicados, meta_leitura = carregar_vazios(caminho_vazios)
    if cps_permitidos is not None:
        alvo_cps = {cp for cp in cps_permitidos if cp in vazios_by_cp}
        log_fn(
            f"    -> Aba '{meta_leitura['aba']}' (cab. linha {meta_leitura['linha_cabecalho']}) "
            f"| CPs selecionados para preenchimento: {len(alvo_cps)}."
        )
    else:
        alvo_cps = set(vazios_by_cp.keys())
        log_fn(
            f"    -> Aba '{meta_leitura['aba']}' (cab. linha {meta_leitura['linha_cabecalho']}) "
            f"| {len(alvo_cps)} CPs únicos (duplicados ignorados: {len(duplicados)})."
        )

    log_fn("2/4 Verificando contra provas (DADOS.C.P)...")
    contraprovas = carregar_contraprovas(caminho_planilha)

    log_fn("3/4 Atualizando somente os valores na aba DADOS (sem alterar formatação/bordas)...")
    tmp_saida = f"{caminho_saida}.tmp_{os.getpid()}"

    try:
        with zipfile.ZipFile(caminho_planilha, "r") as zin:
            dados_xml_path = localizar_xml_aba(zin, "DADOS")
            sheet_xml = zin.read(dados_xml_path).decode("utf-8")
            wb_xml = zin.read("xl/workbook.xml").decode("utf-8")
            ss_xml = zin.read("xl/sharedStrings.xml").decode("utf-8")
            styles_xml = (
                zin.read("xl/styles.xml").decode("utf-8")
                if "xl/styles.xml" in zin.namelist()
                else ""
            )

            ns = {"m": NS_MAIN}
            ss_root = ET.fromstring(ss_xml.encode("utf-8"))
            ss_map = {}
            ss_total_unique = 0
            for idx_s, si in enumerate(ss_root.findall("m:si", ns)):
                txt = "".join(t.text or "" for t in si.findall(".//m:t", ns))
                if txt not in ss_map:
                    ss_map[txt] = idx_s
                ss_total_unique += 1

            novos_si_xml = []
            added_unique = 0

            def get_ss_index(texto: str) -> int:
                nonlocal ss_total_unique, added_unique
                if texto not in ss_map:
                    ss_map[texto] = ss_total_unique
                    ss_total_unique += 1
                    added_unique += 1
                    space_attr = (
                        ' xml:space="preserve"'
                        if (texto.startswith(" ") or texto.endswith(" "))
                        else ""
                    )
                    novos_si_xml.append(f"<si><t{space_attr}>{escape(texto)}</t></si>")
                return ss_map[texto]

            estilos_com_borda = extrair_estilos_com_borda(styles_xml)
            estilos_colunas = extrair_estilos_colunas(sheet_xml)
            estilos_ref_borda, estilos_ref_geral = extrair_estilos_referencia(
                sheet_xml, estilos_com_borda
            )

            added_ss_refs = 0
            preenchidos = []
            ignorados_existentes = []
            encontrados_na_planilha = set()

            cp_a_re = re.compile(r'<c\b[^>]*\br="A\d+"[^>]*><v>(\d+)</v></c>')

            def editar_linha(match):
                nonlocal added_ss_refs
                full_row_xml = match.group(0)
                m_cp = cp_a_re.search(full_row_xml)
                if not m_cp:
                    return full_row_xml

                cp_num = int(m_cp.group(1))
                if cp_num not in alvo_cps:
                    return full_row_xml

                encontrados_na_planilha.add(cp_num)
                r_num = int(match.group(1))

                wrapped = f'<w xmlns="{NS_MAIN}" xmlns:x14ac="{NS_X14AC}">{full_row_xml}</w>'
                row_el = ET.fromstring(wrapped.encode("utf-8"))[0]
                c_by_col = {col_from_ref(c.attrib["r"]): c for c in row_el.findall(TAG_C)}

                b_el = c_by_col.get("B")
                if b_el is not None and (
                    b_el.find(TAG_V) is not None or b_el.find(TAG_IS) is not None
                ):
                    ignorados_existentes.append(cp_num)
                    return full_row_xml

                registro = vazios_by_cp[cp_num]
                valores = dict(registro["values"])
                calc_map = dict(registro["calc"])
                calc_map["E"] = ("str", "SIM" if cp_num in contraprovas else "NÃO")

                ext = extras_por_cp.get(cp_num, {})
                est_ini = ext.get("est_inicial")
                est_fim = ext.get("est_final")
                rg_val = ext.get("rg")
                turno_val = str(ext.get("turno") or "").strip().upper()
                equipe_val = str(ext.get("equipe") or "").strip().upper()
                ton_val = ext.get("toneladas")
                traco_ext = str(ext.get("traco") or "").strip()
                proj_ext = str(ext.get("projeto") or "").strip()

                if traco_ext:
                    valores["AE"] = traco_ext
                if proj_ext:
                    valores["AF"] = proj_ext
                if est_ini is not None:
                    valores["T"] = est_ini
                    if replicar_segmento_dia:
                        valores["AC"] = est_ini
                if est_fim is not None:
                    valores["U"] = est_fim
                    if replicar_segmento_dia:
                        valores["AD"] = est_fim
                if est_ini is not None and est_fim is not None:
                    calc_map["V"] = ("num", abs(est_fim - est_ini))
                if rg_val is not None:
                    valores["W"] = rg_val
                if turno_val:
                    valores["Z"] = turno_val
                if equipe_val:
                    valores["AA"] = equipe_val
                if ton_val is not None:
                    valores["AW"] = ton_val

                row_style = (
                    row_el.attrib.get("s")
                    if row_el.attrib.get("customFormat") == "1"
                    and row_el.attrib.get("s", "0") != "0"
                    else None
                )

                inseriu_celula_nova = False

                for col, val in valores.items():
                    if col in c_by_col:
                        # Preserva 100% o estilo/bordas originais da célula sem sobrescrever 's'
                        c_el = c_by_col[col]
                    else:
                        c_el = ET.Element(TAG_C, {"r": f"{col}{r_num}"})
                        col_idx = col_to_idx(col)
                        col_st = estilos_colunas.get(col_idx)
                        if col_st and col_st in estilos_com_borda:
                            c_el.attrib["s"] = col_st
                        elif col in estilos_ref_borda:
                            c_el.attrib["s"] = estilos_ref_borda[col]
                        elif row_style:
                            c_el.attrib["s"] = row_style
                        elif col_st:
                            c_el.attrib["s"] = col_st
                        elif col in estilos_ref_geral:
                            c_el.attrib["s"] = estilos_ref_geral[col]
                        c_by_col[col] = c_el
                        inseriu_celula_nova = True

                    was_ss = c_el.attrib.get("t") == "s"
                    for ch in list(c_el):
                        c_el.remove(ch)

                    if isinstance(val, str):
                        c_el.attrib["t"] = "s"
                        if not was_ss:
                            added_ss_refs += 1
                        v_el = ET.SubElement(c_el, TAG_V)
                        v_el.text = str(get_ss_index(val))
                    else:
                        c_el.attrib.pop("t", None)
                        v_el = ET.SubElement(c_el, TAG_V)
                        v_el.text = format_num(val)

                for fcol, (kind, val) in calc_map.items():
                    c_el = c_by_col.get(fcol)
                    if c_el is None or c_el.find(TAG_F) is None:
                        continue
                    v_el = c_el.find(TAG_V)
                    if v_el is None:
                        v_el = ET.SubElement(c_el, TAG_V)
                    if kind == "str":
                        c_el.attrib["t"] = "str"
                        v_el.text = str(val)
                    else:
                        c_el.attrib.pop("t", None)
                        v_el.text = format_num(val)

                if rg_val is not None:
                    ax_el = c_by_col.get("AX")
                    if ax_el is not None and ax_el.find(TAG_F) is not None:
                        ax_v = ax_el.find(TAG_V)
                        if ax_v is not None:
                            ax_el.remove(ax_v)

                if inseriu_celula_nova:
                    for ch in list(row_el):
                        row_el.remove(ch)
                    for col_k in sorted(c_by_col.keys(), key=col_to_idx):
                        row_el.append(c_by_col[col_k])

                preenchidos.append(cp_num)
                out_row = ET.tostring(row_el, encoding="unicode")
                out_row = re.sub(
                    r"^(<row\b[^>]*>)",
                    lambda mm: re.sub(
                        r'\s+xmlns(?::[a-zA-Z0-9]+)?="[^"]*"', "", mm.group(1)
                    ),
                    out_row,
                    count=1,
                )
                return out_row

            novo_sheet_xml = re.sub(
                r'<row\b[^>]*\br="(\d+)"[^>]*>.*?</row>',
                editar_linha,
                sheet_xml,
                flags=re.S,
            )

            if novos_si_xml:
                ss_xml = ss_xml.replace("</sst>", "".join(novos_si_xml) + "</sst>")
            if added_ss_refs or added_unique:
                old_count = int(ss_root.attrib.get("count", 0))
                old_unique = int(
                    ss_root.attrib.get("uniqueCount", ss_total_unique - added_unique)
                )
                ss_xml = re.sub(
                    r'\bcount="\d+"', f'count="{old_count + added_ss_refs}"', ss_xml, count=1
                )
                ss_xml = re.sub(
                    r'\buniqueCount="\d+"',
                    f'uniqueCount="{old_unique + added_unique}"',
                    ss_xml,
                    count=1,
                )

            if 'fullCalcOnLoad="1"' not in wb_xml:
                if 'fullCalcOnLoad="0"' in wb_xml:
                    wb_xml = wb_xml.replace('fullCalcOnLoad="0"', 'fullCalcOnLoad="1"')
                else:
                    wb_xml = re.sub(
                        r'(<calcPr\b[^>]*?)(\s*/?>)',
                        r'\1 fullCalcOnLoad="1"\2',
                        wb_xml,
                        count=1,
                    )

            ET.fromstring(novo_sheet_xml.encode("utf-8"))
            ET.fromstring(ss_xml.encode("utf-8"))
            ET.fromstring(wb_xml.encode("utf-8"))

            log_fn("4/4 Gravando arquivo final com segurança...")
            with zipfile.ZipFile(tmp_saida, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    if item.filename == dados_xml_path:
                        zout.writestr(item, novo_sheet_xml.encode("utf-8"))
                    elif item.filename == "xl/sharedStrings.xml":
                        zout.writestr(item, ss_xml.encode("utf-8"))
                    elif item.filename == "xl/workbook.xml":
                        zout.writestr(item, wb_xml.encode("utf-8"))
                    else:
                        zout.writestr(item, zin.read(item.filename))

        os.replace(tmp_saida, caminho_saida)
    except Exception:
        if os.path.exists(tmp_saida):
            with suppress(OSError):
                os.remove(tmp_saida)
        raise

    nao_encontrados = sorted(alvo_cps - encontrados_na_planilha)
    elapsed = time.time() - t0

    log_fn(
        f"[OK] {len(preenchidos)} CP(s) gravado(s)"
        + (f" ({formatar_faixa_cps(preenchidos)})" if preenchidos else "")
        + f" | Ignorados: {len(ignorados_existentes)} | Tempo: {elapsed:.2f}s"
    )
    if nao_encontrados:
        log_fn(f"[AVISO] CPs não encontrados na col. A de DADOS: {nao_encontrados}")
    log_fn(f"[SALVO] {caminho_saida}")

    return {
        "preenchidos": sorted(preenchidos),
        "ignorados": sorted(ignorados_existentes),
        "duplicados": sorted(duplicados),
        "nao_encontrados": nao_encontrados,
        "tempo_s": elapsed,
        "saida": caminho_saida,
    }


# ==============================================================================
# COMPONENTES VISUAIS DARK DASHBOARD (ESTÉTICA UNIFICADA COM EXTRAÇÃO DE CP)
# ==============================================================================

def criar_card(parent, padx=12, pady=10, bg=None, borda=None):
    """Cria um painel escuro com borda sutil e cantos retos (padrão Extração de CP)."""
    cor_bg = bg if bg is not None else TEMA["card"]
    cor_borda = borda if borda is not None else TEMA["borda"]
    externo = tk.Frame(parent, bg=cor_bg, highlightbackground=cor_borda, highlightthickness=1)
    interno = tk.Frame(externo, bg=cor_bg, padx=padx, pady=pady)
    interno.pack(fill="both", expand=True)
    return externo, interno


class Tooltip:
    """Tooltip flutuante interno desenhado sobre a própria janela principal
    via .place() + .lift(). Elimina 100% o piscar de janela vazia no Windows."""

    _instancia_ativa = None

    def __init__(self, widget, texto_fn, bind_widgets=None, delay_ms: int = 420):
        self.widget = widget
        self.texto_fn = texto_fn
        self.delay_ms = delay_ms
        self._after_id = None
        self._visivel = False

        alvos = tuple(bind_widgets) if bind_widgets is not None else (widget,)
        for w in alvos:
            w.bind("<Enter>", self._ao_entrar, add="+")
            w.bind("<Leave>", self._ao_sair, add="+")
            w.bind("<ButtonPress>", self._ocultar, add="+")
        widget.bind("<Destroy>", self._ocultar, add="+")

    @staticmethod
    def _obter_overlay(top):
        """Retorna (ou cria) um único par (frame, label) reutilizável dentro da janela raiz."""
        box = getattr(top, "_pv_tooltip_box", None)
        if box is not None:
            frm, lbl = box
            with suppress(Exception):
                if frm.winfo_exists() and lbl.winfo_exists():
                    return frm, lbl

        frm = tk.Frame(
            top,
            bg=TEMA["borda_forte"],
            bd=0,
            highlightthickness=0,
        )
        lbl = tk.Label(
            frm,
            text="",
            bg=TEMA["bg_status"],
            fg=TEMA["texto"],
            font=("Segoe UI", 8),
            justify="left",
            wraplength=460,
            padx=9,
            pady=5,
            relief="flat",
            bd=0,
            highlightthickness=0,
        )
        lbl.pack(padx=1, pady=1)
        frm.bind("<ButtonPress>", lambda _e: Tooltip._ocultar_ativo(), add="+")
        top._pv_tooltip_box = (frm, lbl)
        return frm, lbl

    @classmethod
    def _ocultar_ativo(cls):
        if cls._instancia_ativa is not None:
            cls._instancia_ativa._ocultar()

    @staticmethod
    def _calcular_posicao(rel_x: int, rel_y: int, wh: int, tip_w: int, tip_h: int, top_w: int, top_h: int):
        """Calcula coordenadas (x, y) dentro da janela principal evitando cortes nas bordas."""
        x = rel_x + 8
        y = rel_y + wh + 6
        if x + tip_w > top_w - 8:
            x = max(8, top_w - tip_w - 8)
        if x < 8:
            x = 8
        if y + tip_h > top_h - 10:
            y = max(8, rel_y - tip_h - 6)
        if y < 8:
            y = 8
        return x, y

    def _ponteiro_dentro_widget(self) -> bool:
        try:
            if not self.widget.winfo_exists() or not self.widget.winfo_ismapped():
                return False
            px, py = self.widget.winfo_pointerxy()
            wx = self.widget.winfo_rootx()
            wy = self.widget.winfo_rooty()
            ww = self.widget.winfo_width()
            wh = self.widget.winfo_height()
            return wx <= px < (wx + ww) and wy <= py < (wy + wh)
        except Exception:
            return False

    def _ao_entrar(self, _e=None):
        if self._visivel or self._after_id is not None:
            return
        self._after_id = self.widget.after(self.delay_ms, self._mostrar)

    def _ao_sair(self, _e=None):
        # Ignora transições internas entre widgets filhos dentro do mesmo cartão
        if self._ponteiro_dentro_widget():
            return
        self._ocultar()

    def _cancelar(self):
        if self._after_id is not None:
            with suppress(Exception):
                self.widget.after_cancel(self._after_id)
            self._after_id = None

    def _mostrar(self):
        self._after_id = None
        if self._visivel or not self._ponteiro_dentro_widget():
            return
        texto = self.texto_fn() if callable(self.texto_fn) else str(self.texto_fn or "")
        if not texto:
            return

        if Tooltip._instancia_ativa is not None and Tooltip._instancia_ativa is not self:
            Tooltip._instancia_ativa._ocultar()

        try:
            top = self.widget.winfo_toplevel()
            frm, lbl = self._obter_overlay(top)
            lbl.configure(text=texto)

            # Mede sem criar janela externa e sem exibir previamente
            tip_w = lbl.winfo_reqwidth() + 2
            tip_h = lbl.winfo_reqheight() + 2

            rel_x = self.widget.winfo_rootx() - top.winfo_rootx()
            rel_y = self.widget.winfo_rooty() - top.winfo_rooty()
            wh = self.widget.winfo_height()
            top_w = max(top.winfo_width(), tip_w + 16)
            top_h = max(top.winfo_height(), tip_h + 16)

            x, y = self._calcular_posicao(rel_x, rel_y, wh, tip_w, tip_h, top_w, top_h)
            frm.place(x=x, y=y)
            frm.lift()

            self._visivel = True
            Tooltip._instancia_ativa = self
        except Exception:
            self._visivel = False

    def _ocultar(self, _e=None):
        self._cancelar()
        if self._visivel or Tooltip._instancia_ativa is self:
            self._visivel = False
            with suppress(Exception):
                if self.widget.winfo_exists():
                    top = self.widget.winfo_toplevel()
                    box = getattr(top, "_pv_tooltip_box", None)
                    if box is not None and box[0].winfo_exists():
                        box[0].place_forget()
        if Tooltip._instancia_ativa is self:
            Tooltip._instancia_ativa = None


class BotaoModerno(tk.Button):
    """Botão plano estilizado no tema escuro azul-marinho (padrão Extração de CP)."""

    def __init__(
        self,
        parent,
        text,
        command=None,
        bg=None,
        hover_bg=None,
        fg=None,
        font=("Segoe UI", 9, "bold"),
        padx=11,
        pady=6,
        borda=None,
        **kwargs,
    ):
        bg_final = bg if bg is not None else TEMA["cinza_btn"]
        fg_final = fg if fg is not None else TEMA["texto"]
        self._bg_normal = bg_final
        self._bg_hover = hover_bg if hover_bg is not None else bg_final
        self._fg_normal = fg_final
        kw = dict(kwargs)
        if borda:
            kw["highlightbackground"] = borda
            kw["highlightthickness"] = 1
        else:
            kw.setdefault("highlightthickness", 0)

        super().__init__(
            parent,
            text=text,
            command=command,
            bg=bg_final,
            fg=fg_final,
            activebackground=self._bg_hover,
            activeforeground=fg_final,
            disabledforeground=TEMA["disabled_fg"],
            relief="flat",
            bd=0,
            cursor="hand2",
            font=font,
            padx=padx,
            pady=pady,
            **kw,
        )
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)

    def _on_enter(self, _e):
        if str(self["state"]) != "disabled":
            self.configure(bg=self._bg_hover)

    def _on_leave(self, _e):
        if str(self["state"]) != "disabled":
            self.configure(bg=self._bg_normal)

    def set_enabled(self, enabled: bool, text: str | None = None):
        if text is not None:
            self.configure(text=text)
        if enabled:
            self.configure(state="normal", bg=self._bg_normal, fg=self._fg_normal, cursor="hand2")
        else:
            self.configure(
                state="disabled",
                bg=TEMA["disabled_bg"],
                fg=TEMA["disabled_fg"],
                cursor="arrow",
            )


class TileArquivoCP(tk.Frame):
    """Bloco compacto (120×96) com ícone vetorial nítido (56×42) no padrão
    Extração de CP, liberando mais altura vertical para as tabelas de dados."""

    def __init__(
        self,
        parent,
        subtitulo: str,
        cor_selo: str = "#16A34A",
        sigla: str = "X",
        modo_anel: bool = False,
        on_click=None,
        on_right_click=None,
        tooltip_fn=None,
    ):
        super().__init__(
            parent,
            bg=TEMA["campo"],
            highlightbackground=TEMA["borda"],
            highlightthickness=1,
            width=120,
            height=96,
            cursor="hand2",
        )
        self.pack_propagate(False)
        self._cor_selo = cor_selo
        self._sigla = sigla
        self._modo_anel = modo_anel
        self._on_click = on_click
        self._ativo = False
        self._enabled = True
        self._borda_padrao = TEMA["azul"] if modo_anel else TEMA["borda"]

        self.inner = tk.Frame(self, bg=TEMA["campo"], padx=5, pady=3)
        self.inner.pack(fill="both", expand=True)

        self.canvas = tk.Canvas(
            self.inner,
            width=56,
            height=42,
            bg=TEMA["campo"],
            highlightthickness=0,
            bd=0,
            cursor="hand2",
        )
        self.canvas.pack(pady=(0, 1))

        self.lbl_nome = tk.Label(
            self.inner,
            text="Atualizar" if modo_anel else "Selecionar",
            bg=TEMA["campo"],
            fg=TEMA["texto"],
            font=("Segoe UI", 8, "bold"),
            anchor="center",
            cursor="hand2",
        )
        self.lbl_nome.pack(fill="x")

        self.lbl_sub = tk.Label(
            self.inner,
            text=subtitulo,
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7),
            anchor="center",
            cursor="hand2",
        )
        self.lbl_sub.pack(fill="x")

        self.lbl_status = tk.Label(
            self.inner,
            text="Recarregar" if modo_anel else "● Pendente",
            bg=TEMA["campo"],
            fg=TEMA["azul_fg"] if modo_anel else TEMA["ambar_fg"],
            font=("Segoe UI", 7, "bold"),
            anchor="center",
            cursor="hand2",
        )
        self.lbl_status.pack(side="bottom", fill="x")

        self._desenhar_icone(False)
        self.configure(highlightbackground=self._borda_padrao)

        self._hovered = False
        alvos = (self, self.inner, self.canvas, self.lbl_nome, self.lbl_sub, self.lbl_status)
        for w in alvos:
            w.bind("<Enter>", self._hover_in, add="+")
            w.bind("<Leave>", self._hover_out, add="+")
            w.bind("<Button-1>", self._clicar, add="+")
            if on_right_click:
                w.bind("<Button-3>", lambda _e: on_right_click(), add="+")
        if tooltip_fn:
            self._tooltip = Tooltip(self, tooltip_fn, bind_widgets=alvos)

    def _desenhar_icone(self, ativo: bool, hover: bool = False):
        cv = self.canvas
        cv.delete("all")

        if self._modo_anel:
            cor_a = TEMA["disabled_fg"] if not self._enabled else TEMA["primaria"]
            cor_b = TEMA["disabled_fg"] if not self._enabled else TEMA["azul_claro"]
            cor_o = TEMA["borda_forte"] if not hover else TEMA["azul_claro"]
            cv.create_oval(11, 4, 45, 38, outline=cor_o, width=3)
            cv.create_arc(11, 4, 45, 38, start=100, extent=220, style="arc", outline=cor_a, width=3)
            cv.create_arc(11, 4, 45, 38, start=340, extent=100, style="arc", outline=cor_b, width=3)
            cv.create_text(
                28,
                21,
                text="↻",
                fill=TEMA["texto"] if self._enabled else TEMA["disabled_fg"],
                font=("Segoe UI", 15, "bold"),
            )
            return

        # Folha dobrada compacta (padrão Extração de CP)
        cv.create_polygon(
            14, 2,
            35, 2,
            45, 11,
            45, 40,
            14, 40,
            fill="#F8FAFC" if ativo else "#CBD5E1",
            outline="#CBD5E1" if ativo else "#94A3B8",
            width=1.2,
        )
        cv.create_polygon(
            35, 2,
            35, 11,
            45, 11,
            fill="#CBD5E1" if ativo else "#94A3B8",
            outline="#94A3B8",
            width=1,
        )
        for y_ln in (15, 20, 25, 30, 35):
            cv.create_line(29, y_ln, 41, y_ln, fill="#CBD5E1" if ativo else "#94A3B8", width=1.2)
        cv.create_line(35, 14, 35, 36, fill="#CBD5E1" if ativo else "#94A3B8", width=1.2)

        cor = self._cor_selo if ativo else "#475569"
        cv.create_rectangle(6, 13, 29, 33, fill=cor, outline="")
        cv.create_text(17, 23, text=self._sigla, fill="#FFFFFF", font=("Segoe UI", 11, "bold"))

    def atualizar_estado(
        self,
        nome: str,
        status_txt: str,
        ativo: bool,
        cor_status: str | None = None,
        cor_borda: str | None = None,
    ):
        self._ativo = ativo
        self.lbl_nome.configure(text=nome, fg=TEMA["texto"] if ativo else TEMA["texto_sec"])
        self.lbl_status.configure(
            text=status_txt,
            fg=cor_status or (TEMA["verde_fg"] if ativo else TEMA["ambar_fg"]),
        )
        self._borda_padrao = cor_borda or (TEMA["verde_borda"] if ativo else TEMA["borda"])
        self.configure(highlightbackground=self._borda_padrao)
        self._desenhar_icone(ativo)

    def set_enabled(self, enabled: bool, text: str | None = None):
        self._enabled = enabled
        if text is not None:
            self.lbl_nome.configure(text=text)
        self.lbl_nome.configure(fg=TEMA["texto"] if enabled else TEMA["disabled_fg"])
        cur = "hand2" if enabled else "arrow"
        for w in (self, self.inner, self.canvas, self.lbl_nome, self.lbl_sub, self.lbl_status):
            w.configure(cursor=cur)
        self._desenhar_icone(self._ativo)

    def _set_bg(self, cor: str):
        for w in (self, self.inner, self.canvas, self.lbl_nome, self.lbl_sub, self.lbl_status):
            w.configure(bg=cor)

    def _ponteiro_no_tile(self) -> bool:
        try:
            px, py = self.winfo_pointerxy()
            wx, wy = self.winfo_rootx(), self.winfo_rooty()
            return wx <= px < (wx + self.winfo_width()) and wy <= py < (wy + self.winfo_height())
        except Exception:
            return False

    def _hover_in(self, _e=None):
        if not self._enabled or self._hovered:
            return
        self._hovered = True
        self._set_bg(TEMA["card_alt"])
        self.configure(highlightbackground=TEMA["azul_claro"])
        if self._modo_anel:
            self._desenhar_icone(self._ativo, hover=True)

    def _hover_out(self, _e=None):
        if self._ponteiro_no_tile():
            return
        if not self._hovered:
            return
        self._hovered = False
        self._set_bg(TEMA["campo"])
        self.configure(highlightbackground=self._borda_padrao)
        if self._modo_anel:
            self._desenhar_icone(self._ativo, hover=False)

    def _clicar(self, _e=None):
        if self._enabled and self._on_click:
            self._on_click()


MESES_PT = (
    "",
    "Janeiro",
    "Fevereiro",
    "Março",
    "Abril",
    "Maio",
    "Junho",
    "Julho",
    "Agosto",
    "Setembro",
    "Outubro",
    "Novembro",
    "Dezembro",
)


class JanelaCalendarioData(tk.Toplevel):
    """Calendário escuro compacto para selecionar um dia específico no filtro por data."""

    def __init__(
        self,
        parent,
        data_atual: date | None,
        datas_pendentes: set[date],
        datas_vazios: set[date],
        callback_escolher,
        titulo: str = "Selecionar Dia — Filtro por Data",
    ):
        super().__init__(parent)
        self.title(titulo)
        self.geometry("330x348")
        self.configure(bg=TEMA["bg"])
        self.resizable(False, False)
        self.grab_set()

        self.data_atual = data_atual
        self.datas_pendentes = set(datas_pendentes or ())
        self.datas_vazios = set(datas_vazios or ())
        self.callback_escolher = callback_escolher

        if data_atual is not None:
            ref = data_atual
        elif self.datas_pendentes:
            ref = max(self.datas_pendentes)
        elif self.datas_vazios:
            ref = max(self.datas_vazios)
        else:
            ref = date.today()

        self.ano = ref.year
        self.mes = ref.month

        # Cabeçalho de navegação de mês
        hdr_wrap = tk.Frame(self, bg=TEMA["borda"])
        hdr_wrap.pack(fill="x")
        hdr = tk.Frame(hdr_wrap, bg=TEMA["header"], height=44, padx=10)
        hdr.pack(fill="x", pady=(0, 1))
        hdr.pack_propagate(False)

        BotaoModerno(
            hdr,
            text="◀",
            command=lambda: self._mudar_mes(-1),
            bg=TEMA["header_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto"],
            font=("Segoe UI", 9, "bold"),
            padx=9,
            pady=3,
        ).pack(side="left", pady=8)

        self.lbl_mes_ano = tk.Label(
            hdr,
            text="",
            bg=TEMA["header"],
            fg=TEMA["texto"],
            font=("Segoe UI", 10, "bold"),
            anchor="center",
        )
        self.lbl_mes_ano.pack(side="left", fill="x", expand=True)

        BotaoModerno(
            hdr,
            text="▶",
            command=lambda: self._mudar_mes(1),
            bg=TEMA["header_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto"],
            font=("Segoe UI", 9, "bold"),
            padx=9,
            pady=3,
        ).pack(side="right", pady=8)

        # Rodapé com legenda e ações
        rodape = tk.Frame(self, bg=TEMA["bg_status"], padx=10, pady=8)
        rodape.pack(side="bottom", fill="x")

        BotaoModerno(
            rodape,
            text="Todas as datas",
            command=self._limpar,
            bg=TEMA["cinza_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto"],
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
        ).pack(side="left")

        BotaoModerno(
            rodape,
            text="Fechar",
            command=self.destroy,
            bg=TEMA["cinza_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
        ).pack(side="right")

        # Legenda compacta
        leg = tk.Frame(self, bg=TEMA["bg"], padx=12, pady=4)
        leg.pack(side="bottom", fill="x")
        tk.Label(leg, text="■", bg=TEMA["bg"], fg=TEMA["verde_fg"], font=("Segoe UI", 8)).pack(side="left")
        tk.Label(leg, text="Com pendentes", bg=TEMA["bg"], fg=TEMA["texto_sec"], font=("Segoe UI", 7)).pack(side="left", padx=(2, 10))
        tk.Label(leg, text="■", bg=TEMA["bg"], fg=TEMA["azul_fg"], font=("Segoe UI", 8)).pack(side="left")
        tk.Label(leg, text="Na vazios", bg=TEMA["bg"], fg=TEMA["texto_sec"], font=("Segoe UI", 7)).pack(side="left", padx=(2, 10))
        tk.Label(leg, text="■", bg=TEMA["bg"], fg=TEMA["azul"], font=("Segoe UI", 8)).pack(side="left")
        tk.Label(leg, text="Selecionado", bg=TEMA["bg"], fg=TEMA["texto_sec"], font=("Segoe UI", 7)).pack(side="left", padx=(2, 0))

        # Grade do mês
        card_ext, self.grid_frame = criar_card(self, padx=8, pady=8)
        card_ext.pack(fill="both", expand=True, padx=10, pady=(8, 4))

        for c in range(7):
            self.grid_frame.columnconfigure(c, weight=1, uniform="cal_col")

        self._desenhar_mes()
        self.bind("<Escape>", lambda _e: self.destroy())

    def _mudar_mes(self, delta: int):
        novo_mes = self.mes + delta
        if novo_mes < 1:
            self.mes = 12
            self.ano -= 1
        elif novo_mes > 12:
            self.mes = 1
            self.ano += 1
        else:
            self.mes = novo_mes
        self._desenhar_mes()

    def _desenhar_mes(self):
        for w in self.grid_frame.winfo_children():
            w.destroy()

        self.lbl_mes_ano.configure(text=f"{MESES_PT[self.mes]} {self.ano}")

        dias_sem = ("Seg", "Ter", "Qua", "Qui", "Sex", "Sáb", "Dom")
        for c, nome in enumerate(dias_sem):
            tk.Label(
                self.grid_frame,
                text=nome,
                bg=TEMA["card"],
                fg=TEMA["texto_suave"],
                font=("Segoe UI", 7, "bold"),
                pady=2,
            ).grid(row=0, column=c, sticky="ew")

        semanas = calendar.Calendar(firstweekday=0).monthdayscalendar(self.ano, self.mes)
        for r_idx, semana in enumerate(semanas, start=1):
            self.grid_frame.rowconfigure(r_idx, weight=1)
            for c_idx, dia in enumerate(semana):
                if dia == 0:
                    tk.Label(self.grid_frame, text="", bg=TEMA["card"]).grid(
                        row=r_idx, column=c_idx, sticky="nsew", padx=2, pady=2
                    )
                    continue

                d_obj = date(self.ano, self.mes, dia)
                if self.data_atual == d_obj:
                    bg, hov, fg = TEMA["azul"], TEMA["azul_hover"], "#FFFFFF"
                    fnt = ("Segoe UI", 8, "bold")
                elif d_obj in self.datas_pendentes:
                    bg, hov, fg = TEMA["verde_bg"], TEMA["verde_borda"], TEMA["verde_fg"]
                    fnt = ("Segoe UI", 8, "bold")
                elif d_obj in self.datas_vazios:
                    bg, hov, fg = TEMA["azul_bg"], TEMA["sidebar_ativo"], TEMA["azul_fg"]
                    fnt = ("Segoe UI", 8, "bold")
                else:
                    bg, hov, fg = TEMA["campo"], TEMA["card_alt"], TEMA["texto_suave"]
                    fnt = ("Segoe UI", 8)

                BotaoModerno(
                    self.grid_frame,
                    text=str(dia),
                    command=lambda d=d_obj: self._escolher(d),
                    bg=bg,
                    hover_bg=hov,
                    fg=fg,
                    font=fnt,
                    padx=2,
                    pady=4,
                ).grid(row=r_idx, column=c_idx, sticky="nsew", padx=2, pady=2)

    def _escolher(self, d_obj: date):
        self.destroy()
        self.callback_escolher(d_obj)

    def _limpar(self):
        self.destroy()
        self.callback_escolher(None)


def abrir_janela_ajuda_vazios(parent):
    """Modal de ajuda no mesmo padrão visual da janela de critérios do módulo Extração de CP."""
    pop = tk.Toplevel(parent)
    pop.title("Ajuda & Regras — Preenchimento de Vazios")
    pop.geometry("610x540")
    pop.configure(bg=TEMA["bg"])
    pop.resizable(False, False)
    pop.grab_set()

    wrap_top = tk.Frame(pop, bg=TEMA["borda"])
    wrap_top.pack(side="top", fill="x")
    hdr = tk.Frame(wrap_top, bg=TEMA["header"], height=52, padx=16)
    hdr.pack(fill="x", pady=(0, 1))
    hdr.pack_propagate(False)
    tk.Label(
        hdr,
        text="Regras de Preenchimento e Conferência de CPs",
        bg=TEMA["header"],
        fg=TEMA["texto"],
        font=("Segoe UI", 11, "bold"),
        anchor="w",
    ).pack(anchor="w", pady=(7, 0))
    tk.Label(
        hdr,
        text="Lançamento seguro via XML na aba DADOS preservando 100% da formatação original",
        bg=TEMA["header"],
        fg=TEMA["texto_sec"],
        font=("Segoe UI", 8),
        anchor="w",
    ).pack(anchor="w")

    rodape = tk.Frame(pop, bg=TEMA["bg_status"], pady=10, padx=16)
    rodape.pack(side="bottom", fill="x")
    BotaoModerno(
        rodape,
        text="Entendi",
        command=pop.destroy,
        bg=TEMA["azul"],
        hover_bg=TEMA["azul_hover"],
        fg="#FFFFFF",
        padx=22,
        pady=6,
    ).pack(side="right")

    card_ext, card = criar_card(pop, padx=16, pady=12)
    card_ext.pack(fill="both", expand=True, padx=16, pady=12)

    itens = (
        (
            "Planilha Corpo de Prova Memorizada",
            "Fica salva automaticamente após a primeira seleção. Clique esquerdo no bloco para trocar ou clique direito para desvincular.",
        ),
        (
            "Envio em Lote (☑)",
            "Marque ☑ na primeira coluna da tabela 'Lotes Pendentes' (ou pressione Espaço) e clique em '+ PREENCHER PLANILHA' para gravar todos os lotes marcados de uma vez.",
        ),
        (
            "Tabela Lateral: Todos os CPs da Planilha de Vazios",
            "Lista todos os CPs lidos da planilha de ensaios com Data, Pista, Faixa, Estaca, Espessura, Vazios (%) e Status (Pendente, Lançado ou Fora DADOS). Ao selecionar um lote à esquerda, os CPs daquele lote ficam destacados à direita.",
        ),
        (
            "Juntar / Separar / Dividir Lotes",
            "Segure Ctrl ou Shift para selecionar lotes pequenos e juntá-los sob o mesmo Nº RG. Lotes acima de 21 CPs são divididos automaticamente.",
        ),
        (
            "Filtros de Data Independentes",
            "Cada tabela possui seu próprio filtro de data (lista, digitação DD/MM/AAAA + Enter, setas ◀ ▶ e botão 📅 Calendário). Assim você pode filtrar um dia específico em 'Lotes Pendentes' e consultar outro dia (ou todas as datas) em 'CPs da Planilha de Vazios'.",
        ),
        (
            "Navegação Rápida por Teclado",
            "Pressione Enter para avançar pelos campos na lateral esquerda. No último campo (Equipe), Enter salva na tabela, marca ☑ automaticamente e foca o botão principal.",
        ),
    )

    for titulo, desc in itens:
        bloco = tk.Frame(
            card,
            bg=TEMA["campo"],
            highlightbackground=TEMA["borda"],
            highlightthickness=1,
            padx=10,
            pady=7,
        )
        bloco.pack(fill="x", pady=(0, 7))
        tk.Label(
            bloco,
            text=titulo,
            bg=TEMA["campo"],
            fg=TEMA["azul_fg"],
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        ).pack(fill="x")
        tk.Label(
            bloco,
            text=desc,
            bg=TEMA["campo"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8),
            wraplength=530,
            justify="left",
            anchor="w",
        ).pack(fill="x", pady=(2, 0))


# ==============================================================================
# INTERFACE PRINCIPAL: PREENCHIMENTO DE VAZIOS — ESTÉTICA EXTRAÇÃO DE CP
# (LATERAL ESQ. DE CONFIGURAÇÕES + DUAS TABELAS LADO A LADO)
# ==============================================================================

class AppPreenchimentoCP:
    def __init__(self, root, voltar_menu_callback=None):
        self.root = root
        self.voltar_menu_callback = voltar_menu_callback
        self.root.title("Preenchimento de Vazios — Central de Ferramentas")

        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        larg = min(1360, max(1120, sw - 50))
        alt = min(740, max(610, sh - 70))
        self.root.geometry(f"{larg}x{alt}")
        self.root.minsize(1040, 580)
        self.root.configure(bg=TEMA["bg"])

        prefs = carregar_preferencias()

        self.var_planilha = tk.StringVar()
        self.var_vazios = tk.StringVar()
        self.var_saida = tk.StringVar()
        self.var_modo_salvamento = tk.StringVar(value=prefs["modo_salvamento"])
        self.ultima_pasta_vazios = prefs.get("ultima_pasta_vazios", "")
        self.var_status_rodape = tk.StringVar(
            value="Selecione a planilha de ensaios (VAZIOS CP, Extração, CSV...) para carregar."
        )
        self.var_status_planilha = tk.StringVar(value="⚠ Planilha CP pendente")
        self.var_resumo_arquivos = tk.StringVar(
            value="Selecione a planilha CORPO DE PROVA e a planilha de ensaios / vazios."
        )

        # Indicadores na lateral esquerda
        self.var_kpi_lotes_marc = tk.StringVar(value="0  (0 ☑)")
        self.var_kpi_cps_resumo = tk.StringVar(value="0 pend. • 0 lanç.")
        self.var_kpi_rg = tk.StringVar(value="—")
        self.var_kpi_total_vazios = tk.StringVar(value="0 CPs")

        # Memória dos últimos valores preenchidos
        self.ultimas_configs = {
            "est_inicial": prefs["est_inicial"],
            "est_final": prefs["est_final"],
            "rg": prefs["rg"],
            "turno": prefs["turno"],
            "equipe": prefs["equipe"],
            "toneladas": prefs["toneladas"],
        }

        # Campos do lote selecionado
        self.var_lote_titulo = tk.StringVar(value="Nenhum lote selecionado")
        self.var_lote_detalhe = tk.StringVar(value="")
        self.var_est_ini = tk.StringVar(value=self.ultimas_configs["est_inicial"])
        self.var_est_fim = tk.StringVar(value=self.ultimas_configs["est_final"])
        self.var_rg = tk.StringVar(value=self.ultimas_configs["rg"])
        self.var_turno = tk.StringVar(value=self.ultimas_configs["turno"])
        self.var_equipe = tk.StringVar(value=self.ultimas_configs["equipe"])
        self.var_toneladas = tk.StringVar(value=self.ultimas_configs["toneladas"])
        self.var_replicar_dia = tk.BooleanVar(value=prefs["replicar_dia"])
        self.var_backup_auto = tk.BooleanVar(value=prefs["backup_auto"])

        # Filtros por Data independentes (um para Lotes Pendentes e outro para CPs da Vazios)
        self.data_filtro_lotes: date | None = None
        self.datas_disponiveis_lotes: list[date] = []
        self.var_filtro_data_lotes = tk.StringVar(value="Todas as datas")
        self.var_info_data_lotes = tk.StringVar(value="")

        self.data_filtro_cps: date | None = None
        self.datas_disponiveis_cps: list[date] = []
        self.var_filtro_data_cps = tk.StringVar(value="Todas as datas")

        # Filtros da tabela lateral de CPs da planilha de vazios
        self.var_filtro_cp_status = tk.StringVar(value="Todos")
        self.var_busca_cp = tk.StringVar(value="")
        self.var_contagem_cps_vazios = tk.StringVar(value="0 CP(s)")
        self.var_rodape_cps_vazios = tk.StringVar(value="Nenhum CP carregado da planilha de vazios")

        self.lotes = []
        self.todos_cps_vazios = []
        self._cps_destaque_lote = set()
        self.ultimo_rg = 0
        self.backup_criado_para = set()
        self.copia_ja_criada = False
        self.campos_manuais = []
        self.caixas_foco = {}
        self.log_visivel = False
        self._carregando_form = False
        self._form_sujo = False
        self._proporcao_sash = 0.60
        self._ultima_larg_paned = 0
        self._sash_after_id = None
        self._cols_lotes_after_id = None
        self._cols_cps_after_id = None

        self._configurar_estilo_ttk()
        self._montar_layout()
        self._registrar_rastreio_form()
        self._restaurar_planilha_memorizada(prefs)
        self._atualizar_estado_modo_salvamento()
        self._configurar_navegacao_e_selecao()
        self._atualizar_resumo_marcados()

    def _ui_ativa(self) -> bool:
        try:
            return bool(self.tree.winfo_exists())
        except Exception:
            return False

    def _registrar_rastreio_form(self):
        for var in (
            self.var_est_ini,
            self.var_est_fim,
            self.var_rg,
            self.var_turno,
            self.var_equipe,
            self.var_toneladas,
        ):
            var.trace_add("write", self._marcar_form_sujo)

        self.var_busca_cp.trace_add("write", lambda *_: self._redesenhar_tabela_cps_vazios())

    def _marcar_form_sujo(self, *_args):
        if not self._carregando_form:
            self._form_sujo = True

    def _configurar_estilo_ttk(self):
        style = ttk.Style(self.root)
        with suppress(Exception):
            style.theme_use("clam")

        with suppress(Exception):
            self.root.option_add("*TCombobox*Listbox.background", TEMA["card"])
            self.root.option_add("*TCombobox*Listbox.foreground", TEMA["texto"])
            self.root.option_add("*TCombobox*Listbox.selectBackground", TEMA["azul"])
            self.root.option_add("*TCombobox*Listbox.selectForeground", "#FFFFFF")
            self.root.option_add("*TCombobox*Listbox.font", ("Segoe UI", 9))

        style.configure(
            "PV.Treeview",
            background=TEMA["campo"],
            fieldbackground=TEMA["campo"],
            foreground=TEMA["texto"],
            rowheight=27,
            font=("Segoe UI", 9),
            borderwidth=0,
            relief="flat",
        )
        style.configure(
            "PV.Treeview.Heading",
            background=TEMA["card_alt"],
            foreground=TEMA["texto_sec"],
            font=("Segoe UI", 8, "bold"),
            relief="flat",
            borderwidth=0,
            padding=(5, 6),
        )
        style.map(
            "PV.Treeview.Heading",
            background=[("active", TEMA["sidebar_ativo"])],
            foreground=[("active", TEMA["texto"])],
        )
        style.map(
            "PV.Treeview",
            background=[("selected", TEMA["selecao"])],
            foreground=[("selected", "#FFFFFF")],
        )

        # Estilo compacto dedicado para a tabela de CPs da Planilha de Vazios
        style.configure(
            "PVCp.Treeview",
            background=TEMA["campo"],
            fieldbackground=TEMA["campo"],
            foreground=TEMA["texto"],
            rowheight=24,
            font=("Segoe UI", 8),
            borderwidth=0,
            relief="flat",
        )
        style.configure(
            "PVCp.Treeview.Heading",
            background=TEMA["card_alt"],
            foreground=TEMA["texto_sec"],
            font=("Segoe UI", 8, "bold"),
            relief="flat",
            borderwidth=0,
            padding=(4, 5),
        )
        style.map(
            "PVCp.Treeview.Heading",
            background=[("active", TEMA["sidebar_ativo"])],
            foreground=[("active", TEMA["texto"])],
        )
        style.map(
            "PVCp.Treeview",
            background=[("selected", TEMA["selecao"])],
            foreground=[("selected", "#FFFFFF")],
        )

        style.configure(
            "PV.TCombobox",
            fieldbackground=TEMA["campo"],
            background=TEMA["card_alt"],
            foreground=TEMA["texto"],
            arrowcolor=TEMA["texto_sec"],
            bordercolor=TEMA["borda"],
            lightcolor=TEMA["borda"],
            darkcolor=TEMA["borda"],
            padding=(5, 4),
            font=("Segoe UI", 9),
        )
        style.map(
            "PV.TCombobox",
            fieldbackground=[("readonly", TEMA["campo"]), ("focus", TEMA["campo"])],
            foreground=[("readonly", TEMA["texto"]), ("focus", TEMA["texto"])],
            selectbackground=[("readonly", TEMA["campo"])],
            selectforeground=[("readonly", TEMA["texto"])],
            bordercolor=[("focus", TEMA["azul_claro"])],
        )

        style.configure(
            "PV.Vertical.TScrollbar",
            background=TEMA["cinza_btn"],
            troughcolor=TEMA["campo"],
            arrowcolor=TEMA["texto_sec"],
            bordercolor=TEMA["campo"],
            relief="flat",
        )
        style.map("PV.Vertical.TScrollbar", background=[("active", TEMA["borda_forte"])])

        style.configure(
            "PV.Horizontal.TScrollbar",
            background=TEMA["cinza_btn"],
            troughcolor=TEMA["campo"],
            arrowcolor=TEMA["texto_sec"],
            bordercolor=TEMA["campo"],
            relief="flat",
        )
        style.map("PV.Horizontal.TScrollbar", background=[("active", TEMA["borda_forte"])])

        style.configure(
            "PV.Horizontal.TProgressbar",
            background=TEMA["azul_claro"],
            troughcolor=TEMA["bg_status"],
            bordercolor=TEMA["bg_status"],
            lightcolor=TEMA["azul_claro"],
            darkcolor=TEMA["azul"],
            thickness=3,
        )

    # ----------------------------------------------------------------------
    # Construção do Layout (Idêntico ao Extração de CP 3.3 + Tabela CPs ao Lado)
    # ----------------------------------------------------------------------

    def _criar_campo_lateral(self, parent, rotulo: str, widget_fn, extra_right_fn=None):
        """Campo compacto escuro com borda destacada no foco (sem deslocar o layout)."""
        box = tk.Frame(parent, bg=TEMA["campo"])
        tk.Label(
            box,
            text=rotulo,
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7, "bold"),
            anchor="w",
        ).pack(fill="x", pady=(0, 2))

        borda = tk.Frame(
            box,
            bg=TEMA["bg"],
            highlightthickness=1,
            highlightbackground=TEMA["borda"],
            padx=6,
            pady=3,
        )
        borda.pack(fill="x")

        widget = widget_fn(borda)
        widget.pack(side="left", fill="x", expand=True)

        if extra_right_fn:
            extra_right_fn(borda)

        self.caixas_foco[widget] = borda
        return box, widget

    def _montar_layout(self):
        # 1. Barra de status inferior (ancorada primeiro na base)
        self._construir_barra_status(self.root)

        # 2. Barra de ações no rodapé (acima da barra de status)
        self._construir_barra_acoes_rodape(self.root)

        # 3. Cabeçalho superior enxuto (padrão Extração de CP 3.3)
        self._construir_topbar(self.root)

        # 4. Conteúdo principal em 2 colunas:
        #    - Lateral Esquerda: DADOS E CONFIGURAÇÕES (fixa e organizada)
        #    - Área Direita: ARQUIVOS DO PROCESSO + DUAS TABELAS LADO A LADO
        conteudo = tk.Frame(self.root, bg=TEMA["bg"], padx=12, pady=6)
        conteudo.pack(side="top", fill="both", expand=True)
        conteudo.columnconfigure(0, weight=0, minsize=278)
        conteudo.columnconfigure(1, weight=1)
        conteudo.rowconfigure(0, weight=1)

        # 4A. Lateral Esquerda — Dados do Lançamento + Modo + Indicadores
        self._construir_painel_lateral_esquerdo(conteudo)

        # 4B. Área Direita — Arquivos (topo) + Duas Tabelas lado a lado (base)
        self.area_dir = tk.Frame(conteudo, bg=TEMA["bg"])
        self.area_dir.grid(row=0, column=1, sticky="nsew", padx=(10, 0))

        self._construir_painel_arquivos(self.area_dir)
        self._construir_painel_tabelas_lado_a_lado(self.area_dir)
        self._construir_console_log(self.area_dir)

    def _construir_topbar(self, parent):
        wrapper = tk.Frame(parent, bg=TEMA["borda"])
        wrapper.pack(side="top", fill="x")

        bar = tk.Frame(wrapper, bg=TEMA["header"], height=48, padx=14)
        bar.pack(fill="x", pady=(0, 1))
        bar.pack_propagate(False)

        if self.voltar_menu_callback:
            BotaoModerno(
                bar,
                text="← Menu Principal",
                command=self.voltar_menu_callback,
                bg=TEMA["header_btn"],
                hover_bg=TEMA["cinza_hover"],
                fg=TEMA["texto"],
                padx=11,
                pady=5,
                font=("Segoe UI", 8, "bold"),
                borda=TEMA["borda_forte"],
            ).pack(side="left", padx=(0, 12), pady=11)

        esq = tk.Frame(bar, bg=TEMA["header"])
        esq.pack(side="left", pady=6)
        tk.Label(
            esq,
            text="Preenchimento de Vazios — Central de Ferramentas",
            bg=TEMA["header"],
            fg=TEMA["texto"],
            font=("Segoe UI", 11, "bold"),
            anchor="w",
        ).pack(anchor="w")
        tk.Label(
            esq,
            text="Lançamento XML na aba DADOS • Leitor universal (VAZIOS CP, Extração Consolidada, CSV) e conferência de CPs",
            bg=TEMA["header"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8),
            anchor="w",
        ).pack(anchor="w")

        dir_box = tk.Frame(bar, bg=TEMA["header"])
        dir_box.pack(side="right", pady=11)

        BotaoModerno(
            dir_box,
            text="↑ Planilha CP",
            command=self._escolher_planilha,
            bg=TEMA["header_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto"],
            padx=10,
            pady=5,
            font=("Segoe UI", 8, "bold"),
            borda=TEMA["borda_forte"],
        ).pack(side="left", padx=(0, 6))

        BotaoModerno(
            dir_box,
            text="↑ Ensaios / Vazios",
            command=self._escolher_vazios,
            bg=TEMA["header_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto"],
            padx=10,
            pady=5,
            font=("Segoe UI", 8, "bold"),
            borda=TEMA["borda_forte"],
        ).pack(side="left", padx=(0, 6))

        BotaoModerno(
            dir_box,
            text="? Ajuda",
            command=lambda: abrir_janela_ajuda_vazios(self.root),
            bg=TEMA["header_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto"],
            padx=10,
            pady=5,
            font=("Segoe UI", 8, "bold"),
            borda=TEMA["borda_forte"],
        ).pack(side="left")

    def _construir_painel_lateral_esquerdo(self, parent):
        """Lateral esquerda organizada (idêntica ao Extração de CP 3.3)."""
        box = tk.Frame(parent, bg=TEMA["bg"], width=278)
        box.grid(row=0, column=0, sticky="nsew")
        box.grid_propagate(False)

        hdr = tk.Frame(box, bg=TEMA["bg"])
        hdr.pack(fill="x", pady=(0, 5))
        tk.Label(
            hdr,
            text="DADOS E CONFIGURAÇÕES",
            bg=TEMA["bg"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")
        tk.Label(
            hdr,
            text="Enter avança e marca ☑",
            bg=TEMA["bg"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7),
        ).pack(side="right")

        card_ext, card = criar_card(box, padx=10, pady=9, bg=TEMA["sidebar"], borda=TEMA["borda"])
        card_ext.pack(fill="both", expand=True)

        # --- Bloco 1: Dados do Lançamento ---
        b_form = tk.Frame(
            card,
            bg=TEMA["campo"],
            highlightbackground=TEMA["borda"],
            highlightthickness=1,
            padx=9,
            pady=8,
        )
        b_form.pack(fill="x", pady=(0, 7))

        tk.Label(
            b_form,
            text="DADOS DO LANÇAMENTO",
            bg=TEMA["campo"],
            fg=TEMA["azul_fg"],
            font=("Segoe UI", 7, "bold"),
            anchor="w",
        ).pack(fill="x", pady=(0, 5))

        fg = tk.Frame(b_form, bg=TEMA["campo"])
        fg.pack(fill="x")
        fg.columnconfigure(0, weight=1, uniform="lf")
        fg.columnconfigure(1, weight=1, uniform="lf")

        # Linha 0: Estaca Inicial | Estaca Final
        c_ei, self.ent_est_ini = self._criar_campo_lateral(
            fg,
            "ESTACA INICIAL",
            lambda p: tk.Entry(
                p,
                textvariable=self.var_est_ini,
                relief="flat",
                bd=0,
                width=1,
                bg=TEMA["bg"],
                fg=TEMA["texto"],
                insertbackground=TEMA["azul_claro"],
                selectbackground=TEMA["azul"],
                selectforeground="#FFFFFF",
                font=("Segoe UI", 9),
            ),
        )
        c_ei.grid(row=0, column=0, sticky="ew", padx=(0, 5), pady=(0, 6))

        c_ef, self.ent_est_fim = self._criar_campo_lateral(
            fg,
            "ESTACA FINAL",
            lambda p: tk.Entry(
                p,
                textvariable=self.var_est_fim,
                relief="flat",
                bd=0,
                width=1,
                bg=TEMA["bg"],
                fg=TEMA["texto"],
                insertbackground=TEMA["azul_claro"],
                selectbackground=TEMA["azul"],
                selectforeground="#FFFFFF",
                font=("Segoe UI", 9),
            ),
        )
        c_ef.grid(row=0, column=1, sticky="ew", padx=(5, 0), pady=(0, 6))

        # Linha 1: Nº RG (+1) | Toneladas (CBUQ)
        def _add_btn_rg(parent_box):
            self.btn_prox_rg = BotaoModerno(
                parent_box,
                text="+1",
                command=self._sugerir_proximo_rg,
                bg=TEMA["cinza_btn"],
                hover_bg=TEMA["cinza_hover"],
                fg=TEMA["azul_fg"],
                font=("Segoe UI", 7, "bold"),
                padx=5,
                pady=1,
            )
            self.btn_prox_rg.pack(side="right", padx=(4, 0))

        c_rg, self.ent_rg = self._criar_campo_lateral(
            fg,
            "Nº RG",
            lambda p: tk.Entry(
                p,
                textvariable=self.var_rg,
                relief="flat",
                bd=0,
                width=1,
                bg=TEMA["bg"],
                fg=TEMA["texto"],
                insertbackground=TEMA["azul_claro"],
                selectbackground=TEMA["azul"],
                selectforeground="#FFFFFF",
                font=("Segoe UI", 9),
            ),
            extra_right_fn=_add_btn_rg,
        )
        c_rg.grid(row=1, column=0, sticky="ew", padx=(0, 5), pady=(0, 6))

        c_ton, self.ent_toneladas = self._criar_campo_lateral(
            fg,
            "TONELADAS (COL. AW)",
            lambda p: tk.Entry(
                p,
                textvariable=self.var_toneladas,
                relief="flat",
                bd=0,
                width=1,
                bg=TEMA["bg"],
                fg=TEMA["texto"],
                insertbackground=TEMA["azul_claro"],
                selectbackground=TEMA["azul"],
                selectforeground="#FFFFFF",
                font=("Segoe UI", 9),
            ),
        )
        c_ton.grid(row=1, column=1, sticky="ew", padx=(5, 0), pady=(0, 6))

        # Linha 2: Turno | Equipe
        c_tur, self.cmb_turno = self._criar_campo_lateral(
            fg,
            "TURNO",
            lambda p: ttk.Combobox(
                p,
                textvariable=self.var_turno,
                values=TURNOS_PADRAO,
                style="PV.TCombobox",
                width=1,
                font=("Segoe UI", 9),
            ),
        )
        c_tur.grid(row=2, column=0, sticky="ew", padx=(0, 5))

        c_eq, self.cmb_equipe = self._criar_campo_lateral(
            fg,
            "EQUIPE",
            lambda p: ttk.Combobox(
                p,
                textvariable=self.var_equipe,
                values=EQUIPES_PADRAO,
                style="PV.TCombobox",
                width=1,
                font=("Segoe UI", 9),
            ),
        )
        c_eq.grid(row=2, column=1, sticky="ew", padx=(5, 0))

        tk.Checkbutton(
            b_form,
            text="Replicar Est. Ini/Fim em Seg. DIA (AC/AD)",
            variable=self.var_replicar_dia,
            bg=TEMA["campo"],
            activebackground=TEMA["campo"],
            fg=TEMA["texto_sec"],
            activeforeground=TEMA["texto"],
            selectcolor=TEMA["bg"],
            font=("Segoe UI", 7),
            cursor="hand2",
            anchor="w",
            command=self._persistir_preferencias,
        ).pack(fill="x", pady=(7, 0))

        # --- Bloco 2: Modo de Salvamento ---
        b_modo = tk.Frame(
            card,
            bg=TEMA["campo"],
            highlightbackground=TEMA["borda"],
            highlightthickness=1,
            padx=9,
            pady=7,
        )
        b_modo.pack(fill="x", pady=(0, 7))

        tk.Label(
            b_modo,
            text="MODO DE SALVAMENTO",
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7, "bold"),
            anchor="w",
        ).pack(fill="x", pady=(0, 4))

        seg = tk.Frame(
            b_modo,
            bg=TEMA["bg"],
            highlightthickness=1,
            highlightbackground=TEMA["borda"],
            padx=2,
            pady=2,
        )
        seg.pack(fill="x")
        seg.columnconfigure(0, weight=1, uniform="ms")
        seg.columnconfigure(1, weight=1, uniform="ms")

        self.btn_modo_salvar = tk.Button(
            seg,
            text="Salvar direto",
            relief="flat",
            bd=0,
            cursor="hand2",
            font=("Segoe UI", 8, "bold"),
            pady=4,
            command=lambda: self._selecionar_modo_salvamento("salvar"),
        )
        self.btn_modo_salvar.grid(row=0, column=0, sticky="ew", padx=(0, 1))

        self.btn_modo_copia = tk.Button(
            seg,
            text="Criar cópia",
            relief="flat",
            bd=0,
            cursor="hand2",
            font=("Segoe UI", 8, "bold"),
            pady=4,
            command=lambda: self._selecionar_modo_salvamento("copia"),
        )
        self.btn_modo_copia.grid(row=0, column=1, sticky="ew", padx=(1, 0))

        self.slot_modo = tk.Frame(b_modo, bg=TEMA["campo"], height=26)
        self.slot_modo.pack(fill="x", pady=(6, 0))
        self.slot_modo.pack_propagate(False)

        self.chk_backup = tk.Checkbutton(
            self.slot_modo,
            text="Criar backup antes de sobrescrever",
            variable=self.var_backup_auto,
            bg=TEMA["campo"],
            activebackground=TEMA["campo"],
            fg=TEMA["texto_sec"],
            activeforeground=TEMA["texto"],
            selectcolor=TEMA["bg"],
            font=("Segoe UI", 8),
            cursor="hand2",
            anchor="w",
            command=self._persistir_preferencias,
        )

        self.btn_alterar_copia = BotaoModerno(
            self.slot_modo,
            text="Alterar arquivo de cópia...",
            command=self._escolher_saida,
            bg=TEMA["cinza_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto"],
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=3,
        )

        # --- Bloco 3: Indicadores (KPIs em 2 linhas compactas) ---
        kpi1 = tk.Frame(card, bg=TEMA["sidebar"])
        kpi1.pack(fill="x", pady=(0, 6))
        kpi1.columnconfigure(0, weight=1, uniform="k1")
        kpi1.columnconfigure(1, weight=1, uniform="k1")

        k_lotes = tk.Frame(kpi1, bg=TEMA["campo"], highlightbackground=TEMA["borda"], highlightthickness=1, padx=8, pady=6)
        k_lotes.grid(row=0, column=0, sticky="nsew", padx=(0, 3))
        tk.Label(k_lotes, text="LOTES / MARC.", bg=TEMA["campo"], fg=TEMA["texto_suave"], font=("Segoe UI", 7, "bold"), anchor="w").pack(fill="x")
        tk.Label(k_lotes, textvariable=self.var_kpi_lotes_marc, bg=TEMA["campo"], fg=TEMA["verde_fg"], font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x", pady=(2, 0))

        k_cps = tk.Frame(kpi1, bg=TEMA["campo"], highlightbackground=TEMA["borda"], highlightthickness=1, padx=8, pady=6)
        k_cps.grid(row=0, column=1, sticky="nsew", padx=(3, 0))
        tk.Label(k_cps, text="CPs DADOS", bg=TEMA["campo"], fg=TEMA["texto_suave"], font=("Segoe UI", 7, "bold"), anchor="w").pack(fill="x")
        tk.Label(k_cps, textvariable=self.var_kpi_cps_resumo, bg=TEMA["campo"], fg=TEMA["azul_fg"], font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x", pady=(3, 0))

        kpi2 = tk.Frame(card, bg=TEMA["sidebar"])
        kpi2.pack(fill="x")
        kpi2.columnconfigure(0, weight=1, uniform="k2")
        kpi2.columnconfigure(1, weight=1, uniform="k2")

        k_rg = tk.Frame(kpi2, bg=TEMA["campo"], highlightbackground=TEMA["borda"], highlightthickness=1, padx=8, pady=6)
        k_rg.grid(row=0, column=0, sticky="nsew", padx=(0, 3))
        tk.Label(k_rg, text="ÚLTIMO RG", bg=TEMA["campo"], fg=TEMA["texto_suave"], font=("Segoe UI", 7, "bold"), anchor="w").pack(fill="x")
        tk.Label(k_rg, textvariable=self.var_kpi_rg, bg=TEMA["campo"], fg=TEMA["texto"], font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x", pady=(2, 0))

        k_vaz = tk.Frame(kpi2, bg=TEMA["campo"], highlightbackground=TEMA["borda"], highlightthickness=1, padx=8, pady=6)
        k_vaz.grid(row=0, column=1, sticky="nsew", padx=(3, 0))
        tk.Label(k_vaz, text="PLAN. VAZIOS", bg=TEMA["campo"], fg=TEMA["texto_suave"], font=("Segoe UI", 7, "bold"), anchor="w").pack(fill="x")
        tk.Label(k_vaz, textvariable=self.var_kpi_total_vazios, bg=TEMA["campo"], fg=TEMA["ciano_fg"], font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x", pady=(2, 0))

    def _construir_painel_arquivos(self, parent):
        box = tk.Frame(parent, bg=TEMA["bg"])
        box.pack(side="top", fill="x", pady=(0, 6))

        hdr = tk.Frame(box, bg=TEMA["bg"])
        hdr.pack(fill="x", pady=(0, 3))
        tk.Label(
            hdr,
            text="ARQUIVOS DO PROCESSO",
            bg=TEMA["bg"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")
        tk.Label(
            hdr,
            text="Clique nos blocos para selecionar • Botão direito em Corpo de Prova para esquecer",
            bg=TEMA["bg"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7),
        ).pack(side="right")

        card_ext, card = criar_card(box, padx=10, pady=6)
        card_ext.pack(fill="x")

        tiles_frame = tk.Frame(card, bg=TEMA["card"])
        tiles_frame.pack(fill="x", pady=(0, 5))

        self.tile_planilha = TileArquivoCP(
            tiles_frame,
            subtitulo="Corpo de Prova",
            cor_selo=TEMA["primaria"],
            sigla="X",
            on_click=self._escolher_planilha,
            on_right_click=self._esquecer_planilha_cp,
            tooltip_fn=lambda: (
                f"Planilha Corpo de Prova (memorizada):\n{self.var_planilha.get()}\n\n"
                f"Clique esquerdo: trocar planilha\nClique direito: esquecer planilha salva"
                if self.var_planilha.get()
                else "Clique para selecionar a planilha CORPO DE PROVA (.xlsx).\n"
                "Ela ficará memorizada para os próximos usos."
            ),
        )
        self.tile_planilha.pack(side="left", padx=(0, 8))

        self.tile_vazios = TileArquivoCP(
            tiles_frame,
            subtitulo="Ensaios / Vazios",
            cor_selo=TEMA["ciano"],
            sigla="X",
            on_click=self._escolher_vazios,
            tooltip_fn=lambda: (
                f"Planilha de Ensaios / CPs:\n{self.var_vazios.get()}\n\nClique para trocar"
                if self.var_vazios.get()
                else "Clique para selecionar a planilha de ensaios (VAZIOS CP, Extração Consolidada, CSV...)"
            ),
        )
        self.tile_vazios.pack(side="left", padx=(0, 8))

        self.tile_destino = TileArquivoCP(
            tiles_frame,
            subtitulo="Saída / Modo",
            cor_selo=TEMA["azul"],
            sigla="S",
            on_click=self._alternar_ou_editar_destino,
            tooltip_fn=lambda: (
                f"Modo atual: {'Criar cópia' if self.var_modo_salvamento.get() == 'copia' else 'Salvar direto na própria planilha'}\n"
                f"Destino: {self.var_saida.get() or '—'}\n\nClique para alterar o destino ou alternar o modo"
            ),
        )
        self.tile_destino.pack(side="left", padx=(0, 8))

        self.btn_carregar = TileArquivoCP(
            tiles_frame,
            subtitulo="Carregar Lotes",
            modo_anel=True,
            on_click=self._carregar_lotes,
            tooltip_fn=lambda: "Recarrega a aba DADOS e atualiza os lotes pendentes e a lista completa de CPs.",
        )
        self.btn_carregar.pack(side="left")

        resumo_bar = tk.Frame(
            card,
            bg=TEMA["campo"],
            highlightbackground=TEMA["borda"],
            highlightthickness=1,
            padx=10,
            pady=4,
        )
        resumo_bar.pack(fill="x")
        self.lbl_resumo_arq = tk.Label(
            resumo_bar,
            textvariable=self.var_resumo_arquivos,
            bg=TEMA["campo"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.lbl_resumo_arq.pack(fill="x")

    def _criar_faixa_filtro_data(self, parent, destino: str, compacto: bool = False):
        """Cria uma barra compacta de filtro por data dedicada a uma tabela ('lotes' ou 'cps')."""
        var_texto = self.var_filtro_data_lotes if destino == "lotes" else self.var_filtro_data_cps

        faixa = tk.Frame(
            parent,
            bg=TEMA["campo"],
            highlightbackground=TEMA["borda"],
            highlightthickness=1,
            padx=6,
            pady=3,
        )
        faixa.pack(fill="x", pady=(0, 6))

        tk.Label(
            faixa,
            text="📅" if compacto else "📅 Data:",
            bg=TEMA["campo"],
            fg=TEMA["azul_fg"] if destino == "lotes" else TEMA["ciano_fg"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left", padx=(0, 4))

        btn_ant = BotaoModerno(
            faixa,
            text="◀",
            command=lambda d=destino: self._navegar_data_filtro(d, -1),
            bg=TEMA["cinza_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto"],
            font=("Segoe UI", 7, "bold"),
            padx=5 if compacto else 6,
            pady=2,
        )
        btn_ant.pack(side="left", padx=(0, 3))
        btn_ant.set_enabled(False)

        cmb = ttk.Combobox(
            faixa,
            textvariable=var_texto,
            values=("Todas as datas",),
            width=11 if compacto else 13,
            style="PV.TCombobox",
            font=("Segoe UI", 8, "bold"),
        )
        cmb.pack(side="left", padx=(0, 3))
        cmb.bind("<<ComboboxSelected>>", lambda _e, d=destino: self._ao_escolher_data_combobox(d))
        cmb.bind("<Return>", lambda _e, d=destino: self._ao_digitar_data_filtro(d))
        cmb.bind("<KP_Enter>", lambda _e, d=destino: self._ao_digitar_data_filtro(d))

        btn_prox = BotaoModerno(
            faixa,
            text="▶",
            command=lambda d=destino: self._navegar_data_filtro(d, 1),
            bg=TEMA["cinza_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto"],
            font=("Segoe UI", 7, "bold"),
            padx=5 if compacto else 6,
            pady=2,
        )
        btn_prox.pack(side="left", padx=(0, 4))
        btn_prox.set_enabled(False)

        btn_cal = BotaoModerno(
            faixa,
            text="📅" if compacto else "📅 Cal.",
            command=lambda d=destino: self._abrir_calendario_data(d),
            bg=TEMA["azul_bg"] if destino == "lotes" else TEMA["ciano_bg"],
            hover_bg=TEMA["sidebar_ativo"],
            fg=TEMA["azul_fg"] if destino == "lotes" else TEMA["ciano_fg"],
            font=("Segoe UI", 7, "bold"),
            padx=6 if compacto else 8,
            pady=2,
        )
        btn_cal.pack(side="left", padx=(0, 4))
        Tooltip(btn_cal, lambda: "Abrir calendário para escolher um dia específico")

        btn_todas = BotaoModerno(
            faixa,
            text="Todas",
            command=lambda d=destino: self._aplicar_data_filtro(d, None),
            bg=TEMA["cinza_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto"],
            font=("Segoe UI", 7, "bold"),
            padx=6 if compacto else 8,
            pady=2,
        )
        btn_todas.pack(side="left")
        btn_todas.set_enabled(False)

        lbl_info = None
        if not compacto:
            lbl_info = tk.Label(
                faixa,
                textvariable=self.var_info_data_lotes,
                bg=TEMA["campo"],
                fg=TEMA["texto_sec"],
                font=("Segoe UI", 7, "bold"),
                anchor="e",
            )
            lbl_info.pack(side="right", fill="x", expand=True, padx=(6, 0))

        return {
            "btn_ant": btn_ant,
            "cmb": cmb,
            "btn_prox": btn_prox,
            "btn_cal": btn_cal,
            "btn_todas": btn_todas,
            "lbl_info": lbl_info,
        }

    def _lote_corresponde_data(self, lote: dict) -> bool:
        if self.data_filtro_lotes is None:
            return True
        datas = lote.get("datas_exec") or [lote["data_exec"]]
        return self.data_filtro_lotes in datas

    def _indices_lotes_visiveis(self) -> list[int]:
        return [i for i, lt in enumerate(self.lotes) if self._lote_corresponde_data(lt)]

    def _atualizar_opcoes_datas(self):
        # Datas disponíveis exclusivas da tabela de Lotes Pendentes
        datas_lotes = {
            d
            for lt in self.lotes
            for d in (lt.get("datas_exec") or [lt["data_exec"]])
            if d is not None
        }
        self.datas_disponiveis_lotes = sorted(datas_lotes)
        self.ctrl_data_lotes["cmb"]["values"] = ["Todas as datas"] + [
            d.strftime("%d/%m/%Y") for d in self.datas_disponiveis_lotes
        ]
        if (
            self.data_filtro_lotes is not None
            and self.datas_disponiveis_lotes
            and self.data_filtro_lotes not in datas_lotes
        ):
            self.data_filtro_lotes = None

        # Datas disponíveis exclusivas da tabela de CPs da Planilha de Vazios
        datas_cps = {
            item["data_exec"]
            for item in self.todos_cps_vazios
            if item.get("data_exec") is not None
        }
        self.datas_disponiveis_cps = sorted(datas_cps)
        self.ctrl_data_cps["cmb"]["values"] = ["Todas as datas"] + [
            d.strftime("%d/%m/%Y") for d in self.datas_disponiveis_cps
        ]
        if (
            self.data_filtro_cps is not None
            and self.datas_disponiveis_cps
            and self.data_filtro_cps not in datas_cps
        ):
            self.data_filtro_cps = None

        self._atualizar_ui_filtro_data("lotes")
        self._atualizar_ui_filtro_data("cps")

    def _atualizar_ui_filtro_data(self, destino: str):
        if destino == "lotes":
            data_sel = self.data_filtro_lotes
            datas_disp = self.datas_disponiveis_lotes
            var_txt = self.var_filtro_data_lotes
            ctrl = self.ctrl_data_lotes
        else:
            data_sel = self.data_filtro_cps
            datas_disp = self.datas_disponiveis_cps
            var_txt = self.var_filtro_data_cps
            ctrl = self.ctrl_data_cps

        var_txt.set("Todas as datas" if data_sel is None else data_sel.strftime("%d/%m/%Y"))
        tem_datas = bool(datas_disp)
        ctrl["btn_ant"].set_enabled(tem_datas)
        ctrl["btn_prox"].set_enabled(tem_datas)
        ctrl["btn_todas"].set_enabled(data_sel is not None)

        if destino == "lotes" and ctrl["lbl_info"] is not None:
            if data_sel is None:
                self.var_info_data_lotes.set(
                    f"{len(datas_disp)} dia(s)" if datas_disp else ""
                )
                ctrl["lbl_info"].configure(fg=TEMA["texto_suave"])
            else:
                qtd_vis = sum(1 for lt in self.lotes if self._lote_corresponde_data(lt))
                self.var_info_data_lotes.set(f"✓ {qtd_vis} lote(s) em {data_sel.strftime('%d/%m')}")
                ctrl["lbl_info"].configure(fg=TEMA["verde_fg"])

    def _aplicar_data_filtro(self, destino: str, nova_data: date | None):
        if destino == "lotes":
            self.data_filtro_lotes = nova_data
            self._atualizar_ui_filtro_data("lotes")
            indices_vis = self._indices_lotes_visiveis()
            sel_alvo = indices_vis[0] if indices_vis else None
            self._redesenhar_treeview(selecionar_idx=sel_alvo)
            self._atualizar_resumo_marcados()
        else:
            self.data_filtro_cps = nova_data
            self._atualizar_ui_filtro_data("cps")
            self._redesenhar_tabela_cps_vazios()

    def _ao_escolher_data_combobox(self, destino: str):
        var_txt = self.var_filtro_data_lotes if destino == "lotes" else self.var_filtro_data_cps
        val = var_txt.get().strip()
        if not val or val.lower().startswith("todas"):
            self._aplicar_data_filtro(destino, None)
            return
        d_parsed = parse_date(val)
        if d_parsed is not None:
            self._aplicar_data_filtro(destino, d_parsed)
        else:
            self._atualizar_ui_filtro_data(destino)

    def _ao_digitar_data_filtro(self, destino: str):
        var_txt = self.var_filtro_data_lotes if destino == "lotes" else self.var_filtro_data_cps
        val = var_txt.get().strip()
        if not val or val.lower().startswith("todas"):
            self._aplicar_data_filtro(destino, None)
            return "break"
        d_parsed = parse_date(val)
        if d_parsed is None:
            messagebox.showwarning(
                "Data inválida",
                "Informe uma data válida no formato DD/MM/AAAA (ex.: 10/12/2026) ou selecione na lista.",
                parent=self.root,
            )
            self._atualizar_ui_filtro_data(destino)
            return "break"
        self._aplicar_data_filtro(destino, d_parsed)
        return "break"

    def _navegar_data_filtro(self, destino: str, direcao: int):
        datas_disp = self.datas_disponiveis_lotes if destino == "lotes" else self.datas_disponiveis_cps
        data_atual = self.data_filtro_lotes if destino == "lotes" else self.data_filtro_cps
        if not datas_disp:
            return
        if data_atual is None:
            nova = datas_disp[-1] if direcao < 0 else datas_disp[0]
            self._aplicar_data_filtro(destino, nova)
            return
        if data_atual in datas_disp:
            pos = datas_disp.index(data_atual)
            novo_pos = max(0, min(len(datas_disp) - 1, pos + direcao))
            self._aplicar_data_filtro(destino, datas_disp[novo_pos])
            return
        if direcao > 0:
            maiores = [d for d in datas_disp if d > data_atual]
            self._aplicar_data_filtro(destino, maiores[0] if maiores else datas_disp[-1])
        else:
            menores = [d for d in datas_disp if d < data_atual]
            self._aplicar_data_filtro(destino, menores[-1] if menores else datas_disp[0])

    def _abrir_calendario_data(self, destino: str):
        datas_pend = {
            d
            for lt in self.lotes
            for d in (lt.get("datas_exec") or [lt["data_exec"]])
            if d is not None
        }
        datas_vaz = {
            c["data_exec"] for c in self.todos_cps_vazios if c.get("data_exec") is not None
        }
        if destino == "lotes":
            data_atual = self.data_filtro_lotes
            titulo = "Selecionar Dia — Lotes Pendentes"
        else:
            data_atual = self.data_filtro_cps
            titulo = "Selecionar Dia — CPs da Vazios"

        JanelaCalendarioData(
            self.root,
            data_atual,
            datas_pend,
            datas_vaz,
            lambda d, dest=destino: self._aplicar_data_filtro(dest, d),
            titulo=titulo,
        )

    @staticmethod
    def _calcular_larguras_proporcionais(larg_disponivel: int, specs: tuple) -> dict[str, int]:
        """Distribui 100% da largura disponível proporcionalmente entre as colunas sem cortar em tela cheia."""
        larg_util = max(120, int(larg_disponivel) - 4)
        soma_min = sum(item[2] for item in specs)
        if larg_util <= soma_min:
            return {item[0]: item[2] for item in specs}

        extra = larg_util - soma_min
        soma_pesos = sum(item[3] for item in specs) or 1.0
        larguras = {}
        usado = 0
        for idx, (cid, _tit, min_w, peso, _anc) in enumerate(specs):
            if idx == len(specs) - 1:
                w = max(min_w, larg_util - usado)
            else:
                w = min_w + int(round(extra * (peso / soma_pesos)))
                usado += w
            larguras[cid] = w
        return larguras

    def _aplicar_larguras_colunas(self, tree: ttk.Treeview, specs: tuple, larg_disponivel: int):
        if larg_disponivel < 140:
            return
        mapa = self._calcular_larguras_proporcionais(larg_disponivel, specs)
        for cid, w in mapa.items():
            with suppress(tk.TclError):
                tree.column(cid, width=w)

    def _agendar_ajuste_colunas_lotes(self, event=None):
        larg = event.width if event is not None else self.tree.winfo_width()
        if larg < 140:
            return
        if self._cols_lotes_after_id is not None:
            with suppress(Exception):
                self.root.after_cancel(self._cols_lotes_after_id)
        self._cols_lotes_after_id = self.root.after(
            25,
            lambda w=larg: self._aplicar_larguras_colunas(self.tree, self._specs_cols_lotes, w)
            if self._ui_ativa()
            else None,
        )

    def _agendar_ajuste_colunas_cps(self, event=None):
        larg = event.width if event is not None else self.tree_cps.winfo_width()
        if larg < 140:
            return
        if self._cols_cps_after_id is not None:
            with suppress(Exception):
                self.root.after_cancel(self._cols_cps_after_id)
        self._cols_cps_after_id = self.root.after(
            25,
            lambda w=larg: self._aplicar_larguras_colunas(self.tree_cps, self._specs_cols_cps, w)
            if self._ui_ativa()
            else None,
        )

    def _construir_painel_tabelas_lado_a_lado(self, parent):
        """Área principal direita com DUAS tabelas lado a lado responsivas em tela cheia:
        Esquerda (~60%): LOTES PENDENTES (maior) | Direita (~40%): CPs DA VAZIOS (compacta e completa)."""
        self.paned_tabelas = tk.PanedWindow(
            parent,
            orient="horizontal",
            bg=TEMA["bg"],
            sashwidth=7,
            sashrelief="flat",
            bd=0,
            opaqueresize=True,
        )
        self.paned_tabelas.pack(side="top", fill="both", expand=True)

        # ---- PAINEL ESQUERDO (MAIOR): LOTES PENDENTES ----
        esq_panel = tk.Frame(self.paned_tabelas, bg=TEMA["bg"])
        self._construir_card_lotes_pendentes(esq_panel)

        # ---- PAINEL DIREITO (COMPACTO E COMPLETO): CPs DA PLANILHA DE VAZIOS ----
        dir_panel = tk.Frame(self.paned_tabelas, bg=TEMA["bg"])
        self._construir_card_todos_cps_vazios(dir_panel)

        self.paned_tabelas.add(esq_panel, minsize=460, stretch="always")
        self.paned_tabelas.add(dir_panel, minsize=340, stretch="always")
        self.paned_tabelas.bind("<Configure>", self._ao_redimensionar_paned)
        self.paned_tabelas.bind("<ButtonRelease-1>", self._salvar_proporcao_sash_usuario)

    def _salvar_proporcao_sash_usuario(self, _event=None):
        """Memoriza a proporção escolhida manualmente pelo usuário ao arrastar a divisória."""
        with suppress(Exception):
            w = self.paned_tabelas.winfo_width()
            if w >= 600:
                sx, _ = self.paned_tabelas.sash_coord(0)
                if 200 < sx < w - 200:
                    self._proporcao_sash = max(0.48, min(0.75, sx / w))

    def _ao_redimensionar_paned(self, event=None):
        """Mantém a proporção das duas tabelas ao maximizar/restaurar (tela cheia sem cortar)."""
        if event is None or event.width < 600:
            return
        w = event.width
        if abs(w - self._ultima_larg_paned) < 4:
            return
        self._ultima_larg_paned = w

        if self._sash_after_id is not None:
            with suppress(Exception):
                self.root.after_cancel(self._sash_after_id)

        def _posicionar(larg_total=w):
            self._sash_after_id = None
            if not self._ui_ativa():
                return
            min_esq = 460
            min_dir = 340 if larg_total >= 860 else 280
            pos = int(larg_total * self._proporcao_sash)
            pos = max(min_esq, min(pos, max(min_esq, larg_total - min_dir)))
            with suppress(Exception):
                self.paned_tabelas.sash_place(0, pos, 0)
            self.root.after_idle(
                lambda: (
                    self._agendar_ajuste_colunas_lotes(),
                    self._agendar_ajuste_colunas_cps(),
                )
                if self._ui_ativa()
                else None
            )

        self._sash_after_id = self.root.after(20, _posicionar)

    def _construir_card_lotes_pendentes(self, parent):
        hdr = tk.Frame(parent, bg=TEMA["bg"])
        hdr.pack(fill="x", pady=(0, 4))
        tk.Label(
            hdr,
            text="LOTES PENDENTES",
            bg=TEMA["bg"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")
        tk.Label(
            hdr,
            text="Clique ☑ ou Espaço p/ marcar • Ctrl/Shift p/ juntar",
            bg=TEMA["bg"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7),
        ).pack(side="right")

        card_ext, card = criar_card(parent, padx=8, pady=7)
        card_ext.pack(fill="both", expand=True)

        toolbar = tk.Frame(card, bg=TEMA["card"])
        toolbar.pack(fill="x", pady=(0, 5))

        BotaoModerno(
            toolbar,
            text="☑ Todos",
            command=lambda: self._definir_marcacao_todos(True),
            bg=TEMA["verde_bg"],
            hover_bg=TEMA["verde_borda"],
            fg=TEMA["verde_fg"],
            padx=8,
            pady=3,
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left", padx=(0, 4))

        BotaoModerno(
            toolbar,
            text="☐ Nenhum",
            command=lambda: self._definir_marcacao_todos(False),
            bg=TEMA["cinza_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto"],
            padx=8,
            pady=3,
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left", padx=(0, 6))

        self.btn_juntar_lotes = BotaoModerno(
            toolbar,
            text="🔗 Juntar",
            command=self._juntar_lotes_selecionados,
            bg=TEMA["indigo"],
            hover_bg=TEMA["indigo_hover"],
            fg="#FFFFFF",
            padx=9,
            pady=3,
            font=("Segoe UI", 8, "bold"),
        )
        self.btn_juntar_lotes.pack(side="left", padx=(0, 4))
        self.btn_juntar_lotes.set_enabled(False)

        self.btn_desfazer_juncao = BotaoModerno(
            toolbar,
            text="↩ Separar",
            command=self._desfazer_juncao,
            bg=TEMA["cinza_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto"],
            padx=8,
            pady=3,
            font=("Segoe UI", 8, "bold"),
        )
        self.btn_desfazer_juncao.pack(side="left", padx=(0, 4))
        self.btn_desfazer_juncao.set_enabled(False)

        BotaoModerno(
            toolbar,
            text="✂ Dividir",
            command=self._dividir_lote,
            bg=TEMA["ambar_bg"],
            hover_bg="#4D371B",
            fg=TEMA["ambar_fg"],
            padx=8,
            pady=3,
            font=("Segoe UI", 8, "bold"),
        ).pack(side="right")

        # Filtro de data exclusivo da tabela Lotes Pendentes
        self.ctrl_data_lotes = self._criar_faixa_filtro_data(card, "lotes", compacto=False)

        # Banner resumo do lote selecionado fixo na base
        self.banner_lote = tk.Frame(
            card,
            bg=TEMA["campo"],
            height=25,
            padx=8,
            highlightthickness=1,
            highlightbackground=TEMA["borda"],
        )
        self.banner_lote.pack(side="bottom", fill="x", pady=(5, 0))
        self.banner_lote.pack_propagate(False)

        self.lbl_lote_titulo = tk.Label(
            self.banner_lote,
            textvariable=self.var_lote_titulo,
            bg=TEMA["campo"],
            fg=TEMA["texto"],
            font=("Segoe UI", 7, "bold"),
            anchor="w",
        )
        self.lbl_lote_titulo.pack(side="left", fill="x", expand=True)

        self.lbl_lote_detalhe = tk.Label(
            self.banner_lote,
            textvariable=self.var_lote_detalhe,
            bg=TEMA["campo"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7),
            anchor="e",
        )
        self.lbl_lote_detalhe.pack(side="right", padx=(6, 0))

        # Tabela de lotes (altura ampliada e colunas auto-ajustáveis)
        tree_wrap = tk.Frame(card, bg=TEMA["campo"], highlightbackground=TEMA["borda"], highlightthickness=1)
        tree_wrap.pack(fill="both", expand=True)
        tree_wrap.rowconfigure(0, weight=1)
        tree_wrap.columnconfigure(0, weight=1)

        # (id, titulo, min_width, peso_expansao, anchor)
        self._specs_cols_lotes = (
            ("sel", "☑", 30, 0.2, "center"),
            ("execucao", "Data", 64, 0.8, "center"),
            ("cps", "Faixa CPs", 92, 1.8, "center"),
            ("qtd", "Qtd", 34, 0.3, "center"),
            ("pista", "Pista", 54, 0.7, "center"),
            ("faixa", "Faixa", 56, 0.8, "center"),
            ("traco", "Traço", 112, 2.4, "w"),
            ("est_ini", "Est. Ini.", 64, 0.9, "center"),
            ("est_fim", "Est. Fim", 64, 0.9, "center"),
            ("rg", "RG", 46, 0.6, "center"),
            ("turno", "Turno", 58, 0.8, "center"),
            ("equipe", "Equipe", 72, 1.3, "center"),
            ("ton", "CBUQ (t)", 58, 0.8, "center"),
        )
        colunas = tuple(item[0] for item in self._specs_cols_lotes)
        self.tree = ttk.Treeview(
            tree_wrap,
            columns=colunas,
            show="headings",
            selectmode="extended",
            style="PV.Treeview",
            height=9,
        )
        for cid, titulo, min_w, _peso, anc in self._specs_cols_lotes:
            self.tree.heading(cid, text=titulo)
            self.tree.column(cid, width=min_w, anchor=anc, minwidth=min_w, stretch=False)

        self.tree.tag_configure("odd", background=TEMA["campo"], foreground=TEMA["texto"])
        self.tree.tag_configure("even", background=TEMA["zebra"], foreground=TEMA["texto"])
        self.tree.tag_configure("checked", background=TEMA["verde_bg"], foreground=TEMA["verde_fg"])
        self.tree.tag_configure("draft", background=TEMA["azul_bg"], foreground=TEMA["azul_fg"])
        self.tree.tag_configure("merged", background=TEMA["juncao_bg"], foreground=TEMA["juncao_fg"])

        sb_y = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview, style="PV.Vertical.TScrollbar")
        sb_x = ttk.Scrollbar(tree_wrap, orient="horizontal", command=self.tree.xview, style="PV.Horizontal.TScrollbar")
        self.tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")

        self.tree.bind("<Configure>", self._agendar_ajuste_colunas_lotes)
        self.tree.bind("<Button-1>", self._ao_clicar_treeview)
        self.tree.bind("<space>", self._ao_espaco_treeview)
        self.tree.bind("<<TreeviewSelect>>", self._ao_selecionar_lote)
        self.tree.bind("<Double-1>", self._ao_duplo_clique_treeview)

    def _construir_card_todos_cps_vazios(self, parent):
        """Tabela lateral compacta porém completa listando TODOS os CPs da planilha de vazios."""
        hdr = tk.Frame(parent, bg=TEMA["bg"])
        hdr.pack(fill="x", pady=(0, 4))
        tk.Label(
            hdr,
            text="CPs DA PLANILHA DE VAZIOS",
            bg=TEMA["bg"],
            fg=TEMA["ciano_fg"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")
        tk.Label(
            hdr,
            textvariable=self.var_contagem_cps_vazios,
            bg=TEMA["bg"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7, "bold"),
        ).pack(side="right")

        card_ext, card = criar_card(parent, padx=8, pady=7)
        card_ext.pack(fill="both", expand=True)

        # Toolbar compacta: Filtro de status + Busca rápida de CP
        toolbar = tk.Frame(card, bg=TEMA["card"])
        toolbar.pack(fill="x", pady=(0, 5))

        self.cmb_filtro_cp = ttk.Combobox(
            toolbar,
            textvariable=self.var_filtro_cp_status,
            values=("Todos", "Pendentes", "Lançados", "Fora DADOS", "Do Lote Sel."),
            state="readonly",
            width=12,
            style="PV.TCombobox",
            font=("Segoe UI", 8),
        )
        self.cmb_filtro_cp.pack(side="left", padx=(0, 6))
        self.cmb_filtro_cp.bind("<<ComboboxSelected>>", lambda _e: self._redesenhar_tabela_cps_vazios())

        busca_box = tk.Frame(
            toolbar,
            bg=TEMA["campo"],
            highlightbackground=TEMA["borda"],
            highlightthickness=1,
            padx=5,
            pady=2,
        )
        busca_box.pack(side="left", fill="x", expand=True)
        tk.Label(busca_box, text="🔍", bg=TEMA["campo"], fg=TEMA["texto_suave"], font=("Segoe UI", 8)).pack(side="left")
        ent_busca = tk.Entry(
            busca_box,
            textvariable=self.var_busca_cp,
            relief="flat",
            bd=0,
            width=8,
            bg=TEMA["campo"],
            fg=TEMA["texto"],
            insertbackground=TEMA["azul_claro"],
            font=("Segoe UI", 8),
        )
        ent_busca.pack(side="left", fill="x", expand=True, padx=(3, 2))
        BotaoModerno(
            busca_box,
            text="✕",
            command=lambda: self.var_busca_cp.set(""),
            bg=TEMA["campo"],
            hover_bg=TEMA["cinza_btn"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7, "bold"),
            padx=3,
            pady=0,
        ).pack(side="right")

        # Filtro de data exclusivo da tabela CPs da Vazios
        self.ctrl_data_cps = self._criar_faixa_filtro_data(card, "cps", compacto=True)

        # Rodapé compacto alinhado com o banner do painel esquerdo
        footer_cps = tk.Frame(
            card,
            bg=TEMA["campo"],
            height=25,
            padx=8,
            highlightthickness=1,
            highlightbackground=TEMA["borda"],
        )
        footer_cps.pack(side="bottom", fill="x", pady=(5, 0))
        footer_cps.pack_propagate(False)
        tk.Label(
            footer_cps,
            textvariable=self.var_rodape_cps_vazios,
            bg=TEMA["campo"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 7),
            anchor="w",
        ).pack(fill="both", expand=True)

        # Treeview compacto com TODAS as informações do CP (auto-ajustável)
        tree_wrap = tk.Frame(card, bg=TEMA["campo"], highlightbackground=TEMA["borda"], highlightthickness=1)
        tree_wrap.pack(fill="both", expand=True)
        tree_wrap.rowconfigure(0, weight=1)
        tree_wrap.columnconfigure(0, weight=1)

        # (id, titulo, min_width, peso_expansao, anchor)
        self._specs_cols_cps = (
            ("cp", "CP", 44, 0.8, "center"),
            ("data", "Data", 56, 1.0, "center"),
            ("pista", "Pista", 48, 0.9, "center"),
            ("faixa", "Fx", 40, 0.8, "center"),
            ("proj", "Proj.", 44, 0.9, "center"),
            ("estaca", "Estaca", 58, 1.2, "center"),
            ("espes", "Esp.", 38, 0.7, "center"),
            ("vazios", "Vaz.", 44, 0.9, "center"),
            ("status", "Status", 70, 1.4, "center"),
        )
        cols_cp = tuple(item[0] for item in self._specs_cols_cps)
        self.tree_cps = ttk.Treeview(
            tree_wrap,
            columns=cols_cp,
            show="headings",
            selectmode="browse",
            style="PVCp.Treeview",
            height=9,
        )

        for cid, titulo, min_w, _peso, anc in self._specs_cols_cps:
            self.tree_cps.heading(cid, text=titulo)
            self.tree_cps.column(cid, width=min_w, minwidth=min_w, anchor=anc, stretch=False)

        self.tree_cps.tag_configure("cp_odd", background=TEMA["campo"], foreground=TEMA["texto"])
        self.tree_cps.tag_configure("cp_even", background=TEMA["zebra"], foreground=TEMA["texto"])
        self.tree_cps.tag_configure("cp_lancado", background=TEMA["verde_bg"], foreground=TEMA["verde_fg"])
        self.tree_cps.tag_configure("cp_fora", background=TEMA["ambar_bg"], foreground=TEMA["ambar_fg"])
        self.tree_cps.tag_configure("cp_lote_sel", background=TEMA["ciano_bg"], foreground=TEMA["ciano_fg"])

        sb_y = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree_cps.yview, style="PV.Vertical.TScrollbar")
        sb_x = ttk.Scrollbar(tree_wrap, orient="horizontal", command=self.tree_cps.xview, style="PV.Horizontal.TScrollbar")
        self.tree_cps.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)

        self.tree_cps.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")

        self.tree_cps.bind("<Configure>", self._agendar_ajuste_colunas_cps)
        self.tree_cps.bind("<Double-1>", self._ao_clicar_cp_vazios)

    def _construir_console_log(self, parent):
        """Console de log recolhível na base da área direita."""
        self.frm_console = tk.Frame(
            parent,
            bg=TEMA["console_bg"],
            height=104,
            padx=10,
            pady=6,
            highlightthickness=1,
            highlightbackground=TEMA["borda"],
        )
        self.frm_console.pack_propagate(False)

        top_console = tk.Frame(self.frm_console, bg=TEMA["console_bg"], height=20)
        top_console.pack(fill="x", pady=(0, 4))
        top_console.pack_propagate(False)
        tk.Label(
            top_console,
            text="HISTÓRICO DE EXECUÇÃO",
            bg=TEMA["console_bg"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 7, "bold"),
        ).pack(side="left")
        BotaoModerno(
            top_console,
            text="Limpar Log",
            command=lambda: self.txt_log.delete("1.0", tk.END),
            bg=TEMA["cinza_btn"],
            hover_bg=TEMA["cinza_hover"],
            fg=TEMA["texto"],
            font=("Segoe UI", 7, "bold"),
            padx=6,
            pady=1,
        ).pack(side="right")

        log_inner = tk.Frame(self.frm_console, bg=TEMA["console_bg"])
        log_inner.pack(fill="both", expand=True)

        self.txt_log = tk.Text(
            log_inner,
            bg=TEMA["console_bg"],
            fg=TEMA["texto"],
            insertbackground="#FFFFFF",
            font=("Consolas", 8),
            height=4,
            relief="flat",
            bd=0,
            wrap="word",
        )
        sb_log = ttk.Scrollbar(
            log_inner,
            orient="vertical",
            command=self.txt_log.yview,
            style="PV.Vertical.TScrollbar",
        )
        self.txt_log.configure(yscrollcommand=sb_log.set)
        self.txt_log.pack(side="left", fill="both", expand=True)
        sb_log.pack(side="right", fill="y")

        self.txt_log.tag_config("ok", foreground=TEMA["verde_fg"])
        self.txt_log.tag_config("info", foreground=TEMA["azul_fg"])
        self.txt_log.tag_config("warn", foreground=TEMA["ambar_fg"])
        self.txt_log.tag_config("err", foreground=TEMA["vermelho_fg"])

    def _construir_barra_acoes_rodape(self, parent):
        sep = tk.Frame(parent, bg=TEMA["borda"], height=1)
        sep.pack(side="bottom", fill="x")

        bar = tk.Frame(parent, bg=TEMA["header"], padx=14, pady=9)
        bar.pack(side="bottom", fill="x")

        self.lbl_prontidao = tk.Label(
            bar,
            text="Marque ☑ os lotes na tabela e preencha todos de uma vez na planilha CORPO DE PROVA.",
            bg=TEMA["header"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.lbl_prontidao.pack(side="left", fill="x", expand=True)

        self.btn_adicionar_lote = BotaoModerno(
            bar,
            text="+  PREENCHER PLANILHA",
            command=self._adicionar_lotes_marcados,
            bg=TEMA["azul"],
            hover_bg=TEMA["azul_hover"],
            fg="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            padx=18,
            pady=7,
        )
        self.btn_adicionar_lote.pack(side="right", padx=(8, 0))

        BotaoModerno(
            bar,
            text="✓ Salvar na Tabela (☑)",
            command=lambda: self._aplicar_selecionado(marcar_auto=True),
            bg=TEMA["primaria"],
            hover_bg=TEMA["primaria_hover"],
            fg="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=7,
        ).pack(side="right", padx=(8, 0))

        BotaoModerno(
            bar,
            text="Limpar Campos",
            command=self._limpar_selecionado,
            bg=TEMA["cinza_btn"],
            hover_bg=TEMA["vermelho_hover"],
            fg=TEMA["texto"],
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=7,
        ).pack(side="right")

    def _construir_barra_status(self, parent):
        st = tk.Frame(parent, bg=TEMA["bg_status"], height=26, padx=14)
        st.pack(side="bottom", fill="x")
        st.pack_propagate(False)

        self.lbl_status_planilha = tk.Label(
            st,
            textvariable=self.var_status_planilha,
            bg=TEMA["bg_status"],
            fg=TEMA["ambar_fg"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        )
        self.lbl_status_planilha.pack(side="left", fill="y")

        tk.Label(
            st,
            text="  •  ",
            bg=TEMA["bg_status"],
            fg=TEMA["texto_suave"],
            font=("Segoe UI", 8),
        ).pack(side="left", fill="y")

        tk.Label(
            st,
            textvariable=self.var_status_rodape,
            bg=TEMA["bg_status"],
            fg=TEMA["texto_sec"],
            font=("Segoe UI", 8),
            anchor="w",
        ).pack(side="left", fill="both", expand=True)

        self.btn_toggle_log = BotaoModerno(
            st,
            text="☰ Mostrar Log",
            command=self._alternar_log,
            bg=TEMA["bg_status"],
            hover_bg=TEMA["cinza_btn"],
            fg=TEMA["azul_fg"],
            font=("Segoe UI", 8),
            padx=6,
            pady=1,
        )
        self.btn_toggle_log.pack(side="right")

        self.progress = ttk.Progressbar(
            parent, mode="indeterminate", style="PV.Horizontal.TProgressbar"
        )
        self.progress.pack(side="bottom", fill="x")

    # ----------------------------------------------------------------------
    # Tabela Lateral de TODOS os CPs da Planilha de Vazios
    # ----------------------------------------------------------------------

    def _redesenhar_tabela_cps_vazios(self, rolar_para_destaque: bool = False):
        if not self._ui_ativa():
            return

        self.tree_cps.delete(*self.tree_cps.get_children())
        filtro = self.var_filtro_cp_status.get()
        termo = self.var_busca_cp.get().strip().upper()
        destaque = self._cps_destaque_lote

        base_cps = (
            [c for c in self.todos_cps_vazios if c.get("data_exec") == self.data_filtro_cps]
            if self.data_filtro_cps is not None
            else self.todos_cps_vazios
        )
        total_geral = len(self.todos_cps_vazios)
        total = len(base_cps)
        cnt_pend = sum(1 for c in base_cps if c["status"] == "Pendente")
        cnt_lanc = sum(1 for c in base_cps if c["status"] == "Lançado")
        cnt_fora = sum(1 for c in base_cps if c["status"] == "Fora DADOS")

        primeiro_destaque_iid = None
        exibidos = 0

        for item in base_cps:
            st = item["status"]
            cp_num = item["cp"]

            if filtro == "Pendentes" and st != "Pendente":
                continue
            if filtro == "Lançados" and st != "Lançado":
                continue
            if filtro == "Fora DADOS" and st != "Fora DADOS":
                continue
            if filtro == "Do Lote Sel." and cp_num not in destaque:
                continue

            if termo:
                alvo_txt = (
                    f"{cp_num} {item['pista']} {item['faixa']} "
                    f"{formatar_estaca_exibicao(item['estaca'])} {item['traco']}"
                ).upper()
                if termo not in alvo_txt:
                    continue

            data_txt = item["data_exec"].strftime("%d/%m/%y") if item.get("data_exec") else "—"
            est_txt = formatar_estaca_exibicao(item["estaca"]) if item.get("estaca") is not None else "—"
            esp_txt = f"{item['espes']:.1f}" if item.get("espes") is not None else "—"
            vv_txt = f"{item['vv'] * 100:.1f}%" if item.get("vv") is not None else "—"

            traco_bruto = str(item.get("traco") or "")
            m_cod_proj = re.search(r"(?<!\d)(\d{3,4})(?!\d)", traco_bruto)
            proj_curto = m_cod_proj.group(1) if m_cod_proj else (traco_bruto[:7] or "—")

            faixa_txt = str(item.get("faixa") or "")
            if faixa_txt == "FX. SEGURANÇA":
                faixa_txt = "FS"

            if st == "Pendente":
                st_exib = "● Pend."
            elif st == "Lançado":
                st_exib = "✓ Lanç."
            elif st == "Fora DADOS":
                st_exib = "⚠ Fora"
            else:
                st_exib = "• OK"

            if cp_num in destaque:
                tag = "cp_lote_sel"
            elif st == "Lançado":
                tag = "cp_lancado"
            elif st == "Fora DADOS":
                tag = "cp_fora"
            else:
                tag = "cp_even" if (exibidos % 2 == 1) else "cp_odd"

            iid = str(cp_num)
            self.tree_cps.insert(
                "",
                "end",
                iid=iid,
                values=(
                    cp_num,
                    data_txt,
                    item["pista"],
                    faixa_txt,
                    proj_curto,
                    est_txt,
                    esp_txt,
                    vv_txt,
                    st_exib,
                ),
                tags=(tag,),
            )
            if cp_num in destaque and primeiro_destaque_iid is None:
                primeiro_destaque_iid = iid
            exibidos += 1

        self.var_kpi_total_vazios.set(f"{total_geral} CPs")
        if self.data_filtro_cps is not None:
            self.var_contagem_cps_vazios.set(f"{exibidos} / {total_geral} CP(s)")
        elif exibidos == total:
            self.var_contagem_cps_vazios.set(f"{total} CP(s)")
        else:
            self.var_contagem_cps_vazios.set(f"{exibidos} / {total} CP(s)")

        if total_geral == 0:
            self.var_rodape_cps_vazios.set("Nenhum CP carregado da planilha de vazios")
        elif total == 0 and self.data_filtro_cps is not None:
            self.var_rodape_cps_vazios.set(
                f"Nenhum CP no dia {self.data_filtro_cps.strftime('%d/%m/%Y')}"
            )
        else:
            partes = (
                [f"Dia {self.data_filtro_cps.strftime('%d/%m')}: {total}"]
                if self.data_filtro_cps is not None
                else [f"Total: {total}"]
            )
            if cnt_pend or cnt_lanc or cnt_fora:
                partes.append(f"Pend.: {cnt_pend}")
                partes.append(f"Lanç.: {cnt_lanc}")
                if cnt_fora:
                    partes.append(f"Fora: {cnt_fora}")
            if destaque:
                partes.append(f"Lote sel.: {len(destaque)}")
            self.var_rodape_cps_vazios.set("  •  ".join(partes))

        if rolar_para_destaque and primeiro_destaque_iid is not None:
            with suppress(Exception):
                self.tree_cps.see(primeiro_destaque_iid)

    def _ao_clicar_cp_vazios(self, _event=None):
        """Duplo clique em um CP da planilha de vazios seleciona o lote correspondente à esquerda."""
        sel = self.tree_cps.selection()
        if not sel:
            return
        try:
            cp_alvo = int(sel[0])
        except ValueError:
            return

        for idx, lote in enumerate(self.lotes):
            if cp_alvo in lote["cps"]:
                if self.tree.exists(str(idx)):
                    self.tree.selection_set(str(idx))
                    self.tree.see(str(idx))
                    self._ao_selecionar_lote()
                return

    def _carregar_previa_somente_vazios(self, caminho_vazios: str):
        """Carrega todos os CPs da planilha de vazios imediatamente mesmo antes de definir Corpo de Prova."""
        self.progress.start(12)
        self.var_status_rodape.set("Lendo CPs da planilha de vazios...")

        def tarefa():
            try:
                todos_cps, meta_l = carregar_resumo_cps_vazios(caminho_vazios)

                def _ok():
                    if not self._ui_ativa():
                        return
                    self.todos_cps_vazios = todos_cps
                    self._cps_destaque_lote = set()
                    self._atualizar_opcoes_datas()
                    self._redesenhar_tabela_cps_vazios()
                    self._append_log(
                        f"[LEITURA] Aba '{meta_l.get('aba', '?')}' — {len(todos_cps)} CP(s) carregado(s) da planilha de vazios."
                    )
                    self.var_status_rodape.set(
                        f"{len(todos_cps)} CP(s) carregado(s) da planilha de vazios. Selecione a planilha CORPO DE PROVA para separar os lotes."
                    )

                self.root.after(0, _ok)
            except Exception as exc:
                self.root.after(
                    0,
                    lambda e=exc: (
                        self._append_log(f"[ERRO] {e}"),
                        messagebox.showerror("Erro ao ler planilha de vazios", str(e)),
                    )
                    if self._ui_ativa()
                    else None,
                )
            finally:
                self.root.after(0, lambda: self.progress.stop() if self._ui_ativa() else None)

        threading.Thread(target=tarefa, daemon=True).start()

    # ----------------------------------------------------------------------
    # Log
    # ----------------------------------------------------------------------

    def _alternar_log(self):
        if self.log_visivel:
            self.frm_console.pack_forget()
            self.btn_toggle_log.configure(text="☰ Mostrar Log")
            self.log_visivel = False
        else:
            self.frm_console.pack(side="bottom", fill="x", pady=(8, 0))
            self.btn_toggle_log.configure(text="✕ Ocultar Log")
            self.log_visivel = True

    # ----------------------------------------------------------------------
    # Memória automática da Planilha Corpo de Prova + atualização dos cartões
    # ----------------------------------------------------------------------

    def _restaurar_planilha_memorizada(self, prefs: dict):
        caminho_salvo = str(prefs.get("caminho_planilha") or "").strip()
        saida_salva = str(prefs.get("caminho_saida") or "").strip()

        if caminho_salvo and os.path.isfile(caminho_salvo):
            self.var_planilha.set(caminho_salvo)
            if self.var_modo_salvamento.get() == "copia":
                if saida_salva and os.path.abspath(saida_salva) != os.path.abspath(caminho_salvo):
                    self.var_saida.set(saida_salva)
                else:
                    self.var_saida.set(self._sugerir_caminho_copia(caminho_salvo))
            else:
                self.var_saida.set(caminho_salvo)
            self._append_log(f"[MEMÓRIA] Planilha Corpo de Prova restaurada: {caminho_salvo}")
            self.var_status_rodape.set(
                "Planilha Corpo de Prova restaurada da memória. Selecione a planilha de ensaios / vazios."
            )
        else:
            self.var_status_rodape.set(
                "Selecione a planilha CORPO DE PROVA (ficará memorizada) e a planilha de ensaios / vazios."
            )
        self._atualizar_tiles_arquivos()

    def _esquecer_planilha_cp(self):
        if not self.var_planilha.get().strip():
            return
        if messagebox.askyesno(
            "Esquecer Planilha Memorizada",
            "Deseja desvincular a planilha CORPO DE PROVA memorizada?",
            parent=self.root,
        ):
            self.var_planilha.set("")
            self.var_saida.set("")
            self.copia_ja_criada = False
            self._persistir_preferencias()
            self._atualizar_tiles_arquivos()
            self.var_status_rodape.set("Planilha Corpo de Prova removida da memória.")

    def _atualizar_tiles_arquivos(self):
        planilha = self.var_planilha.get().strip()
        vazios = self.var_vazios.get().strip()
        saida = self.var_saida.get().strip()
        modo = self.var_modo_salvamento.get()

        if planilha and os.path.isfile(planilha):
            self.tile_planilha.atualizar_estado(
                truncar_nome_arquivo(planilha, 16),
                "✓ Salvo",
                True,
                cor_status=TEMA["verde_fg"],
                cor_borda=TEMA["verde_borda"],
            )
            self.var_status_planilha.set(
                f"✓ Planilha CP: {truncar_nome_arquivo(planilha, 24)}"
            )
            self.lbl_status_planilha.configure(fg=TEMA["verde_fg"])
        else:
            self.tile_planilha.atualizar_estado(
                "Selecionar",
                "● Pendente",
                False,
                cor_status=TEMA["ambar_fg"],
                cor_borda=TEMA["ambar_fg"],
            )
            self.var_status_planilha.set("⚠ Planilha CP pendente")
            self.lbl_status_planilha.configure(fg=TEMA["ambar_fg"])

        if vazios and os.path.isfile(vazios):
            self.tile_vazios.atualizar_estado(
                truncar_nome_arquivo(vazios, 16),
                "✓ Carregada",
                True,
                cor_status=TEMA["ciano_fg"],
                cor_borda=TEMA["ciano"],
            )
        else:
            self.tile_vazios.atualizar_estado(
                "Selecionar",
                "● Aguardando",
                False,
                cor_status=TEMA["ambar_fg"],
                cor_borda=TEMA["borda"],
            )

        if modo == "copia":
            nome_dest = truncar_nome_arquivo(saida, 16) if saida else "Auto (_PREENCH.)"
            self.tile_destino.atualizar_estado(
                nome_dest,
                "✓ Modo Cópia" if saida else "● Modo Cópia",
                bool(saida),
                cor_status=TEMA["azul_fg"] if saida else TEMA["texto_suave"],
                cor_borda=TEMA["azul"] if saida else TEMA["borda"],
            )
        else:
            bak_txt = "✓ Direto + Bak" if self.var_backup_auto.get() else "✓ Salvar Direto"
            self.tile_destino.atualizar_estado(
                truncar_nome_arquivo(planilha, 16) if planilha else "Própria plan.",
                bak_txt if planilha else "● Salvar Direto",
                bool(planilha),
                cor_status=TEMA["ambar_fg"] if planilha else TEMA["texto_suave"],
                cor_borda=TEMA["ambar_fg"] if planilha else TEMA["borda"],
            )

        partes = []
        if planilha:
            partes.append(f"CP: {os.path.basename(planilha)}")
        if vazios:
            partes.append(f"Vazios: {os.path.basename(vazios)}")
        if partes:
            self.var_resumo_arquivos.set("  •  ".join(partes))
            self.lbl_resumo_arq.configure(fg=TEMA["verde_fg"] if len(partes) == 2 else TEMA["texto_sec"])
        else:
            self.var_resumo_arquivos.set("Selecione a planilha CORPO DE PROVA e a planilha de ensaios / vazios.")
            self.lbl_resumo_arq.configure(fg=TEMA["texto_sec"])

    def _estilizar_banner(self, modo: str = "normal"):
        if modo == "juncao":
            bg, fg_t, fg_d = TEMA["juncao_bg"], TEMA["juncao_fg"], TEMA["azul_fg"]
        elif modo == "multi":
            bg, fg_t, fg_d = TEMA["ambar_bg"], TEMA["ambar_fg"], TEMA["texto_sec"]
        else:
            bg, fg_t, fg_d = TEMA["campo"], TEMA["texto"], TEMA["texto_suave"]
        self.banner_lote.configure(bg=bg)
        self.lbl_lote_titulo.configure(bg=bg, fg=fg_t)
        self.lbl_lote_detalhe.configure(bg=bg, fg=fg_d)

    # ----------------------------------------------------------------------
    # Marcação de múltiplos lotes (☑ / ☐) na tabela
    # ----------------------------------------------------------------------

    def _tag_do_lote(self, idx: int, lote: dict) -> str:
        if lote.get("marcado"):
            return "checked"
        if lote.get("eh_juncao"):
            return "merged"
        tem_rascunho = any(
            [
                lote["est_inicial"] is not None,
                lote["est_final"] is not None,
                lote["rg"] is not None,
                bool(lote["turno"]),
                bool(lote["equipe"]),
                lote["toneladas"] is not None,
            ]
        )
        if tem_rascunho:
            return "draft"
        return "even" if idx % 2 else "odd"

    def _valores_linha_lote(self, lote: dict) -> tuple:
        faixa_cps = formatar_faixa_cps(lote["cps"])
        faixa_cps_exib = f"🔗 {faixa_cps}" if lote.get("eh_juncao") else faixa_cps
        return (
            "☑" if lote.get("marcado") else "☐",
            formatar_data_lote(lote),
            faixa_cps_exib,
            len(lote["cps"]),
            lote["pista"],
            str(lote["faixa"]),
            lote["traco"],
            formatar_estaca_exibicao(lote["est_inicial"]),
            formatar_estaca_exibicao(lote["est_final"]),
            "" if lote["rg"] is None else str(lote["rg"]),
            lote["turno"],
            lote["equipe"],
            formatar_toneladas_exibicao(lote["toneladas"]),
        )

    def _atualizar_linha_visual(self, idx: int):
        iid = str(idx)
        if self.tree.exists(iid):
            lote = self.lotes[idx]
            self.tree.item(
                iid,
                values=self._valores_linha_lote(lote),
                tags=(self._tag_do_lote(idx, lote),),
            )

    def _ao_clicar_treeview(self, event):
        region = self.tree.identify_region(event.x, event.y)
        col = self.tree.identify_column(event.x)

        if region == "heading" and col == "#1":
            self._alternar_marcar_todos()
            return "break"

        if region == "cell" and col == "#1":
            row_id = self.tree.identify_row(event.y)
            if row_id:
                idx = int(row_id)
                self.lotes[idx]["marcado"] = not self.lotes[idx].get("marcado", False)
                self._atualizar_linha_visual(idx)
                self._atualizar_resumo_marcados()
                return "break"

    def _ao_duplo_clique_treeview(self, event):
        col = self.tree.identify_column(event.x)
        if col == "#1":
            return "break"
        self._focar_campo(self.ent_est_ini)

    def _ao_espaco_treeview(self, _event=None):
        sel = self.tree.selection()
        if not sel:
            return "break"
        indices = [int(s) for s in sel]
        todos_marcados = all(self.lotes[i].get("marcado", False) for i in indices)
        novo_estado = not todos_marcados
        for i in indices:
            self.lotes[i]["marcado"] = novo_estado
            self._atualizar_linha_visual(i)
        self._atualizar_resumo_marcados()
        return "break"

    def _alternar_marcar_todos(self):
        indices = self._indices_lotes_visiveis()
        if not indices:
            return
        todos_marcados = all(self.lotes[i].get("marcado", False) for i in indices)
        self._definir_marcacao_todos(not todos_marcados)

    def _definir_marcacao_todos(self, estado: bool):
        indices = self._indices_lotes_visiveis()
        if not indices:
            return
        for idx in indices:
            self.lotes[idx]["marcado"] = estado
            self._atualizar_linha_visual(idx)
        self._atualizar_resumo_marcados()

    def _texto_botao_principal(self) -> str:
        marcados = [lt for lt in self.lotes if lt.get("marcado")]
        if marcados:
            total_cps = sum(len(lt["cps"]) for lt in marcados)
            suf = "S" if len(marcados) > 1 else ""
            return f"+  PREENCHER ({len(marcados)} LOTE{suf} • {total_cps} CPs)"
        sel = self.tree.selection() if self._ui_ativa() else ()
        if sel:
            total_cps = sum(len(self.lotes[int(s)]["cps"]) for s in sel)
            if len(sel) > 1:
                return f"+  PREENCHER ({len(sel)} SELEC. • {total_cps} CPs)"
            return f"+  PREENCHER (1 LOTE • {total_cps} CPs)"
        return "+  PREENCHER PLANILHA"

    def _atualizar_resumo_marcados(self):
        marcados = [lt for lt in self.lotes if lt.get("marcado")]
        self.var_kpi_lotes_marc.set(f"{len(self.lotes)}  ({len(marcados)} ☑)")
        if self._ui_ativa() and str(self.btn_adicionar_lote["state"]) != "disabled":
            self.btn_adicionar_lote.configure(text=self._texto_botao_principal())
        if self._ui_ativa():
            if marcados:
                total_cps = sum(len(lt["cps"]) for lt in marcados)
                self.lbl_prontidao.configure(
                    text=f"✓ Pronto para gravar {len(marcados)} lote(s) marcado(s) ({total_cps} CPs) na planilha.",
                    fg=TEMA["verde_fg"],
                )
            elif self.lotes:
                self.lbl_prontidao.configure(
                    text="Marque ☑ os lotes desejados (ou selecione um lote) e clique em '+ PREENCHER PLANILHA'.",
                    fg=TEMA["azul_fg"],
                )
            else:
                self.lbl_prontidao.configure(
                    text="Selecione a planilha CORPO DE PROVA e a planilha de ensaios / vazios para iniciar.",
                    fg=TEMA["texto_sec"],
                )

    # ----------------------------------------------------------------------
    # Seleção total ao clicar/focar + Destaque visual estático + ENTER
    # ----------------------------------------------------------------------

    def _selecionar_tudo(self, widget):
        with suppress(tk.TclError):
            if widget.winfo_exists() and isinstance(widget, (tk.Entry, ttk.Combobox)):
                widget.selection_range(0, tk.END)
                widget.icursor(tk.END)

    def _focar_campo(self, widget):
        widget.focus_set()
        self.root.after_idle(lambda w=widget: self._selecionar_tudo(w))
        return "break"

    def _ao_clicar_campo(self, event):
        widget = event.widget
        if isinstance(widget, ttk.Combobox):
            with suppress(Exception):
                if "downarrow" in str(widget.identify(event.x, event.y)):
                    return
        self.root.after_idle(lambda w=widget: self._selecionar_tudo(w))

    def _destacar_borda(self, widget, ativo: bool):
        borda = self.caixas_foco.get(widget)
        if borda is not None:
            with suppress(tk.TclError):
                borda.configure(
                    highlightbackground=TEMA["azul_claro"] if ativo else TEMA["borda"]
                )

    def _memorizar_campo_atual(self, chave: str, var: tk.StringVar):
        val = var.get().strip()
        if not val:
            return
        if chave in ("est_inicial", "est_final"):
            try:
                est_int = parse_estaca_usuario(val)
                if est_int is not None:
                    val = formatar_estaca_exibicao(est_int)
                    var.set(val)
            except ValueError:
                return
        elif chave == "toneladas":
            try:
                ton_num = parse_toneladas_usuario(val)
                if ton_num is not None:
                    val = formatar_toneladas_exibicao(ton_num)
                    var.set(val)
            except ValueError:
                return
        elif chave in ("turno", "equipe"):
            val = val.upper()
            var.set(val)
        self.ultimas_configs[chave] = val
        self._persistir_preferencias()

    def _persistir_preferencias(self):
        salvar_preferencias(
            {
                "caminho_planilha": self.var_planilha.get().strip(),
                "caminho_saida": self.var_saida.get().strip(),
                "ultima_pasta_vazios": self.ultima_pasta_vazios,
                "est_inicial": self.ultimas_configs["est_inicial"],
                "est_final": self.ultimas_configs["est_final"],
                "rg": self.ultimas_configs["rg"],
                "turno": self.ultimas_configs["turno"],
                "equipe": self.ultimas_configs["equipe"],
                "toneladas": self.ultimas_configs["toneladas"],
                "modo_salvamento": self.var_modo_salvamento.get(),
                "replicar_dia": self.var_replicar_dia.get(),
                "backup_auto": self.var_backup_auto.get(),
            }
        )
        self._atualizar_tiles_arquivos()

    def _configurar_navegacao_e_selecao(self):
        self.campos_manuais = [
            ("est_inicial", self.var_est_ini, self.ent_est_ini),
            ("est_final", self.var_est_fim, self.ent_est_fim),
            ("rg", self.var_rg, self.ent_rg),
            ("toneladas", self.var_toneladas, self.ent_toneladas),
            ("turno", self.var_turno, self.cmb_turno),
            ("equipe", self.var_equipe, self.cmb_equipe),
        ]

        for tecla in ("<Return>", "<KP_Enter>"):
            self.tree.bind(
                tecla, lambda _e: self._focar_campo(self.campos_manuais[0][2])
            )

        for idx, (chave, var, widget) in enumerate(self.campos_manuais):
            widget.bind("<Button-1>", self._ao_clicar_campo, add="+")
            widget.bind(
                "<FocusIn>",
                lambda _e, w=widget: (
                    self._destacar_borda(w, True),
                    self.root.after_idle(lambda ww=w: self._selecionar_tudo(ww)),
                ),
                add="+",
            )
            widget.bind(
                "<FocusOut>",
                lambda _e, w=widget, k=chave, v=var: (
                    self._destacar_borda(w, False),
                    self._memorizar_campo_atual(k, v),
                ),
                add="+",
            )
            if isinstance(widget, ttk.Combobox):
                widget.bind(
                    "<<ComboboxSelected>>",
                    lambda _e, k=chave, v=var: self._memorizar_campo_atual(k, v),
                    add="+",
                )

            if idx < len(self.campos_manuais) - 1:
                proximo = self.campos_manuais[idx + 1][2]
                for tecla in ("<Return>", "<KP_Enter>"):
                    widget.bind(
                        tecla,
                        lambda _e, k=chave, v=var, nxt=proximo: (
                            self._memorizar_campo_atual(k, v),
                            self._focar_campo(nxt),
                        )[1],
                    )
            else:
                for tecla in ("<Return>", "<KP_Enter>"):
                    widget.bind(
                        tecla,
                        lambda _e, k=chave, v=var: (
                            self._memorizar_campo_atual(k, v),
                            self._ao_enter_ultimo_campo(),
                        )[1],
                    )

        for tecla in ("<Return>", "<KP_Enter>"):
            self.btn_adicionar_lote.bind(
                tecla, lambda _e: (self._adicionar_lotes_marcados(), "break")[1]
            )

    def _ao_enter_ultimo_campo(self):
        if self.lotes and len(self.tree.selection()) == 1:
            idx = self._aplicar_selecionado(marcar_auto=True)
            if idx is None:
                return "break"
        self.btn_adicionar_lote.focus_set()
        return "break"

    # ----------------------------------------------------------------------
    # Modo de salvamento (Cópia vs. Salvar direto na própria planilha)
    # ----------------------------------------------------------------------

    def _sugerir_caminho_copia(self, caminho_origem: str) -> str:
        if not caminho_origem:
            return ""
        base, ext = os.path.splitext(caminho_origem)
        if base.endswith("_PREENCHIDA"):
            return caminho_origem
        return f"{base}_PREENCHIDA{ext}"

    def _alternar_ou_editar_destino(self):
        if self.var_modo_salvamento.get() == "copia":
            self._escolher_saida()
        else:
            self._selecionar_modo_salvamento("copia")

    def _selecionar_modo_salvamento(self, modo: str):
        if self.var_modo_salvamento.get() == modo:
            return
        self.var_modo_salvamento.set(modo)
        self.copia_ja_criada = False
        self._atualizar_estado_modo_salvamento()
        self._persistir_preferencias()
        if os.path.isfile(self.var_planilha.get().strip()) and os.path.isfile(
            self.var_vazios.get().strip()
        ):
            self._carregar_lotes(silencioso=True)

    def _atualizar_estado_modo_salvamento(self):
        modo = self.var_modo_salvamento.get()
        origem = self.var_planilha.get().strip()
        self.chk_backup.pack_forget()
        self.btn_alterar_copia.pack_forget()

        if modo == "copia":
            self.btn_modo_copia.configure(bg=TEMA["azul"], fg="#FFFFFF")
            self.btn_modo_salvar.configure(bg=TEMA["bg"], fg=TEMA["texto_suave"])
            self.btn_alterar_copia.pack(fill="x")
            if origem and (
                not self.var_saida.get().strip()
                or os.path.abspath(self.var_saida.get().strip()) == os.path.abspath(origem)
            ):
                self.var_saida.set(self._sugerir_caminho_copia(origem))
        else:
            self.btn_modo_salvar.configure(bg=TEMA["azul"], fg="#FFFFFF")
            self.btn_modo_copia.configure(bg=TEMA["bg"], fg=TEMA["texto_suave"])
            self.chk_backup.pack(side="left", fill="both", expand=True)
            self.var_saida.set(origem)

        self._atualizar_tiles_arquivos()

    def _obter_caminhos_ativos(self) -> tuple[str, str]:
        origem = self.var_planilha.get().strip()
        if self.var_modo_salvamento.get() == "salvar":
            return origem, origem
        copia = self.var_saida.get().strip()
        if self.copia_ja_criada and os.path.isfile(copia):
            return copia, copia
        return origem, copia

    # ----------------------------------------------------------------------
    # Seleção de arquivos e carregamento dos lotes (preserva rascunhos/marcações)
    # ----------------------------------------------------------------------

    def _escolher_planilha(self):
        atual = self.var_planilha.get().strip()
        pasta_ini = os.path.dirname(atual) if atual and os.path.isdir(os.path.dirname(atual)) else None
        caminho = filedialog.askopenfilename(
            title="Selecione a planilha CORPO DE PROVA (será memorizada)",
            initialdir=pasta_ini,
            filetypes=[("Planilhas Excel", "*.xlsx")],
        )
        if caminho:
            self.var_planilha.set(caminho)
            self.copia_ja_criada = False
            if self.var_modo_salvamento.get() == "copia":
                self.var_saida.set(self._sugerir_caminho_copia(caminho))
            else:
                self.var_saida.set(caminho)
            self._persistir_preferencias()
            self._atualizar_estado_modo_salvamento()
            self._append_log(f"[MEMÓRIA] Planilha Corpo de Prova salva: {caminho}")
            if os.path.isfile(self.var_vazios.get().strip()):
                self._carregar_lotes()
            else:
                self.var_status_rodape.set(
                    "Planilha Corpo de Prova memorizada! Agora selecione a planilha de ensaios / vazios."
                )

    def _escolher_vazios(self):
        pasta_ini = (
            self.ultima_pasta_vazios
            if self.ultima_pasta_vazios and os.path.isdir(self.ultima_pasta_vazios)
            else None
        )
        caminho = filedialog.askopenfilename(
            title="Selecione a planilha de ensaios / VAZIOS CP",
            initialdir=pasta_ini,
            filetypes=[
                ("Planilhas e CSV", "*.xlsx *.xlsm *.csv *.xls"),
                ("Planilhas Excel", "*.xlsx *.xlsm"),
                ("Arquivos CSV", "*.csv"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if caminho:
            self.var_vazios.set(caminho)
            self.ultima_pasta_vazios = os.path.dirname(caminho)
            self._persistir_preferencias()
            self._atualizar_tiles_arquivos()
            if os.path.isfile(self.var_planilha.get().strip()):
                self._carregar_lotes()
            else:
                self._carregar_previa_somente_vazios(caminho)

    def _escolher_saida(self):
        atual = self.var_saida.get().strip() or self.var_planilha.get().strip()
        pasta_ini = os.path.dirname(atual) if atual and os.path.isdir(os.path.dirname(atual)) else None
        caminho = filedialog.asksaveasfilename(
            title="Salvar cópia da planilha preenchida",
            initialdir=pasta_ini,
            defaultextension=".xlsx",
            filetypes=[("Planilhas Excel", "*.xlsx")],
        )
        if caminho:
            self.var_saida.set(caminho)
            self.copia_ja_criada = False
            self._persistir_preferencias()
            self._atualizar_tiles_arquivos()

    def _carregar_lotes(self, silencioso: bool = False):
        planilha_leitura, _ = self._obter_caminhos_ativos()
        vazios = self.var_vazios.get().strip()
        if not planilha_leitura or not os.path.isfile(planilha_leitura):
            if vazios and os.path.isfile(vazios):
                self._carregar_previa_somente_vazios(vazios)
                return
            if not silencioso:
                messagebox.showwarning("Aviso", "Selecione a planilha CORPO DE PROVA.")
            return
        if not vazios or not os.path.isfile(vazios):
            if not silencioso:
                messagebox.showwarning("Aviso", "Selecione a planilha de ensaios / CPs.")
            return

        self.btn_carregar.set_enabled(False, "Lendo...")
        self.progress.start(12)
        self.var_status_rodape.set("Analisando aba DADOS, separando lotes e listando todos os CPs...")

        rascunhos = {}
        marcados_salvos = set()
        juncoes_salvas = []
        for l in self.lotes:
            chave_cps = tuple(l["cps"])
            if l.get("eh_juncao"):
                juncoes_salvas.append(dict(l))
            if l.get("marcado"):
                marcados_salvos.add(chave_cps)
            if any(
                [
                    l["est_inicial"] is not None,
                    l["est_final"] is not None,
                    l["rg"] is not None,
                    l["turno"],
                    l["equipe"],
                    l["toneladas"] is not None,
                ]
            ):
                rascunhos[chave_cps] = (
                    l["est_inicial"],
                    l["est_final"],
                    l["rg"],
                    l["turno"],
                    l["equipe"],
                    l["toneladas"],
                )

        def tarefa():
            try:
                info = inspecionar_lotes_pendentes(planilha_leitura, vazios)

                cps_abertos = {cp for l in info["lotes"] for cp in l["cps"]}
                cps_consumidos_juncao = set()
                juncoes_validas = []
                for j in juncoes_salvas:
                    cps_j = set(j["cps"])
                    if cps_j and cps_j.issubset(cps_abertos) and not (cps_j & cps_consumidos_juncao):
                        juncoes_validas.append(j)
                        cps_consumidos_juncao.update(cps_j)

                if juncoes_validas:
                    lotes_restantes = [
                        l for l in info["lotes"] if not (set(l["cps"]) & cps_consumidos_juncao)
                    ]
                    lotes_finais = lotes_restantes + juncoes_validas
                    lotes_finais.sort(key=lambda l: (l["data_exec"], l["cps"][0]))
                    info["lotes"] = lotes_finais

                for l in info["lotes"]:
                    chave_cps = tuple(l["cps"])
                    if chave_cps in rascunhos:
                        (
                            l["est_inicial"],
                            l["est_final"],
                            l["rg"],
                            l["turno"],
                            l["equipe"],
                            l["toneladas"],
                        ) = rascunhos[chave_cps]
                    if chave_cps in marcados_salvos:
                        l["marcado"] = True

                self.root.after(
                    0, lambda: self._preencher_tabela_lotes(info) if self._ui_ativa() else None
                )
            except Exception as exc:
                self.root.after(
                    0,
                    lambda e=exc: (
                        (
                            self.var_status_rodape.set(f"Erro ao carregar: {e}"),
                            self._append_log(f"[ERRO] {e}"),
                            messagebox.showerror("Erro ao carregar lotes", str(e)),
                        )
                        if self._ui_ativa()
                        else None
                    ),
                )
            finally:
                self.root.after(
                    0,
                    lambda: (
                        (
                            self.progress.stop(),
                            self.btn_carregar.set_enabled(True, "Atualizar"),
                        )
                        if self._ui_ativa()
                        else None
                    ),
                )

        threading.Thread(target=tarefa, daemon=True).start()

    def _preencher_tabela_lotes(self, info: dict):
        self.lotes = info["lotes"]
        self.todos_cps_vazios = info.get("todos_cps", [])
        self.ultimo_rg = info["ultimo_rg"]
        self.cmb_equipe["values"] = info["equipes"]
        self.cmb_turno["values"] = info["turnos"]

        self.var_kpi_cps_resumo.set(f"{info['total_pendentes']} pend. • {info['total_ja_preenchidos']} lanç.")
        self.var_kpi_rg.set(str(self.ultimo_rg) if self.ultimo_rg else "—")
        self.btn_prox_rg.configure(text=f"+1 ({self.ultimo_rg + 1})" if self.ultimo_rg else "+1")

        self._atualizar_opcoes_datas()
        indices_vis = self._indices_lotes_visiveis()
        self._redesenhar_treeview(selecionar_idx=indices_vis[0] if indices_vis else None)
        if not indices_vis:
            self._cps_destaque_lote = set()
            self._redesenhar_tabela_cps_vazios()
        self._atualizar_resumo_marcados()

        meta_l = info.get("meta_leitura") or {}
        if meta_l:
            extras_txt = (
                f" | Auto: {', '.join(meta_l['extras_auto'])}"
                if meta_l.get("extras_auto")
                else ""
            )
            self._append_log(
                f"[LEITURA] Aba '{meta_l.get('aba', '?')}' "
                f"(cab. linha {meta_l.get('linha_cabecalho', '?')}) • "
                f"{len(self.todos_cps_vazios)} CPs na vazios{extras_txt}"
            )
            avisos = meta_l.get("avisos") or []
            for aviso in avisos[:8]:
                self._append_log(f"[AVISO] {aviso}")
            if len(avisos) > 8:
                self._append_log(f"[AVISO] ... e mais {len(avisos) - 8} aviso(s).")

        msg = (
            f"Lotes pendentes: {len(self.lotes)} ({info['total_pendentes']} CPs) • "
            f"Lançados: {info['total_ja_preenchidos']} • "
            f"Total na vazios: {len(self.todos_cps_vazios)} • Último RG: {self.ultimo_rg}"
        )
        self.var_status_rodape.set(msg)
        self._append_log(f"[LOTES] {msg}")

        if self.lotes:
            self._focar_campo(self.ent_est_ini)
        else:
            self._estilizar_banner("normal")
            self.var_lote_titulo.set("Tudo em dia — nenhum lote pendente!")
            self.var_lote_detalhe.set("Todos os CPs válidos já estão na aba DADOS.")

    def _redesenhar_treeview(self, selecionar_idx=None):
        self.tree.delete(*self.tree.get_children())
        for idx, lote in enumerate(self.lotes):
            if not self._lote_corresponde_data(lote):
                continue
            self.tree.insert(
                "",
                "end",
                iid=str(idx),
                tags=(self._tag_do_lote(idx, lote),),
                values=self._valores_linha_lote(lote),
            )
        self._atualizar_ui_filtro_data("lotes")
        children = self.tree.get_children()
        if selecionar_idx is not None and self.tree.exists(str(selecionar_idx)):
            self.tree.selection_set(str(selecionar_idx))
            self.tree.see(str(selecionar_idx))
            self._ao_selecionar_lote()
        elif selecionar_idx is not None and children:
            self.tree.selection_set(children[0])
            self.tree.see(children[0])
            self._ao_selecionar_lote()
        else:
            self._cps_destaque_lote = set()
            self._estilizar_banner("normal")
            if self.data_filtro_lotes is not None and self.lotes:
                self.var_lote_titulo.set(
                    f"Nenhum lote pendente no dia {self.data_filtro_lotes.strftime('%d/%m/%Y')}"
                )
                self.var_lote_detalhe.set("Clique em 'Todas' para ver os demais dias.")
            elif not self.lotes:
                self.var_lote_titulo.set("Nenhum lote selecionado")
                self.var_lote_detalhe.set("")
            self._atualizar_botoes_juncao()
            self._atualizar_resumo_marcados()
            self._redesenhar_tabela_cps_vazios()

    # ----------------------------------------------------------------------
    # Juntar Lotes Pequenos / Separar Junção / Dividir Lote
    # ----------------------------------------------------------------------

    def _atualizar_botoes_juncao(self):
        sel = self.tree.selection()
        if len(sel) >= 2:
            total_cps = sum(len(self.lotes[int(s)]["cps"]) for s in sel)
            self.btn_juntar_lotes.set_enabled(True, f"🔗 Juntar {len(sel)} ({total_cps})")
            self.btn_desfazer_juncao.set_enabled(False)
        elif len(sel) == 1:
            lote = self.lotes[int(sel[0])]
            self.btn_juntar_lotes.set_enabled(False, "🔗 Juntar")
            self.btn_desfazer_juncao.set_enabled(bool(lote.get("eh_juncao")))
        else:
            self.btn_juntar_lotes.set_enabled(False, "🔗 Juntar")
            self.btn_desfazer_juncao.set_enabled(False)

    def _juntar_lotes_selecionados(self) -> int | None:
        sel = self.tree.selection()
        if len(sel) < 2:
            messagebox.showinfo(
                "Juntar Lotes",
                "Segure Ctrl (ou Shift) e selecione 2 ou mais lotes na tabela para juntá-los sob o mesmo Nº RG.",
            )
            return None

        indices = sorted(int(s) for s in sel)
        selecionados = [self.lotes[i] for i in indices]
        total_cps = sum(len(lt["cps"]) for lt in selecionados)

        if total_cps > MAX_CPS_POR_LOTE:
            continuar = messagebox.askyesno(
                "Acima de 21 CPs",
                f"Os {len(selecionados)} lotes selecionados somam {total_cps} CPs "
                f"(acima do limite padrão de {MAX_CPS_POR_LOTE} CPs por RG).\n\n"
                f"Deseja juntar mesmo assim?",
            )
            if not continuar:
                return None

        lote_unido = juntar_lotes(selecionados)
        novos_lotes = [lt for i, lt in enumerate(self.lotes) if i not in indices]
        novos_lotes.append(lote_unido)
        novos_lotes.sort(key=lambda l: (l["data_exec"], l["cps"][0]))

        self.lotes = novos_lotes
        novo_idx = self.lotes.index(lote_unido)

        self._append_log(
            f"[LOTES] Junção criada: {len(selecionados)} lotes unidos em 1 registro -> "
            f"CPs {formatar_faixa_cps(lote_unido['cps'])} ({total_cps} CPs)"
        )
        self._redesenhar_treeview(selecionar_idx=novo_idx)
        self._focar_campo(self.ent_est_ini)
        return novo_idx

    def _desfazer_juncao(self):
        sel = self.tree.selection()
        if len(sel) != 1:
            return
        idx = int(sel[0])
        lote = self.lotes[idx]
        if not lote.get("eh_juncao") or not lote.get("origem_lotes"):
            messagebox.showinfo("Separar Junção", "Este lote não é uma junção.")
            return

        marcado_pai = bool(lote.get("marcado", False))
        restaurados = [dict(o, eh_juncao=False, marcado=marcado_pai) for o in lote["origem_lotes"]]
        self.lotes[idx : idx + 1] = restaurados
        self.lotes.sort(key=lambda l: (l["data_exec"], l["cps"][0]))

        self._append_log(
            f"[LOTES] Junção desfeita: restaurados {len(restaurados)} lotes individuais."
        )
        self._redesenhar_treeview(selecionar_idx=min(idx, len(self.lotes) - 1))

    # ----------------------------------------------------------------------
    # Edição do lote selecionado + sincronização com a tabela de CPs ao lado
    # ----------------------------------------------------------------------

    def _limpar_campos_formulario(self):
        self._carregando_form = True
        try:
            self.var_est_ini.set("")
            self.var_est_fim.set("")
            self.var_rg.set("")
            self.var_turno.set("")
            self.var_equipe.set("")
            self.var_toneladas.set("")
        finally:
            self._carregando_form = False
            self._form_sujo = False

    def _ao_selecionar_lote(self, _event=None):
        sel = self.tree.selection()
        self._atualizar_botoes_juncao()
        self._atualizar_resumo_marcados()

        if not sel:
            self._cps_destaque_lote = set()
            self._estilizar_banner("normal")
            self.var_lote_titulo.set("Nenhum lote selecionado")
            self.var_lote_detalhe.set("")
            self._redesenhar_tabela_cps_vazios()
            return

        if len(sel) > 1:
            indices = sorted(int(s) for s in sel)
            cps_sel = {cp for i in indices for cp in self.lotes[i]["cps"]}
            self._cps_destaque_lote = cps_sel
            self._estilizar_banner("multi")
            self.var_lote_titulo.set(f"{len(sel)} lotes selecionados ({len(cps_sel)} CPs)")
            self.var_lote_detalhe.set("Espaço marca ☑ • '🔗 Juntar' une no mesmo RG")
            self._redesenhar_tabela_cps_vazios(rolar_para_destaque=True)
            return

        idx = int(sel[0])
        lote = self.lotes[idx]
        self._cps_destaque_lote = set(lote["cps"])
        faixa_cps = formatar_faixa_cps(lote["cps"])
        if lote.get("eh_juncao"):
            qtd_orig = len(lote.get("origem_lotes", []))
            self._estilizar_banner("juncao")
            self.var_lote_titulo.set(
                f"🔗 JUNÇÃO ({qtd_orig}) • {formatar_data_lote(lote)} • CPs {faixa_cps} ({len(lote['cps'])})"
            )
        else:
            self._estilizar_banner("normal")
            self.var_lote_titulo.set(
                f"Lote {idx + 1}/{len(self.lotes)} • {formatar_data_lote(lote)} • CPs {faixa_cps} ({len(lote['cps'])})"
            )

        self.var_lote_detalhe.set(f"{lote['pista']} / {lote['faixa']} • {lote['traco']}")

        self._carregando_form = True
        try:
            self.var_est_ini.set(
                formatar_estaca_exibicao(lote["est_inicial"])
                if lote["est_inicial"] is not None
                else self.ultimas_configs["est_inicial"]
            )
            self.var_est_fim.set(
                formatar_estaca_exibicao(lote["est_final"])
                if lote["est_final"] is not None
                else self.ultimas_configs["est_final"]
            )
            self.var_rg.set(
                str(lote["rg"])
                if lote["rg"] is not None
                else self.ultimas_configs["rg"]
            )
            self.var_turno.set(
                lote["turno"] if lote["turno"] else self.ultimas_configs["turno"]
            )
            self.var_equipe.set(
                lote["equipe"] if lote["equipe"] else self.ultimas_configs["equipe"]
            )
            self.var_toneladas.set(
                formatar_toneladas_exibicao(lote["toneladas"])
                if lote["toneladas"] is not None
                else self.ultimas_configs["toneladas"]
            )
        finally:
            self._carregando_form = False
            self._form_sujo = False

        self._redesenhar_tabela_cps_vazios(rolar_para_destaque=True)

    def _sugerir_proximo_rg(self):
        rgs_tabela = [lt["rg"] for lt in self.lotes if lt.get("rg") is not None]
        base_rg = max([self.ultimo_rg] + rgs_tabela)
        prox = str(base_rg + 1)
        self.var_rg.set(prox)
        self.ultimas_configs["rg"] = prox
        self._persistir_preferencias()
        self._focar_campo(self.ent_rg)

    def _ler_formulario(self):
        est_ini = parse_estaca_usuario(self.var_est_ini.get())
        est_fim = parse_estaca_usuario(self.var_est_fim.get())
        rg = parse_rg_usuario(self.var_rg.get())
        turno = self.var_turno.get().strip().upper()
        equipe = self.var_equipe.get().strip().upper()
        toneladas = parse_toneladas_usuario(self.var_toneladas.get())
        return est_ini, est_fim, rg, turno, equipe, toneladas

    def _aplicar_selecionado(self, marcar_auto: bool = True):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Aviso", "Selecione 1 lote na tabela.")
            return None
        try:
            est_ini, est_fim, rg, turno, equipe, toneladas = self._ler_formulario()
        except ValueError as exc:
            messagebox.showerror("Valor inválido", str(exc))
            return None

        indices = sorted(int(s) for s in sel)
        if len(indices) > 1:
            aplicar_varios = messagebox.askyesno(
                "Aplicar em vários lotes",
                f"Você selecionou {len(indices)} lotes na tabela.\n\n"
                f"Deseja aplicar os dados do formulário e marcar ☑ todos os {len(indices)} lotes selecionados?",
                parent=self.root,
            )
            if not aplicar_varios:
                return None

        for idx in indices:
            self.lotes[idx]["est_inicial"] = est_ini
            self.lotes[idx]["est_final"] = est_fim
            self.lotes[idx]["rg"] = rg
            self.lotes[idx]["turno"] = turno
            self.lotes[idx]["equipe"] = equipe
            self.lotes[idx]["toneladas"] = toneladas
            if marcar_auto:
                self.lotes[idx]["marcado"] = True

        if est_ini is not None:
            self.ultimas_configs["est_inicial"] = formatar_estaca_exibicao(est_ini)
        if est_fim is not None:
            self.ultimas_configs["est_final"] = formatar_estaca_exibicao(est_fim)
        if rg is not None:
            self.ultimas_configs["rg"] = str(rg)
        if turno:
            self.ultimas_configs["turno"] = turno
        if equipe:
            self.ultimas_configs["equipe"] = equipe
        if toneladas is not None:
            self.ultimas_configs["toneladas"] = formatar_toneladas_exibicao(toneladas)
        self._persistir_preferencias()
        self._form_sujo = False

        for idx in indices:
            self._atualizar_linha_visual(idx)
        self._atualizar_resumo_marcados()
        return indices[0]

    def _limpar_selecionado(self):
        sel = self.tree.selection()
        if sel:
            for s in sel:
                idx = int(s)
                self.lotes[idx]["est_inicial"] = None
                self.lotes[idx]["est_final"] = None
                self.lotes[idx]["rg"] = None
                self.lotes[idx]["turno"] = ""
                self.lotes[idx]["equipe"] = ""
                self.lotes[idx]["toneladas"] = None
                self._atualizar_linha_visual(idx)
        self._limpar_campos_formulario()
        self._atualizar_resumo_marcados()
        self._focar_campo(self.ent_est_ini)

    def _dividir_lote(self):
        sel = self.tree.selection()
        if len(sel) != 1:
            messagebox.showinfo(
                "Dividir Lote", "Selecione exatamente 1 lote na tabela para dividir."
            )
            return
        idx = int(sel[0])
        lote = self.lotes[idx]
        cps = lote["cps"]
        if len(cps) < 2:
            messagebox.showinfo("Dividir Lote", "Este lote possui apenas 1 CP.")
            return

        cp_corte = simpledialog.askinteger(
            "Dividir Lote por CP",
            f"Lote atual: CPs {formatar_faixa_cps(cps)} ({len(cps)} CPs).\n\n"
            f"Informe o primeiro CP do NOVO lote (entre {cps[1]} e {cps[-1]}):",
            minvalue=cps[1],
            maxvalue=cps[-1],
            parent=self.root,
        )
        if cp_corte is None:
            return

        parte1 = [c for c in cps if c < cp_corte]
        parte2 = [c for c in cps if c >= cp_corte]
        if not parte1 or not parte2:
            messagebox.showwarning("Aviso", "Informe um CP válido dentro do lote.")
            return

        est_map = lote.get("estacas_por_cp") or {}
        marcado_orig = bool(lote.get("marcado", False))
        lote1 = dict(lote, cps=parte1, eh_juncao=False, marcado=marcado_orig)
        lote1.pop("origem_lotes", None)
        lote1["estacas_por_cp"] = {c: est_map[c] for c in parte1 if c in est_map}
        aplicar_estacas_lote(lote1)

        lote2 = dict(lote, cps=parte2, rg=None, toneladas=None, eh_juncao=False, marcado=marcado_orig)
        lote2.pop("origem_lotes", None)
        lote2["estacas_por_cp"] = {c: est_map[c] for c in parte2 if c in est_map}
        aplicar_estacas_lote(lote2)

        self.lotes[idx : idx + 1] = [lote1, lote2]
        self.lotes.sort(key=lambda l: (l["data_exec"], l["cps"][0]))
        self._redesenhar_treeview(selecionar_idx=idx)

    # ----------------------------------------------------------------------
    # Log colorido + Preenchimento em lote (todos os lotes marcados ☑)
    # ----------------------------------------------------------------------

    def _log(self, msg: str):
        self.root.after(0, lambda m=msg: self._append_log(m) if self._ui_ativa() else None)

    def _append_log(self, msg: str):
        tag = None
        if msg.startswith("[OK]") or msg.startswith("[SALVO]") or msg.startswith(">>>"):
            tag = "ok"
        elif (
            msg.startswith("[LOTES]")
            or msg.startswith("[LEITURA]")
            or msg.startswith("[MEMÓRIA]")
        ):
            tag = "info"
        elif msg.startswith("[AVISO]") or msg.startswith("[BACKUP]"):
            tag = "warn"
        elif msg.startswith("[ERRO]"):
            tag = "err"
        if tag:
            self.txt_log.insert(tk.END, msg + "\n", tag)
        else:
            self.txt_log.insert(tk.END, msg + "\n")
        self.txt_log.see(tk.END)

    def _adicionar_lotes_marcados(self):
        origem_original = self.var_planilha.get().strip()
        vazios = self.var_vazios.get().strip()
        modo = self.var_modo_salvamento.get()

        if not origem_original or not os.path.isfile(origem_original):
            messagebox.showwarning("Aviso", "Selecione a planilha CORPO DE PROVA.")
            return
        if not vazios or not os.path.isfile(vazios):
            messagebox.showwarning("Aviso", "Selecione a planilha de ensaios / CPs.")
            return

        planilha_leitura, caminho_saida = self._obter_caminhos_ativos()
        if not caminho_saida:
            messagebox.showwarning("Aviso", "Informe o caminho do arquivo de cópia.")
            return

        if modo == "copia" and os.path.abspath(origem_original) == os.path.abspath(caminho_saida):
            messagebox.showwarning(
                "Aviso",
                "No modo 'Criar cópia', informe um arquivo diferente do original\n"
                "ou selecione 'Salvar direto'.",
            )
            return

        if not self.lotes:
            messagebox.showinfo("Aviso", "Não há lotes pendentes para preencher.")
            return

        sel = self.tree.selection()

        if self._form_sujo and len(sel) == 1:
            if self._aplicar_selecionado(marcar_auto=False) is None:
                return

        lotes_alvo = [lt for lt in self.lotes if lt.get("marcado")]
        if lotes_alvo and self.data_filtro_lotes is not None:
            lotes_no_dia = [lt for lt in lotes_alvo if self._lote_corresponde_data(lt)]
            lotes_fora_dia = [lt for lt in lotes_alvo if not self._lote_corresponde_data(lt)]
            if lotes_fora_dia and lotes_no_dia:
                resp_dia = messagebox.askyesnocancel(
                    "Filtro por Data Ativo",
                    f"Há {len(lotes_no_dia)} lote(s) marcado(s) no dia {self.data_filtro_lotes.strftime('%d/%m/%Y')} "
                    f"e {len(lotes_fora_dia)} lote(s) marcado(s) em outras datas.\n\n"
                    f"SIM  -> Preencher APENAS o dia {self.data_filtro_lotes.strftime('%d/%m/%Y')}\n"
                    f"NÃO  -> Preencher TODOS os {len(lotes_alvo)} lotes marcados\n"
                    f"CANCELAR -> Voltar",
                    parent=self.root,
                )
                if resp_dia is None:
                    return
                if resp_dia:
                    lotes_alvo = lotes_no_dia
            elif lotes_fora_dia and not lotes_no_dia:
                resp_fora = messagebox.askyesno(
                    "Lotes Marcados em Outras Datas",
                    f"Não há lotes marcados no dia {self.data_filtro_lotes.strftime('%d/%m/%Y')}, "
                    f"mas existem {len(lotes_fora_dia)} lote(s) marcado(s) em outras datas.\n\n"
                    f"Deseja preencher esses {len(lotes_fora_dia)} lote(s) marcado(s)?",
                    parent=self.root,
                )
                if not resp_fora:
                    return

        if not lotes_alvo:
            if not sel:
                messagebox.showinfo(
                    "Nenhum lote marcado",
                    "Marque ☑ na primeira coluna os lotes que deseja adicionar na planilha "
                    "(ou selecione um lote na tabela).",
                )
                return
            if len(sel) == 1:
                idx = self._aplicar_selecionado(marcar_auto=False)
                if idx is None:
                    return
                lotes_alvo = [self.lotes[idx]]
            else:
                lotes_alvo = [self.lotes[int(s)] for s in sorted(sel, key=int)]

        sem_rg = [lt for lt in lotes_alvo if lt.get("rg") is None]
        if sem_rg:
            if len(lotes_alvo) == 1:
                faixa_unica = formatar_faixa_cps(lotes_alvo[0]["cps"])
                msg_rg = (
                    f"O lote CPs {faixa_unica} está sem Nº RG preenchido.\n"
                    f"Deseja preencher na planilha mesmo assim?"
                )
            else:
                msg_rg = (
                    f"{len(sem_rg)} de {len(lotes_alvo)} lote(s) marcado(s) estão sem Nº RG preenchido.\n"
                    f"Deseja preencher todos na planilha mesmo assim?"
                )
            if not messagebox.askyesno("Nº RG em branco", msg_rg, parent=self.root):
                self._focar_campo(self.ent_rg)
                return

        for lote in lotes_alvo:
            if lote.get("traco") == "16-19MM":
                faixa_lt = formatar_faixa_cps(lote["cps"])
                resp = messagebox.askyesnocancel(
                    "Código do Projeto 16-19",
                    f"O lote CPs {faixa_lt} veio como 16-19MM sem código (804 ou 889).\n\n"
                    f"SIM  -> 16-19: NEOVIA-804\n"
                    f"NÃO  -> 16-19: NEOVIA-889\n"
                    f"CANCELAR -> abortar lançamento",
                    parent=self.root,
                )
                if resp is None:
                    return
                cod_esc = "804" if resp else "889"
                lote["traco"] = PRODUTO_MAP[cod_esc][0]
                lote["projeto_forcado"] = PRODUTO_MAP[cod_esc][1]
                if lote in self.lotes:
                    self._atualizar_linha_visual(self.lotes.index(lote))

        cps_todos = set()
        extras_por_cp = {}
        linhas_log_lotes = []

        for lote in lotes_alvo:
            cps_lote = list(lote["cps"])
            ultimo_cp_lote = cps_lote[-1]
            for cp in cps_lote:
                cps_todos.add(cp)
                extras_por_cp[cp] = {
                    "est_inicial": lote["est_inicial"],
                    "est_final": lote["est_final"],
                    "rg": lote["rg"],
                    "turno": lote["turno"],
                    "equipe": lote["equipe"],
                    "toneladas": lote["toneladas"] if cp == ultimo_cp_lote else None,
                    "traco": lote["traco"] if lote.get("projeto_forcado") else None,
                    "projeto": lote.get("projeto_forcado"),
                }
            ton_str = (
                formatar_toneladas_exibicao(lote["toneladas"])
                if lote["toneladas"] is not None
                else "-"
            )
            tipo_tag = "JUNÇÃO" if lote.get("eh_juncao") else "LOTE"
            linhas_log_lotes.append(
                f"[{tipo_tag}] {formatar_data_lote(lote)} | "
                f"CPs {formatar_faixa_cps(cps_lote)} ({len(cps_lote)} CPs) | "
                f"RG: {lote['rg'] or '-'} | Turno: {lote['turno'] or '-'} | "
                f"Equipe: {lote['equipe'] or '-'} | Ton: {ton_str}"
            )

        replicar_dia = self.var_replicar_dia.get()

        if modo == "salvar" and self.var_backup_auto.get():
            abs_saida = os.path.abspath(caminho_saida)
            if abs_saida not in self.backup_criado_para and os.path.isfile(caminho_saida):
                base, ext = os.path.splitext(caminho_saida)
                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                arq_bak = f"{base}_BACKUP_{ts}{ext}"
                shutil.copy2(caminho_saida, arq_bak)
                self.backup_criado_para.add(abs_saida)
                self._append_log(f"[BACKUP] Cópia de segurança criada: {arq_bak}")

        qtd_lotes = len(lotes_alvo)
        qtd_cps = len(cps_todos)
        self.btn_adicionar_lote.set_enabled(
            False, f"PREENCHENDO {qtd_lotes} LOTE(S)..."
        )
        self.btn_carregar.set_enabled(False)
        self.btn_juntar_lotes.set_enabled(False)
        self.btn_desfazer_juncao.set_enabled(False)
        self.progress.start(10)
        self.var_status_rodape.set(
            f"Gravando {qtd_lotes} lote(s) ({qtd_cps} CPs) na planilha..."
        )

        def tarefa():
            try:
                modo_txt = "CÓPIA" if modo == "copia" else "SALVAR DIRETO"
                self._log(
                    f">>> [{modo_txt}] Iniciando preenchimento de {qtd_lotes} lote(s) ({qtd_cps} CPs):"
                )
                for linha_lt in linhas_log_lotes:
                    self._log(f"    • {linha_lt}")

                resumo = preencher_planilha(
                    planilha_leitura,
                    vazios,
                    caminho_saida,
                    cps_permitidos=cps_todos,
                    extras_por_cp=extras_por_cp,
                    replicar_segmento_dia=replicar_dia,
                    log_fn=self._log,
                )

                def apos_sucesso():
                    if not self._ui_ativa():
                        return
                    self.progress.stop()
                    if modo == "copia":
                        self.copia_ja_criada = True
                    for lt in self.lotes:
                        if set(lt["cps"]).issubset(cps_todos):
                            lt["marcado"] = False
                    self.btn_adicionar_lote.set_enabled(True, self._texto_botao_principal())
                    self.btn_carregar.set_enabled(True, "Atualizar")

                    faixa_geral = formatar_faixa_cps(resumo["preenchidos"])
                    messagebox.showinfo(
                        "Planilha Preenchida",
                        f"{qtd_lotes} lote(s) gravado(s) com sucesso!\n\n"
                        f"Modo: {'Cópia da planilha' if modo == 'copia' else 'Salvo na própria planilha'}\n"
                        f"CPs preenchidos: {len(resumo['preenchidos'])}"
                        + (f" ({faixa_geral})" if faixa_geral else "")
                        + f"\nCPs já existentes ignorados: {len(resumo['ignorados'])}\n"
                        f"Tempo: {resumo['tempo_s']:.2f}s\n\n"
                        f"Arquivo:\n{resumo['saida']}",
                    )
                    self._carregar_lotes(silencioso=True)

                self.root.after(0, apos_sucesso)
            except Exception as exc:
                self._log(f"[ERRO] {exc}")
                self.root.after(
                    0,
                    lambda e=exc: (
                        (
                            self.progress.stop(),
                            self.btn_adicionar_lote.set_enabled(True, self._texto_botao_principal()),
                            self.btn_carregar.set_enabled(True, "Atualizar"),
                            self._atualizar_botoes_juncao(),
                            self.var_status_rodape.set(f"Erro: {e}"),
                            messagebox.showerror("Erro ao preencher planilha", str(e)),
                        )
                        if self._ui_ativa()
                        else None
                    ),
                )

        threading.Thread(target=tarefa, daemon=True).start()


def iniciar(root, voltar_menu_callback=None):
    """Ponto de entrada integrado chamado pela Central Modular."""
    app = AppPreenchimentoCP(root, voltar_menu_callback=voltar_menu_callback)
    root._modulo_ativo = app
    return app


def main():
    if sys.platform == "win32":
        with suppress(Exception):
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)

    root = tk.Tk()
    iniciar(root)
    root.mainloop()


if __name__ == "__main__":
    main()