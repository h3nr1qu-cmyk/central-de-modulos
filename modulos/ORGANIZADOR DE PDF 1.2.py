from __future__ import annotations

import ctypes
import json
import math
import os
import subprocess
import sys
import uuid
from pathlib import Path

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
# VERIFICAÇÃO AUTOMÁTICA DE DEPENDÊNCIAS (PyMuPDF + PySide6)
# =============================================================================
BIBLIOTECAS_OBRIGATORIAS = (
    ("fitz", "PyMuPDF"),
    ("PySide6", "PySide6"),
)


def _verificar_dependencias() -> bool:
    faltando = []
    for modulo, pacote in BIBLIOTECAS_OBRIGATORIAS:
        try:
            __import__(modulo)
        except Exception:
            faltando.append(pacote)

    if not faltando:
        return True

    import tkinter as tk
    from tkinter import messagebox

    raiz_tmp = tk.Tk()
    raiz_tmp.withdraw()
    lista_str = ", ".join(faltando)
    instalar = messagebox.askyesno(
        "Bibliotecas faltando",
        f"Para abrir '{MODULO_INFO['nome']}', faltam estas bibliotecas no Python:\n\n"
        f"  {lista_str}\n\n"
        f"Python em uso:\n  {sys.executable}\n\n"
        f"Deseja instalar automaticamente agora?",
    )
    if not instalar:
        raiz_tmp.destroy()
        return False

    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", *faltando])
        messagebox.showinfo("Instalado", "Bibliotecas instaladas com sucesso! A ferramenta vai abrir agora.")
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


if not _verificar_dependencias():
    sys.exit(1)

import fitz  # PyMuPDF
from PySide6.QtCore import QPoint, QRect, QSize, Qt, QTimer, Signal
from PySide6.QtGui import (
    QAction,
    QColor,
    QImage,
    QKeySequence,
    QPageLayout,
    QPainter,
    QPen,
    QPixmap,
    QShortcut,
    QTransform,
)
from PySide6.QtPrintSupport import QPrintDialog, QPrinter, QPrinterInfo
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QButtonGroup,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMenu,
    QMessageBox,
    QProgressDialog,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QSlider,
    QSpinBox,
    QStyle,
    QStyledItemDelegate,
    QVBoxLayout,
    QWidget,
)

# =============================================================================
# INTEGRAÇÃO LEVE COM A CENTRAL (USUÁRIO LOGADO + BARRA ESCURA WINDOWS)
# =============================================================================
def obter_usuario_central() -> str:
    """Lê o usuário conectado na Central via variável de ambiente ou _usuario_ativo.json."""
    nome = os.environ.get("CENTRAL_USUARIO_NOME", "").strip()
    if nome:
        return nome
    try:
        pasta_mod = Path(__file__).resolve().parent
        arq_sessao = pasta_mod / "_usuario_ativo.json"
        if arq_sessao.is_file():
            dados = json.loads(arq_sessao.read_text(encoding="utf-8"))
            if isinstance(dados, dict):
                return str(dados.get("nome_completo") or "").strip()
    except Exception:
        pass
    return ""


def aplicar_barra_titulo_escura_qt(janela: QWidget):
    """Ativa a barra de título escura no Windows 10/11 para janelas Qt."""
    if sys.platform != "win32":
        return
    try:
        hwnd = int(janela.winId())
        valor = ctypes.c_int(1)
        for attr in (20, 19):
            if ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, attr, ctypes.byref(valor), ctypes.sizeof(valor)
            ) == 0:
                break
    except Exception:
        pass


# Roles internos para armazenar metadados de cada página
ROLE_DOC_ID = Qt.UserRole + 1
ROLE_PAGE_IDX = Qt.UserRole + 2
ROLE_ROTATION = Qt.UserRole + 3
ROLE_SOURCE = Qt.UserRole + 4
ROLE_THUMB_PIXMAP = Qt.UserRole + 5

ESTILO_APP = """
QMainWindow, QDialog {
    background-color: #0b1120;
    color: #e2e8f0;
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 13px;
}
QWidget#barraTopo, QWidget#barraRodape {
    background-color: #111827;
    border-bottom: 1px solid #1e293b;
}
QWidget#barraRodape {
    border-bottom: none;
    border-top: 1px solid #1e293b;
}
QFrame#painelCard {
    background-color: #111827;
    border: 1px solid #1e293b;
    border-radius: 0px;
}
QPushButton {
    background-color: #1e293b;
    color: #f1f5f9;
    border: 1px solid #334155;
    border-radius: 0px;
    padding: 7px 13px;
    font-weight: 600;
}
QPushButton:hover {
    background-color: #283548;
    border-color: #3b82f6;
}
QPushButton:pressed {
    background-color: #1d4ed8;
}
QPushButton:disabled {
    background-color: #0f172a;
    color: #475569;
    border-color: #1e293b;
}
QPushButton#btnPrimario {
    background-color: #2563eb;
    border-color: #3b82f6;
    color: #ffffff;
}
QPushButton#btnPrimario:hover {
    background-color: #1d4ed8;
}
QPushButton#btnSalvar {
    background-color: #0f766e;
    border-color: #14b8a6;
    color: #ffffff;
}
QPushButton#btnSalvar:hover {
    background-color: #0d9488;
}
QPushButton#btnImprimir {
    background-color: #1e40af;
    border-color: #60a5fa;
    color: #ffffff;
}
QPushButton#btnImprimir:hover {
    background-color: #1d4ed8;
}
QPushButton#btnPerigo {
    background-color: #7f1d1d;
    border-color: #b91c1c;
    color: #fecaca;
}
QPushButton#btnPerigo:hover {
    background-color: #991b1b;
}
QComboBox, QSpinBox, QLineEdit {
    background-color: #0f172a;
    color: #f1f5f9;
    border: 1px solid #334155;
    border-radius: 0px;
    padding: 6px 10px;
}
QComboBox:focus, QSpinBox:focus, QLineEdit:focus {
    border-color: #3b82f6;
}
QComboBox QAbstractItemView {
    background-color: #111827;
    color: #f1f5f9;
    border: 1px solid #334155;
    selection-background-color: #2563eb;
}
QRadioButton {
    color: #e2e8f0;
    spacing: 6px;
}
QRadioButton::indicator {
    width: 15px;
    height: 15px;
    border-radius: 8px;
    border: 2px solid #475569;
    background-color: #0f172a;
}
QRadioButton::indicator:checked {
    border-color: #3b82f6;
    background-color: #2563eb;
}
QListWidget {
    background-color: #0b1120;
    border: none;
    outline: none;
    padding: 10px;
}
QMenu {
    background-color: #111827;
    color: #f1f5f9;
    border: 1px solid #334155;
    padding: 4px;
}
QMenu::item {
    padding: 6px 20px;
    border-radius: 0px;
}
QMenu::item:selected {
    background-color: #2563eb;
}
QSlider::groove:horizontal {
    height: 4px;
    background: #1e293b;
}
QSlider::handle:horizontal {
    background: #3b82f6;
    width: 12px;
    height: 14px;
    margin: -5px 0;
    border-radius: 0px;
}
QScrollBar:vertical {
    background: #0b1120;
    width: 11px;
    margin: 0px;
}
QScrollBar::handle:vertical {
    background: #334155;
    min-height: 36px;
    border-radius: 0px;
}
QScrollBar::handle:vertical:hover {
    background: #475569;
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0px;
}
QScrollBar:horizontal {
    background: #0b1120;
    height: 11px;
    margin: 0px;
}
QScrollBar::handle:horizontal {
    background: #334155;
    min-width: 36px;
    border-radius: 0px;
}
QScrollBar::handle:horizontal:hover {
    background: #475569;
}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {
    width: 0px;
}
QLabel#textoAjuda {
    color: #94a3b8;
    font-size: 12px;
}
QLabel#tituloSecao {
    color: #93c5fd;
    font-weight: 700;
    font-size: 12px;
    letter-spacing: 0.5px;
}
"""


def criar_atalho(atalhos_lista: list, sequencia, parent, callback):
    """Cria um QShortcut seguro, mantendo referência e contexto correto de janela."""
    sc = QShortcut(QKeySequence(sequencia), parent)
    sc.setContext(Qt.WindowShortcut)
    sc.activated.connect(callback)
    atalhos_lista.append(sc)
    return sc


class ControladorRolagemSuave:
    """Interpola a rolagem da roda do mouse a ~60 FPS, evitando saltos secos e glitches."""

    def __init__(self, scrollbar, parent=None, passo_por_clique: int = 115):
        self.bar = scrollbar
        self.passo_por_clique = passo_por_clique
        self.alvo = float(scrollbar.value())
        self.timer = QTimer(parent)
        self.timer.setInterval(15)
        self.timer.timeout.connect(self._avancar)
        self.bar.sliderPressed.connect(self.parar)
        self.bar.rangeChanged.connect(self._ajustar_limites)

    def parar(self):
        self.timer.stop()
        self.alvo = float(self.bar.value())

    def _ajustar_limites(self, minimo: int, maximo: int):
        self.alvo = max(float(minimo), min(float(maximo), self.alvo))

    def processar_wheel(self, event) -> bool:
        pixel_y = event.pixelDelta().y()
        if pixel_y != 0:
            self.parar()
            self.bar.setValue(self.bar.value() - pixel_y)
            return True

        angle_y = event.angleDelta().y()
        if angle_y == 0:
            return False

        if not self.timer.isActive():
            self.alvo = float(self.bar.value())

        deslocamento = -(angle_y / 120.0) * self.passo_por_clique
        self.alvo = max(
            float(self.bar.minimum()),
            min(float(self.bar.maximum()), self.alvo + deslocamento),
        )
        if not self.timer.isActive():
            self.timer.start()
        return True

    def _avancar(self):
        atual = self.bar.value()
        diff = self.alvo - atual
        if abs(diff) <= 1.0:
            self.bar.setValue(int(round(self.alvo)))
            self.timer.stop()
            return

        passo = diff * 0.28
        if diff > 0:
            novo = atual + max(1, int(math.ceil(passo)))
            novo = min(novo, int(round(self.alvo)))
        else:
            novo = atual + min(-1, int(math.floor(passo)))
            novo = max(novo, int(round(self.alvo)))

        self.bar.setValue(novo)


def renderizar_pagina_pixmap(
    doc: fitz.Document,
    page_idx: int,
    rotacao: int,
    largura_alvo: int,
    escala_cinza: bool = False,
    com_borda: bool = True,
) -> QPixmap:
    """Renderiza uma página do PDF em QPixmap já rotacionada."""
    pagina = doc[page_idx]
    rect = pagina.rect
    maior_lado = max(rect.width, rect.height, 1)
    escala = largura_alvo / maior_lado

    cs = fitz.csGRAY if escala_cinza else fitz.csRGB
    pix = pagina.get_pixmap(matrix=fitz.Matrix(escala, escala), colorspace=cs, alpha=False)
    fmt = QImage.Format_Grayscale8 if escala_cinza else QImage.Format_RGB888
    img = QImage(pix.samples, pix.width, pix.height, pix.stride, fmt).copy()
    qpix = QPixmap.fromImage(img)

    if rotacao % 360 != 0:
        qpix = qpix.transformed(QTransform().rotate(rotacao % 360), Qt.SmoothTransformation)

    if not com_borda:
        return qpix

    resultado = QPixmap(qpix.size())
    resultado.fill(Qt.white)
    painter = QPainter(resultado)
    painter.drawPixmap(0, 0, qpix)
    painter.setPen(QPen(QColor("#334155"), 1))
    painter.drawRect(0, 0, resultado.width() - 1, resultado.height() - 1)
    painter.end()
    return resultado


def renderizar_pagina_impressao(
    doc: fitz.Document,
    page_idx: int,
    rotacao: int,
    dpi: int,
    escala_cinza: bool,
) -> QImage:
    """Renderiza uma página em alta resolução (QImage) pronta para envio à impressora."""
    pagina = doc[page_idx]
    zoom = dpi / 72.0
    cs = fitz.csGRAY if escala_cinza else fitz.csRGB
    pix = pagina.get_pixmap(matrix=fitz.Matrix(zoom, zoom), colorspace=cs, alpha=False)
    fmt = QImage.Format_Grayscale8 if escala_cinza else QImage.Format_RGB888
    img = QImage(pix.samples, pix.width, pix.height, pix.stride, fmt).copy()

    if rotacao % 360 != 0:
        img = img.transformed(QTransform().rotate(rotacao % 360), Qt.SmoothTransformation)
    return img


def interpretar_intervalo_paginas(texto: str, total: int) -> list[int]:
    """Converte texto como '1-3, 5, 8-6' em índices 0-based respeitando a ordem digitada."""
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


class DelegadoMiniatura(QStyledItemDelegate):
    """Desenha cada card com cantos quadrados e a página perfeitamente centralizada."""

    def __init__(self, tamanho_inicial: int = 175, parent=None):
        super().__init__(parent)
        self.tamanho = tamanho_inicial

    def definir_tamanho(self, tamanho: int):
        self.tamanho = tamanho

    def tamanho_celula(self) -> QSize:
        largura = self.tamanho + 32
        altura = int(self.tamanho * 1.28) + 52
        return QSize(largura, altura)

    def sizeHint(self, option, index) -> QSize:
        return self.tamanho_celula()

    def paint(self, painter: QPainter, option, index):
        painter.save()
        painter.setRenderHint(QPainter.SmoothPixmapTransform, True)

        selecionado = bool(option.state & QStyle.State_Selected)
        hover = bool(option.state & QStyle.State_MouseOver)

        card = option.rect.adjusted(5, 5, -5, -5)

        if selecionado:
            cor_fundo = QColor("#172554")
            cor_borda = QColor("#3b82f6")
            cor_texto = QColor("#ffffff")
        elif hover:
            cor_fundo = QColor("#172033")
            cor_borda = QColor("#475569")
            cor_texto = QColor("#f1f5f9")
        else:
            cor_fundo = QColor("#111827")
            cor_borda = QColor("#1e293b")
            cor_texto = QColor("#cbd5e1")

        painter.fillRect(card, cor_fundo)
        painter.setPen(QPen(cor_borda, 2))
        painter.drawRect(card.adjusted(1, 1, -1, -1))

        area_img = card.adjusted(10, 10, -10, -32)
        pix = index.data(ROLE_THUMB_PIXMAP)

        if isinstance(pix, QPixmap) and not pix.isNull():
            escala = min(
                area_img.width() / max(pix.width(), 1),
                area_img.height() / max(pix.height(), 1),
            )
            w_dest = max(1, int(round(pix.width() * escala)))
            h_dest = max(1, int(round(pix.height() * escala)))
            x = area_img.x() + (area_img.width() - w_dest) // 2
            y = area_img.y() + (area_img.height() - h_dest) // 2

            rect_pag = QRect(x, y, w_dest, h_dest)
            painter.fillRect(rect_pag, Qt.white)
            painter.drawPixmap(rect_pag, pix)
            painter.setPen(QPen(QColor("#334155"), 1))
            painter.drawRect(rect_pag.adjusted(0, 0, -1, -1))

        area_txt = QRect(card.x() + 6, card.bottom() - 26, card.width() - 12, 22)
        painter.setPen(cor_texto)
        texto = index.data(Qt.DisplayRole) or ""
        painter.drawText(area_txt, Qt.AlignCenter, texto)

        painter.restore()


class GradePaginas(QListWidget):
    """Grade de miniaturas com rolagem suave por pixel, Ctrl+Scroll zoom e arrastar-e-soltar."""

    arquivos_soltos = Signal(list)
    antes_de_reordenar = Signal()
    ordem_alterada = Signal()
    zoom_solicitado = Signal(int)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.delegado = DelegadoMiniatura(175, self)
        self.setItemDelegate(self.delegado)

        self.setViewMode(QListWidget.IconMode)
        self.setFlow(QListWidget.LeftToRight)
        self.setWrapping(True)
        self.setResizeMode(QListWidget.Adjust)
        self.setMovement(QListWidget.Snap)
        self.setSpacing(0)
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setDragEnabled(True)
        self.setAcceptDrops(True)
        self.setDropIndicatorShown(True)
        self.setDragDropMode(QAbstractItemView.DragDrop)
        self.setDefaultDropAction(Qt.MoveAction)
        self.setMouseTracking(True)

        self.setUniformItemSizes(True)
        self.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.verticalScrollBar().setSingleStep(24)

        self.rolagem_suave = ControladorRolagemSuave(
            self.verticalScrollBar(), parent=self, passo_por_clique=130
        )

    def aplicar_zoom(self, tamanho: int):
        self.delegado.definir_tamanho(tamanho)
        celula = self.delegado.tamanho_celula()
        self.setGridSize(celula)
        for i in range(self.count()):
            self.item(i).setSizeHint(celula)
        self.doItemsLayout()

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            delta = event.angleDelta().y()
            if delta != 0:
                self.zoom_solicitado.emit(1 if delta > 0 else -1)
            event.accept()
            return

        if self.rolagem_suave.processar_wheel(event):
            event.accept()
            return
        super().wheelEvent(event)

    def _tem_pdfs(self, mime_data) -> bool:
        if not mime_data.hasUrls():
            return False
        return any(url.toLocalFile().lower().endswith(".pdf") for url in mime_data.urls())

    def dragEnterEvent(self, event):
        if self._tem_pdfs(event.mimeData()):
            event.acceptProposedAction()
        elif event.source() == self:
            event.setDropAction(Qt.MoveAction)
            event.accept()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if self._tem_pdfs(event.mimeData()):
            event.acceptProposedAction()
        elif event.source() == self:
            event.setDropAction(Qt.MoveAction)
            event.accept()
        else:
            event.ignore()

    def dropEvent(self, event):
        if self._tem_pdfs(event.mimeData()):
            caminhos = [
                url.toLocalFile()
                for url in event.mimeData().urls()
                if url.toLocalFile().lower().endswith(".pdf")
            ]
            if caminhos:
                self.arquivos_soltos.emit(caminhos)
            event.acceptProposedAction()
            return

        if event.source() == self:
            selecionados = self.selectedItems()
            if not selecionados:
                event.ignore()
                return

            pos = event.position().toPoint()
            item_alvo = self.itemAt(pos)
            inserir_depois = False

            if item_alvo is None:
                for i in range(self.count()):
                    it = self.item(i)
                    rect = self.visualItemRect(it)
                    if rect.top() <= pos.y() <= rect.bottom():
                        item_alvo = it
                        if pos.x() > rect.center().x():
                            inserir_depois = True
                        else:
                            inserir_depois = False
                            break
            else:
                rect = self.visualItemRect(item_alvo)
                inserir_depois = pos.x() > rect.center().x()

            if item_alvo in selecionados:
                event.setDropAction(Qt.IgnoreAction)
                event.accept()
                return

            self.antes_de_reordenar.emit()

            indices_sel = sorted(self.row(it) for it in selecionados)
            retirados = [self.takeItem(r) for r in reversed(indices_sel)]
            retirados.reverse()

            if item_alvo is None:
                pos_insercao = self.count()
            else:
                pos_insercao = self.row(item_alvo) + (1 if inserir_depois else 0)

            for offset, item in enumerate(retirados):
                self.insertItem(pos_insercao + offset, item)
                item.setSelected(True)

            self.setCurrentItem(retirados[0])
            self.ordem_alterada.emit()

            event.setDropAction(Qt.IgnoreAction)
            event.accept()
            return

        event.ignore()


class AreaVisualizacao(QScrollArea):
    """Área de visualização de página com Ctrl+Scroll zoom, rolagem suave e arrastar para mover."""

    zoom_solicitado = Signal(int, QPoint)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWidgetResizable(True)
        self.setAlignment(Qt.AlignCenter)
        self.setStyleSheet("QScrollArea { border: 1px solid #1e293b; background: #070b14; }")
        self.verticalScrollBar().setSingleStep(24)
        self.horizontalScrollBar().setSingleStep(24)

        self.rolagem_v = ControladorRolagemSuave(
            self.verticalScrollBar(), parent=self, passo_por_clique=120
        )
        self.rolagem_h = ControladorRolagemSuave(
            self.horizontalScrollBar(), parent=self, passo_por_clique=120
        )
        self._arrastando = False
        self._pos_anterior = QPoint()

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            delta = event.angleDelta().y()
            if delta != 0:
                self.zoom_solicitado.emit(1 if delta > 0 else -1, event.position().toPoint())
            event.accept()
            return

        if event.modifiers() & Qt.ShiftModifier:
            if self.rolagem_h.processar_wheel(event):
                event.accept()
                return

        if self.rolagem_v.processar_wheel(event):
            event.accept()
            return
        super().wheelEvent(event)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.rolagem_v.parar()
            self.rolagem_h.parar()
            self._arrastando = True
            self._pos_anterior = event.position().toPoint()
            self.viewport().setCursor(Qt.ClosedHandCursor)
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._arrastando:
            atual = event.position().toPoint()
            delta = atual - self._pos_anterior
            self._pos_anterior = atual
            self.horizontalScrollBar().setValue(self.horizontalScrollBar().value() - delta.x())
            self.verticalScrollBar().setValue(self.verticalScrollBar().value() - delta.y())
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton and self._arrastando:
            self._arrastando = False
            self.viewport().unsetCursor()
            event.accept()
            return
        super().mouseReleaseEvent(event)


class JanelaImpressao(QDialog):
    """Janela de impressão direta com seleção, manipulação rápida da fila e pré-visualização."""

    def __init__(self, principal: OrganizadorPDF, itens_preselecionados: list[QListWidgetItem] | None = None):
        super().__init__(principal)
        self.principal = principal
        self._atalhos = []
        self.todos_itens = principal._itens_ordenados(apenas_selecionados=False)
        self.selecionados_iniciais = (
            list(itens_preselecionados)
            if itens_preselecionados is not None
            else principal._itens_ordenados(apenas_selecionados=True)
        )
        self.fila_impressao: list[QListWidgetItem] = []
        self.idx_preview = 0
        self.printer = QPrinter(QPrinter.HighResolution)

        self.setWindowTitle("Imprimir Páginas")
        self.resize(900, 620)
        self._montar_interface()
        self._atualizar_fila()
        QTimer.singleShot(0, lambda: aplicar_barra_titulo_escura_qt(self))

    def _montar_interface(self):
        raiz = QHBoxLayout(self)
        raiz.setContentsMargins(14, 14, 14, 14)
        raiz.setSpacing(14)

        # ===== ESQUERDA: Pré-visualização + Manipulação da Fila =====
        card_prev = QFrame()
        card_prev.setObjectName("painelCard")
        col_esq = QVBoxLayout(card_prev)
        col_esq.setContentsMargins(12, 12, 12, 12)
        col_esq.setSpacing(10)

        topo_prev = QHBoxLayout()
        self.lbl_prev_info = QLabel("Pré-visualização")
        self.lbl_prev_info.setStyleSheet("font-weight: 600; color: #f8fafc;")
        topo_prev.addWidget(self.lbl_prev_info)
        topo_prev.addStretch()
        col_esq.addLayout(topo_prev)

        self.lbl_folha = QLabel("Nenhuma página na fila")
        self.lbl_folha.setAlignment(Qt.AlignCenter)
        self.lbl_folha.setMinimumSize(390, 460)
        self.lbl_folha.setStyleSheet(
            "background-color: #070b14; border: 1px solid #1e293b; color: #64748b;"
        )
        col_esq.addWidget(self.lbl_folha, 1)

        controles_prev = QHBoxLayout()
        controles_prev.setSpacing(6)

        self.btn_ant = QPushButton("◀")
        self.btn_ant.setFixedWidth(40)
        self.btn_ant.clicked.connect(lambda: self._navegar_preview(-1))

        self.btn_prox = QPushButton("▶")
        self.btn_prox.setFixedWidth(40)
        self.btn_prox.clicked.connect(lambda: self._navegar_preview(1))

        self.btn_girar_prev = QPushButton("↻ Girar 90°")
        self.btn_girar_prev.setToolTip("Girar página 90° (Ctrl+R)")
        self.btn_girar_prev.clicked.connect(self._girar_pagina_preview)

        self.btn_tirar_fila = QPushButton("Tirar da fila")
        self.btn_tirar_fila.setObjectName("btnPerigo")
        self.btn_tirar_fila.clicked.connect(self._remover_da_fila)

        controles_prev.addWidget(self.btn_ant)
        controles_prev.addWidget(self.btn_prox)
        controles_prev.addStretch()
        controles_prev.addWidget(self.btn_girar_prev)
        controles_prev.addWidget(self.btn_tirar_fila)
        col_esq.addLayout(controles_prev)

        raiz.addWidget(card_prev, 5)

        # ===== DIREITA: Impressora, Seleção de Páginas e Ajustes =====
        card_cfg = QFrame()
        card_cfg.setObjectName("painelCard")
        col_dir = QVBoxLayout(card_cfg)
        col_dir.setContentsMargins(16, 14, 16, 14)
        col_dir.setSpacing(12)

        lbl_imp = QLabel("IMPRESSORA")
        lbl_imp.setObjectName("tituloSecao")
        col_dir.addWidget(lbl_imp)

        self.combo_impressora = QComboBox()
        impressoras = QPrinterInfo.availablePrinterNames()
        padrao = QPrinterInfo.defaultPrinterName()
        if impressoras:
            self.combo_impressora.addItems(impressoras)
            if padrao in impressoras:
                self.combo_impressora.setCurrentText(padrao)
        else:
            self.combo_impressora.addItem("Nenhuma impressora encontrada")
        col_dir.addWidget(self.combo_impressora)

        lbl_pags = QLabel("PÁGINAS PARA IMPRIMIR")
        lbl_pags.setObjectName("tituloSecao")
        col_dir.addWidget(lbl_pags)

        self.grupo_escopo = QButtonGroup(self)
        self.rb_todas = QRadioButton(f"Todas as páginas ({len(self.todos_itens)})")
        self.rb_selecionadas = QRadioButton(
            f"Selecionadas na grade ({len(self.selecionados_iniciais)})"
        )
        self.rb_personalizado = QRadioButton("Intervalo / Ordem personalizada:")

        self.grupo_escopo.addButton(self.rb_todas)
        self.grupo_escopo.addButton(self.rb_selecionadas)
        self.grupo_escopo.addButton(self.rb_personalizado)

        if self.selecionados_iniciais:
            self.rb_selecionadas.setChecked(True)
        else:
            self.rb_selecionadas.setEnabled(False)
            self.rb_todas.setChecked(True)

        self.rb_todas.toggled.connect(self._atualizar_fila)
        self.rb_selecionadas.toggled.connect(self._atualizar_fila)
        self.rb_personalizado.toggled.connect(self._atualizar_fila)

        col_dir.addWidget(self.rb_todas)
        col_dir.addWidget(self.rb_selecionadas)
        col_dir.addWidget(self.rb_personalizado)

        self.txt_intervalo = QLineEdit()
        self.txt_intervalo.setPlaceholderText("Ex: 1-3, 5, 8  (ou 5-1 para inverter)")
        self.txt_intervalo.textChanged.connect(self._ao_editar_intervalo)
        col_dir.addWidget(self.txt_intervalo)

        atalhos_sel = QHBoxLayout()
        atalhos_sel.setSpacing(6)
        btn_impares = QPushButton("Só Ímpares")
        btn_pares = QPushButton("Só Pares")
        btn_inverter = QPushButton("Inverter Ordem")
        btn_impares.clicked.connect(lambda: self._aplicar_atalho_paginas("impares"))
        btn_pares.clicked.connect(lambda: self._aplicar_atalho_paginas("pares"))
        btn_inverter.clicked.connect(lambda: self._aplicar_atalho_paginas("inverter"))
        atalhos_sel.addWidget(btn_impares)
        atalhos_sel.addWidget(btn_pares)
        atalhos_sel.addWidget(btn_inverter)
        col_dir.addLayout(atalhos_sel)

        self.lbl_resumo_fila = QLabel()
        self.lbl_resumo_fila.setObjectName("textoAjuda")
        col_dir.addWidget(self.lbl_resumo_fila)

        lbl_cfg = QLabel("AJUSTES DE IMPRESSÃO")
        lbl_cfg.setObjectName("tituloSecao")
        col_dir.addWidget(lbl_cfg)

        form = QFormLayout()
        form.setSpacing(8)
        form.setLabelAlignment(Qt.AlignLeft)

        self.spin_copias = QSpinBox()
        self.spin_copias.setRange(1, 99)
        self.spin_copias.setValue(1)

        self.combo_orientacao = QComboBox()
        self.combo_orientacao.addItems(["Automática (ajustar à folha)", "Retrato", "Paisagem"])
        self.combo_orientacao.currentIndexChanged.connect(self._atualizar_preview)

        self.combo_escala = QComboBox()
        self.combo_escala.addItems(["Ajustar à página", "Tamanho real (100%)"])
        self.combo_escala.currentIndexChanged.connect(self._atualizar_preview)

        self.combo_cor = QComboBox()
        self.combo_cor.addItems(["Colorido", "Preto e branco"])
        self.combo_cor.currentIndexChanged.connect(self._atualizar_preview)

        self.combo_duplex = QComboBox()
        self.combo_duplex.addItems(["1 lado (Simples)", "Frente e verso (Borda longa)", "Frente e verso (Borda curta)"])

        self.combo_dpi = QComboBox()
        self.combo_dpi.addItems(["Alta (300 DPI)", "Rápida (150 DPI)"])

        form.addRow("Cópias:", self.spin_copias)
        form.addRow("Orientação:", self.combo_orientacao)
        form.addRow("Escala:", self.combo_escala)
        form.addRow("Cor:", self.combo_cor)
        form.addRow("Lados:", self.combo_duplex)
        form.addRow("Qualidade:", self.combo_dpi)
        col_dir.addLayout(form)

        col_dir.addStretch()

        rodape = QHBoxLayout()
        rodape.setSpacing(8)

        self.btn_driver = QPushButton("Opções do Windows...")
        self.btn_driver.clicked.connect(self.imprimir_via_dialogo_sistema)

        btn_cancelar = QPushButton("Cancelar")
        btn_cancelar.clicked.connect(self.reject)

        self.btn_imprimir = QPushButton("🖨 Imprimir Direto")
        self.btn_imprimir.setObjectName("btnImprimir")
        self.btn_imprimir.setDefault(True)
        self.btn_imprimir.clicked.connect(self.imprimir_direto)

        rodape.addWidget(self.btn_driver)
        rodape.addStretch()
        rodape.addWidget(btn_cancelar)
        rodape.addWidget(self.btn_imprimir)
        col_dir.addLayout(rodape)

        raiz.addWidget(card_cfg, 5)

        criar_atalho(self._atalhos, Qt.Key_Left, self, lambda: self._navegar_preview(-1))
        criar_atalho(self._atalhos, Qt.Key_Right, self, lambda: self._navegar_preview(1))
        criar_atalho(self._atalhos, "Ctrl+R", self, self._girar_pagina_preview)

    def _ao_editar_intervalo(self):
        if not self.rb_personalizado.isChecked():
            self.rb_personalizado.setChecked(True)
        else:
            self._atualizar_fila()

    def _aplicar_atalho_paginas(self, tipo: str):
        total = len(self.todos_itens)
        if total == 0:
            return

        if tipo == "impares":
            nums = [str(i + 1) for i in range(total) if (i + 1) % 2 == 1]
        elif tipo == "pares":
            nums = [str(i + 1) for i in range(total) if (i + 1) % 2 == 0]
        else:
            base = self.fila_impressao if self.fila_impressao else self.todos_itens
            nums = [str(self.principal.grade.row(it) + 1) for it in reversed(base)]

        self.rb_personalizado.setChecked(True)
        self.txt_intervalo.setText(", ".join(nums))

    def _atualizar_fila(self):
        erro = ""
        if self.rb_todas.isChecked():
            self.fila_impressao = list(self.todos_itens)
        elif self.rb_selecionadas.isChecked():
            self.fila_impressao = list(self.selecionados_iniciais)
        else:
            try:
                indices = interpretar_intervalo_paginas(self.txt_intervalo.text(), len(self.todos_itens))
                self.fila_impressao = [self.todos_itens[i] for i in indices]
            except ValueError as exc:
                self.fila_impressao = []
                erro = str(exc)

        self.idx_preview = min(self.idx_preview, max(0, len(self.fila_impressao) - 1))

        tem_impressora = bool(QPrinterInfo.availablePrinterNames())
        pode_imprimir = bool(self.fila_impressao) and tem_impressora
        self.btn_imprimir.setEnabled(pode_imprimir)
        self.btn_driver.setEnabled(bool(self.fila_impressao))

        if erro:
            self.lbl_resumo_fila.setText(f"⚠ {erro}")
            self.lbl_resumo_fila.setStyleSheet("color: #f87171; font-size: 12px;")
        elif not self.fila_impressao:
            self.lbl_resumo_fila.setText("Digite as páginas ou escolha uma opção acima.")
            self.lbl_resumo_fila.setStyleSheet("color: #94a3b8; font-size: 12px;")
        else:
            self.lbl_resumo_fila.setText(f"Pronto para imprimir: {len(self.fila_impressao)} página(s)")
            self.lbl_resumo_fila.setStyleSheet("color: #34d399; font-size: 12px; font-weight: 600;")

        self._atualizar_preview()

    def _navegar_preview(self, delta: int):
        if not self.fila_impressao:
            return
        self.idx_preview = max(0, min(len(self.fila_impressao) - 1, self.idx_preview + delta))
        self._atualizar_preview()

    def _girar_pagina_preview(self):
        if not self.fila_impressao:
            return
        item = self.fila_impressao[self.idx_preview]
        self.principal.girar_itens([item], 90)
        self._atualizar_preview()

    def _remover_da_fila(self):
        if not self.fila_impressao:
            return
        restantes = list(self.fila_impressao)
        restantes.pop(self.idx_preview)
        nums = [str(self.principal.grade.row(it) + 1) for it in restantes]
        self.rb_personalizado.setChecked(True)
        self.txt_intervalo.setText(", ".join(nums))

    def _atualizar_preview(self):
        total = len(self.fila_impressao)
        tem = total > 0
        self.btn_ant.setEnabled(tem and self.idx_preview > 0)
        self.btn_prox.setEnabled(tem and self.idx_preview < total - 1)
        self.btn_girar_prev.setEnabled(tem)
        self.btn_tirar_fila.setEnabled(tem)

        if not tem:
            self.lbl_prev_info.setText("Pré-visualização")
            self.lbl_folha.setPixmap(QPixmap())
            self.lbl_folha.setText("Nenhuma página na fila")
            return

        item = self.fila_impressao[self.idx_preview]
        doc = self.principal.documentos[item.data(ROLE_DOC_ID)]
        page_idx = item.data(ROLE_PAGE_IDX)
        rotacao = item.data(ROLE_ROTATION)
        num_grade = self.principal.grade.row(item) + 1
        pb = self.combo_cor.currentIndex() == 1

        self.lbl_prev_info.setText(
            f"Fila {self.idx_preview + 1}/{total}  •  Pág. {num_grade} da grade"
        )

        pix_pag = renderizar_pagina_pixmap(doc, page_idx, rotacao, largura_alvo=420, escala_cinza=pb)
        orient = self.combo_orientacao.currentIndex()

        if orient == 2 or (orient == 0 and pix_pag.width() > pix_pag.height()):
            larg_folha, alt_folha = 360, 255
        else:
            larg_folha, alt_folha = 275, 388

        folha = QPixmap(larg_folha, alt_folha)
        folha.fill(Qt.white)

        margem = 14
        area_util = QRect(margem, margem, larg_folha - 2 * margem, alt_folha - 2 * margem)
        pix_ajustado = pix_pag.scaled(area_util.size(), Qt.KeepAspectRatio, Qt.SmoothTransformation)

        x = area_util.x() + (area_util.width() - pix_ajustado.width()) // 2
        y = area_util.y() + (area_util.height() - pix_ajustado.height()) // 2

        painter = QPainter(folha)
        painter.drawPixmap(x, y, pix_ajustado)
        painter.setPen(QPen(QColor("#475569"), 1))
        painter.drawRect(0, 0, larg_folha - 1, alt_folha - 1)
        painter.end()

        self.lbl_folha.setPixmap(folha)

    def _aplicar_configuracoes_ui(self):
        self.printer.setPrinterName(self.combo_impressora.currentText())
        self.printer.setCopyCount(self.spin_copias.value())

        orient = self.combo_orientacao.currentIndex()
        if orient == 2:
            self.printer.setPageOrientation(QPageLayout.Landscape)
        else:
            self.printer.setPageOrientation(QPageLayout.Portrait)

        if self.combo_cor.currentIndex() == 1:
            self.printer.setColorMode(QPrinter.GrayScale)
        else:
            self.printer.setColorMode(QPrinter.Color)

        duplex_map = {
            0: QPrinter.DuplexNone,
            1: QPrinter.DuplexLongSide,
            2: QPrinter.DuplexShortSide,
        }
        self.printer.setDuplex(duplex_map[self.combo_duplex.currentIndex()])

    def imprimir_direto(self):
        if not self.fila_impressao:
            return
        self._aplicar_configuracoes_ui()
        if self._executar_impressao():
            self.accept()

    def imprimir_via_dialogo_sistema(self):
        if not self.fila_impressao:
            return
        self._aplicar_configuracoes_ui()
        dialogo = QPrintDialog(self.printer, self)
        dialogo.setWindowTitle("Configurações da Impressora")
        if dialogo.exec() == QDialog.Accepted:
            if self._executar_impressao():
                self.accept()

    def _executar_impressao(self) -> bool:
        dpi_render = 300 if self.combo_dpi.currentIndex() == 0 else 150
        escala_cinza = self.printer.colorMode() == QPrinter.GrayScale
        orient_auto = self.combo_orientacao.currentIndex() == 0
        ajustar_pagina = self.combo_escala.currentIndex() == 0

        progresso = QProgressDialog(
            "Enviando páginas para a impressora...",
            "Cancelar",
            0,
            len(self.fila_impressao),
            self,
        )
        progresso.setWindowTitle("Imprimindo")
        progresso.setWindowModality(Qt.WindowModal)
        progresso.setMinimumDuration(150)

        painter = QPainter()
        if not painter.begin(self.printer):
            progresso.close()
            QMessageBox.critical(
                self,
                "Erro ao imprimir",
                f"Não foi possível iniciar a impressão em '{self.printer.printerName()}'.\n"
                "Verifique se a impressora está conectada e pronta.",
            )
            return False

        try:
            painter.setRenderHint(QPainter.SmoothPixmapTransform, True)
            printer_dpi = max(self.printer.resolution(), 72)

            for idx, item in enumerate(self.fila_impressao):
                if progresso.wasCanceled():
                    painter.end()
                    self.printer.abort()
                    return False

                progresso.setLabelText(f"Imprimindo página {idx + 1} de {len(self.fila_impressao)}...")
                QApplication.processEvents()

                if idx > 0:
                    self.printer.newPage()

                doc = self.principal.documentos[item.data(ROLE_DOC_ID)]
                page_idx = item.data(ROLE_PAGE_IDX)
                rotacao = item.data(ROLE_ROTATION)

                img = renderizar_pagina_impressao(doc, page_idx, rotacao, dpi_render, escala_cinza)
                area = self.printer.pageRect(QPrinter.DevicePixel).toRect()

                if orient_auto and (img.width() > img.height()) != (area.width() > area.height()):
                    img = img.transformed(QTransform().rotate(90), Qt.SmoothTransformation)

                if ajustar_pagina:
                    fator = min(area.width() / max(img.width(), 1), area.height() / max(img.height(), 1))
                    w_dest = int(img.width() * fator)
                    h_dest = int(img.height() * fator)
                else:
                    w_dest = int((img.width() / dpi_render) * printer_dpi)
                    h_dest = int((img.height() / dpi_render) * printer_dpi)

                x = area.x() + (area.width() - w_dest) // 2
                y = area.y() + (area.height() - h_dest) // 2
                painter.drawImage(QRect(x, y, w_dest, h_dest), img)

                progresso.setValue(idx + 1)

            painter.end()
            progresso.close()
            QMessageBox.information(
                self,
                "Impressão enviada",
                f"{len(self.fila_impressao)} página(s) enviada(s) para:\n{self.printer.printerName()}",
            )
            return True
        except Exception as exc:
            if painter.isActive():
                painter.end()
            progresso.close()
            QMessageBox.critical(self, "Erro durante a impressão", str(exc))
            return False


class JanelaVisualizacao(QDialog):
    """Visualização ampliada com Ctrl+Scroll zoom nítido, Ctrl+R girar e Ctrl+Z desfazer."""

    LARGURA_BASE = 850

    def __init__(self, principal: OrganizadorPDF, linha_inicial: int):
        super().__init__(principal)
        self.principal = principal
        self.linha_atual = linha_inicial
        self.fator_zoom = 1.0
        self._pix_atual = QPixmap()
        self._atalhos = []

        self._timer_nitidez = QTimer(self)
        self._timer_nitidez.setSingleShot(True)
        self._timer_nitidez.setInterval(90)
        self._timer_nitidez.timeout.connect(self._renderizar_alta_nitidez)

        self.setWindowTitle("Visualizar Página")
        self.resize(900, 900)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(8)

        topo = QHBoxLayout()
        topo.setSpacing(6)
        self.lbl_info = QLabel()
        self.lbl_info.setStyleSheet("font-weight: 600; color: #f8fafc;")
        topo.addWidget(self.lbl_info)
        topo.addStretch()

        btn_zoom_menos = QPushButton("−")
        btn_zoom_menos.setFixedWidth(32)
        btn_zoom_menos.setToolTip("Diminuir zoom (Ctrl + Scroll)")
        btn_zoom_menos.clicked.connect(lambda: self._aplicar_zoom(-1))

        self.btn_zoom_reset = QPushButton("100%")
        self.btn_zoom_reset.setFixedWidth(58)
        self.btn_zoom_reset.setToolTip("Voltar para 100% (Ctrl + 0)")
        self.btn_zoom_reset.clicked.connect(self._resetar_zoom)

        btn_zoom_mais = QPushButton("+")
        btn_zoom_mais.setFixedWidth(32)
        btn_zoom_mais.setToolTip("Aumentar zoom (Ctrl + Scroll)")
        btn_zoom_mais.clicked.connect(lambda: self._aplicar_zoom(1))

        btn_ant = QPushButton("◀ Anterior")
        btn_prox = QPushButton("Próxima ▶")
        btn_girar = QPushButton("↻ Girar")
        btn_girar.setToolTip("Girar página 90° (Ctrl+R)")
        btn_imprimir_esta = QPushButton("🖨 Imprimir Esta")
        btn_imprimir_esta.setObjectName("btnImprimir")
        btn_salvar_esta = QPushButton("Salvar Esta")
        btn_salvar_esta.setObjectName("btnSalvar")

        btn_ant.clicked.connect(lambda: self.navegar(-1))
        btn_prox.clicked.connect(lambda: self.navegar(1))
        btn_girar.clicked.connect(self.girar_atual)
        btn_imprimir_esta.clicked.connect(self.imprimir_atual)
        btn_salvar_esta.clicked.connect(self.salvar_atual)

        for b in (
            btn_zoom_menos,
            self.btn_zoom_reset,
            btn_zoom_mais,
            btn_ant,
            btn_prox,
            btn_girar,
            btn_imprimir_esta,
            btn_salvar_esta,
        ):
            topo.addWidget(b)
        layout.addLayout(topo)

        self.scroll = AreaVisualizacao()
        self.scroll.zoom_solicitado.connect(self._aplicar_zoom)

        self.lbl_imagem = QLabel()
        self.lbl_imagem.setAlignment(Qt.AlignCenter)
        self.scroll.setWidget(self.lbl_imagem)
        layout.addWidget(self.scroll)

        criar_atalho(self._atalhos, Qt.Key_Left, self, lambda: self.navegar(-1))
        criar_atalho(self._atalhos, Qt.Key_Right, self, lambda: self.navegar(1))
        criar_atalho(self._atalhos, "Ctrl+R", self, self.girar_atual)
        criar_atalho(self._atalhos, "Ctrl+Shift+R", self, lambda: self.girar_atual(-90))
        criar_atalho(self._atalhos, "Ctrl+Z", self, self.desfazer_atual)
        criar_atalho(self._atalhos, "Ctrl+Y", self, self.refazer_atual)
        criar_atalho(self._atalhos, "Ctrl+0", self, self._resetar_zoom)
        criar_atalho(self._atalhos, "Ctrl++", self, lambda: self._aplicar_zoom(1))
        criar_atalho(self._atalhos, "Ctrl+=", self, lambda: self._aplicar_zoom(1))
        criar_atalho(self._atalhos, "Ctrl+-", self, lambda: self._aplicar_zoom(-1))
        criar_atalho(self._atalhos, "Ctrl+P", self, self.imprimir_atual)
        criar_atalho(self._atalhos, Qt.Key_Escape, self, self.close)

        self._renderizar_alta_nitidez()
        QTimer.singleShot(0, lambda: aplicar_barra_titulo_escura_qt(self))

    def navegar(self, delta: int):
        total = self.principal.grade.count()
        if total == 0:
            self.close()
            return
        self.linha_atual = max(0, min(total - 1, self.linha_atual + delta))
        self._renderizar_alta_nitidez()

    def girar_atual(self, angulo: int = 90):
        item = self.principal.grade.item(self.linha_atual)
        if item:
            self.principal.girar_itens([item], angulo)
            self._renderizar_alta_nitidez()

    def desfazer_atual(self):
        self.principal.desfazer()
        total = self.principal.grade.count()
        if total == 0:
            self.close()
            return
        self.linha_atual = max(0, min(total - 1, self.linha_atual))
        self._renderizar_alta_nitidez()

    def refazer_atual(self):
        self.principal.refazer()
        total = self.principal.grade.count()
        if total == 0:
            self.close()
            return
        self.linha_atual = max(0, min(total - 1, self.linha_atual))
        self._renderizar_alta_nitidez()

    def imprimir_atual(self):
        item = self.principal.grade.item(self.linha_atual)
        if item:
            self.principal.abrir_impressao(itens_preselecionados=[item])
            self._renderizar_alta_nitidez()

    def salvar_atual(self):
        item = self.principal.grade.item(self.linha_atual)
        if item:
            self.principal.salvar_lista_em_unico_pdf([item], f"pagina_{self.linha_atual + 1:02d}.pdf")

    def _resetar_zoom(self):
        self.fator_zoom = 1.0
        self.btn_zoom_reset.setText("100%")
        self._renderizar_alta_nitidez()

    def _aplicar_zoom(self, direcao: int, ponto_mouse: QPoint | None = None):
        fator_antigo = self.fator_zoom
        multiplicador = 1.14 if direcao > 0 else (1.0 / 1.14)
        self.fator_zoom = max(0.35, min(4.0, self.fator_zoom * multiplicador))
        if abs(self.fator_zoom - fator_antigo) < 1e-4:
            return

        self.btn_zoom_reset.setText(f"{int(round(self.fator_zoom * 100))}%")

        if not self._pix_atual.isNull():
            self.scroll.rolagem_v.parar()
            self.scroll.rolagem_h.parar()

            hb = self.scroll.horizontalScrollBar()
            vb = self.scroll.verticalScrollBar()
            if ponto_mouse is None:
                ponto_mouse = self.scroll.viewport().rect().center()

            pos_x_ant = hb.value() + ponto_mouse.x()
            pos_y_ant = vb.value() + ponto_mouse.y()
            proporcao = self.fator_zoom / fator_antigo

            nova_larg = max(80, int(round(self._pix_atual.width() * proporcao)))
            nova_alt = max(80, int(round(self._pix_atual.height() * proporcao)))
            pix_previa = self._pix_atual.scaled(
                nova_larg, nova_alt, Qt.KeepAspectRatio, Qt.FastTransformation
            )
            self._pix_atual = pix_previa
            self.lbl_imagem.setPixmap(pix_previa)
            self.lbl_imagem.adjustSize()

            hb.setValue(int(round(pos_x_ant * proporcao - ponto_mouse.x())))
            vb.setValue(int(round(pos_y_ant * proporcao - ponto_mouse.y())))

        self._timer_nitidez.start()

    def _renderizar_alta_nitidez(self):
        item = self.principal.grade.item(self.linha_atual)
        if not item:
            return
        doc_id = item.data(ROLE_DOC_ID)
        page_idx = item.data(ROLE_PAGE_IDX)
        rotacao = item.data(ROLE_ROTATION)
        origem = item.data(ROLE_SOURCE)

        hb = self.scroll.horizontalScrollBar()
        vb = self.scroll.verticalScrollBar()
        rx = hb.value() / hb.maximum() if hb.maximum() > 0 else 0.5
        ry = vb.value() / vb.maximum() if vb.maximum() > 0 else 0.0

        doc = self.principal.documentos[doc_id]
        largura_render = int(round(self.LARGURA_BASE * self.fator_zoom))
        pix = renderizar_pagina_pixmap(doc, page_idx, rotacao, largura_alvo=largura_render)
        self._pix_atual = pix
        self.lbl_imagem.setPixmap(pix)
        self.lbl_imagem.adjustSize()

        if hb.maximum() > 0:
            hb.setValue(int(round(rx * hb.maximum())))
        if vb.maximum() > 0:
            vb.setValue(int(round(ry * vb.maximum())))

        self.btn_zoom_reset.setText(f"{int(round(self.fator_zoom * 100))}%")
        self.lbl_info.setText(
            f"Página {self.linha_atual + 1} de {self.principal.grade.count()}  •  Origem: {origem} (pág. {page_idx + 1})"
        )


class OrganizadorPDF(QMainWindow):
    LIMITE_HISTORICO = 50

    def __init__(self):
        super().__init__()
        self.usuario_central = obter_usuario_central()
        sufixo = f" — {self.usuario_central}" if self.usuario_central else ""
        self.setWindowTitle(f"Organizador de Páginas PDF{sufixo}")
        self.resize(1280, 760)
        self.documentos: dict[str, fitz.Document] = {}
        self._cache_miniaturas: dict[tuple[str, int, int], QPixmap] = {}
        self._historico_undo: list[list[dict]] = []
        self._historico_redo: list[list[dict]] = []
        self.tamanho_miniatura = 175
        self._atalhos = []

        self._montar_interface()
        self._configurar_atalhos()
        self._atualizar_estado()
        QTimer.singleShot(0, lambda: aplicar_barra_titulo_escura_qt(self))

    def _montar_interface(self):
        central = QWidget()
        self.setCentralWidget(central)
        layout_principal = QVBoxLayout(central)
        layout_principal.setContentsMargins(0, 0, 0, 0)
        layout_principal.setSpacing(0)

        # --- Barra Superior ---
        barra_topo = QWidget()
        barra_topo.setObjectName("barraTopo")
        topo = QHBoxLayout(barra_topo)
        topo.setContentsMargins(12, 10, 12, 10)
        topo.setSpacing(8)

        self.btn_abrir = QPushButton("+ Adicionar PDFs")
        self.btn_abrir.setObjectName("btnPrimario")
        self.btn_abrir.clicked.connect(self.abrir_pdfs)

        self.btn_desfazer = QPushButton("↶ Desfazer")
        self.btn_desfazer.setToolTip("Desfazer última alteração (Ctrl+Z)")
        self.btn_desfazer.clicked.connect(self.desfazer)

        self.btn_girar = QPushButton("↻ Girar")
        self.btn_girar.setToolTip("Girar páginas selecionadas 90° (Ctrl+R)")
        self.btn_girar.clicked.connect(lambda: self.girar_selecionadas(90))

        self.btn_duplicar = QPushButton("Duplicar")
        self.btn_duplicar.setToolTip("Duplicar selecionadas (Ctrl+D)")
        self.btn_duplicar.clicked.connect(self.duplicar_selecionadas)

        self.btn_excluir = QPushButton("Excluir")
        self.btn_excluir.setObjectName("btnPerigo")
        self.btn_excluir.setToolTip("Excluir selecionadas (Del)")
        self.btn_excluir.clicked.connect(self.excluir_selecionadas)

        self.btn_limpar = QPushButton("Limpar")
        self.btn_limpar.clicked.connect(self.limpar_tudo)

        self.btn_imprimir = QPushButton("🖨 Imprimir")
        self.btn_imprimir.setObjectName("btnImprimir")
        self.btn_imprimir.setToolTip("Imprimir páginas (Ctrl+P)")
        self.btn_imprimir.clicked.connect(lambda: self.abrir_impressao())

        self.btn_salvar_sel = QPushButton("Salvar Selecionadas")
        self.btn_salvar_sel.clicked.connect(self.salvar_selecionadas_unico)

        self.btn_salvar_ind = QPushButton("Salvar Individuais")
        self.btn_salvar_ind.clicked.connect(self.salvar_individuais)

        self.btn_salvar_tudo = QPushButton("Salvar Tudo")
        self.btn_salvar_tudo.setObjectName("btnSalvar")
        self.btn_salvar_tudo.setToolTip("Salvar todas as páginas em um PDF (Ctrl+S)")
        self.btn_salvar_tudo.clicked.connect(self.salvar_tudo)

        topo.addWidget(self.btn_abrir)
        topo.addWidget(self.btn_desfazer)
        topo.addWidget(self.btn_girar)
        topo.addWidget(self.btn_duplicar)
        topo.addWidget(self.btn_excluir)
        topo.addWidget(self.btn_limpar)
        topo.addStretch()
        topo.addWidget(self.btn_imprimir)
        topo.addWidget(self.btn_salvar_sel)
        topo.addWidget(self.btn_salvar_ind)
        topo.addWidget(self.btn_salvar_tudo)

        layout_principal.addWidget(barra_topo)

        # --- Grade de Todas as Páginas ---
        self.grade = GradePaginas()
        self.grade.arquivos_soltos.connect(self.carregar_arquivos)
        self.grade.antes_de_reordenar.connect(self._registrar_undo)
        self.grade.ordem_alterada.connect(self._ao_concluir_reordenacao)
        self.grade.itemSelectionChanged.connect(self._atualizar_estado)
        self.grade.itemDoubleClicked.connect(self.abrir_visualizacao)
        self.grade.zoom_solicitado.connect(self._zoom_grade_por_roda)
        self.grade.setContextMenuPolicy(Qt.CustomContextMenu)
        self.grade.customContextMenuRequested.connect(self._menu_contexto)

        layout_principal.addWidget(self.grade, 1)

        # --- Barra Inferior ---
        barra_rodape = QWidget()
        barra_rodape.setObjectName("barraRodape")
        rodape = QHBoxLayout(barra_rodape)
        rodape.setContentsMargins(14, 8, 14, 8)
        rodape.setSpacing(12)

        self.lbl_status = QLabel("Arraste PDFs aqui ou clique em '+ Adicionar PDFs'")
        self.lbl_status.setObjectName("textoAjuda")

        lbl_dica = QLabel("Ctrl+Z desfazer  •  Ctrl+R girar  •  Ctrl+Scroll zoom  •  Ctrl+P imprimir")
        lbl_dica.setObjectName("textoAjuda")

        self.lbl_zoom = QLabel("Zoom: 100%")
        self.lbl_zoom.setObjectName("textoAjuda")

        self.slider_zoom = QSlider(Qt.Horizontal)
        self.slider_zoom.setRange(100, 340)
        self.slider_zoom.setValue(self.tamanho_miniatura)
        self.slider_zoom.setFixedWidth(130)
        self.slider_zoom.valueChanged.connect(self._aplicar_tamanho_miniaturas)

        rodape.addWidget(self.lbl_status)
        rodape.addStretch()
        rodape.addWidget(lbl_dica)
        rodape.addStretch()
        rodape.addWidget(self.lbl_zoom)
        rodape.addWidget(self.slider_zoom)

        layout_principal.addWidget(barra_rodape)

        self._aplicar_tamanho_miniaturas(self.tamanho_miniatura)

    def _configurar_atalhos(self):
        criar_atalho(self._atalhos, Qt.Key_Delete, self, self.excluir_selecionadas)
        criar_atalho(self._atalhos, "Ctrl+Z", self, self.desfazer)
        criar_atalho(self._atalhos, "Ctrl+Y", self, self.refazer)
        criar_atalho(self._atalhos, "Ctrl+Shift+Z", self, self.refazer)
        criar_atalho(self._atalhos, "Ctrl+R", self, lambda: self.girar_selecionadas(90))
        criar_atalho(self._atalhos, "Ctrl+Shift+R", self, lambda: self.girar_selecionadas(-90))
        criar_atalho(self._atalhos, "R", self, lambda: self.girar_selecionadas(90))
        criar_atalho(self._atalhos, "Ctrl+A", self, self.grade.selectAll)
        criar_atalho(self._atalhos, "Ctrl+D", self, self.duplicar_selecionadas)
        criar_atalho(self._atalhos, "Ctrl+S", self, self.salvar_tudo)
        criar_atalho(self._atalhos, "Ctrl+P", self, lambda: self.abrir_impressao())
        criar_atalho(self._atalhos, "Ctrl+0", self, lambda: self.slider_zoom.setValue(175))
        criar_atalho(self._atalhos, Qt.Key_Escape, self, self.grade.clearSelection)

    # --- Cache de Miniaturas e Histórico (Ctrl+Z / Ctrl+Y) ---
    def _obter_miniatura(self, doc_id: str, page_idx: int, rotacao: int) -> QPixmap:
        rot = rotacao % 360
        chave = (doc_id, page_idx, rot)
        pix = self._cache_miniaturas.get(chave)
        if pix is None:
            pix = renderizar_pagina_pixmap(
                self.documentos[doc_id], page_idx, rot, largura_alvo=380, com_borda=False
            )
            self._cache_miniaturas[chave] = pix
        return pix

    def _capturar_estado(self) -> list[dict]:
        estado = []
        for i in range(self.grade.count()):
            it = self.grade.item(i)
            estado.append(
                {
                    "doc_id": it.data(ROLE_DOC_ID),
                    "page_idx": it.data(ROLE_PAGE_IDX),
                    "rotacao": it.data(ROLE_ROTATION),
                    "origem": it.data(ROLE_SOURCE),
                    "selecionado": it.isSelected(),
                }
            )
        return estado

    def _estados_iguais(self, a: list[dict], b: list[dict]) -> bool:
        if len(a) != len(b):
            return False
        for x, y in zip(a, b):
            if (
                x["doc_id"] != y["doc_id"]
                or x["page_idx"] != y["page_idx"]
                or x["rotacao"] != y["rotacao"]
            ):
                return False
        return True

    def _registrar_undo(self):
        self._historico_undo.append(self._capturar_estado())
        if len(self._historico_undo) > self.LIMITE_HISTORICO:
            self._historico_undo.pop(0)
        self._historico_redo.clear()

    def _restaurar_estado(self, estado: list[dict]):
        sb = self.grade.verticalScrollBar()
        scroll_anterior = sb.value()
        self.grade.rolagem_suave.parar()

        celula = self.grade.delegado.tamanho_celula()
        self.grade.setUpdatesEnabled(False)
        self.grade.clear()

        for dados in estado:
            pix = self._obter_miniatura(dados["doc_id"], dados["page_idx"], dados["rotacao"])
            item = QListWidgetItem("")
            item.setSizeHint(celula)
            item.setData(ROLE_DOC_ID, dados["doc_id"])
            item.setData(ROLE_PAGE_IDX, dados["page_idx"])
            item.setData(ROLE_ROTATION, dados["rotacao"])
            item.setData(ROLE_SOURCE, dados["origem"])
            item.setData(ROLE_THUMB_PIXMAP, pix)
            item.setToolTip(f"{dados['origem']} — Página original {dados['page_idx'] + 1}")
            self.grade.addItem(item)
            item.setSelected(dados["selecionado"])

        self.grade.doItemsLayout()
        self.grade.setUpdatesEnabled(True)

        sb.setValue(min(scroll_anterior, sb.maximum()))
        self._atualizar_numeracao()
        self.grade.viewport().update()

    def desfazer(self):
        if not self._historico_undo:
            return
        self._historico_redo.append(self._capturar_estado())
        if len(self._historico_redo) > self.LIMITE_HISTORICO:
            self._historico_redo.pop(0)
        estado_anterior = self._historico_undo.pop()
        self._restaurar_estado(estado_anterior)

    def refazer(self):
        if not self._historico_redo:
            return
        self._historico_undo.append(self._capturar_estado())
        if len(self._historico_undo) > self.LIMITE_HISTORICO:
            self._historico_undo.pop(0)
        estado_proximo = self._historico_redo.pop()
        self._restaurar_estado(estado_proximo)

    def _ao_concluir_reordenacao(self):
        if self._historico_undo and self._estados_iguais(self._historico_undo[-1], self._capturar_estado()):
            self._historico_undo.pop()
        self._atualizar_numeracao()

    def _zoom_grade_por_roda(self, direcao: int):
        novo = self.slider_zoom.value() + (direcao * 20)
        novo = max(self.slider_zoom.minimum(), min(self.slider_zoom.maximum(), novo))
        self.slider_zoom.setValue(novo)

    def _aplicar_tamanho_miniaturas(self, tamanho: int):
        self.tamanho_miniatura = tamanho
        sb = self.grade.verticalScrollBar()
        self.grade.rolagem_suave.parar()
        proporcao_scroll = sb.value() / sb.maximum() if sb.maximum() > 0 else 0.0

        self.grade.setUpdatesEnabled(False)
        self.grade.aplicar_zoom(tamanho)
        self.grade.setUpdatesEnabled(True)

        if sb.maximum() > 0:
            sb.setValue(int(round(proporcao_scroll * sb.maximum())))
        self.grade.viewport().update()

        pct = int(round((tamanho / 175.0) * 100))
        self.lbl_zoom.setText(f"Zoom: {pct}%")

    # --- Carregamento de PDFs ---
    def abrir_pdfs(self):
        caminhos, _ = QFileDialog.getOpenFileNames(
            self,
            "Selecionar arquivos PDF",
            "",
            "Arquivos PDF (*.pdf)",
        )
        if caminhos:
            self.carregar_arquivos(caminhos)

    def carregar_arquivos(self, caminhos: list[str]):
        QApplication.setOverrideCursor(Qt.WaitCursor)
        erros = []
        estado_antes = self._capturar_estado()
        paginas_adicionadas = 0
        celula = self.grade.delegado.tamanho_celula()
        self.grade.setUpdatesEnabled(False)
        try:
            for caminho in caminhos:
                try:
                    dados = Path(caminho).read_bytes()
                    doc = fitz.open(stream=dados, filetype="pdf")
                    doc_id = str(uuid.uuid4())
                    self.documentos[doc_id] = doc
                    nome_arquivo = Path(caminho).name

                    for idx in range(len(doc)):
                        pix = self._obter_miniatura(doc_id, idx, 0)
                        item = QListWidgetItem("")
                        item.setSizeHint(celula)
                        item.setData(ROLE_DOC_ID, doc_id)
                        item.setData(ROLE_PAGE_IDX, idx)
                        item.setData(ROLE_ROTATION, 0)
                        item.setData(ROLE_SOURCE, nome_arquivo)
                        item.setData(ROLE_THUMB_PIXMAP, pix)
                        item.setToolTip(f"{nome_arquivo} — Página original {idx + 1}")
                        self.grade.addItem(item)
                        paginas_adicionadas += 1
                except Exception as exc:
                    erros.append(f"{Path(caminho).name}: {exc}")
        finally:
            self.grade.setUpdatesEnabled(True)
            QApplication.restoreOverrideCursor()

        if paginas_adicionadas > 0:
            self._historico_undo.append(estado_antes)
            if len(self._historico_undo) > self.LIMITE_HISTORICO:
                self._historico_undo.pop(0)
            self._historico_redo.clear()

        self._atualizar_numeracao()
        if erros:
            QMessageBox.warning(self, "Erro ao abrir", "\n".join(erros))

    # --- Manipulação das Páginas ---
    def girar_selecionadas(self, angulo: int):
        self.girar_itens(self.grade.selectedItems(), angulo)

    def girar_itens(self, itens: list[QListWidgetItem], angulo: int):
        if not itens:
            return
        self._registrar_undo()
        for item in itens:
            doc_id = item.data(ROLE_DOC_ID)
            page_idx = item.data(ROLE_PAGE_IDX)
            nova_rot = (item.data(ROLE_ROTATION) + angulo) % 360
            item.setData(ROLE_ROTATION, nova_rot)
            pix = self._obter_miniatura(doc_id, page_idx, nova_rot)
            item.setData(ROLE_THUMB_PIXMAP, pix)
        self._atualizar_numeracao()
        self.grade.viewport().update()

    def duplicar_selecionadas(self):
        itens = self.grade.selectedItems()
        if not itens:
            return
        self._registrar_undo()
        linhas = sorted(self.grade.row(it) for it in itens)
        celula = self.grade.delegado.tamanho_celula()
        inseridos = []
        deslocamento = 0

        for linha in linhas:
            orig = self.grade.item(linha + deslocamento)
            copia = QListWidgetItem("")
            copia.setSizeHint(celula)
            copia.setData(ROLE_DOC_ID, orig.data(ROLE_DOC_ID))
            copia.setData(ROLE_PAGE_IDX, orig.data(ROLE_PAGE_IDX))
            copia.setData(ROLE_ROTATION, orig.data(ROLE_ROTATION))
            copia.setData(ROLE_SOURCE, orig.data(ROLE_SOURCE))
            copia.setData(ROLE_THUMB_PIXMAP, orig.data(ROLE_THUMB_PIXMAP))
            copia.setToolTip(orig.toolTip())
            self.grade.insertItem(linha + deslocamento + 1, copia)
            inseridos.append(copia)
            deslocamento += 1

        self.grade.clearSelection()
        for it in inseridos:
            it.setSelected(True)
        self._atualizar_numeracao()

    def excluir_selecionadas(self):
        itens = self.grade.selectedItems()
        if not itens:
            return
        self._registrar_undo()
        for linha in sorted((self.grade.row(it) for it in itens), reverse=True):
            self.grade.takeItem(linha)
        self._atualizar_numeracao()

    def limpar_tudo(self):
        if self.grade.count() == 0:
            return
        # Mantém os PDFs em memória até fechar o app para que Ctrl+Z recupere tudo na hora
        self._registrar_undo()
        self.grade.rolagem_suave.parar()
        self.grade.clear()
        self._atualizar_estado()

    def abrir_visualizacao(self, item: QListWidgetItem):
        janela = JanelaVisualizacao(self, self.grade.row(item))
        janela.exec()

    def abrir_impressao(self, itens_preselecionados: list[QListWidgetItem] | None = None):
        if self.grade.count() == 0:
            return
        janela = JanelaImpressao(self, itens_preselecionados=itens_preselecionados)
        janela.exec()

    # --- Menu de Contexto (Botão Direito) ---
    def _menu_contexto(self, pos):
        item = self.grade.itemAt(pos)
        if not item:
            return
        if not item.isSelected():
            self.grade.clearSelection()
            item.setSelected(True)

        qtd = len(self.grade.selectedItems())
        menu = QMenu(self)

        acao_ver = QAction("Ampliar página", self)
        acao_ver.triggered.connect(lambda: self.abrir_visualizacao(item))
        menu.addAction(acao_ver)

        menu.addSeparator()

        acao_girar_dir = QAction("Girar 90° Direita (Ctrl+R)", self)
        acao_girar_dir.triggered.connect(lambda: self.girar_selecionadas(90))
        menu.addAction(acao_girar_dir)

        acao_girar_esq = QAction("Girar 90° Esquerda (Ctrl+Shift+R)", self)
        acao_girar_esq.triggered.connect(lambda: self.girar_selecionadas(-90))
        menu.addAction(acao_girar_esq)

        acao_dup = QAction("Duplicar (Ctrl+D)", self)
        acao_dup.triggered.connect(self.duplicar_selecionadas)
        menu.addAction(acao_dup)

        acao_del = QAction("Excluir (Del)", self)
        acao_del.triggered.connect(self.excluir_selecionadas)
        menu.addAction(acao_del)

        menu.addSeparator()

        txt_imp = "🖨 Imprimir esta página..." if qtd == 1 else f"🖨 Imprimir {qtd} selecionadas..."
        acao_imp = QAction(txt_imp, self)
        acao_imp.triggered.connect(lambda: self.abrir_impressao())
        menu.addAction(acao_imp)

        txt_sel = "Salvar esta página em PDF..." if qtd == 1 else f"Salvar {qtd} selecionadas em 1 PDF..."
        acao_salvar_sel = QAction(txt_sel, self)
        acao_salvar_sel.triggered.connect(self.salvar_selecionadas_unico)
        menu.addAction(acao_salvar_sel)

        acao_salvar_ind = QAction(f"Salvar {qtd} selecionada(s) em arquivos individuais...", self)
        acao_salvar_ind.triggered.connect(self.salvar_individuais)
        menu.addAction(acao_salvar_ind)

        menu.exec(self.grade.mapToGlobal(pos))

    # --- Salvamento Flexível ---
    def _itens_ordenados(self, apenas_selecionados: bool) -> list[QListWidgetItem]:
        """Retorna os itens na ordem exata da grade sem usar set() (QListWidgetItem não é hashable)."""
        if not apenas_selecionados:
            return [self.grade.item(i) for i in range(self.grade.count())]
        return [
            self.grade.item(i)
            for i in range(self.grade.count())
            if self.grade.item(i).isSelected()
        ]

    def salvar_tudo(self):
        itens = self._itens_ordenados(apenas_selecionados=False)
        if not itens:
            return
        self.salvar_lista_em_unico_pdf(itens, "documento_organizado.pdf")

    def salvar_selecionadas_unico(self):
        itens = self._itens_ordenados(apenas_selecionados=True)
        if not itens:
            QMessageBox.information(self, "Nenhuma página selecionada", "Selecione uma ou mais páginas primeiro.")
            return
        nome_padrao = (
            f"pagina_{self.grade.row(itens[0]) + 1:02d}.pdf"
            if len(itens) == 1
            else "paginas_selecionadas.pdf"
        )
        self.salvar_lista_em_unico_pdf(itens, nome_padrao)

    def salvar_lista_em_unico_pdf(self, itens: list[QListWidgetItem], nome_sugerido: str):
        caminho, _ = QFileDialog.getSaveFileName(
            self,
            "Salvar PDF",
            nome_sugerido,
            "Arquivo PDF (*.pdf)",
        )
        if not caminho:
            return
        if not caminho.lower().endswith(".pdf"):
            caminho += ".pdf"

        try:
            novo_doc = fitz.open()
            for item in itens:
                origem = self.documentos[item.data(ROLE_DOC_ID)]
                idx = item.data(ROLE_PAGE_IDX)
                rot_extra = item.data(ROLE_ROTATION)

                novo_doc.insert_pdf(origem, from_page=idx, to_page=idx)
                if rot_extra % 360 != 0:
                    pag = novo_doc[-1]
                    pag.set_rotation((pag.rotation + rot_extra) % 360)

            novo_doc.save(caminho, garbage=4, deflate=True)
            novo_doc.close()
            QMessageBox.information(
                self,
                "Salvo com sucesso",
                f"{len(itens)} página(s) salva(s) em:\n{caminho}",
            )
        except Exception as exc:
            QMessageBox.critical(self, "Erro ao salvar", str(exc))

    def salvar_individuais(self):
        itens = self._itens_ordenados(apenas_selecionados=True)
        escopo = "selecionada(s)"
        if not itens:
            itens = self._itens_ordenados(apenas_selecionados=False)
            escopo = "da grade"
        if not itens:
            return

        if len(itens) == 1:
            self.salvar_lista_em_unico_pdf(itens, f"pagina_{self.grade.row(itens[0]) + 1:02d}.pdf")
            return

        pasta = QFileDialog.getExistingDirectory(
            self,
            f"Escolha a pasta para salvar {len(itens)} página(s) {escopo} individualmente",
        )
        if not pasta:
            return

        digitos = max(2, len(str(self.grade.count())))
        try:
            for item in itens:
                num_pag = self.grade.row(item) + 1
                destino = Path(pasta) / f"pagina_{num_pag:0{digitos}d}.pdf"

                contador = 1
                while destino.exists():
                    destino = Path(pasta) / f"pagina_{num_pag:0{digitos}d}_{contador}.pdf"
                    contador += 1

                novo_doc = fitz.open()
                origem = self.documentos[item.data(ROLE_DOC_ID)]
                idx = item.data(ROLE_PAGE_IDX)
                rot_extra = item.data(ROLE_ROTATION)

                novo_doc.insert_pdf(origem, from_page=idx, to_page=idx)
                if rot_extra % 360 != 0:
                    pag = novo_doc[-1]
                    pag.set_rotation((pag.rotation + rot_extra) % 360)

                novo_doc.save(str(destino), garbage=4, deflate=True)
                novo_doc.close()

            QMessageBox.information(
                self,
                "Exportação concluída",
                f"{len(itens)} arquivos PDF individuais salvos em:\n{pasta}",
            )
        except Exception as exc:
            QMessageBox.critical(self, "Erro ao salvar individuais", str(exc))

    # --- Atualização Visual ---
    def _atualizar_numeracao(self):
        for i in range(self.grade.count()):
            item = self.grade.item(i)
            rot = item.data(ROLE_ROTATION)
            sufixo = f" ({rot}°)" if rot % 360 != 0 else ""
            item.setText(f"Pág. {i + 1}{sufixo}")
        self._atualizar_estado()

    def _atualizar_estado(self):
        total = self.grade.count()
        selecionadas = len(self.grade.selectedItems())
        tem_paginas = total > 0
        tem_sel = selecionadas > 0

        self.btn_desfazer.setEnabled(bool(self._historico_undo))
        self.btn_girar.setEnabled(tem_sel)
        self.btn_duplicar.setEnabled(tem_sel)
        self.btn_excluir.setEnabled(tem_sel)
        self.btn_imprimir.setEnabled(tem_paginas)
        self.btn_salvar_sel.setEnabled(tem_sel)
        self.btn_salvar_ind.setEnabled(tem_paginas)
        self.btn_salvar_tudo.setEnabled(tem_paginas)
        self.btn_limpar.setEnabled(tem_paginas)

        if total == 0:
            self.lbl_status.setText("Arraste PDFs aqui ou clique em '+ Adicionar PDFs'")
        else:
            self.lbl_status.setText(f"{total} página(s) no total  •  {selecionadas} selecionada(s)")

    def closeEvent(self, event):
        for doc in self.documentos.values():
            doc.close()
        super().closeEvent(event)


def executar_aplicacao():
    app = QApplication.instance()
    criou_app = app is None
    if app is None:
        app = QApplication(sys.argv)
    app.setStyleSheet(ESTILO_APP)
    janela = OrganizadorPDF()
    janela.show()
    if criou_app:
        app.exec()


if __name__ == "__main__":
    executar_aplicacao()