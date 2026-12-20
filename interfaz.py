# -*- coding: utf-8 -*-
"""Ventana de búsqueda. El scraper se ejecuta en un proceso independiente."""

import hashlib
import json
import sys
from datetime import datetime
from pathlib import Path

from PyQt6.QtCore import QProcess, QProcessEnvironment, QSize, QStandardPaths, Qt, QTimer, QUrl
from PyQt6.QtGui import QDesktopServices, QIcon, QPainter, QPixmap
from PyQt6.QtSvg import QSvgRenderer
from PyQt6.QtWidgets import (
    QApplication, QButtonGroup, QComboBox, QFrame, QHBoxLayout, QLabel, QLineEdit,
    QListView, QMessageBox, QProgressBar, QPushButton, QScrollArea, QStackedWidget,
    QVBoxLayout, QWidget,
)

from searchdatahouse import CHILE_TZ, build_search_slug, parse_listing_url, slugify_text


BASE = Path(__file__).resolve().parent
ICONS = BASE / "iconos"
COMUNAS = [
    "La Florida", "La Reina", "Las Condes", "Lo Barnechea", "Macul", "Maipú",
    "Ñuñoa", "Peñalolén", "Providencia", "San Miguel", "Santiago", "Vitacura",
]
GREEN = "#006653"
INK = "#173b38"
CENTER = Qt.AlignmentFlag.AlignCenter


def sale_url(comuna, kind):
    location = slugify_text(comuna).replace("_", "-")
    return f"https://www.portalinmobiliario.com/venta/{kind}/{location}-metropolitana"


def results_directory():
    if sys.platform == "win32":
        documents = QStandardPaths.writableLocation(QStandardPaths.StandardLocation.DocumentsLocation)
        return (Path(documents) if documents else Path.home()) / "Buscar propiedades" / "Resultados"
    return BASE / "Resultados"


def worker_python():
    # pythonw.exe abre la ventana. Para recibir el progreso usamos su versión con stdout.
    executable = Path(sys.executable)
    if executable.name.lower() == "pythonw.exe":
        return str(executable.with_name("python.exe"))
    return str(executable)


def icon(name, color=INK, size=24):
    svg = (ICONS / f"{name}.svg").read_bytes().replace(b"currentColor", color.encode())
    pixmap = QPixmap(size * 2, size * 2)
    pixmap.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pixmap)
    QSvgRenderer(svg).render(painter)
    painter.end()
    pixmap.setDevicePixelRatio(2)
    return QIcon(pixmap)


def button(text, symbol, action=None, style="secondary"):
    color = "white" if style == "primary" else INK
    image = icon(symbol, color)
    if style == "tab":
        image.addPixmap(icon(symbol, "white").pixmap(24, 24), QIcon.Mode.Normal, QIcon.State.On)
    if style == "choice":
        image.addPixmap(icon("circle-check", GREEN).pixmap(24, 24), QIcon.Mode.Normal, QIcon.State.On)
    btn = QPushButton(image, text)
    btn.setObjectName(style)
    btn.setIconSize(QSize(24, 24))
    btn.setCursor(Qt.CursorShape.PointingHandCursor)
    btn.setMinimumHeight(54)
    if action:
        btn.clicked.connect(action)
    return btn


def choices(layout, options, style="choice"):
    group = QButtonGroup(layout.parentWidget())
    row = QHBoxLayout()
    row.setSpacing(10)
    for i, (text, symbol) in enumerate(options):
        btn = button(text, symbol, style=style)
        btn.setCheckable(True)
        group.addButton(btn, i)
        row.addWidget(btn, 1)
    group.button(0).setChecked(True)
    layout.addLayout(row)
    return group


def dropdown(items, default, label):
    box = QComboBox()
    box.setView(QListView())
    box.addItems(items)
    box.setCurrentText(default)
    box.setAccessibleName(label)
    box.setMinimumHeight(54)
    box.setCursor(Qt.CursorShape.PointingHandCursor)
    box.setMaxVisibleItems(8)
    return box


class SearchWindow(QWidget):
    def __init__(self, results=None):
        super().__init__()
        self.results = (results or results_directory()).resolve()
        self.setWindowTitle("Buscar propiedades")
        self.setWindowIcon(icon("house", GREEN, 64))
        self.setStyleSheet((BASE / "interfaz.qss").read_text(encoding="utf-8")
                           .replace("@icons", ICONS.as_posix()))
        self.process = QProcess(self)
        self.process.setProcessChannelMode(QProcess.ProcessChannelMode.MergedChannels)
        self.process.readyReadStandardOutput.connect(self.read_progress)
        self.process.finished.connect(self.finished)
        self.process.errorOccurred.connect(self.process_error)
        self.kill_timer = QTimer(self)
        self.kill_timer.setSingleShot(True)
        self.kill_timer.timeout.connect(self.process.kill)
        self.closing = False

        # En pantallas con escala alta, los controles siguen accesibles al desplazarse.
        frame = QVBoxLayout(self)
        frame.setContentsMargins(0, 0, 0, 0)
        self.scroll = QScrollArea()
        self.scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.scroll.setWidgetResizable(True)
        frame.addWidget(self.scroll)
        content = QWidget()
        layout = QVBoxLayout(content)
        layout.setContentsMargins(36, 28, 36, 18)
        layout.setSpacing(16)
        header = QHBoxLayout()
        header.setSpacing(16)
        logo = QLabel(objectName="logo", alignment=CENTER)
        logo.setFixedSize(64, 64)
        logo.setPixmap(icon("house", "white", 40).pixmap(40, 40))
        header.addWidget(logo)
        titles = QVBoxLayout()
        titles.setSpacing(2)
        titles.addWidget(QLabel("Portal Inmobiliario", objectName="brand"))
        titles.addWidget(QLabel("Buscar propiedades", objectName="title"))
        header.addLayout(titles, 1)
        layout.addLayout(header)
        self.pages = QStackedWidget()
        self.form = self.build_form()
        self.status = self.build_status()
        self.pages.addWidget(self.form)
        self.pages.addWidget(self.status)
        layout.addWidget(self.pages, 1)
        self.folder = button("Abrir carpeta de resultados", "folder-open",
                             lambda: self.open_path(self.results), "folder")
        layout.addWidget(self.folder)
        self.scroll.setWidget(content)
        self.setMinimumSize(520, 380)
        self.resize(680, min(656, self.screen().availableGeometry().height() - 60))

    def build_form(self):
        form = QWidget()
        layout = QVBoxLayout(form)
        layout.setContentsMargins(0, 6, 0, 0)
        layout.setSpacing(10)
        self.mode = choices(layout, [("Por comuna", "map-pin"), ("Con enlace", "link")], "tab")
        layout.addSpacing(8)
        self.inputs = QStackedWidget()
        by_area = QWidget()
        fields = QVBoxLayout(by_area)
        fields.setContentsMargins(0, 0, 0, 0)
        fields.setSpacing(9)
        fields.addWidget(QLabel("Tipo de propiedad en venta"))
        self.kind = choices(fields, [("Casas", "house"), ("Departamentos", "building-2")])
        fields.addSpacing(7)
        fields.addWidget(QLabel("Comuna"))
        self.comuna = dropdown(COMUNAS, "Las Condes", "Comuna")
        fields.addWidget(self.comuna)
        self.inputs.addWidget(by_area)

        by_link = QWidget()
        fields = QVBoxLayout(by_link)
        fields.setContentsMargins(0, 0, 0, 0)
        fields.addWidget(QLabel("Enlace de la búsqueda en Portal Inmobiliario"))
        entry = QHBoxLayout()
        self.link = QLineEdit()
        self.link.setMinimumHeight(54)
        self.link.setAccessibleName("Enlace de la búsqueda")
        self.link.setPlaceholderText("https://www.portalinmobiliario.com/…")
        self.link.setClearButtonEnabled(True)
        self.link.returnPressed.connect(self.start)
        self.link.textChanged.connect(lambda: self.warning.clear())
        entry.addWidget(self.link, 1)
        self.paste = button("Pegar", "clipboard-paste", self.paste_link)
        entry.addWidget(self.paste)
        fields.addLayout(entry)
        self.warning = QLabel(objectName="warning", wordWrap=True)
        fields.addWidget(self.warning, 1)
        self.inputs.addWidget(by_link)
        self.mode.idClicked.connect(self.switch_mode)
        layout.addWidget(self.inputs)
        layout.addSpacing(5)
        layout.addWidget(QLabel("Máximo de avisos"))
        self.limit = dropdown(["50", "100", "300", "500", "1000"], "300", "Máximo de avisos")
        layout.addWidget(self.limit)
        layout.addStretch()
        self.search = button("Buscar y crear Excel", "search", self.start, "primary")
        layout.addWidget(self.search)
        return form

    def build_status(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(16)
        layout.addStretch()
        self.symbol = QLabel(alignment=CENTER)
        self.heading = QLabel(objectName="heading", alignment=CENTER, wordWrap=True)
        self.detail = QLabel(objectName="detail", alignment=CENTER, wordWrap=True)
        self.progress = QProgressBar()
        self.progress.setRange(0, 0)
        self.progress.setTextVisible(False)
        self.progress.setAccessibleName("Búsqueda en curso")
        self.progress.setFixedHeight(12)
        for widget in (self.symbol, self.heading, self.detail, self.progress):
            layout.addWidget(widget)
        layout.addStretch()
        self.stop = button("Detener búsqueda", "square", self.cancel)
        self.open_excel = button("Abrir Excel", "file-spreadsheet",
                                 lambda: self.open_path(self.output), "primary")
        self.back = button("Nueva búsqueda", "arrow-left", self.new_search)
        for widget in (self.stop, self.open_excel, self.back):
            layout.addWidget(widget)
        return page

    def switch_mode(self, index):
        self.inputs.setCurrentIndex(index)
        if index == 1:
            self.link.setFocus()

    def paste_link(self):
        text = QApplication.clipboard().text().strip()
        if text:
            self.link.setText(text)
            self.link.setCursorPosition(0)
        else:
            self.link.clear()
            self.warning.setText("No hay un enlace copiado. Copia el enlace de la búsqueda.")
        self.link.setFocus()

    def new_search(self):
        self.pages.setCurrentWidget(self.form)
        self.scroll.verticalScrollBar().setValue(0)
        self.mode.checkedButton().setFocus()

    def open_path(self, path):
        try:
            self.results.mkdir(parents=True, exist_ok=True)
            if path.exists() and QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
                return
        except OSError:
            pass
        QMessageBox.warning(self, "No se pudo abrir", f"Revisa el archivo o la carpeta en:\n{path}")

    def start(self):
        if self.process.state() != QProcess.ProcessState.NotRunning:
            return
        if self.mode.checkedId() == 0:
            kind = ("casa", "departamento")[self.kind.checkedId()]
            url = sale_url(self.comuna.currentText(), kind)
        else:
            url = parse_listing_url(self.link.text())
            if not url:
                self.warning.setText("El enlace no es válido. Copia la dirección de una búsqueda de Portal Inmobiliario.")
                self.link.setFocus()
                self.link.selectAll()
                return

        self.output = None
        self.cancelled = False
        self.buffer = b""
        self.result = {}
        self.pages.setCurrentWidget(self.status)
        self.scroll.verticalScrollBar().setValue(0)
        self.open_excel.hide()
        self.back.hide()
        self.stop.show()
        self.stop.setEnabled(True)
        self.progress.show()
        self.folder.setEnabled(False)
        self.symbol.setPixmap(icon("search", GREEN, 56).pixmap(56, 56))
        self.heading.setText("Preparando la búsqueda…")
        self.detail.setText(f"Hasta {self.limit.currentText()} avisos")

        work = self.results / ".progreso"
        try:
            work.mkdir(parents=True, exist_ok=True)
        except OSError:
            self.finish_screen("No se puede guardar el Excel", "Revisa los permisos de la carpeta Resultados.")
            return
        day = datetime.now(CHILE_TZ).date()
        key = hashlib.sha256(url.encode()).hexdigest()[:16]
        env = QProcessEnvironment.systemEnvironment()
        env.insert("LISTING_URL", url)
        env.insert("MAX_LISTINGS", self.limit.currentText())
        env.insert("PROPERTY_TYPE", "auto")
        env.insert("HEADLESS", "true")
        env.insert("SCRAPER_GUI", "1")
        env.insert("CHECKPOINT_FILE", str(work / f"{day}-{key}.json"))
        cache = work if sys.platform == "win32" else BASE
        env.insert("UF_CACHE_FILE", str(cache / ".uf_cache.json"))
        env.insert("OUTPUT_XLSX", str(self.results / f"{build_search_slug(url)}_{day}.xlsx"))
        self.process.setProcessEnvironment(env)
        self.process.setWorkingDirectory(str(work))
        self.process.start(worker_python(), ["-B", "-u", "-X", "utf8", str(BASE / "searchdatahouse.py")])

    def read_progress(self):
        self.buffer += bytes(self.process.readAllStandardOutput())
        while b"\n" in self.buffer:
            line, self.buffer = self.buffer.split(b"\n", 1)
            if self.cancelled or not line.startswith(b"GUI:"):
                continue
            data = json.loads(line[4:])
            event = data["event"]
            if event == "uf":
                self.heading.setText("Consultando la UF de hoy…")
            elif event == "search":
                self.heading.setText("Buscando propiedades…")
                self.detail.setText(f"Avisos encontrados: {data['count']}")
            elif event == "export":
                self.heading.setText("Guardando el Excel…")
                self.detail.setText(f"Avisos encontrados: {data['count']}")
                self.stop.setEnabled(False)
            elif event in ("empty", "done", "no_browser"):
                self.result = data

    def process_error(self, error):
        if error == QProcess.ProcessError.FailedToStart:
            self.finish_screen("No se pudo iniciar la búsqueda", "Cierra la aplicación y vuelve a abrirla.")

    def finished(self, code, status):
        self.kill_timer.stop()
        self.read_progress()
        if self.closing:
            self.close()
        elif self.cancelled:
            self.finish_screen("Búsqueda detenida", "Puedes volver a buscar con las mismas opciones.")
        elif self.result.get("event") == "no_browser":
            self.finish_screen("Falta un navegador", "Instala Google Chrome o Microsoft Edge y vuelve a buscar.")
        elif code or status != QProcess.ExitStatus.NormalExit or not self.result:
            message = ("Revisa los permisos de la carpeta Resultados." if not self.stop.isEnabled()
                       else "Revisa tu conexión a internet y vuelve a intentarlo. El portal podría no estar disponible.")
            self.finish_screen("No se pudo completar la búsqueda", message)
        elif self.result["event"] == "empty":
            self.finish_screen("Sin resultados", "No se encontraron avisos. Prueba con otra búsqueda.")
        else:
            self.output = Path(self.result["path"])
            count = self.result["count"]
            detail = "1 aviso guardado" if count == 1 else f"{count} avisos guardados"
            if not self.result["uf_available"]:
                detail += "\nNo se pudo obtener la UF de hoy. Los precios en pesos quedaron sin convertir."
            self.finish_screen("Tu Excel está listo", detail)

    def finish_screen(self, title, message):
        success = self.output is not None
        symbol, color = ("circle-check", GREEN) if success else ("circle-alert", "#99420D")
        self.symbol.setPixmap(icon(symbol, color, 64).pixmap(64, 64))
        self.heading.setText(title)
        self.detail.setText(message)
        self.progress.hide()
        self.folder.setEnabled(True)
        self.stop.hide()
        self.open_excel.setVisible(success)
        self.back.setText("Nueva búsqueda" if success else "Volver a la búsqueda")
        self.back.show()
        (self.open_excel if success else self.back).setFocus()

    def cancel(self):
        self.cancelled = True
        self.heading.setText("Deteniendo la búsqueda…")
        self.stop.setEnabled(False)
        self.kill_timer.start(3000)
        self.process.terminate()

    def closeEvent(self, event):
        if self.process.state() == QProcess.ProcessState.NotRunning:
            event.accept()
        else:
            event.ignore()
            self.closing = True
            if self.stop.isEnabled():
                self.cancel()


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setApplicationName("Buscar propiedades")
    app.setStyle("Fusion")
    window = SearchWindow()
    window.show()
    sys.exit(app.exec())
