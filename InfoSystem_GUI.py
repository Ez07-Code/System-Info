"""Inventario de sistema para Windows, con ventana PyQt5 y modo silencioso."""

import argparse
import datetime
import os
import socket
import sys
import threading
import traceback
from pathlib import Path

from PyQt5.QtCore import Qt, QSettings, QThread, pyqtSignal
from PyQt5.QtGui import QIcon
from PyQt5.QtWidgets import (
    QApplication,
    QCheckBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

import InfoSystem_backend as backend
import report_generator as reporter

INFO_GROUPS = [
    ("General y red", ("system", "network", "network_adapters")),
    ("BIOS y número de serie", ("bios",)),
    ("Procesador (CPU)", ("cpu",)),
    ("Memoria RAM", ("ram", "memory_modules")),
    ("Discos", ("disks", "volumes")),
    ("Sistema operativo", ("os",)),
    ("Seguridad y cumplimiento", ("bitlocker", "tpm", "secure_boot", "local_admins", "pending_reboot")),
    ("Impresoras", ("printers",)),
    ("Programas instalados", ("software",)),
]

GROUP_TIPS = {
    "General y red": "Fabricante, modelo, UUID, usuario, dominio y direcciones.",
    "BIOS y número de serie": "Fabricante de la BIOS, versión, fecha y número de serie.",
    "Procesador (CPU)": "Modelo, generación, núcleos y caché de todos los zócalos.",
    "Memoria RAM": "Capacidad usable, velocidad y cada módulo instalado.",
    "Discos": "Discos físicos, estado de salud y espacio libre por volumen.",
    "Sistema operativo": "Edición, compilación, instalación y último arranque.",
    "Seguridad y cumplimiento": (
        "BitLocker, TPM, arranque seguro, administradores locales y reinicio pendiente. "
        "BitLocker y el TPM pueden pedir permisos de administrador."
    ),
    "Impresoras": "Cola, puerto, uso compartido y si la impresora es de red.",
    "Programas instalados": (
        "Lee el registro de desinstalación. No usa Win32_Product, "
        "que es lento y puede reparar instaladores MSI."
    ),
}

SETTINGS_VERSION = "2.1"

FORMATS = (
    ("HTML", "html"),
    ("PDF", "pdf"),
    ("Excel", "excel"),
    ("JSON", "json"),
)

STYLESHEET = """
QMainWindow, QWidget {
    background: #f4f6f8;
    color: #1f2933;
    font-family: "Segoe UI";
    font-size: 10pt;
}
QFrame#header {
    background: #ffffff;
    border: 1px solid #d9e2ec;
    border-radius: 8px;
}
QLabel#headerTitle {
    font-size: 18pt;
    font-weight: 700;
    color: #1f4e79;
}
QLabel#headerSub {
    color: #52606d;
}
QLabel#credit {
    color: #52606d;
}
QLabel#credit a {
    color: #1f4e79;
    text-decoration: none;
}
QLabel#credit a:hover {
    text-decoration: underline;
}
QGroupBox {
    background: #ffffff;
    border: 1px solid #d9e2ec;
    border-radius: 8px;
    margin-top: 14px;
    padding: 14px 12px 12px 12px;
    font-weight: 600;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 12px;
    padding: 0 4px;
    color: #1f4e79;
}
QCheckBox {
    font-weight: 400;
    spacing: 8px;
}
QLineEdit {
    background: #ffffff;
    border: 1px solid #bcccdc;
    border-radius: 4px;
    padding: 6px 8px;
    selection-background-color: #1f4e79;
}
QLineEdit:focus {
    border: 1px solid #1f4e79;
}
QPushButton {
    background: #e4e7eb;
    border: 1px solid #bcccdc;
    border-radius: 4px;
    padding: 8px 14px;
}
QPushButton:hover {
    background: #d9e2ec;
}
QPushButton:disabled {
    color: #9aa5b1;
}
QPushButton#primary {
    background: #1f4e79;
    color: white;
    border: 1px solid #1f4e79;
    font-weight: 600;
}
QPushButton#primary:hover {
    background: #163a5f;
}
QPushButton#primary:disabled {
    background: #9fb3c8;
    color: #f0f4f8;
    border: 1px solid #9fb3c8;
}
QPlainTextEdit {
    background: #102a43;
    color: #f0f4f8;
    border: none;
    border-radius: 6px;
    font-family: Consolas, "Cascadia Mono", monospace;
    font-size: 9pt;
    padding: 8px;
}
QProgressBar {
    border: 1px solid #bcccdc;
    border-radius: 4px;
    background: #ffffff;
    text-align: center;
    min-height: 18px;
}
QProgressBar::chunk {
    background: #1f4e79;
    border-radius: 3px;
}
"""


def load_app_icon():
    icon = QIcon()
    png = resource_path("systeminfo.png")
    ico = resource_path("SysInf.ico")
    if png.exists():
        icon.addFile(str(png))
    if ico.exists():
        icon.addFile(str(ico))
    return icon


def application_dir():
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def resource_path(name):
    candidates = []
    bundle = getattr(sys, "_MEIPASS", None)
    if bundle:
        candidates.append(Path(bundle) / name)
    candidates.append(application_dir() / name)
    candidates.append(Path(__file__).resolve().parent / name)
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return candidates[0]


def default_output_dir():
    documents = Path.home() / "Documents"
    root = documents if documents.exists() else Path.home()
    return root / "ReportesSistema"


def all_section_keys():
    keys = []
    for _label, group_keys in INFO_GROUPS:
        for key in group_keys:
            if key not in keys:
                keys.append(key)
    return keys


def build_meta(company="", technician="", asset=""):
    try:
        hostname = socket.gethostname()
    except OSError:
        hostname = "equipo"
    return {
        "aplicacion": backend.APP_NAME,
        "version": backend.APP_VERSION,
        "generado": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "hostname": hostname,
        "empresa": company.strip(),
        "tecnico": technician.strip(),
        "codigo_activo": asset.strip(),
    }


def resolve_sections(text):
    if not text or text.strip().lower() == "all":
        return all_section_keys()
    wanted = [part.strip().lower() for part in text.split(",") if part.strip()]
    known = all_section_keys()
    missing = [item for item in wanted if item not in known]
    if missing:
        names = ", ".join(missing)
        valid = ", ".join(known)
        raise ValueError(f"Secciones desconocidas: {names}. Válidas: {valid}")
    return [key for key in known if key in wanted]


def resolve_formats(text):
    formats = [part.strip().lower() for part in text.split(",") if part.strip()]
    if not formats:
        raise ValueError("Indique al menos un formato: html, pdf, excel, json.")
    return formats


class ReportWorker(QThread):
    progress = pyqtSignal(int, str)
    succeeded = pyqtSignal(list, str)
    failed = pyqtSignal(str)
    cancelled = pyqtSignal()

    def __init__(self, section_keys, formats, output_dir, meta):
        super().__init__()
        self.section_keys = list(section_keys)
        self.formats = list(formats)
        self.output_dir = output_dir
        self.meta = dict(meta)
        self._cancel = threading.Event()

    def cancel(self):
        self._cancel.set()

    def run(self):
        try:
            def on_progress(done, total, message):
                percent = int((done / total) * 85) if total else 0
                self.progress.emit(min(percent, 85), message)

            data = backend.collect(
                self.section_keys,
                progress=on_progress,
                cancel_event=self._cancel,
            )
            if self._cancel.is_set():
                self.cancelled.emit()
                return
            self.progress.emit(90, "Generando archivos...")
            files, problems = reporter.write_reports(
                data,
                self.output_dir,
                self.formats,
                self.meta,
            )
            self.progress.emit(100, "Reporte generado.")
            self.succeeded.emit(files, "\n".join(problems))
        except backend.CollectionCancelled:
            self.cancelled.emit()
        except Exception:
            self.failed.emit(traceback.format_exc())


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.settings = QSettings("SystemInfoReporter", "Inventario")
        self.worker = None
        self.section_boxes = {}
        self.format_boxes = {}
        self.setWindowTitle(f"{backend.APP_NAME} {backend.APP_VERSION}")
        self.setMinimumSize(1000, 760)
        self.setWindowIcon(load_app_icon())
        self._build_ui()
        self._restore_settings()
        backend.setup_logging()
        self._append_log(f"Registro: {backend.log_file_path()}")
        self._append_log("Listo para generar el reporte.")

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(16, 16, 16, 12)
        root.setSpacing(12)

        header = QFrame()
        header.setObjectName("header")
        header_layout = QHBoxLayout(header)
        titles = QVBoxLayout()
        title = QLabel(backend.APP_NAME)
        title.setObjectName("headerTitle")
        subtitle = QLabel("Inventario local de hardware y software para Windows")
        subtitle.setObjectName("headerSub")
        titles.addWidget(title)
        titles.addWidget(subtitle)
        version = QLabel(backend.APP_VERSION)
        version.setObjectName("headerSub")
        header_layout.addLayout(titles)
        header_layout.addStretch(1)
        header_layout.addWidget(version, alignment=Qt.AlignTop)
        root.addWidget(header)

        content = QHBoxLayout()
        content.setSpacing(12)
        content.addWidget(self._build_sections(), 3)
        content.addWidget(self._build_output(), 4)
        root.addLayout(content)

        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setFormat("%p%")
        root.addWidget(self.progress)

        self.status_label = QLabel("Listo para generar el reporte.")
        root.addWidget(self.status_label)

        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setMaximumBlockCount(400)
        self.log.setMinimumHeight(140)
        root.addWidget(self.log, 1)

        buttons = QHBoxLayout()
        self.generate_button = QPushButton("Generar reporte")
        self.generate_button.setObjectName("primary")
        self.generate_button.setDefault(True)
        self.generate_button.clicked.connect(self.start_report)
        self.cancel_button = QPushButton("Cancelar")
        self.cancel_button.setEnabled(False)
        self.cancel_button.clicked.connect(self.cancel_report)
        self.folder_button = QPushButton("Abrir carpeta")
        self.folder_button.clicked.connect(self.open_output_folder)
        buttons.addWidget(self.generate_button, 2)
        buttons.addWidget(self.cancel_button, 1)
        buttons.addWidget(self.folder_button, 1)
        root.addLayout(buttons)

        credit = QLabel(
            '© <a href="https://github.com/Ez07-Code/System-Info">Ez07-Code</a>'
        )
        credit.setObjectName("credit")
        credit.setAlignment(Qt.AlignCenter)
        credit.setTextFormat(Qt.RichText)
        credit.setOpenExternalLinks(True)
        credit.setTextInteractionFlags(Qt.LinksAccessibleByMouse)
        root.addWidget(credit)

    def _build_sections(self):
        box = QGroupBox("1. Información a incluir")
        layout = QVBoxLayout(box)
        actions = QHBoxLayout()
        self.select_all_button = QPushButton("Todas")
        self.select_none_button = QPushButton("Ninguna")
        self.select_all_button.clicked.connect(lambda: self._set_sections(True))
        self.select_none_button.clicked.connect(lambda: self._set_sections(False))
        actions.addWidget(self.select_all_button)
        actions.addWidget(self.select_none_button)
        layout.addLayout(actions)

        grid = QGridLayout()
        grid.setVerticalSpacing(8)
        for index, (label, _keys) in enumerate(INFO_GROUPS):
            checkbox = QCheckBox(label)
            checkbox.setChecked(True)
            checkbox.setToolTip(GROUP_TIPS.get(label, ""))
            self.section_boxes[label] = checkbox
            grid.addWidget(checkbox, index // 2, index % 2)
        layout.addLayout(grid)
        layout.addStretch(1)
        return box

    def _build_output(self):
        box = QGroupBox("2. Salida del reporte")
        layout = QVBoxLayout(box)

        format_row = QHBoxLayout()
        for label, key in FORMATS:
            checkbox = QCheckBox(label)
            checkbox.setChecked(True)
            self.format_boxes[key] = checkbox
            format_row.addWidget(checkbox)
        layout.addLayout(format_row)

        layout.addWidget(QLabel("Carpeta de salida"))
        folder_row = QHBoxLayout()
        self.output_edit = QLineEdit()
        self.browse_button = QPushButton("Examinar...")
        self.browse_button.clicked.connect(self.choose_output_dir)
        folder_row.addWidget(self.output_edit, 1)
        folder_row.addWidget(self.browse_button)
        layout.addLayout(folder_row)

        self.company_edit = self._labeled_field(layout, "Empresa", "Opcional")
        self.technician_edit = self._labeled_field(layout, "Técnico", "Opcional")
        self.asset_edit = self._labeled_field(layout, "Código de activo", "Opcional. Se imprime en el reporte.")
        note = QLabel(
            "Para enviar a una carpeta de red, el usuario actual debe tener permisos de escritura en esa carpeta."
        )
        note.setWordWrap(True)
        note.setObjectName("headerSub")
        layout.addWidget(note)
        layout.addStretch(1)
        return box

    def _labeled_field(self, layout, label, placeholder):
        layout.addWidget(QLabel(label))
        field = QLineEdit()
        field.setPlaceholderText(placeholder)
        field.setMaxLength(120)
        layout.addWidget(field)
        return field

    def _set_sections(self, checked):
        for checkbox in self.section_boxes.values():
            checkbox.setChecked(checked)

    def _string_list(self, value):
        if value is None:
            return None
        if isinstance(value, str):
            return [value]
        return [str(item) for item in value]

    def _setting_text(self, key):
        value = self.settings.value(key, "")
        if value is None:
            return ""
        return str(value)

    def _restore_settings(self):
        output = self._setting_text("output_dir") or str(default_output_dir())
        self.output_edit.setText(output)
        self.company_edit.setText(self._setting_text("company"))
        self.technician_edit.setText(self._setting_text("technician"))
        self.asset_edit.setText(self._setting_text("asset_tag"))

        groups = self._string_list(self.settings.value("groups"))
        if groups is not None:
            selected = set(groups)
            for label, checkbox in self.section_boxes.items():
                checkbox.setChecked(label in selected)
            if self._setting_text("settings_version") != SETTINGS_VERSION:
                compliance = self.section_boxes.get("Seguridad y cumplimiento")
                if compliance is not None:
                    compliance.setChecked(True)
        formats = self._string_list(self.settings.value("formats"))
        if formats is not None:
            selected = {item.lower() for item in formats}
            for key, checkbox in self.format_boxes.items():
                checkbox.setChecked(key in selected)

        geometry = self.settings.value("geometry")
        if geometry is not None:
            try:
                self.restoreGeometry(geometry)
            except TypeError:
                pass

    def _save_settings(self):
        self.settings.setValue("output_dir", self.output_edit.text().strip())
        self.settings.setValue("company", self.company_edit.text().strip())
        self.settings.setValue("technician", self.technician_edit.text().strip())
        self.settings.setValue("asset_tag", self.asset_edit.text().strip())
        self.settings.setValue(
            "groups",
            [label for label, checkbox in self.section_boxes.items() if checkbox.isChecked()],
        )
        self.settings.setValue(
            "formats",
            [key for key, checkbox in self.format_boxes.items() if checkbox.isChecked()],
        )
        self.settings.setValue("geometry", self.saveGeometry())
        self.settings.setValue("settings_version", SETTINGS_VERSION)

    def _selected_keys(self):
        keys = []
        for label, group_keys in INFO_GROUPS:
            if self.section_boxes[label].isChecked():
                keys.extend(group_keys)
        return keys

    def _selected_formats(self):
        return [key for key, checkbox in self.format_boxes.items() if checkbox.isChecked()]

    def _append_log(self, message):
        stamp = datetime.datetime.now().strftime("%H:%M:%S")
        self.log.appendPlainText(f"{stamp}  {message}")

    def _set_busy(self, busy):
        self.generate_button.setEnabled(not busy)
        self.cancel_button.setEnabled(busy)
        self.select_all_button.setEnabled(not busy)
        self.select_none_button.setEnabled(not busy)
        self.browse_button.setEnabled(not busy)
        self.output_edit.setEnabled(not busy)
        self.company_edit.setEnabled(not busy)
        self.technician_edit.setEnabled(not busy)
        self.asset_edit.setEnabled(not busy)
        for checkbox in list(self.section_boxes.values()) + list(self.format_boxes.values()):
            checkbox.setEnabled(not busy)

    def choose_output_dir(self):
        current = self.output_edit.text().strip() or str(default_output_dir())
        directory = QFileDialog.getExistingDirectory(self, "Carpeta de reportes", current)
        if directory:
            self.output_edit.setText(directory)

    def open_output_folder(self):
        path = Path(self.output_edit.text().strip() or default_output_dir())
        try:
            path.mkdir(parents=True, exist_ok=True)
            os.startfile(path)
        except OSError as exc:
            QMessageBox.critical(self, "Carpeta de salida", f"No se pudo abrir la carpeta:\n{exc}")

    def _validate_output_dir(self):
        raw = self.output_edit.text().strip()
        if not raw:
            QMessageBox.critical(self, "Carpeta de salida", "Indique una carpeta para guardar los reportes.")
            return None
        path = Path(raw)
        probe = None
        try:
            path.mkdir(parents=True, exist_ok=True)
            probe = path / ".systeminfo_write_test"
            probe.write_text("ok", encoding="utf-8")
            probe.unlink()
        except OSError as exc:
            QMessageBox.critical(
                self,
                "Carpeta de salida",
                f"No se puede escribir en la carpeta seleccionada:\n{exc}",
            )
            return None
        finally:
            if probe is not None and probe.exists():
                try:
                    probe.unlink()
                except OSError:
                    pass
        return path

    def start_report(self):
        section_keys = self._selected_keys()
        formats = self._selected_formats()
        if not section_keys:
            QMessageBox.critical(self, "Datos incompletos", "Seleccione al menos una categoría de información.")
            return
        if not formats:
            QMessageBox.critical(self, "Datos incompletos", "Seleccione al menos un formato de salida.")
            return
        output = self._validate_output_dir()
        if output is None:
            return

        self._save_settings()
        meta = build_meta(
            self.company_edit.text(),
            self.technician_edit.text(),
            self.asset_edit.text(),
        )
        self.progress.setValue(0)
        self.status_label.setText("Iniciando recolección...")
        self._append_log(f"Salida: {output}")
        self._set_busy(True)

        self.worker = ReportWorker(section_keys, formats, str(output), meta)
        self.worker.progress.connect(self._on_progress)
        self.worker.succeeded.connect(self._on_success)
        self.worker.failed.connect(self._on_failure)
        self.worker.cancelled.connect(self._on_cancelled)
        self.worker.finished.connect(lambda: self._set_busy(False))
        self.worker.start()

    def cancel_report(self):
        if self.worker and self.worker.isRunning():
            self.worker.cancel()
            self.status_label.setText("Cancelando...")
            self._append_log("Cancelación solicitada. Se detendrá al terminar la consulta en curso.")

    def _on_progress(self, percent, message):
        self.progress.setValue(percent)
        self.status_label.setText(message)
        self._append_log(message)

    def _on_success(self, files, warning):
        self.progress.setValue(100)
        self.status_label.setText("Reporte generado.")
        for path in files:
            self._append_log(path)
        if warning:
            self._append_log(warning)
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Warning if warning else QMessageBox.Information)
        box.setWindowTitle("Reportes generados")
        box.setText("Se generaron los archivos de inventario.")
        if warning:
            box.setInformativeText("Algunos formatos no se pudieron crear:\n" + warning)
        else:
            box.setInformativeText("\n".join(Path(path).name for path in files))
        box.setDetailedText("\n".join(files))
        open_button = box.addButton("Abrir carpeta", QMessageBox.ActionRole)
        box.addButton(QMessageBox.Ok)
        box.exec_()
        if box.clickedButton() is open_button:
            self.open_output_folder()

    def _on_failure(self, details):
        self.status_label.setText("No se pudo generar el reporte.")
        self._append_log(details)
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Critical)
        box.setWindowTitle("Error")
        box.setText("Ocurrió un error al generar el inventario.")
        box.setInformativeText(f"El detalle quedó en el registro:\n{backend.log_file_path()}")
        box.setDetailedText(details)
        box.exec_()
        backend.setup_logging().error("Fallo de generación:\n%s", details)

    def _on_cancelled(self):
        self.progress.setValue(0)
        self.status_label.setText("Generación cancelada.")
        self._append_log("Generación cancelada.")

    def closeEvent(self, event):
        if self.worker and self.worker.isRunning():
            box = QMessageBox(self)
            box.setWindowTitle("Generación en curso")
            box.setText("Hay un inventario en curso. ¿Desea cancelarlo y cerrar?")
            box.setStandardButtons(QMessageBox.Yes | QMessageBox.No)
            box.setDefaultButton(QMessageBox.No)
            box.button(QMessageBox.Yes).setText("Cancelar y cerrar")
            box.button(QMessageBox.No).setText("Seguir trabajando")
            if box.exec_() != QMessageBox.Yes:
                event.ignore()
                return
            self.worker.cancel()
            self.worker.blockSignals(True)
            self.worker.wait(4000)
        self._save_settings()
        event.accept()


def run_silent(args):
    logger = backend.setup_logging()
    try:
        sections = resolve_sections(args.sections)
        formats = resolve_formats(args.formats)
    except ValueError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2
    output = args.output or str(default_output_dir())
    meta = build_meta(args.company, args.technician, args.asset_tag)
    logger.info("Modo silencioso. Salida: %s", output)
    try:
        data = backend.collect(sections)
        files, problems = reporter.write_reports(data, output, formats, meta)
    except Exception as exc:
        logger.exception("Modo silencioso falló")
        print(f"Error: {exc}", file=sys.stderr)
        print(f"Registro: {backend.log_file_path()}", file=sys.stderr)
        return 1
    for path in files:
        print(path)
        logger.info("Archivo generado: %s", path)
    for problem in problems:
        print(f"Aviso: {problem}", file=sys.stderr)
        logger.error("Aviso de formato: %s", problem)
    return 0


def parse_args(argv):
    parser = argparse.ArgumentParser(
        description="Inventario local de hardware y software de Windows."
    )
    parser.add_argument("--silent", action="store_true", help="Genera los reportes sin abrir la ventana.")
    parser.add_argument("--output", help="Carpeta donde se guardan los archivos.")
    parser.add_argument("--formats", default="html,pdf,excel,json", help="html,pdf,excel,json separados por coma.")
    parser.add_argument("--sections", default="all", help="Claves separadas por coma, o all.")
    parser.add_argument("--company", default="", help="Empresa que se imprime en el reporte.")
    parser.add_argument("--technician", default="", help="Técnico que se imprime en el reporte.")
    parser.add_argument("--asset-tag", default="", help="Código de activo que se imprime en el reporte.")
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(sys.argv[1:] if argv is None else argv)
    if args.silent:
        return run_silent(args)

    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setApplicationName(backend.APP_NAME)
    app.setOrganizationName("SystemInfoReporter")
    app.setOrganizationDomain("github.com/Ez07-Code")
    app.setWindowIcon(load_app_icon())
    app.setStyleSheet(STYLESHEET)
    window = MainWindow()
    window.show()
    return app.exec_()


if __name__ == "__main__":
    sys.exit(main())
