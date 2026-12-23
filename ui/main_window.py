from __future__ import annotations

import os
import subprocess
import sys
import traceback
from pathlib import Path

from PySide6.QtCore import QObject, Qt, QThread, Signal
from PySide6.QtGui import QFont, QIcon
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QPlainTextEdit,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

from core.service import GenerationResult, generate_reports


class Worker(QObject):
    finished = Signal(object)
    failed = Signal(str)

    def __init__(self, source_path: str, output_base: str | None):
        super().__init__()
        self.source_path = source_path
        self.output_base = output_base

    def run(self):
        try:
            result = generate_reports(self.source_path, self.output_base)
            self.finished.emit(result)
        except Exception:
            self.failed.emit(traceback.format_exc())


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Generador de Reportes de Morosos")
        self.resize(1120, 760)
        self.setMinimumSize(980, 680)
        self._thread: QThread | None = None
        self._worker: Worker | None = None
        self._last_output_dir: Path | None = None

        self._apply_base_style()

        root = QWidget()
        root.setObjectName("root")
        self.setCentralWidget(root)
        layout = QVBoxLayout(root)
        layout.setContentsMargins(24, 24, 24, 24)
        layout.setSpacing(16)

        header = QFrame()
        header.setObjectName("headerCard")
        header_layout = QVBoxLayout(header)
        header_layout.setContentsMargins(20, 18, 20, 18)
        header_layout.setSpacing(6)

        title = QLabel("Reportes de Efectos por Cobrar / Morosos")
        title.setObjectName("title")
        header_layout.addWidget(title)

        subtitle = QLabel(
            "Carga el reporte base en Excel y genera automáticamente la cartelera de morosos (XLSX) "
            "y el estado de efectos por cobrar agrupado (PDF). Cada ejecución crea una carpeta nueva."
        )
        subtitle.setWordWrap(True)
        subtitle.setObjectName("subtitle")
        header_layout.addWidget(subtitle)
        layout.addWidget(header)

        content = QHBoxLayout()
        content.setSpacing(16)

        form_card = self._make_card("1. Datos de entrada")
        form_layout = QGridLayout()
        form_layout.setHorizontalSpacing(12)
        form_layout.setVerticalSpacing(12)
        form_layout.setColumnStretch(1, 1)

        lbl_source = QLabel("Reporte base (.xlsx)")
        lbl_source.setObjectName("fieldLabel")
        form_layout.addWidget(lbl_source, 0, 0, alignment=Qt.AlignTop)
        self.source_edit = QLineEdit()
        self.source_edit.setPlaceholderText("Selecciona el archivo 'efectos por cobrar al ...xlsx'")
        self.source_edit.setMinimumHeight(44)
        self.source_edit.setClearButtonEnabled(True)
        form_layout.addWidget(self.source_edit, 0, 1)
        btn_browse = QPushButton("Buscar archivo")
        btn_browse.setObjectName("secondaryButton")
        btn_browse.setMinimumHeight(44)
        btn_browse.setMinimumWidth(150)
        btn_browse.clicked.connect(self.browse_source)
        form_layout.addWidget(btn_browse, 0, 2)

        lbl_out = QLabel("Carpeta de salida")
        lbl_out.setObjectName("fieldLabel")
        form_layout.addWidget(lbl_out, 1, 0, alignment=Qt.AlignTop)
        self.output_edit = QLineEdit()
        self.output_edit.setPlaceholderText("Opcional. Por defecto: 'salidas_morosos' junto al archivo cargado")
        self.output_edit.setMinimumHeight(44)
        self.output_edit.setClearButtonEnabled(True)
        form_layout.addWidget(self.output_edit, 1, 1)
        btn_out = QPushButton("Elegir carpeta")
        btn_out.setObjectName("secondaryButton")
        btn_out.setMinimumHeight(44)
        btn_out.setMinimumWidth(150)
        btn_out.clicked.connect(self.browse_output)
        form_layout.addWidget(btn_out, 1, 2)

        hint = QLabel("Consejo: usa el archivo fuente con la hoja 'ListadoCobros'.")
        hint.setObjectName("hint")
        hint.setWordWrap(True)
        form_layout.addWidget(hint, 2, 1, 1, 2)

        form_card.layout().addLayout(form_layout)
        content.addWidget(form_card, 3)

        summary_card = self._make_card("2. Resultado")
        summary_layout = QGridLayout()
        summary_layout.setHorizontalSpacing(12)
        summary_layout.setVerticalSpacing(10)

        self.status_badge = QLabel("Listo")
        self.status_badge.setObjectName("statusBadge")
        self.status_badge.setAlignment(Qt.AlignCenter)
        self.status_badge.setMinimumHeight(36)
        summary_layout.addWidget(self.status_badge, 0, 0, 1, 2)

        summary_layout.addWidget(self._summary_key("Estado:"), 1, 0)
        self.status_label = QLabel("Esperando archivo para generar reportes.")
        self.status_label.setWordWrap(True)
        self.status_label.setObjectName("statusText")
        summary_layout.addWidget(self.status_label, 1, 1)

        summary_layout.addWidget(self._summary_key("Filas procesadas:"), 2, 0)
        self.rows_value = QLabel("-")
        self.rows_value.setObjectName("summaryValue")
        summary_layout.addWidget(self.rows_value, 2, 1)

        summary_layout.addWidget(self._summary_key("Total general:"), 3, 0)
        self.total_value = QLabel("-")
        self.total_value.setObjectName("summaryValue")
        summary_layout.addWidget(self.total_value, 3, 1)

        summary_layout.addWidget(self._summary_key("Carpeta de salida:"), 4, 0, alignment=Qt.AlignTop)
        self.output_value = QLabel("-")
        self.output_value.setObjectName("summaryPath")
        self.output_value.setWordWrap(True)
        self.output_value.setTextInteractionFlags(Qt.TextSelectableByMouse)
        summary_layout.addWidget(self.output_value, 4, 1)

        summary_card.layout().addLayout(summary_layout)
        summary_card.layout().addStretch(1)
        content.addWidget(summary_card, 2)
        layout.addLayout(content)

        actions = QHBoxLayout()
        actions.setSpacing(12)
        self.btn_generate = QPushButton("Generar reportes")
        self.btn_generate.setObjectName("primaryButton")
        self.btn_generate.setMinimumHeight(48)
        self.btn_generate.setMinimumWidth(220)
        self.btn_generate.clicked.connect(self.generate)
        actions.addWidget(self.btn_generate)

        self.btn_open = QPushButton("Abrir carpeta de salida")
        self.btn_open.setObjectName("secondaryButton")
        self.btn_open.setMinimumHeight(48)
        self.btn_open.setMinimumWidth(220)
        self.btn_open.setEnabled(False)
        self.btn_open.clicked.connect(self.open_output_folder)
        actions.addWidget(self.btn_open)

        actions.addStretch(1)
        layout.addLayout(actions)

        log_card = self._make_card("Registro de actividad")
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setMinimumHeight(260)
        self.log.setObjectName("logBox")
        log_card.layout().addWidget(self.log)
        layout.addWidget(log_card, 1)

        self._log("Listo. Selecciona el reporte base para comenzar.")

    def _make_card(self, title: str) -> QFrame:
        card = QFrame()
        card.setObjectName("card")
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(18, 16, 18, 16)
        card_layout.setSpacing(12)
        label = QLabel(title)
        label.setObjectName("cardTitle")
        card_layout.addWidget(label)
        return card

    def _summary_key(self, text: str) -> QLabel:
        label = QLabel(text)
        label.setObjectName("summaryKey")
        return label

    def _apply_base_style(self):
        self.setStyleSheet(
            """
            QWidget {
                background: #f3f6fb;
                color: #1f2937;
                font-family: 'Segoe UI', 'Noto Sans', 'DejaVu Sans', sans-serif;
                font-size: 13px;
            }
            QFrame#headerCard {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #1f5fbf, stop:1 #2f7de1);
                border-radius: 12px;
            }
            QLabel#title {
                color: white;
                font-size: 28px;
                font-weight: 700;
                background: transparent;
            }
            QLabel#subtitle {
                color: #e8f1ff;
                font-size: 14px;
                background: transparent;
            }
            QFrame#card {
                background: #ffffff;
                border: 1px solid #d7e1ee;
                border-radius: 12px;
            }
            QLabel#cardTitle {
                font-size: 16px;
                font-weight: 700;
                color: #163a63;
                background: transparent;
            }
            QLabel#fieldLabel, QLabel#summaryKey {
                font-size: 13px;
                font-weight: 600;
                color: #334155;
                background: transparent;
            }
            QLabel#hint {
                color: #5b6b7f;
                font-size: 12px;
                background: transparent;
            }
            QLabel#statusText, QLabel#summaryValue, QLabel#summaryPath {
                font-size: 14px;
                color: #1f2937;
                background: transparent;
            }
            QLabel#summaryValue {
                font-weight: 700;
                color: #0f4c81;
            }
            QLabel#statusBadge {
                background: #e8f5e9;
                color: #1e7a3a;
                border: 1px solid #b9dfc3;
                border-radius: 18px;
                padding: 6px 14px;
                font-size: 13px;
                font-weight: 700;
            }
            QLineEdit {
                background: #fbfdff;
                border: 1px solid #c7d6ea;
                border-radius: 8px;
                padding: 8px 12px;
                font-size: 14px;
                color: #1f2937;
            }
            QLineEdit:focus {
                border: 2px solid #2f7de1;
                padding: 7px 11px;
            }
            QPushButton#primaryButton {
                background: #1f6feb;
                color: white;
                font-size: 15px;
                font-weight: 700;
                border: none;
                border-radius: 8px;
                padding: 10px 18px;
            }
            QPushButton#primaryButton:hover { background: #1a63d1; }
            QPushButton#primaryButton:pressed { background: #1557b7; }
            QPushButton#primaryButton:disabled { background: #9bbcf0; color: #f5f8ff; }
            QPushButton#secondaryButton {
                background: #f7faff;
                color: #1f4f82;
                font-size: 14px;
                font-weight: 600;
                border: 1px solid #bfd3ea;
                border-radius: 8px;
                padding: 10px 16px;
            }
            QPushButton#secondaryButton:hover { background: #edf4ff; }
            QPushButton#secondaryButton:pressed { background: #e2edfb; }
            QPushButton#secondaryButton:disabled { color: #8a98a8; background: #f3f5f7; border-color: #d7dde3; }
            QPlainTextEdit#logBox {
                background: #fbfcfe;
                border: 1px solid #d7e1ee;
                border-radius: 8px;
                padding: 8px;
                font-family: 'Consolas', 'DejaVu Sans Mono', monospace;
                font-size: 13px;
                color: #243447;
            }
            """
        )

    def _set_status(self, text: str, kind: str = "info"):
        self.status_label.setText(text)
        styles = {
            "info": ("#e8f5e9", "#1e7a3a", "#b9dfc3", "Listo"),
            "working": ("#fff8e6", "#a86a00", "#f2d28a", "Procesando"),
            "error": ("#fdebec", "#b42318", "#f2b8b5", "Error"),
            "done": ("#e8f5e9", "#1e7a3a", "#b9dfc3", "Completado"),
        }
        bg, fg, border, badge = styles.get(kind, styles["info"])
        self.status_badge.setText(badge)
        self.status_badge.setStyleSheet(
            f"background: {bg}; color: {fg}; border: 1px solid {border};"
            "border-radius: 18px; padding: 6px 14px; font-size: 13px; font-weight: 700;"
        )

    def _log(self, msg: str):
        self.log.appendPlainText(msg)

    def browse_source(self):
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar reporte base",
            str(Path.home()),
            "Excel (*.xlsx *.xlsm);;Todos (*.*)",
        )
        if path:
            self.source_edit.setText(path)
            # default output base next to source
            if not self.output_edit.text().strip():
                self.output_edit.setText(str(Path(path).parent / "salidas_morosos"))
            self._set_status("Archivo seleccionado. Listo para generar.", "info")
            self._log(f"Archivo seleccionado: {path}")

    def browse_output(self):
        path = QFileDialog.getExistingDirectory(self, "Seleccionar carpeta de salida", str(Path.home()))
        if path:
            self.output_edit.setText(path)
            self._log(f"Carpeta de salida: {path}")

    def generate(self):
        source = self.source_edit.text().strip()
        if not source:
            QMessageBox.warning(self, "Falta archivo", "Selecciona el reporte base (.xlsx).")
            return
        source_path = Path(source)
        if not source_path.exists():
            QMessageBox.critical(self, "Archivo no encontrado", f"No existe:\n{source_path}")
            return

        output_base = self.output_edit.text().strip() or None

        self.btn_generate.setEnabled(False)
        self.btn_open.setEnabled(False)
        self._set_status("Generando reportes, por favor espera...", "working")
        self._log("---")
        self._log(f"Cargando: {source_path}")

        self._thread = QThread(self)
        self._worker = Worker(str(source_path), output_base)
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._worker.finished.connect(self._on_success)
        self._worker.failed.connect(self._on_error)
        self._worker.finished.connect(self._thread.quit)
        self._worker.failed.connect(self._thread.quit)
        self._thread.finished.connect(self._cleanup_thread)
        self._thread.start()

    def _cleanup_thread(self):
        if self._worker:
            self._worker.deleteLater()
        if self._thread:
            self._thread.deleteLater()
        self._worker = None
        self._thread = None

    def _on_success(self, result: GenerationResult):
        self.btn_generate.setEnabled(True)
        self.btn_open.setEnabled(True)
        self._last_output_dir = result.output_dir
        self._set_status("Reportes generados correctamente.", "done")
        self.rows_value.setText(str(result.rows_count))
        self.total_value.setText(str(result.grand_total))
        self.output_value.setText(str(result.output_dir))
        self._log(f"OK - Carpeta: {result.output_dir}")
        self._log(f"  - {result.cartelera_xlsx.name}")
        self._log(f"  - {result.estado_pdf.name}")
        self._log(f"Filas procesadas: {result.rows_count} | Total general: {result.grand_total}")
        QMessageBox.information(
            self,
            "Reportes generados",
            "Se generaron 2 reportes correctamente.\n\n"
            f"Carpeta:\n{result.output_dir}\n\n"
            f"Filas: {result.rows_count}\nTotal general: {result.grand_total}",
        )

    def _on_error(self, err: str):
        self.btn_generate.setEnabled(True)
        self._set_status("Ocurrió un error al generar los reportes. Revisa el registro.", "error")
        self._log("ERROR:")
        self._log(err)
        QMessageBox.critical(self, "Error", "Ocurrió un error al generar los reportes. Revisa el registro.")

    def open_output_folder(self):
        path = self._last_output_dir
        if not path or not path.exists():
            QMessageBox.warning(self, "Carpeta no disponible", "Aún no hay una carpeta de salida válida.")
            return
        if sys.platform.startswith("win"):
            os.startfile(str(path))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])


def _resource_path(*parts: str) -> Path:
    """Resolve resource path both in dev and in PyInstaller-frozen builds."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
    return base.joinpath(*parts)


def _app_icon() -> QIcon:
    icon_path = _resource_path("assets", "app_icon.ico")
    if icon_path.exists():
        return QIcon(str(icon_path))
    png_path = _resource_path("assets", "app_icon.png")
    if png_path.exists():
        return QIcon(str(png_path))
    return QIcon()


def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    icon = _app_icon()
    if not icon.isNull():
        app.setWindowIcon(icon)
    w = MainWindow()
    if not icon.isNull():
        w.setWindowIcon(icon)
    w.show()
    sys.exit(app.exec())
