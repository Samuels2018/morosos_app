from __future__ import annotations

import os
import subprocess
import sys
import traceback
from pathlib import Path

from PySide6.QtCore import QObject, Qt, QThread, Signal
from PySide6.QtGui import QFont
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
        self.resize(860, 560)
        self._thread: QThread | None = None
        self._worker: Worker | None = None
        self._last_output_dir: Path | None = None

        root = QWidget()
        self.setCentralWidget(root)
        layout = QVBoxLayout(root)
        layout.setContentsMargins(18, 18, 18, 18)
        layout.setSpacing(12)

        title = QLabel("Reportes de Efectos por Cobrar / Morosos")
        title_font = QFont()
        title_font.setPointSize(16)
        title_font.setBold(True)
        title.setFont(title_font)
        layout.addWidget(title)

        subtitle = QLabel(
            "Carga el reporte base (Excel de efectos por cobrar) y genera automáticamente:\n"
            "1) Cartelera de morosos horizontal en dólares (XLSX)\n"
            "2) Estado de efectos por cobrar agrupado (PDF)\n"
            "Los archivos se guardan en una carpeta nueva por cada ejecución."
        )
        subtitle.setWordWrap(True)
        subtitle.setStyleSheet("color: #444;")
        layout.addWidget(subtitle)

        box = QFrame()
        box.setFrameShape(QFrame.StyledPanel)
        box.setStyleSheet("QFrame { background: #fafafa; border: 1px solid #ddd; border-radius: 8px; }")
        grid = QGridLayout(box)
        grid.setContentsMargins(14, 14, 14, 14)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(10)

        grid.addWidget(QLabel("Reporte base (.xlsx):"), 0, 0)
        self.source_edit = QLineEdit()
        self.source_edit.setPlaceholderText("Selecciona el archivo 'efectos por cobrar al ...xlsx'")
        self.source_edit.setMinimumHeight(34)
        grid.addWidget(self.source_edit, 0, 1)
        btn_browse = QPushButton("Buscar...")
        btn_browse.setMinimumHeight(34)
        btn_browse.clicked.connect(self.browse_source)
        grid.addWidget(btn_browse, 0, 2)

        grid.addWidget(QLabel("Carpeta de salida (opcional):"), 1, 0)
        self.output_edit = QLineEdit()
        self.output_edit.setPlaceholderText("Por defecto: carpeta 'salidas_morosos' junto al archivo cargado")
        self.output_edit.setMinimumHeight(34)
        grid.addWidget(self.output_edit, 1, 1)
        btn_out = QPushButton("Elegir...")
        btn_out.setMinimumHeight(34)
        btn_out.clicked.connect(self.browse_output)
        grid.addWidget(btn_out, 1, 2)

        layout.addWidget(box)

        actions = QHBoxLayout()
        actions.setSpacing(10)
        self.btn_generate = QPushButton("Generar reportes")
        self.btn_generate.setMinimumHeight(42)
        self.btn_generate.setStyleSheet(
            "QPushButton { background: #1f6feb; color: white; font-weight: bold; border-radius: 6px; padding: 8px 16px; }"
            "QPushButton:disabled { background: #9bbcf0; }"
        )
        self.btn_generate.clicked.connect(self.generate)
        actions.addWidget(self.btn_generate)

        self.btn_open = QPushButton("Abrir carpeta de salida")
        self.btn_open.setMinimumHeight(42)
        self.btn_open.setEnabled(False)
        self.btn_open.clicked.connect(self.open_output_folder)
        actions.addWidget(self.btn_open)

        actions.addStretch(1)
        layout.addLayout(actions)

        self.status_label = QLabel("Listo.")
        self.status_label.setStyleSheet("color: #333;")
        layout.addWidget(self.status_label)

        layout.addWidget(QLabel("Registro:"))
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setMinimumHeight(220)
        self.log.setStyleSheet("font-family: Consolas, monospace; font-size: 11px;")
        layout.addWidget(self.log)

        self._log("Consejo: usa el archivo fuente 'efectos por cobrar al DDMMYYYY.xlsx' (hoja ListadoCobros).")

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

    def browse_output(self):
        path = QFileDialog.getExistingDirectory(self, "Seleccionar carpeta de salida", str(Path.home()))
        if path:
            self.output_edit.setText(path)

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
        self.status_label.setText("Generando reportes...")
        self._log(f"---")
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
        self.status_label.setText("Reportes generados correctamente.")
        self._log(f"OK - Carpeta: {result.output_dir}")
        self._log(f"  - {result.cartelera_xlsx.name}")
        self._log(f"  - {result.estado_pdf.name}")
        self._log(f"Filas procesadas: {result.rows_count} | Total general: {result.grand_total}")
        QMessageBox.information(
            self,
            "Reportes generados",
            f"Se generaron {2} reportes en:\n{result.output_dir}\n\n"
            f"Filas: {result.rows_count}\nTotal general: {result.grand_total}",
        )

    def _on_error(self, err: str):
        self.btn_generate.setEnabled(True)
        self.status_label.setText("Error al generar reportes.")
        self._log("ERROR:")
        self._log(err)
        QMessageBox.critical(self, "Error", "Ocurrió un error al generar los reportes. Revisa el registro.")

    def open_output_folder(self):
        path = self._last_output_dir
        if not path or not path.exists():
            return
        if sys.platform.startswith("win"):
            os.startfile(str(path))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])


def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    w = MainWindow()
    w.show()
    sys.exit(app.exec())
