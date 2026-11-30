"""Hauptfenster von StyleDoc.

Eine Datei je Durchlauf: über „Öffnen“ oder per Drag & Drop aufs Fenster.
Das Ergebnis landet als neue Datei neben dem Original (Name + Endung aus den
Optionen); das Original wird nie überschrieben.
"""

from __future__ import annotations

import os
import subprocess
import sys
import traceback
from pathlib import Path

from PyQt6.QtCore import QObject, QRectF, Qt, QThread, QTimer, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QIcon, QPainter, QPalette, QPen
from PyQt6.QtWidgets import (
    QApplication, QFileDialog, QFrame, QHBoxLayout, QLabel, QPlainTextEdit, QSizePolicy,
    QVBoxLayout, QWidget
)

from qt_controls_pyrs import (
    CompactButton, GlowButton, HaloGroupBox, HaloMessageBox, HaloScrollBar, StatusBar,
    flash_taskbar
)

from . import APP_ICON, APP_NAME, APP_VERSION
from .engine import mark_fields_for_update, transfer
from .options_dialog import OptionsDialog
from .settings import AppSettings
from .template import Template, TemplateError
from .word_update import WordUnavailable, update_fields


# ------------------------------------------------------------------ Arbeit

class Worker(QObject):
    """Überträgt den Stil in einem eigenen Thread; Word braucht Sekunden."""

    progress = pyqtSignal(str)
    finished = pyqtSignal(object)           # Report
    failed = pyqtSignal(str, str)           # Meldung, Einzelheiten

    def __init__(self, settings: AppSettings, source: Path, target: Path) -> None:
        super().__init__()
        self.settings = settings
        self.source = source
        self.target = target

    def run(self) -> None:
        try:
            self.progress.emit("Vorlage lesen …")
            template = Template(self.settings.template_path())
            self.progress.emit("Stil übertragen …")
            report = transfer(template, self.source, self.target, self.settings.options())
            if self.settings.update_with_word:
                self.progress.emit("Word aktualisiert Inhaltsverzeichnis und Seitenzahlen …")
                try:
                    update_fields(self.target)
                except WordUnavailable as exc:
                    mark_fields_for_update(self.target)
                    report.warnings.append(f"{exc}. Word aktualisiert die Felder beim "
                                           "nächsten Öffnen.")
                except Exception as exc:     # Word-Fehler: Ergebnis trotzdem brauchbar
                    mark_fields_for_update(self.target)
                    report.warnings.append(f"Word konnte die Felder nicht aktualisieren "
                                           f"({exc}). Das geschieht beim nächsten Öffnen.")
            self.finished.emit(report)
        except TemplateError as exc:
            self.failed.emit(str(exc), "")
        except Exception as exc:
            self.failed.emit(f"{type(exc).__name__}: {exc}", traceback.format_exc())


# -------------------------------------------------------------- Ablagefläche

class DropZone(QFrame):
    """Gestrichelte Fläche; leuchtet auf, solange eine Datei darüber schwebt."""

    RADIUS = 6

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._active = False
        self.setMinimumHeight(170)
        column = QVBoxLayout(self)
        column.setContentsMargins(20, 18, 20, 20)
        column.setSpacing(8)
        column.addStretch(1)
        self.label = QLabel("Word-Datei hierher ziehen")
        font = QFont(self.label.font())
        font.setPointSizeF(font.pointSizeF() * 1.25)
        self.label.setFont(font)
        self.label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        column.addWidget(self.label)
        hint = QLabel("oder")
        hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hint.setEnabled(False)
        column.addWidget(hint)
        self.button = GlowButton("Öffnen", busy_text="Formatiere …")
        self.button.setFixedSize(200, 44)
        column.addWidget(self.button, 0, Qt.AlignmentFlag.AlignHCenter)
        column.addStretch(1)

    def set_active(self, active: bool) -> None:
        self._active = active
        self.update()

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        palette = self.palette()
        if self._active:
            color = QColor(palette.color(QPalette.ColorRole.Highlight))
            fill = QColor(color)
            fill.setAlphaF(0.10)
            painter.setBrush(fill)
        else:
            color = QColor(palette.color(QPalette.ColorRole.WindowText))
            color.setAlphaF(0.28)
            painter.setBrush(Qt.BrushStyle.NoBrush)
        pen = QPen(color, 1.4, Qt.PenStyle.DashLine)
        painter.setPen(pen)
        painter.drawRoundedRect(QRectF(self.rect()).adjusted(1, 1, -1, -1),
                                self.RADIUS, self.RADIUS)


# --------------------------------------------------------------- Fenster

class MainWindow(QWidget):
    def __init__(self) -> None:
        super().__init__()
        self.settings = AppSettings.load()
        self.busy = False
        self.result: Path | None = None
        self._target: Path | None = None
        self._thread: QThread | None = None
        self._worker: Worker | None = None

        self.setWindowTitle(f"{APP_NAME} {APP_VERSION}")
        self.resize(660, 680)
        self.setAcceptDrops(True)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(22, 18, 22, 10)
        layout.setSpacing(12)

        title = QLabel("StyleDoc")
        font = QFont(title.font())
        font.setPointSizeF(font.pointSizeF() * 1.9)
        font.setBold(True)
        title.setFont(font)
        layout.addWidget(title)
        subtitle = QLabel("Überträgt den Stil der Vorlage hart auf ein Word-Dokument. "
                          "Das Ergebnis wird als neue Datei neben dem Original gespeichert.")
        subtitle.setWordWrap(True)
        layout.addWidget(subtitle)

        document = HaloGroupBox("Dokument")
        inner = QVBoxLayout()
        self.drop = DropZone()
        self.drop.button.clicked.connect(self.choose_file)
        inner.addWidget(self.drop)
        document.setLayout(inner)
        layout.addWidget(document)

        row = QHBoxLayout()
        row.setSpacing(8)
        self.template_label = QLabel()
        self.template_label.setSizePolicy(QSizePolicy.Policy.Ignored,
                                          QSizePolicy.Policy.Preferred)
        row.addWidget(self.template_label, 1)
        self.options_button = CompactButton("Optionen …")
        self.options_button.clicked.connect(self.show_options)
        row.addWidget(self.options_button)
        layout.addLayout(row)

        protocol = HaloGroupBox("Protokoll")
        inner = QVBoxLayout()
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setAcceptDrops(False)
        self.log.setFrameShape(QFrame.Shape.NoFrame)
        self.log.setVerticalScrollBar(HaloScrollBar(self.log))
        self.log.setLineWrapMode(QPlainTextEdit.LineWrapMode.WidgetWidth)
        inner.addWidget(self.log)
        protocol.setLayout(inner)
        layout.addWidget(protocol, 1)

        actions = QHBoxLayout()
        actions.setSpacing(8)
        self.open_result_button = CompactButton("Ergebnis öffnen")
        self.open_result_button.clicked.connect(self.open_result)
        self.open_folder_button = CompactButton("Ordner öffnen")
        self.open_folder_button.clicked.connect(self.open_folder)
        for button in (self.open_result_button, self.open_folder_button):
            button.setEnabled(False)
            actions.addWidget(button)
        actions.addStretch(1)
        layout.addLayout(actions)

        slot = QWidget()
        slot.setFixedHeight(StatusBar.LINE_HEIGHT)
        layout.addWidget(slot)
        self.status = StatusBar(slot, self)
        self.status.details_requested.connect(self._show_details)
        self._details = ("", "")

        self._show_template()
        self.status.show_message("Bereit. Word-Datei öffnen oder aufs Fenster ziehen.")

    # ------------------------------------------------------------ Anzeige

    def _show_template(self) -> None:
        path = self.settings.template_path()
        state = "" if path.is_file() else "  (nicht gefunden)"
        text = f"Vorlage: {path}{state}"
        metrics = self.template_label.fontMetrics()
        width = max(self.template_label.width(), 200)
        self.template_label.setText(metrics.elidedText(text, Qt.TextElideMode.ElideMiddle, width))
        self.template_label.setToolTip(str(path))

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        QTimer.singleShot(0, self._show_template)

    def _say(self, text: str = "") -> None:
        self.log.appendPlainText(text)

    def _show_details(self, text: str, details: str) -> None:
        HaloMessageBox.ask(self, "Einzelheiten", text, details=details or self._details[1],
                           kind="error")

    # --------------------------------------------------------- Drag & Drop

    def _dropped_path(self, event) -> Path | None:
        urls = event.mimeData().urls() if event.mimeData().hasUrls() else []
        if len(urls) != 1 or not urls[0].isLocalFile():
            return None
        path = Path(urls[0].toLocalFile())
        return path if path.suffix.lower() == ".docx" else None

    def dragEnterEvent(self, event) -> None:
        if not self.busy and self._dropped_path(event):
            event.acceptProposedAction()
            self.drop.set_active(True)
        else:
            event.ignore()

    def dragLeaveEvent(self, event) -> None:
        self.drop.set_active(False)

    def dropEvent(self, event) -> None:
        self.drop.set_active(False)
        path = self._dropped_path(event)
        if path and not self.busy:
            event.acceptProposedAction()
            QTimer.singleShot(0, lambda: self.start(path))

    # ------------------------------------------------------------- Abläufe

    def choose_file(self) -> None:
        if self.busy:
            return
        path, _ = QFileDialog.getOpenFileName(self, "Word-Dokument öffnen",
                                              self.settings.last_dir or str(Path.home()),
                                              "Word-Dokument (*.docx)")
        if path:
            self.start(Path(path))

    def show_options(self) -> None:
        dialog = OptionsDialog(self.settings, self)
        if dialog.exec():
            self.settings = dialog.settings()
            self.settings.save()
            self._show_template()
            self.status.show_message("Optionen gespeichert.")

    def _target_for(self, source: Path) -> Path:
        suffix = self.settings.suffix or "_formatiert"
        target = source.with_name(f"{source.stem}{suffix}.docx")
        n = 2
        while target.exists() or _same_file(target, source):
            target = source.with_name(f"{source.stem}{suffix} ({n}).docx")
            n += 1
        return target

    def _refuse(self, text: str, informative: str = "") -> None:
        self.status.show_message(text, "warning")
        HaloMessageBox.ask(self, "StyleDoc", text, informative, kind="warning")

    def start(self, source: Path) -> None:
        if self.busy:
            return
        source = source.absolute()
        template = self.settings.template_path()
        if source.name.startswith("~$"):
            self._refuse("Das ist eine Sperrdatei von Word.",
                         "Bitte das Dokument selbst wählen, nicht die Datei mit ~$ davor.")
            return
        if source.suffix.lower() != ".docx" or not source.is_file():
            self._refuse("Bitte eine Word-Datei im Format .docx wählen.")
            return
        if not template.is_file():
            self._refuse("Die Vorlage wurde nicht gefunden.",
                         f"{template}\n\nUnter „Optionen“ lässt sich eine andere wählen.")
            return
        if _same_file(source, template):
            self._refuse("Das ist die Vorlage selbst.")
            return

        self.settings.last_dir = str(source.parent)
        self.settings.save()
        target = self._target_for(source)
        self.result = None
        for button in (self.open_result_button, self.open_folder_button):
            button.setEnabled(False)

        self.log.clear()
        self._say(f"Dokument:  {source}")
        self._say(f"Vorlage:   {template}")
        self._say(f"Ergebnis:  {target}")
        self._say()

        self.busy = True
        self.drop.button.start_busy()
        self.drop.button.setEnabled(False)
        self.options_button.setEnabled(False)

        self._target = target
        self._thread = QThread(self)
        self._worker = Worker(self.settings, source, target)
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        # Nur gebundene Methoden des Fensters: die laufen im GUI-Thread.
        self._worker.progress.connect(self._progress)
        self._worker.finished.connect(self._done)
        self._worker.failed.connect(self._failed)
        self._worker.finished.connect(self._thread.quit)
        self._worker.failed.connect(self._thread.quit)
        self._thread.finished.connect(self._cleanup)
        self._thread.start()

    def _progress(self, text: str) -> None:
        self.status.show_message(text)

    def _cleanup(self) -> None:
        if self._worker is not None:
            self._worker.deleteLater()
        if self._thread is not None:
            self._thread.deleteLater()
        self._worker = None
        self._thread = None
        self.busy = False
        self.drop.button.stop_busy()
        self.drop.button.setEnabled(True)
        self.options_button.setEnabled(True)

    def _done(self, report) -> None:
        target = self._target
        for line in report.lines():
            self._say(line)
        self._say()
        self._say("Fertig.")
        self.result = target
        for button in (self.open_result_button, self.open_folder_button):
            button.setEnabled(True)
        level = "warning" if report.warnings else "info"
        self.status.show_message(f"Fertig: {target.name}", level)
        if not self.isActiveWindow():
            flash_taskbar(int(self.winId()))
        if self.settings.open_result:
            self.open_result()

    def _failed(self, message: str, details: str) -> None:
        self._say(f"Fehler: {message}")
        self._details = (message, details)
        self.status.show_message(f"Fehler: {message}", "error", details)
        HaloMessageBox.ask(self, "Übertragung fehlgeschlagen", message,
                           "Das Original ist unverändert.", kind="error", details=details)

    def open_result(self) -> None:
        if self.result and self.result.exists():
            os.startfile(str(self.result))          # noqa: S606 - Windows-Programm

    def open_folder(self) -> None:
        if self.result and self.result.exists():
            subprocess.Popen(f'explorer /select,"{self.result}"')

    def closeEvent(self, event) -> None:
        if self.busy:
            answer = HaloMessageBox.ask(
                self, "StyleDoc", "Es läuft noch eine Übertragung.",
                "Warten, bis sie fertig ist?", kind="warning",
                buttons=(("wait", "Warten"), ("quit", "Trotzdem beenden")), default="wait")
            if answer != "quit":
                event.ignore()
                return
            if self._thread is not None:
                self._thread.quit()
                self._thread.wait(15000)
        super().closeEvent(event)


# --------------------------------------------------------------- Start

def _same_file(a: Path, b: Path) -> bool:
    try:
        return os.path.samefile(a, b)
    except OSError:                     # eine der Dateien gibt es (noch) nicht
        return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def dark_palette(app: QApplication) -> None:
    """Dunkle Palette; die Widgets der Sammlung holen ihre Farben daraus."""
    palette = QPalette()
    palette.setColor(QPalette.ColorRole.Window, QColor(30, 30, 30))
    palette.setColor(QPalette.ColorRole.WindowText, Qt.GlobalColor.white)
    palette.setColor(QPalette.ColorRole.Base, QColor(25, 25, 25))
    palette.setColor(QPalette.ColorRole.AlternateBase, QColor(35, 35, 35))
    palette.setColor(QPalette.ColorRole.Text, Qt.GlobalColor.white)
    palette.setColor(QPalette.ColorRole.Button, QColor(45, 45, 45))
    palette.setColor(QPalette.ColorRole.ButtonText, Qt.GlobalColor.white)
    palette.setColor(QPalette.ColorRole.ToolTipBase, QColor(45, 45, 45))
    palette.setColor(QPalette.ColorRole.ToolTipText, Qt.GlobalColor.white)
    palette.setColor(QPalette.ColorRole.Highlight, QColor(90, 140, 255))
    palette.setColor(QPalette.ColorRole.HighlightedText, Qt.GlobalColor.black)
    for role in (QPalette.ColorRole.WindowText, QPalette.ColorRole.Text,
                 QPalette.ColorRole.ButtonText):
        palette.setColor(QPalette.ColorGroup.Disabled, role, QColor(130, 130, 130))
    app.setPalette(palette)


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv if argv is None else argv)
    app = QApplication(argv)
    app.setApplicationName(APP_NAME)
    app.setOrganizationName(APP_NAME)
    app.setStyle("Fusion")
    dark_palette(app)            # erst die Palette, dann die Fenster
    app.setWindowIcon(QIcon(str(APP_ICON)))
    if "--selftest" in argv:
        from .selftest import run
        position = argv.index("--selftest")
        return run(app, argv[position + 1] if position + 1 < len(argv) else None)
    window = MainWindow()
    window.show()
    # Eine .docx als Argument (z. B. auf die Exe gezogen) wird gleich bearbeitet.
    files = [Path(a) for a in argv[1:] if a.lower().endswith(".docx")]
    if files:
        QTimer.singleShot(300, lambda: window.start(files[0]))
    return app.exec()
