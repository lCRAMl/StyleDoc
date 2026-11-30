"""Optionen: Vorlage, Endung der Ergebnisdatei und die Schalter der Übertragung."""

from __future__ import annotations

from dataclasses import replace
from pathlib import Path

from PyQt6.QtWidgets import QFileDialog, QHBoxLayout, QLabel, QVBoxLayout

from qt_controls_pyrs import AnimatedToggle, CompactButton, CompactLineEdit, HaloDialog

from .settings import AppSettings, app_dir

SWITCHES = (
    ("remove_direct_formatting",
     "Direkte Formatierung entfernen (fett, kursiv, unterstrichen bleiben)"),
    ("detect_headings", "Von Hand getippte Überschriften erkennen"),
    ("number_headings", "Überschriften nummerieren"),
    ("insert_cover", "Deckblatt der Vorlage einsetzen"),
    ("insert_toc", "Inhaltsverzeichnis einfügen, wenn keines vorhanden ist"),
    ("update_with_word", "Word aktualisiert Verzeichnis und Seitenzahlen im Hintergrund"),
    ("open_result", "Ergebnis danach in Word öffnen"),
)


class OptionsDialog(HaloDialog):
    """Bearbeitet eine Kopie der Einstellungen; `settings()` liefert das Ergebnis."""

    WIDTH = 520

    def __init__(self, settings: AppSettings, parent=None) -> None:
        super().__init__("Optionen", parent)
        self._settings = replace(settings)
        self.setMinimumWidth(self.WIDTH)

        column = QVBoxLayout(self.body)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(10)

        column.addWidget(QLabel("Vorlage"))
        row = QHBoxLayout()
        row.setSpacing(6)
        self.template = CompactLineEdit(settings.template)
        self.template.setPlaceholderText("Pfad zur Vorlage (.docx)")
        row.addWidget(self.template, 1)
        browse = CompactButton("Durchsuchen …")
        browse.setAutoDefault(False)
        browse.clicked.connect(self._browse)
        row.addWidget(browse)
        column.addLayout(row)
        hint = QLabel("Ein Name ohne Ordner gilt ab dem Programmordner.")
        hint.setEnabled(False)
        column.addWidget(hint)

        column.addWidget(QLabel("Endung für die Ergebnisdatei"))
        self.suffix = CompactLineEdit(settings.suffix)
        self.suffix.setPlaceholderText("_formatiert")
        column.addWidget(self.suffix)

        column.addSpacing(6)
        self.switches: dict[str, AnimatedToggle] = {}
        for key, label in SWITCHES:
            toggle = AnimatedToggle(label)
            toggle.setChecked(bool(getattr(settings, key)))
            column.addWidget(toggle)
            self.switches[key] = toggle

        column.addSpacing(8)
        bar = QHBoxLayout()
        bar.setSpacing(8)
        reset = CompactButton("Standardwerte")
        reset.setAutoDefault(False)
        reset.clicked.connect(self._reset)
        bar.addWidget(reset)
        bar.addStretch(1)
        cancel = CompactButton("Abbrechen")
        cancel.setAutoDefault(False)
        cancel.clicked.connect(self.reject)
        bar.addWidget(cancel)
        save = CompactButton("Speichern")
        save.setAutoDefault(False)
        save.setDefault(True)
        save.clicked.connect(self.accept)
        bar.addWidget(save)
        column.addLayout(bar)

    def _browse(self) -> None:
        current = replace(self._settings, template=self.template.text().strip())
        start = str(current.template_path().parent)
        path, _ = QFileDialog.getOpenFileName(self, "Vorlage wählen", start,
                                              "Word-Dokument (*.docx)")
        if not path:
            return
        chosen = Path(path)
        # Liegt sie im Programmordner, genügt der Name; so folgt sie jedem neuen Build.
        if chosen.parent == app_dir():
            self.template.setText(chosen.name)
        else:
            self.template.setText(str(chosen))

    def _reset(self) -> None:
        defaults = AppSettings.defaults()
        self.template.setText(defaults.template)
        self.suffix.setText(defaults.suffix)
        for key, toggle in self.switches.items():
            toggle.setChecked(bool(getattr(defaults, key)))

    def settings(self) -> AppSettings:
        result = replace(self._settings,
                         template=self.template.text().strip(),
                         suffix=self.suffix.text().strip() or AppSettings.defaults().suffix)
        for key, toggle in self.switches.items():
            setattr(result, key, toggle.isChecked())
        return result
