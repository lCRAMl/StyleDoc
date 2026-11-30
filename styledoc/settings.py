"""Einstellungen des Programms, gespeichert in der Registry.

Ort: ``HKEY_CURRENT_USER\\Software\\StyleDoc\\StyleDoc``. Fehlt ein Wert (erster
Start), wird der Standardwert eingetragen, damit er dort sichtbar ist.
"""

from __future__ import annotations

import sys
from dataclasses import dataclass, fields
from pathlib import Path

from PyQt6.QtCore import QSettings

from .engine import Options

ORGANIZATION = "StyleDoc"
APPLICATION = "StyleDoc"
TEMPLATE_NAME = "Vorlage.docx"


def app_dir() -> Path:
    """Ordner des Programms; bei einer PyInstaller-Exe der Ordner der Exe."""
    # absolute() statt resolve(): resolve() macht aus einem verbundenen Netzlaufwerk den UNC-Pfad.
    if getattr(sys, "frozen", False):
        return Path(sys.executable).absolute().parent
    return Path(__file__).absolute().parents[1]


@dataclass
class AppSettings:
    template: str = ""
    suffix: str = "_formatiert"
    remove_direct_formatting: bool = True
    detect_headings: bool = True
    number_headings: bool = True
    insert_cover: bool = True
    insert_toc: bool = True
    update_with_word: bool = True
    open_result: bool = False
    last_dir: str = ""

    @classmethod
    def defaults(cls) -> "AppSettings":
        # Nur der Name: relativ zum Programmordner. So benutzt jeder Build seine eigene
        # Vorlage, statt dass die Registry auf den Ordner des ersten Builds zeigt.
        return cls(template=TEMPLATE_NAME, last_dir=str(Path.home()))

    def template_path(self) -> Path:
        """Die Vorlage als vollständiger Pfad; relative Angaben gelten ab dem Programmordner."""
        path = Path(self.template or TEMPLATE_NAME)
        return path if path.is_absolute() else app_dir() / path

    @classmethod
    def load(cls) -> "AppSettings":
        store = QSettings(ORGANIZATION, APPLICATION)
        defaults = cls.defaults()
        values = {}
        for f in fields(cls):
            default = getattr(defaults, f.name)
            if not store.contains(f.name):
                store.setValue(f.name, default)
            values[f.name] = store.value(f.name, default, type=type(default))
        store.sync()
        settings = cls(**values)
        if not settings.suffix.strip():
            settings.suffix = defaults.suffix
        return settings

    def save(self) -> None:
        store = QSettings(ORGANIZATION, APPLICATION)
        for f in fields(self):
            store.setValue(f.name, getattr(self, f.name))
        store.sync()

    def options(self) -> Options:
        return Options(
            remove_direct_formatting=self.remove_direct_formatting,
            detect_headings=self.detect_headings,
            number_headings=self.number_headings,
            insert_cover=self.insert_cover,
            insert_toc=self.insert_toc,
            # Ohne Word im Hintergrund fragt Word beim ersten Öffnen nach.
            mark_fields_dirty=not self.update_with_word,
        )
