"""Word im Hintergrund: Inhaltsverzeichnis, Seitenzahlen und Felder aktualisieren.

python-docx kann keine Seiten umbrechen und weiß deshalb nicht, auf welcher
Seite eine Überschrift landet. Das kann nur Word. Hier wird eine eigene,
unsichtbare Word-Instanz gestartet (``DispatchEx``), damit ein Word, in dem der
Benutzer gerade arbeitet, unberührt bleibt.
"""

from __future__ import annotations

import os

WD_ALERTS_NONE = 0
WD_MAIN_TEXT_STORY = 1


class WordUnavailable(RuntimeError):
    """Word oder pywin32 fehlt, oder Word ließ sich nicht starten."""


def update_fields(path: str | os.PathLike) -> int:
    """Aktualisiert alle Verzeichnisse und Felder in `path` und speichert.

    Gibt die Zahl der aktualisierten Inhaltsverzeichnisse zurück. Wirft
    `WordUnavailable`, wenn Word nicht zu haben ist; andere Fehler von Word
    werden durchgereicht.
    """
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:                      # pragma: no cover - nur ohne pywin32
        raise WordUnavailable("pywin32 ist nicht installiert") from exc

    path = os.path.abspath(os.fspath(path))
    pythoncom.CoInitialize()                        # je Thread nötig
    try:
        try:
            word = win32com.client.DispatchEx("Word.Application")
        except Exception as exc:                    # pragma: no cover - nur ohne Word
            raise WordUnavailable(f"Word ließ sich nicht starten: {exc}") from exc
        try:
            word.Visible = False
            word.DisplayAlerts = WD_ALERTS_NONE
            doc = word.Documents.Open(
                path, ConfirmConversions=False, ReadOnly=False, AddToRecentFiles=False,
                Visible=False)
            try:
                doc.Repaginate()
                tocs = doc.TablesOfContents.Count
                for i in range(1, tocs + 1):
                    doc.TablesOfContents(i).Update()
                # Alle Textteile: Haupttext, Kopf- und Fußzeilen, Fußnoten …
                for story in doc.StoryRanges:
                    while story is not None:
                        story.Fields.Update()
                        story = story.NextStoryRange
                # Nach den Feldern einmal Seitenzahlen nachziehen; das
                # Verzeichnis selbst kann sich dabei verschoben haben.
                for i in range(1, tocs + 1):
                    doc.TablesOfContents(i).UpdatePageNumbers()
                doc.Save()
            finally:
                doc.Close(False)
        finally:
            word.Quit()
    finally:
        pythoncom.CoUninitialize()
    return tocs
