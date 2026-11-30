"""`StyleDoc.exe --selftest [bericht]`: beweist, dass ein Build alles enthält.

AUTOBUILD.py startet ihn mit dem frisch gebauten Programm. Jede Prüfung berührt
einen Teil, den PyInstaller übersehen kann: die Vorlage neben der Exe, die
Standardvorlage von python-docx (eine Datendatei), lxml, die Anbindung an Word
(pywin32), das Icon und das Hauptfenster samt Widget-Sammlung. Word selbst wird
nicht gestartet. Ein Bericht entsteht nur, wenn ein Pfad angegeben ist.
"""

from __future__ import annotations

import tempfile
import traceback
from pathlib import Path


def _template() -> str:
    from .settings import AppSettings
    from .template import Template

    path = AppSettings.defaults().template_path()
    tpl = Template(path)
    return f"{path.name}: {len(tpl.cover_keys())} Platzhalter, Tabellen {tpl.mfc.style_id} " \
           f"und {tpl.standard.style_id}"


def _transfer() -> str:
    import docx

    from .engine import Options, transfer
    from .settings import AppSettings

    with tempfile.TemporaryDirectory() as tmp:
        source = Path(tmp) / "selbsttest.docx"
        doc = docx.Document()                    # braucht die Datendatei von python-docx
        doc.add_paragraph("1. Einleitung").runs[0].bold = True
        doc.add_paragraph("Text mit Inhalt.")
        doc.add_table(rows=3, cols=1, style="Table Grid")
        doc.save(str(source))
        report = transfer(AppSettings.defaults().template_path(), source,
                          Path(tmp) / "ergebnis.docx", Options())
        docx.Document(str(Path(tmp) / "ergebnis.docx"))
    return f"{sum(report.headings.values())} Überschrift, {report.tables['mfc']} MFC-Tabelle"


def _word() -> str:
    import pythoncom                             # noqa: F401 - nur prüfen, ob gebündelt
    import win32com.client                       # noqa: F401

    return "pywin32 vorhanden"


def _icon() -> str:
    from . import APP_ICON

    if not APP_ICON.exists():
        raise FileNotFoundError(str(APP_ICON))
    return APP_ICON.name


def run(app, report: str | None) -> int:
    results = []
    for name, check in (("Vorlage", _template), ("Übertragung", _transfer),
                        ("Word-Anbindung", _word), ("Icon", _icon)):
        try:
            results.append((name, True, check()))
        except Exception:  # noqa: BLE001 - jeder Fehler wird gemeldet, keiner hält die anderen auf
            results.append((name, False, traceback.format_exc()))
    try:
        from .gui import MainWindow

        window = MainWindow()
        window.show()
        app.processEvents()
        window.hide()
        results.append(("Hauptfenster", True, "gebaut und gezeigt"))
    except Exception:  # noqa: BLE001
        results.append(("Hauptfenster", False, traceback.format_exc()))
    ok = all(passed for _name, passed, _detail in results)
    if report:
        lines = [f"{'OK    ' if passed else 'FEHLER'} {name}: {detail}"
                 for name, passed, detail in results]
        Path(report).write_text("\n".join(lines) + "\n", encoding="utf-8")
    return 0 if ok else 1
