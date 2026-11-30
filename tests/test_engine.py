"""Tests für die Übertragung mit einem bewusst „fremden“ Dokument.

Das Testdokument entsteht mit python-docx aus dessen eigener (englischer)
Standardvorlage: Arial statt Century Gothic, Überschriften von Hand getippt,
Listen mit getippten Zeichen, alle Tabellenarten, Code, Hinweis, ein
Querformat-Abschnitt mit eigener Kopfzeile.
"""

from __future__ import annotations

import hashlib
from pathlib import Path

import docx
import pytest
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from styledoc import Options, Template, TemplateError, transfer
from styledoc.ooxml import W, field_instructions, paragraph_text

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "Vorlage.docx"


def _shade(cell, fill: str) -> None:
    tcpr = cell._tc.get_or_add_tcPr()
    shd = tcpr.makeelement(qn("w:shd"), {qn("w:val"): "clear", qn("w:fill"): fill})
    tcpr.append(shd)


def _para(doc, text, bold=False, size=None, font="Arial", style=None):
    p = doc.add_paragraph(style=style)
    run = p.add_run(text)
    run.bold = bold or None
    run.font.name = font
    if size:
        run.font.size = Pt(size)
    run.font.color.rgb = RGBColor(0x11, 0x22, 0x99)
    return p


@pytest.fixture()
def source(tmp_path: Path) -> Path:
    doc = docx.Document()
    _para(doc, "Projekthandbuch Förderanlage", bold=True, size=20)
    _para(doc, "Version 1.3")
    _para(doc, "Stand: 05.03.2026")
    _para(doc, "1. Einleitung", bold=True, size=14)
    p = _para(doc, "Dieser Text steht in Arial. ")
    bold = p.add_run("Fett bleibt fett.")
    bold.bold = True
    code = p.add_run("config.yaml")
    code.font.name = "Consolas"
    _para(doc, "1.1 Zweck", bold=True, size=12)
    _para(doc, "• Erster Punkt")
    _para(doc, "• Zweiter Punkt")
    _para(doc, "1. Schritt eins ausführen.")
    _para(doc, "2. Schritt zwei ausführen.")
    _para(doc, "3. Schritt drei ausführen.")
    doc.add_paragraph("Echte Aufzählung", style="List Bullet")
    doc.add_paragraph("Echte Nummer", style="List Number")
    _para(doc, "Hinweis: Vor dem Start die Anlage sichern.")
    _para(doc, 'print("hallo")', font="Courier New")

    mfc = doc.add_table(rows=3, cols=1, style="Table Grid")
    for cell, text in zip(mfc.columns[0].cells, ("MFC->SPS", "Neues Paket", "TEL;ID=1")):
        cell.text = text
    _para(doc, "Tabelle 1: Telegramm")

    std = doc.add_table(rows=3, cols=3, style="Table Grid")
    for i, cell in enumerate(std.rows[0].cells):
        cell.text = f"Kopf {i}"
        _shade(cell, "FF0000")
    std.rows[1].cells[0].text = "Wert"

    loose = doc.add_table(rows=1, cols=2)          # ohne Formatvorlage: keine Linien
    loose.rows[0].cells[0].text = "Layout links"
    loose.rows[0].cells[1].text = "Layout rechts"

    doc.add_heading("2.1 Details", level=2)
    _para(doc, "Zusammenfassung", bold=True, size=14)
    _para(doc, "Letzter Absatz mit Inhalt.")

    section = doc.add_section()
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width
    section.header.is_linked_to_previous = False
    section.header.paragraphs[0].text = "Alte Kopfzeile"
    _para(doc, "Querformat-Seite.")

    path = tmp_path / "quelle.docx"
    doc.save(str(path))
    return path


def _run(source: Path, tmp_path: Path, **opts):
    target = tmp_path / "ziel.docx"
    report = transfer(TEMPLATE, source, target, Options(**opts))
    return docx.Document(str(target)), report, target


def _by_text(doc, text):
    for p in doc.element.body.iter(qn("w:p")):
        if paragraph_text(p).strip() == text:
            return p
    raise AssertionError(f"Absatz nicht gefunden: {text!r}")


def _style_name(doc, p) -> str:
    ppr = p.find(qn("w:pPr"))
    st = ppr.find(qn("w:pStyle")) if ppr is not None else None
    sid = st.get(qn("w:val")) if st is not None else None
    for s in doc.styles:
        if s.style_id == sid:
            return s.name
    return "Normal"


def test_template_is_readable():
    tpl = Template(TEMPLATE)
    assert tpl.mfc.style_id and tpl.standard.style_id
    assert tpl.toc is not None and tpl.cover
    assert {"Titel", "Version", "Datum"} <= set(tpl.cover_keys())


def test_template_path_follows_program_folder(tmp_path):
    from styledoc.settings import AppSettings, app_dir

    settings = AppSettings.defaults()
    assert settings.template == "Vorlage.docx"          # kein fester Pfad in der Registry
    assert settings.template_path() == app_dir() / "Vorlage.docx"
    assert settings.template_path().is_file()
    settings.template = str(tmp_path / "eigene.docx")
    assert settings.template_path() == tmp_path / "eigene.docx"


def test_missing_template(tmp_path):
    with pytest.raises(TemplateError):
        Template(tmp_path / "gibtsnicht.docx")


def test_original_is_never_overwritten(source):
    with pytest.raises(ValueError):
        transfer(TEMPLATE, source, source)


def test_original_unchanged(source, tmp_path):
    before = hashlib.sha256(source.read_bytes()).hexdigest()
    _run(source, tmp_path)
    assert hashlib.sha256(source.read_bytes()).hexdigest() == before


def test_typed_headings_become_styles(source, tmp_path):
    doc, report, _ = _run(source, tmp_path)
    assert _style_name(doc, _by_text(doc, "Einleitung")) == "Heading 1"
    assert _style_name(doc, _by_text(doc, "Zweck")) == "Heading 2"
    assert _style_name(doc, _by_text(doc, "Details")) == "Heading 2"
    assert _style_name(doc, _by_text(doc, "Zusammenfassung")) == "Heading 1"
    assert report.headings_detected == 3
    assert report.numbers_removed == 3


def test_lists(source, tmp_path):
    doc, report, _ = _run(source, tmp_path)
    assert _style_name(doc, _by_text(doc, "Erster Punkt")) == "List Bullet"
    steps = [_by_text(doc, f"Schritt {n} ausführen.") for n in ("eins", "zwei", "drei")]
    assert {_style_name(doc, p) for p in steps} == {"List Number"}
    num_ids = {p.find(qn("w:pPr")).find(qn("w:numPr")).find(qn("w:numId")).get(qn("w:val"))
               for p in steps}
    assert len(num_ids) == 1                       # eine Liste, ein Zähler
    real = _by_text(doc, "Echte Nummer").find(qn("w:pPr")).find(qn("w:numPr"))
    assert real.find(qn("w:numId")).get(qn("w:val")) not in num_ids   # eigene Liste, beginnt bei 1
    assert report.typed_list_items == 5


def test_code_note_caption(source, tmp_path):
    doc, report, _ = _run(source, tmp_path)
    assert _style_name(doc, _by_text(doc, 'print("hallo")')) == "Codeblock"
    assert _style_name(doc, _by_text(doc, "Hinweis: Vor dem Start die Anlage sichern.")) == "Hinweis"
    assert _style_name(doc, _by_text(doc, "Tabelle 1: Telegramm")).lower() == "caption"
    p = _by_text(doc, "Dieser Text steht in Arial. Fett bleibt fett.config.yaml")
    styles = [r.find(qn("w:rPr")).find(qn("w:rStyle")).get(qn("w:val"))
              for r in p.iter(qn("w:r"))
              if r.find(qn("w:rPr")) is not None and r.find(qn("w:rPr")).find(qn("w:rStyle"))
              is not None]
    assert styles == ["CodeimText"]
    assert any(r.find(qn("w:rPr")) is not None and r.find(qn("w:rPr")).find(qn("w:b")) is not None
               for r in p.iter(qn("w:r")))       # fett bleibt


def test_direct_formatting_removed(source, tmp_path):
    doc, _, _ = _run(source, tmp_path)
    xml = doc.element.xml
    assert 'w:ascii="Arial"' not in xml
    assert 'w:val="112299"' not in xml


def test_direct_formatting_kept_when_disabled(source, tmp_path):
    doc, _, _ = _run(source, tmp_path, remove_direct_formatting=False)
    assert 'w:ascii="Arial"' in doc.element.xml


def test_tables(source, tmp_path):
    doc, report, _ = _run(source, tmp_path)
    styles = []
    for tbl in doc.tables:
        st = tbl._tbl.tblPr.find(qn("w:tblStyle"))
        styles.append(st.get(qn("w:val")) if st is not None else None)
    assert "TabelleMFC" in styles
    assert "TabelleStandard" in styles
    assert report.tables["mfc"] == 1
    assert report.tables["standard"] == 1
    assert report.tables["borderless"] >= 1      # Layout-Tabelle (+ Deckblatt kommt danach)
    std = next(t for t in doc.tables if paragraph_text(t._tbl.iter(qn("w:p")).__next__()) == "Kopf 0")
    assert not list(std._tbl.iter(qn("w:shd")))  # Zellfarben entfernt
    loose = next(t for t in doc.tables if t.rows[0].cells[0].text == "Layout links")
    assert loose._tbl.tblPr.find(qn("w:tblStyle")) is None


def test_cover_and_toc(source, tmp_path):
    doc, report, _ = _run(source, tmp_path)
    body = doc.element.body
    first = body[0]
    assert first.tag == qn("w:tbl")
    text = " ".join(paragraph_text(p) for p in first.iter(qn("w:p")))
    assert "Projekthandbuch Förderanlage" in text
    assert "Version 1.3" in text and "05.03.2026" in text
    assert "[Projekt]" in text
    assert report.cover["Titel"] == "Projekthandbuch Förderanlage"
    assert "Projekt" in report.cover_missing
    tocs = [i for p in body.iter(qn("w:p")) for i in field_instructions(p) if i.startswith("TOC")]
    assert len(tocs) == 1
    assert report.toc == "eingefügt"
    # Die Zeilen des alten Titelblocks sind weg.
    with pytest.raises(AssertionError):
        _by_text(doc, "Stand: 05.03.2026")


def test_sections_and_header(source, tmp_path):
    doc, report, _ = _run(source, tmp_path)
    assert report.sections == 2
    assert doc.sections[0].page_width < doc.sections[0].page_height
    assert doc.sections[1].page_width > doc.sections[1].page_height     # Querformat bleibt
    assert "Alte Kopfzeile" not in "".join(p.text for s in doc.sections
                                           for p in s.header.paragraphs)
    assert "Seite" in "".join(p.text for p in doc.sections[0].footer.paragraphs)


def test_second_run_is_stable(source, tmp_path):
    first, rep1, target = _run(source, tmp_path)
    again = tmp_path / "nochmal.docx"
    rep2 = transfer(TEMPLATE, target, again)
    doc = docx.Document(str(again))
    assert rep2.cover["Titel"] == rep1.cover["Titel"]
    assert rep2.cover["Version"] == "1.3"
    covers = [t for t in doc.tables if "Versionsverlauf" in t._tbl.xml]
    assert len(covers) == 1
    tocs = [i for p in doc.element.body.iter(qn("w:p")) for i in field_instructions(p)
            if i.startswith("TOC")]
    assert len(tocs) == 1
    assert rep2.toc.startswith("vorhanden")
    assert _style_name(doc, _by_text(doc, "Einleitung")) == "Heading 1"


def test_word_cover_page_building_block(tmp_path):
    """Ein Deckblatt aus Words Bausteinen (Inhaltssteuerelemente) wird ausgelesen."""
    doc = docx.Document()
    body = doc.element.body
    xml = (
        f'<w:sdt xmlns:w="{W}"><w:sdtPr><w:docPartObj>'
        '<w:docPartGallery w:val="Cover Pages"/><w:docPartUnique/></w:docPartObj></w:sdtPr>'
        '<w:sdtContent><w:p><w:sdt><w:sdtPr><w:alias w:val="Titel"/></w:sdtPr><w:sdtContent>'
        '<w:r><w:t>Wartungshandbuch</w:t></w:r></w:sdtContent></w:sdt></w:p>'
        '<w:p><w:sdt><w:sdtPr><w:alias w:val="Autor"/></w:sdtPr><w:sdtContent>'
        '<w:r><w:t>Max Muster</w:t></w:r></w:sdtContent></w:sdt></w:p>'
        '<w:p><w:r><w:br w:type="page"/></w:r></w:p></w:sdtContent></w:sdt>'
    )
    from lxml import etree
    body.insert(0, etree.fromstring(xml))
    doc.add_heading("Einleitung", level=1)
    doc.add_paragraph("Text.")
    src = tmp_path / "baustein.docx"
    doc.save(str(src))
    out, report, _ = _run(src, tmp_path)
    assert report.cover["Titel"] == "Wartungshandbuch"
    assert report.cover_source.startswith("Deckblatt")
    assert "Wartungshandbuch" not in "".join(
        paragraph_text(p) for p in out.element.body[2:] if p.tag == qn("w:p"))
    assert not list(out.element.body.iter(qn("w:docPartGallery")))


def test_options_off(source, tmp_path):
    doc, report, _ = _run(source, tmp_path, insert_cover=False, insert_toc=False,
                          detect_headings=False, number_headings=False)
    assert report.toc == "keines"
    assert _style_name(doc, _by_text(doc, "1. Einleitung")) == "Normal"
    heading = next(s for s in doc.styles if s.name == "Heading 1")
    assert heading.element.find(qn("w:pPr")).find(qn("w:numPr")) is None
