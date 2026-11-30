"""Die Designvorlage einlesen.

Aufbau der Vorlage (siehe README):

* Seite 1 bis zum ersten manuellen Seitenumbruch ist das Deckblatt, mit
  Platzhaltern wie ``{Titel}``.
* Die nächste Seite bis zum nächsten Seitenumbruch ist das
  Inhaltsverzeichnis, erkannt am TOC-Feld darin.
* Der Rest sind Beispiele. Daraus liest StyleDoc nur die beiden Tabellen: die
  erste mit einer Spalte und drei Zeilen (MFC-Telegramm) und die erste andere
  Tabelle mit Rahmen (Standard).

Formatvorlagen, Listen, Design, Seitenformat, Kopf- und Fußzeile kommen aus den
entsprechenden Teilen der Datei.
"""

from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field
from pathlib import Path

import docx
from docx.opc.constants import RELATIONSHIP_TYPE as RT

from .ooxml import (
    PLACEHOLDER, R, field_depth_change, field_instructions, has_page_break, is_toc_instruction,
    local, paragraph_text, runs, twips, w, wattr
)
from .styles import StyleSheet


class TemplateError(Exception):
    """Die Vorlage fehlt oder ist nicht so aufgebaut, wie StyleDoc es erwartet."""


# Rollen -> Name der Formatvorlage in der Vorlage
ROLE_NAMES = {
    "title": "title",
    "subtitle": "subtitle",
    "quote": "quote",
    "caption": "caption",
    "toc_heading": "toc heading",
    "code": "codeblock",
    "note": "hinweis",
}
CHAR_ROLE_NAMES = {
    "code": "code im text",
    "hyperlink": "hyperlink",
    "strong": "strong",
    "emphasis": "emphasis",
}

# Gleichbedeutende Platzhalternamen; der erste ist der Schlüssel.
KEY_SYNONYMS = [
    ("titel", "title", "dokumenttitel"),
    ("untertitel", "subtitle", "betreff", "subject"),
    ("projekt", "project", "kategorie", "category"),
    ("version", "revision", "rev", "ver"),
    ("datum", "date", "stand"),
    ("autor", "author", "verfasser", "ersteller", "bearbeiter"),
    ("änderung", "aenderung", "änderungen", "inhalt", "beschreibung", "change", "changes",
     "description", "kommentar", "bemerkung"),
    ("status", "content status"),
    ("stichwörter", "keywords", "schlüsselwörter"),
    ("kommentare", "comments"),
    ("firma", "company", "unternehmen"),
]


def key_of(name: str) -> str:
    """Normalisierter Schlüssel eines Platzhalters oder Spaltenkopfs."""
    norm = " ".join(name.strip().lower().replace("{", "").replace("}", "").split())
    for group in KEY_SYNONYMS:
        if norm in group:
            return group[0]
    return norm


@dataclass
class Overlay:
    """Direkte Formatierung einer Mustertabellen-Zeile, die mit übertragen wird."""
    tcpr: list = field(default_factory=list)
    ppr: list = field(default_factory=list)
    rpr: list = field(default_factory=list)

    def __bool__(self) -> bool:
        return bool(self.tcpr or self.ppr or self.rpr)


@dataclass
class TableSpec:
    style_id: str | None
    look: object | None
    tblpr: list                 # direkte Tabelleneigenschaften (Rahmen, Ränder …)
    width: object | None
    grid: list[int]
    header_repeat: bool
    overlays: dict[str, Overlay]


@dataclass
class CoverField:
    path: tuple                 # (Tabelle, Zeile, Zelle, Absatz) oder (None, Absatz)
    regex: re.Pattern
    keys: list[str]
    pure: bool                  # Absatz besteht nur aus einem Platzhalter


@dataclass
class RepeatRow:
    table: int
    row: int
    keys: list[str | None]      # je Zelle: Schlüssel des Platzhalters
    headers: list[str]          # Texte der Zeile darüber


@dataclass
class TocBlock:
    before: list
    field_ppr: object | None
    instruction: str
    after: list


class Template:
    """Alles, was StyleDoc aus der Vorlage braucht."""

    def __init__(self, path: str | Path) -> None:
        self.path = Path(path)
        if not self.path.is_file():
            raise TemplateError(f"Vorlage nicht gefunden: {self.path}")
        try:
            self.doc = docx.Document(str(self.path))
        except Exception as exc:
            raise TemplateError(f"Vorlage lässt sich nicht öffnen: {exc}") from exc
        self.part = self.doc.part
        self.styles_root = self.doc.styles.element
        self.sheet = StyleSheet(self.styles_root)
        self.numbering_root = self._numbering_root()

        body = self.doc.element.body
        children = [c for c in body if local(c) != "sectPr"]
        self.cover, self.toc, samples = self._split(children)
        self.cover_fields, self.repeat_rows = self._cover_fields()
        self.mfc, self.standard = self._table_specs(samples)

        self.sect = body.find(w("sectPr"))
        if self.sect is None:
            raise TemplateError("Die Vorlage hat keine Abschnittseinstellungen.")
        self.page_size = self.sect.find(w("pgSz"))
        self.page_margins = self.sect.find(w("pgMar"))
        self.doc_grid = self.sect.find(w("docGrid"))
        self.title_page = self.sect.find(w("titlePg")) is not None
        self.header_footer = [
            (local(ref), wattr(ref, "type", "default"), self.part.related_parts[ref.get(f"{{{R}}}id")])
            for ref in self.sect
            if local(ref) in ("headerReference", "footerReference")
        ]

        settings = self.doc.settings.element
        self.compat = settings.find(w("compat"))
        self.even_odd = settings.find(w("evenAndOddHeaders")) is not None
        try:
            self.theme_blob = self.part.part_related_by(RT.THEME).blob
        except KeyError:
            self.theme_blob = None

    # -------------------------------------------------------------- Rollen

    def style_id(self, role: str, level: int = 0) -> str | None:
        """Kennung der Formatvorlage für eine Rolle (Absatz)."""
        if role == "normal":
            return self.sheet.default_id("paragraph") or self.sheet.find("normal")
        if role == "heading":
            for lvl in range(min(level, 9), 0, -1):       # tiefer als vorhanden: tiefste
                sid = self.sheet.find(f"heading {lvl}")
                if sid:
                    return sid
            return None
        if role == "toc":
            return self.sheet.find(f"toc {level}") or self.sheet.find("toc 1")
        if role in ("bullet", "number"):
            base = "list bullet" if role == "bullet" else "list number"
            for lvl in range(min(level, 9), 0, -1):
                sid = self.sheet.find(base if lvl == 1 else f"{base} {lvl}")
                if sid:
                    return sid
            return None
        name = ROLE_NAMES.get(role)
        return self.sheet.find(name) if name else None

    def char_style_id(self, role: str) -> str | None:
        name = CHAR_ROLE_NAMES.get(role)
        return self.sheet.find(name, "character") if name else None

    def max_level(self, base: str) -> int:
        """Tiefste Ebene, für die die Vorlage eine Formatvorlage hat."""
        best = 0
        for lvl in range(1, 10):
            if base == "heading":
                name = f"heading {lvl}"
            else:
                name = base if lvl == 1 else f"{base} {lvl}"
            if self.sheet.find(name):
                best = lvl
        return best

    @property
    def text_width(self) -> int:
        width = twips(self.page_size, "w", 11906)
        return (width - twips(self.page_margins, "left", 1247)
                - twips(self.page_margins, "right", 1247) - twips(self.page_margins, "gutter"))

    @property
    def text_width_landscape(self) -> int:
        height = twips(self.page_size, "h", 16838)
        return (height - twips(self.page_margins, "left", 1247)
                - twips(self.page_margins, "right", 1247) - twips(self.page_margins, "gutter"))

    def cover_keys(self) -> list[str]:
        keys = []
        for el in self.cover:
            for m in PLACEHOLDER.finditer("".join(el.itertext())):
                if m.group(1) not in keys:
                    keys.append(m.group(1))
        return keys

    # ------------------------------------------------------------ Einlesen

    def _numbering_root(self):
        try:
            return self.part.part_related_by(RT.NUMBERING).element
        except KeyError:
            return None

    @staticmethod
    def _split(children: list):
        """Teilt den Text an manuellen Seitenumbrüchen in Deckblatt, Verzeichnis, Rest."""
        blocks, current = [], []
        for el in children:
            current.append(el)
            if local(el) == "p" and has_page_break(el) and len(blocks) < 2:
                blocks.append(current)
                current = []
        rest = current

        def has_toc(block):
            return any(local(el) == "p" and any(is_toc_instruction(i) for i in
                                                field_instructions(el))
                       for item in block for el in ([item] + list(item.iter(w("p")))))

        cover, toc_els = [], []
        if blocks and has_toc(blocks[0]):
            toc_els = blocks[0]
            rest = [el for b in blocks[1:] for el in b] + rest
        elif blocks:
            cover = blocks[0]
            if len(blocks) > 1 and has_toc(blocks[1]):
                toc_els = blocks[1]
            else:
                rest = [el for b in blocks[1:] for el in b] + rest
        return cover, Template._toc_block(toc_els) if toc_els else None, rest

    @staticmethod
    def _toc_block(elements: list) -> TocBlock | None:
        start = None
        for i, el in enumerate(elements):
            if local(el) == "p" and any(is_toc_instruction(s) for s in field_instructions(el)):
                start = i
                break
        if start is None:
            return None
        instruction = next(s for s in field_instructions(elements[start]) if is_toc_instruction(s))
        depth, end = 0, start
        for i in range(start, len(elements)):
            if local(elements[i]) == "p":
                depth += field_depth_change(elements[i])
            end = i
            if depth <= 0:
                break
        ppr = elements[start].find(w("pPr"))
        field_ppr = None
        if ppr is not None:
            field_ppr = copy.deepcopy(ppr)
            for child in list(field_ppr):
                if local(child) not in ("pStyle",):
                    field_ppr.remove(child)
        return TocBlock(before=elements[:start], field_ppr=field_ppr,
                        instruction=instruction, after=elements[end + 1:])

    def _cover_fields(self):
        fields, repeats = [], []
        tables = [el for el in self.cover if local(el) == "tbl"]
        for t_idx, tbl in enumerate(tables):
            rows = tbl.findall(w("tr"))
            for r_idx, tr in enumerate(rows):
                cells = tr.findall(w("tc"))
                texts = [" ".join(paragraph_text(p) for p in tc.findall(w("p"))).strip()
                         for tc in cells]
                singles = [PLACEHOLDER.fullmatch(t) for t in texts]
                if len(cells) >= 2 and all(m or not t for m, t in zip(singles, texts)) \
                        and sum(1 for m in singles if m) >= 2:
                    headers = []
                    if r_idx > 0:
                        headers = [" ".join(paragraph_text(p) for p in tc.findall(w("p"))).strip()
                                   for tc in rows[r_idx - 1].findall(w("tc"))]
                    repeats.append(RepeatRow(t_idx, r_idx,
                                             [m.group(1) if m else None for m in singles],
                                             headers))
                    continue
                for c_idx, tc in enumerate(cells):
                    paras = [p for p in tc.findall(w("p")) if paragraph_text(p).strip()]
                    for p_idx, p in enumerate(paras):
                        f = _field_for(paragraph_text(p), (t_idx, r_idx, c_idx, p_idx))
                        if f:
                            fields.append(f)
        top = [el for el in self.cover if local(el) == "p" and paragraph_text(el).strip()]
        for p_idx, p in enumerate(top):
            f = _field_for(paragraph_text(p), (None, p_idx))
            if f:
                fields.append(f)
        return fields, repeats

    def _table_specs(self, samples: list):
        tables = [el for el in samples if local(el) == "tbl"]
        mfc = std = None
        for tbl in tables:
            grid = tbl.findall(f"{w('tblGrid')}/{w('gridCol')}")
            rows = tbl.findall(w("tr"))
            if mfc is None and len(grid) == 1 and len(rows) == 3:
                mfc = self._spec(tbl, ("r0", "r1", "r2"))
            elif std is None and len(rows) >= 2 and self._bordered(tbl):
                std = self._spec(tbl, None)
        for spec in (mfc, std):
            if spec is not None and not spec.header_repeat:
                spec.header_repeat = self._style_repeats_header(spec.style_id)
        if mfc is None:
            raise TemplateError(
                "Die Vorlage enthält keine Mustertabelle mit einer Spalte und drei Zeilen "
                "(MFC-Telegramm).")
        if std is None:
            raise TemplateError("Die Vorlage enthält keine Standard-Mustertabelle mit Rahmen.")
        return mfc, std

    def _style_repeats_header(self, style_id: str | None) -> bool:
        for st in self.sheet.chain(style_id):
            for cond in st.findall(w("tblStylePr")):
                if wattr(cond, "type") == "firstRow" and \
                        cond.find(f"{w('trPr')}/{w('tblHeader')}") is not None:
                    return True
        return False

    def _bordered(self, tbl) -> bool:
        tblpr = tbl.find(w("tblPr"))
        borders = tblpr.find(w("tblBorders")) if tblpr is not None else None
        if borders is not None:
            return any(wattr(b, "val", "nil") not in ("nil", "none") for b in borders)
        style = tblpr.find(w("tblStyle")) if tblpr is not None else None
        return self.sheet.has_borders(wattr(style, "val") if style is not None else
                                      self.sheet.default_id("table"))

    @staticmethod
    def _spec(tbl, row_roles) -> TableSpec:
        tblpr = tbl.find(w("tblPr"))
        style = tblpr.find(w("tblStyle")) if tblpr is not None else None
        look = tblpr.find(w("tblLook")) if tblpr is not None else None
        width = tblpr.find(w("tblW")) if tblpr is not None else None
        extras = []
        if tblpr is not None:
            extras = [copy.deepcopy(c) for c in tblpr
                      if local(c) in ("jc", "tblInd", "tblBorders", "shd", "tblLayout",
                                      "tblCellMar", "tblCellSpacing")]
        rows = tbl.findall(w("tr"))
        header_repeat = bool(rows) and rows[0].find(f"{w('trPr')}/{w('tblHeader')}") is not None
        if row_roles is None:
            first_row = look is None or _look_flag(look, "firstRow", 0x0020)
            row_roles = ("header", "odd", "even") if first_row else ("odd", "even")
        overlays = {role: _overlay(rows[i]) for i, role in enumerate(row_roles) if i < len(rows)}
        return TableSpec(
            style_id=wattr(style, "val") if style is not None else None,
            look=copy.deepcopy(look) if look is not None else None,
            tblpr=extras,
            width=copy.deepcopy(width) if width is not None else None,
            grid=[twips(g, "w") for g in tbl.findall(f"{w('tblGrid')}/{w('gridCol')}")],
            header_repeat=header_repeat,
            overlays=overlays,
        )



def _look_flag(look, attr: str, bit: int) -> bool:
    value = wattr(look, attr)
    if value is not None:
        return value in ("1", "true", "on")
    try:
        return bool(int(wattr(look, "val", "0"), 16) & bit)
    except ValueError:
        return False


def _field_for(text: str, path: tuple) -> CoverField | None:
    found = list(PLACEHOLDER.finditer(text))
    if not found:
        return None
    pattern, keys, pos = "^", [], 0
    for i, m in enumerate(found):
        pattern += _loose(text[pos:m.start()]) + f"(?P<g{i}>.+?)"
        keys.append(m.group(1))
        pos = m.end()
    pattern += _loose(text[pos:]) + "$"
    pure = len(found) == 1 and text.strip() == found[0].group(0)
    return CoverField(path, re.compile(pattern, re.IGNORECASE | re.DOTALL), keys, pure)


def _loose(literal: str) -> str:
    """Fester Text eines Musters; Leerraum darf abweichen."""
    parts = [re.escape(p) for p in literal.split()]
    if not parts:
        return r"\s*"
    lead = r"\s*" if literal[:1].isspace() else ""
    tail = r"\s*" if literal[-1:].isspace() else ""
    return lead + r"\s+".join(parts) + tail if literal.strip() else r"\s*"


def _overlay(tr) -> Overlay:
    tc = tr.find(w("tc"))
    if tc is None:
        return Overlay()
    out = Overlay()
    tcpr = tc.find(w("tcPr"))
    if tcpr is not None:
        out.tcpr = [copy.deepcopy(c) for c in tcpr
                    if local(c) not in ("tcW", "gridSpan", "vMerge", "hMerge", "cnfStyle")]
    p = tc.find(w("p"))
    if p is not None:
        ppr = p.find(w("pPr"))
        if ppr is not None:
            out.ppr = [copy.deepcopy(c) for c in ppr
                       if local(c) not in ("pStyle", "numPr", "cnfStyle", "rPr", "sectPr",
                                           "pPrChange")]
        for r in runs(p):
            if "".join(r.itertext()).strip():
                rpr = r.find(w("rPr"))
                if rpr is not None:
                    out.rpr = [copy.deepcopy(c) for c in rpr
                               if local(c) not in ("lang", "noProof", "rPrChange")]
                break
    return out
