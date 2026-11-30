"""Formatvorlagen eines Dokuments: nach Namen finden, Vererbung auflösen.

Die Kennung einer Formatvorlage (``styleId``) hängt von der Sprache ab, in der
das Dokument angelegt wurde: „berschrift1“ in einem deutschen, „Heading1“ in
einem englischen Word. Der Name (``w:name``) dagegen ist für eingebaute
Vorlagen immer der englische („heading 1“). Verglichen wird deshalb über den
Namen, normalisiert und mit deutschen Aliasen für Dokumente aus anderen
Programmen.
"""

from __future__ import annotations

import re

from .ooxml import is_on, w, wattr

ALIASES = {
    "standard": "normal",
    "titel": "title",
    "untertitel": "subtitle",
    "zitat": "quote",
    "intensives zitat": "intense quote",
    "beschriftung": "caption",
    "listenabsatz": "list paragraph",
    "aufzählungszeichen": "list bullet",
    "aufzählungszeichen 2": "list bullet 2",
    "aufzählungszeichen 3": "list bullet 3",
    "listennummer": "list number",
    "listennummer 2": "list number 2",
    "listennummer 3": "list number 3",
    "inhaltsverzeichnisüberschrift": "toc heading",
    "kopfzeile": "header",
    "fußzeile": "footer",
    "fett": "strong",
    "hervorhebung": "emphasis",
    "tabellenraster": "table grid",
    "normale tabelle": "normal table",
    "fußnotentext": "footnote text",
    "fußnotenzeichen": "footnote reference",
    "endnotentext": "endnote text",
    "endnotenzeichen": "endnote reference",
    "kommentartext": "annotation text",
    "kommentarzeichen": "annotation reference",
    "kein leerraum": "no spacing",
    "textkörper": "body text",
    "absatz-standardschriftart": "default paragraph font",
    "besuchter link": "followedhyperlink",
    "followed hyperlink": "followedhyperlink",
}

_NUMBERED = [
    (re.compile(r"^(?:heading|überschrift)\s*(\d)$"), "heading {}"),
    (re.compile(r"^(?:toc|verzeichnis|inhaltsverzeichnis)\s*(\d)$"), "toc {}"),
]

#: Eingebaute Vorlagen, die ein Dokument behält, auch wenn die Vorlage sie
#: nicht definiert - sonst verlören etwa Fußnotenzeichen ihre Hochstellung.
KEEP_BUILTINS = {
    "footnote text", "footnote reference", "endnote text", "endnote reference",
    "annotation text", "annotation reference", "annotation subject", "balloon text",
    "placeholder text", "line number", "page number", "table of figures",
    "macro", "envelope address", "envelope return",
}


def canonical(name: str | None) -> str:
    if not name:
        return ""
    key = " ".join(name.strip().lower().split())
    key = ALIASES.get(key, key)
    for pattern, template in _NUMBERED:
        m = pattern.match(key)
        if m:
            return template.format(m.group(1))
    return key


def heading_level_of(name: str) -> int:
    m = re.match(r"^heading (\d)$", name)
    return int(m.group(1)) if m else 0


class StyleSheet:
    """Lesender Zugriff auf ``styles.xml``."""

    def __init__(self, root) -> None:
        self.root = root
        self.by_id: dict[str, object] = {}
        self.ids_by_name: dict[tuple[str, str], str] = {}
        self.defaults: dict[str, str] = {}
        for st in root.findall(w("style")):
            sid = wattr(st, "styleId")
            if not sid:
                continue
            kind = wattr(st, "type", "paragraph")
            self.by_id[sid] = st
            name_el = st.find(w("name"))
            name = canonical(wattr(name_el, "val") if name_el is not None else sid)
            self.ids_by_name.setdefault((kind, name), sid)
            if wattr(st, "default") in ("1", "true", "on"):
                self.defaults.setdefault(kind, sid)
        defaults = root.find(w("docDefaults"))
        self.doc_rpr = None
        self.doc_ppr = None
        if defaults is not None:
            self.doc_rpr = defaults.find(f"{w('rPrDefault')}/{w('rPr')}")
            self.doc_ppr = defaults.find(f"{w('pPrDefault')}/{w('pPr')}")

    # ------------------------------------------------------------ Namen

    def name(self, sid: str | None) -> str:
        st = self.by_id.get(sid or "")
        if st is None:
            return ""
        name_el = st.find(w("name"))
        return canonical(wattr(name_el, "val") if name_el is not None else sid)

    def kind(self, sid: str | None) -> str:
        st = self.by_id.get(sid or "")
        return wattr(st, "type", "") if st is not None else ""

    def find(self, name: str, kind: str = "paragraph") -> str | None:
        return self.ids_by_name.get((kind, canonical(name)))

    def default_id(self, kind: str = "paragraph") -> str | None:
        return self.defaults.get(kind)

    def chain(self, sid: str | None) -> list:
        """Die Vorlage und ihre Eltern (basedOn), nächste zuerst."""
        out, seen = [], set()
        while sid and sid not in seen and sid in self.by_id:
            seen.add(sid)
            st = self.by_id[sid]
            out.append(st)
            based = st.find(w("basedOn"))
            sid = wattr(based, "val") if based is not None else None
        return out

    def chain_names(self, sid: str | None) -> list[str]:
        return [self.name(wattr(st, "styleId")) for st in self.chain(sid)]

    # ------------------------------------------------------- Eigenschaften

    def _lookup(self, sid, container: str, tag: str):
        for st in self.chain(sid):
            props = st.find(w(container))
            if props is not None:
                el = props.find(w(tag))
                if el is not None:
                    return el
        return None

    def rpr_el(self, sid, tag: str):
        return self._lookup(sid, "rPr", tag)

    def ppr_el(self, sid, tag: str):
        return self._lookup(sid, "pPr", tag)

    def default_rpr_el(self, tag: str):
        return self.doc_rpr.find(w(tag)) if self.doc_rpr is not None else None

    def heading_level(self, sid) -> int:
        """Ebene 1–9, wenn die Vorlage (oder ein Elternteil) eine Überschrift ist."""
        for name in self.chain_names(sid):
            level = heading_level_of(name)
            if level:
                return level
            if name in ("title", "subtitle", "toc heading"):
                return 0
        outline = self.ppr_el(sid, "outlineLvl")
        if outline is not None:
            try:
                value = int(wattr(outline, "val", "9"))
            except ValueError:
                value = 9
            if 0 <= value < 9:
                return value + 1
        return 0

    def num_pr(self, sid) -> tuple[str | None, int]:
        """(numId, ilvl) aus der Vorlage, falls sie nummeriert."""
        num_id, ilvl = None, None
        for st in self.chain(sid):
            props = st.find(w("pPr"))
            numpr = props.find(w("numPr")) if props is not None else None
            if numpr is None:
                continue
            if num_id is None and numpr.find(w("numId")) is not None:
                num_id = wattr(numpr.find(w("numId")), "val")
            if ilvl is None and numpr.find(w("ilvl")) is not None:
                ilvl = int(wattr(numpr.find(w("ilvl")), "val", "0"))
        return num_id, ilvl or 0

    def font_of(self, sid) -> str | None:
        el = self.rpr_el(sid, "rFonts")
        return font_name(el)

    def size_of(self, sid) -> int | None:
        el = self.rpr_el(sid, "sz")
        if el is None:
            return None
        try:
            return int(wattr(el, "val"))
        except (TypeError, ValueError):
            return None

    def bold_of(self, sid) -> bool | None:
        el = self.rpr_el(sid, "b")
        return None if el is None else is_on(el)

    def italic_of(self, sid) -> bool | None:
        el = self.rpr_el(sid, "i")
        return None if el is None else is_on(el)

    def underline_of(self, sid) -> bool | None:
        el = self.rpr_el(sid, "u")
        return None if el is None else wattr(el, "val", "single") != "none"

    def has_borders(self, sid) -> bool:
        """Zeichnet eine Tabellenvorlage sichtbare Linien?"""
        for st in self.chain(sid):
            borders = st.find(f"{w('tblPr')}/{w('tblBorders')}")
            if borders is not None:
                return any(wattr(b, "val", "nil") not in ("nil", "none") for b in borders)
            # Linien können auch nur in bedingten Formaten stehen.
            for cond in st.findall(w("tblStylePr")):
                tc = cond.find(f"{w('tcPr')}/{w('tcBorders')}")
                if tc is not None and any(wattr(b, "val", "nil") not in ("nil", "none")
                                          for b in tc):
                    return True
        return False


def font_name(rfonts) -> str | None:
    if rfonts is None:
        return None
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        value = wattr(rfonts, attr)
        if value:
            return value
    return None


MONO_HINTS = ("mono", "courier", "consol", "code", "typewriter", "menlo", "monaco",
              "lucida console", "ocr a", "fixedsys", "terminal")
SYMBOL_HINTS = ("symbol", "wingding", "webdings", "dingbat", "mdl2", "fluent icons",
                "marlett", "mt extra", "emoji", "font awesome", "icons")


def is_mono(font: str | None) -> bool:
    return bool(font) and any(h in font.lower() for h in MONO_HINTS)


def is_symbol_font(font: str | None) -> bool:
    return bool(font) and any(h in font.lower() for h in SYMBOL_HINTS)
