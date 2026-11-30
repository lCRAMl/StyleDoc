"""Den Stil der Vorlage hart auf ein Word-Dokument übertragen.

Ablauf:

1. Das Dokument untersuchen (`analyze.Analysis`): Rollen aller Absätze, Läufe
   und Tabellen, Werte für das Deckblatt.
2. Listen der Vorlage in das Dokument übernehmen und die Formatvorlagen des
   Dokuments durch die der Vorlage ersetzen. Eigene Vorlagen des Dokuments
   fallen weg; nur eingebaute wie „Fußnotentext“ bleiben, die die Vorlage
   nicht kennt.
3. Jedem Absatz und Lauf die Formatvorlage seiner Rolle geben und die direkte
   Formatierung entfernen, die sie überdecken würde.
4. Tabellen, Deckblatt, Inhaltsverzeichnis, Seitenformat, Kopf- und Fußzeile.

Der Text des Dokuments bleibt unangetastet, bis auf von Hand getippte Nummern
und Aufzählungszeichen, die durch echte Nummerierung ersetzt werden.
"""

from __future__ import annotations

import copy
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

import docx
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part, XmlPart
from docx.oxml import parse_xml
from docx.parts.hdrftr import FooterPart, HeaderPart
from docx.parts.numbering import NumberingPart
from lxml import etree

from .analyze import STRUCTURAL_ROLES, Analysis, ParaPlan, RunPlan
from .ooxml import (
    PPR_ORDER, R, RPR_ORDER, SECTPR_ORDER, SETTINGS_ORDER, TBLPR_ORDER, TCPR_ORDER, W, W14,
    copy_with_rels, has_drawing, insert_ordered, local, make, new_nsid, ppr, remove_tags,
    replace_placeholders, rpr, runs, set_child, set_paragraph_text, strip_ids,
    strip_leading, twips, w, wattr
)
from .styles import KEEP_BUILTINS, StyleSheet, font_name, is_symbol_font
from .template import Template, key_of


@dataclass
class Options:
    remove_direct_formatting: bool = True   # Schrift, Größe, Farbe … entfernen
    detect_headings: bool = True            # getippte Überschriften erkennen
    number_headings: bool = True            # Überschriften nummerieren
    insert_cover: bool = True               # Deckblatt der Vorlage einsetzen
    insert_toc: bool = True                 # Verzeichnis einsetzen, wenn keines da ist
    mark_fields_dirty: bool = False         # Word aktualisiert Felder beim Öffnen


@dataclass
class Report:
    source: str = ""
    target: str = ""
    headings: Counter = field(default_factory=Counter)
    headings_detected: int = 0
    numbers_removed: int = 0
    bullets: int = 0
    numbered: int = 0
    typed_list_items: int = 0
    code_blocks: int = 0
    inline_code: int = 0
    notes: int = 0
    quotes: int = 0
    captions: int = 0
    tables: Counter = field(default_factory=Counter)
    cover: dict = field(default_factory=dict)
    cover_missing: list = field(default_factory=list)
    cover_source: str = ""
    history_rows: int = 0
    toc: str = ""
    sections: int = 0
    warnings: list = field(default_factory=list)

    def lines(self) -> list[str]:
        """Zusammenfassung zum Anzeigen, eine Zeile je Punkt."""
        out = []
        if self.headings:
            levels = ", ".join(f"Ebene {k}: {v}" for k, v in sorted(self.headings.items()))
            out.append(f"Überschriften: {sum(self.headings.values())} ({levels})")
        if self.headings_detected:
            out.append(f"  davon von Hand getippt erkannt: {self.headings_detected}")
        if self.numbers_removed:
            out.append(f"  getippte Nummern entfernt: {self.numbers_removed}")
        if self.bullets or self.numbered:
            out.append(f"Listen: {self.bullets} Aufzählungspunkte, {self.numbered} nummerierte "
                       f"Punkte")
        if self.typed_list_items:
            out.append(f"  davon getippt erkannt: {self.typed_list_items}")
        extra = [(self.code_blocks, "Codeblock-Absätze"), (self.inline_code, "Code im Text"),
                 (self.notes, "Hinweise"), (self.quotes, "Zitate"),
                 (self.captions, "Beschriftungen")]
        parts = [f"{n} {label}" for n, label in extra if n]
        if parts:
            out.append("Weitere: " + ", ".join(parts))
        t = self.tables
        if sum(t.values()):
            out.append(f"Tabellen: {t['mfc']} MFC-Telegramm, {t['standard']} Standard, "
                       f"{t['borderless']} ohne Rahmen (unverändert)")
        if self.cover or self.cover_missing:
            found = ", ".join(f"{k} = {v}" for k, v in self.cover.items())
            out.append("Deckblatt: " + (found or "keine Werte gefunden")
                       + (f" (aus: {self.cover_source})" if self.cover_source else ""))
            if self.cover_missing:
                out.append("  Platzhalter eingesetzt für: " + ", ".join(self.cover_missing))
            if self.history_rows:
                out.append(f"  Versionsverlauf: {self.history_rows} Einträge übernommen")
        if self.toc:
            out.append(f"Inhaltsverzeichnis: {self.toc}")
        if self.sections > 1:
            out.append(f"Abschnitte: {self.sections}")
        for warning in dict.fromkeys(self.warnings):
            out.append(f"Hinweis: {warning}")
        return out


RPR_REMOVE = {"rFonts", "sz", "szCs", "color", "highlight", "shd", "caps", "smallCaps", "kern",
              "spacing", "w", "position", "effect", "outline", "shadow", "emboss", "imprint",
              "bdr", "fitText", "em", "eastAsianLayout", "glow", "reflection", "textOutline",
              "textFill", "scene3d", "props3d", "ligatures", "numForm", "numSpacing",
              "stylisticSets", "cntxtAlts"}
RPR_EMPHASIS = {"b", "bCs", "i", "iCs", "u"}
PPR_REMOVE = {"spacing", "ind", "shd", "pBdr", "outlineLvl", "contextualSpacing", "mirrorIndents",
              "textAlignment", "cnfStyle"}
TBLPR_REPLACE = {"tblStyle", "tblBorders", "shd", "tblCellMar", "tblInd", "jc", "tblLook",
                 "tblStyleRowBandSize", "tblStyleColBandSize", "tblLayout", "tblCellSpacing"}

TOC_PLACEHOLDER = "Inhaltsverzeichnis – wird aktualisiert, sobald Word das Dokument öffnet."


def transfer(template: str | Path | Template, source: str | Path, target: str | Path,
             options: Options | None = None) -> Report:
    """Überträgt den Stil von `template` auf `source` und speichert als `target`."""
    tpl = template if isinstance(template, Template) else Template(template)
    if Path(source).resolve() == Path(target).resolve():
        raise ValueError("Ziel und Quelle sind dieselbe Datei; das Original wird nie überschrieben.")
    doc = docx.Document(str(source))
    report = Report(source=str(source), target=str(target))
    _Transfer(doc, tpl, options or Options(), report).run()
    doc.save(str(target))
    return report


def mark_fields_for_update(path: str | Path) -> None:
    """Lässt Word beim nächsten Öffnen alle Felder aktualisieren (Ersatz, wenn Word fehlt)."""
    doc = docx.Document(str(path))
    settings = doc.settings.element
    remove_tags(settings, ("updateFields",))
    insert_ordered(settings, make("updateFields", val="true"), SETTINGS_ORDER)
    doc.save(str(path))


class _Transfer:
    def __init__(self, doc, tpl: Template, options: Options, report: Report) -> None:
        self.doc = doc
        self.tpl = tpl
        self.options = options
        self.report = report
        self.part = doc.part
        self.style_map: dict[str, str] = {}     # alte Kennung im Dokument -> neue
        self.num_map: dict[str, str] = {}       # numId der Vorlage -> numId im Dokument
        self.groups: dict[object, str] = {}     # nummerierte Liste -> eigene numId
        self.extra_roots: list = []             # Fußnoten, Kopf-/Fußzeilen …
        self.removed: set = set()

    # ================================================================ Ablauf

    def run(self) -> None:
        self.an = Analysis(self.doc, self.tpl, self.options)
        self.removed = {id(el) for el in self.an.front.remove}
        self._merge_numbering()
        self._replace_styles()
        self._theme_and_settings()
        self._apply_paragraphs()
        self._apply_tables()
        self._front_and_toc()
        self._sections()
        self._notes_parts()
        self._final_pass()

    # ============================================================ Listen

    def _numbering_root(self):
        try:
            return self.part.part_related_by(RT.NUMBERING).element
        except KeyError:
            package = self.part.package
            partname = package.next_partname("/word/numbering%d.xml")
            element = parse_xml(f'<w:numbering xmlns:w="{W}"/>')
            numbering = NumberingPart(partname, CT.WML_NUMBERING, element, package)
            self.part.relate_to(numbering, RT.NUMBERING)
            return element

    def _merge_numbering(self) -> None:
        root = self._numbering_root()
        self.numbering = root
        abs_ids = [int(wattr(a, "abstractNumId", "0")) for a in root.findall(w("abstractNum"))]
        num_ids = [int(wattr(n, "numId", "0")) for n in root.findall(w("num"))]
        self.next_abs = max(abs_ids, default=-1) + 1
        self.next_num = max(num_ids, default=0) + 1
        src = self.tpl.numbering_root
        if src is None:
            return
        abs_map = {}
        for a in src.findall(w("abstractNum")):
            clone = copy.deepcopy(a)
            new_id = str(self.next_abs)
            self.next_abs += 1
            abs_map[wattr(a, "abstractNumId")] = new_id
            clone.set(w("abstractNumId"), new_id)
            nsid = clone.find(w("nsid"))
            if nsid is not None:
                nsid.set(w("val"), new_nsid())
            self._insert_abstract(clone)
        for n in src.findall(w("num")):
            clone = copy.deepcopy(n)
            new_id = str(self.next_num)
            self.next_num += 1
            self.num_map[wattr(n, "numId")] = new_id
            clone.set(w("numId"), new_id)
            for attr in list(clone.attrib):
                if attr != w("numId"):
                    del clone.attrib[attr]          # z. B. w16cid:durableId
            ref = clone.find(w("abstractNumId"))
            if ref is not None:
                ref.set(w("val"), abs_map.get(wattr(ref, "val"), wattr(ref, "val")))
            self._insert_num(clone)
        if any(a.find(f"{w('lvl')}/{w('lvlPicBulletId')}") is not None
               for a in src.findall(w("abstractNum"))):
            self.report.warnings.append("Bild-Aufzählungszeichen der Vorlage werden nicht "
                                        "übernommen.")

    def _insert_abstract(self, el) -> None:
        existing = self.numbering.findall(w("abstractNum"))
        if existing:
            existing[-1].addnext(el)
            return
        pics = self.numbering.findall(w("numPicBullet"))
        if pics:
            pics[-1].addnext(el)
        else:
            self.numbering.insert(0, el)

    def _insert_num(self, el) -> None:
        cleanup = self.numbering.find(w("numIdMacAtCleanup"))
        if cleanup is not None:
            cleanup.addprevious(el)
        else:
            self.numbering.append(el)

    def _remap_nums(self, root) -> None:
        for num_id in root.iter(w("numId")):
            value = wattr(num_id, "val")
            if value in self.num_map:
                num_id.set(w("val"), self.num_map[value])

    def _list_num(self, group) -> str | None:
        """Eigene Nummerierung je Liste, damit jede Liste bei 1 beginnt."""
        if group in self.groups:
            return self.groups[group]
        num_id, _ = self.tpl.sheet.num_pr(self.tpl.style_id("number", 1))
        mapped = self.num_map.get(num_id or "")
        num = next((n for n in self.numbering.findall(w("num")) if wattr(n, "numId") == mapped),
                   None)
        if num is None:
            return None
        abstract = wattr(num.find(w("abstractNumId")), "val")
        new_id = str(self.next_num)
        self.next_num += 1
        el = make("num", numId=new_id)
        etree.SubElement(el, w("abstractNumId")).set(w("val"), abstract)
        for ilvl in range(9):
            ov = etree.SubElement(el, w("lvlOverride"))
            ov.set(w("ilvl"), str(ilvl))
            etree.SubElement(ov, w("startOverride")).set(w("val"), "1")
        self._insert_num(el)
        self.groups[group] = new_id
        return new_id

    # ====================================================== Formatvorlagen

    def _replace_styles(self) -> None:
        old = self.an.sheet
        new_root = copy.deepcopy(self.tpl.styles_root)
        self._remap_nums(new_root)
        if not self.options.number_headings:
            sheet = StyleSheet(new_root)
            for st in new_root.findall(w("style")):
                if sheet.heading_level(wattr(st, "styleId")):
                    numpr = st.find(f"{w('pPr')}/{w('numPr')}")
                    if numpr is not None:
                        numpr.getparent().remove(numpr)
        tpl_ids = set(self.tpl.sheet.by_id)

        kept = []
        for sid, st in old.by_id.items():
            name, kind = old.name(sid), old.kind(sid)
            match = self.tpl.sheet.find(name, kind)
            if match:
                self.style_map[sid] = match
            elif name in KEEP_BUILTINS:
                new_id = sid if sid not in tpl_ids else f"{sid}Dok"
                clone = copy.deepcopy(st)
                clone.set(w("styleId"), new_id)
                kept.append(clone)
                self.style_map[sid] = new_id
        for clone in kept:
            for tag in ("basedOn", "next", "link"):
                el = clone.find(w(tag))
                if el is not None:
                    target = self.style_map.get(wattr(el, "val"))
                    if target:
                        el.set(w("val"), target)
                    else:
                        clone.remove(el)
            new_root.append(clone)

        styles_part = self.part._styles_part
        styles_part._element = new_root
        self.sheet = StyleSheet(new_root)

    def _theme_and_settings(self) -> None:
        if self.tpl.theme_blob:
            try:
                theme = self.part.part_related_by(RT.THEME)
                if isinstance(theme, XmlPart):
                    theme._element = parse_xml(self.tpl.theme_blob)
                else:
                    theme._blob = self.tpl.theme_blob
            except KeyError:
                package = self.part.package
                theme = Part(package.next_partname("/word/theme/theme%d.xml"), CT.OFC_THEME,
                             self.tpl.theme_blob, package)
                self.part.relate_to(theme, RT.THEME)
        settings = self.doc.settings.element
        remove_tags(settings, ("compat", "linkStyles"))
        if self.tpl.compat is not None:
            insert_ordered(settings, copy.deepcopy(self.tpl.compat), SETTINGS_ORDER)
        remove_tags(settings, ("evenAndOddHeaders",))
        if self.tpl.even_odd:
            insert_ordered(settings, make("evenAndOddHeaders"), SETTINGS_ORDER)
        if self.options.mark_fields_dirty:
            remove_tags(settings, ("updateFields",))
            insert_ordered(settings, make("updateFields", val="true"), SETTINGS_ORDER)

    # ============================================================ Absätze

    def _apply_paragraphs(self) -> None:
        for p, plan in self.an.paras.items():
            if id(p) in self.removed:
                continue
            self._apply_paragraph(p, plan)

    def _apply_paragraph(self, p, plan: ParaPlan) -> None:
        role, level = plan.role, plan.level
        if plan.table and role not in ("bullet", "number"):
            role = "normal"
        if role in ("bullet", "number"):
            base = "list bullet" if role == "bullet" else "list number"
            level = max(1, min(level, self.tpl.max_level(base) or 1))
        style_id = self.tpl.style_id(role, level) or self.tpl.style_id("normal")
        if role == "heading" and self.tpl.style_id("heading", level) is None:
            self.report.warnings.append("Die Vorlage hat keine Formatvorlage „Überschrift 1“.")

        props = ppr(p)
        if self.options.remove_direct_formatting:
            keep_jc = has_drawing(p) or bool(plan.table)
            remove_tags(props, PPR_REMOVE | (set() if keep_jc else {"jc"}))
            mark = props.find(w("rPr"))
            if mark is not None:
                _clean_rpr(mark, keep_fonts=False, structural=True)
        else:
            remove_tags(props, ("cnfStyle", "outlineLvl"))
        remove_tags(props, ("pStyle", "numPr"))
        if style_id and style_id != self.tpl.style_id("normal"):
            insert_ordered(props, make("pStyle", val=style_id), PPR_ORDER)
        if role == "number":
            num_id = self._list_num(plan.group)
            if num_id:
                numpr = make("numPr")
                etree.SubElement(numpr, w("ilvl")).set(w("val"), str(level - 1))
                etree.SubElement(numpr, w("numId")).set(w("val"), num_id)
                insert_ordered(props, numpr, PPR_ORDER)
        if not len(props):
            p.remove(props)
        if plan.strip:
            strip_leading(p, plan.strip)

        structural = role in STRUCTURAL_ROLES
        for r in runs(p):
            self._apply_run(r, self.an.runs.get(r) or RunPlan(), structural)
        self._count(role, level, plan)

    def _apply_run(self, r, rp: RunPlan, structural: bool) -> None:
        props = rpr(r)
        old = props.find(w("rStyle"))
        old_id = wattr(old, "val") if old is not None else None
        style_id = None
        add = {"b": rp.add_b, "i": rp.add_i, "u": rp.add_u}
        if rp.char_role == "code":
            style_id = self.tpl.char_style_id("code")
            self.report.inline_code += 1
        elif rp.char_role == "hyperlink":
            style_id = self.tpl.char_style_id("hyperlink") or self.style_map.get(old_id or "")
        elif rp.char_role in ("strong", "emphasis"):
            style_id = self.tpl.char_style_id(rp.char_role)
            if not style_id:
                add["b" if rp.char_role == "strong" else "i"] = True
        elif rp.char_role == "keep":
            style_id = self.style_map.get(old_id or "")
        remove_tags(props, ("rStyle",))
        if style_id:
            insert_ordered(props, make("rStyle", val=style_id), RPR_ORDER)
        if self.options.remove_direct_formatting:
            _clean_rpr(props, keep_fonts=rp.symbol, structural=structural)
        if not structural:
            for tag, wanted in add.items():
                if wanted and props.find(w(tag)) is None:
                    el = make(tag) if tag != "u" else make("u", val="single")
                    insert_ordered(props, el, RPR_ORDER)
        if not len(props):
            r.remove(props)

    def _count(self, role: str, level: int, plan: ParaPlan) -> None:
        rep = self.report
        if role == "heading":
            rep.headings[level] += 1
            rep.headings_detected += plan.detected
            rep.numbers_removed += bool(plan.strip)
        elif role == "bullet":
            rep.bullets += 1
            rep.typed_list_items += plan.detected
        elif role == "number":
            rep.numbered += 1
            rep.typed_list_items += plan.detected
        elif role == "code":
            rep.code_blocks += 1
        elif role == "note":
            rep.notes += 1
        elif role == "quote":
            rep.quotes += 1
        elif role == "caption":
            rep.captions += 1

    # ============================================================ Tabellen

    def _apply_tables(self) -> None:
        for tbl, tp in self.an.tables.items():
            if id(tbl) in self.removed or any(id(a) in self.removed for a in tbl.iterancestors()):
                continue
            self.report.tables[tp.kind] += 1
            if tp.kind == "borderless":
                continue
            spec = self.tpl.mfc if tp.kind == "mfc" else self.tpl.standard
            props = tbl.find(w("tblPr"))
            if props is None:
                props = make("tblPr")
                tbl.insert(0, props)
            remove_tags(props, TBLPR_REPLACE)
            if spec.style_id:
                insert_ordered(props, make("tblStyle", val=spec.style_id), TBLPR_ORDER)
            for extra in spec.tblpr:
                set_child(props, copy.deepcopy(extra), TBLPR_ORDER)
            look = copy.deepcopy(spec.look) if spec.look is not None else make(
                "tblLook", val="04A0", firstRow="1", lastRow="0", firstColumn="1",
                lastColumn="0", noHBand="0", noVBand="1")
            header = tp.kind == "mfc" or tp.rows > 1
            if not header:
                _look_off(look, "firstRow", 0x0020)
            insert_ordered(props, look, TBLPR_ORDER)

            if tp.kind == "mfc":
                self._mfc_width(tbl, props, spec)
            else:
                avail = self.tpl.text_width_landscape if tp.landscape else self.tpl.text_width
                _fit_width(tbl, props, avail)

            rows = tbl.findall(w("tr"))
            first_is_header = header and (spec.look is None or _look_on(look, "firstRow", 0x20))
            for i, tr in enumerate(rows):
                trpr = tr.find(w("trPr"))
                if trpr is not None:
                    remove_tags(trpr, ("cnfStyle",))
                if i == 0 and spec.header_repeat and tp.rows > 1 and tp.kind == "standard":
                    if trpr is None:
                        trpr = make("trPr")
                        tblpr_ex = tr.find(w("tblPrEx"))
                        (tblpr_ex.addnext if tblpr_ex is not None else
                         (lambda e: tr.insert(0, e)))(trpr)
                    if trpr.find(w("tblHeader")) is None:
                        trpr.append(make("tblHeader"))
                for tc in tr.findall(w("tc")):
                    tcpr = tc.find(w("tcPr"))
                    if tcpr is not None:
                        remove_tags(tcpr, ("shd", "tcBorders", "tcMar", "cnfStyle"))
                if tp.kind == "mfc":
                    role = f"r{i}"
                elif first_is_header and i == 0:
                    role = "header"
                else:
                    data_index = i - 1 if first_is_header else i
                    role = "odd" if data_index % 2 == 0 else "even"
                overlay = spec.overlays.get(role)
                if overlay:
                    _apply_overlay(tr, overlay)

    def _mfc_width(self, tbl, props, spec) -> None:
        if spec.width is not None:
            set_child(props, copy.deepcopy(spec.width), TBLPR_ORDER)
        if not spec.grid:
            return
        width = str(spec.grid[0])
        for col in tbl.findall(f"{w('tblGrid')}/{w('gridCol')}"):
            col.set(w("w"), width)
        for tcw in tbl.findall(f"{w('tr')}/{w('tc')}/{w('tcPr')}/{w('tcW')}"):
            tcw.set(w("w"), width)
            tcw.set(w("type"), "dxa")

    # ======================================================= Deckblatt & TOC

    def _front_and_toc(self) -> None:
        fm = self.an.front
        for el in fm.remove:
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
        body = self.doc.element.body
        new = []
        if self.options.insert_cover and self.tpl.cover:
            new += self._build_cover()
        if self.an.toc_present:
            self.report.toc = "vorhanden, Stil übernommen"
        elif self.options.insert_toc and self.tpl.toc is not None:
            new += self._build_toc()
            self.report.toc = "eingefügt"
        else:
            self.report.toc = "keines"
        for i, el in enumerate(new):
            body.insert(i, el)

    def _copy(self, el):
        clone = copy_with_rels(el, self.tpl.part, self.part, self.report.warnings)
        strip_ids(clone)
        self._remap_nums(clone)
        return clone

    def _build_cover(self) -> list:
        fm = self.an.front
        values = fm.values
        missing = []

        def resolve(name: str) -> str:
            value = values.get(key_of(name))
            if value:
                return value
            if name not in missing:
                missing.append(name)
            return f"[{name}]"

        els = [self._copy(el) for el in self.tpl.cover]
        tables = [el for el in els if local(el) == "tbl"]
        history_keys = [key_of(h) for h in fm.history_headers]
        for rr in self.tpl.repeat_rows:
            if rr.table >= len(tables):
                continue
            rows = tables[rr.table].findall(w("tr"))
            if rr.row >= len(rows):
                continue
            row = rows[rr.row]
            entries = fm.history or [None]
            columns = _column_map(rr.keys, history_keys, len(fm.history[0]) if fm.history else 0)
            for entry in entries:
                clone = copy.deepcopy(row)
                for ci, tc in enumerate(clone.findall(w("tc"))):
                    key = rr.keys[ci] if ci < len(rr.keys) else None
                    if key is None:
                        continue
                    if entry is None:
                        value = resolve(key)
                    else:
                        col = columns.get(ci)
                        value = entry[col] if col is not None and col < len(entry) else ""
                    target = next((p for p in tc.iter(w("p"))
                                   if "{" in "".join(t.text or "" for t in p.iter(w("t")))),
                                  None)
                    if target is not None:
                        set_paragraph_text(target, value)
                row.addprevious(clone)
            row.getparent().remove(row)
            self.report.history_rows = len(fm.history)

        for el in els:
            paragraphs = [el] if local(el) == "p" else list(el.iter(w("p")))
            for p in paragraphs:
                replace_placeholders(p, resolve)
        self.report.cover = {name: values[key_of(name)] for name in self.tpl.cover_keys()
                             if values.get(key_of(name))}
        self.report.cover_missing = missing
        self.report.cover_source = fm.cover_found
        return els

    def _build_toc(self) -> list:
        toc = self.tpl.toc
        out = [self._copy(el) for el in toc.before]
        p = make("p")
        if toc.field_ppr is not None:
            p.append(copy.deepcopy(toc.field_ppr))

        def add_run(child):
            r = etree.SubElement(p, w("r"))
            r.append(child)

        add_run(make("fldChar", fldCharType="begin", dirty="true"))
        instr = make("instrText")
        instr.text = f" {toc.instruction} "
        instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        add_run(instr)
        add_run(make("fldChar", fldCharType="separate"))
        text = make("t")
        text.text = TOC_PLACEHOLDER
        add_run(text)
        add_run(make("fldChar", fldCharType="end"))
        out.append(p)
        out += [self._copy(el) for el in toc.after]
        return out

    # =========================================================== Abschnitte

    def _sections(self) -> None:
        body = self.doc.element.body
        sects = [sp for sp in body.iter(w("sectPr")) if local(sp.getparent()) in ("pPr", "body")]
        self.report.sections = len(sects)
        old_rids = []
        for sp in sects:
            for ref in list(sp):
                if local(ref) in ("headerReference", "footerReference"):
                    old_rids.append(ref.get(f"{{{R}}}id"))
                    sp.remove(ref)
            remove_tags(sp, ("titlePg",))
            size = sp.find(w("pgSz"))
            landscape = size is not None and (wattr(size, "orient") == "landscape"
                                              or twips(size, "w") > twips(size, "h"))
            if self.tpl.page_size is not None:
                new_size = copy.deepcopy(self.tpl.page_size)
                if landscape:
                    width, height = wattr(new_size, "w"), wattr(new_size, "h")
                    new_size.set(w("w"), height)
                    new_size.set(w("h"), width)
                    new_size.set(w("orient"), "landscape")
                elif w("orient") in new_size.attrib:
                    del new_size.attrib[w("orient")]
                set_child(sp, new_size, SECTPR_ORDER)
            if self.tpl.page_margins is not None:
                set_child(sp, copy.deepcopy(self.tpl.page_margins), SECTPR_ORDER)
            if self.tpl.doc_grid is not None:
                set_child(sp, copy.deepcopy(self.tpl.doc_grid), SECTPR_ORDER)
        if not sects:
            return
        first = sects[0]
        # Referenzen kommen vor alles andere im Abschnitt; umgekehrt einfügen.
        for kind, typ, src in reversed(self.tpl.header_footer):
            part = self._copy_header_footer(kind, src)
            rid = self.part.relate_to(part, RT.HEADER if kind == "headerReference" else RT.FOOTER)
            ref = make(kind, type=typ)
            ref.set(f"{{{R}}}id", rid)
            first.insert(0, ref)
        if self.tpl.title_page:
            insert_ordered(first, make("titlePg"), SECTPR_ORDER)
        for rid in set(filter(None, old_rids)):
            if rid in self.part.rels:
                self.part.drop_rel(rid)

    def _copy_header_footer(self, kind: str, src):
        header = kind == "headerReference"
        cls = HeaderPart if header else FooterPart
        package = self.part.package
        partname = package.next_partname("/word/header%d.xml" if header else "/word/footer%d.xml")
        new = cls(partname, src.content_type, copy.deepcopy(src.element), package)
        new._element = copy_with_rels(src.element, src, new, self.report.warnings)
        self._remap_nums(new._element)
        self.extra_roots.append(new._element)
        return new

    # ======================================================= Fußnoten & Co.

    def _notes_parts(self) -> None:
        for reltype in (RT.FOOTNOTES, RT.ENDNOTES, RT.COMMENTS):
            try:
                part = self.part.part_related_by(reltype)
            except KeyError:
                continue
            if isinstance(part, XmlPart):
                root = part.element
                self._clean_notes(root)
                self.extra_roots.append(root)
            else:
                root = etree.fromstring(part.blob)
                self._clean_notes(root)
                self.extra_roots.append(root)
                part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                                            standalone=True)

    def _clean_notes(self, root) -> None:
        for p in root.iter(w("p")):
            props = p.find(w("pPr"))
            if props is not None:
                style = props.find(w("pStyle"))
                if style is not None:
                    new = self.style_map.get(wattr(style, "val"))
                    if new:
                        style.set(w("val"), new)
                    else:
                        props.remove(style)
                if self.options.remove_direct_formatting:
                    remove_tags(props, PPR_REMOVE | {"jc"})
            for r in runs(p):
                props = r.find(w("rPr"))
                if props is None:
                    continue
                style = props.find(w("rStyle"))
                if style is not None:
                    new = self.style_map.get(wattr(style, "val"))
                    if new:
                        style.set(w("val"), new)
                    else:
                        props.remove(style)
                if self.options.remove_direct_formatting:
                    symbol = is_symbol_font(font_name(props.find(w("rFonts"))))
                    _clean_rpr(props, keep_fonts=symbol, structural=False)

    # ===================================================== Abschlussprüfung

    def _final_pass(self) -> None:
        """Keine Verweise auf Formatvorlagen oder Listen, die es nicht mehr gibt."""
        valid_styles = set(self.sheet.by_id)
        valid_nums = {wattr(n, "numId") for n in self.numbering.findall(w("num"))} | {"0"}
        for root in [self.doc.element] + self.extra_roots:
            for tag in ("pStyle", "rStyle", "tblStyle"):
                for el in list(root.iter(w(tag))):
                    if wattr(el, "val") not in valid_styles:
                        el.getparent().remove(el)
            for numpr in list(root.iter(w("numPr"))):
                num_id = numpr.find(w("numId"))
                if num_id is not None and wattr(num_id, "val") not in valid_nums:
                    numpr.getparent().remove(numpr)


# --------------------------------------------------------------- Helfer

def _clean_rpr(props, keep_fonts: bool, structural: bool) -> None:
    drop = set(RPR_REMOVE)
    if keep_fonts:
        drop.discard("rFonts")
    if structural:
        drop |= RPR_EMPHASIS
    for child in list(props):
        ns = etree.QName(child).namespace if isinstance(child.tag, str) else None
        if ns in (W, W14) and local(child) in drop:
            props.remove(child)


def _look_on(look, attr: str, bit: int) -> bool:
    value = wattr(look, attr)
    if value is not None:
        return value in ("1", "true", "on")
    try:
        return bool(int(wattr(look, "val", "0"), 16) & bit)
    except ValueError:
        return False


def _look_off(look, attr: str, bit: int) -> None:
    look.set(w(attr), "0")
    try:
        value = int(wattr(look, "val", "0"), 16) & ~bit
        look.set(w("val"), f"{value:04X}")
    except ValueError:
        pass


def _fit_width(tbl, props, avail: int) -> None:
    """Zu breite Tabellen auf die Textbreite verkleinern, Verhältnisse bleiben."""
    width = props.find(w("tblW"))
    if width is not None and wattr(width, "type") == "pct":
        return
    cols = tbl.findall(f"{w('tblGrid')}/{w('gridCol')}")
    total = sum(twips(c, "w") for c in cols)
    if not total or total <= avail:
        return
    factor = avail / total
    for c in cols:
        c.set(w("w"), str(int(twips(c, "w") * factor)))
    for tcw in tbl.findall(f"{w('tr')}/{w('tc')}/{w('tcPr')}/{w('tcW')}"):
        if wattr(tcw, "type", "dxa") == "dxa":
            tcw.set(w("w"), str(int(twips(tcw, "w") * factor)))
    if width is not None and wattr(width, "type") == "dxa":
        width.set(w("w"), str(avail))


def _apply_overlay(tr, overlay) -> None:
    for tc in tr.findall(w("tc")):
        if overlay.tcpr:
            tcpr = tc.find(w("tcPr"))
            if tcpr is None:
                tcpr = make("tcPr")
                tc.insert(0, tcpr)
            for el in overlay.tcpr:
                set_child(tcpr, copy.deepcopy(el), TCPR_ORDER)
        for p in tc.findall(w("p")):
            if overlay.ppr:
                props = ppr(p)
                for el in overlay.ppr:
                    set_child(props, copy.deepcopy(el), PPR_ORDER)
            if overlay.rpr:
                for r in runs(p):
                    props = rpr(r)
                    for el in overlay.rpr:
                        set_child(props, copy.deepcopy(el), RPR_ORDER)


def _column_map(keys: list, history_keys: list[str], width: int) -> dict[int, int]:
    """Spalte der Vorlage -> Spalte im Versionsverlauf des Dokuments."""
    out, used = {}, set()
    for ci, key in enumerate(keys):
        if key and key_of(key) in history_keys:
            col = history_keys.index(key_of(key))
            out[ci] = col
            used.add(col)
    for ci, key in enumerate(keys):
        if key and ci not in out:
            free = next((c for c in range(width) if c not in used and c >= ci), None)
            if free is None:
                free = next((c for c in range(width) if c not in used), None)
            if free is not None:
                out[ci] = free
                used.add(free)
    return out
