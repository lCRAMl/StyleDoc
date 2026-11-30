"""Das Zieldokument untersuchen, bevor irgendetwas verändert wird.

Ergebnis ist ein Plan: für jeden Absatz eine Rolle (Überschrift Ebene 2,
Aufzählung, Codeblock …), für jeden Lauf, ob er Code ist oder eine
Zeichenvorlage braucht, für jede Tabelle ihre Art. Erst danach werden die
Formatvorlagen des Dokuments ersetzt; dann wäre die Information verloren.

Die Erkennung von Hand getippter Überschriften und Listen ist bewusst
vorsichtig. Lieber bleibt eine Zeile Standardtext, als dass ein Satz zur
Überschrift wird.
"""

from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime

from .ooxml import (
    R, field_depth_change, field_instructions, has_drawing, has_page_break,
    is_empty_paragraph, is_on, is_toc_instruction, local, paragraph_text, run_text, runs,
    twips, w, wattr
)
from .styles import KEEP_BUILTINS, StyleSheet, font_name, is_mono, is_symbol_font
from .template import Template, key_of

# ------------------------------------------------------------------ Muster

TYPED_NUMBER = re.compile(r"^\s*(\d{1,3}(?:\.\d{1,3})*)([.)])?([ \t ]+)")
TYPED_BULLET = re.compile(r"^([ \t]*)([•·▪■◦‣●○►▶✓✔\-–—*])[ \t ]+(?=\S)")
TYPED_ITEM = re.compile(r"^\s*(\d{1,2})[.)][ \t ]+(?=\S)")
CAPTION_TEXT = re.compile(
    r"^(Abbildung|Abb\.|Bild|Tabelle|Tab\.|Grafik|Diagramm|Figure|Fig\.|Table)\s*\d", re.I)
NOTE_TEXT = re.compile(
    r"^(Hinweis|Achtung|Wichtig|Warnung|Vorsicht|Tipp|Info|Note|Warning|Caution|Important|Tip)"
    r"\s*[:!]", re.I)
NOTE_STYLE = re.compile(r"hinweis|achtung|warn|wichtig|important|caution|tipp|\btip\b|\bnote\b|"
                        r"\binfo\b|callout", re.I)
TOC_HEADING_TEXT = re.compile(
    r"^(inhalt|inhaltsverzeichnis|inhaltsübersicht|contents|table of contents)$", re.I)
VERSION_TEXT = re.compile(r"\b(?:version|ver\.|revision|rev\.)\s*:?\s*(v?\d[\w.\-]*)", re.I)
MONTHS = ("januar|februar|märz|april|mai|juni|juli|august|september|oktober|november|"
          "dezember")
DATE_TEXT = re.compile(
    rf"\b(\d{{1,2}}\.\s?\d{{1,2}}\.\s?\d{{2,4}}|\d{{4}}-\d{{2}}-\d{{2}}|"
    rf"\d{{1,2}}\.\s?(?:{MONTHS})\s+\d{{4}})\b", re.I)
INFO_WORDS = re.compile(r"(?i)\b(version|ver\.|revision|rev\.|stand|datum|date|vom)\b|[:,;|–\-/()]")
HISTORY_TITLE = re.compile(
    r"versions?verlauf|änderungs(historie|verlauf|übersicht|nachweis)|revisions?|history|historie",
    re.I)
PLACEHOLDER_VALUE = re.compile(r"^\[[^\]]*\]$|[{}]")

CODE_STYLE_NAMES = {"html preformatted", "plain text", "macro", "nur text",
                    "html vorformatiert", "quelltext", "source code"}

STRUCTURAL_ROLES = {"heading", "title", "subtitle", "toc", "toc_heading", "caption"}


@dataclass
class ParaPlan:
    role: str = "normal"
    level: int = 0
    strip: int = 0              # führende Zeichen entfernen (getippte Nummer, Punkt)
    group: object = None        # nummerierte Liste: gemeinsamer Zähler
    table: str = ""             # "" | "standard" | "mfc" | "borderless"
    mfc_row: int = -1
    detected: bool = False      # nur durch die Heuristik gefunden


@dataclass
class RunPlan:
    mono: bool = False
    symbol: bool = False
    char_role: str | None = None    # code | hyperlink | strong | emphasis | keep
    add_b: bool = False
    add_i: bool = False
    add_u: bool = False


@dataclass
class TablePlan:
    kind: str                   # mfc | standard | borderless
    rows: int
    cols: int
    landscape: bool = False


@dataclass
class FrontMatter:
    values: dict[str, str] = field(default_factory=dict)
    history: list[list[str]] = field(default_factory=list)
    history_headers: list[str] = field(default_factory=list)
    remove: list = field(default_factory=list)
    cover_found: str = ""       # wie das alte Deckblatt erkannt wurde


class NumberingInfo:
    """Liest die Listendefinitionen des Zieldokuments (Format je Ebene)."""

    def __init__(self, root, sheet: StyleSheet) -> None:
        self.sheet = sheet
        self.abstract: dict[str, object] = {}
        self.nums: dict[str, object] = {}
        if root is None:
            return
        for a in root.findall(w("abstractNum")):
            self.abstract[wattr(a, "abstractNumId")] = a
        for n in root.findall(w("num")):
            self.nums[wattr(n, "numId")] = n

    def level(self, num_id: str | None, ilvl: int, depth: int = 0):
        num = self.nums.get(num_id or "")
        if num is None or depth > 3:
            return None
        for ov in num.findall(w("lvlOverride")):
            if wattr(ov, "ilvl") == str(ilvl) and ov.find(w("lvl")) is not None:
                return ov.find(w("lvl"))
        abs_el = num.find(w("abstractNumId"))
        a = self.abstract.get(wattr(abs_el, "val") if abs_el is not None else "")
        if a is None:
            return None
        link = a.find(w("numStyleLink"))
        if link is not None:                      # Listenformatvorlage: dort steht die Liste
            linked, _ = self.sheet.num_pr(wattr(link, "val"))
            return self.level(linked, ilvl, depth + 1)
        for lvl in a.findall(w("lvl")):
            if wattr(lvl, "ilvl") == str(ilvl):
                return lvl
        return None

    def fmt(self, num_id: str | None, ilvl: int) -> str | None:
        lvl = self.level(num_id, ilvl)
        if lvl is None:
            return None
        fmt = lvl.find(w("numFmt"))
        return wattr(fmt, "val", "decimal") if fmt is not None else "decimal"


class Analysis:
    def __init__(self, doc, template: Template, options) -> None:
        self.doc = doc
        self.tpl = template
        self.options = options
        self.sheet = StyleSheet(doc.styles.element)
        self.numbering = NumberingInfo(_numbering_root(doc), self.sheet)
        self.body = doc.element.body

        self.paras: dict[object, ParaPlan] = {}
        self.runs: dict[object, RunPlan] = {}
        self.tables: dict[object, TablePlan] = {}
        self.front = FrontMatter()
        self.toc_paras: set = set()
        self.toc_heading = None
        self.toc_present = False
        self.cover_sdt = None

        self.flow = self._flow(self.body)          # Absätze/Tabellen der obersten Ebene
        self.body_size = self._body_size()
        self._find_toc()
        self._classify_flow()
        self._classify_tables()
        if options.insert_cover:
            self._front_matter()
        if options.detect_headings:
            self._typed_headings()
        self._typed_lists()
        self._captions()
        self._classify_runs()

    # ============================================================ Grundlagen

    def _flow(self, container) -> list:
        out = []
        for el in container:
            tag = local(el)
            if tag in ("p", "tbl"):
                out.append(el)
            elif tag == "sdt":
                gallery = el.find(f"{w('sdtPr')}/{w('docPartObj')}/{w('docPartGallery')}")
                if gallery is not None and "cover" in wattr(gallery, "val", "").lower() \
                        and self.cover_sdt is None and not out:
                    self.cover_sdt = el
                    continue
                content = el.find(w("sdtContent"))
                if content is not None:
                    out.extend(self._flow(content))
            elif tag in ("customXml", "smartTag"):
                out.extend(self._flow(el))
        return out

    def style_of(self, p) -> str | None:
        ppr = p.find(w("pPr"))
        st = ppr.find(w("pStyle")) if ppr is not None else None
        sid = wattr(st, "val") if st is not None else None
        return sid if sid in self.sheet.by_id else self.sheet.default_id("paragraph")

    def run_size(self, r, p_sid) -> int:
        rpr = r.find(w("rPr"))
        el = rpr.find(w("sz")) if rpr is not None else None
        if el is not None:
            return _int(wattr(el, "val"), 20)
        rsid = _rstyle(r)
        for size in (self.sheet.size_of(rsid), self.sheet.size_of(p_sid)):
            if size:
                return size
        default = self.sheet.default_rpr_el("sz")
        return _int(wattr(default, "val"), 20) if default is not None else 20

    def run_bold(self, r, p_sid) -> bool:
        rpr = r.find(w("rPr"))
        el = rpr.find(w("b")) if rpr is not None else None
        if el is not None:
            return is_on(el)
        for value in (self.sheet.bold_of(_rstyle(r)), self.sheet.bold_of(p_sid)):
            if value is not None:
                return value
        return False

    def run_font(self, r, p_sid) -> str | None:
        rpr = r.find(w("rPr"))
        font = font_name(rpr.find(w("rFonts"))) if rpr is not None else None
        return (font or self.sheet.font_of(_rstyle(r)) or self.sheet.font_of(p_sid)
                or font_name(self.sheet.default_rpr_el("rFonts")))

    def text_runs(self, p) -> list:
        return [r for r in runs(p) if run_text(r).strip()]

    def all_bold(self, p) -> bool:
        sid = self.style_of(p)
        rs = self.text_runs(p)
        return bool(rs) and all(self.run_bold(r, sid) for r in rs)

    def max_size(self, p) -> int:
        sid = self.style_of(p)
        rs = self.text_runs(p)
        return max((self.run_size(r, sid) for r in rs), default=0)

    def all_mono(self, p) -> bool:
        sid = self.style_of(p)
        rs = self.text_runs(p)
        return bool(rs) and all(is_mono(self.run_font(r, sid)) for r in rs)

    def _body_size(self) -> int:
        sizes = Counter()
        for p in self.flow:
            if local(p) != "p":
                continue
            sid = self.style_of(p)
            if self.sheet.heading_level(sid) or self.sheet.name(sid) in ("title", "subtitle"):
                continue
            for r in self.text_runs(p):
                sizes[self.run_size(r, sid)] += len(run_text(r))
        return sizes.most_common(1)[0][0] if sizes else 22

    def num_pr(self, p) -> tuple[str | None, int]:
        sid = self.style_of(p)
        num_id, ilvl = self.sheet.num_pr(sid)
        ppr = p.find(w("pPr"))
        numpr = ppr.find(w("numPr")) if ppr is not None else None
        if numpr is not None:
            if numpr.find(w("numId")) is not None:
                num_id = wattr(numpr.find(w("numId")), "val")
            if numpr.find(w("ilvl")) is not None:
                ilvl = _int(wattr(numpr.find(w("ilvl")), "val"), 0)
        return num_id, ilvl

    def larger(self, p, by: int = 2) -> bool:
        return self.max_size(p) >= self.body_size + by

    # ======================================================== Verzeichnis

    def _find_toc(self) -> None:
        for i, el in enumerate(self.flow):
            if local(el) != "p" or el in self.toc_paras:
                continue
            if not any(is_toc_instruction(s) for s in field_instructions(el)):
                continue
            self.toc_present = True
            depth = 0
            for j in range(i, len(self.flow)):
                item = self.flow[j]
                if local(item) != "p":
                    break
                self.toc_paras.add(item)
                depth += field_depth_change(item)
                if depth <= 0:
                    break
            for k in range(i - 1, max(i - 4, -1), -1):       # Überschrift davor?
                prev = self.flow[k]
                if local(prev) != "p":
                    break
                text = paragraph_text(prev).strip()
                if not text:
                    continue
                if TOC_HEADING_TEXT.match(text) or \
                        self.sheet.name(self.style_of(prev)) == "toc heading":
                    self.toc_heading = prev
                break
        for el in self.flow:                          # Einträge ohne Feld (alte Verzeichnisse)
            if local(el) == "p" and self.sheet.name(self.style_of(el)).startswith("toc ") \
                    and self.sheet.name(self.style_of(el)) != "toc heading":
                self.toc_paras.add(el)

    # ============================================================ Absätze

    def _classify_flow(self) -> None:
        for el in self.flow:
            if local(el) == "p":
                self.paras[el] = self._classify(el)
        for tbl in self.body.iter(w("tbl")):
            for p in tbl.iter(w("p")):
                self.paras.setdefault(p, self._classify(p, in_table=True))

    def _classify(self, p, in_table: bool = False) -> ParaPlan:
        sid = self.style_of(p)
        name = self.sheet.name(sid)
        text = paragraph_text(p)
        stripped = text.strip()

        if p in self.toc_paras:
            m = re.match(r"toc (\d)", name)
            return ParaPlan("toc", int(m.group(1)) if m else 1)
        if p is self.toc_heading or name == "toc heading":
            return ParaPlan("toc_heading")

        num_id, ilvl = self.num_pr(p)
        fmt = self.numbering.fmt(num_id, ilvl) if num_id not in (None, "0") else None

        level = self.sheet.heading_level(sid)
        ppr = p.find(w("pPr"))
        outline = ppr.find(w("outlineLvl")) if ppr is not None else None
        if outline is not None and 0 <= _int(wattr(outline, "val"), 9) < 9:
            level = _int(wattr(outline, "val"), 9) + 1

        if in_table:
            if fmt and fmt != "none" and not level:
                return self._list_plan(name, fmt, ilvl, num_id)
            return ParaPlan("normal")

        if level:
            typed = typed_number(text)
            return ParaPlan("heading", level, strip=typed[1] if typed else 0)
        if name in ("title", "subtitle", "caption"):
            return ParaPlan(name)
        if name in ("quote", "intense quote"):
            return ParaPlan("quote")
        if NOTE_STYLE.search(name) and "footnote" not in name and "endnote" not in name:
            return ParaPlan("note")
        if fmt and fmt != "none":
            return self._list_plan(name, fmt, ilvl, num_id)
        if name in CODE_STYLE_NAMES or ("code" in name and self.sheet.kind(sid) == "paragraph") \
                or (stripped and self.all_mono(p)):
            return ParaPlan("code")
        if NOTE_TEXT.match(stripped):
            return ParaPlan("note")
        return ParaPlan("normal")

    def _list_plan(self, name: str, fmt: str, ilvl: int, num_id) -> ParaPlan:
        role = "bullet" if fmt == "bullet" else "number"
        m = re.match(r"list (?:bullet|number)(?: (\d))?$", name)
        level = int(m.group(1) or 1) if m else ilvl + 1
        return ParaPlan(role, level, group=("num", num_id) if role == "number" else None)

    # ===================================================== Getippte Überschriften

    def heading_candidate(self, p) -> tuple[int, int] | None:
        """(Ebene, abzuschneidende Zeichen) für eine von Hand getippte Überschrift."""
        plan = self.paras.get(p)
        if plan is None or plan.role != "normal" or has_drawing(p):
            return None
        text = paragraph_text(p)
        stripped = text.strip()
        if not stripped or "\n" in stripped:
            return None
        emphasised = self.all_bold(p) or self.larger(p)
        typed = typed_number(text)
        if typed:
            depth, cut = typed
            rest = text[cut:].strip()
            if not rest or len(rest) > 100 or rest[-1] in ".:;,!" or len(rest.split()) > 14:
                return None
            if emphasised or depth >= 2:
                return depth, cut
            return None
        if len(stripped) > 80 or len(stripped.split()) > 12 or stripped[-1] in ".:;,!":
            return None
        if TYPED_BULLET.match(text) or TYPED_ITEM.match(text):
            return None
        if emphasised:
            return 0, 0                       # Ebene wird später bestimmt
        return None

    def _typed_headings(self) -> None:
        removed = set(map(id, self.front.remove))
        found = []
        for i, el in enumerate(self.flow):
            if local(el) != "p" or id(el) in removed:
                continue
            cand = self.heading_candidate(el)
            if cand is None:
                continue
            nxt = next((x for x in self.flow[i + 1:] if local(x) == "tbl" or
                        paragraph_text(x).strip()), None)
            if nxt is None:                   # letzte Zeile: keine Überschrift ohne Inhalt
                continue
            found.append((el, cand))

        # Ebene für Überschriften ohne Nummer: aus der Größe, passend zu den übrigen.
        known: dict[tuple, Counter] = {}
        for p, plan in self.paras.items():
            if plan.role == "heading" and not plan.detected and local(p) == "p":
                key = (self.max_size(p), self.all_bold(p))
                known.setdefault(key, Counter())[plan.level] += 1
        for p, (depth, _) in found:
            if depth:
                key = (self.max_size(p), self.all_bold(p))
                known.setdefault(key, Counter())[depth] += 1
        has_other = any(plan.role == "heading" for plan in self.paras.values()) or \
            any(depth for _, (depth, _) in found)
        unnumbered_sizes = sorted({self.max_size(p) for p, (d, _) in found if not d},
                                  reverse=True)
        deepest = max([pl.level for pl in self.paras.values() if pl.role == "heading"] +
                      [d for _, (d, _) in found] + [0])

        for p, (depth, cut) in found:
            if not depth:
                key = (self.max_size(p), self.all_bold(p))
                if key in known:
                    depth = known[key].most_common(1)[0][0]
                elif not has_other:
                    depth = min(unnumbered_sizes.index(self.max_size(p)) + 1, 3)
                elif self.larger(p, 6):
                    depth = 1
                elif self.larger(p, 2):
                    depth = 2
                else:
                    depth = min(max(deepest, 1) + 1, 3)
            self.paras[p] = ParaPlan("heading", depth, strip=cut, detected=True)

    # ============================================================ Listen

    def _typed_lists(self) -> None:
        removed = set(map(id, self.front.remove))
        group, expected, members, gap = None, 1, [], 0
        groups: list[list] = []

        def close():
            nonlocal group, members
            if len(members) >= 2:
                groups.append(members)
            group, members = None, []

        for el in self.flow:
            if local(el) != "p" or id(el) in removed:
                close()
                continue
            plan = self.paras[el]
            text = paragraph_text(el)
            if plan.role == "normal":
                m = TYPED_BULLET.match(text)
                if m:
                    level = 2 if m.group(1) or _indent(el) >= 600 else 1
                    self.paras[el] = ParaPlan("bullet", level, strip=m.end(), detected=True)
                    gap = 0
                    continue
                m = TYPED_ITEM.match(text)
                if m:
                    n = int(m.group(1))
                    if n == 1:
                        close()
                        group, expected = object(), 2
                        members = [(el, m.end())]
                        gap = 0
                        continue
                    if group is not None and n == expected:
                        members.append((el, m.end()))
                        expected += 1
                        gap = 0
                        continue
            if plan.role == "heading":
                close()
                continue
            if group is not None:
                if plan.role in ("bullet", "number"):
                    continue                  # Unterpunkte zwischen den Schritten
                if paragraph_text(el).strip():
                    gap += 1
                    if gap > 3:
                        close()
        close()
        for members in groups:
            key = ("typed", id(members[0][0]))
            for p, cut in members:
                self.paras[p] = ParaPlan("number", 1, strip=cut, group=key, detected=True)

    def _captions(self) -> None:
        for i, el in enumerate(self.flow):
            if local(el) != "p" or self.paras[el].role != "normal":
                continue
            text = paragraph_text(el).strip()
            if not CAPTION_TEXT.match(text) or len(text) > 200:
                continue
            def filled(x):
                return local(x) == "tbl" or not is_empty_paragraph(x)

            before = next((x for x in reversed(self.flow[:i]) if filled(x)), None)
            after = next((x for x in self.flow[i + 1:] if filled(x)), None)
            neighbours = [n for n in (before, after) if n is not None]
            if any(local(n) == "tbl" or (local(n) == "p" and has_drawing(n)) for n in neighbours):
                self.paras[el] = ParaPlan("caption")

    # ============================================================ Tabellen

    def _classify_tables(self) -> None:
        landscape = self._landscape_map()
        for tbl in self.body.iter(w("tbl")):
            rows = tbl.findall(w("tr"))
            grid = tbl.findall(f"{w('tblGrid')}/{w('gridCol')}")
            cols = len(grid) or max((sum(_int(wattr(tc.find(f"{w('tcPr')}/{w('gridSpan')}"),
                                                       "val"), 1)
                                         if tc.find(f"{w('tcPr')}/{w('gridSpan')}") is not None
                                         else 1 for tc in tr.findall(w("tc")))
                                     for tr in rows), default=0)
            top = tbl
            while top.getparent() is not None and top not in landscape:
                top = top.getparent()
            if not self.bordered(tbl):
                kind = "borderless"
            elif cols == 1 and len(rows) == 3:
                kind = "mfc"
            else:
                kind = "standard"
            self.tables[tbl] = TablePlan(kind, len(rows), cols, landscape.get(top, False))
            for r_idx, tr in enumerate(rows):
                for tc in tr.findall(w("tc")):
                    for p in tc.findall(w("p")):
                        plan = self.paras.setdefault(p, ParaPlan())
                        plan.table = kind
                        plan.mfc_row = r_idx if kind == "mfc" else -1

    def bordered(self, tbl) -> bool:
        tblpr = tbl.find(w("tblPr"))
        borders = tblpr.find(w("tblBorders")) if tblpr is not None else None
        style = tblpr.find(w("tblStyle")) if tblpr is not None else None
        sid = wattr(style, "val") if style is not None else self.sheet.default_id("table")
        visible = self.sheet.has_borders(sid)
        if borders is not None:
            for b in borders:
                if local(b) in ("top", "left", "bottom", "right", "insideH", "insideV",
                                "start", "end"):
                    if wattr(b, "val", "nil") not in ("nil", "none"):
                        return True
            visible = False                   # Tabelle schaltet die Linien der Vorlage ab
        if visible:
            return True
        for tcb in tbl.iter(w("tcBorders")):
            if any(wattr(b, "val", "nil") not in ("nil", "none") for b in tcb):
                return True
        return False

    def _landscape_map(self) -> dict:
        """Oberste Elemente -> liegt ihr Abschnitt quer?"""
        sects = []
        for el in self.flow:
            if local(el) == "p":
                sp = el.find(f"{w('pPr')}/{w('sectPr')}")
                if sp is not None:
                    sects.append((el, sp))
        final = self.body.find(w("sectPr"))
        index = {id(el): i for i, el in enumerate(self.flow)}
        bounds = [(index[id(p)], sp) for p, sp in sects]

        def is_landscape(sp):
            if sp is None:
                return False
            size = sp.find(w("pgSz"))
            return size is not None and (wattr(size, "orient") == "landscape"
                                         or twips(size, "w") > twips(size, "h"))

        out, k = {}, 0
        for i, el in enumerate(self.flow):
            while k < len(bounds) and bounds[k][0] < i:
                k += 1
            out[el] = is_landscape(bounds[k][1] if k < len(bounds) else final)
        return out

    # ============================================================ Läufe

    def _classify_runs(self) -> None:
        for p, plan in self.paras.items():
            sid = self.style_of(p)
            code_ok = plan.role not in ("code", "toc") and not (plan.table == "mfc"
                                                                and plan.mfc_row == 2)
            for r in runs(p):
                rp = RunPlan()
                font = self.run_font(r, sid)
                rp.mono = is_mono(font)
                rp.symbol = is_symbol_font(font) or r.find(w("sym")) is not None
                rsid = _rstyle(r)
                rname = self.sheet.name(rsid)
                parent = r.getparent()
                in_link = local(parent) == "hyperlink" and parent.get(f"{{{R}}}id") is not None
                if rname == "hyperlink" or (in_link and not rsid):
                    rp.char_role = "hyperlink"
                elif rname in ("strong", "emphasis"):
                    rp.char_role = rname
                elif rname in KEEP_BUILTINS:
                    rp.char_role = "keep"
                elif rname and "code" in rname:
                    rp.mono = True
                elif rsid and rname not in ("default paragraph font", ""):
                    rp.add_b = bool(self.sheet.bold_of(rsid))
                    rp.add_i = bool(self.sheet.italic_of(rsid))
                    rp.add_u = bool(self.sheet.underline_of(rsid))
                if rp.mono and not rp.symbol and code_ok and rp.char_role is None \
                        and run_text(r).strip():
                    rp.char_role = "code"
                self.runs[r] = rp

    # ========================================================= Vorspann

    def _front_matter(self) -> None:
        fm = self.front
        if self.cover_sdt is not None:
            self._from_cover_sdt(self.cover_sdt)
            fm.remove.append(self.cover_sdt)
            fm.cover_found = "Deckblatt (Word-Baustein)"

        end = 0
        for i, el in enumerate(self.flow[:60]):
            if local(el) == "p":
                plan = self.paras[el]
                if plan.role in ("heading", "toc") or el is self.toc_heading:
                    break
                cand = self.heading_candidate(el)
                if cand and cand[0]:
                    break
                if plan.role == "normal" and len(paragraph_text(el)) > 200:
                    break
            end = i + 1
        front = self.flow[:end]

        seen_content = False
        title_taken = False
        subtitle_next = False
        first_table = True
        for el in front:
            if local(el) == "tbl":
                if first_table and not seen_content and not self.bordered(el):
                    self._from_cover_table(el)
                    fm.remove.append(el)
                    fm.cover_found = fm.cover_found or "Deckblatt-Tabelle"
                    title_taken = True
                elif self._history_table(el):
                    fm.remove.append(el)
                else:
                    seen_content = True
                first_table = False
                subtitle_next = False
                continue
            if el is self.toc_heading:
                continue
            text = paragraph_text(el).strip()
            plan = self.paras[el]
            if not text and not has_drawing(el):
                fm.remove.append(el)          # Leerzeilen und Seitenumbrüche
                continue
            if plan.role == "title":
                self._set("titel", text)
                fm.remove.append(el)
                title_taken = subtitle_next = True
                continue
            if plan.role == "subtitle":
                self._set("untertitel", text)
                fm.remove.append(el)
                subtitle_next = False
                continue
            if self._info_line(text):
                fm.remove.append(el)
                continue
            emphasised = self.all_bold(el) or self.larger(el, 4)
            if not title_taken and not seen_content and emphasised and len(text) <= 120:
                self._set("titel", text)
                fm.remove.append(el)
                title_taken = subtitle_next = True
                fm.cover_found = fm.cover_found or "Titelzeile"
                continue
            if subtitle_next and emphasised and len(text) <= 120:
                self._set("untertitel", text)
                fm.remove.append(el)
                subtitle_next = False
                continue
            seen_content = True
            subtitle_next = False

        self._fill_from_properties()
        if "version" not in fm.values and fm.history:
            self._version_from_history()

    def _set(self, key: str, value: str) -> None:
        value = " ".join(value.split())
        if value and not PLACEHOLDER_VALUE.search(value) and key not in self.front.values:
            self.front.values[key] = value

    def _info_line(self, text: str) -> bool:
        """Zeile wie „Version 4.2“, „Stand: 29.11.2026“ oder beides."""
        if len(text) > 80:
            return False
        version = VERSION_TEXT.search(text)
        date = DATE_TEXT.search(text)
        if not version and not date:
            return False
        rest = text
        for m in (version, date):
            if m:
                rest = rest.replace(m.group(0), " ")
        rest = INFO_WORDS.sub(" ", rest)
        if len(rest.strip()) > 3:
            return False
        if version:
            self._set("version", version.group(1))
        if date:
            self._set("datum", date.group(1))
        return True

    def _from_cover_table(self, tbl) -> None:
        rows = tbl.findall(w("tr"))
        matched = False
        for f in self.tpl.cover_fields:
            if f.path[0] != 0:
                continue
            _, r, c, pi = f.path
            if r >= len(rows):
                continue
            cells = rows[r].findall(w("tc"))
            if c >= len(cells):
                continue
            paras = [p for p in cells[c].iter(w("p")) if paragraph_text(p).strip()]
            if pi >= len(paras):
                continue
            m = f.regex.match(paragraph_text(paras[pi]).strip())
            if m:
                matched = True
                for i, key in enumerate(f.keys):
                    self._set(key_of(key), m.group(f"g{i}"))
        if matched:
            return
        # Fremdes Deckblatt: größte Schrift ist der Titel, dazu Version und Datum.
        paras = [p for p in tbl.iter(w("p")) if paragraph_text(p).strip()]
        rest = []
        for p in paras:
            if not self._info_line(paragraph_text(p).strip()):
                rest.append(p)
        if rest:
            title = max(rest, key=self.max_size)
            self._set("titel", paragraph_text(title))

    def _from_cover_sdt(self, sdt) -> None:
        for inner in sdt.iter(w("sdt")):
            if inner is sdt:
                continue
            pr = inner.find(w("sdtPr"))
            if pr is None or pr.find(w("showingPlcHdr")) is not None:
                continue
            label = pr.find(w("alias"))
            if label is None:
                label = pr.find(w("tag"))
            if label is None:
                continue
            content = inner.find(w("sdtContent"))
            text = " ".join("".join(t.text or "" for t in content.iter(w("t"))).split()) \
                if content is not None else ""
            self._set(key_of(wattr(label, "val", "")), text)

    def _history_table(self, tbl) -> bool:
        rows = tbl.findall(w("tr"))
        texts = [[" ".join(paragraph_text(p) for p in tc.iter(w("p"))).strip()
                  for tc in tr.findall(w("tc"))] for tr in rows]
        header = None
        for i, cells in enumerate(texts[:3]):
            keys = [key_of(c) for c in cells]
            if "version" in keys and "datum" in keys:
                header = i
                break
        if header is None:
            return False
        if header > 0 and not HISTORY_TITLE.search(" ".join(texts[0])):
            return False
        self.front.history_headers = texts[header]
        self.front.history = [cells for cells in texts[header + 1:] if any(cells)]
        return True

    def _version_from_history(self) -> None:
        keys = [key_of(h) for h in self.front.history_headers]
        vi = keys.index("version")
        di = keys.index("datum") if "datum" in keys else None

        def when(row):
            if di is None or di >= len(row):
                return datetime.min
            for fmt in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d"):
                try:
                    return datetime.strptime(row[di].strip(), fmt)
                except ValueError:
                    pass
            return datetime.min

        rows = [r for r in self.front.history if vi < len(r) and r[vi].strip()]
        if not rows:
            return
        latest = max(rows, key=lambda r: (when(r), rows.index(r)))
        version = re.sub(r"^(?i:v(?:ersion)?\s*)", "", latest[vi].strip()) or latest[vi]
        self._set("version", version)
        if di is not None and di < len(latest):
            self._set("datum", latest[di])

    def _fill_from_properties(self) -> None:
        props = self.doc.core_properties
        pairs = {
            "titel": props.title, "untertitel": props.subject, "projekt": props.category,
            "version": props.version, "autor": props.author, "status": props.content_status,
            "stichwörter": props.keywords, "kommentare": props.comments,
        }
        for key, value in pairs.items():
            if value:
                self._set(key, str(value))


# ----------------------------------------------------------------- Helfer

def typed_number(text: str) -> tuple[int, int] | None:
    """Getippte Abschnittsnummer am Anfang: (Tiefe, Länge samt Leerraum)."""
    m = TYPED_NUMBER.match(text)
    if not m:
        return None
    parts = m.group(1).split(".")
    if len(parts) == 1 and not m.group(2) and len(parts[0]) > 2:
        return None                               # „2024 Rückblick“ ist keine Nummer
    if m.group(2) == ")":
        return None                               # „1)“ ist eine Liste
    return len(parts), m.end()


def _rstyle(r) -> str | None:
    rpr = r.find(w("rPr"))
    st = rpr.find(w("rStyle")) if rpr is not None else None
    return wattr(st, "val") if st is not None else None


def _indent(p) -> int:
    ind = p.find(f"{w('pPr')}/{w('ind')}")
    if ind is None:
        return 0
    return max(twips(ind, "left"), twips(ind, "start"))


def _int(value, default: int) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _numbering_root(doc):
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    try:
        return doc.part.part_related_by(RT.NUMBERING).element
    except KeyError:
        return None


__all__ = ["Analysis", "ParaPlan", "RunPlan", "TablePlan", "FrontMatter", "STRUCTURAL_ROLES",
           "typed_number", "has_page_break", "is_empty_paragraph"]
