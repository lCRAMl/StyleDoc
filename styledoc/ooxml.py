"""Hilfen für WordprocessingML auf lxml-Ebene.

Word ist streng mit der Reihenfolge der Kindelemente (``w:pPr``, ``w:rPr``,
``w:tblPr`` …): ein Element an der falschen Stelle, und Word meldet die Datei
als beschädigt. Alles, was hier Elemente einfügt, hält deshalb die Reihenfolge
aus dem Schema ein.
"""

from __future__ import annotations

import copy
import io
import random
import re
from typing import Iterable, Iterator

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
XML = "http://www.w3.org/XML/1998/namespace"
NS = {"w": W, "r": R}

RT_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
RT_HYPERLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"


def w(tag: str) -> str:
    """``"pPr"`` -> ``"{…/main}pPr"``."""
    return f"{{{W}}}{tag}"


def local(el) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def wattr(el, name: str, default=None):
    return el.get(w(name), default)


def make(tag: str, **attrs) -> etree._Element:
    """Neues ``w:``-Element; Attribute ohne Präfix landen im w-Namensraum."""
    el = etree.Element(w(tag), nsmap={"w": W})
    for key, value in attrs.items():
        el.set(w(key), str(value))
    return el


def is_on(el) -> bool:
    """Wert eines Schalters wie ``<w:b/>`` oder ``<w:b w:val="0"/>``."""
    if el is None:
        return False
    return wattr(el, "val", "true").lower() not in ("0", "false", "off", "none")


# --------------------------------------------------------- Reihenfolge

PPR_ORDER = (
    "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr "
    "suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap "
    "overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid "
    "spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection "
    "textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange"
).split()

RPR_ORDER = (
    "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss "
    "imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs "
    "highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout "
    "specVanish oMath"
).split()

TBLPR_ORDER = (
    "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW "
    "jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption "
    "tblDescription tblPrChange"
).split()

TCPR_ORDER = (
    "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection "
    "tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange"
).split()

SECTPR_ORDER = (
    "headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc "
    "pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection "
    "bidi rtlGutter docGrid printerSettings sectPrChange"
).split()

SETTINGS_ORDER = (
    "writeProtection view zoom removePersonalInformation removeDateAndTime "
    "doNotDisplayPageBoundaries displayBackgroundShape printPostScriptOverText "
    "printFractionalCharacterWidth printFormsData embedTrueTypeFonts embedSystemFonts "
    "saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges "
    "bordersDoNotSurroundHeader bordersDoNotSurroundFooter gutterAtTop "
    "hideSpellingErrors hideGrammaticalErrors activeWritingStyle proofState formsDesign "
    "attachedTemplate linkStyles stylePaneFormatFilter stylePaneSortMethod documentType "
    "mailMerge revisionView trackRevisions doNotTrackMoves doNotTrackFormatting "
    "documentProtection autoFormatOverride styleLockTheme styleLockQFSet defaultTabStop "
    "autoHyphenation consecutiveHyphenLimit hyphenationZone doNotHyphenateCaps "
    "showEnvelope summaryLength clickAndTypeStyle defaultTableStyle evenAndOddHeaders "
    "bookFoldRevPrinting bookFoldPrinting bookFoldPrintingSheets "
    "drawingGridHorizontalSpacing drawingGridVerticalSpacing "
    "displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery "
    "doNotUseMarginsForDrawingGridOrigin drawingGridHorizontalOrigin "
    "drawingGridVerticalOrigin doNotShadeFormData noPunctuationKerning "
    "characterSpacingControl printTwoOnOne strictFirstAndLastChars noLineBreaksAfter "
    "noLineBreaksBefore savePreviewPicture doNotValidateAgainstSchema saveInvalidXml "
    "ignoreMixedContent alwaysShowPlaceholderText doNotDemarcateInvalidXml "
    "saveXmlDataOnly useXSLTWhenSaving saveThroughXslt showXMLTags "
    "alwaysMergeEmptyNamespace updateFields hdrShapeDefaults footnotePr endnotePr "
    "compat docVars rsids mathPr attachedSchema themeFontLang clrSchemeMapping "
    "doNotIncludeSubdocsInStats doNotAutoCompressPictures forceUpgrade captions "
    "readModeInkLockDown smartTagType schemaLibrary shapeDefaults doNotEmbedSmartTags "
    "decimalSymbol listSeparator"
).split()


def insert_ordered(parent, child, order: list[str]):
    """Hängt `child` an der Stelle ein, die `order` vorschreibt."""
    name = local(child)
    rank = order.index(name) if name in order else len(order)
    for i, existing in enumerate(parent):
        other = local(existing)
        if other in order and order.index(other) > rank:
            parent.insert(i, child)
            return child
    parent.append(child)
    return child


def get_or_add(parent, tag: str, order: list[str]):
    el = parent.find(w(tag))
    if el is None:
        el = insert_ordered(parent, make(tag), order)
    return el


def set_child(parent, child, order: list[str]):
    """Ersetzt ein vorhandenes Element gleichen Namens oder fügt `child` ein."""
    old = parent.find(child.tag)
    if old is not None:
        parent.replace(old, child)
        return child
    return insert_ordered(parent, child, order)


def remove_tags(parent, tags: Iterable[str]) -> int:
    count = 0
    wanted = set(tags)
    for child in list(parent):
        if local(child) in wanted:
            parent.remove(child)
            count += 1
    return count


def ppr(p, create: bool = True):
    el = p.find(w("pPr"))
    if el is None and create:
        el = make("pPr")
        p.insert(0, el)
    return el


def rpr(r, create: bool = True):
    el = r.find(w("rPr"))
    if el is None and create:
        el = make("rPr")
        r.insert(0, el)
    return el


def set_val(parent, tag: str, value, order: list[str]):
    el = get_or_add(parent, tag, order)
    el.set(w("val"), str(value))
    return el


# --------------------------------------------------------- Text

_RUN_XPATH = etree.XPath(
    "./w:r | ./w:hyperlink/w:r | ./w:ins/w:r | ./w:smartTag/w:r | ./w:customXml/w:r"
    " | ./w:sdt/w:sdtContent/w:r | ./w:fldSimple/w:r | ./w:hyperlink/w:ins/w:r",
    namespaces=NS)


def runs(p) -> list:
    """Die Textläufe eines Absatzes in Lesereihenfolge (ohne Textfelder)."""
    return _RUN_XPATH(p)


def _run_items(r) -> Iterator[tuple]:
    for c in r:
        name = local(c)
        if name == "t":
            yield c, c.text or ""
        elif name == "tab":
            yield c, "\t"
        elif name in ("br", "cr"):
            yield c, "\n"
        elif name == "noBreakHyphen":
            yield c, "-"
        elif name == "sym":
            try:
                yield c, chr(int(wattr(c, "char", "20"), 16))
            except ValueError:
                yield c, " "


def run_text(r) -> str:
    return "".join(text for _, text in _run_items(r))


def paragraph_text(p) -> str:
    return "".join(run_text(r) for r in runs(p))


def strip_leading(p, count: int) -> None:
    """Entfernt die ersten `count` Zeichen (Text, Tabs, Umbrüche) eines Absatzes."""
    for r in runs(p):
        if count <= 0:
            break
        for c, text in list(_run_items(r)):
            if count <= 0:
                break
            if local(c) == "t" and len(text) > count:
                c.text = text[count:]
                c.set(f"{{{XML}}}space", "preserve")
                count = 0
            else:
                r.remove(c)
                count -= len(text) if text else 0
        if not any(local(c) != "rPr" for c in r):
            r.getparent().remove(r)


def set_paragraph_text(p, text: str) -> None:
    """Ersetzt den Text eines Absatzes; Format des ersten Laufs bleibt."""
    all_runs = runs(p)
    keep_rpr = None
    if all_runs:
        first = all_runs[0].find(w("rPr"))
        keep_rpr = copy.deepcopy(first) if first is not None else None
    for r in all_runs:
        r.getparent().remove(r)
    r = make("r")
    if keep_rpr is not None:
        r.append(keep_rpr)
    t = etree.SubElement(r, w("t"))
    t.text = text
    t.set(f"{{{XML}}}space", "preserve")
    p.append(r)


PLACEHOLDER = re.compile(r"\{([^{}\s][^{}]{0,40}?)\}")


def replace_placeholders(p, resolve) -> int:
    """Ersetzt ``{Name}`` durch ``resolve(Name)``, auch über Lauf-Grenzen hinweg."""
    texts = [t for r in runs(p) for t in r.iter(w("t"))]
    full = "".join(t.text or "" for t in texts)
    found = list(PLACEHOLDER.finditer(full))
    if not found:
        return 0
    where = []                       # Zeichenposition -> (Element-Index, Versatz)
    for i, t in enumerate(texts):
        where.extend((i, k) for k in range(len(t.text or "")))
    for m in reversed(found):
        value = resolve(m.group(1))
        i0, o0 = where[m.start()]
        i1, o1 = where[m.end() - 1]
        t0, t1 = texts[i0], texts[i1]
        if i0 == i1:
            t0.text = t0.text[:o0] + value + t0.text[o1 + 1:]
        else:
            t0.text = t0.text[:o0] + value
            for t in texts[i0 + 1:i1]:
                t.text = ""
            t1.text = t1.text[o1 + 1:]
        t0.set(f"{{{XML}}}space", "preserve")
        t1.set(f"{{{XML}}}space", "preserve")
    return len(found)


_DRAWING_XPATH = etree.XPath(".//w:drawing | .//w:pict | .//w:object", namespaces=NS)


def has_drawing(p) -> bool:
    return bool(_DRAWING_XPATH(p))


def has_page_break(p) -> bool:
    return any(wattr(br, "type") == "page" for br in p.iter(w("br")))


def is_empty_paragraph(p) -> bool:
    return (not paragraph_text(p).strip() and not has_drawing(p)
            and not list(p.iter(w("fldChar"))) and not list(p.iter(w("fldSimple"))))


# --------------------------------------------------------- Felder

def field_instructions(p) -> list[str]:
    """Feldbefehle, die in diesem Absatz beginnen (einfach und komplex)."""
    out = [wattr(f, "instr", "") for f in p.iter(w("fldSimple"))]
    current = None
    for el in p.iter(w("fldChar"), w("instrText")):
        if local(el) == "fldChar":
            kind = wattr(el, "fldCharType")
            if kind == "begin":
                current = []
            elif kind in ("separate", "end") and current is not None:
                out.append("".join(current))
                current = None
        elif current is not None:
            current.append(el.text or "")
    if current is not None:              # Befehl läuft in den nächsten Absatz
        out.append("".join(current))
    return [s.strip() for s in out]


def field_depth_change(p) -> int:
    """Wie viele komplexe Felder in diesem Absatz geöffnet (+) bzw. geschlossen (-) werden."""
    depth = 0
    for f in p.iter(w("fldChar")):
        kind = wattr(f, "fldCharType")
        if kind == "begin":
            depth += 1
        elif kind == "end":
            depth -= 1
    return depth


def is_toc_instruction(instr: str) -> bool:
    return instr.upper().startswith("TOC")


# --------------------------------------------------------- Kopieren

def strip_ids(el) -> None:
    """Entfernt Kennungen, die im Zieldokument doppelt wären."""
    for node in el.iter():
        if not isinstance(node.tag, str):
            continue
        for attr in (f"{{{W14}}}paraId", f"{{{W14}}}textId"):
            if attr in node.attrib:
                del node.attrib[attr]
    for tag in ("bookmarkStart", "bookmarkEnd"):
        for b in list(el.iter(w(tag))):
            b.getparent().remove(b)


def copy_with_rels(el, src_part, dst_part, warnings: list[str] | None = None):
    """Tiefe Kopie von `el`; Bild- und Link-Beziehungen werden mit übertragen."""
    clone = copy.deepcopy(el)
    mapping: dict[str, str] = {}
    for node in clone.iter():
        if not isinstance(node.tag, str):
            continue
        for attr, value in list(node.attrib.items()):
            if not attr.startswith(f"{{{R}}}"):
                continue
            if value not in mapping:
                mapping[value] = _copy_rel(value, src_part, dst_part, warnings)
            if mapping[value]:
                node.set(attr, mapping[value])
            else:
                del node.attrib[attr]
    return clone


def _copy_rel(rid: str, src_part, dst_part, warnings) -> str | None:
    rel = src_part.rels.get(rid)
    if rel is None:
        return None
    if rel.is_external:
        return dst_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
    if rel.reltype == RT_IMAGE:
        image = dst_part.package.get_or_add_image_part(io.BytesIO(rel.target_part.blob))
        return dst_part.relate_to(image, RT_IMAGE)
    if warnings is not None:
        warnings.append(f"Teil der Vorlage nicht übernommen: {rel.reltype.rsplit('/', 1)[-1]}")
    return None


def new_nsid() -> str:
    return f"{random.getrandbits(32):08X}"


def twips(el, attr: str, default: int = 0) -> int:
    try:
        return int(float(wattr(el, attr, default)))
    except (TypeError, ValueError):
        return default
