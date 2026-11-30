# StyleDoc

Überträgt den Stil einer Word-Vorlage hart auf ein beliebiges Word-Dokument:
Schriften, Formatvorlagen, Listen, Tabellen, Seitenformat, Kopf- und
Fußzeile, Deckblatt und Inhaltsverzeichnis. Der Text des Dokuments bleibt,
wie er ist. Das Ergebnis wird als neue Datei neben dem Original gespeichert,
das Original wird nie überschrieben.

```
pip install -r requirements.txt
python StyleDoc.py                 # Fenster öffnen
python StyleDoc.py bericht.docx    # Fenster öffnen und die Datei gleich bearbeiten
```

Im Fenster: Datei über **Öffnen** wählen oder aufs Fenster ziehen. Eine Datei
je Durchlauf. Aus `bericht.docx` wird `bericht_formatiert.docx`. Gibt es die
Datei schon, heißt die neue `bericht_formatiert (2).docx`.

## Die Vorlage

`Vorlage.docx` ist eine gewöhnliche Word-Datei und darf in Word frei geändert
werden. StyleDoc liest sie bei jedem Durchlauf neu. Was es daraus nimmt:

| Teil der Vorlage | wird übertragen als |
| --- | --- |
| Formatvorlagen (Standard, Überschrift 1–3, Liste, Zitat …) | ersetzen alle Formatvorlagen des Dokuments |
| Listen (Aufzählung, Nummerierung, Überschriften-Nummerierung) | Listen des Dokuments |
| Design, Seitenformat, Ränder, Kopf- und Fußzeile | für alle Abschnitte; Querformat-Abschnitte bleiben quer |
| **Seite 1** bis zum ersten manuellen Seitenumbruch | Deckblatt, vor das Dokument gesetzt |
| **Seite 2** bis zum nächsten Seitenumbruch (mit Verzeichnisfeld) | Inhaltsverzeichnis, falls das Dokument keins hat |
| erste Tabelle mit **1 Spalte × 3 Zeilen** | Stil aller MFC-Telegramm-Tabellen |
| erste andere Tabelle mit Rahmen | Stil aller übrigen Tabellen mit Rahmen |

Der Beispieltext ab Seite 3 wird nicht übernommen. Er zeigt jedes Element
einmal und erklärt es.

### Ändern

- **Aussehen eines Elements:** Formatvorlage rechts anklicken → *Ändern …*.
  Bitte nicht nur markierten Text umformatieren: übertragen werden die
  Formatvorlagen, nicht der Beispieltext.
- **Tabellen:** In die Mustertabelle klicken → *Tabellenentwurf* → Tabellenformatvorlage
  ändern. Direkte Formatierung der Mustertabellen (Zellfarbe, Schrift einer
  Zeile) wird zusätzlich übertragen: Kopfzeile, ungerade und gerade Zeilen
  getrennt, bei der MFC-Tabelle jede der drei Zeilen.
- **Namen nicht ändern** bei `Codeblock`, `Code im Text` und `Hinweis`. An
  ihnen erkennt StyleDoc diese Rollen. Die eingebauten Vorlagen (Überschrift,
  Titel, Zitat …) findet es unabhängig von der Sprache.

### Platzhalter auf dem Deckblatt

`{Titel}`, `{Untertitel}`, `{Projekt}`, `{Version}`, `{Datum}` und beliebige
weitere in geschweiften Klammern. StyleDoc füllt sie so:

1. aus einem vorhandenen Deckblatt im Dokument, also einer randlosen Tabelle
   am Anfang wie in der Vorlage oder einem Word-Deckblattbaustein,
2. aus Absätzen mit den Formatvorlagen Titel/Untertitel oder einer fett bzw.
   groß gesetzten ersten Zeile,
3. aus Zeilen wie „Version 4.2“ oder „Stand: 29.11.2026“ am Anfang,
4. aus den Dateieigenschaften (Titel, Betreff → Untertitel, Kategorie → Projekt,
   Autor, Status …).

Fehlt ein Wert, steht dort `[Name]`. Die übernommenen Zeilen werden aus dem
Dokument entfernt, damit nichts doppelt steht.

Eine Tabellenzeile, deren Zellen nur aus Platzhaltern bestehen (im
Versionsverlauf `{Version} | {Datum} | {Änderung}`), wird für jeden Eintrag
eines Versionsverlaufs im Dokument wiederholt. Spalten werden über ihre
Überschrift zugeordnet.

Ein Dokument lässt sich mehrfach durchlaufen: Das Deckblatt eines früheren
Durchlaufs wird erkannt, ausgelesen und ersetzt.

## Was mit dem Dokument passiert

- **Direkte Formatierung** (Schriftart, Größe, Farbe, Abstände, Einzüge,
  Hervorhebung) wird entfernt. Fett, kursiv, unterstrichen, hoch- und
  tiefgestellt sowie Hyperlinks bleiben. In Tabellenzellen bleibt die
  Ausrichtung. Abschaltbar unter *Optionen*.
- **Überschriften:** Absätze mit Überschrift-Formatvorlage behalten ihre Ebene.
  Von Hand getippte Überschriften werden erkannt: „3.2 Text“ als Ebene 2, fett
  oder größer gesetzte kurze Zeilen ohne Satzzeichen am Ende. Getippte Nummern
  werden entfernt, die Nummerierung kommt aus der Formatvorlage.
- **Listen:** Word-Listen werden zu Aufzählung oder Nummerierung der Vorlage
  (zwei Ebenen). Jede nummerierte Liste beginnt bei 1. Getippte Zeichen
  („•“, „-“, „–“) und getippte Schritte („1.“, „2.“, …, mindestens zwei
  hintereinander) werden zu echten Listen.
- **Code:** Absätze ganz in fester Laufweite (Consolas, Courier …) werden
  Codeblock, einzelne Wörter darin „Code im Text“.
- **Hinweis:** Absätze, die mit „Hinweis:“, „Achtung:“, „Wichtig:“ oder „Tipp:“
  beginnen.
- **Beschriftung:** „Abbildung 3 …“, „Tabelle 2 …“ direkt an einer Tabelle
  oder einem Bild.
- **Tabellen:** 1 Spalte × 3 Zeilen → MFC-Stil, Breite aus der Vorlage. Andere
  Tabellen mit Rahmen → Standard-Stil, Zellfarben werden entfernt, die
  Kopfzeile wiederholt sich auf jeder Seite, zu breite Tabellen werden auf die
  Textbreite verkleinert. Tabellen ohne Rahmen bleiben unverändert, nur der
  Text darin bekommt die Schrift der Vorlage.
- **Inhaltsverzeichnis:** Ein vorhandenes bleibt an seinem Platz und bekommt
  den Stil. Fehlt es, wird die Verzeichnisseite der Vorlage hinter dem
  Deckblatt eingefügt. Danach öffnet StyleDoc das Ergebnis unsichtbar in Word
  und aktualisiert Verzeichnis, Seitenzahlen und Felder. Ohne Word geschieht
  das beim ersten Öffnen.

Die Erkennung von Hand getippter Elemente ist vorsichtig eingestellt; sie
steht in `styledoc/analyze.py` und lässt sich dort an echten Dokumenten
nachschärfen.

## Optionen

Der Knopf **Optionen** öffnet die Einstellungen. Sie stehen in der Registry
unter `HKEY_CURRENT_USER\Software\StyleDoc\StyleDoc`. Beim ersten Start werden
dort die Standardwerte eingetragen, als Vorlage `Vorlage.docx` (die Datei
neben dem Programm).

## Grenzen

- Nur `.docx`. Alte `.doc`-Dateien vorher in Word als `.docx` speichern.
- Text in Textfeldern und Formen bekommt gültige Formatvorlagen, wird aber
  nicht weiter untersucht.
- Bild-Aufzählungszeichen aus der Vorlage werden nicht übernommen.

## Aufbau

```
StyleDoc.py              Start
Vorlage.docx             die Designvorlage
styledoc/
    template.py          Vorlage einlesen: Deckblatt, Verzeichnis, Mustertabellen
    analyze.py           Dokument untersuchen: Rolle jedes Absatzes, Laufs, jeder Tabelle
    engine.py            Übertragung; transfer(vorlage, quelle, ziel, Options())
    styles.py            Formatvorlagen über Namen finden, Vererbung auflösen
    ooxml.py             XML-Hilfen (Reihenfolge der Elemente, Text über Läufe)
    word_update.py       Word im Hintergrund: Verzeichnis und Felder aktualisieren
    settings.py          Einstellungen in der Registry
    gui.py               Hauptfenster
    options_dialog.py    Optionen
    selftest.py          Selbsttest der gebauten Exe
    resources/           Icon
AUTOBUILD.py             Programmordner bauen, prüfen, Startmenü-Verknüpfung
tests/test_engine.py     python -m pytest
```

Ohne Fenster, etwa in einem Skript:

```python
from styledoc import Options, transfer

report = transfer("Vorlage.docx", "bericht.docx", "bericht_formatiert.docx", Options())
print("\n".join(report.lines()))
```

## Programm bauen

```
python AUTOBUILD.py
```

Baut mit PyInstaller den Programmordner `output/StyleDoc_<version>/`. Die
Version kommt aus dem letzten Git-Tag der Form `v1.2.3`. Die `Vorlage.docx`
liegt dort neben der Exe und bleibt in Word änderbar. Danach startet der Build
die Exe im Selbsttest (`StyleDoc.exe --selftest bericht.txt`): Vorlage,
Übertragung, Word-Anbindung, Icon und Hauptfenster. Ist er bestanden, zeigt die
Startmenü-Verknüpfung „StyleDoc“ auf den neuen Build. Eine daran angeheftete
Startkachel startet so immer die neueste Version; anheften muss man sie einmal
von Hand, weil Windows das Programmen verbietet.

In den Optionen steht als Vorlage standardmäßig nur `Vorlage.docx`. Ein Name
ohne Ordner gilt ab dem Programmordner, jeder Build benutzt also seine eigene
Vorlage. Wer eine Vorlage an fester Stelle für alle Builds will, wählt sie dort
mit vollem Pfad.
