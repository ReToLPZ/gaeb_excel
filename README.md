# gaeb2excel

Konvertiert GAEB-Dateien nach Excel (.xlsx) – per Kommandozeile, als Einzel-
datei oder im Batch über einen ganzen Ordner.

## Unterstützte Formate

| Eingabe | Typ | Güte |
|---|---|---|
| GAEB XML (X31, X32, X33, X34, X51, X52, X81–X96, auch als `.xml`) | Strukturparser | vollständig (Positionen, Gruppen, Mengen, Preise, Texte) |
| GAEB 2000 (`.D81`, `.D82`, `.D83`, `.D86`, `.DA51`, `.P81`–`.P86`, …) | ASCII-Datenaustausch | Best-effort (Hauptpositionen, Mengen, Einheiten, Preise, Langtexte) |
| GAEB-Klartext (`#begin[...]/[end]`, z. B. `.P83`) | Klartext-Parser | vollständig (LVBereich-Gruppen, OZ, Mengen, ME, Kurz-/Langtexte) |

Die Format-Erkennung erfolgt automatisch am Dateiinhalt – die Endung spielt
kaum eine Rolle. Alle Phasen-Kennungen (D/A/P/X + Zahl) werden akzeptiert.

Zusätzlich werden erkannt und automatisch entpackt/entschlüsselt:

- **UTF-16-kodierte Dateien** (häufig bei Exporten aus Windows-AVA-Software)
- **ZIP-Container** (GAEB-Datei im ZIP-Archiv)

## Tests

```bash
python tests/pruefe.py
```

Prüft alle Beispieldateien im Ordner `tests/` sowie – falls im Repository
vorhanden – die echten Beispieldateien (Elektroinstallation in D83/P83/X83)
auf vollständige und übereinstimmende Auswertung.

## Diagnose bei Problemen

Wenn eine Datei leer bleibt oder Fehler wirft, gibt es einen Analysemodus:

```bash
gaeb2excel.exe --pruefen problematische_datei.D83
```

Er zeigt Format, Codierung, Satzkennzeichen bzw. XML-Elementverteilung und die
ersten Zeilen der Datei an – ohne Excel zu schreiben. Bei 0 Positionen oder
Fehlern erscheint dieser Hinweis auch automatisch im Fenster.

## Installation

```bash
pip install openpyxl
```

## Windows-EXE (ohne Python-Installation)

Das Repository enthält einen GitHub-Actions-Workflow (`.github/workflows/build-exe.yml`),
der bei jedem Tag-Push (`v*`) automatisch eine eigenständige `gaeb2excel.exe` für
Windows baut und an das Release anhängt:

1. Unter **Releases** die Version (z. B. `v1.0.0`) öffnen
2. `gaeb2excel.exe` herunterladen – kein Python, keine Installation nötig
3. GAEB-Datei auf die EXE **ziehen** (oder EXE doppelklicken und Datei auswählen)
4. Die Excel-Datei entsteht neben der GAEB-Datei

## Nutzung

```bash
# einzelne Datei -> gleichnamige .xlsx daneben
python gaeb2excel.py ausschreibung.X33

# einzelne Datei mit Zielangabe
python gaeb2excel.py angebot.D83 -o ausgabe.xlsx

# ganzer Ordner -> Unterordner "xlsx" mit einer .xlsx je GAEB-Datei
python gaeb2excel.py ./gaeb_ordner

# Batch mit eigenem Zielordner
python gaeb2excel.py ./gaeb_ordner -o ./excel_ergebnisse
```

## Excel-Ausgabe

Pro Quelldatei entsteht eine Arbeitsmappe mit drei Blättern:

1. **Projektinfo** – Projekt, Umfang, Baustelle, Adresse, Auftraggeber, GAEB-Version/-Phase
2. **Positionen** – Pos.-Nr., Positionstyp (Positionen N/E/M/P, Gruppen NG/GG/AG/LO,
   Hinweistexte H), Kurztext, Langtext, Einheit, Menge, Einzelpreis, Gesamtpreis
   (mit Filter und Fixierung der Kopfzeile); Bedarfspositionen ohne Gesamtbetrag (E)
   und Textpositionen erhalten keinen Gesamtpreis
3. **Summen** – alle Gruppen mit ihren Summen, darunter der Kalkulationsblock:
   LV-Summe netto, Nachlass in %/absolut, Pauschalsumme, Zwischensumme, USt. und Bruttosumme;
   ist eine Pauschalsumme angegeben, ersetzt sie die Berechnung (Zwischensumme = Pauschalsumme)

Die Preise sind als Excel-Formeln hinterlegt: Gesamtpreis = Menge × Einzelpreis,
Gruppen-Summen als SUM-Formeln ueber ihre Positionen, Gesamtsumme als SUM-Formel.
Die Zuordnung der Positionen zu ihren Gruppen erfolgt über die Dokumentstruktur
(Stapel-Logik) und funktioniert daher auch bei abweichenden Nummerierungsschemata.

Alle Blätter werden mit der Standard-Zeilenhöhe 20 erzeugt.
Fehlende Einzelpreise (z. B. bei Anfragen) werden einfach in der Spalte
Einzelpreis nachgetragen - alle Summen rechnen dann automatisch.

## Grenzen / Hinweise

- GAEB 2000 ist ein altes, regional unterschiedlich gepflegtes Format; exoticere
  Satzkennzeichen (z. B. 05, 06, 09, 11) werden ignoriert, positionsbezogene
  Daten aus Satzart 20/22 werden soweit möglich übernommen.
- Bei GAEB XML werden zusätzliche Preisarten (z. B. Nachträge, abweichende
  Mengen in X32) aktuell nicht getrennt ausgewiesen – es werden die
  Standardfelder Menge/Einzelpreis/Gesamtpreis gelesen.
- Die Gesamtpreise werden berechnet (Menge × EP), falls die Datei keinen GP liefert.

## Tests

Beispieldateien liegen unter `tests/`:

```bash
python gaeb2excel.py tests/sample_x31.xml
python gaeb2excel.py tests/sample_d83.D83 -o tests/sample_d83.xlsx
```
