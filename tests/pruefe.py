#!/usr/bin/env python3
"""Regressionstests: alle Beispieldateien muessen korrekt geparst werden."""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from gaeb2excel import parse_gaeb_datei  # noqa: E402

BASIS = Path(__file__).resolve().parent.parent
FEHLER = []


def pruefe(bezeichnung, bedingung):
    if bedingung:
        print(f"  OK   {bezeichnung}")
    else:
        print(f"  FEHLER {bezeichnung}")
        FEHLER.append(bezeichnung)


def positionen(name):
    doc = parse_gaeb_datei(BASIS / name)
    return [p for p in doc.positionen if p.typ == "Position"]


print("tests/sample_d83.D83 (klassisches GAEB 2000)")
pos = positionen("tests/sample_d83.D83")
pruefe("3 Positionen", len(pos) == 3)
pruefe("Pos 1: Nr/Kurztext/Menge/Einheit/EP",
       pos and pos[0].pos_nr == "01.01.010"
       and pos[0].kurztext == "Baugrube ausheben inkl. Abfahren"
       and pos[0].menge == 250.0 and pos[0].einheit == "m3" and pos[0].ep == 18.50)
pruefe("Pos 1: Langtext aus Satzart 22", "Erde einseitig lagern" in (pos[0].langtext or ""))

print("tests/sample_aufmass.D83 (Aufmass D83, Satzarten 11/12/21/25/26)")
pos = positionen("tests/sample_aufmass.D83")
pruefe("2 Positionen", len(pos) == 2)
pruefe("Pos 1.1.10: Menge 1.0 St., Kurztext aus Satzart 25",
       pos and pos[0].pos_nr == "1.1.10" and pos[0].menge == 1.0
       and pos[0].einheit == "St."
       and pos[0].kurztext == "Schaltanlage 250 A (GHV-A)")
pruefe("Pos 1.1.10: Langtext aus Satzart 26",
       "Standverteiler" in (pos[0].langtext or ""))
pruefe("Pos 1.1.20: Menge 3.0 m", len(pos) > 1 and pos[1].pos_nr == "1.1.20"
       and pos[1].menge == 3.0 and pos[1].einheit == "m")

print("tests/sample_x31.xml (klassisches GAEB XML)")
pos = positionen("tests/sample_x31.xml")
pruefe("5 Positionen", len(pos) == 5)
pruefe("Erste Position: Nr/Text/Menge",
       pos and pos[0].pos_nr == "01.01." and pos[0].menge == 250.0
       and "Baugrube" in pos[0].kurztext)

print("tests/sample_itemstructure.X83 (Item-Struktur mit CodeText)")
pos = positionen("tests/sample_itemstructure.X83")
pruefe("3 Positionen", len(pos) == 3)
pruefe("Pos 01.01.001: Menge 125,5 m, Kurztext aus CodeText",
       pos and pos[0].pos_nr == "01.01.001" and pos[0].menge == 125.5
       and pos[0].einheit == "m"
       and pos[0].kurztext == "Kabel NYY-J 3x1,5 verlegen")

print("tests/sample_klartext.P83 (#begin[...]-Klartext)")
pos = positionen("tests/sample_klartext.P83")
pruefe("2 Positionen", len(pos) == 2)
pruefe("Pos 1.1.10: OZ/Menge/ME/Kurztext",
       pos and pos[0].pos_nr == "1.1.10" and pos[0].menge == 1.0
       and pos[0].einheit == "St."
       and pos[0].kurztext == "Schaltanlage 250 A (GHV-A)")
pruefe("Mehrzeiliger Langtext",
       "Standverteiler" in (pos[0].langtext or "")
       and "Sockel 200 mm" in (pos[0].langtext or ""))
alle = parse_gaeb_datei(BASIS / "tests/sample_klartext.P83").positionen
pruefe("LVBereich-Gruppen erkannt",
       sum(1 for p in alle if p.typ in {"Gewerk", "Gruppe"}) == 2)

for name, anzahl in [("tests/sample_utf16.X32", 5), ("tests/sample_utf16.D86", 3),
                     ("tests/sample_utf16_nodecl.X83", 5), ("tests/sample_zip.D83", 3)]:
    print(f"{name}")
    pos = positionen(name)
    pruefe(f"{anzahl} Positionen", len(pos) == anzahl)

if (BASIS / "50_18_142_50_18_142_Elektroinstallation.X83").exists():
    print("Echte Dateien (Elektroinstallation)")
    ergebnisse = {}
    for ende in ["D83", "P83", "X83"]:
        pos = positionen(f"50_18_142_50_18_142_Elektroinstallation.{ende}")
        ergebnisse[ende] = pos
        pruefe(f"{ende}: 386 Positionen", len(pos) == 386)
        pruefe(f"{ende}: erste Position vollstaendig",
               pos and pos[0].pos_nr == "1.1.10"
               and pos[0].kurztext == "Schaltanlage 250 A (GHV-A)"
               and pos[0].menge == 1.0 and pos[0].einheit == "St.")
    pruefe("D83/P83/X83 liefern gleiche Positionsnummern",
           [p.pos_nr for p in ergebnisse["D83"]]
           == [p.pos_nr for p in ergebnisse["P83"]]
           == [p.pos_nr for p in ergebnisse["X83"]])
    pruefe("D83/P83/X83 liefern gleiche Mengen",
           [p.menge for p in ergebnisse["D83"]]
           == [p.menge for p in ergebnisse["P83"]]
           == [p.menge for p in ergebnisse["X83"]])
    pruefe("D83/P83/X83 liefern gleiche Positionstypen",
           [p.pos_typ for p in ergebnisse["D83"]]
           == [p.pos_typ for p in ergebnisse["P83"]]
           == [p.pos_typ for p in ergebnisse["X83"]])
    from collections import Counter
    typen = Counter((p.pos_typ or "N - Normalposition") for p in ergebnisse["X83"])
    pruefe("34 Bedarfspositionen, 18 Pauschalpositionen",
           typen["E - Bedarfspos. o. GB"] == 34 and typen["P - Pauschalposition"] == 18
           and typen["N - Normalposition"] == 334)
    gliederung = {}
    for ende in ["D83", "P83", "X83"]:
        alle = parse_gaeb_datei(
            BASIS / f"50_18_142_50_18_142_Elektroinstallation.{ende}").positionen
        hinweise = sum(1 for p in alle if p.typ == "Hinweis")
        gruppen = [p for p in alle if p.typ in {"Gewerk", "Gruppe", "Unterguppe"}]
        pruefe(f"{ende}: 19 Hinweistexte, 16 Gruppen als NG",
               hinweise == 19 and len(gruppen) == 16
               and all(p.pos_typ == "NG - Normalgruppe" for p in gruppen))
        gliederung[ende] = [(p.pos_nr, p.typ, p.pos_typ) for p in alle
                            if p.typ != "Position"]
    pruefe("D83/P83/X83: gleiche Gliederung (Gruppen + Texte)",
           gliederung["D83"] == gliederung["P83"] == gliederung["X83"])

    import re
    import tempfile
    from openpyxl import load_workbook
    from gaeb2excel import schreibe_excel
    tmp = Path(tempfile.gettempdir()) / "gaeb2excel_pruefe.xlsx"
    schreibe_excel(parse_gaeb_datei(
        BASIS / "50_18_142_50_18_142_Elektroinstallation.X83"), tmp)
    ws = load_workbook(tmp)["Positionen"]
    formeln = sum(1 for r in range(2, ws.max_row + 1)
                  if ws.cell(row=r, column=8).value == f"=F{r}*G{r}")
    grpen = sum(1 for r in range(2, ws.max_row + 1)
                if isinstance(ws.cell(row=r, column=8).value, str)
                and ws.cell(row=r, column=8).value.startswith("=SUM("))
    pruefe("Excel: 352 GP-Formeln, 16 Gruppen-SUMs",
           formeln == 352 and grpen == 16)
    tmp.unlink(missing_ok=True)

print("Synthetisch: abweichende Nummerierung (Stapel-Logik)")
import tempfile
_d83 = Path(tempfile.gettempdir()) / "abweichend.D83"
_d83.write_text(
    "03Test\n08EUR   EUR\n"
    "11 1       N\n12Gruppe Eins\n"
    "11 1 1     N\n12Untergruppe\n"
    "21 1 NNN         00000001000St.\n25Erste\n"
    "21 2 NNN         0000002000m\n25Zweite\n99\n",
    encoding="cp437")
_xlsx = Path(tempfile.gettempdir()) / "abweichend.xlsx"
schreibe_excel(parse_gaeb_datei(_d83), _xlsx)
_w = load_workbook(_xlsx)["Positionen"]
pruefe("Gruppe ohne Praefix-Positionen: Gruppe Eins = SUM(H3)",
       _w.cell(row=2, column=8).value == "=SUM(H3)")
pruefe("Untergruppe = SUM(H4,H5)",
       _w.cell(row=3, column=8).value == "=SUM(H4,H5)")
pruefe("Positionen ohne Gruppenpraefix erhalten GP-Formeln",
       _w.cell(row=4, column=8).value == "=F4*G4"
       and _w.cell(row=5, column=8).value == "=F5*G5")
_s = load_workbook(_xlsx)["Summen"]
pruefe("Summen-Blatt: LV-Summe netto nur aus oberster Gruppe",
       _s.cell(row=2, column=3).value == "=Positionen!H2"
       and _s.cell(row=4, column=3).value == "=SUM(C2)")
_d83.unlink(missing_ok=True)
_xlsx.unlink(missing_ok=True)

print()
if FEHLER:
    print(f"{len(FEHLER)} FEHLER:")
    for f in FEHLER:
        print(f"  - {f}")
    sys.exit(1)
print("Alle Tests bestanden.")
