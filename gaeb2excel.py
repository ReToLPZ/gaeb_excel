#!/usr/bin/env python3
"""gaeb2excel – GAEB-Dateien (GAEB 2000 und GAEB XML) nach Excel (.xlsx) konvertieren.

Unterstützte Eingaben:
  * GAEB XML (X31, X32, X33, X51, ... mit LV-Daten im <BoQ>/-Bereich)
  * GAEB 2000 ASCII-Dateien (.D81, .D82, .D83, .D86, .DA51, .X31 als Text, ...)

Beispiele:
  python gaeb2excel.py datei.X33
  python gaeb2excel.py datei.D83 -o ausgabe.xlsx
  python gaeb2excel.py ./gaeb_ordner -o zielordner.xlsx   (Batch: ein XLSX pro Datei im Ordner)
"""

from __future__ import annotations

import argparse
import re
import sys
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable, Iterator

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("Bitte zuerst installieren:  pip install openpyxl")


GAEB_ENDUNGEN = re.compile(r"^\.[a-z]?[0-9]{2}$")


def _sieht_aus_wie_xml(kopf: str) -> bool:
    kopf = kopf.replace("\x00", "")
    if "<?xml" in kopf.lower():
        return True
    return "<" in kopf and "gaeb" in kopf.lower()


# --------------------------------------------------------------------------
# Datenmodell
# --------------------------------------------------------------------------

@dataclass
class Position:
    pos_nr: str = ""
    ebene: int = 1
    typ: str = "Position"          # Position / Gruppe / Unterguppe / Zwischensumme
    kurztext: str = ""
    langtext: str = ""
    einheit: str = ""
    menge: float | None = None
    ep: float | None = None
    gp: float | None = None
    bemerkung: str = ""

    @property
    def gp_berechnet(self) -> float | None:
        if self.gp is not None:
            return self.gp
        if self.menge is not None and self.ep is not None:
            return round(self.menge * self.ep, 2)
        return None


@dataclass
class GaebDokument:
    quelle: str = ""
    projekt: str = ""
    umfang: str = ""               # Projektumfang / Gewerk
    baustelle: str = ""
    adresse: str = ""
    auftraggeber: str = ""
    bieter: str = ""
    version: str = ""
    phasen: str = ""
    positionen: list[Position] = field(default_factory=list)

    def projektinfo_zeilen(self) -> list[tuple[str, str]]:
        paarungen = [
            ("Quelldatei", self.quelle),
            ("GAEB-Version", self.version),
            ("Phasen", self.phasen),
            ("Projekt", self.projekt),
            ("Projektumfang", self.umfang),
            ("Baustelle", self.baustelle),
            ("Adresse", self.adresse),
            ("Auftraggeber", self.auftraggeber),
            ("Bieter", self.bieter),
            ("Anzahl Positionen", str(len([p for p in self.positionen if p.typ == "Position"]))),
        ]
        return [(k, v) for k, v in paarungen if v]


# --------------------------------------------------------------------------
# Hilfsfunktionen
# --------------------------------------------------------------------------

def _zahl(text: str | None) -> float | None:
    if text is None:
        return None
    text = text.strip().replace(" ", "")
    if not text:
        return None
    text = text.replace("\u00a0", "")
    # deutsches Format: 1.234,56 ; englisches: 1,234.56
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(".", "").replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def _text(element: ET.Element | None) -> str:
    if element is None:
        return ""
    return " ".join((element.itertext())).strip()


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1].lower()


def _ist(tag: str, name: str) -> bool:
    return tag.lower() == name.lower()


# --------------------------------------------------------------------------
# GAEB-XML-Parser
# --------------------------------------------------------------------------

class GaebXmlParser:
    """Toleranter Parser für GAEB-XML (VL 3.x und DTA-ähnliche Varianten)."""

    def __init__(self, path: Path):
        self.path = path
        self.tree = ET.parse(path)
        self.root = self.tree.getroot()

    # -- allgemeine Helfer ---------------------------------------------------

    def _iter(self, *names: str) -> Iterator[ET.Element]:
        wanted = {n.lower() for n in names}
        for el in self.root.iter():
            if _local(el.tag) in wanted:
                yield el

    def _first(self, *names: str) -> ET.Element | None:
        for el in self._iter(*names):
            return el
        return None

    def _value(self, *names: str) -> str:
        el = self._first(*names)
        return _text(el) if el is not None else ""

    # -- Kopfinformationen ----------------------------------------------------

    def parse(self) -> GaebDokument:
        doc = GaebDokument(quelle=self.path.name)

        version = self.root.get("version") or self.root.get("Vers")
        doc.version = version or "GAEB XML"

        # Phasen (X31 = Ausschreibung, X32 = Angebote, X33 = Abmittlung, ...)
        phase_map = {
            "X31": "Ausschreibung (Datenfernübertragung)",
            "X32": "Angebot (Datenfernübertragung)",
            "X33": "Ausschreibung/Angebot/Abmittlung",
            "X34": "Auftrag (Datenfernübertragung)",
            "X51": "Angebotsanfrage (Rechnungsdatenfernübertragung)",
            "X52": "Angebot (Rechnungsdatenfernübertragung)",
            "X81": "Leistungsbilanz (Datenfernübertragung)",
            "X82": "Geschäftsbilanz (Datenfernübertragung)",
            "X83": "Angebot (Kostenberechnung, Dfu)",
            "X84": "Kostenermittlung (Datenfernübertragung)",
            "X86": "Ausschreibung (Kostenberechnung, Dfu)",
            "X91": "Teilangebot (Rechnung, Dfu)",
            "X92": "Angebot (Rechnung, Dfu)",
            "X93": "Schlussrechnung (Abschlussrechnung, Dfu)",
            "X94": "Schlussrechnung (Zwischenrechnung, Dfu)",
            "X96": "Schlussrechnung (Selbstausstellung, Dfu)",
        }
        top = _local(self.root.tag).upper()
        doc.phasen = phase_map.get(top, top)

        # Projektdaten sammeln (PrjInfo unter GAEB/Award/PrjInfo oder PrjInfo-Elemente)
        doc.projekt = self._value("Nm", "PrjNm", "ProNm", "LabPrj")
        doc.umfang = self._value("PrjDs", "Ctgry")
        doc.baustelle = self._value("SiteAddr", "PrjSite")
        doc.auftraggeber = self._value("PrgOut", "OName", "Owner")
        doc.bieter = self._value("InName", "BName")

        addr = self._first("PrjAddr", "SiteAddr")
        if addr is not None:
            teile = [
                _text(addr.find(f".//{p}"))
                for p in ("City", "ZipCode", "Street", "HouseNo", "Country")
            ]
            adresse = ", ".join(t for t in teile if t)
            if adresse:
                doc.adresse = adresse

        for info in self._iter("PrjInfo"):
            nm = info.find("Nm")
            if nm is not None and not doc.projekt:
                doc.projekt = _text(nm)
            ds = info.find("Ds")
            if ds is not None and not doc.umfang:
                doc.umfang = _text(ds)
            for own in info.iter():
                if _local(own.tag) == "Ownr" and not doc.auftraggeber:
                    doc.auftraggeber = _text(own)
                if _local(own.tag) == "Cntr" and not doc.bieter:
                    doc.bieter = _text(own)

        # Mängel/Textblöcke überspringen, LV-Baum parsen
        for boq in self._iter("BoQ"):
            body = boq.find("BoQBody")
            if body is None:
                for el in boq.iter():
                    if _ist(_local(el.tag), "BoQBody"):
                        body = el
                        break
            if body is not None:
                self._parse_body(body, doc, ebene=1)
        if not doc.positionen:
            # Fallback: alles durchsuchen (z. B. exoticere Wurzelelemente)
            for el in self.root.iter():
                if _ist(_local(el.tag), "BoQBody"):
                    self._parse_body(el, doc, ebene=1)

        if not any(p.typ == "Position" for p in doc.positionen):
            # letzter Versuch: jede Dal-Position im ganzen Dokument einsammeln
            for dal in list(self.root.iter()):
                if _ist(_local(dal.tag), "Dal") or _ist(_local(dal.tag), "Item"):
                    self._parse_dal(dal, doc, ebene=2)

        doc.projekt = doc.projekt or self.path.stem
        return doc

    # -- LV-Baum --------------------------------------------------------------

    def _parse_body(self, body: ET.Element, doc: GaebDokument, ebene: int) -> None:
        for line in body:
            tag = _local(line.tag)
            if _ist(tag, "Itemlist"):
                self._parse_itemlist(line, doc, ebene)
            elif _ist(tag, "Prjgrp"):
                prj = line.find("Prj")
                if prj is not None:
                    self._parse_body(prj, doc, ebene)
            elif _ist(tag, "BoQCtgy"):
                self._parse_ctgy(line, doc, ebene)

    def _parse_ctgy(self, ctgy: ET.Element, doc: GaebDokument, ebene: int) -> None:
        rno = ctgy.get("RNoPrj", "")
        lab = _text(ctgy.find("LabPrj"))
        for body in ctgy.iter():
            if _ist(_local(body.tag), "BoQBody"):
                if lab:
                    doc.positionen.append(
                        Position(pos_nr=rno, ebene=ebene, typ="Gewerk", kurztext=lab)
                    )
                self._parse_body(body, doc, ebene + 1)
                break

    def _parse_itemlist(self, itemlist: ET.Element, doc: GaebDokument, ebene: int) -> None:
        for line in itemlist:
            tag = _local(line.tag)
            if _ist(tag, "Divisn"):
                self._parse_division(line, doc, ebene)
            elif _ist(tag, "Dal"):
                self._parse_dal(line, doc, ebene)
            elif _ist(tag, "Itemlistline"):
                dal = line.find("Dal")
                if dal is None:
                    for el in line.iter():
                        if _ist(_local(el.tag), "Dal"):
                            dal = el
                            break
                if dal is not None:
                    self._parse_dal(dal, doc, ebene)
            elif _ist(tag, "Item"):
                self._parse_dal(line, doc, ebene)
            elif _ist(tag, "Slct") or _ist(tag, "Itemlist"):
                self._parse_itemlist(line, doc, ebene)

    def _parse_division(self, divisn: ET.Element, doc: GaebDokument, ebene: int) -> None:
        rno = divisn.get("RNoPrj", "")
        lab = _text(divisn.find("Lab"))
        doc.positionen.append(
            Position(
                pos_nr=rno,
                ebene=ebene,
                typ="Unterguppe" if ebene > 2 else "Gruppe",
                kurztext=lab,
            )
        )
        for child in divisn.findall("Itemlist"):
            self._parse_itemlist(child, doc, ebene + 1)
        for child in divisn.findall("Dal"):
            self._parse_dal(child, doc, ebene + 1)

    def _finde(self, el: ET.Element, *names: str) -> ET.Element | None:
        wanted = {n.lower() for n in names}
        for sub in el.iter():
            if sub is not el and _local(sub.tag) in wanted:
                return sub
        return None

    def _parse_dal(self, dal: ET.Element, doc: GaebDokument, ebene: int) -> None:
        pos = Position(ebene=ebene)
        pos.pos_nr = dal.get("RNoPrj", "") or _text(self._finde(dal, "Lbl"))

        qty = self._finde(dal, "Qty")
        menge_bereich = qty if qty is not None else dal
        pos.einheit = _text(self._finde(menge_bereich, "Qun", "Qu"))
        mengen_wert = _zahl(_text(self._finde(menge_bereich, "Qtyval")))
        if mengen_wert is None and qty is not None:
            mengen_wert = _zahl(qty.get("Qtyval") or qty.get("Qty"))
        if mengen_wert is None and qty is not None:
            m = re.search(r"(-?[\d]+(?:[.,][\d]+)?)", _text(qty))
            if m:
                mengen_wert = _zahl(m.group(1))
        pos.menge = mengen_wert

        pos.ep = _zahl(_text(self._finde(dal, "EP")))
        pos.gp = _zahl(_text(self._finde(dal, "GP")))

        kurzt = self._finde(dal, "TmDsc", "Kurztext", "CodeText")
        if kurzt is not None:
            pos.kurztext = _text(kurzt)

        langt = self._finde(dal, "LngTxt", "Description")
        if langt is not None:
            teile = [
                _text(el)
                for el in langt.iter()
                if el is not langt and len(el) == 0
            ]
            pos.langtext = "\n".join(t for t in teile if t)

        pos.bemerkung = _text(self._finde(dal, "Bem"))
        doc.positionen.append(pos)


# --------------------------------------------------------------------------
# GAEB-2000-ASCII-Parser
# --------------------------------------------------------------------------

_GAEB2000_PHASE = {
    "D81": "Ausschreibung (Rohdaten)",
    "D82": "Angebot (Rohdaten)",
    "D83": "Aufßmaß",
    "D84": "Abrechnung",
    "D86": "Ausschreibung (Kostenberechnung)",
    "DA51": "Angebotsanfrage",
    "DA81": "Leistungsbilanz",
    "DA82": "Geschäftsbilanz",
    "DA83": "Angebot (Kostenberechnung)",
    "DA84": "Kostenermittlung",
    "DA86": "Ausschreibung (Kostenberechnung)",
}


class Gaeb2000Parser:
    """Best-effort-Parser für klassische GAEB-2000-Datenträgeraustauschdateien."""

    _TEXT_FIELDS = {
        ("01", "0200"): "version",
        ("03", "0100"): "projekt",
        ("03", "0200"): "baustelle",
        ("03", "0300"): "adresse",
        ("03", "0400"): "umfang",
        ("03", "0500"): "auftraggeber",
    }

    def __init__(self, path: Path):
        self.path = path
        daten = path.read_bytes()
        if b"\x00" in daten[:200]:
            text = daten.decode("utf-16", errors="replace")
        else:
            text = daten.decode("latin-1", errors="replace")
        zeilen = text.splitlines()
        # fortlaufende Satzesnummern am Zeilenende (letzte 6 Stellen) entfernen
        mit_nummer = sum(
            1 for z in zeilen if re.search(r"\S\s+\d{6}\s*$", z)
        )
        if zeilen and mit_nummer > len(zeilen) * 0.7:
            zeilen = [re.sub(r"\s+\d{6}\s*$", "", z) for z in zeilen]
        self.lines = zeilen

    @staticmethod
    def _split_line(line: str) -> tuple[str, str, str]:
        """Zerlegt eine GAEB-2000-Zeile in Satzart, Feldkennzeichen und Wert."""
        satz = line[:2].strip()
        rest = line[2:].lstrip()
        m = re.match(r"^(\d{2}\.\d{2}\.)\s*(.*)$", rest)
        if m:
            return satz, m.group(1), m.group(2)
        m = re.match(r"^(\d{2}\.\d{2})\s+(.*)$", rest)
        if m:
            return satz, m.group(1), m.group(2)
        m = re.match(r"^(\d{4})\s*(.*)$", rest)
        if m:
            return satz, m.group(1), m.group(2)
        teile = rest.split(None, 1)
        if teile and re.fullmatch(r"\d{1,4}", teile[0]):
            return satz, teile[0], teile[1] if len(teile) > 1 else ""
        return satz, "", rest

    def parse(self) -> GaebDokument:
        doc = GaebDokument(quelle=self.path.name)
        ext = self.path.suffix.lstrip(".").upper()
        doc.version = "GAEB 2000"
        doc.phasen = _GAEB2000_PHASE.get(ext) or (f"Phase {ext} (GAEB 2000)" if ext else "GAEB 2000")

        current: Position | None = None
        langtext_teile: list[str] = []
        datei_titel = ""

        for raw in self.lines:
            line = raw.rstrip("\r\n")
            if not line.strip():
                continue
            satz, feld, wert = self._split_line(line)

            if satz == "999":
                break

            if satz in {"01", "03"}:
                attr = self._TEXT_FIELDS.get((satz, feld))
                if satz == "01" and feld == "0100":
                    datei_titel = wert
                elif attr:
                    if not getattr(doc, attr):
                        setattr(doc, attr, wert)
                elif satz == "01" and feld in {"0110", "0120"} and not doc.umfang:
                    doc.umfang = wert
                elif satz == "03" and feld in {"0600", "0610", "0620"}:
                    doc.auftraggeber = doc.auftraggeber or wert

            elif satz == "20":
                if feld.startswith("01"):
                    if current is not None:
                        if langtext_teile:
                            current.langtext = "\n".join(langtext_teile)
                        doc.positionen.append(current)
                    langtext_teile = []
                    m = re.match(r"^(\d+(?:\.\d+)*)\s*(.*)$", wert)
                    if m and not re.match(r"^\d+\s*$", wert):
                        pos_nr = (feld + m.group(1)) if feld.endswith(".") else m.group(1)
                        current = Position(pos_nr=pos_nr, kurztext=m.group(2).strip())
                    else:
                        current = Position(kurztext=wert)
                elif current is not None:
                    if feld == "10":
                        current.menge = _zahl(wert)
                    elif feld == "11":
                        current.einheit = wert
                    elif feld == "20":
                        current.ep = _zahl(wert)
                    elif feld == "30":
                        current.gp = _zahl(wert)

            elif satz == "21" and wert:
                # Aufmass-Phasen (D83): Satzart 21 = Position (Nummer + Kurztext)
                if current is not None:
                    if langtext_teile:
                        current.langtext = "\n".join(langtext_teile)
                    doc.positionen.append(current)
                langtext_teile = []
                m = re.match(r"^(\d+(?:\.\d+)*)\s*(.*)$", wert)
                if m and not re.match(r"^\d+\s*$", wert):
                    pos_nr = (feld + m.group(1)) if feld.endswith(".") else m.group(1)
                    current = Position(pos_nr=pos_nr, kurztext=m.group(2).strip())
                else:
                    current = Position(kurztext=wert)

            elif satz == "26" and current is not None:
                # Aufmasszeilen: Ergebnis "= X" summieren
                ergebnisse = re.findall(r"=\s*(-?[\d]+(?:[.,][\d]+)?)", wert)
                if ergebnisse:
                    menge = _zahl(ergebnisse[-1])
                    if menge is not None:
                        current.menge = (current.menge or 0.0) + menge
                    if not current.einheit:
                        m = re.search(
                            r"=\s*-?[\d]+(?:[.,][\d]+)?\s*([A-Za-z\u00a7\u00b0%]+[0-9]*)", wert
                        )
                        if m:
                            current.einheit = m.group(1)

            elif satz == "22" and current is not None and wert:
                langtext_teile.append(wert)

        if current is not None:
            if langtext_teile:
                current.langtext = "\n".join(langtext_teile)
            doc.positionen.append(current)

        if not doc.projekt:
            doc.projekt = datei_titel or self.path.stem
        return doc


# --------------------------------------------------------------------------
# Ausgabe
# --------------------------------------------------------------------------

HEADER_FILL = PatternFill("solid", fgColor="4472C4")
HEADER_FONT = Font(bold=True, color="FFFFFF")
GROUP_FILL = PatternFill("solid", fgColor="D9E1F2")
SUM_FONT = Font(bold=True)
THIN = Side(style="thin", color="B0B0B0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _fmt_zahl(value: float | None):
    return value if value is not None else ""


def schreibe_excel(doc: GaebDokument, ziel: Path) -> None:
    wb = Workbook()

    # Blatt 1: Projektinfo -----------------------------------------------------
    ws_info = wb.active
    ws_info.title = "Projektinfo"
    ws_info.append(["Feld", "Wert"])
    for row in ws_info.iter_rows(min_row=1, max_row=1, max_col=2):
        for cell in row:
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
    for key, value in doc.projektinfo_zeilen():
        ws_info.append([key, value])
    ws_info.column_dimensions["A"].width = 22
    ws_info.column_dimensions["B"].width = 60

    # Blatt 2: Positionen ------------------------------------------------------
    ws = wb.create_sheet("Positionen")
    kopf = [
        "Pos.-Nr.", "Ebene", "Typ", "Kurztext", "Einheit",
        "Menge", "Einzelpreis (EUR)", "Gesamtpreis (EUR)", "Langtext",
    ]
    ws.append(kopf)
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER

    for pos in doc.positionen:
        gp = pos.gp_berechnet
        ws.append([
            pos.pos_nr,
            pos.ebene,
            pos.typ,
            pos.kurztext,
            pos.einheit,
            _fmt_zahl(pos.menge),
            _fmt_zahl(pos.ep),
            _fmt_zahl(gp),
            pos.langtext,
        ])
        row_idx = ws.max_row
        if pos.typ in {"Gruppe", "Unterguppe", "Gewerk"}:
            for cell in ws[row_idx]:
                cell.fill = GROUP_FILL
                cell.font = SUM_FONT
        elif pos.typ == "Position":
            ws.cell(row=row_idx, column=6).number_format = "#,##0.00"
            ws.cell(row=row_idx, column=7).number_format = "#,##0.0000"
            ws.cell(row=row_idx, column=8).number_format = "#,##0.00"

    breiten = [12, 8, 12, 55, 8, 12, 16, 16, 50]
    for idx, width in enumerate(breiten, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    # Blatt 3: Summen ----------------------------------------------------------
    ws_sum = wb.create_sheet("Summen")
    ws_sum.append(["Ebene", "Bezeichnung", "Summe (EUR)"])
    for cell in ws_sum[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT

    gesamt = 0.0
    for pos in reversed(doc.positionen):
        if pos.typ != "Position":
            continue
        gp = pos.gp_berechnet or 0.0
        gesamt += gp
        label = f"{pos.pos_nr} {pos.kurztext}".strip()
        ws_sum.append([pos.ebene, label, gp])
    ws_sum.append(["", "GESAMT", round(gesamt, 2)])
    for cell in ws_sum[ws_sum.max_row]:
        cell.font = SUM_FONT
    ws_sum.column_dimensions["B"].width = 60
    for row in range(2, ws_sum.max_row + 1):
        ws_sum.cell(row=row, column=3).number_format = "#,##0.00"
    ws_sum.freeze_panes = "A2"

    ziel.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ziel)


# --------------------------------------------------------------------------
# GAEB-Klartext (#begin[...]/[end], GAEB 90/2000-Klartext)
# --------------------------------------------------------------------------

class GaebBracketParser:
    """Parser fuer GAEB-Klartextdateien mit #begin[...]/[end]-Markierungen."""

    _POSITIONS_TAGS = {"position", "itm", "item", "dal", "aufmasspos", "positionszeile"}

    def __init__(self, path: Path):
        self.path = path
        daten = path.read_bytes()
        enc = "utf-16" if b"\x00" in daten[:200] else "latin-1"
        self.lines = daten.decode(enc, errors="replace").splitlines()

    @staticmethod
    def _tokens(zeile: str):
        for m in re.finditer(
            r"#begin\[([^\]]+)\]|\[end\]|\[([^\]]+)\]([^\[]*)", zeile
        ):
            if m.group(1):
                yield ("begin", m.group(1), "")
            elif m.group(0) == "[end]":
                yield ("end", "", "")
            else:
                yield ("wert", m.group(2), m.group(3).strip())

    def _parse_tree(self) -> dict:
        wurzel = {"name": "GAEB", "text": "", "kinder": []}
        stapel = [wurzel]
        for zeile in self.lines:
            wert_token = False
            for art, name, wert in self._tokens(zeile):
                if art == "end" and wert_token:
                    # [end] gehoert zum Wert-Token derselben Zeile
                    wert_token = False
                    continue
                wert_token = art == "wert"
                if art == "begin":
                    el = {"name": name, "text": "", "kinder": []}
                    stapel[-1]["kinder"].append(el)
                    stapel.append(el)
                elif art == "wert":
                    stapel[-1]["kinder"].append(
                        {"name": name, "text": wert, "kinder": []}
                    )
                elif len(stapel) > 1:
                    stapel.pop()
        return wurzel

    @staticmethod
    def _alle(el: dict):
        yield el
        for k in el["kinder"]:
            yield from GaebBracketParser._alle(k)

    def parse(self) -> GaebDokument:
        doc = GaebDokument(quelle=self.path.name)
        doc.version = "GAEB Klartext"
        root = self._parse_tree()

        for el in self._alle(root):
            n = el["name"].lower()
            if n in {"projekt", "prj", "name", "prjname"} and el["text"] and not doc.projekt:
                doc.projekt = el["text"]
            elif n in {"baustelle", "site"} and el["text"] and not doc.baustelle:
                doc.baustelle = el["text"]
            elif n == "versjahr" and el["text"]:
                doc.version = f"GAEB Klartext (VersJahr {el['text']})"

        for el in self._alle(root):
            if el["name"].lower() not in self._POSITIONS_TAGS:
                continue
            kinder = el["kinder"]

            def wert(*schluessel: str) -> str:
                for s in schluessel:
                    for k in kinder:
                        if s in k["name"].lower() and k["text"]:
                            return k["text"]
                return ""

            pos = Position()
            pos.pos_nr = wert("posnr", "nummer", "lbl", "pos")
            pos.kurztext = wert("kurztext", "tmdsc", "text", "descr")
            pos.langtext = wert("langtext", "lngtxt")
            pos.einheit = wert("einheit", "qu", "unit", "me ")
            pos.menge = _zahl(wert("menge", "qty", "erg", "anzahl"))
            pos.ep = _zahl(wert("einzelpreis", "preis", "ep"))
            pos.gp = _zahl(wert("gesamtpreis", "gp"))
            if not pos.pos_nr:
                m = re.match(r"^(\d+(?:\.\d+)*)\s*(.*)$", pos.kurztext)
                if m:
                    pos.pos_nr, pos.kurztext = m.group(1), m.group(2)
            if pos.kurztext or pos.pos_nr:
                doc.positionen.append(pos)

        if not doc.projekt:
            doc.projekt = self.path.stem
        return doc


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def _ist_gaeb_datei(path: Path) -> bool:
    if not path.is_file():
        return False
    suffix = path.suffix.lower()
    endung_ok = GAEB_ENDUNGEN.match(suffix) is not None or suffix in {".xml", ".txt", ".dat", ".zip"}
    if not endung_ok:
        return False
    try:
        kopf = path.read_bytes()[:512].decode("latin-1", errors="replace")
    except OSError:
        return False
    if kopf.startswith("PK"):
        return True
    if _sieht_aus_wie_xml(kopf):
        return True
    if kopf.lstrip().startswith("#begin["):
        return True
    return GAEB_ENDUNGEN.match(suffix) is not None and suffix != ".xml"


def parse_gaeb_datei(path: Path) -> GaebDokument:
    try:
        daten = path.read_bytes()
    except OSError as exc:
        raise ValueError(f"Datei nicht lesbar: {exc}") from exc
    if daten[:2] == b"PK":
        return _parse_zip(daten, path)
    kopf = daten[:512].decode("latin-1", errors="replace")
    if _sieht_aus_wie_xml(kopf):
        return GaebXmlParser(path).parse()
    if kopf.lstrip().startswith("#begin["):
        return GaebBracketParser(path).parse()
    return Gaeb2000Parser(path).parse()


def _parse_zip(daten: bytes, quelle: Path) -> GaebDokument:
    import io
    import tempfile
    import zipfile
    with zipfile.ZipFile(io.BytesIO(daten)) as z:
        namen = [n for n in z.namelist() if not n.endswith("/")]
        if not namen:
            raise ValueError("ZIP-Datei ist leer")
        inner = None
        for n in namen:
            kopf = z.read(n)[:512].decode("latin-1", errors="replace")
            if _sieht_aus_wie_xml(kopf):
                inner = n
                break
        if inner is None:
            for n in namen:
                kopf = z.read(n)[:512].decode("latin-1", errors="replace")
                if re.match(r"^\s*\d{2}\s", kopf):
                    inner = n
                    break
        if inner is None:
            inner = namen[0]
        with tempfile.TemporaryDirectory() as tmp:
            tmp_datei = Path(tmp) / Path(inner).name
            tmp_datei.write_bytes(z.read(inner))
            doc = parse_gaeb_datei(tmp_datei)
            doc.quelle = f"{quelle.name} -> {inner}"
            return doc


def _batch(quelle: Path, ausgabe_dir: Path) -> int:
    dateien = sorted(p for p in quelle.iterdir() if _ist_gaeb_datei(p))
    if not dateien:
        print(f"Keine GAEB-Dateien in '{quelle}' gefunden.", file=sys.stderr)
        return 1
    ausgabe_dir.mkdir(parents=True, exist_ok=True)
    fehler = 0
    for datei in dateien:
        ziel = ausgabe_dir / (datei.stem + ".xlsx")
        try:
            doc = parse_gaeb_datei(datei)
            schreibe_excel(doc, ziel)
            n = len([p for p in doc.positionen if p.typ == "Position"])
            print(f"OK   {datei.name} -> {ziel} ({n} Positionen)")
            if n == 0:
                _diagnose(datei)
        except Exception as exc:
            fehler += 1
            print(f"FEHLER {datei.name}: {exc}", file=sys.stderr)
    return 1 if fehler else 0


def _datei_dialog() -> str | None:
    """Datei-Auswahl-Dialog (für Doppelklick auf die EXE ohne Argumente)."""
    try:
        import tkinter as tk
        from tkinter import filedialog
    except Exception:
        return None
    try:
        root = tk.Tk()
        root.withdraw()
        pfad = filedialog.askopenfilename(
            title="GAEB-Datei auswählen",
            filetypes=[
                ("Alle Dateien", "*.*"),
                ("GAEB/XML-Dateien", "*.xml"),
                ("GAEB-2000-Dateien", "*.txt"),
            ],
        )
        root.destroy()
        return pfad or None
    except Exception:
        return None


def _warten_bei_doppelklick() -> None:
    """Bei Doppelklick-Start kurz auf Enter warten, sonst schließt das Fenster sofort."""
    try:
        if sys.stdin is not None and sys.stdin.isatty():
            input("\nEnter zum Beenden drücken...")
    except (EOFError, OSError):
        pass


def _diagnose(path: Path) -> None:
    daten = path.read_bytes()
    print(f"Datei: {path.name} ({len(daten)} Bytes)")
    if daten[:2] == b"PK":
        print("Format: ZIP-Container (komprimierte GAEB-Datei)")
        import io
        import zipfile
        with zipfile.ZipFile(io.BytesIO(daten)) as z:
            for n in z.namelist():
                print(f"  - Inhalt: {n} ({z.getinfo(n).file_size} Bytes)")
        return
    kopf = daten[:512].decode("latin-1", errors="replace")
    if _sieht_aus_wie_xml(kopf):
        print("Format: GAEB XML")
        if b"\x00" in daten[:200]:
            print("  Codierung: UTF-16")
        try:
            root = ET.fromstring(daten)
        except ET.ParseError as exc:
            print(f"  XML-Fehler: {exc}")
            return
        from collections import Counter
        zaehler = Counter(_local(el.tag) for el in root.iter())
        print(f"  Wurzelelement: {_local(root.tag)}")
        for name in ("BoQ", "BoQBody", "BoQCtgy", "Divisn", "Itemlist",
                     "Itemlistline", "Dal", "Qty", "Qtyval", "EP", "TmDsc",
                     "Lbl", "Offer", "Prjgrp", "PrjInfo"):
            n = zaehler.get(name.lower())
            if n:
                print(f"  {name}: {n}x")
        haeufig = ", ".join(f"{k} ({v})" for k, v in zaehler.most_common(15))
        print(f"  Haeufigste Elemente: {haeufig}")
    elif kopf.lstrip().startswith("#begin["):
        print("Format: GAEB-Klartext (#begin[...]/[end])")
        from collections import Counter
        text = daten.decode("utf-16" if b"\x00" in daten[:200] else "latin-1", errors="replace")
        tags = Counter(re.findall(r"#?\[([^\]\[]+)\]", text))
        top = ", ".join(f"{k} ({v})" for k, v in tags.most_common(30))
        print(f"  Elemente: {top}")
        for zeile in text.splitlines()[:8]:
            print(f"  | {zeile[:80]}")
    else:
        print("Format: GAEB 2000 (ASCII)")
        if b"\x00" in daten[:200]:
            print("  Codierung: UTF-16")
        from collections import Counter
        satzarten = Counter(
            zeile[:2]
            for zeile in daten.decode("latin-1", errors="replace").splitlines()
            if zeile[:2].strip().isdigit()
        )
        print(f"  Satzarten: {dict(sorted(satzarten.items()))}")
        zeilen = daten.decode("latin-1", errors="replace").splitlines()
        for zeile in zeilen[:5]:
            print(f"  | {zeile[:80]}")


def main(argv: Iterable[str] | None = None) -> int:
    interaktiv = False
    if argv is None:
        argv = sys.argv[1:]
        if not argv:
            auswahl = _datei_dialog()
            if not auswahl:
                print("Keine Datei ausgewählt.")
                return 1
            argv = [auswahl]
            interaktiv = True

    parser = argparse.ArgumentParser(
        prog="gaeb2excel",
        description="GAEB-Dateien (GAEB 2000 und GAEB XML) nach Excel (.xlsx) konvertieren.",
    )
    parser.add_argument("eingabe", type=Path,
                        help="GAEB-Datei oder Ordner mit GAEB-Dateien")
    parser.add_argument("-o", "--output", type=Path, default=None,
                        help="Ziel-XLSX (bei Ordner-Eingabe: Zielordner, Standard 'xlsx')")
    parser.add_argument("--pruefen", action="store_true",
                        help="Datei analysieren (Format, Struktur), ohne Excel zu schreiben")
    args = parser.parse_args(list(argv) if argv is not None else None)

    eingabe = args.eingabe
    if not eingabe.exists():
        print(f"Eingabe nicht gefunden: {eingabe}", file=sys.stderr)
        return 1

    if eingabe.is_dir():
        ziel_ordner = args.output or Path("xlsx")
        return _batch(eingabe, ziel_ordner)

    if not _ist_gaeb_datei(eingabe):
        print(f"'{eingabe}' sieht nicht nach einer GAEB-Datei aus.", file=sys.stderr)
        _diagnose(eingabe)
        if interaktiv:
            _warten_bei_doppelklick()
        return 1

    if args.pruefen:
        _diagnose(eingabe)
        return 0

    ziel = args.output
    if ziel is None or ziel.suffix != ".xlsx":
        ziel = eingabe.with_suffix(".xlsx")

    try:
        doc = parse_gaeb_datei(eingabe)
        schreibe_excel(doc, ziel)
    except Exception as exc:
        print(f"Konnte '{eingabe}' nicht verarbeiten: {exc}", file=sys.stderr)
        print("Hinweis: Mit 'gaeb2excel --pruefen DATEI' kannst du die Datei analysieren.", file=sys.stderr)
        if interaktiv:
            _warten_bei_doppelklick()
        return 1

    n = len([p for p in doc.positionen if p.typ == "Position"])
    if n == 0:
        print("WARNUNG: Keine Positionen gefunden - die Excel-Datei bleibt leer.", file=sys.stderr)
        print("Automatische Analyse der Datei:", file=sys.stderr)
        _diagnose(eingabe)
    print(f"Fertig: {ziel} ({n} Positionen, {len(doc.positionen)} Zeilen)")
    if interaktiv:
        _warten_bei_doppelklick()
    return 0


if __name__ == "__main__":
    sys.exit(main())
