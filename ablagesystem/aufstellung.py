"""Liest die wöchentliche Debitoren-/Kreditorenaufstellung (Excel) ein.

Prototyp für das Ablagesystem Baum Gartenbau. Erwartet das Layout der Datei
"Debitoren-Kreditorenaufstellung _KWxx.xlsx" mit den Blättern "Baum" und
"Baum BV". Die Werte kommen aus den gespeicherten Excel-Ergebnissen; die
Summenzeilen werden daraus nachgerechnet und dagegen geprüft.

Aufruf:  python -m ablagesystem.aufstellung <datei.xlsx>
"""

from __future__ import annotations

import datetime as dt
import sys
from dataclasses import dataclass, field

import openpyxl

BLATT_BAUM = "Baum"
BLATT_BV = "Baum BV"

# Summenzellen im Blatt "Baum" (Adresse -> Bedeutung) und im Blatt "Baum BV"
SUMMEN_BAUM = {
    "C16": ("Einzug: Summe Betrag", "einzug", "betrag"),
    "E16": ("Einzug: Summe Endbetrag", "einzug", "endbetrag"),
    "C40": ("Überw.: Summe Betrag", "ueberw", "betrag"),
    "E40": ("Überw.: Summe Endbetrag", "ueberw", "endbetrag"),
    "H20": ("Gutschriften: Summe Endbetrag", "gutschrift", "endbetrag"),
    "D57": ("Offene Ausgangsrechnungen: Summe", "ausgang", "betrag"),
}
SUMMEN_BV = {
    "C13": ("BV Summe Betrag", "eingang", "betrag"),
    "E13": ("BV Summe Endbetrag", "eingang", "endbetrag"),
}


@dataclass
class Posten:
    blatt: str
    zeile: int
    partner: str
    datum: dt.date | None
    betrag: float
    skonto: float
    endbetrag: float
    art: str  # "Einzug", "überw.", "Gutschrift", "Ausgang", "unbekannt"


@dataclass
class Pruefung:
    bezeichnung: str
    gespeichert: float | None
    nachgerechnet: float

    @property
    def ok(self) -> bool:
        return self.gespeichert is not None and abs(self.gespeichert - self.nachgerechnet) < 0.005


@dataclass
class Aufstellung:
    datei: str
    posten: list[Posten] = field(default_factory=list)
    pruefungen: list[Pruefung] = field(default_factory=list)

    def alle_ok(self) -> bool:
        return all(p.ok for p in self.pruefungen)

    def summe(self, art: str, feld: str) -> float:
        return round(sum(getattr(p, feld) for p in self.posten if p.art == art), 2)


def _zahl(wert) -> float | None:
    return float(wert) if isinstance(wert, (int, float)) and not isinstance(wert, bool) else None


def _datum(wert) -> dt.date | None:
    if isinstance(wert, dt.datetime):
        return wert.date()
    return wert if isinstance(wert, dt.date) else None


def _text(wert) -> str | None:
    return wert.strip() if isinstance(wert, str) and wert.strip() else None


def _zeile_mit(ws, spalte: int, text: str) -> int | None:
    for zeile in range(1, ws.max_row + 1):
        if _text(ws.cell(zeile, spalte).value) == text:
            return zeile
    return None


def _posten_aus_blatt(ws, blatt: str, start: int, ende: int) -> list[Posten]:
    """Zahlungszeilen (Partner + Datum + Betrag) zwischen start und ende."""
    posten = []
    for zeile in range(start, ende + 1):
        partner = _text(ws.cell(zeile, 1).value)
        datum = _datum(ws.cell(zeile, 2).value)
        betrag = _zahl(ws.cell(zeile, 3).value)
        if partner is None or datum is None or betrag is None:
            continue
        skonto = _zahl(ws.cell(zeile, 4).value) or 0.0
        endbetrag = _zahl(ws.cell(zeile, 5).value)
        if endbetrag is None:  # kein gespeicherter Wert: aus Betrag und Skonto rechnen
            endbetrag = betrag - skonto
        if betrag < 0:
            art = "Gutschrift"
        else:
            art = _text(ws.cell(zeile, 6).value) or "unbekannt"
        posten.append(Posten(blatt, zeile, partner, datum, betrag, skonto, endbetrag, art))
    return posten


def _ausgang(ws, start: int) -> list[Posten]:
    """Offene Ausgangsrechnungen: Name in A, Datum in B, Betrag in D."""
    posten = []
    for zeile in range(start + 1, ws.max_row + 1):
        partner = _text(ws.cell(zeile, 1).value)
        betrag = _zahl(ws.cell(zeile, 4).value)
        if partner is None and betrag is not None:
            break  # Summenzeile
        if partner is None or betrag is None:
            continue
        datum = _datum(ws.cell(zeile, 2).value)
        posten.append(Posten(BLATT_BAUM, zeile, partner, datum, betrag, 0.0, betrag, "Ausgang"))
    return posten


def _eingang_bv(ws, start: int) -> list[Posten]:
    """Blatt "Baum BV": Eingangsrechnungen, Art in Spalte G."""
    posten = []
    for zeile in range(start + 1, ws.max_row + 1):
        partner = _text(ws.cell(zeile, 1).value)
        betrag = _zahl(ws.cell(zeile, 3).value)
        if partner is None and betrag is not None:
            break  # Summenzeile
        if partner is None or betrag is None:
            continue
        datum = _datum(ws.cell(zeile, 2).value)
        skonto = _zahl(ws.cell(zeile, 4).value) or 0.0
        endbetrag = _zahl(ws.cell(zeile, 5).value)
        if endbetrag is None:
            endbetrag = betrag - skonto
        art = _text(ws.cell(zeile, 7).value) or "unbekannt"
        posten.append(Posten(BLATT_BV, zeile, partner, datum, betrag, skonto, endbetrag, art))
    return posten


_ART_FUER_KATEGORIE = {
    "einzug": "Einzug",
    "ueberw": "überw.",
    "gutschrift": "Gutschrift",
    "ausgang": "Ausgang",
}


def _pruefe(ws, summen: dict, posten: list[Posten], aufst: Aufstellung) -> None:
    """Vergleicht jede gespeicherte Summenzelle mit der Summe der Einzelposten."""
    for adresse, (bezeichnung, kategorie, feld) in summen.items():
        gespeichert = _zahl(ws[adresse].value)
        if kategorie in _ART_FUER_KATEGORIE:
            auswahl = [p for p in posten if p.art == _ART_FUER_KATEGORIE[kategorie]]
        else:  # Blatt "Baum BV": alle Posten des Blatts
            auswahl = posten
        nachgerechnet = round(sum(getattr(p, feld) for p in auswahl), 2)
        aufst.pruefungen.append(
            Pruefung(f"{bezeichnung} ({ws.title}!{adresse})", gespeichert, nachgerechnet)
        )


def lese_aufstellung(pfad: str) -> Aufstellung:
    wb = openpyxl.load_workbook(pfad, data_only=True)
    aufst = Aufstellung(datei=pfad)

    ws = wb[BLATT_BAUM]
    z_eingang = _zeile_mit(ws, 2, "Eingang")          # Kopfzeile Zahlungen (B8)
    z_auszahlung = _zeile_mit(ws, 2, "Auszahlung am")  # Ende des Zahlungsblocks (B45)
    if z_eingang is None or z_auszahlung is None:
        raise ValueError("Blatt 'Baum': Kopf- oder Endzeile des Zahlungsblocks nicht gefunden")
    z_ausgang = _zeile_mit(ws, 1, "Aufstellung offene Ausgangsrechnung")
    if z_ausgang is None:
        raise ValueError("Blatt 'Baum': Überschrift 'Aufstellung offene Ausgangsrechnung' fehlt")

    zahlungen = _posten_aus_blatt(ws, BLATT_BAUM, z_eingang + 1, z_auszahlung - 1)
    ausgang = _ausgang(ws, z_ausgang)
    aufst.posten += zahlungen + ausgang
    _pruefe(ws, SUMMEN_BAUM, zahlungen + ausgang, aufst)

    # Gesamt Zahlungen (E42) = Endbetrag überw. (E40) + Endbetrag Einzug (E16)
    e42 = _zahl(ws["E42"].value)
    e40 = _zahl(ws["E40"].value)
    e16 = _zahl(ws["E16"].value)
    if None not in (e42, e40, e16):
        aufst.pruefungen.append(
            Pruefung("Gesamt Zahlungen (Baum!E42 = E40 + E16)", e42, round(e40 + e16, 2))
        )
    else:
        aufst.pruefungen.append(Pruefung("Gesamt Zahlungen (Baum!E42)", e42, 0.0))

    if BLATT_BV in wb.sheetnames:
        ws_bv = wb[BLATT_BV]
        z_bv = _zeile_mit(ws_bv, 1, "Aufstellung offene Eingangsrechnung")
        if z_bv is None:
            raise ValueError("Blatt 'Baum BV': Überschrift 'Aufstellung offene Eingangsrechnung' fehlt")
        bv = _eingang_bv(ws_bv, z_bv)
        aufst.posten += bv
        _pruefe(ws_bv, SUMMEN_BV, bv, aufst)

    return aufst


def _zusammenfassung(aufst: Aufstellung) -> str:
    zeilen = [f"Datei: {aufst.datei}", f"Posten gelesen: {len(aufst.posten)}"]
    for art in ("Einzug", "überw.", "Gutschrift", "Ausgang", "unbekannt"):
        n = sum(1 for p in aufst.posten if p.art == art)
        if n:
            zeilen.append(f"  {art:<12} {n:>3} Posten")
    zeilen.append("Prüfung gegen gespeicherte Summen:")
    for p in aufst.pruefungen:
        status = "OK" if p.ok else "ABWEICHUNG"
        gesp = "fehlt" if p.gespeichert is None else f"{p.gespeichert:,.2f}"
        zeilen.append(f"  [{status}] {p.bezeichnung}: gespeichert {gesp}, nachgerechnet {p.nachgerechnet:,.2f}")
    zeilen.append("Ergebnis: " + ("alle Summen stimmen" if aufst.alle_ok() else "Abweichungen prüfen"))
    return "\n".join(zeilen)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("Aufruf: python -m ablagesystem.aufstellung <datei.xlsx>", file=sys.stderr)
        sys.exit(2)
    print(_zusammenfassung(lese_aufstellung(sys.argv[1])))
