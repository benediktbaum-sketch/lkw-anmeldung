"""Tests für den Leser der Debitoren-/Kreditorenaufstellung.

Die Tests bauen eigene, kleine Excel-Dateien mit erfundenen Namen und Beträgen.
Die echte Aufstellung wird nur geprüft, wenn der Pfad in der Umgebungsvariable
AUFSTELLUNG_BEISPIEL steht. Geschäftsdaten gehören nicht ins Repository.

Lauf:  python -m unittest ablagesystem.test_aufstellung -v
"""

import datetime as dt
import os
import tempfile
import unittest

import openpyxl

from ablagesystem.aufstellung import lese_aufstellung


def _schreibe_testdatei(pfad: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Baum"
    ws["B8"] = "Eingang"
    ws["D8"] = "Skonto\nBetrag"
    # Einzug
    ws["A9"], ws["B9"], ws["C9"], ws["D9"], ws["E9"], ws["F9"] = (
        "Lieferant A E1-26", dt.datetime(2026, 11, 30), 100.0, 0, 100.0, "Einzug")
    ws["A10"], ws["B10"], ws["C10"], ws["D10"], ws["E10"], ws["F10"] = (
        "Lieferant B E2-26", dt.datetime(2026, 12, 1), 50.0, 0, 50.0, "Einzug")
    ws["C16"], ws["E16"] = 150.0, 150.0
    # Gutschrift (negativer Betrag, ohne Art-Spalte)
    ws["A17"], ws["B17"], ws["C17"], ws["E17"] = "Firma G GS", dt.datetime(2026, 12, 7), -20.0, -20.0
    ws["H20"] = -20.0
    # überweisung mit 2 % Skonto
    ws["A21"], ws["B21"], ws["C21"], ws["D21"], ws["E21"], ws["F21"] = (
        "Kunde C E3-26", dt.datetime(2026, 12, 2), 1000.0, 20.0, 980.0, "überw.")
    ws["C40"], ws["E40"] = 1000.0, 980.0
    ws["E42"] = 1130.0  # E40 + E16
    # Ausgang
    ws["A51"] = "Aufstellung offene Ausgangsrechnung"
    ws["A52"], ws["B52"], ws["D52"] = "Kunde D RgNr.1", dt.datetime(2026, 12, 3), 300.0
    ws["A53"], ws["B53"], ws["D53"] = "Kunde E RgNr.2", dt.datetime(2026, 12, 4), 200.0
    ws["D57"] = 500.0
    ws["B45"] = "Auszahlung am"

    bv = wb.create_sheet("Baum BV")
    bv["A6"] = "Aufstellung offene Eingangsrechnung"
    bv["A7"], bv["B7"], bv["C7"], bv["E7"], bv["G7"] = (
        "Niederl. Stelle X", dt.datetime(2026, 12, 2), 54.17, 54.17, "überw.")
    bv["C13"], bv["E13"] = 54.17, 54.17
    wb.save(pfad)


class LeseAufstellungTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.pfad = os.path.join(self._tmp.name, "Testaufstellung.xlsx")
        _schreibe_testdatei(self.pfad)

    def tearDown(self):
        self._tmp.cleanup()

    def test_zeilen_und_arten(self):
        a = lese_aufstellung(self.pfad)
        arten = sorted((p.blatt, p.zeile, p.art) for p in a.posten)
        self.assertIn(("Baum", 9, "Einzug"), arten)
        self.assertIn(("Baum", 10, "Einzug"), arten)
        self.assertIn(("Baum", 17, "Gutschrift"), arten)
        self.assertIn(("Baum", 21, "überw."), arten)
        self.assertIn(("Baum", 52, "Ausgang"), arten)
        self.assertIn(("Baum", 53, "Ausgang"), arten)
        self.assertIn(("Baum BV", 7, "überw."), arten)

    def test_summen_stimmen(self):
        a = lese_aufstellung(self.pfad)
        self.assertTrue(a.alle_ok(), [(p.bezeichnung, p.gespeichert, p.nachgerechnet) for p in a.pruefungen if not p.ok])

    def test_abweichung_wird_erkannt(self):
        wb = openpyxl.load_workbook(self.pfad)
        wb["Baum"]["C16"] = 151.0  # falsche gespeicherte Summe
        wb.save(self.pfad)
        a = lese_aufstellung(self.pfad)
        self.assertFalse(a.alle_ok())
        falsch = [p for p in a.pruefungen if not p.ok]
        self.assertTrue(any("C16" in p.bezeichnung for p in falsch))

    def test_skonto_und_endbetrag(self):
        a = lese_aufstellung(self.pfad)
        ueberw = [p for p in a.posten if p.art == "überw."]
        self.assertEqual(len(ueberw), 2)  # Baum-Zeile 21 und BV-Zeile 7
        zeile21 = next(p for p in ueberw if p.zeile == 21)
        self.assertEqual(zeile21.skonto, 20.0)
        self.assertEqual(zeile21.endbetrag, 980.0)

    def test_gutschrift_ist_negativ(self):
        a = lese_aufstellung(self.pfad)
        gs = next(p for p in a.posten if p.art == "Gutschrift")
        self.assertLess(gs.betrag, 0)


@unittest.skipUnless(os.environ.get("AUFSTELLUNG_BEISPIEL"), "AUFSTELLUNG_BEISPIEL nicht gesetzt")
class EchteAufstellungTest(unittest.TestCase):
    def test_echte_kw_datei_stimmt(self):
        a = lese_aufstellung(os.environ["AUFSTELLUNG_BEISPIEL"])
        self.assertTrue(a.alle_ok(), [(p.bezeichnung, p.gespeichert, p.nachgerechnet) for p in a.pruefungen if not p.ok])


if __name__ == "__main__":
    unittest.main()
