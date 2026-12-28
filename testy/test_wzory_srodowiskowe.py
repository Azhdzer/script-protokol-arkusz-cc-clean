# -*- coding: utf-8 -*-
"""
Warunki srodowiskowe w swiadectwie: arkusz 'Srodowiskowe' w Wzory.xls.

Wzory.xls z 16.12.2026: arkusz chroniony (komorki wejsciowe odblokowane), a caly blok obliczen przesuniety o 18 wierszy
w dol (dane od B133 zamiast B115, wyniki L155/N155 zamiast L137/N137). Stale adresy
konczyly sie bledem (arkusz chroniony, potem 'scalona komorka') i swiadectwa 242/264
dostaly 'Temperatura otoczenia: (— ÷ —) °C'. Adresy szukamy teraz po etykietach.
"""

import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import generuj_arkusze as A
from wspolne import KORZEN


def arkusz(przesuniecie):
    """Wiersze A1:P400 z etykietami bloku obliczen przesunietymi o `przesuniecie`."""
    w = [[None] * 16 for _ in range(400)]

    def wpisz(adres_wiersz, kol, v):
        w[adres_wiersz - 1 + przesuniecie][kol] = v
    wpisz(111, 1, "DANE Z POMIARÓW")
    wpisz(113, 1, "t")
    wpisz(114, 1, "°C")
    wpisz(116, 5, "POMIESZCZENIE:")
    wpisz(117, 5, "POMIARY:")
    wpisz(137, 6, "Temperatura otoczenia:")
    wpisz(138, 6, "Wilgotność:")
    return w


class TestUklad(unittest.TestCase):

    def test_dawny_uklad(self):
        u = A.uklad_srodowiskowe(arkusz(0))
        self.assertEqual({k: v for k, v in u.items() if k != "z_etykiet"},
                         {k: v for k, v in A.UKLAD_SROD_DAWNY.items() if k != "z_etykiet"})

    def test_uklad_z_16_12(self):
        self.assertEqual(A.uklad_srodowiskowe(arkusz(18)),
                         {"wiersz_danych": 133, "pom": "G134", "model": "G135",
                          "t_min": "L155", "t_max": "N155", "rh_min": "L156", "rh_max": "N156",
                          "z_etykiet": True})

    def test_bez_etykiet_dawne_adresy(self):
        self.assertEqual(A.uklad_srodowiskowe([[None] * 16] * 50), A.UKLAD_SROD_DAWNY)
        self.assertEqual(A.uklad_srodowiskowe(None), A.UKLAD_SROD_DAWNY)


WZORY = os.path.join(KORZEN, "Wzory.xls")


@unittest.skipUnless(os.path.exists(WZORY), "brak Wzory.xls")
class TestPrawdziweWzory(unittest.TestCase):

    def test_etykiety_znalezione(self):
        try:
            import xlrd
        except ImportError:
            self.skipTest("brak xlrd")
        s = xlrd.open_workbook(WZORY).sheet_by_name("Środowiskowe")
        w = [[s.cell_value(r, c) if c < s.row_len(r) else None for c in range(16)]
             for r in range(min(400, s.nrows))]
        u = A.uklad_srodowiskowe(w)
        self.assertTrue(u["z_etykiet"])
        r = u["wiersz_danych"]
        self.assertEqual(str(s.cell_value(r - 2, 1)).strip(), "°C")


if __name__ == "__main__":
    unittest.main(verbosity=2)
