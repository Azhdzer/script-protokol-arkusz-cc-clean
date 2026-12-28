# -*- coding: utf-8 -*-
"""
Krok 2, tryb WSZYSTKIE_PUNKTY: do protokolu ida wszystkie punkty wsadu, nie po jednym
na punkt z PZ. Zlecenie 242/262 (CC-04, 17-21.12) — zakres przejechany dwa razy:

    23/10, 23/30, 23/60, 23/84,5, 23/60 | suszenie 23/10 |
    23/15, 23/60, 23/84,5, 23/60 | suszenie 23/30 | 9,6/62, 35,3/59,5 | postoj 23/30

Protokol mial 6 z 11 punktow (po jednym na punkt z PZ), a przyrzady odczytywane ze
zdjec bywaja tylko w niektorych przejsciach. Suszenie jest zawsze zaraz po histerezie.
"""

import datetime
import io
import os
import sys
import unittest
from contextlib import redirect_stdout

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import generuj_obserwacje as G

NASTAWY = [(23.1, 10.0), (23.1, 30.0), (23.0, 60.0), (23.0, 84.5), (23.0, 60.0),
           (23.1, 10.0),                                   # suszenie po histerezie
           (23.1, 15.0), (23.0, 60.0), (23.0, 84.5), (23.0, 60.0),
           (23.0, 30.0),                                   # suszenie po histerezie
           (9.6, 62.0), (35.3, 59.5),
           (23.0, 30.0)]                                   # postoj na koncu pliku
SUSZENIE = {5, 10, 13}
PZ_242 = [(10.0, 60.0), (23.0, 30.0), (23.0, 60.0), (23.0, 85.0), (23.0, 60.0), (35.0, 60.0)]


def dane(nastawy=NASTAWY):
    """Krotki CC-04 (czas, Tz, RHz, K, L1..L4, Todcz, RHodcz): 10 wierszy na nastawe."""
    t0 = datetime.datetime(2026, 12, 17, 14, 0)
    wiersze, okna = [], []
    for n, (t, rh) in enumerate(nastawy):
        start = len(wiersze)
        for k in range(10):
            wiersze.append((t0 + datetime.timedelta(hours=n, minutes=k), t, rh, 0.1,
                            0.02, 0.02, 0.02, 0.02, t, rh))
        okna.append((start, len(wiersze)))
    return wiersze, okna


def cicho(f, *a, **kw):
    with redirect_stdout(io.StringIO()):
        return f(*a, **kw)


class TestSuszenie(unittest.TestCase):

    def test_tylko_po_histerezie_i_postoj(self):
        data, okna = dane()
        self.assertEqual(cicho(G._indeksy_suszenia, data, okna, powtorzenie_tylko_na_koncu=True),
                         SUSZENIE)

    def test_drugie_przejscie_to_punkty(self):
        """23/15 po suszeniu 23/10 nie jest 'po histerezie' — suszenie nie jest histereza."""
        data, okna = dane()
        self.assertNotIn(6, cicho(G._indeksy_suszenia, data, okna, powtorzenie_tylko_na_koncu=True))

    def test_tryb_dawny_bez_zmian(self):
        """Bez PZ (dawny tryb): powtorzona para w strefie suszenia tez jest suszeniem."""
        data, okna = dane([(23.0, 30.0), (23.0, 60.0), (23.0, 30.0), (23.0, 60.0)])
        self.assertEqual(cicho(G._indeksy_suszenia, data, okna), {2})

    def test_bez_histerezy_nic(self):
        data, okna = dane([(23.0, 30.0), (23.0, 60.0), (23.0, 85.0), (10.0, 60.0)])
        self.assertEqual(cicho(G._indeksy_suszenia, data, okna, powtorzenie_tylko_na_koncu=True),
                         set())


class TestWszystkieZPZ(unittest.TestCase):

    def setUp(self):
        self.data, self.okna = dane()
        self.wynik = cicho(G._okna_wszystkie_z_pz, self.data, self.okna, PZ_242, 8, 9)

    def test_jedenascie_punktow(self):
        self.assertEqual([self.okna.index(o) for o, _p in self.wynik],
                         [i for i in range(len(NASTAWY)) if i not in SUSZENIE])

    def test_punkty_z_pz_takze_w_powtorzeniach(self):
        punkty = {self.okna.index(o): p for o, p in self.wynik}
        self.assertEqual(punkty[2], (23.0, 60.0))
        self.assertEqual(punkty[7], (23.0, 60.0))
        self.assertEqual(punkty[3], (23.0, 85.0))
        self.assertEqual(punkty[8], (23.0, 85.0))
        self.assertEqual(punkty[11], (10.0, 60.0))

    def test_punkt_spoza_pz_dostaje_nastawe(self):
        """Przyrzad 242 nie zamowil 23/10 i 23/15 — jego odczyty beda tam szare."""
        punkty = {self.okna.index(o): p for o, p in self.wynik}
        self.assertEqual(punkty[0], (23.1, 10.0))
        self.assertEqual(punkty[6], (23.1, 15.0))
        self.assertNotIn(punkty[0], PZ_242)

    def test_punkt_z_pz_tylko_w_suszeniu_brany(self):
        """23/30 zamowione, a jedyny segment 23/30 to suszenie po histerezie — z ostrzezeniem."""
        data, okna = dane([(23.0, 60.0), (23.0, 85.0), (23.0, 60.0), (23.0, 30.0)])
        with redirect_stdout(io.StringIO()) as buf:
            wynik = G._okna_wszystkie_z_pz(data, okna, [(23.0, 30.0), (23.0, 60.0)], 8, 9)
        self.assertIn(okna[3], [o for o, _p in wynik])
        self.assertIn("suszenie", buf.getvalue())


class TestPrawdziwyPlik(unittest.TestCase):
    TXT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "242,262_LA_TH_2026-12-17 14.28.txt")

    @unittest.skipUnless(os.path.exists(TXT), "brak pliku TXT 242,262")
    def test_jedenascie_punktow(self):
        with redirect_stdout(io.StringIO()):
            _s, rows = G.parse_txt_cc04(self.TXT)[:2]
            data = G._prepare_data_cc04(rows)
            okna = G._find_all_analysis_windows(data, G.STABILIZACJA_MIN, 8, 9)
            wynik = G._okna_wszystkie_z_pz(data, okna, PZ_242, 8, 9)
        nastawy = [(data[o[0]][1], data[o[0]][2]) for o, _p in wynik]
        self.assertEqual(len(wynik), 11, nastawy)
        self.assertIn((23.1, 15.0), nastawy)
        self.assertEqual(nastawy.count((23.0, 60.0)), 4)


if __name__ == "__main__":
    unittest.main(verbosity=2)
