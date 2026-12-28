# -*- coding: utf-8 -*-
"""
Zdjecia punktow (OBS_FOTO): po jednym zdjeciu na kazda z 5 minut punktu.

Zlecenie 242/262, punkt 7 (23/60, 19.12): aparat robil zdjecie co minute na :31, a
zdjecie szukane bylo do czasu WIERSZA multimetru (ze swoimi sekundami). Dwa wiersze
trafialy w to samo zdjecie, duplikat odpadal — w folderze punktu byly 4 zdjecia
(02:21, 02:22, 02:24, 02:26) zamiast 5.
"""

import datetime
import io
import os
import sys
import unittest
from contextlib import redirect_stdout
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import generuj_obserwacje as G
from wspolne import nowa_piaskownica

D = datetime.datetime


def indeks(czasy):
    idx = [(t, f"{t:%Y-%m-%d_%H.%M.%S}.jpg") for t in czasy]
    return idx, [t for t, _ in idx]


class TestZdjeciaMinut(unittest.TestCase):

    def test_zdjecie_z_kazdej_minuty(self):
        idx, czasy = indeks([D(2026, 12, 19, 2, m, 31) for m in range(19, 30)])
        cele = [D(2026, 12, 19, 2, m) for m in range(21, 26)]
        wynik = G._zdjecia_minut(idx, czasy, cele)
        self.assertEqual([dt.minute for dt, _s, _o in wynik], [21, 22, 23, 24, 25])
        self.assertEqual(len({s for _d, s, _o in wynik}), 5)

    def test_brak_zdjecia_w_minucie(self):
        """Minuta bez zdjecia: sasiednie zajete albo dalej niz tolerancja — brak, bez dubla."""
        idx, czasy = indeks([D(2026, 12, 19, 2, m, 31) for m in (20, 21, 22, 24, 25)])
        cele = [D(2026, 12, 19, 2, m) for m in range(21, 26)]
        wynik = G._zdjecia_minut(idx, czasy, cele)
        self.assertEqual([dt.minute if dt else None for dt, _s, _o in wynik], [21, 22, None, 24, 25])

    def test_zdjecie_z_sekundami_zero_bierze_najblizsze_wolne(self):
        idx, czasy = indeks([D(2026, 12, 19, 2, 20, 50), D(2026, 12, 19, 2, 22, 5)])
        wynik = G._zdjecia_minut(idx, czasy, [D(2026, 12, 19, 2, 21)])
        self.assertEqual(wynik[0][0], D(2026, 12, 19, 2, 20, 50))

    def test_poza_tolerancja_brak(self):
        idx, czasy = indeks([D(2026, 12, 19, 1, 0, 0)])
        wynik = G._zdjecia_minut(idx, czasy, [D(2026, 12, 19, 2, 21)])
        self.assertEqual(wynik, [(None, None, None)])


class TestKopiowanie(unittest.TestCase):
    """Wiersze multimetru jak w CC-04 (co ~40-80 s), zdjecia na :31 — 5 plikow."""

    def test_piec_zdjec(self):
        folder = nowa_piaskownica("foto_punktow")
        zrodlo = os.path.join(folder, "zrodlo")
        os.makedirs(zrodlo)
        for m in range(8, 20):
            open(os.path.join(zrodlo, f"2026-12-19_02.{m:02d}.31.jpg"), "wb").close()
        # Jak w obserwacji: wiersz najblizszy pelnej minucie (punkt 4 zlecenia 242/262).
        czasy_wierszy = ["2026-12-19 02:12:06", "2026-12-19 02:13:17", "2026-12-19 02:13:52",
                         "2026-12-19 02:15:05", "2026-12-19 02:16:15"]
        rows = [[c, "23.0", "60.0"] for c in czasy_wierszy]
        cel = os.path.join(folder, "foto")
        with mock.patch.object(G, "FOTO_ZRODLO", zrodlo), mock.patch.object(G, "FOTO_FOLDER", cel), \
                redirect_stdout(io.StringIO()):
            G.kopiuj_foto_punktow([([0, 1, 2, 3, 4], None)], rows)
        pliki = sorted(os.listdir(os.path.join(cel, os.listdir(cel)[0])))
        self.assertEqual(pliki, [f"2026-12-19_02.{m}.31.jpg" for m in (12, 13, 14, 15, 16)])


if __name__ == "__main__":
    unittest.main(verbosity=2)
