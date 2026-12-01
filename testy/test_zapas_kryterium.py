# -*- coding: utf-8 -*-
"""
Zapas ponad najstabilniejsze okno (zlecenie 232, punkt 37 °C / 65 %):

    12:15-12:29  30 % kryterium   <- najstabilniej
    ...          40 % ... 60 %
    14:02        zmiana nastawy

Przyrzady dochodza do nastaw wolniej niz komora. Z okien spelniajacych kryterium,
ktorych najgorszy rozrzut (w oknie i OBS_SPOKOJ_PO po nim) miesci sie w najlepszy +
OBS_ZAPAS_STAB (20 % kryterium) albo jest spokojny (OBS_SPOKOJNE_OKNO, 50 %), bierzemy NAJPOZNIEJSZE; najstabilniejsze zostaje jasno
zaznaczone jako alternatywa (bez pogrubienia, nie do protokolu).
"""

import datetime
import io
import os
import sys
import unittest
from contextlib import redirect_stdout
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl

import generuj_obserwacje as G

POCZATEK = datetime.datetime(2026, 10, 29, 12, 0)


def punkt(k_wg_minuty):
    """Punkt z odczytem co minute; K (score) zalezy od minuty."""
    dane = [(POCZATEK + datetime.timedelta(minutes=i), 37.4, 65.0, k, k)
            for i, k in enumerate(k_wg_minuty)]
    return dane, list(range(len(dane)))


# Ulamek kryterium: 12:00-12:14 45 % | 12:15-12:29 30 % | 12:30-13:39 40 % | 13:40-14:01 60 %
K_232 = [0.45] * 15 + [0.30] * 15 + [0.40] * 70 + [0.60] * 22


def wybor(dane, valid, zapas, alternatywa=None, spokojne=0):
    with mock.patch.object(G, "ZAPAS_STABILNOSCI_PROC", zapas), \
            mock.patch.object(G, "SPOKOJNE_OKNO_PROC", spokojne), redirect_stdout(io.StringIO()):
        w = G._find_best_minute_reps(dane, valid, 0, len(dane), lambda i: dane[i][3],
                                     alternatywa=alternatywa)
    return [dane[i][0].strftime("%H:%M") for i in w]


class TestWyborOkna(unittest.TestCase):

    def test_najpozniejsze_w_zapasie(self):
        dane, valid = punkt(K_232)
        alt = []
        # Okna z 40 % (<= 30 + 20) tak pozno, zeby 7 min po nich nie bylo jeszcze 60 %.
        w = wybor(dane, valid, 20, alt)
        self.assertEqual(w, ["13:28", "13:29", "13:30", "13:31", "13:32"])
        self.assertEqual(len(alt), 1)
        najlepsza, okno, wybrana = alt[0]
        self.assertAlmostEqual(najlepsza, 0.30)
        self.assertEqual(dane[okno[0]][0].strftime("%H:%M"), "12:18")
        self.assertLessEqual(wybrana, 0.30 + 0.20 + 1e-9)

    def test_zapas_zero_jak_dawniej(self):
        dane, valid = punkt(K_232)
        alt = []
        self.assertEqual(wybor(dane, valid, 0, alt)[0], "12:18")
        self.assertEqual(alt, [])

    def test_poza_zapasem_nie_brane(self):
        dane, valid = punkt([0.10] * 12 + [0.60] * 30)
        self.assertEqual(wybor(dane, valid, 20)[0], "12:00")

    def test_spokojne_okno_pozniejsze_mimo_lepszego_wczesniej(self):
        """243, 25 °C / 25,5 %: 22 % o 02:50, a o 03:34 jeszcze dobre 45 % — dane z konca."""
        dane, valid = punkt([0.10] * 20 + [0.45] * 30)
        self.assertEqual(wybor(dane, valid, 20)[0], "12:08")
        self.assertEqual(wybor(dane, valid, 20, spokojne=50)[-1], "12:44")

    def test_odstep_od_konca_nadal_dziala(self):
        dane, valid = punkt([0.06] * 30)
        w = wybor(dane, valid, 20)
        self.assertLessEqual(datetime.datetime.strptime(w[-1], "%H:%M").minute,
                             29 - int(G.ODSTEP_OD_KONCA_PUNKTU.total_seconds() // 60))

    def test_wybrane_minuty_kolejne(self):
        dane, valid = punkt(K_232)
        w = [datetime.datetime.strptime(x, "%H:%M") for x in wybor(dane, valid, 20)]
        self.assertEqual({(b - a).seconds for a, b in zip(w, w[1:])}, {60})


class TestWybierzOkno(unittest.TestCase):

    def test_remis_pozniejsze(self):
        self.assertEqual(G._wybierz_okno([(0.1, [1]), (0.1, [2])], 0.0), [2])

    def test_brak_kandydatow(self):
        self.assertIsNone(G._wybierz_okno([], 0.05))

    def test_alternatywa_tylko_gdy_rozne(self):
        alt = []
        G._wybierz_okno([(0.06, [1]), (0.20, [2])], 0.05, alt)
        self.assertEqual(alt, [])


class TestOznaczenieAlternatywy(unittest.TestCase):

    def test_jasno_bez_pogrubienia_i_bez_dopisku(self):
        ws = openpyxl.Workbook().active
        for r in range(1, 12):
            for c in range(1, 4):
                ws.cell(r, c).value = r
        with mock.patch.object(G, "ZAPAS_STABILNOSCI_PROC", 20.0), redirect_stdout(io.StringIO()) as log:
            G._oznacz_alternatywe(ws, (0.06, [3, 4, 5, 6, 7], 0.195), 3)
        for r in range(5, 10):
            self.assertEqual(ws.cell(r, 1).fill.fgColor.rgb[-6:], "E2EFDA")
            self.assertFalse(ws.cell(r, 1).font.bold)
        self.assertEqual(ws.max_column, 3)          # sam kolor, bez dopisku obok
        self.assertIn("6%", log.getvalue())         # procenty kryterium tylko w logu


if __name__ == "__main__":
    unittest.main(verbosity=2)
