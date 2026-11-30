# -*- coding: utf-8 -*-
"""
Zerwanie stabilnosci PRZED zmiana nastawy (zlecenie 243, 12.11, punkt 25 °C / 94 %).

Komora uciekla o 14:10 (25 -> 27,8 °C, RH 94 -> 80 %), zmiana nastawy byla dopiero o
14:28. Rozrzuty 15-minutowe patrza tylko wstecz, wiec o 14:10 miescily sie jeszcze
w kryterium, a regula 'najpozniejsze okno w zapasie' wybierala 14:06-14:10 — u wszystkich
przyrzadow wilgotnosc juz tam rosla (95,5 -> 97,2). Liczby ponizej zmyslone, ksztalt jak w 243.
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

T0 = datetime.datetime(2026, 11, 12, 13, 30)


def punkt(k, l=None, t=25.0, rh=94.0):
    """Wiersze CC co minute: K (rozrzut punktu rosy) i L (rozrzut temperatury) wg minuty."""
    l = l or [0.02] * len(k)
    return [(T0 + datetime.timedelta(minutes=i), t, rh, k[i], l[i], t, rh) for i in range(len(k))]


# 13:30-14:06 spokojnie, 14:07-14:10 lekko rosnie, od 14:11 kryterium L niespelnione.
K_243 = [0.03] * 37 + [0.04, 0.05, 0.05, 0.05] + [0.2, 0.4, 0.6] + [1.97] * 15
L_243 = [0.02] * 37 + [0.04, 0.05, 0.05, 0.09] + [0.2, 0.3, 0.4] + [0.5] * 15


def segment(dane, **kw):
    ws = openpyxl.Workbook().active
    for c in range(1, 13):
        ws.cell(1, c).value = "x"
    b = io.StringIO()
    with redirect_stdout(b):
        reps, powod = G._process_segment(ws, dane, 0, len(dane), 1, "CC", **kw)
    return reps, powod, b.getvalue()


def godz(dane, reps):
    return [dane[i][0].strftime("%H:%M") for i in reps]


class TestZerwaniePrzedZmianaNastawy(unittest.TestCase):

    def test_okno_przed_ucieczka_komory(self):
        dane = punkt(K_243, L_243)
        reps, powod, log = segment(dane)
        self.assertIsNone(powod)
        # 7 min po oknie (do 14:09) najwyzej 50 % kryterium; o 14:10 rozrzut to juz 90 %.
        self.assertEqual(godz(dane, reps), ["13:58", "13:59", "14:00", "14:01", "14:02"])
        self.assertIn("traci stabilnosc o 14:11", log)

    def test_bez_spokoju_wraca_stary_blad(self):
        dane = punkt(K_243, L_243)
        with mock.patch.object(G, "SPOKOJ_PO_OKNIE", datetime.timedelta(0)), \
                mock.patch.object(G, "SPOKOJNE_OKNO_PROC", 100.0):
            self.assertEqual(godz(dane, segment(dane)[0])[-1], "14:10")

    def test_bez_zerwania_najpozniejsze_okno(self):
        dane = punkt([0.05] * 60)
        self.assertEqual(godz(dane, segment(dane)[0])[-1], "14:24")     # 5 min od konca

    def test_powrot_stabilnosci_po_zaburzeniu(self):
        """Zaburzenie w srodku punktu, potem komora znowu stoi — bierzemy dane z konca."""
        dane = punkt([0.03] * 20 + [1.5] * 20 + [0.05] * 40)
        self.assertEqual(godz(dane, segment(dane)[0])[-1], "14:44")

    def test_rozrzut_temperatury_tez_wazy_w_punkcie_rh(self):
        """K najmniejsze na koncu, ale L tuz pod granica — wygrywa okno spokojne w obu."""
        dane = punkt([0.06] * 30 + [0.02] * 30, [0.01] * 30 + [0.095] * 30)
        self.assertLess(godz(dane, segment(dane)[0])[-1], "14:00")

    def test_punkt_tylko_temperaturowy(self):
        dane = punkt([None] * 60, [0.02] * 40 + [0.05, 0.08] + [0.3] * 18, rh=0.0)
        self.assertLessEqual(godz(dane, segment(dane)[0])[-1], "14:05")

    def test_brak_spokojnego_okna_bierze_najspokojniejsze_z_uwaga(self):
        dane = punkt([0.6] * 20 + [0.05] * 8 + [0.6] * 20)
        reps, powod, log = segment(dane)
        self.assertIsNone(powod)
        self.assertEqual(len(reps), 5)
        self.assertIn("[UWAGA]", log)


class TestNiestabilnosc(unittest.TestCase):

    def test_najgorszy_z_kryteriow(self):
        w = punkt([0.09], [0.08])[0]                 # K 0,09/0,45 = 20 %, L 0,08/0,1 = 80 %
        self.assertAlmostEqual(G._niestabilnosc(w, [4], False), 0.8)
        self.assertAlmostEqual(G._niestabilnosc(punkt([0.36], [0.02])[0], [4], False), 0.8)

    def test_brak_danych(self):
        self.assertIsNone(G._niestabilnosc(punkt([None])[0], [4], False))
        self.assertAlmostEqual(G._niestabilnosc(punkt([None])[0], [4], True), 0.2)
        self.assertIsNone(G._niestabilnosc(punkt([0.1], [None])[0], [4], True))

    def test_nan_z_zerwanego_kanalu_to_brak_danych(self):
        """'NaN' w TXT (nan > 0,1 = False) przechodzil kryterium i wywracal wybor okna."""
        for t in ("NaN", "nan", "inf", "brak", ""):
            self.assertIsNone(G._s_to_float(t), t)
        self.assertEqual(G._s_to_float("0,05"), 0.05)


if __name__ == "__main__":
    unittest.main(verbosity=2)
