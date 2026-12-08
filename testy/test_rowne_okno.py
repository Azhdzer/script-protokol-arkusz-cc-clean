# -*- coding: utf-8 -*-
"""
Najrowniejszy wzorzec wsrod spokojnych okien (OBS_ROWNE_OKNO; zlecenie 243, 03.12, 25 °C / 92 %).

Trzy okna mialy ta sama ocene K/L (60 % kryterium), a regula 'najpozniejsze' brala
02:50-02:54 — ostatni wiersz byl juz na poczatku dolka: wilgotnosc wzorcowa 96,3..97,0 %RH,
minute wczesniej 96,7..96,9. K i L patrza 15 min wstecz, wiec dolka jeszcze nie widza.
Teraz ze spokojnych okien wygrywa najpozniejsze z tych, w ktorych wzorzec (jak na wykresie
punktu) jest najrowniejszy — z dokladnoscia do jednego kroku wskazania (OBS_ROWNE_TOL_RH 0,1 %RH,
OBS_ROWNE_TOL_T 0,01 °C), zeby szum ostatniej cyfry nie cofal okna. K i L dalej decyduja,
ktore okna sa dopuszczalne. Liczby ponizej zmyslone, ksztalt jak w 243.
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

T0 = datetime.datetime(2026, 12, 3, 14, 0)


def wiersze(rh_wz, k=None, l=None, t=25.0, rh=92.0, t_wz=None):
    """Plik CC co minute: kolumny A:L jak w TXT (I = %rh wzorca, J = tempCh001, K, L)."""
    n = len(rh_wz)
    k = k or [0.1] * n
    l = l or [0.02] * n
    t_wz = t_wz or [t] * n
    return [[(T0 + datetime.timedelta(minutes=i)).strftime("%Y-%m-%d %H:%M:%S"), str(t), str(rh),
             str(t), str(rh), "109.7", "21.3", str(t), str(rh_wz[i]), str(t_wz[i]),
             str(k[i]), str(l[i])] for i in range(n)]


def segment(rows, z_wzorcem=True):
    data = G._prepare_data(rows)
    ws = openpyxl.Workbook().active
    for c in range(1, 13):
        ws.cell(1, c).value = "x"
    b = io.StringIO()
    with redirect_stdout(b):
        reps, powod = G._process_segment(ws, data, 0, len(data), 1, "CC",
                                         wzorce=G._wzorce(rows) if z_wzorcem else None)
    return [data[i][0].strftime("%H:%M") for i in reps], powod, b.getvalue()


# 14:00-14:29; ostatnie dopuszczalne okno konczy sie o 14:24 (5 min od zmiany nastawy).
# O 14:24 wzorzec zaczyna dolek — K/L tego jeszcze nie widza.
DOLEK = [96.8] * 24 + [96.3, 96.5, 96.5, 96.6, 96.7, 96.8]


class TestRowneOkno(unittest.TestCase):

    def test_okno_przed_dolkiem_wzorca(self):
        godz, powod, log = segment(wiersze(DOLEK))
        self.assertIsNone(powod)
        self.assertEqual(godz, ["14:19", "14:20", "14:21", "14:22", "14:23"])
        self.assertIn("[Rownosc] okno 14:19–14:23: rozrzut wzorca w 5 wierszach 0;", log)
        self.assertIn("najpozniejsze spokojne 14:20–14:24 mialo 0.5", log)

    def test_jeden_krok_wskazania_nie_cofa_okna(self):
        # 22.11, 35 °C: 0,1 %RH w ostatnim oknie, 0,0 wczesniej — szum ostatniej cyfry.
        rh_wz = [96.8] * 23 + [96.9, 96.8, 96.8, 96.8, 96.8, 96.8, 96.8]
        godz, _p, log = segment(wiersze(rh_wz))
        self.assertEqual(godz[-1], "14:24")
        self.assertNotIn("[Rownosc]", log)
        with mock.patch.object(G, "ROWNE_TOL_RH", 0.0):
            self.assertEqual(segment(wiersze(rh_wz))[0][-1], "14:22")

    def test_w_granicy_tolerancji_najpozniejsze(self):
        # Najmniejszy rozrzut 0,0 (do 14:21), 0,1 w 14:19-14:23, 0,5 z dolkiem o 14:24:
        # wygrywa najpozniejsze z rozrzutem <= 0,1, a nie scisle najrowniejsze.
        rh_wz = [96.8] * 22 + [96.9, 96.8, 96.3, 96.5, 96.5, 96.6, 96.7, 96.8]
        self.assertEqual(segment(wiersze(rh_wz))[0][-1], "14:23")

    def test_wylaczone_najpozniejsze_jak_wczesniej(self):
        with mock.patch.object(G, "ROWNE_OKNO", False):
            godz, _p, log = segment(wiersze(DOLEK))
        self.assertEqual(godz[-1], "14:24")
        self.assertNotIn("[Rownosc]", log)

    def test_bez_wzorcow_najpozniejsze(self):
        self.assertEqual(segment(wiersze(DOLEK), z_wzorcem=False)[0][-1], "14:24")

    def test_brak_wskazan_wzorca_najpozniejsze(self):
        self.assertEqual(segment(wiersze(["brak"] * 30))[0][-1], "14:24")

    def test_remis_pozniejsze(self):
        # Rowny wzorzec w calym punkcie: jak wczesniej, najpozniejsze okno.
        godz, _p, log = segment(wiersze([96.8] * 30))
        self.assertEqual(godz[-1], "14:24")
        self.assertNotIn("[Rownosc]", log)

    def test_rowny_wzorzec_przy_zlym_k_nie_wygrywa(self):
        # Zlecenie 243, 03.12, 24,8 °C / 58 % (06:00): %rh rowne, ale K i L blisko granicy
        # (temperatura i punkt rosy plyna razem). Takie okno nie jest spokojne — zostaje
        # okno z K w normie, nawet z szumem wzorca.
        szum = [96.7, 96.9] * 15
        rh_wz = szum + [96.8] * 30
        k = [0.1] * 30 + [0.4] * 30           # 22 % -> 89 % kryterium 0,45
        godz, powod, _log = segment(wiersze(rh_wz, k=k))
        self.assertIsNone(powod)
        self.assertLess(godz[-1], "14:30")


# Zlecenie 244, 07.12, 23 °C / 7,5 %RH: fala wilgotnosci ~25 min, K ponad progiem 0,45 przez
# caly punkt (pomaranczowy). Na dnie fali K najgorsze (15 min wstecz widzi cale zejscie),
# a wzorzec stoi.
FALA = [12.8, 12.9, 13.0, 13.1, 13.1, 13.2, 13.1, 13.1, 13.0, 12.9, 12.8, 12.7, 12.6, 12.5,
        12.5, 12.4, 12.4, 12.4, 12.5, 12.6, 12.7, 12.8, 12.9, 13.0, 13.0, 13.1, 13.0, 12.9,
        12.8, 12.7]
K_FALA = [0.6] * 14 + [0.8] * 7 + [0.6] * 9


class TestPunktPomaranczowy(unittest.TestCase):

    def test_dno_fali_zamiast_najmniej_zlego_k(self):
        godz, powod, log = segment(wiersze(FALA, k=K_FALA, t=23.0, rh=7.5))
        self.assertIn("punkt niestabilny", powod)
        self.assertEqual(godz, ["14:15", "14:16", "14:17", "14:18", "14:19"])   # 12,4..12,6
        self.assertIn("[Rownosc] punkt pomaranczowy: okno 14:15–14:19", log)

    def test_wylaczone_najmniej_zle_k(self):
        with mock.patch.object(G, "ROWNE_OKNO", False):
            godz, powod, log = segment(wiersze(FALA, k=K_FALA, t=23.0, rh=7.5))
        self.assertIn("punkt niestabilny", powod)
        self.assertEqual(godz[-1], "14:06")
        self.assertNotIn("[Rownosc]", log)

    def test_komentarz_w_arkuszu(self):
        data = G._prepare_data(wiersze(FALA, k=K_FALA, t=23.0, rh=7.5))
        ws = openpyxl.Workbook().active
        for c in range(1, 13):
            ws.cell(1, c).value = "x"
        with redirect_stdout(io.StringIO()):
            G._process_segment(ws, data, 0, len(data), 1, "CC", wzorce=G._wzorce(
                wiersze(FALA, k=K_FALA, t=23.0, rh=7.5)))
        teksty = [c.value for r in ws.iter_rows() for c in r if isinstance(c.value, str)]
        self.assertTrue(any("Wybrano 5 wierszy z najrowniejszym wzorcem" in t for t in teksty))

    def test_okna_z_kryterium_maja_pierwszenstwo(self):
        # Punkt pomaranczowy z innego powodu (np. komora nie utrzymala nastawy): okna, w ktorych
        # K/L jest w normie, wygrywaja z rowniejszymi spoza kryterium.
        data = [(T0 + datetime.timedelta(minutes=i), 25.0, 50.0, 0.5 if i < 15 else 2.0, 0.02,
                 25.0, 50.0) for i in range(40)]
        r = lambda o: 0.3 if o[0] < 15 else 0.0
        with redirect_stdout(io.StringIO()):
            reps = G._find_best_minute_reps(data, list(range(40)), 0, 40, lambda i: data[i][3],
                                            rownosc=r, wg_rownosci=True)
        self.assertLess(reps[-1], 15)

    def test_punkt_tylko_temperatura_wg_pt100(self):
        # RH = 0: liczy sie temperatura wzorca; skok Pt100 o 14:24.
        t_wz = [25.003] * 24 + [25.04] + [25.003] * 5
        godz, _p, log = segment(wiersze(["brak"] * 30, rh=0.0, t_wz=t_wz))
        self.assertEqual(godz[-1], "14:23")
        self.assertIn("najpozniejsze spokojne 14:20–14:24 mialo 0.04", log)


class TestRozrzutWzorca(unittest.TestCase):

    W = [(96.8, (25.001, 25.2)), (96.9, (25.004, 25.2)), (96.84, (25.0, None)),
         (None, (25.0, 25.2))]

    def test_wilgotnosc_do_0_1(self):
        self.assertEqual(G._rozrzut_wzorca(self.W, [0, 1, 2], False), 0.1)   # 0,1 (96,8..96,9)

    def test_brak_wilgotnosci(self):
        self.assertIsNone(G._rozrzut_wzorca(self.W, [0, 3], False))

    def test_temperatura_najgorszy_kanal_do_0_01(self):
        self.assertEqual(G._rozrzut_wzorca(self.W, [0, 1], True, kanaly=[0, 1]), 0.0)
        self.assertEqual(G._rozrzut_wzorca([(None, (25.0,)), (None, (25.016,))], [0, 1], True), 0.02)

    def test_kanal_bez_danych_pominiety(self):
        self.assertEqual(G._rozrzut_wzorca(self.W, [1, 2], True, kanaly=[0, 1]), 0.0)
        self.assertIsNone(G._rozrzut_wzorca(self.W, [1, 2], True, kanaly=[1]))


class TestWybierzOkno(unittest.TestCase):

    K = [(0.4, [1]), (0.6, [2]), (0.6, [3]), (0.9, [4])]

    def test_najrowniejsze_w_granicy(self):
        r = {1: 0.3, 2: 0.1, 3: 0.4, 4: 0.0}
        zm = []
        self.assertEqual(G._wybierz_okno(self.K, 0.2, spokojne=0.5, rownosc=lambda o: r[o[0]],
                                         zmiana_rownosci=zm), [2])
        self.assertEqual(zm, [([3], 0.4, 0.1)])

    def test_remis_pozniejsze(self):
        self.assertEqual(G._wybierz_okno(self.K, 0.2, spokojne=0.5, rownosc=lambda o: 0.1), [3])

    def test_tolerancja(self):
        r = {1: 0.0, 2: 0.1, 3: 0.3, 4: 0.0}
        self.assertEqual(G._wybierz_okno(self.K, 0.2, spokojne=0.5, rownosc=lambda o: r[o[0]],
                                         tol_rownosci=0.1), [2])
        self.assertEqual(G._wybierz_okno(self.K, 0.2, spokojne=0.5, rownosc=lambda o: r[o[0]]), [1])

    def test_bez_rownosci_najpozniejsze(self):
        self.assertEqual(G._wybierz_okno(self.K, 0.2, spokojne=0.5), [3])

    def test_alternatywa_dalej_dziala(self):
        alt = []
        G._wybierz_okno(self.K, 0.2, alt, spokojne=0.5, rownosc=lambda o: {2: 0.0}.get(o[0], 0.5))
        self.assertEqual(alt, [(0.4, [1], 0.6)])


class TestWzorceCC04(unittest.TestCase):

    def test_kolumny_po_nazwie(self):
        row = [""] * len(G.CC04_KOLUMNY)
        row[G.CC04_KOLUMNY.index('%rh')] = "55,4"
        for n, ch in enumerate(G.CC04_KANALY_GLOWNE):
            row[G.CC04_KOLUMNY.index(f'tempCh{ch}')] = f"23.00{n}"
        rh, t = G._wzorce([row], "CC04")[0]
        self.assertEqual(rh, 55.4)
        self.assertEqual(t, tuple(23.0 + n / 1000 for n in range(len(G.CC04_KANALY_GLOWNE))))


if __name__ == "__main__":
    unittest.main()
