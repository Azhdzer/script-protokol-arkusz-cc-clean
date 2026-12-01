# -*- coding: utf-8 -*-
"""
Mini-wykresy punktow w obserwacji (cc_wykresy) — obok punktow i na zakladce 'Wykresy'.

Wykres ma pokazac, czy 5 wierszy do protokolu stoi na spokojnym odcinku. Pulapki:
'brak' zamiast liczby (Excel rysuje 0), skala rozciagnieta przez zmiane nastawy,
kropki nie na tych wierszach, zakladka przed obserwacja (krok 2b czyta 1. arkusz).
"""

import datetime
import os
import sys
import unittest
import unittest.mock
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl

import cc_wykresy as W
import generuj_obserwacje as G
from wspolne import KORZEN, nowa_piaskownica

T0 = datetime.datetime(2026, 11, 12, 12, 0)
MIN = datetime.timedelta(minutes=1)


def obserwacja(rh=60.0, n=120, zmiana=100, brak=(), bez_higrometru=False, skok=None):
    """Arkusz: A czas, B Tzad, C RHzad, D %RH, E/F czujniki Pt; wiersz co minute."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "obserwacje"
    for k, t in enumerate(("Data Czas", "Tzadana", "RHzadana", "%RH", "Temperatura Pt100-03",
                           "Temperatura Pt100-07"), 1):
        ws.cell(row=1, column=k).value = t
    data = []
    for i in range(n):
        tz, rhz = (25.0, rh) if i < zmiana else (40.0, rh)
        w = rh + 0.1 * (i % 2) if i < zmiana else rh - 20
        if skok and i in skok:
            w = skok[i]
        ws.cell(row=2 + i, column=1).value = T0 + i * MIN
        ws.cell(row=2 + i, column=2).value, ws.cell(row=2 + i, column=3).value = tz, rhz
        ws.cell(row=2 + i, column=4).value = "brak" if i in brak or bez_higrometru else w
        ws.cell(row=2 + i, column=5).value, ws.cell(row=2 + i, column=6).value = 25.0, 25.2
        data.append((T0 + i * MIN, tz, rhz))
    return wb, ws, data


CZUJNIKI = [("Pt100-03", 5), ("Pt100-07", 6)]
REP = [80, 81, 82, 83, 84]


def opis(ws, data, rep=REP, powod=None, **kw):
    return W.opis_punktu(ws, data, 3, (rep, powod, None), 4, CZUJNIKI, **kw)


class TestOdwolanie(unittest.TestCase):

    def test_ciag_i_przerwy(self):
        self.assertEqual(W.odwolanie("obserwacje", 4, [5, 6, 7]), "'obserwacje'!$D$5:$D$7")
        self.assertEqual(W.odwolanie("obserwacje", 4, [5, 6, 8, 10, 11]),
                         "('obserwacje'!$D$5:$D$6,'obserwacje'!$D$8,'obserwacje'!$D$10:$D$11)")

    def test_za_duzo_przerw_daje_zakres_ciagly(self):
        self.assertEqual(W.odwolanie("obserwacje", 1, list(range(2, 400, 2))), "'obserwacje'!$A$2:$A$398")


class TestOsY(unittest.TestCase):

    def test_okragle_i_obejmuje_dane(self):
        for dol, gora in ((96.3, 98.3), (24.6, 25.6), (-30.9, -29.9), (0.0, 0.0), (10, 900)):
            y0, y1, krok = W.os_y(dol, gora)
            self.assertLessEqual(y0, dol + 1e-9)
            self.assertGreaterEqual(y1, gora - 1e-9)
            self.assertAlmostEqual(y0 / krok, round(y0 / krok), places=6)


class TestOpisPunktu(unittest.TestCase):

    def test_wilgotnosc_z_kropkami_na_wybranych_wierszach(self):
        _wb, ws, data = obserwacja()
        p = opis(ws, data)
        self.assertEqual((p["co"], p["nastawa"], len(p["serie"])), ("wilgotność", "25 °C / 60 %RH", 1))
        s = p["serie"][0]
        self.assertEqual([s["wiersze"][k] for k in s["kropki"]], [2 + i for i in REP])

    def test_brak_nie_wchodzi_do_linii_i_nie_przesuwa_kropek(self):
        _wb, ws, data = obserwacja(brak=(70, 71, 86))
        s = opis(ws, data)["serie"][0]
        for i in (70, 71, 86):
            self.assertNotIn(2 + i, s["wiersze"])
        self.assertEqual([s["wiersze"][k] for k in s["kropki"]], [2 + i for i in REP])

    def test_brak_w_wybranym_wierszu_gubi_tylko_te_kropke(self):
        _wb, ws, data = obserwacja(brak=(82,))
        s = opis(ws, data)["serie"][0]
        self.assertEqual([s["wiersze"][k] - 2 for k in s["kropki"]], [80, 81, 83, 84])

    def test_bez_higrometru_i_tylko_temperatura_rysuja_czujniki(self):
        for kw in ({"bez_higrometru": True}, {"rh": 0.0}):
            _wb, ws, data = obserwacja(**kw)
            p = opis(ws, data)
            self.assertEqual(p["co"], "temperatura")
            self.assertEqual([s["nazwa"] for s in p["serie"]], ["Pt100-03", "Pt100-07"])

    def test_zmiana_nastawy_i_kilka_minut_po_niej(self):
        _wb, ws, data = obserwacja(zmiana=100)
        p = opis(ws, data)
        self.assertEqual(p["zmiana"], T0 + 100 * MIN)
        self.assertEqual(p["czas_do"], T0 + 105 * MIN)
        self.assertEqual(p["czas_od"], T0 + 45 * MIN)
        self.assertIsNone(opis(ws, data, rep=[40, 41, 42, 43, 44])["zmiana"])

    def test_korekta_nastawy_to_ten_sam_punkt(self):
        _wb, ws, data = obserwacja(zmiana=200)
        data = [(t, 25.3 if i >= 90 else tz, rh) for i, (t, tz, rh) in enumerate(data)]
        self.assertIsNone(opis(ws, data)["zmiana"])
        self.assertEqual(opis(ws, data, tol_t=0.1)["zmiana"], T0 + 90 * MIN)

    def test_dane_po_zmianie_nastawy_nie_rozciagaja_osi(self):
        _wb, ws, data = obserwacja(zmiana=87)          # 20 %RH nizej juz 3 min po oknie
        y0, y1, _k = opis(ws, data)["os_y"]
        self.assertGreater(y0, 58.0)
        self.assertLess(y1, 62.5)

    def test_odejscie_tuz_po_oknie_miesci_sie_na_osi(self):
        _wb, ws, data = obserwacja(skok={88: 63.0})
        self.assertGreaterEqual(opis(ws, data)["os_y"][1], 63.0)

    def test_os_wilgotnosci_nie_przekracza_100(self):
        _wb, ws, data = obserwacja(rh=99.5)
        self.assertEqual(opis(ws, data)["os_y"][1], 100)

    def test_bez_danych_nie_ma_wykresu(self):
        _wb, ws, data = obserwacja(bez_higrometru=True)
        self.assertIsNone(W.opis_punktu(ws, data, 1, (REP, None), 4, []))


class TestWykres(unittest.TestCase):

    def test_kropki_bez_osobnej_serii_i_kolor_punktu(self):
        _wb, ws, data = obserwacja()
        for powod, kolor in ((None, W.ZIELONY), ("niestabilny", W.POMARANCZ)):
            ch = W.wykres(ws.title, opis(ws, data, powod=powod))
            self.assertEqual([s.tx.v for s in ch.series], ["wilgotność wzorcowa", "zmiana nastawy"])
            kropki = ch.series[0].dPt
            self.assertEqual(len(kropki), 5)
            self.assertTrue(all(k.marker.spPr.solidFill.srgbClr == kolor for k in kropki))

    def test_jedna_linia_bez_legendy(self):
        _wb, ws, data = obserwacja()
        self.assertIsNone(W.wykres(ws.title, opis(ws, data, rep=[40, 41, 42, 43, 44])).legend)
        self.assertFalse(W.wykres(ws.title, opis(ws, data)).varyColors)


class TestDodajWykresy(unittest.TestCase):

    def test_obok_punktow_i_na_zakladce_za_obserwacja(self):
        wb, ws, data = obserwacja(n=300, zmiana=290)
        punkty = [([i, i + 1, i + 2, i + 3, i + 4], None, None) for i in (120, 160, 200, 240)]
        self.assertEqual(W.dodaj_wykresy(wb, ws, data, punkty, 4, CZUJNIKI, 6), 4)
        self.assertEqual(wb.sheetnames, ["obserwacje", "Wykresy"])
        self.assertEqual(wb.active.title, "obserwacje")
        # Kolumna za danymi = numer punktu, nastepna = uwaga; wykres pod wierszem z uwaga.
        self.assertEqual([(c.anchor._from.col, c.anchor._from.row + 1) for c in ws._charts],
                         [(8, 2 + i + 1) for i in (120, 160, 200, 240)])
        zak = wb["Wykresy"]
        poz = [(c.anchor.pos.x, c.anchor.pos.y) for c in zak._charts]
        self.assertEqual(len(set(poz)), 4)
        self.assertEqual(len({y for _x, y in poz[:3]}), 1)
        self.assertGreater(poz[3][1], poz[0][1])
        self.assertEqual(zak.max_row, 1)               # sama zakladka jest pusta

    def test_wczesny_punkt_nie_zaslania_wykresow_szablonu(self):
        wb, ws, data = obserwacja()
        W.dodaj_wykresy(wb, ws, data, [([20, 21, 22, 23, 24], None, None)], 4, CZUJNIKI, 6)
        self.assertEqual(ws._charts[0].anchor._from.row + 1, W.PIERWSZY_WIERSZ)

    def test_nic_do_narysowania_nie_tworzy_zakladki(self):
        wb, ws, data = obserwacja(bez_higrometru=True)
        self.assertEqual(W.dodaj_wykresy(wb, ws, data, [(REP, None, None)], 4, [], 6), 0)
        self.assertEqual(wb.sheetnames, ["obserwacje"])


class TestWKroku2(unittest.TestCase):

    def _dodaj(self, file_type, wb, ws, n, kolumny, rep):
        rows = []
        uklad = G.CC04_KOLUMNY if file_type == 'CC04' else [''] * 12
        for i in range(n):
            r = [''] * len(uklad)
            r[0], r[1], r[2] = f"{T0 + i * MIN:%Y-%m-%d %H:%M:%S}", "25", "60"
            rows.append(r)
        return G._dodaj_wykresy_punktow(wb, ws, rows, [(rep, None, None)], file_type, kolumny)

    def test_kolumny_cc04_po_pominieciu_pustych(self):
        """Wykres bierze %RH i czujniki GLOWNE, gdziekolwiek stoja w arkuszu."""
        U = G.CC04_KOLUMNY
        kolumny = [0, 1, 2, U.index('%rh'), U.index('tempCh101'), U.index('tempCh102'), U.index('tempCh107')]
        wb, ws, _d = obserwacja()
        with unittest.mock.patch.object(G.cc_wykresy, "dodaj_wykresy", return_value=1) as m:
            self._dodaj('CC04', wb, ws, 120, kolumny, REP)
        _wb, _ws, data, _p, kol_rh, kol_t, n_kol = m.call_args[0]
        self.assertEqual((kol_rh, [k for _n, k in kol_t], n_kol), (4, [5, 7], 7))
        self.assertEqual(kol_t[0][0], "Pt100-03")
        self.assertEqual(data[0][:3], (T0, 25.0, 60.0))

    def test_kolumny_cc(self):
        wb, ws, _d = obserwacja()
        with unittest.mock.patch.object(G.cc_wykresy, "dodaj_wykresy", return_value=1) as m:
            self._dodaj('CC', wb, ws, 120, list(range(12)), REP)
        self.assertEqual((m.call_args[0][4], [k for _n, k in m.call_args[0][5]]), (9, [10]))

    def test_blad_wykresow_nie_przerywa_kroku(self):
        wb, ws, _d = obserwacja()
        with unittest.mock.patch.object(G.cc_wykresy, "dodaj_wykresy", side_effect=ValueError("x")):
            self.assertEqual(self._dodaj('CC', wb, ws, 120, list(range(12)), REP), 0)

    def test_wylaczone_w_panelu(self):
        wb, ws, _d = obserwacja()
        with unittest.mock.patch.object(G, "WYKRESY_PUNKTOW", False):
            self.assertEqual(self._dodaj('CC', wb, ws, 120, list(range(12)), REP), 0)
        self.assertEqual(wb.sheetnames, ["obserwacje"])

    def test_duze_wykresy_szablonu_zostaja(self):
        """Przywracanie wykresow szablonu podmienia chart1..3 — mini-wykresy maja numery dalej."""
        szablon = os.path.join(KORZEN, "szablon_LA_TH_2026 - obserwacje.xlsx")
        if not os.path.exists(szablon):
            self.skipTest("brak szablonu")
        wynik = os.path.join(nowa_piaskownica("wykresy_punktow_szablon"), "obs.xlsx")
        wb = openpyxl.load_workbook(szablon)
        ws = wb.active
        ile_szablonu = len(ws._charts)
        data = []
        for i in range(200):
            for k, v in enumerate((T0 + i * MIN, 25.0, 60.0, 60.1), 1):
                ws.cell(row=2 + i, column=k).value = v
            data.append((T0 + i * MIN, 25.0, 60.0))
        W.dodaj_wykresy(wb, ws, data, [([150, 151, 152, 153, 154], None, None)], 4, [], 21)
        wb.save(wynik)
        G._przywroc_wykresy_z_szablonu(szablon, wynik)
        with zipfile.ZipFile(wynik) as z, zipfile.ZipFile(szablon) as zs:
            for j in range(1, ile_szablonu + 1):
                n = f"xl/charts/chart{j}.xml"
                self.assertEqual(z.read(n), zs.read(n))
            for j in (ile_szablonu + 1, ile_szablonu + 2):
                self.assertIn("Punkt 1:", z.read(f"xl/charts/chart{j}.xml").decode("utf-8"))


if __name__ == "__main__":
    unittest.main(verbosity=2)
