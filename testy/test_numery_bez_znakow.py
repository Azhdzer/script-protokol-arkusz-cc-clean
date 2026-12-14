# -*- coding: utf-8 -*-
"""
Dopasowanie pliku przyrzadu do PZ bez znakow interpunkcyjnych w numerze.

Zlecenie 263 (CC-04, 11.12): panel LAB-EL LB-706B, nr fabr.: 634, nr ewid.: DNW/PP/007/WS.
Ukosnika nie da sie wpisac w nazwe pliku, wiec plik loggera nazywa sie np. 'DNWPP007WS' —
i krok 2 nie znajdowal przyrzadu w PZ: Strona 2 dostawala sam numer z nazwy pliku, bez
wytworcy i typu (bez plikow, z samego PZ, wiersz byl kompletny). Plik nazwano zreszta
'DNWPP006WS' — o jeden znak inny niz w PZ; tego nie dopasowujemy (moze to inny przyrzad
klienta), ale log podpowiada podobny numer z PZ.
"""

import io
import os
import sys
import unittest
from contextlib import redirect_stdout

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl

import generuj_obserwacje as G
import pz_dane as P
from wspolne import KORZEN


def panel_263():
    return P.PZPrzyrzad(nr_zlecenia="263", wytworca="LAB-EL", typ="LB-706B", nr_fabr="634",
                        nr_ewid="DNW/PP/007/WS", ewid_etykieta="nr ewid.", komora=True,
                        czuj_typ="LB-701", czuj_nr_fabr="4497")


def mapa(*przyrzady):
    m = P.MapaNumerow()
    for p in przyrzady:
        for numer in (p.nr_fabr, p.nr_ewid):
            if numer:
                m.setdefault(P.normalizuj_serial(numer), p)
    return m


class TestKlucz(unittest.TestCase):

    def test_bez_znakow(self):
        for numer in ("DNW/PP/007/WS", "DNWPP007WS", "DNW_PP_007_WS", "dnw-pp-007-ws",
                      " DNW / PP / 007 / WS ", "DNW.PP.007.WS"):
            with self.subTest(numer=numer):
                self.assertEqual(P.klucz_bez_znakow(numer), "DNWPP007WS")

    def test_puste(self):
        self.assertEqual(P.klucz_bez_znakow(None), "")
        self.assertEqual(P.klucz_bez_znakow("/-"), "")


class TestMapaNumerow(unittest.TestCase):

    def setUp(self):
        self.p = panel_263()
        self.m = mapa(self.p)

    def test_dokladnie_jak_dawniej(self):
        self.assertIs(self.m.get(P.normalizuj_serial("DNW/PP/007/WS")), self.p)
        self.assertIs(self.m.get("634"), self.p)

    def test_nazwa_pliku_bez_ukosnikow(self):
        for plik in ("DNWPP007WS", "DNW_PP_007_WS", "dnw-pp-007-ws"):
            with self.subTest(plik=plik):
                klucz = P.normalizuj_serial(plik)
                self.assertIs(self.m.get(klucz), self.p)
                self.assertIs(self.m[klucz], self.p)
                self.assertIn(klucz, self.m)

    def test_inny_numer_nie_pasuje(self):
        self.assertIsNone(self.m.get("DNWPP006WS"))
        self.assertNotIn("DNWPP006WS", self.m)
        with self.assertRaises(KeyError):
            self.m["DNWPP006WS"]
        self.assertEqual(self.m.get("X", "brak"), "brak")

    def test_niejednoznaczny_klucz_nie_zgaduje(self):
        drugi = P.PZPrzyrzad(nr_fabr="DNW-PP-007-WS", komora=True)
        m = mapa(self.p, drugi)
        self.assertIsNone(m.get("DNWPP007WS"))
        self.assertIs(m.get(P.normalizuj_serial("DNW-PP-007-WS")), drugi)   # dokladny dalej dziala

    def test_listy_punktow_tego_samego_przyrzadu(self):
        """wczytaj_punkty_przyrzadow: ten sam zestaw punktow pod nr fabr. i ewid. (osobne listy)."""
        m = P.MapaNumerow({"634": [(23.0, 50.0)], "DNW/PP/007/WS": [(23.0, 50.0)]})
        self.assertEqual(m.get("DNWPP007WS"), [(23.0, 50.0)])

    def test_wczytaj_pz_zwraca_mape_numerow(self):
        with redirect_stdout(io.StringIO()):
            mapa_pz, _ = P.wczytaj_pz(os.path.join(KORZEN, "nie_ma_takiego_folderu"))
        self.assertIsInstance(mapa_pz, P.MapaNumerow)
        self.assertIsInstance(P.wczytaj_punkty_przyrzadow("nie_ma_takiego_folderu"), P.MapaNumerow)


class TestPodobne(unittest.TestCase):

    def setUp(self):
        self.p = panel_263()
        self.m = mapa(self.p)

    def test_jeden_znak_rozni(self):
        self.assertEqual(P.podobne_przyrzady(self.m, "DNWPP006WS"), [self.p])

    def test_ten_sam_numer_to_nie_podpowiedz(self):
        self.assertEqual(P.podobne_przyrzady(self.m, "DNWPP007WS"), [])

    def test_dwa_znaki_i_krotkie_numery(self):
        self.assertEqual(P.podobne_przyrzady(self.m, "DNWPP016WX"), [])
        self.assertEqual(P.podobne_przyrzady(self.m, "635"), [])      # za krotki, by zgadywac

    def test_odleglosc(self):
        self.assertEqual(P._odleglosc_edycyjna("ABCD", "ABCD", 1), 0)
        self.assertEqual(P._odleglosc_edycyjna("ABCD", "ABXD", 1), 1)
        self.assertEqual(P._odleglosc_edycyjna("ABCD", "ABD", 1), 1)
        self.assertEqual(P._odleglosc_edycyjna("ABCD", "AXYD", 1), 2)


class TestStrona2(unittest.TestCase):

    def wypelnij(self, serial):
        wb = openpyxl.Workbook()
        self.addCleanup(wb.close)
        ws = wb.active
        temps = [round(20.0 + i * 0.1, 1) for i in range(40)]
        with redirect_stdout(io.StringIO()) as buf:
            G.wypelnij_strone2_z_pz(ws, [(serial, temps, [])], mapa(panel_263()), [],
                                    nr_zlecenia="263")
        w = G.STRONA2_PIERWSZY_WIERSZ
        return {k: ws[f"{k}{w}"].value for k in "BDEF"}, buf.getvalue()

    def test_plik_bez_ukosnikow_dostaje_dane_z_pz(self):
        wiersz, _log = self.wypelnij("DNWPP007WS")
        self.assertEqual(wiersz, {"B": "LAB-EL", "D": "LB-706B", "E": "634", "F": "DNW/PP/007/WS"})

    def test_literowka_w_nazwie_podpowiedz_w_logu(self):
        wiersz, log = self.wypelnij("DNWPP006WS")
        self.assertEqual(wiersz["E"], "DNWPP006WS")
        self.assertIsNone(wiersz["B"])
        self.assertIn("podobny numer", log)
        self.assertIn("DNW/PP/007/WS", log)


class TestBrakujacyPlik(unittest.TestCase):

    def test_plik_nazwany_nr_ewid_bez_ukosnikow(self):
        with redirect_stdout(io.StringIO()):
            brak = G._ostrzez_o_brakujacych_plikach([panel_263()], [("DNWPP007WS", [], [])])
        self.assertEqual(brak, [])

    def test_inny_plik_nadal_zgloszony(self):
        with redirect_stdout(io.StringIO()):
            brak = G._ostrzez_o_brakujacych_plikach([panel_263()], [("DNWPP006WS", [], [])])
        self.assertEqual([p.nr_fabr for p in brak], ["634"])


PZ_263 = os.path.join(KORZEN, "PZ", "PZ 263_LA_TH_2026, 316_LA_P_2026.pdf")


@unittest.skipUnless(os.path.exists(PZ_263) and P._PDF_OK, "brak prawdziwego PZ 263")
class TestPrawdziwyPZ263(unittest.TestCase):

    def setUp(self):
        with redirect_stdout(io.StringIO()):
            self.mapa, _ = P.wczytaj_pz(os.path.dirname(PZ_263), {"263"})

    def test_plik_dnwpp007ws(self):
        p = self.mapa.get(P.normalizuj_serial("DNWPP007WS"))
        self.assertIsNotNone(p)
        self.assertEqual((p.typ, p.nr_fabr, p.nr_ewid), ("LB-706B", "634", "DNW/PP/007/WS"))
        self.assertTrue(p.komora)

    def test_plik_dnwpp006ws_tylko_podpowiedz(self):
        self.assertIsNone(self.mapa.get("DNWPP006WS"))
        self.assertTrue(any(p.nr_fabr == "634" for p in P.podobne_przyrzady(self.mapa, "DNWPP006WS")))


if __name__ == "__main__":
    unittest.main(verbosity=2)
