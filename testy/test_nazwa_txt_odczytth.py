# -*- coding: utf-8 -*-
"""
Nazwa pliku TXT z OdczytTH 2.13: numer zlecenia PRZED data.

    do 2.12:  '2026-12-11 13.13_263.txt'
    2.13:     '243_LA_TH_2026-12-15 13.16.txt'

Krok 2 bral numer pomiaru z nazwy i znal tylko pierwszy uklad — przerywal sie na
'Nierozpoznany format nazwy pliku'. Tresc pliku (tabulatory, data bez sekund, kanaly
przetwornika Ch001/Ch221/Ch222) czytala sie juz dobrze — kolumny ida po naglowku.
"""

import io
import os
import sys
import unittest
from contextlib import redirect_stdout

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import generuj_obserwacje as G
from wspolne import KORZEN, nowa_piaskownica

NAZWY = {
    "2026-12-11 13.13_263.txt": "263",
    "2026-10-01 08.00 119_141_147.txt": "119_141_147",
    "2026-12-04 14.13_242, 245, 256.txt": "242, 245, 256",
    "243_LA_TH_2026-12-15 13.16.txt": "243",
    "242, 265_LA_TH_2026-12-15 13.16.txt": "242, 265",
    "628_LA_T_2026-12-15 13.16.txt": "628",
    "243_LA_TH_2026-12-15_13.16.txt": "243",
    "243_LA_TH_2026-12-15 13.16 (2).txt": "243",
}


class TestNumerZNazwy(unittest.TestCase):

    def test_oba_uklady(self):
        for nazwa, numer in NAZWY.items():
            with self.subTest(nazwa=nazwa):
                self.assertEqual(G.parse_measurement_id(nazwa), numer)

    def test_nieznany_uklad(self):
        with self.assertRaises(ValueError) as e:
            G.parse_measurement_id("pomiar.txt")
        self.assertIn("_LA_TH_", str(e.exception))

    def test_panel_tak_samo(self):
        import app_gui
        for nazwa, numer in NAZWY.items():
            with self.subTest(nazwa=nazwa):
                self.assertEqual(app_gui.numer_pomiaru_z_nazwy_txt(nazwa), numer)
        self.assertIsNone(app_gui.numer_pomiaru_z_nazwy_txt("pomiar.txt"))


class TestNumerZNaglowka(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.folder = nowa_piaskownica("nazwa_txt_odczytth")

    def plik(self, nazwa, naglowek):
        sciezka = os.path.join(self.folder, nazwa)
        with open(sciezka, "w", encoding="cp1250") as f:
            f.write(naglowek)
        return sciezka

    def test_nazwa_ma_pierwszenstwo(self):
        p = self.plik("2026-12-11 13.13_263.txt", "Wersja programu: OdczytTH ver. 2.12.5\nZlecenie: 999\n")
        self.assertEqual(G.numer_pomiaru(p), "263")

    def test_inna_nazwa_numer_z_naglowka(self):
        p = self.plik("pomiar komory.txt",
                      "Wersja programu: OdczytTH ver. 2.13.0\t\t\t\nZlecenie: 243\t\t\t\n")
        with redirect_stdout(io.StringIO()) as buf:
            self.assertEqual(G.numer_pomiaru(p), "243")
        self.assertIn("z naglowka", buf.getvalue())

    def test_bez_numeru_blad_jak_dawniej(self):
        p = self.plik("pomiar.txt", "cos innego\n")
        with self.assertRaises(ValueError):
            G.numer_pomiaru(p)


class TestWartoscKomorki(unittest.TestCase):
    """Czas z pliku 2.13 ('15.12.2026 13:17') ma trafic do obserwacji jako data, nie tekst."""

    def test_daty(self):
        import datetime
        self.assertEqual(G.to_value("15.12.2026 13:17"), datetime.datetime(2026, 12, 15, 13, 17))
        self.assertEqual(G.to_value("2026-12-11 13:15:11"),
                         datetime.datetime(2026, 12, 11, 13, 15, 11))

    def test_reszta_bez_zmian(self):
        self.assertEqual(G.to_value("23.1"), 23.1)
        self.assertEqual(G.to_value("30"), 30)
        self.assertEqual(G.to_value("brak"), "brak")
        self.assertEqual(G.to_value("13:17"), "13:17")
        self.assertIsNone(G.to_value(""))


class TestKolejnosc(unittest.TestCase):

    def test_chronologicznie_w_obu_ukladach(self):
        pliki = ["243_LA_TH_2026-12-15 13.16.txt", "2026-12-11 13.13_263.txt",
                 "2026-12-16 07.00_243.txt"]
        self.assertEqual(sorted(pliki, key=G._klucz_chronologiczny_txt),
                         ["2026-12-11 13.13_263.txt", "243_LA_TH_2026-12-15 13.16.txt",
                          "2026-12-16 07.00_243.txt"])


TXT_243 = "243_LA_TH_2026-12-15 13.16.txt"


@unittest.skipUnless(os.path.exists(os.path.join(KORZEN, TXT_243)), "brak pliku TXT 243 (OdczytTH 2.13)")
class TestPrawdziwyPlik(unittest.TestCase):
    """Tresc pliku OdczytTH 2.13: tabulatory, data bez sekund, kanaly przetwornika."""

    @classmethod
    def setUpClass(cls):
        sciezka = os.path.join(KORZEN, TXT_243)
        cls.numer = G.numer_pomiaru(sciezka)
        cls.typ = G.detect_file_type(G.open_txt(sciezka))
        with redirect_stdout(io.StringIO()):
            _s, cls.rows = G.parse_txt_cc04(sciezka)[:2]
        cls.data = G._prepare_data_cc04(cls.rows)
        surowe = G.open_txt(sciezka)
        i_nag = next(i for i, l in enumerate(surowe) if l.startswith("Data Czas"))
        cls.naglowek = surowe[i_nag].rstrip("\r\n").split("\t")
        cls.surowe = [l.rstrip("\r\n").split("\t") for l in surowe[i_nag + 1:]]

    def test_numer_i_typ(self):
        self.assertEqual((self.numer, self.typ), ("243", "CC04"))

    def test_kolumny_po_naglowku(self):
        """K i L z kolumn 'roztdp(15min)' / 'roztempCh1xx', mimo dodatkowych Ch001/Ch221/Ch222."""
        for i in (100, len(self.data) // 2, len(self.data) - 5):
            r = dict(zip(self.naglowek, self.surowe[i]))
            d = self.data[i]
            with self.subTest(wiersz=i):
                self.assertIsNotNone(d[0])
                if r["roztdp(15min)"] not in ("brak", ""):
                    self.assertAlmostEqual(d[3], float(r["roztdp(15min)"]))
                for j, kanal in enumerate((101, 103, 105, 107)):
                    if r[f"roztempCh{kanal}"] not in ("brak", ""):
                        self.assertAlmostEqual(d[4 + j], float(r[f"roztempCh{kanal}"]))
                self.assertAlmostEqual(d[8], float(r["Todczytana"]))


if __name__ == "__main__":
    unittest.main(verbosity=2)
