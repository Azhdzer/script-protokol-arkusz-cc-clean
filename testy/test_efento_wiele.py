# -*- coding: utf-8 -*-
"""
Raport Efento 'Wzorcowanie rejestratorow' (.xls, zlecenie 258): wszystkie przyrzady
projektu na JEDNYM arkuszu ('1 - 2'), blokami obok siebie:

    1: 28:2C:02:40:72:92 |                  | | 2: 28:2C:02:40:E1:E8 |
                         |                  | |                      |
    Czas pomiaru         | Temperatura [°C] | | Czas pomiaru         | Temperatura [°C]
    02/12/2026 14:11:58  | 1.7              | | 02/12/2026 14:11:30  | 1.9

Krok 1 bral pierwsza kolumne czasu i temperatury — wychodzil jeden przyrzad (z numerem
pierwszego), a drugi przepadal. Adresy MAC i wartosci w tescie sa zmyslone.
"""

import io
import os
import sys
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl
import pandas as pd

import analizuj_excele as A
from wspolne import nowa_piaskownica

MAC1, MAC2, MAC3 = "AA:BB:CC:00:00:01", "AA:BB:CC:00:00:02", "AA:BB:CC:00:00:03"


def _czas(minuta, sekunda):
    return f"02/12/2026 14:{minuta:02d}:{sekunda:02d}"


def raport(nazwa_testu, bloki, ogolne=True):
    """
    bloki: lista (etykieta, naglowki, wiersze) — kazdy blok obok poprzedniego,
    z pusta kolumna przerwy, jak w eksporcie Efento.
    """
    folder = nowa_piaskownica("efento_" + nazwa_testu)
    wb = openpyxl.Workbook()
    ws = wb.active
    if ogolne:
        ws.title = "Ogólne"
        ws.append(["Wzorcowanie rejestratorów"])
        ws.append([])
        ws.append(["Nazwa komory:", "TEST"])
        ws.append(["Liczba rejestratorów:", len(bloki)])
        ws = wb.create_sheet(f"1 - {len(bloki)}")
    else:
        ws.title = "1"
    kol = 1
    for etykieta, naglowki, wiersze in bloki:
        if etykieta:
            ws.cell(1, kol, etykieta)
        for j, n in enumerate(naglowki):
            ws.cell(3, kol + j, n)
        for i, w in enumerate(wiersze):
            for j, v in enumerate(w):
                ws.cell(4 + i, kol + j, v)
        kol += len(naglowki) + 1
    sciezka = Path(folder) / "raport_wzor_TEST_26-12-02_14_12_22.xlsx"
    wb.save(sciezka)
    wyj = Path(folder) / "wyniki"
    wyj.mkdir()
    bufor = io.StringIO()
    with mock.patch.object(A, "_mapa_pz", return_value={}), \
            mock.patch.object(A, "_ZEBRANE", []), redirect_stdout(bufor):
        A.parse_excel_inspect(sciezka, wyj)
    return wyj, bufor.getvalue()


def _wiersze_temp(start_sek, wartosci):
    # Efento zapisuje od najnowszego do najstarszego
    return [[_czas(10 - i, start_sek), v] for i, v in enumerate(wartosci)]


NAGL_T = ["Czas pomiaru", "Temperatura [°C]"]


class TestBlokiObokSiebie(unittest.TestCase):
    def test_efento_dwa_bloki(self):
        kol = ["Czas pomiaru", "Temperatura [°C]", "Unnamed: 2",
               "Czas pomiaru.1", "Temperatura [°C].1"]
        self.assertEqual(A.bloki_przyrzadow_obok_siebie(kol), [(0, 3), (3, 5)])

    def test_trzy_bloki_z_wilgotnoscia(self):
        kol = ["Czas pomiaru", "Temperatura [°C]", "Wilgotność [%]", "Unnamed: 3",
               "Czas pomiaru.1", "Temperatura [°C].1", "Wilgotność [%].1", "Unnamed: 7",
               "Czas pomiaru.2", "Temperatura [°C].2", "Wilgotność [%].2"]
        self.assertEqual(A.bloki_przyrzadow_obok_siebie(kol), [(0, 4), (4, 8), (8, 11)])

    def test_jeden_przyrzad_to_nie_bloki(self):
        for kol in (["Czas pomiaru", "Temperatura [°C]"],
                    ["Data", "Godzina", "Temperatura", "Wilgotność"],
                    ["Timestamp (UTC+0)", "Timestamp (Local)", "Temperature", "Humidity"],
                    ["No.", "Time", "Temperature°C"],
                    ["Czas", "Temperatura", "Unnamed: 2", "Data", "Unnamed: 4"]):
            with self.subTest(kol=kol):
                self.assertEqual(A.bloki_przyrzadow_obok_siebie(kol), [])

    def test_litera_kolumny(self):
        self.assertEqual([A._litera_kolumny(i) for i in (0, 4, 25, 26, 27)],
                         ["A", "E", "Z", "AA", "AB"])


class TestRaportEfento(unittest.TestCase):
    def test_kazdy_przyrzad_osobno_z_wlasnym_numerem(self):
        wyj, log = raport("dwa", [
            (f"1: {MAC1}", NAGL_T, _wiersze_temp(58, [1.7, 1.8, 1.9])),
            (f"2: {MAC2}", NAGL_T, _wiersze_temp(30, [2.1, 2.2])),
        ])
        pliki = sorted(p.name for p in wyj.glob("*.xlsx"))
        self.assertEqual(pliki, ["AABBCC000001_wynik.xlsx", "AABBCC000002_wynik.xlsx"])
        d1 = pd.read_excel(wyj / "AABBCC000001_wynik.xlsx")
        d2 = pd.read_excel(wyj / "AABBCC000002_wynik.xlsx")
        self.assertEqual(d1["Temperatura [°C]"].tolist(), [1.9, 1.8, 1.7])
        self.assertEqual(d2["Temperatura [°C]"].tolist(), [2.2, 2.1])
        # data 02/12 to 2 grudnia, a sekundy sa z WLASNEGO bloku
        self.assertEqual(d2["Czas"].iloc[-1], pd.Timestamp("2026-12-02 14:10:30"))
        self.assertIn("2 przyrzady obok siebie", log)
        self.assertIn("kolumny A–B", log)
        self.assertIn("kolumny D–E", log)

    def test_rozna_dlugosc_blokow(self):
        wyj, _ = raport("dlugosc", [
            (f"1: {MAC1}", NAGL_T, _wiersze_temp(58, [1.7] * 6)),
            (f"2: {MAC2}", NAGL_T, _wiersze_temp(30, [2.0] * 2)),
        ])
        self.assertEqual(len(pd.read_excel(wyj / "AABBCC000001_wynik.xlsx")), 6)
        self.assertEqual(len(pd.read_excel(wyj / "AABBCC000002_wynik.xlsx")), 2)

    def test_trzy_przyrzady_z_wilgotnoscia(self):
        nagl = NAGL_T + ["Wilgotność [%]"]
        wiersze = lambda t, rh: [[_czas(10 - i, 5), t, rh] for i in range(3)]
        wyj, _ = raport("wilg", [
            (f"1: {MAC1}", nagl, wiersze(20.1, 50.1)),
            (f"2: {MAC2}", nagl, wiersze(20.2, 50.2)),
            (f"3: {MAC3}", nagl, wiersze(20.3, 50.3)),
        ])
        for nr in (1, 2, 3):
            d = pd.read_excel(wyj / f"AABBCC00000{nr}_wynik.xlsx")
            self.assertEqual(set(d["Temperatura [°C]"]), {20 + nr / 10})
            self.assertEqual(set(d["Wilgotność [%RH]"]), {50 + nr / 10})

    def test_bez_numerow_nazwy_z_raportu_i_kolejnosci(self):
        wyj, _ = raport("bez_id", [
            (None, NAGL_T, _wiersze_temp(58, [1.7])),
            (None, NAGL_T, _wiersze_temp(30, [2.1])),
        ], ogolne=False)
        pliki = sorted(p.name for p in wyj.glob("*.xlsx"))
        self.assertEqual(pliki, ["raport_wzor_TEST_26-12-02_14_12_22_1_wynik.xlsx",
                                 "raport_wzor_TEST_26-12-02_14_12_22_2_wynik.xlsx"])

    def test_ten_sam_numer_dwa_razy_nie_nadpisuje(self):
        wyj, _ = raport("dubel", [
            (f"1: {MAC1}", NAGL_T, _wiersze_temp(58, [1.7])),
            (f"2: {MAC1}", NAGL_T, _wiersze_temp(30, [2.1])),
        ])
        self.assertEqual(len(list(wyj.glob("*.xlsx"))), 2)

    def test_jeden_przyrzad_jak_dotad(self):
        wyj, log = raport("jeden", [
            (f"1: {MAC1}", NAGL_T, _wiersze_temp(58, [1.7, 1.8])),
        ])
        self.assertEqual([p.name for p in wyj.glob("*.xlsx")], ["AABBCC000001_wynik.xlsx"])
        self.assertNotIn("obok siebie", log)


if __name__ == "__main__":
    unittest.main()
