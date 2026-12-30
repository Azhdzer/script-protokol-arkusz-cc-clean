# -*- coding: utf-8 -*-
"""
Comet Multilogger (COMET Vision, arkusz 'Measured_Values'): trzy sondy w jednej
tabeli ze wspolna kolumna czasu, numer sondy na poczatku naglowka kanalu
('24830439 RH %', '24830439 T °C'). Krok 1 robil z tego JEDEN plik (pierwsza
kolumna T i RH) zamiast trzech — sondy z PZ 269 nie mialy danych.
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

import analizuj_excele as A
from wspolne import nowa_piaskownica

NUMERY = ("11110001", "11110002", "11110003")


class TestKanaly(unittest.TestCase):

    def test_trzy_sondy(self):
        kol = ["Data i czas"] + [f"{n} RH %" for n in NUMERY] + [f"{n} T °C" for n in NUMERY]
        g = A.kanaly_wg_numerow_przyrzadow(kol)
        self.assertEqual(list(g), list(NUMERY))
        self.assertEqual(g[NUMERY[1]], [f"{NUMERY[1]} RH %", f"{NUMERY[1]} T °C"])

    def test_jeden_przyrzad_bez_podzialu(self):
        self.assertEqual(A.kanaly_wg_numerow_przyrzadow(
            ["Data i czas", "11110001 RH %", "11110001 T °C"]), {})
        self.assertEqual(A.kanaly_wg_numerow_przyrzadow(
            ["Czas", "Temperatura [°C]", "Wilgotność [%RH]"]), {})

    def test_sonda_bez_temperatury_bez_podzialu(self):
        self.assertEqual(A.kanaly_wg_numerow_przyrzadow(
            ["Czas", "11110001 T °C", "11110002 RH %"]), {})


class TestPlik(unittest.TestCase):

    def test_trzy_pliki(self):
        folder = nowa_piaskownica("multilogger")
        src = os.path.join(folder, "20269999_table.xlsx")
        wb = openpyxl.Workbook()
        info = wb.active
        info.title = "Information"
        info.append(["Numer fabryczny:", "20269999"])
        ws = wb.create_sheet("Measured_Values")
        ws.append(["Data i czas"] + [f"{n} RH %" for n in NUMERY] + [f"{n} T °C" for n in NUMERY])
        t0 = datetime.datetime(2026, 12, 28, 12, 0)
        for i in range(30):
            ws.append([t0 + datetime.timedelta(minutes=i), 40 + i, 41 + i, 42 + i, 20.0, 21.0, 22.0])
        ws.append([t0 + datetime.timedelta(minutes=30)] + ["error 4"] * 6)
        wb.save(src)
        out = os.path.join(folder, "wyniki")
        os.makedirs(out)
        from pathlib import Path
        with mock.patch.object(A, "_mapa_pz", return_value={}), redirect_stdout(io.StringIO()):
            A.process_file(Path(src), Path(out))
        pliki = sorted(os.listdir(out))
        self.assertEqual(len(pliki), 3, pliki)
        for n, plik, t, rh in zip(NUMERY, pliki, (20.0, 21.0, 22.0), (40, 41, 42)):
            self.assertIn(n, plik)
            w = list(openpyxl.load_workbook(os.path.join(out, plik), read_only=True)
                     .active.iter_rows(values_only=True))
            self.assertEqual(w[1][1:], (t, rh))


if __name__ == "__main__":
    unittest.main(verbosity=2)
