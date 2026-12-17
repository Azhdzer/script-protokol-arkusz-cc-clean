# -*- coding: utf-8 -*-
"""
CSV, w ktorym wiersze danych koncza sie separatorem, a naglowek nie (zlecenie 265,
termohigrometr TFA Dostmann 30.3039.IT, plik 085153.csv):

    "Timestamp";"TI";"RHI";"DEWI";"T1";...;"DEW8"
    2026-12-15 12:14:00;"27.4";"48";"15.5";"---";...;"---";

Wiersz danych ma o jedno pole wiecej niz naglowek, wiec pandas robila z pierwszej
kolumny (czasu) indeks i przesuwala reszte: w 'Timestamp' ladowala temperatura,
czasu nie bylo i krok 1 pomijal plik ('Brak prawidlowych danych'). Ten sam przyrzad
w drugim eksporcie (04-102.csv, bez ';' na koncu) czytal sie dobrze.
"""

import io
import os
import sys
import unittest
from contextlib import redirect_stdout
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd

import analizuj_excele as A
from wspolne import nowa_piaskownica

KANALY = ["T1", "RH1", "DEW1", "T2", "RH2", "DEW2"]


def plik_tfa(sciezka, separator_na_koncu=True, wierszy=10):
    naglowek = ";".join(f'"{k}"' for k in ["Timestamp", "TI", "RHI", "DEWI"] + KANALY)
    linie = [naglowek]
    for i in range(wierszy):
        pola = [f"2026-12-15 12:{14 + i:02d}:00", f'"{27.4 - i * 0.1:.1f}"', f'"{48 - i}"',
                '"15.5"'] + ['"---"'] * len(KANALY)
        linie.append(";".join(pola) + (";" if separator_na_koncu else ""))
    with open(sciezka, "w", encoding="ascii", newline="\r\n") as f:
        f.write("\n".join(linie) + "\n")
    return sciezka


class TestWczytanie(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.folder = nowa_piaskownica("csv_separator_na_koncu")

    def test_kolumny_nie_przesuniete(self):
        df = A.read_csv_robust(plik_tfa(os.path.join(self.folder, "085153.csv")))
        self.assertEqual(list(df.columns[:3]), ["Timestamp", "TI", "RHI"])
        self.assertEqual(str(df["Timestamp"].iloc[0]), "2026-12-15 12:14:00")
        self.assertAlmostEqual(float(df["TI"].iloc[0]), 27.4)
        self.assertEqual(list(df.index[:2]), [0, 1])

    def test_bez_separatora_na_koncu_jak_dawniej(self):
        df = A.read_csv_robust(plik_tfa(os.path.join(self.folder, "04-102.csv"), False))
        self.assertEqual(list(df.columns[:3]), ["Timestamp", "TI", "RHI"])
        self.assertAlmostEqual(float(df["TI"].iloc[0]), 27.4)


class TestPelnyPrzebieg(unittest.TestCase):
    """Plik -> arkusz wynikow, jak krok 1 panelu."""

    @classmethod
    def setUpClass(cls):
        folder = nowa_piaskownica("csv_separator_na_koncu_wynik")
        cls.wyjscie = os.path.join(folder, "wyniki")
        os.makedirs(cls.wyjscie)
        plik = plik_tfa(os.path.join(folder, "085153.csv"))
        with redirect_stdout(io.StringIO()):
            A.parse_csv_generic(Path(plik), cls.wyjscie)
        cls.pliki = os.listdir(cls.wyjscie)

    def test_powstaje_plik_wynikow(self):
        """Nazwa zalezy od PZ w projekcie: '085153_wynik' albo '265_..._085153_opracowanie danych'."""
        self.assertEqual(len(self.pliki), 1)
        self.assertIn("085153", self.pliki[0])

    def test_czas_temperatura_wilgotnosc(self):
        df = pd.read_excel(os.path.join(self.wyjscie, self.pliki[0]))
        self.assertEqual(len(df), 10)
        self.assertEqual(pd.Timestamp(df["Czas"].iloc[0]), pd.Timestamp("2026-12-15 12:14"))
        self.assertAlmostEqual(df["Temperatura [°C]"].iloc[0], 27.4)
        self.assertAlmostEqual(df["Wilgotność [%RH]"].iloc[0], 48)


if __name__ == "__main__":
    unittest.main(verbosity=2)
