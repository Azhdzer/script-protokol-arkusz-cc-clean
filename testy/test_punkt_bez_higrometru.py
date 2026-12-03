# -*- coding: utf-8 -*-
"""
Zmiana nastawy RH w trakcie punktu temperatury, gdy w pliku nie ma higrometru (zlecenie 258).

Mierzone byly same termometry Efento, higrometr wzorcowy nie byl podlaczony (tdp = 'brak'
w calym pliku). Punkt 8 °C: najpierw nastawa 8,3 °C / 30 % (99 min), potem wilgotnosc
wylaczona, 8,3 °C / 0 % (82 min). Zmiana RH dzielila punkt na dwa odcinki krotsze niz
2 h i zaden nie stawal sie oknem, choc temperatura stala 3 h.

Wilgotnosci bez higrometru nie da sie wzorcowac, wiec zmiana nastawy RH przy tej samej
temperaturze nie dzieli wtedy punktu. Zostaje wyjatek postoju (T pokojowa, niska RH) —
jak w _process_segment.
"""

import datetime
import io
import os
import sys
import unittest
from contextlib import redirect_stdout

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import generuj_obserwacje as G

START = datetime.datetime(2026, 12, 2, 5, 0)


def wiersze(odcinki, higrometr=False, start=START):
    """
    Plik CC: odcinki = [(T, RH_nastawa, RH_odczyt, minut[, T_odczyt]), ...];
    bez T_odczyt komora trzyma nastawe temperatury.
    """
    rows, t = [], start
    k = "0.05" if higrometr else "brak"
    for temp, rh_zad, rh_odcz, minut, *t_odcz in odcinki:
        t_kom = t_odcz[0] if t_odcz else temp
        for _ in range(minut):
            rows.append([t.strftime("%Y-%m-%d %H:%M:%S"), str(temp), str(rh_zad),
                         str(t_kom), str(rh_odcz), "108.6", "5.1", str(temp),
                         str(rh_odcz), str(temp), k, "0.02"])
            t += datetime.timedelta(minutes=1)
    return rows


def okna(odcinki, higrometr=False):
    data = G._prepare_data(wiersze(odcinki, higrometr))
    bufor = io.StringIO()
    with redirect_stdout(bufor):
        w = G._find_all_analysis_windows(data, G.STABILIZACJA_MIN)
    return data, w, bufor.getvalue()


def opis(data, w):
    return [(data[si][1], data[si][2], data[si][0].strftime("%H:%M"),
             data[ei - 1][0].strftime("%H:%M")) for si, ei in w]


# Ksztalt pliku 258: punkt na poczatek (zeby 8,3 nie byl pierwszym odcinkiem pliku),
# 8,3 / 30 -> 8,3 / 0, potem 2,3 / 0.
PRZEBIEG_258 = [
    (20.0, 0.0, 40.0, 150),     # 05:00–07:29
    (8.3, 30.0, 42.0, 99),      # 07:30–09:08
    (8.3, 0.0, 60.0, 82),       # 09:09–10:30
    (2.3, 0.0, 70.0, 200),      # 10:31–13:50
]


class TestPunktBezHigrometru(unittest.TestCase):

    def test_zmiana_rh_nie_dzieli_punktu(self):
        data, w, log = okna(PRZEBIEG_258)
        self.assertEqual(opis(data, w), [
            (20.0, 0.0, "07:00", "07:29"),
            (8.3, 0.0, "09:30", "10:30"),   # 2 h od poczatku 8,3 / 30 — juz na RH 0
            (2.3, 0.0, "12:31", "13:50"),
        ])
        self.assertIn("nastawa RH 30 -> 0 o 09:09 nie dzieli punktu", log)

    def test_odczyt_rh_daleko_od_30_nie_blokuje_wejscia(self):
        # Punkt liczony jako tylko-temperatura: start 2 h po wejsciu TEMPERATURY,
        # a nie 'brak wejscia' przez odczyt RH 42 % przy nastawie 30 %.
        # Komora dochodzi do 8,3 °C dopiero o 08:00 -> okno od 10:00 (bez tej reguly
        # 'brak wejscia' liczyl 2 h od poczatku odcinka: 09:30).
        data, w, _ = okna([(20.0, 0.0, 40.0, 150), (8.3, 30.0, 80.0, 30, 12.0),
                           (8.3, 30.0, 80.0, 30), (8.3, 0.0, 60.0, 150)])
        self.assertEqual(opis(data, w)[1][:3], (8.3, 0.0, "10:00"))

    def test_rh_0_potem_30_tez_jeden_punkt(self):
        data, w, _ = okna([(20.0, 0.0, 40.0, 150), (8.3, 0.0, 60.0, 90),
                           (8.3, 30.0, 42.0, 90), (2.3, 0.0, 70.0, 200)])
        self.assertEqual([o[:2] for o in opis(data, w)], [(20.0, 0.0), (8.3, 30.0), (2.3, 0.0)])

    def test_z_higrometrem_zmiana_rh_dalej_dzieli(self):
        data, w, log = okna(PRZEBIEG_258, higrometr=True)
        self.assertEqual([o[:2] for o in opis(data, w)], [(20.0, 0.0), (2.3, 0.0)])
        self.assertNotIn("nie dzieli punktu", log)

    def test_postoj_nie_dokleja_sie_do_punktu(self):
        # 23 °C / 0 % (punkt), potem postoj 23 °C / 30 % — dwa osobne odcinki.
        data, w, log = okna([(23.0, 0.0, 40.0, 150), (23.0, 30.0, 45.0, 600)])
        self.assertEqual(opis(data, w)[0], (23.0, 0.0, "07:00", "07:29"))
        self.assertNotIn("nie dzieli punktu", log)

    def test_zmiana_temperatury_dalej_dzieli(self):
        data, w, _ = okna([(20.0, 0.0, 40.0, 150), (8.3, 30.0, 42.0, 99),
                           (5.3, 0.0, 60.0, 82), (2.3, 0.0, 70.0, 200)])
        self.assertEqual([o[:2] for o in opis(data, w)], [(20.0, 0.0), (2.3, 0.0)])

    def test_rh_bez_znaczenia(self):
        self.assertTrue(G._rh_bez_znaczenia(8.3, 30.0))
        self.assertTrue(G._rh_bez_znaczenia(23.0, 0.0))
        self.assertTrue(G._rh_bez_znaczenia(23.0, 60.0))
        self.assertFalse(G._rh_bez_znaczenia(23.0, 30.0))   # postoj / suszenie
        self.assertFalse(G._rh_bez_znaczenia(None, 30.0))
        self.assertFalse(G._rh_bez_znaczenia(8.3, None))


if __name__ == "__main__":
    unittest.main()
