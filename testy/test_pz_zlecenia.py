# -*- coding: utf-8 -*-
"""
Krok 2 bierze punkty i przyrzady tylko z PZ zlecen biezacego pomiaru.

Folder PZ zbiera PDF-y kolejnych zlecen (242, 243, 244, 245, 256 naraz). Pomiar 244
(CC-04, 08-09.12) bral je WSZYSTKIE: protokol mial 47 przyrzadow zamiast 2, punkt 23/30
z PZ 242 trafil do protokolu jako zamowiony, a przyrzady 242/243 mialy wyszarzone
punkty 23/10 i 23/80 zamowione w PZ 244. Numer zlecenia pomiaru jest w nazwie TXT.
"""

import os
import sys
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pz_dane as P
from wspolne import KORZEN, nowa_piaskownica

# Tresc udawanych PZ: nazwa pliku -> (linia zlecen, sekcja punktow)
TRESC = {
    "PZ 242_LA_TH_2026.pdf": ("242/LA/TH/2026",
                              "(10 °C, 60 %rh); (23 °C, 30 %rh); (23 °C, 60 %rh)"),
    "PZ 244_LA_TH_2026.pdf": ("244/LA/TH/2026",
                              "(23 °C, 10 %rh); (23 °C, 60 %rh); (23 °C, 80 %rh)"),
    # wspolny PZ dwoch zlecen pod nazwa jednego z nich
    "PZ 182_LA_TH_2026.pdf": ("182/LA/TH/2026; 425/LA/TH/2026", "(25 °C, 50 %rh)"),
}


class _Strona:
    def __init__(self, tekst):
        self.tekst = tekst

    def extract_text(self):
        return self.tekst


def _czytnik(path):
    """Udawany PdfReader: tekst PZ wg nazwy pliku (puste pliki w piaskownicy)."""
    linia, punkty = TRESC.get(os.path.basename(path), ("", ""))
    tekst = (f"Numer zlecenia laboratorium: {linia}\n"
             f"Zakres wzorcowania:\n{punkty}\nTermin wykonania: 2026-12-31\n")
    return mock.Mock(pages=[_Strona(tekst)])


def _przyrzad(nr, serial):
    return P.PZPrzyrzad(nr_zlecenia=nr, nr_fabr=serial, komora=True)


# parsuj_pdf wg nazwy pliku: ten sam przyrzad 'WSPOLNY' jest w PZ 242 i 244
PRZYRZADY = {
    "PZ 242_LA_TH_2026.pdf": [_przyrzad("242", "A242"), _przyrzad("242", "WSPOLNY")],
    "PZ 244_LA_TH_2026.pdf": [_przyrzad("244", "B244"), _przyrzad("244", "WSPOLNY")],
    "PZ 182_LA_TH_2026.pdf": [_przyrzad("182", "C182")],
}


class _Baza(unittest.TestCase):

    def setUp(self):
        P._ZLECENIA_PZ_CACHE.clear()
        self.folder = nowa_piaskownica("pz_zlecenia")
        for nazwa in TRESC:
            open(os.path.join(self.folder, nazwa), "wb").close()
        lata = [mock.patch.object(P, "PdfReader", side_effect=_czytnik, create=True),
                mock.patch.object(P, "_PDF_OK", True),
                mock.patch.object(P, "parsuj_pdf",
                                  side_effect=lambda p: list(PRZYRZADY[os.path.basename(p)]))]
        for lata_ in lata:
            lata_.start()
            self.addCleanup(lata_.stop)
        self.addCleanup(P._ZLECENIA_PZ_CACHE.clear)

    def nazwy(self, pliki):
        return [os.path.basename(p) for p in pliki]


class TestNumeryZlecen(unittest.TestCase):

    def test_numer_pomiaru(self):
        self.assertEqual(P.numery_zlecen("244"), {"244"})
        self.assertEqual(P.numery_zlecen("242, 245, 256"), {"242", "245", "256"})
        self.assertEqual(P.numery_zlecen("119_141_147"), {"119", "141", "147"})

    def test_zera_wiodace_i_puste(self):
        self.assertEqual(P.numery_zlecen("049"), {"49"})
        self.assertEqual(P.numery_zlecen(""), set())
        self.assertEqual(P.numery_zlecen(None), set())


class TestZleceniaPZ(_Baza):

    def test_z_nazwy_i_tresci(self):
        self.assertEqual(P.zlecenia_pz(os.path.join(self.folder, "PZ 244_LA_TH_2026.pdf")),
                         {"244"})

    def test_wspolny_pz_kilku_zlecen(self):
        """Numer drugiego zlecenia jest tylko w tresci PZ."""
        self.assertEqual(P.zlecenia_pz(os.path.join(self.folder, "PZ 182_LA_TH_2026.pdf")),
                         {"182", "425"})

    def test_nazwa_innej_pracowni(self):
        """Skrot do PZ z folderu innego zlecenia ('552/LA/T')."""
        sciezka = os.path.join(self.folder, "PZ 552_LA_T_2026.pdf")
        open(sciezka, "wb").close()
        self.assertEqual(P.zlecenia_pz(sciezka), {"552"})


class TestPodzialPZ(_Baza):

    def pliki(self):
        return P.pliki_pz(self.folder)

    def test_biezace_zlecenie(self):
        pas, poz = P.podziel_pz_wg_zlecen(self.pliki(), {"244"})
        self.assertEqual(self.nazwy(pas), ["PZ 244_LA_TH_2026.pdf"])
        self.assertEqual(self.nazwy(poz), ["PZ 182_LA_TH_2026.pdf", "PZ 242_LA_TH_2026.pdf"])

    def test_kilka_zlecen(self):
        pas, _poz = P.podziel_pz_wg_zlecen(self.pliki(), {"242", "425"})
        self.assertEqual(self.nazwy(pas), ["PZ 182_LA_TH_2026.pdf", "PZ 242_LA_TH_2026.pdf"])

    def test_brak_pasujacego_bierze_wszystkie(self):
        pas, poz = P.podziel_pz_wg_zlecen(self.pliki(), {"999"})
        self.assertEqual(len(pas), 3)
        self.assertEqual(poz, [])

    def test_bez_numeru_bierze_wszystkie(self):
        for z in (None, set()):
            pas, poz = P.podziel_pz_wg_zlecen(self.pliki(), z)
            self.assertEqual((len(pas), poz), (3, []))


class TestWczytywanieWgZlecen(_Baza):

    def test_punkty_tylko_z_pz_pomiaru(self):
        punkty = P.wczytaj_punkty(self.folder, {"244"})
        self.assertIn((23.0, 10.0), punkty)
        self.assertIn((23.0, 80.0), punkty)
        self.assertNotIn((23.0, 30.0), punkty)      # z PZ 242

    def test_punkty_bez_zlecen_jak_dawniej(self):
        punkty = P.wczytaj_punkty(self.folder)
        self.assertIn((23.0, 30.0), punkty)
        self.assertIn((23.0, 10.0), punkty)

    def test_lista_przyrzadow_tylko_z_pz_pomiaru(self):
        mapa, lista = P.wczytaj_pz(self.folder, {"244"})
        self.assertEqual(sorted(p.nr_fabr for p in lista), ["B244", "WSPOLNY"])
        # mapa zna tez przyrzady innych zlecen (plik wynikow moze do nich nalezec) ...
        self.assertEqual(mapa["A242"].nr_zlecenia, "242")
        # ... ale przy wspolnym numerze wygrywa PZ biezacego zlecenia
        self.assertEqual(mapa["WSPOLNY"].nr_zlecenia, "244")

    def test_wspolny_przyrzad_bez_zlecen_pierwszy_pz(self):
        mapa, lista = P.wczytaj_pz(self.folder)
        self.assertEqual(len(lista), 5)
        self.assertEqual(mapa["WSPOLNY"].nr_zlecenia, "242")

    def test_punkty_przyrzadu_z_pz_biezacego(self):
        mapa = P.wczytaj_punkty_przyrzadow(self.folder, {"244"})
        self.assertIn((23.0, 80.0), mapa["WSPOLNY"])
        self.assertNotIn((23.0, 30.0), mapa["WSPOLNY"])
        self.assertIn((23.0, 30.0), mapa["A242"])   # inne zlecenia nadal znane

    def test_klucze_przyrzadow(self):
        _mapa, lista = P.wczytaj_pz(self.folder, {"244"})
        self.assertEqual(P.klucze_przyrzadow(lista), {"B244", "WSPOLNY"})
        self.assertEqual(P.klucze_przyrzadow(None), set())


PZ_244 = os.path.join(KORZEN, "PZ", "PZ 244_LA_TH_2026.pdf")


@unittest.skipUnless(os.path.exists(PZ_244) and P._PDF_OK, "brak prawdziwego PZ 244")
class TestPrawdziwyFolderPZ(unittest.TestCase):
    """Pomiar 244 przy folderze PZ z kilkoma zleceniami."""

    def test_pomiar_244(self):
        folder = os.path.dirname(PZ_244)
        punkty = P.wczytaj_punkty(folder, {"244"})
        self.assertIn((23.0, 10.0), punkty)
        self.assertIn((23.0, 80.0), punkty)
        self.assertNotIn((23.0, 30.0), punkty)
        _mapa, lista = P.wczytaj_pz(folder, {"244"})
        self.assertTrue(lista)
        self.assertEqual({p.nr_zlecenia for p in lista}, {"244"})


if __name__ == "__main__":
    unittest.main(verbosity=2)
