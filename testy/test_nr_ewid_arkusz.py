# -*- coding: utf-8 -*-
"""
Krok 3: nr ewidencyjny przyrzadu w naglowku arkusza obliczeniowego.

Wiersz 6: 'nr fabr.:' + G6. Wiersz nizej krok 3 wpisuje drugi numer z protokolu (Strona 2
kol. F) albo z PZ, a etykiete F7 wybiera z listy rozwijanej szablonu (AK199:AK207) wg tego,
jak numer nazywa PZ: 'nr ewid.:' (PZ 243, 267), 'nr wew.:' (PZ 242, 244, 256) ->
'nr wewn.:', 'nr inw.:' -> 'nr inwent.:'. Zlecenie 267 (Testo 174T, nr fabr.: 86182455,
nr ewid.: LA/P-A-1337-WS) — wpisywane dotad recznie.
"""

import glob
import os
import shutil
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl

import generuj_arkusze as G
import pz_dane
from wspolne import KORZEN, PLIKI_ARKUSZE, nowa_piaskownica, uruchom_worker

# Pozycje listy F6:F8 w szablonie (AK199:AK207)
LISTA_SZABLONU = ['nr fabr.:', 'nr ewid.:', 'nr ident.:', 'nr inwent.:', 'nr porządkowy:',
                  'nr wewn.:', 'nr:', 'nr nadany:', 'kod:']


class TestEtykietaZPZ(unittest.TestCase):
    """pz_dane zapamietuje, pod jaka etykieta PZ podaje nr ewidencyjny."""

    def przyrzady(self, tekst):
        return pz_dane._parsuj_wpis(tekst, "267")

    def test_nr_ewid(self):
        p, = self.przyrzady("Termometr typ: testo 174T, nr fabr.: 86182455, "
                            "nr ewid.: LA/P-A-1337-WS, wytwórca: Testo.")
        self.assertEqual((p.nr_ewid, p.ewid_etykieta), ("LA/P-A-1337-WS", "nr ewid."))

    def test_nr_wew(self):
        p, = self.przyrzady("Termohigrometr typ: Wi-S00R0SB, nr fabr.: L/210621/02, "
                            "nr wew.: CL-1318C, wytwórca: APONE.")
        self.assertEqual((p.nr_ewid, p.ewid_etykieta), ("CL-1318C", "nr wew."))

    def test_skrot_zleceniodawcy(self):
        p, = self.przyrzady("Termohigrometr typ: TERMIOPLUS, nr fabr.: 5000722, "
                            "nr CLDK: CLDK/B-49, wytwórca: Termoprodukt.")
        self.assertEqual((p.nr_ewid, p.ewid_etykieta), ("CLDK/B-49", "nr CLDK"))

    def test_wypunktowane(self):
        ps = self.przyrzady("Termometr (rejestrator, 2 szt.) typ: testo 175T2,\n"
                            "• nr fabr.: 40118669, nr inw.: Q/LOG/36,\n"
                            "• nr fabr.: 40118614, nr inw.: Q/LOG/37\nwytwórca: Testo.")
        self.assertEqual([(p.nr_ewid, p.ewid_etykieta) for p in ps],
                         [("Q/LOG/36", "nr inw."), ("Q/LOG/37", "nr inw.")])

    def test_numer_w_nawiasie_bez_etykiety(self):
        ps = self.przyrzady("Termohigrometr typ: 175H1, nr fabr.: 36668832 (H1), "
                            "36679283 (H2), wytwórca: Testo.")
        self.assertEqual([(p.nr_ewid, p.ewid_etykieta) for p in ps], [("H1", ""), ("H2", "")])

    def test_bez_ewidencyjnego(self):
        p, = self.przyrzady("Termometr typ: M1, nr fabr.: TMM160500502, wytwórca: Tempmate.")
        self.assertEqual((p.nr_ewid, p.ewid_etykieta), ("", ""))


class TestPozycjaListy(unittest.TestCase):

    def test_mapowanie(self):
        for etykieta, pozycja in [("nr ewid.", "nr ewid.:"), ("nr ewid .", "nr ewid.:"),
                                  ("nr ewidencyjny", "nr ewid.:"),
                                  ("identification number", "nr ewid.:"),
                                  ("nr wew.", "nr wewn.:"), ("nr wewn.", "nr wewn.:"),
                                  ("nr inw.", "nr inwent.:"), ("nr ident.", "nr ident.:"),
                                  ("nr porządkowy", "nr porządkowy:"),
                                  ("nr nadany", "nr nadany:"), ("kod", "kod:"),
                                  ("nr CLDK", "nr ewid.:"), ("", "nr ewid.:"), (None, "nr ewid.:")]:
            with self.subTest(etykieta=etykieta):
                self.assertEqual(G.etykieta_numeru_arkusza(etykieta), pozycja)

    def test_zawsze_pozycja_listy_szablonu(self):
        for _w, pozycja in G._ETYKIETY_LISTY_NUMERU:
            self.assertIn(pozycja, LISTA_SZABLONU)
        self.assertIn(G.ETYKIETA_NR_EWID, LISTA_SZABLONU)


class _Dev:
    def __init__(self, nr_ewid, ewid_etykieta):
        self.nr_ewid, self.ewid_etykieta = nr_ewid, ewid_etykieta


class TestKomorki(unittest.TestCase):

    def setUp(self):
        self._pz = G._PZ_CACHE
        G._PZ_CACHE = {"86182455": _Dev("LA/P-A-1337-WS", "nr ewid."),
                       "L/210621/02": _Dev("CL-1318C", "nr wew."),
                       "CL-1318C": _Dev("CL-1318C", "nr wew.")}

    def tearDown(self):
        G._PZ_CACHE = self._pz

    def test_zlecenie_267(self):
        self.assertEqual(G.komorki_numeru_ewid({"E": "86182455", "F": "LA/P-A-1337-WS"}),
                         {"C7": "=C6", "F7": "nr ewid.:", "G7": "'LA/P-A-1337-WS"})

    def test_etykieta_wg_pz(self):
        self.assertEqual(G.komorki_numeru_ewid({"E": "L/210621/02", "F": "CL-1318C"})["F7"],
                         "nr wewn.:")

    def test_numer_z_pz_gdy_strona2_pusta(self):
        for f in (None, "", "-"):
            self.assertEqual(G.komorki_numeru_ewid({"E": 86182455.0, "F": f})["G7"],
                             "'LA/P-A-1337-WS")

    def test_bez_pz_domyslnie_nr_ewid(self):
        self.assertEqual(G.komorki_numeru_ewid({"E": "999", "F": "X-1"}),
                         {"C7": "=C6", "F7": "nr ewid.:", "G7": "'X-1"})

    def test_brak_ewidencyjnego(self):
        for f in (None, "", "-"):
            self.assertEqual(G.komorki_numeru_ewid({"E": "999", "F": f}), {})

    def test_ten_sam_numer_co_fabryczny(self):
        self.assertEqual(G.komorki_numeru_ewid({"E": "CL-1318C", "F": "CL-1318C"}), {})

    def test_bez_fabrycznego_tylko_etykieta_f6(self):
        """Nr ewidencyjny stoi wtedy w G6 (nazwa kopii), zmienia sie tylko etykieta."""
        self.assertEqual(G.komorki_numeru_ewid({"E": "-", "F": "CL-1318C"}), {"F6": "nr wewn.:"})


# ── Krok 3 w Excelu: protokol zlecenia 267 (kopia zapasowa) w piaskownicy ─────────────
SZYBKIE = os.environ.get("CC_TESTY_SZYBKIE", "").strip() in ("1", "true", "tak")
PROTOKOLY_267 = sorted(glob.glob(os.path.join(KORZEN, "267_LA_TH_2026 - protokół CC-04*.xlsx"))
                       + glob.glob(os.path.join(KORZEN, "kopie_zapasowe",
                                                "267_LA_TH_2026 - protokół CC-04*.xlsx")))
PZ_267 = sorted(glob.glob(os.path.join(KORZEN, "PZ", "PZ 267_*.pdf")))


@unittest.skipIf(SZYBKIE, "CC_TESTY_SZYBKIE=1 — krok 3 (Excel COM) pominiety")
@unittest.skipUnless(PROTOKOLY_267 and PZ_267, "brak protokolu albo PZ zlecenia 267")
class TestKrok3Excel(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.folder = nowa_piaskownica("nr_ewid_arkusz", PLIKI_ARKUSZE)
        os.makedirs(os.path.join(cls.folder, "PZ"))
        shutil.copy2(PZ_267[-1], os.path.join(cls.folder, "PZ"))
        cls.protokol = "267_LA_TH_2026 - protokół CC-04.xlsx"
        shutil.copy2(PROTOKOLY_267[-1], os.path.join(cls.folder, cls.protokol))
        cls.kod, cls.log = uruchom_worker("arkusze", cls.folder, {
            "CC_PROTOKOL": cls.protokol, "GEN_WORD": "0"}, limit_s=1800)

    def test_krok_konczy_sie_sukcesem(self):
        self.assertEqual(self.kod, 0, self.log[-3000:])

    def test_nr_ewid_w_naglowku_kazdej_zakladki(self):
        kopie = glob.glob(os.path.join(self.folder, "**", "267_LA_TH_2026 - ILAJ*86182455*.xlsx"),
                          recursive=True)
        self.assertEqual(len(kopie), 1, self.log[-3000:])
        wb = openpyxl.load_workbook(kopie[0])
        zakladki = [ws for ws in wb.worksheets if ws["G6"].value not in (None, "")]
        self.assertTrue(zakladki)
        for ws in zakladki:
            with self.subTest(zakladka=ws.title):
                self.assertEqual(str(ws["G6"].value), "86182455")
                self.assertEqual(ws["F6"].value, "nr fabr.:")
                self.assertEqual((ws["C7"].value, ws["F7"].value, ws["G7"].value),
                                 ("=C6", "nr ewid.:", "LA/P-A-1337-WS"))
                self.assertEqual(ws["G8"].value, '=IF(C8="-","-","")')   # wiersz 8 bez zmian


if __name__ == "__main__":
    unittest.main(verbosity=2)
