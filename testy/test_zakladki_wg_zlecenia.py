# -*- coding: utf-8 -*-
"""
Krok 3: nazwy zakladek wg punktow z PZ ZLECENIA przyrzadu, nie z calego folderu PZ.

Protokol 247 (komora CC, 11.12): SV-1962 ze zlecenia 242, nastawy 23/28, 22,9/58,
22,9/81,5, 22,9/58, 9,8/58,5, 35/57. Nazwy zakladek szly z punktow WSZYSTKICH PZ w folderu:
dla 22,9/81,5 najblizszy byl 23/80 z PZ 244, wiec zakladka dostala nazwe '23, 80', a punkt
23/85 zamowiony w PZ 242 — pusta zakladke '23, 85' (#ARG! w 'Wynikach').
"""

import os
import sys
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import generuj_arkusze as A
from wspolne import KORZEN

NASTAWY_247 = [(23.0, 28.0), (22.9, 58.0), (22.9, 81.5), (22.9, 58.0), (9.8, 58.5), (35.0, 57.0)]
PUNKTY_242 = [(10.0, 60.0), (23.0, 30.0), (23.0, 60.0), (23.0, 60.0), (23.0, 85.0), (35.0, 60.0)]
PUNKTY_244 = [(23.0, 10.0), (23.0, 60.0), (23.0, 80.0), (23.0, 60.0), (23.0, 30.0),
              (10.0, 60.0), (35.0, 60.0)]
NAZWY_242 = ["23, 30", "23, 60", "23, 85", "23, 60", "10, 60", "35, 60"]


def bloki(nastawy=NASTAWY_247):
    return [{"nazwa": f"{t:g}, {rh:g}", "block_idx": i, "nast_t": t, "nast_rh": rh,
             "L_dane": [1] * 5, "M_dane": [2] * 5, "K4_val": "data"}
            for i, (t, rh) in enumerate(nastawy)]


def ef():
    return {"E_dane": [23.0] * 5, "F_dane": [60.0] * 5}


def nazwy(lista):
    return [z["nazwa"] for z in lista]


class TestDopasowanie(unittest.TestCase):

    def test_punkty_zlecenia_242(self):
        self.assertEqual(A._dopasuj_nazwy_do_punktow(bloki(), PUNKTY_242), NAZWY_242)

    def test_wszystkie_pz_daja_23_80(self):
        """Tak bylo: punkty calego folderu, 23/80 z PZ 244 blizej nastawy 81,5."""
        self.assertEqual(A._dopasuj_nazwy_do_punktow(bloki(), PUNKTY_242 + PUNKTY_244)[2],
                         "23, 80")

    def test_blok_bez_punktu(self):
        self.assertEqual(A._dopasuj_nazwy_do_punktow(bloki([(50.0, 50.0)]), PUNKTY_242), [None])


class TestNazwyPrzyrzadu(unittest.TestCase):

    def test_przyrzad_242(self):
        wspolne = bloki()
        for zd in wspolne:
            zd["nazwa"] = "x"
        wynik = A._nazwy_zakladek_przyrzadu(wspolne, PUNKTY_242)
        self.assertEqual(nazwy(wynik), NAZWY_242)
        self.assertEqual(nazwy(wspolne), ["x"] * 6)          # slowniki protokolu bez zmian
        self.assertEqual(wynik[2]["block_idx"], 2)
        self.assertIn("23, 85", A.ZAKLADKI_Z_PZ)

    def test_bez_pz_bez_zmian(self):
        wspolne = bloki()
        self.assertIs(A._nazwy_zakladek_przyrzadu(wspolne, []), wspolne)

    def test_kazda_kopia_swoje_punkty(self):
        """Wsad z przyrzadami 242 i 244: ta sama nastawa, rozne punkty zamowione."""
        s2 = [{"E": "SV-1962"}, {"E": "CL-1318C"}]
        wg_serialu = {"SV-1962": PUNKTY_242, "CL-1318C": PUNKTY_244}
        with mock.patch.object(A, "_PZ_PUNKTY_PRZYRZADOW_CACHE", wg_serialu), \
                mock.patch.object(A, "ZAKLADKI_WSZYSTKICH_PUNKTOW_PZ", True), \
                mock.patch.object(A, "USUWAJ_PUSTE_BLOKI_KOPII_S3", True):
            wynik = A._zbuduj_dane_zakladek_per_kopia(bloki(), [[ef()] * 6, [ef()] * 6], s2)
        self.assertEqual(nazwy(wynik[0]), NAZWY_242)          # bez pustej '23, 85'
        self.assertEqual(nazwy(wynik[1])[2], "23, 80")
        self.assertFalse(any(z.get("bez_pomiarow") for z in wynik[0]))


class TestProtokolWgZlecen(unittest.TestCase):

    def setUp(self):
        self._cache = A._PZ_PUNKTY_CACHE
        A._PZ_PUNKTY_CACHE = None
        self.addCleanup(setattr, A, "_PZ_PUNKTY_CACHE", self._cache)

    def wczytaj(self, folder, zlecenia=None):
        if zlecenia == {"242"}:
            return PUNKTY_242
        return PUNKTY_242 + PUNKTY_244

    def test_tylko_pz_zlecen_protokolu(self):
        dz = bloki()
        with mock.patch.object(A.pz_dane, "wczytaj_punkty", side_effect=self.wczytaj) as m:
            A._nazwy_zakladek_z_pz(dz, {"242"})
        self.assertEqual(m.call_args.args[1], {"242"})
        self.assertEqual(nazwy(dz), NAZWY_242)

    def test_bez_zlecen_jak_dawniej(self):
        dz = bloki()
        with mock.patch.object(A.pz_dane, "wczytaj_punkty", side_effect=self.wczytaj) as m:
            A._nazwy_zakladek_z_pz(dz)
        self.assertIsNone(m.call_args.args[1])
        self.assertEqual(nazwy(dz)[2], "23, 80")

    def test_cache_osobno_dla_zlecen(self):
        with mock.patch.object(A.pz_dane, "wczytaj_punkty", side_effect=self.wczytaj) as m:
            A._pz_punkty_arkusze({"242"})
            A._pz_punkty_arkusze({"242"})
            A._pz_punkty_arkusze()
        self.assertEqual(m.call_count, 2)


PZ_242 = os.path.join(KORZEN, "PZ", "PZ 242_LA_TH_2026.pdf")
PZ_244 = os.path.join(KORZEN, "PZ", "PZ 244_LA_TH_2026.pdf")


@unittest.skipUnless(os.path.exists(PZ_242) and os.path.exists(PZ_244) and A.pz_dane._PDF_OK,
                     "brak prawdziwych PZ 242 i 244")
class TestPrawdziwePZ(unittest.TestCase):
    """SV-1962 (zlecenie 242) w protokole 247 przy folderze PZ z PZ 244."""

    def setUp(self):
        self._cache = (A._PZ_PUNKTY_CACHE, A._PZ_PUNKTY_PRZYRZADOW_CACHE, A.PZ_FOLDER_ARK)
        A._PZ_PUNKTY_CACHE = A._PZ_PUNKTY_PRZYRZADOW_CACHE = None
        A.PZ_FOLDER_ARK = os.path.dirname(PZ_242)

    def tearDown(self):
        A._PZ_PUNKTY_CACHE, A._PZ_PUNKTY_PRZYRZADOW_CACHE, A.PZ_FOLDER_ARK = self._cache

    def test_sv_1962(self):
        with mock.patch.object(A, "ZAKLADKI_WSZYSTKICH_PUNKTOW_PZ", True), \
                mock.patch.object(A, "USUWAJ_PUSTE_BLOKI_KOPII_S3", True):
            wynik = A._zbuduj_dane_zakladek_per_kopia(bloki(), [[ef()] * 6], [{"E": "SV-1962"}])
        self.assertEqual(nazwy(wynik[0]), NAZWY_242)

    def test_protokol_z_przyrzadami_242(self):
        dz = bloki()
        A._nazwy_zakladek_z_pz(dz, {"242"})
        self.assertEqual(nazwy(dz)[2], "23, 85")


# ── Krok 3 w Excelu: kopia protokolu 247 + caly folder PZ w piaskownicy ───────────────
SZYBKIE = os.environ.get("CC_TESTY_SZYBKIE", "").strip() in ("1", "true", "tak")
PROTOKOL_247 = "247_LA_TH_2026 - protokół CC.xlsx"


@unittest.skipIf(SZYBKIE, "CC_TESTY_SZYBKIE=1 — krok 3 (Excel COM) pominiety")
@unittest.skipUnless(os.path.exists(os.path.join(KORZEN, PROTOKOL_247))
                     and os.path.exists(PZ_242) and os.path.exists(PZ_244),
                     "brak protokolu 247 albo PZ 242 / 244")
class TestKrok3Excel(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        import glob
        import shutil
        from wspolne import PLIKI_ARKUSZE, nowa_piaskownica, uruchom_worker
        cls.glob = glob
        cls.folder = nowa_piaskownica("zakladki_wg_zlecenia", PLIKI_ARKUSZE, ["PZ"])
        shutil.copy2(os.path.join(KORZEN, PROTOKOL_247), os.path.join(cls.folder, PROTOKOL_247))
        cls.kod, cls.log = uruchom_worker("arkusze", cls.folder, {
            "CC_PROTOKOL": PROTOKOL_247, "GEN_WORD": "0"}, limit_s=1800)

    def test_krok_konczy_sie_sukcesem(self):
        self.assertEqual(self.kod, 0, self.log[-3000:])

    def test_zakladki_sv_1962_wg_pz_242(self):
        import openpyxl
        kopie = self.glob.glob(os.path.join(self.folder, "**", "242_LA_TH_2026 - ILAJ*SV-1962*.xlsx"),
                               recursive=True)
        self.assertEqual(len(kopie), 1, self.log[-3000:])
        wb = openpyxl.load_workbook(kopie[0])
        self.assertEqual(wb.sheetnames, ["23, 30", "23, 60", "23, 85", "23, 60 (2)", "10, 60",
                                         "35, 60", "Wyniki"])
        formuly = [wb["Wyniki"].cell(r, 2).value for r in range(4, 11)]
        self.assertFalse(any("23, 80" in str(f) for f in formuly), formuly)


if __name__ == "__main__":
    unittest.main(verbosity=2)
