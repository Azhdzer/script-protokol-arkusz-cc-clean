# -*- coding: utf-8 -*-
"""
Dane przyrzadu w swiadectwie (kroki 3 i 5) z PZ, gdy przyrzad tam jest.

Zlecenie 264: Dostmann H560 odczytywany ze zdjec, Strona 2 wpisana recznie — wytworca
'GmbH', nr ewid. 14952 jako nr fabryczny. PZ: 'Termohigrometr typ: H560, nr ewid.: 14952,
wytworca: Dostmann electronic GmbH' (bez nr fabr.). Swiadectwo ma isc za PZ.
"""

import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import generuj_arkusze as A
import pz_dane as P


def mapa(*przyrzady):
    m = P.MapaNumerow()
    for p in przyrzady:
        for n in (p.nr_fabr, p.nr_ewid):
            if n:
                m.setdefault(P.normalizuj_serial(n), p)
    return m


H560 = P.PZPrzyrzad(nr_zlecenia="264", wytworca="Dostmann electronic GmbH", typ="H560",
                    nr_ewid="14952", komora=True)
APONE = P.PZPrzyrzad(nr_zlecenia="242", wytworca="APONE", typ="Wi-S00R0SB",
                     nr_fabr="L/210830/04", nr_ewid="SV-1962", komora=True)
TESTO = P.PZPrzyrzad(nr_zlecenia="267", wytworca="Testo", typ="testo 174T",
                     nr_fabr="86182455", nr_ewid="LA/P-A-1337-WS", komora=True)


class _ZPZ(unittest.TestCase):
    def setUp(self):
        self._pz = A._PZ_CACHE
        A._PZ_CACHE = mapa(H560, APONE, TESTO)

    def tearDown(self):
        A._PZ_CACHE = self._pz


class TestDanePrzyrzadu(_ZPZ):

    def test_zlecenie_264_pomylone_numery(self):
        d = A.dane_przyrzadu_do_swiadectwa({"B": "GmbH", "D": "H560", "E": 14952.0, "F": "-"}, "14952")
        self.assertEqual((d["wytworca"], d["typ"], d["nr_fabr"], d["nr_ewid"], d["zrodlo"]),
                         ("Dostmann electronic GmbH", "H560", "", "14952", "PZ"))
        self.assertEqual({k for k, _a, _b in d["roznice"]}, {"wytworca", "nr_fabr", "nr_ewid"})

    def test_nazwa_pliku_bez_ukosnikow(self):
        d = A.dane_przyrzadu_do_swiadectwa(
            {"B": "APONE", "D": "Wi-S00R0SB", "E": "L/210830/04", "F": "SV-1962"}, "L_210830_04")
        self.assertEqual(d["nr_fabr"], "L/210830/04")

    def test_typ_bez_producenta_jak_strona2(self):
        d = A.dane_przyrzadu_do_swiadectwa({"B": "Testo", "D": "174T", "E": "86182455",
                                            "F": "LA/P-A-1337-WS"}, "86182455")
        self.assertEqual((d["typ"], d["roznice"]), ("174T", []))

    def test_bez_pz_strona2_jak_dawniej(self):
        d = A.dane_przyrzadu_do_swiadectwa({"B": "Rotronic", "D": "HL-1D", "E": "999", "F": "Q/1"}, "999")
        self.assertEqual((d["wytworca"], d["typ"], d["nr_fabr"], d["nr_ewid"], d["zrodlo"]),
                         ("Rotronic", "HL-1D", "999", "Q/1", "Strona 2"))


class TestFragmentNrFabr(unittest.TestCase):

    def test_usuwany_fragment(self):
        from docx import Document
        doc = Document()
        doc.add_paragraph("Termohigrometr (rejestrator) typ: [typ], nr fabr.: [nr_fabr], "
                          "nr ewid.: [nr_ewid], wytwórca: [wytworca].")
        for f in A._FRAGMENTY_NR_FABR:
            A._zastap_tekst_w_dok(doc, f, "")
        for k, v in {"[typ]": "H560", "[nr_ewid]": "14952", "[wytworca]": "Dostmann electronic GmbH"}.items():
            A._zastap_tekst_w_dok(doc, k, v)
        self.assertEqual(doc.paragraphs[0].text, "Termohigrometr (rejestrator) typ: H560, "
                         "nr ewid.: 14952, wytwórca: Dostmann electronic GmbH.")


if __name__ == "__main__":
    unittest.main(verbosity=2)
