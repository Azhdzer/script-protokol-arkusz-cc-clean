# -*- coding: utf-8 -*-
"""
Krok 6b — porownanie wynikow arkuszy obliczeniowych (porownaj_wyniki.py).

Zlecenie 243: te same przyrzady policzone z protokolu komory CC-04 i z protokolu
komory CC. Uzytkownik chce dla kazdego przyrzadu (nr fabryczny i ewidencyjny na
gorze) obie tabele 'Wyniki' obok siebie, wszystkie przyrzady w jednym Excelu
i kilka przyrzadow na stronie A4.

Arkusze w testach sa sztuczne (numery i wartosci zmyslone), ale maja uklad
'Wynikow' zwyklego szablonu: B:I (t + RH) i O:R (t) z formulami ='<zakladka>'!D239
oraz wartosciami zapisanymi przez Excela (tu: dopisanymi do XML).
"""

import io
import os
import re
import sys
import unittest
import zipfile
from contextlib import redirect_stdout
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl

import porownaj_wyniki as P
from wspolne import nowa_piaskownica

NAGL_BI = [("Wartość wielkości odniesienia", "t", "°C"), (None, "RH", "%"),
           ("Zmierzona wartość wielkości", "tm", "°C"), (None, "RHm", "%"),
           ("Poprawka", "Δt", "°C"), (None, "ΔRH", "%"),
           ("Niepewność pomiaru", "Ut", "°C"), (None, "URH", "%")]
NAGL_OR = [("Wartość temperatury odniesienia", "t", "°C"),
           ("Zmierzona wartość temperatury", "tm", "°C"), ("Poprawka", "Δt", "°C"),
           ("Niepewność pomiaru", "U", "°C")]
ZRODLA_BI = ["D239", "E239", "F239", "G239", "H239", "I239", "J239", "K239"]
ZRODLA_OR = ["D246", "E246", "F246", "G246"]
BLAD = "#VALUE!"


def siatka_wynikow(punkty_bi, punkty_or, histereza=1.3):
    """
    (formuly, wartosci, formaty) zakladki 'Wyniki' jak w szablonie.
    punkty_*: [(zakladka, [wartosci])] — wartosci None = komorka bez zapisanej wartosci.
    """
    n_w, n_k = 30, 19
    f = [[None] * n_k for _ in range(n_w)]
    w = [[None] * n_k for _ in range(n_w)]
    fm = [["General"] * n_k for _ in range(n_w)]
    for c0, nagl in ((1, NAGL_BI), (14, NAGL_OR)):
        for j, (g, s, j_) in enumerate(nagl):
            w[0][c0 + j], w[1][c0 + j], w[2][c0 + j] = g, s, j_
    for c0, zrodla, punkty in ((1, ZRODLA_BI, punkty_bi), (14, ZRODLA_OR, punkty_or)):
        for i, (zakl, wartosci) in enumerate(punkty):
            for j, (kom, v) in enumerate(zip(zrodla, wartosci)):
                f[3 + i][c0 + j] = f"='{zakl}'!{kom}"
                w[3 + i][c0 + j] = v
    f[26][9] = "=ABS(VALUE('25, 60'!E219)-VALUE('25, 60 (2)'!E219))"
    w[27][8], w[27][9] = "histereza:", histereza
    w[27][0], w[27][5] = "ODLEGŁOŚĆ OD CZUJNIKA WZORCOWEGO", "≤ 4 cm"
    return f, w, fm


def wiersz_bi(t, rh, dt, drh):
    return [str(t), str(rh), str(t), str(rh + 1), str(dt), str(drh), "0.2", "1.0"]


def wiersz_or(t, dt):
    return [str(t), str(t), str(dt), "0.2"]


# ─── Sztuczny arkusz obliczeniowy z zapisanymi wartosciami ───────────────────

_RE_FORMULA = re.compile(r'<c r="([A-Z]+\d+)"([^>]*)><f>(.*?)</f><v\s*/?>(?:</v>)?</c>', re.S)


def zapisz_arkusz(sciezka, zlecenie, nr_fabr, punkty_bi, punkty_or, histereza=1.3):
    """Arkusz z zakladkami punktow (E4, G6 jak z kroku 3) i 'Wynikami' z wartosciami."""
    f, w, fm = siatka_wynikow(punkty_bi, punkty_or, histereza)
    wb = openpyxl.Workbook()
    nazwy = sorted({z for z, _w in punkty_bi + punkty_or}) or ["25, 25"]
    pierwsza = wb.active
    pierwsza.title = nazwy[0]
    for n in nazwy[1:]:
        wb.create_sheet(n)
    for ws in wb.worksheets:
        ws["E4"], ws["G6"] = zlecenie, nr_fabr
    ws = wb.create_sheet("Wyniki")
    zapisane = {}
    for r in range(len(f)):
        for c in range(len(f[r])):
            adres = f"{openpyxl.utils.get_column_letter(c + 1)}{r + 1}"
            if f[r][c]:
                ws[adres] = f[r][c]
                zapisane[adres] = w[r][c]
            elif w[r][c] is not None:
                ws[adres] = w[r][c]
    wb.save(sciezka)
    _dopisz_wartosci(sciezka, f"xl/worksheets/sheet{len(wb.worksheets)}.xml", zapisane)


def _dopisz_wartosci(sciezka, arkusz_xml, wartosci):
    """Wartosci formul, jakie zapisuje Excel: tekst (t="str"), liczba, blad (t="e")."""
    def zamien(m):
        adres, atr, formula = m.group(1), m.group(2), m.group(3)
        v = wartosci.get(adres)
        if v is None:
            return m.group(0)
        if isinstance(v, str):
            typ = ' t="e"' if v.startswith("#") else ' t="str"'
            return f'<c r="{adres}"{atr}{typ}><f>{formula}</f><v>{v}</v></c>'
        return f'<c r="{adres}"{atr}><f>{formula}</f><v>{v}</v></c>'

    tmp = sciezka + ".tmp"
    with zipfile.ZipFile(sciezka) as zr, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zw:
        for wpis in zr.infolist():
            dane = zr.read(wpis.filename)
            if wpis.filename == arkusz_xml:
                dane = _RE_FORMULA.sub(zamien, dane.decode("utf-8")).encode("utf-8")
            zw.writestr(wpis, dane)
    os.replace(tmp, sciezka)


def nazwa(poz, nr, ewid=""):
    return (f"243_LA_TH_2026 - ILAJ 5.4_11#21 - Wzór ark. obl.Wer.12 z 17.06.2026 - {poz} - "
            f"{nr}" + (f" - {ewid}" if ewid else "") + ".xlsx")


PELNY_BI = [("25, 25", wiersz_bi(24.9, 24.7, 0.0, -4.3)), ("25, 60", wiersz_bi(24.9, 60.8, 0.0, -1.0)),
            ("60, 25", wiersz_bi(59.6, 25.2, -0.1, -1.2))]
PELNY_OR = [("-20, -", wiersz_or(-20.3, -0.2)), ("25, 60", wiersz_or(24.9, 0.0)),
            ("70, -", wiersz_or(70.1, -0.1))]
# Komplet 'CC': same punkty 25 °C, reszta tabel to bledy (#ARG! w Excelu).
CZESC_BI = [("25, 25", wiersz_bi(25.3, 25.5, 0.0, -2.4)), ("25, 60", wiersz_bi(24.9, 60.7, 0.0, -1.5)),
            ("60, 25", [BLAD] * 8)]
CZESC_OR = [("-20, -", [BLAD] * 4), ("25, 60", wiersz_or(24.9, 0.0)), ("70, -", [BLAD] * 4)]


# ═════════════════════════════════════════════════════════════════════════════

class TestNazwy(unittest.TestCase):
    def test_opis_arkusza(self):
        self.assertEqual(P.opis_arkusza(nazwa(7, "84189719", "2125-DW-T")),
                         {"zlecenie": "243", "rok": "2026", "poz": 7, "nr": "84189719",
                          "ewid": "2125-DW-T"})
        self.assertEqual(P.opis_arkusza(nazwa(3, "84189719"))["ewid"], "")
        # kopia z 'kopie_zapasowe' — znacznik czasu nie jest czescia nr ewidencyjnego
        self.assertEqual(P.opis_arkusza(nazwa(3, "84189719", "2125-DW-T").replace(
            ".xlsx", " (2026-12-02 10.42.01).xlsx"))["ewid"], "2125-DW-T")
        for inna in ("243_LA_TH_2026 - protokół CC-04_t.xlsx", "~$" + nazwa(3, "1"),
                     "243_LA_TH_2026 - porównanie wyników.xlsx", "Pom. nr 9 (MX1101-02) - 2026.xlsx"):
            with self.subTest(nazwa=inna):
                self.assertIsNone(P.opis_arkusza(inna))

    def test_nazwa_zakladki(self):
        self.assertEqual(P.nazwa_zakladki("='25, 60 (2)'!D239"), "25, 60 (2)")
        self.assertEqual(P.nazwa_zakladki("='it''s'!$D$239"), "it's")
        self.assertEqual(P.nazwa_zakladki("=Arkusz1!B4"), "Arkusz1")
        for inna in ("=F4+H4", "=IF('23,30'!$L$10=\"-\",\"-\",1)", "25.3", None, 3.0):
            with self.subTest(formula=inna):
                self.assertIsNone(P.nazwa_zakladki(inna))

    def test_podpis_kolumny(self):
        self.assertEqual([P.podpis_kolumny(n) for n in ("1 CC-04", "2. CC", "10_CC", "CC", "1")],
                         ["CC-04", "CC", "CC", "CC", "1"])

    def test_nazwa_wyniku(self):
        self.assertEqual(P.nazwa_wyniku("243/LA/TH/2026"),
                         "243_LA_TH_2026 - porównanie wyników.xlsx")

    def test_scal_kolejnosc(self):
        self.assertEqual(P.scal_kolejnosc([["a", "b", "d"], ["a", "c", "d", "e"], ["x"]]),
                         ["a", "b", "c", "d", "e", "x"])


class TestUkladWynikow(unittest.TestCase):
    def test_dwie_tabele_bez_wierszy_z_bledami(self):
        u = P.uklad_wynikow(*siatka_wynikow(CZESC_BI, CZESC_OR))
        self.assertEqual(len(u["tabele"]), 2)
        bi, or_ = u["tabele"]
        self.assertEqual([p for p, _t in bi["wiersze"]], ["25, 25", "25, 60"])
        self.assertEqual(bi["wiersze"][0][1], ["25.3", "25.5", "25.3", "26.5", "0.0", "-2.4",
                                                "0.2", "1.0"])
        self.assertEqual([p for p, _t in or_["wiersze"]], ["25, 60"])
        self.assertEqual(u["histereza"], "1.3")
        self.assertEqual(u["odleglosc"], "≤ 4 cm")
        self.assertFalse(u["bez_wartosci"])

    def test_naglowek_ze_scalonymi_grupami(self):
        bi = P.uklad_wynikow(*siatka_wynikow(PELNY_BI, PELNY_OR))["tabele"][0]
        k = bi["kolumny"]
        self.assertEqual([x["symbol"] for x in k], ["t", "RH", "tm", "RHm", "Δt", "ΔRH", "Ut", "URH"])
        self.assertEqual(k[1]["grupa"], "Wartość wielkości odniesienia")
        self.assertEqual([x["scal_grupa"] for x in k], [False, True] * 4)
        self.assertEqual(P._odcinki(k, "scal_grupa"), [[0, 1], [2, 3], [4, 5], [6, 7]])

    def test_arkusz_niepoliczony(self):
        bez = [(z, [None] * 8) for z, _w in PELNY_BI]
        self.assertTrue(P.uklad_wynikow(*siatka_wynikow(bez, []))["bez_wartosci"])

    def test_liczba_wg_formatu_komorki(self):
        f, w, fm = siatka_wynikow([("25, 25", wiersz_bi(24.9, 24.7, 0.0, -4.3))], [])
        w[3][5], fm[3][5] = 0.04999, "0.00"          # F4 liczba z formatem 0.00
        self.assertEqual(P.uklad_wynikow(f, w, fm)["tabele"][0]["wiersze"][0][1][4], "0.05")

    def test_kreski_w_tabeli_przetwornika_rh(self):
        # Szablon przetwornika RH: w kolumnach t stoja stale '-' — tabela zostaje jedna.
        f = [[None] * 13 for _ in range(5)]
        w = [[None] * 13 for _ in range(5)]
        for j, s in enumerate(["t", "RH", "Itm", "IRHm", "tm", "RHm", "Δt", "ΔRH", "Ut", "URH", "URH"]):
            w[1][1 + j] = s
        for j, kom in enumerate(["D253", "E253", "-", "G253", "-", "I253", "-", "K253", "-",
                                 "N253", "O253"]):
            f[3][1 + j] = "-" if kom == "-" else f"='23,30'!{kom}"
            w[3][1 + j] = "-" if kom == "-" else "1.0"
        u = P.uklad_wynikow(f, w, [[None] * 13] * 5)
        self.assertEqual(len(u["tabele"]), 1)
        self.assertEqual(len(u["tabele"][0]["kolumny"]), 11)
        self.assertEqual(u["tabele"][0]["wiersze"][0][0], "23,30")


class TestKrok6b(unittest.TestCase):
    """Caly krok na sztucznych kompletach w piaskownicy."""

    def uruchom(self, komplety, rh=True, t=True):
        """komplety: {podfolder: [(nazwa pliku, nr_fabr, punkty_bi, punkty_or)]}."""
        # Krotka nazwa: sciezka arkusza (ok. 100 znakow nazwy) nie moze przekroczyc 260.
        folder = nowa_piaskownica("pw_" + self._testMethodName[5:22])
        krok = os.path.join(folder, "Etap_6b_porownanie_wynikow")
        for podfolder, arkusze in komplety.items():
            os.makedirs(os.path.join(krok, podfolder))
            for plik, nr, bi, or_ in arkusze:
                zapisz_arkusz(os.path.join(krok, podfolder, plik), "243/LA/TH/2026", nr, bi, or_)
        bufor = io.StringIO()
        with mock.patch.object(P, "FOLDER_POROWNANIA", krok), \
                mock.patch.object(P, "TABELA_RH", rh), mock.patch.object(P, "TABELA_T", t), \
                redirect_stdout(bufor):
            kod = P._main_impl()
        self.assertEqual(kod, 0, bufor.getvalue())
        wynik = os.path.join(krok, P.nazwa_wyniku("243/LA/TH/2026", ("rh",) * rh + ("t",) * t))
        return openpyxl.load_workbook(wynik), wynik, bufor.getvalue()

    @staticmethod
    def wiersz_z_tekstem(ws, tekst, kol=1):
        return next(r for r in range(1, ws.max_row + 1)
                    if tekst in str(ws.cell(r, kol).value or ""))

    def test_dwa_komplety_obok_siebie(self):
        wb, sciezka, log = self.uruchom({
            "1 CC-04": [(nazwa(7, "84189719", "2125-DW-T"), "84189719", PELNY_BI, PELNY_OR)],
            "2 CC": [(nazwa(3, "84189719", "2125-DW-T"), "84189719", CZESC_BI, CZESC_OR)],
        })
        ws = wb.active
        # Naglowek strony: podpisy kolumn bez numeru kolejnosci.
        self.assertEqual(ws.cell(2, 2).value, "CC-04")
        self.assertEqual(ws.cell(2, 11).value, "CC")
        # Pasek przyrzadu: nr fabryczny i ewidencyjny, przy kolumnach — nr arkusza.
        pasek = self.wiersz_z_tekstem(ws, "nr fabr.")
        self.assertIn("84189719", str(ws.cell(pasek, 1).value))
        self.assertIn("2125-DW-T", str(ws.cell(pasek, 1).value))
        self.assertTrue(str(ws.cell(pasek, 7).value).startswith("ark. 7"))
        self.assertTrue(str(ws.cell(pasek, 16).value).startswith("ark. 3"))
        # Wiersze wyrownane po punkcie: lewa B:I, prawa K:R; '60, 25' tylko z lewej.
        r = self.wiersz_z_tekstem(ws, "25, 25")
        self.assertEqual([ws.cell(r, c).value for c in (2, 3, 7)], ["24.9", "24.7", "-4.3"])
        self.assertEqual([ws.cell(r, c).value for c in (11, 12, 16)], ["25.3", "25.5", "-2.4"])
        r = self.wiersz_z_tekstem(ws, "60, 25")
        self.assertEqual(ws.cell(r, 2).value, "59.6")
        self.assertIsNone(ws.cell(r, 11).value)
        # Tabela temperatury: punkt '25, 60' w tym samym wierszu po obu stronach.
        r = [x for x in range(1, ws.max_row + 1) if ws.cell(x, 1).value == "25, 60"][-1]
        self.assertEqual(ws.cell(r, 2).value, "24.9")
        self.assertEqual(ws.cell(r, 11).value, "24.9")
        self.assertNotIn(BLAD, {str(c.value) for row in ws.iter_rows() for c in row})
        self.assertIn("histereza: 1.3", str(ws.cell(self.wiersz_z_tekstem(
            ws, "histereza", kol=2), 2).value))
        # Wydruk: A4 pionowo, staly procent (bez 'Dopasuj', zeby reczne podzialy dzialaly).
        self.assertEqual(int(ws.page_setup.paperSize), 9)          # A4
        self.assertEqual(ws.page_setup.orientation, "portrait")
        self.assertTrue(50 <= ws.page_setup.scale <= 100)
        self.assertEqual(ws.print_title_rows.replace("$", ""), "1:2")
        with zipfile.ZipFile(sciezka) as z:
            self.assertIn("numberStoredAsText", z.read("xl/worksheets/sheet1.xml").decode())
        self.assertIn("Kolumna '1 CC-04': arkuszy 1", log)

    def test_przyrzad_tylko_w_jednym_komplecie(self):
        wb, _s, log = self.uruchom({
            "1 A": [(nazwa(1, "111"), "111", PELNY_BI, PELNY_OR),
                    (nazwa(2, "222"), "222", PELNY_BI, PELNY_OR)],
            "2 B": [(nazwa(1, "222"), "222", CZESC_BI, CZESC_OR)],
        })
        ws = wb.active
        paski = [r for r in range(1, ws.max_row + 1) if "nr fabr." in str(ws.cell(r, 1).value or "")]
        self.assertEqual(len(paski), 2)
        self.assertIn("111", str(ws.cell(paski[0], 1).value))
        self.assertEqual(ws.cell(paski[0], 16).value, "brak arkusza")
        self.assertIn("B: brak arkusza", log)

    def test_dwa_arkusze_przyrzadu_w_podfolderze_bierze_nowszy(self):
        folder = nowa_piaskownica("pw_dubel")
        stary, nowy = os.path.join(folder, nazwa(7, "1")), os.path.join(folder, nazwa(7, "1", "E-1"))
        zapisz_arkusz(stary, "243/LA/TH/2026", "1", CZESC_BI, CZESC_OR)
        zapisz_arkusz(nowy, "243/LA/TH/2026", "1", PELNY_BI, PELNY_OR)
        os.utime(stary, (1_700_000_000, 1_700_000_000))
        arkusze, uwagi = P.wczytaj_komplet(folder)
        self.assertEqual(list(arkusze), ["1"])
        self.assertEqual(arkusze["1"]["nazwa"], os.path.basename(nowy))
        self.assertEqual(arkusze["1"]["nr_ewid"], "E-1")
        self.assertTrue(any("biore nowszy" in u for u in uwagi))

    def test_nr_fabryczny_z_zakladki_a_nie_z_nazwy(self):
        # Plik o dowolnej nazwie — przyrzad rozpoznany po G6 zakladki punktu.
        folder = nowa_piaskownica("pw_g6")
        zapisz_arkusz(os.path.join(folder, "kopia reczna.xlsx"), "243/LA/TH/2026", "84189719",
                      PELNY_BI, PELNY_OR)
        arkusze, _u = P.wczytaj_komplet(folder)
        self.assertEqual(list(arkusze), ["84189719"])
        self.assertIsNone(arkusze["84189719"]["poz"])

    def test_przyrzad_nie_jest_dzielony_miedzy_strony(self):
        komplet = [(nazwa(i, str(1000 + i)), str(1000 + i), PELNY_BI, PELNY_OR) for i in range(1, 9)]
        wb, _s, _log = self.uruchom({"1 A": komplet, "2 B": komplet})
        ws = wb.active
        paski = [r for r in range(1, ws.max_row + 1) if "nr fabr." in str(ws.cell(r, 1).value or "")]
        podzialy = [b.id for b in ws.row_breaks.brk]
        self.assertTrue(podzialy, "8 przyrzadow nie zmiesci sie na jednej stronie")
        # Kazdy podzial tuz przed paskiem przyrzadu; kilka przyrzadow na strone.
        self.assertTrue(set(p + 1 for p in podzialy) <= set(paski))
        self.assertLess(len(podzialy) + 1, len(paski))

    def test_drugie_uruchomienie_bez_kolumny_z_kopii_zapasowej(self):
        # Poprzedni wynik trafia do 'kopie_zapasowe' w folderze kroku — to nie komplet.
        komplety = {"1 A": [(nazwa(1, "111"), "111", PELNY_BI, PELNY_OR)],
                    "2 B": [(nazwa(1, "111"), "111", CZESC_BI, CZESC_OR)]}
        _wb, sciezka, _log = self.uruchom(komplety)
        krok = os.path.dirname(sciezka)
        bufor = io.StringIO()
        with mock.patch.object(P, "FOLDER_POROWNANIA", krok), redirect_stdout(bufor):
            self.assertEqual(P._main_impl(), 0)
        self.assertTrue(os.path.isdir(os.path.join(krok, "kopie_zapasowe")))
        self.assertEqual([n for n, _s in P.komplety(krok)], ["1 A", "2 B"])
        ws = openpyxl.load_workbook(sciezka).active
        self.assertEqual(ws.print_area.replace("$", "").split(":")[-1][:1], "R")

    def test_tylko_wilgotnosc(self):
        # Jak recznie przyciety plik uzytkownika: same tabele B:I, wiecej przyrzadow na stronie.
        komplety = {"1 A": [(nazwa(1, "111"), "111", PELNY_BI, PELNY_OR),
                            (nazwa(2, "222"), "222", [], PELNY_OR)],      # termometr
                    "2 B": [(nazwa(1, "111"), "111", CZESC_BI, CZESC_OR)]}
        wb, sciezka, log = self.uruchom(komplety, t=False)
        self.assertTrue(sciezka.endswith("porównanie wyników (wilgotność).xlsx"))
        ws = wb.active
        teksty = {str(c.value) for row in ws.iter_rows() for c in row if c.value is not None}
        self.assertNotIn("Wartość temperatury odniesienia", teksty)
        self.assertIn("Wartość wielkości odniesienia", teksty)
        self.assertIn("tylko wilgotność", str(ws["A1"].value))
        paski = [r for r in range(1, ws.max_row + 1) if "nr fabr." in str(ws.cell(r, 1).value or "")]
        self.assertEqual(len(paski), 1)
        self.assertIn("Pominiete — bez wynikow (wilgotność): 222", log)
        self.assertTrue(any("histereza" in t for t in teksty))

    def test_tylko_temperatura(self):
        komplety = {"1 A": [(nazwa(1, "111"), "111", PELNY_BI, PELNY_OR)],
                    "2 B": [(nazwa(1, "111"), "111", CZESC_BI, CZESC_OR)]}
        wb, sciezka, _log = self.uruchom(komplety, rh=False)
        self.assertTrue(sciezka.endswith("porównanie wyników (temperatura).xlsx"))
        teksty = {str(c.value) for row in wb.active.iter_rows() for c in row if c.value is not None}
        self.assertIn("Wartość temperatury odniesienia", teksty)
        self.assertNotIn("Wartość wielkości odniesienia", teksty)
        self.assertFalse(any("histereza" in t for t in teksty))

    def test_rodzaj_tabeli(self):
        bi, or_ = P.uklad_wynikow(*siatka_wynikow(PELNY_BI, PELNY_OR))["tabele"]
        self.assertEqual((P.rodzaj_tabeli(bi), P.rodzaj_tabeli(or_)), ("rh", "t"))

    def test_brak_podfolderow(self):
        folder = nowa_piaskownica("pw_pusty")
        bufor = io.StringIO()
        with mock.patch.object(P, "FOLDER_POROWNANIA", folder), redirect_stdout(bufor):
            self.assertEqual(P._main_impl(), 1)
        self.assertIn("nie ma podfolderow", bufor.getvalue())


if __name__ == "__main__":
    unittest.main()
