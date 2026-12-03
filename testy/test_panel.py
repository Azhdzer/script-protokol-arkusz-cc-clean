# -*- coding: utf-8 -*-
"""
Testy okna panelu (app_gui.py) — budowa krokow, zbieranie ustawien, walidacja
danych wejsciowych przed startem i zachowanie kolejki przy bledzie.

Zaden test nie dotyka plikow projektu: folder roboczy i plik ustawien wskazuja
na piaskownice.
"""

import os
import shutil
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl
from PySide6.QtWidgets import QApplication, QMessageBox

import cc_config as C
import app_gui
from wspolne import (KORZEN, nowa_piaskownica, PLIKI_OBSERWACJA, FOLDERY_OBSERWACJA,
                     PLIKI_ARKUSZE, SZABLON_ARKUSZA)

_app = QApplication.instance() or QApplication([])


class BazaOkna(unittest.TestCase):
    """Wspolne rusztowanie: okno wskazujace wylacznie na piaskownice."""

    PLIKI = ()
    FOLDERY = ()

    def setUp(self):
        self.folder = nowa_piaskownica(self.nazwa_piaskownicy(),
                                       self.PLIKI, self.FOLDERY)
        self._stary_plik = C.PLIK_USTAWIEN
        C.PLIK_USTAWIEN = os.path.join(self.folder, "cc_ustawienia.json")
        self.okno = app_gui.Okno()
        self.okno.wartosci["CC_FOLDER"] = self.folder
        self.okno._odswiez_folder()

    def tearDown(self):
        self.okno.proc = None
        # Zapis ustawien jest odroczony (QTimer 600 ms). Gdyby wystrzelil juz po
        # przywroceniu prawdziwej sciezki, test zapisalby swoje ustawienia do
        # folderu projektu. Zatrzymujemy go, zanim oddamy sciezke.
        self.okno._zapis.stop()
        self.okno.deleteLater()
        C.PLIK_USTAWIEN = self._stary_plik

    def nazwa_piaskownicy(self):
        return "panel_" + self._testMethodName


class TestBudowaOkna(BazaOkna):

    def test_ma_wszystkie_strony(self):
        # Przygotowanie, 1, 2, 2b, 3, 4 (warunki srodowiskowe), 5, 6 (porownanie),
        # 6b (porownanie wynikow), Zaawansowane
        self.assertEqual(self.okno.stos.count(), 10)

    def test_kroki_uruchamialne_maja_status(self):
        self.assertEqual(set(self.okno.statusy), {"analiza", "obs", "obs_popr", "ark", "srod", "swiad", "porown",
                                                    "porown_wyn"})

    def test_pola_pokrywaja_caly_rejestr(self):
        # CC_FOLDER ma wlasne miejsce w naglowku; OBS_TXT_FILES i ANL_PLIKI to
        # listy plikow z zaznaczaniem (ListaPlikow), nie zwykle pola formularza.
        oczekiwane = set(C.WG_ENV) - {"CC_FOLDER", "OBS_TXT_FILES", "ANL_PLIKI", "OBS_PRZETW_PLIKI",
                                      "POR_PROTOKOLY", "POPR_TXT"}
        self.assertEqual(set(self.okno.pola), oczekiwane)

    def test_listy_plikow_sa_podpiete_do_ustawien(self):
        """Kazda lista z zaznaczaniem musi odpowiadac wpisowi w rejestrze."""
        for env in ("OBS_TXT_FILES", "ANL_PLIKI", "OBS_PRZETW_PLIKI", "POR_PROTOKOLY", "POPR_TXT"):
            with self.subTest(env=env):
                self.assertIn(env, C.WG_ENV)
                self.assertEqual(C.WG_ENV[env].typ, "pliki")

    def test_lista_kontrolna_niepusta(self):
        self.assertGreaterEqual(len(self.okno.kontrolne), 5)

    def test_przelaczanie_stron(self):
        for nr in range(5):
            self.okno._przelacz(nr)
            self.assertEqual(self.okno.stos.currentIndex(), nr)

    def test_kazdy_krok_ma_przycisk_uruchomienia(self):
        for klucz in ("analiza", "obs", "ark"):
            with self.subTest(krok=klucz):
                self.assertTrue(hasattr(self.okno, f"btn_{klucz}"))

    def test_przycisk_uruchomienia_nie_przewija_sie_z_formularzem(self):
        """
        Przycisk musi siedziec w szapce strony, poza obszarem przewijania —
        inaczej przy dlugim formularzu trzeba go szukac scrollem.
        """
        from PySide6.QtWidgets import QScrollArea
        for nr, klucz in ((1, "analiza"), (2, "obs"), (3, "ark")):
            with self.subTest(krok=klucz):
                przycisk = getattr(self.okno, f"btn_{klucz}")
                przewijane = self.okno.stos.widget(nr).findChild(QScrollArea)
                self.assertIsNotNone(przewijane)
                self.assertFalse(przewijane.isAncestorOf(przycisk),
                                 "przycisk wpadl do obszaru przewijania")

    def test_kazde_pole_zaawansowane_jest_na_stronie_zaawansowanej(self):
        zaaw = [u.env for u in C.USTAWIENIA if u.poziom == C.ZAAWANSOWANY]
        # Zaawansowane to zawsze OSTATNIA strona.
        strona = self.okno.stos.widget(self.okno.stos.count() - 1)
        obecne = {p.ust.env for p in strona.findChildren(app_gui.Pole)}
        self.assertEqual(set(zaaw), obecne)

    def test_kazde_pole_podstawowe_jest_na_stronie_swojego_kroku(self):
        """
        Ustawienie oznaczone jako podstawowe nie moze zginac w Zaawansowanych —
        na tym potknely sie ustawienia zdjec, ktore trafily nie tam, gdzie
        podejmuje sie decyzje o ich zbieraniu.
        """
        strony = {k: i for i, (k, _e, _o) in enumerate(C.KROKI)}
        # CC_FOLDER ma wlasne miejsce w naglowku, listy plikow to osobne widgety.
        bez_pola = {"CC_FOLDER", "OBS_TXT_FILES", "ANL_PLIKI", "OBS_PRZETW_PLIKI", "POR_PROTOKOLY",
                    "POPR_TXT"}
        for u in C.USTAWIENIA:
            if u.poziom != C.PODSTAWOWY or u.env in bez_pola:
                continue
            with self.subTest(env=u.env, krok=u.krok):
                strona = self.okno.stos.widget(strony[u.krok])
                obecne = {p.ust.env for p in strona.findChildren(app_gui.Pole)}
                self.assertIn(u.env, obecne)

    def test_ustawienia_zdjec_sa_na_stronie_obserwacji(self):
        """Wlacznik zdjec i sciezka zrodlowa maja byc pod reka przy kroku 2."""
        strona = self.okno.stos.widget(2)
        obecne = {p.ust.env for p in strona.findChildren(app_gui.Pole)}
        for env in ("OBS_FOTO", "OBS_FOTO_ZRODLO"):
            with self.subTest(env=env):
                self.assertIn(env, obecne)

    def test_zdjecia_sa_w_tej_samej_karcie_co_lista_plikow(self):
        """
        Regresja z realnego uzycia: jako osobna karta ponizej wypadaly poza
        dolna krawedz okna na laptopie i uzytkownik ich nie znajdowal.
        Musza siedziec w karcie z lista plikow TXT.
        """
        karta = self.okno.lista_txt.parentWidget()
        w_karcie = {p.ust.env for p in karta.findChildren(app_gui.Pole)}
        self.assertIn("OBS_FOTO", w_karcie)
        self.assertIn("OBS_FOTO_ZRODLO", w_karcie)


class TestZbieranieUstawien(BazaOkna):

    def test_zmiana_pola_trafia_do_wartosci(self):
        self.okno.pola["GEN_NR_SW"].ustaw(3333)
        self.okno._zbierz()
        self.assertEqual(self.okno.wartosci["GEN_NR_SW"], 3333)

    def test_zaznaczenie_logow_trafia_do_wartosci(self):
        """Lista z kroku 1 musi byc ustawieniem, a nie ozdoba."""
        wej = os.path.join(self.folder, "excel_do_analizy")
        os.makedirs(wej, exist_ok=True)
        open(os.path.join(wej, "logger_a.csv"), "w").close()
        open(os.path.join(wej, "logger_b.csv"), "w").close()
        self.okno.lista_logow.odswiez()
        self.okno.lista_logow.ustaw_zaznaczone(["logger_b.csv"])
        self.okno._zbierz()
        self.assertEqual(self.okno.wartosci["ANL_PLIKI"], ["logger_b.csv"])
        self.assertEqual(C.do_env(self.okno.wartosci)["ANL_PLIKI"], "logger_b.csv")

    def test_zaznaczenie_txt_trafia_do_wartosci(self):
        open(os.path.join(self.folder, "pomiar.txt"), "w").close()
        self.okno.lista_txt.odswiez()
        self.okno.lista_txt.ustaw_zaznaczone(["pomiar.txt"])
        self.okno._zbierz()
        self.assertEqual(self.okno.wartosci["OBS_TXT_FILES"], ["pomiar.txt"])

    def test_eksport_env_jest_kompletny(self):
        self.okno._zbierz()
        env = C.do_env(self.okno.wartosci)
        self.assertEqual(set(env), set(C.WG_ENV))

    def test_zapis_tworzy_plik_ustawien(self):
        self.okno.pola["GEN_K18_CC"].ustaw("OPTIDEW")
        self.okno._zapisz()
        self.assertTrue(os.path.exists(C.PLIK_USTAWIEN))
        self.assertEqual(C.wczytaj()["GEN_K18_CC"], "OPTIDEW")

    def test_folder_roboczy_nie_jest_nadpisywany_przez_zbierz(self):
        """Folder ustawia sie w naglowku — _zbierz() nie moze go cofnac."""
        self.okno._zbierz()
        self.assertEqual(self.okno.wartosci["CC_FOLDER"], self.folder)

    def test_przywroc_domyslne_zachowuje_folder(self):
        self.okno.pola["GEN_NR_SW"].ustaw(9999)
        pierwotny = QMessageBox.question
        QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)
        try:
            self.okno._przywroc_domyslne()
        finally:
            QMessageBox.question = pierwotny
        self.assertEqual(self.okno.wartosci["GEN_NR_SW"], 1047)
        self.assertEqual(self.okno.wartosci["CC_FOLDER"], self.folder)


class TestWalidacjaBrakow(BazaOkna):
    """Pusta piaskownica — panel ma wypisac konkretne braki, nie ruszac na slepo."""

    def test_analiza_zglasza_brak_folderu(self):
        problemy = self.okno._problemy(["analiza"])
        self.assertTrue(any("Brak folderu z logami" in p for p in problemy))

    def test_analiza_zglasza_pusty_folder(self):
        os.makedirs(os.path.join(self.folder, "excel_do_analizy"), exist_ok=True)
        problemy = self.okno._problemy(["analiza"])
        self.assertTrue(any("jest pusty" in p for p in problemy))

    def test_analiza_zglasza_niezaznaczone_pliki(self):
        """Nowe logi w folderze sa niezaznaczone — zlecenie 232: 3 przyrzady wypadly."""
        logi = os.path.join(self.folder, "excel_do_analizy")
        os.makedirs(logi, exist_ok=True)
        for n in ("A1.xls", "A2.xls", "NOWY.xls"):
            open(os.path.join(logi, n), "wb").close()
        self.okno.wartosci["ANL_PLIKI"] = ["A1.xls", "A2.xls"]
        problemy = self.okno._problemy(["analiza"])
        self.assertTrue(any("NIE sa zaznaczone" in p and "NOWY.xls" in p for p in problemy))
        self.okno.wartosci["ANL_PLIKI"] = []          # nic = wszystkie pliki
        self.assertFalse(any("NIE sa zaznaczone" in p for p in self.okno._problemy(["analiza"])))

    def test_obserwacja_zglasza_brak_txt(self):
        problemy = self.okno._problemy(["obs"])
        self.assertTrue(any("TXT" in p for p in problemy))

    def test_obserwacja_zglasza_brak_szablonow(self):
        problemy = self.okno._problemy(["obs"])
        self.assertTrue(any("Nie znaleziono pliku" in p for p in problemy))

    def test_arkusze_zglaszaja_brak_protokolu(self):
        problemy = self.okno._problemy(["ark"])
        self.assertTrue(any("Plik protokolu" in p for p in problemy))

    def test_arkusze_zglaszaja_brak_plikow_linkowanych(self):
        problemy = self.okno._problemy(["ark"])
        self.assertTrue(any("Wzory.xls" in p for p in problemy))

    def test_word_wylaczony_nie_wymaga_szablonow_word(self):
        self.okno.pola["GEN_WORD"].ustaw(False)
        self.okno._zbierz()
        problemy = self.okno._problemy(["ark"])
        self.assertFalse(any("szablonu Word" in p for p in problemy))

    def test_word_wlaczony_wymaga_szablonow_word(self):
        self.okno.pola["GEN_WORD"].ustaw(True)
        self.okno._zbierz()
        problemy = self.okno._problemy(["ark"])
        self.assertTrue(any("szablonu Word" in p for p in problemy))

    def test_nieistniejacy_folder_roboczy_przerywa_od_razu(self):
        self.okno.wartosci["CC_FOLDER"] = os.path.join(self.folder, "nie_ma")
        problemy = self.okno._problemy(["analiza", "obs", "ark"])
        self.assertEqual(len(problemy), 1)
        self.assertIn("Folder roboczy nie istnieje", problemy[0])


def _xlsx_z_zakladkami(sciezka, nazwy):
    """
    Tworzy minimalny plik xlsx o zadanych nazwach zakladek.

    Testy walidacji sprawdzaja tylko obecnosc plikow i nazwy zakladek, wiec nie
    potrzebuja prawdziwych protokolow. Wczesniej kopiowaly konkretne pliki
    pomiarowe z folderu projektu — i przestawaly dzialac, gdy uzytkownik
    sprzatnal dane zakonczonego zlecenia.
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for nazwa in nazwy:
        wb.create_sheet(nazwa)
    wb.save(sciezka)
    return sciezka


class TestWalidacjaKompletnegoZestawu(BazaOkna):
    """Komplet plikow na miejscu — walidacja ma milczec."""

    # Szablony obserwacji/protokolow to stale pliki projektu; reszte budujemy
    # syntetycznie, zeby test nie zalezal od danych biezacego zlecenia.
    PLIKI = tuple(PLIKI_OBSERWACJA[2:])

    def setUp(self):
        super().setUp()
        # Krok 1: wystarczy jakikolwiek plik o obslugiwanym rozszerzeniu.
        wejscie = os.path.join(self.folder, "excel_do_analizy")
        os.makedirs(wejscie, exist_ok=True)
        open(os.path.join(wejscie, "logger.csv"), "w").close()

        # Krok 2: plik TXT pomiaru + folder PZ.
        open(os.path.join(self.folder, "2026-01-01 08.00_999.txt"), "w").close()
        os.makedirs(os.path.join(self.folder, "PZ"), exist_ok=True)
        open(os.path.join(self.folder, "PZ", "PZ 999.pdf"), "w").close()

        # Krok 3: protokol (Strona 2/3), szablon arkusza (Wyniki), szablony Word
        # i pliki linkowane — same nazwy i zakladki, bez zawartosci.
        _xlsx_z_zakladkami(os.path.join(self.folder, "999 - protokół CC.xlsx"),
                           ["Strona 1", "Strona 2", "Strona 3"])
        _xlsx_z_zakladkami(os.path.join(self.folder, "999 - Wzór ark. obl.xlsx"),
                           ["23,30", "Wyniki"])
        for nazwa in ("xxx_yyy_LA_TH_2026 - tylko temp.docx",
                      "xxx_yyy_LA_TH_2026 - zakres.docx",
                      "xxx_yyy_LA_TH_2026 - zakres + temp.docx",
                      "Wzory.xls", "Obliczenia tdp, RH, C.xls"):
            open(os.path.join(self.folder, nazwa), "w").close()

        self.okno._odswiez_folder()
        self.okno.lista_txt.ustaw_zaznaczone(["2026-01-01 08.00_999.txt"])
        self.okno.pola["CC_PROTOKOL"].ustaw("999 - protokół CC.xlsx")
        self.okno.pola["CC_SZABLON"].ustaw("999 - Wzór ark. obl.xlsx")
        self.okno._zbierz()

    def test_analiza_bez_zastrzezen(self):
        self.assertEqual(self.okno._problemy(["analiza"]), [])

    def test_obserwacja_bez_zastrzezen(self):
        self.assertEqual(self.okno._problemy(["obs"]), [])

    def test_arkusze_bez_zastrzezen(self):
        self.assertEqual(self.okno._problemy(["ark"]), [])

    def test_caly_obieg_bez_zastrzezen(self):
        self.assertEqual(self.okno._problemy(["analiza", "obs", "ark"]), [])

    def test_arkusz_obserwacji_wskazany_jako_protokol_jest_wykryty(self):
        """
        Regresja: kolko myszy nad lista podmienialo protokol na arkusz
        obserwacji. Plik istnieje, wiec sama kontrola obecnosci go przepuszcza —
        musi zadzialac sprawdzenie zawartosci.
        """
        _xlsx_z_zakladkami(os.path.join(self.folder, "podmiana.xlsx"),
                           ["obserwacje"])
        self.okno.pola["CC_PROTOKOL"].ustaw("podmiana.xlsx")
        self.okno._zbierz()
        problemy = self.okno._problemy(["ark"])
        self.assertTrue(any("nie wyglada na protokol" in x for x in problemy),
                        problemy)

    def test_zly_plik_jako_szablon_arkusza_jest_wykryty(self):
        _xlsx_z_zakladkami(os.path.join(self.folder, "nie_szablon.xlsx"),
                           ["Strona 1", "Strona 2", "Strona 3"])
        self.okno.pola["CC_SZABLON"].ustaw("nie_szablon.xlsx")
        self.okno._zbierz()
        problemy = self.okno._problemy(["ark"])
        self.assertTrue(any("nie wyglada na arkusz obliczeniowy" in x
                            for x in problemy), problemy)

    def test_komunikat_wymienia_znalezione_zakladki(self):
        _xlsx_z_zakladkami(os.path.join(self.folder, "podmiana.xlsx"),
                           ["obserwacje"])
        self.okno.pola["CC_PROTOKOL"].ustaw("podmiana.xlsx")
        self.okno._zbierz()
        tresc = " ".join(self.okno._problemy(["ark"]))
        self.assertIn("obserwacje", tresc)


class TestKolejkaKrokow(BazaOkna):
    """Obieg musi przerwac sie na pierwszym bledzie, a nie brnac dalej."""

    def test_blad_czysci_kolejke(self):
        self.okno.kolejka = ["obs", "ark"]
        self.okno._koniec("analiza", "1 · Analiza logow", 1)
        self.assertEqual(self.okno.kolejka, [])

    def test_blad_ustawia_status_bledu(self):
        self.okno.kolejka = []
        self.okno._koniec("analiza", "1 · Analiza logow", 2)
        self.assertEqual(self.okno.statusy["analiza"].text(), "✕")

    def test_sukces_ustawia_status_ok(self):
        self.okno.kolejka = []
        self.okno._koniec("obs", "2 · Obserwacja", 0)
        self.assertEqual(self.okno.statusy["obs"].text(), "✓")

    def test_blad_odblokowuje_przyciski(self):
        self.okno._zajety(True)
        self.okno.kolejka = ["ark"]
        self.okno._koniec("obs", "2 · Obserwacja", 1)
        self.assertTrue(self.okno.btn_obs.isEnabled())

    def test_zajety_blokuje_uruchamianie(self):
        self.okno._zajety(True)
        self.assertFalse(self.okno.btn_analiza.isEnabled())
        self.assertTrue(self.okno.btn_stop.isEnabled())
        self.okno._zajety(False)
        self.assertTrue(self.okno.btn_analiza.isEnabled())
        self.assertFalse(self.okno.btn_stop.isEnabled())

    def test_log_odnotowuje_pominiete_kroki(self):
        self.okno.kolejka = ["obs", "ark"]
        self.okno._koniec("analiza", "1 · Analiza logow", 1)
        self.assertIn("pominieto 2", self.okno.log.toPlainText())


class TestZmianaFolderu(BazaOkna):

    def test_listy_przeladowuja_sie_po_zmianie_folderu(self):
        inny = nowa_piaskownica("panel_inny_folder")
        open(os.path.join(inny, "nowy_pomiar.txt"), "w").close()
        self.okno.wartosci["CC_FOLDER"] = inny
        self.okno._odswiez_folder()
        nazwy = [self.okno.lista_txt.lista.item(i).data(
                    app_gui.Qt.UserRole)
                 for i in range(self.okno.lista_txt.lista.count())]
        self.assertEqual(nazwy, ["nowy_pomiar.txt"])

    def test_naglowek_pokazuje_sciezke(self):
        self.assertEqual(self.okno.lbl_folder.text(), self.folder)


class TestPytanieONadpisanieProtokolu(BazaOkna):
    """Krok 2 tworzy protokol od nowa — gdy juz jest, panel pyta (230 i 219: przepadly poprawki)."""

    def przygotuj(self):
        for n in ("2026-10-22 09.46_219.txt", "219_LA_TH_2026 - protokół CC-04.xlsx",
                  "219_LA_TH_2026 - obserwacje.xlsx", "220_LA_TH_2026 - protokół CC.xlsx"):
            open(os.path.join(self.folder, n), "wb").close()
        self.okno.lista_txt.odswiez()
        self.okno.lista_txt.ustaw_zaznaczone(["2026-10-22 09.46_219.txt"])

    def test_wykrywa_pliki_tego_pomiaru(self):
        self.przygotuj()
        self.assertEqual(self.okno.pliki_nadpisywane_przez_krok2(),
                         ["219_LA_TH_2026 - obserwacje.xlsx", "219_LA_TH_2026 - protokół CC-04.xlsx"])

    def test_odpowiedz_nie_blokuje(self):
        self.przygotuj()
        pierwotny = QMessageBox.question
        QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.No)
        try:
            self.assertFalse(self.okno._potwierdz_nadpisanie_protokolu())
        finally:
            QMessageBox.question = pierwotny

    def test_bez_plikow_bez_pytania(self):
        self.okno.lista_txt.odswiez()
        self.assertTrue(self.okno._potwierdz_nadpisanie_protokolu())


class TestKrok6b(BazaOkna):
    """Krok 6b: kolumny porownania to podfoldery folderu kroku 6b."""

    def folder_6b(self, *podfoldery, pliki=1):
        baza = os.path.join(self.folder, "Etap_6b_porownanie_wynikow")
        os.makedirs(baza, exist_ok=True)
        for n in podfoldery:
            os.makedirs(os.path.join(baza, n), exist_ok=True)
            for i in range(pliki):
                open(os.path.join(baza, n, f"ark {i}.xlsx"), "wb").close()
        return baza

    def test_brak_folderu(self):
        problemy = self.okno._problemy(["porown_wyn"])
        self.assertTrue(any("Brak folderu kroku 6b" in p for p in problemy))
        self.assertIn("jeszcze nie ma", self.okno.lbl_komplety.text())

    def test_brak_podfolderow(self):
        self.folder_6b()
        self.assertTrue(any("nie ma podfolderow" in p for p in self.okno._problemy(["porown_wyn"])))

    def test_jeden_podfolder_to_ostrzezenie(self):
        self.folder_6b("1 CC-04")
        self.assertTrue(any("Tylko jeden podfolder" in p
                            for p in self.okno._problemy(["porown_wyn"])))

    def test_dwa_podfoldery_bez_zastrzezen_i_w_kolejnosci(self):
        self.folder_6b("10 X", "2 CC", "1 CC-04", "_robocze", "kopie_zapasowe")
        self.assertEqual(self.okno._problemy(["porown_wyn"]), [])
        self.assertEqual([n for n, _k in self.okno.komplety_6b()], ["1 CC-04", "2 CC", "10 X"])
        self.okno._odswiez_komplety()
        tekst = self.okno.lbl_komplety.text()
        self.assertLess(tekst.index("1 CC-04"), tekst.index("2 CC"))
        self.assertNotIn("_robocze", tekst)
        self.assertNotIn("kopie_zapasowe", tekst)

    def test_obie_tabele_wylaczone(self):
        self.folder_6b("1 CC-04", "2 CC")
        self.okno.pola["PW_WILGOTNOSC"].ustaw(False)
        self.okno.pola["PW_TEMPERATURA"].ustaw(False)
        self.okno._zbierz()
        self.assertTrue(any("wylaczone obie tabele" in p
                            for p in self.okno._problemy(["porown_wyn"])))

    def test_pusty_podfolder(self):
        self.folder_6b("1 CC-04", "2 CC", pliki=0)
        self.assertTrue(any("Puste podfoldery" in p for p in self.okno._problemy(["porown_wyn"])))


class TestKartyPrzetwornikow(unittest.TestCase):
    """Krok 2a: przetworniki jako karty z polami nazwanymi jak w arkuszu (K14-K16, M22/O22...)."""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        self.pole = app_gui.Pole(C.WG_ENV["PRZETWORNIKI"], [])
        self.lista = self.pole._kontrolka

    def test_dodawanie_i_usuwanie(self):
        self.assertEqual(self.pole.wartosc(), [])
        k = self.lista.dodaj()
        k.serial.setText("263051")
        k.kanal_rh.setCurrentText("001")
        self.lista.dodaj().serial.setText("87441")
        self.assertEqual([w[0] for w in self.pole.wartosc()], ["263051", "87441"])
        self.lista._usun(self.lista.karty[0])
        self.assertEqual([w[0] for w in self.pole.wartosc()], ["87441"])
        self.assertEqual(self.lista.karty[0].tytul.text(), "Przetwornik 1 — nr fabr. 87441")

    def test_odczyt_zapis_bez_strat(self):
        wiersze = [["263051", "-", "001", "1586A", "Prąd", "4", "20", "", "", "0", "100", ""],
                   ["D0540007", "105", "115", "1586A-02", "Napięcie", "0", "5", "-40", "60",
                    "0", "100", "moj.xlsx"]]
        self.pole.ustaw(wiersze)
        self.assertEqual(self.pole.wartosc(), wiersze)

    def test_karta_bez_numeru_pomijana(self):
        self.lista.dodaj()
        self.assertEqual(self.pole.wartosc(), [])

    def test_symbole_wg_sygnalu(self):
        k = self.lista.dodaj()
        k.sygnal.setCurrentText("Napięcie")
        self.assertIn("Utm", k.et_kanal_t.text())
        self.assertEqual(k.jedn_wy.text(), "V")

    def test_nowa_karta_kopiuje_poprzednia(self):
        """'+ Dodaj' kopiuje dane poprzedniej karty, bez nr fabrycznego i kanalu z numerem."""
        self.pole.ustaw([["87441", "-", "221", "1586A-01", "Napięcie", "0", "10", "", "",
                          "0", "100", "moj.xlsx"]])
        self.lista._dodaj_klik()
        nowa = self.lista.karty[-1].wartosc()
        self.assertEqual(nowa, ["", "-", "", "1586A-01", "Napięcie", "0", "10", "", "",
                                "0", "100", "moj.xlsx"])
        self.assertEqual(self.lista.karty[-1].jedn_wy.text(), "V")

    def test_pierwsza_karta_pusta(self):
        self.lista._dodaj_klik()
        self.assertEqual(self.lista.karty[0].wartosc()[3:6], ["1586A", "Prąd", ""])

    def test_lista_szablonow(self):
        """Szablon arkusza wybierany z listy (arkusze obliczeniowe z folderu), nie wpisywany."""
        k = self.lista.dodaj()
        pozycje = [k.szablon.itemText(i) for i in range(k.szablon.count())]
        self.assertEqual(pozycje[0], k.BEZ_SZABLONU)
        self.assertFalse(any("protok" in p.lower() or "obserwacj" in p.lower() for p in pozycje))
        self.assertEqual(k.wartosc()[11], "")
        k.ustaw(["1", "-", "001", "", "", "", "", "", "", "", "", "inny.xlsx"])
        self.assertEqual(k.wartosc()[11], "inny.xlsx")          # spoza folderu — zachowany
        self.assertIn("brak w folderze", k.szablon.currentText())

    def test_env_jak_tabela(self):
        import json
        self.pole.ustaw([["263051", "-", "001"]])
        env = C.WG_ENV["PRZETWORNIKI"].do_env(self.pole.wartosc())
        self.assertEqual(json.loads(env)[0][:3], ["263051", "-", "001"])


class TestBezPrzyciskuCalegoObiegu(unittest.TestCase):
    """Jedno klikniecie nie moze przejsc wszystkich krokow i nadpisac protokolu (230)."""

    def test_brak_przycisku(self):
        import app_gui
        with open(app_gui.__file__, encoding="utf-8") as f:
            zrodlo = f.read()
        self.assertNotIn('self._uruchom(["analiza", "obs", "ark"])', zrodlo)
        self.assertNotIn("btn_obieg", zrodlo)


if __name__ == "__main__":
    unittest.main(verbosity=2)
