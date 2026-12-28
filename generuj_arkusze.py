# -*- coding: utf-8 -*-
"""
generuj_arkusze.py

Automatyczne tworzenie kopii arkuszy obliczeniowych na podstawie pliku protokołu.

Etap 1 – tworzenie nazwanych kopii szablonu
Etap 2 – zarządzanie zakładkami (zmiana nazw, usuwanie/kopiowanie)
Etap 3 – wypełnianie C15:C19 i D15:D19
         (dla CC: dane stałe z kol. L/M; dla CC-04: dynamiczne kolumny C/D)
Etap 4 – wypełnianie E15:E19 i F15:F19 (dane zmienne per kopia, kol. Q/R i dalej)
Etap 5 – wypełnianie komórek nagłówkowych i stopkowych
         (E4:F4, G6, E5, E6, H55, H57, B228, H228, B230:C230, H230:I230)
Etap 6 – wypełnianie arkusza Wyniki: F24 (per kopia z Strona 3 Q17/S17/…),
         C28, C32 (daty), E28:G28, E32:G32 (podpisy)
Etap 7 – tworzenie kopii dokumentów Word (świadectwa wzorcowania):
         podmiana placeholderów, tabela kalibracyjna D246–G246 per zakładka

UWAGA: openpyxl odczytuje wartości zapisane przez Excel (data_only=True).
Jeśli plik protokołu nie był przeliczony i zapisany w Excelu, niektóre komórki
mogą zwrócić None zamiast wartości formuły.
"""

import os
import re
import time
import shutil
import sys
import zipfile
import datetime
import math
import urllib.parse
from collections import Counter
from copy import deepcopy
from itertools import groupby
import openpyxl
import xlwings as xw

import pz_dane   # wspolny modul: dane przyrzadow z PZ (fallback, gdy Strona 2 pusta)
import cc_config as C   # rejestr ustawien + odczyt zmiennych srodowiskowych z panelu
import cc_widok   # widok paska zakladek w gotowych plikach .xlsx
import cc_excel
import cc_kopia   # kopia zapasowa przed nadpisaniem kopii arkusza / swiadectwa   # wlasne instancje Excela — zamykamy tylko je

# ---------------------------------------------------------------------------
# Wizualne helpers logowania
# ---------------------------------------------------------------------------
def _warn(msg, indent="  "):
    """Ostrzezenie — wyroznia sie w logu, ale wykonanie trwa dalej."""
    print(f"{indent}{'!':->3} UWAGA {'!':->3}  {msg}")

def _err(msg, indent="  "):
    """Blad krytyczny — akcja nie wykonala sie."""
    sep = "!" * max(60, len(msg) + 12)
    print(f"{indent}{sep}")
    print(f"{indent}!!! BLAD: {msg}")
    print(f"{indent}{sep}")

def _ok(msg, indent="  "):
    """Potwierdzenie pomyslnej operacji."""
    print(f"{indent}[OK] {msg}")

def _log_etap(msg, t0, indent="      "):
    """
    Log postepu z czasem od poczatku operacji na kopii. flush=True jest KLUCZOWE —
    dzieki temu widac ostatni wykonany krok nawet gdy Excel sie zawiesi.
    """
    print(f"{indent}[{time.time() - t0:6.1f}s] {msg}", flush=True)


def _zamknij_sesje_excel(app, linked_wbs):
    """Zamyka pliki linkowane i konczy proces Excela (odporne na pad Excela)."""
    for lwb in (linked_wbs or []):
        try:
            lwb.close()
        except Exception:
            pass
    # Quit i — gdy NASZ proces Excela sie zawiesil — zakonczenie go po PID.
    # Excel otwarty przez uzytkownika nie jest ruszany (cc_excel).
    cc_excel.zamknij_excel_xlwings(app)


def _nowa_sesja_excel(folder):
    """
    Tworzy SWIEZA instancje Excela i otwiera w niej pliki linkowane (Wzory / Obliczenia).
    Zwraca (app, linked_wbs, sciezki_linkowane).

    Kazda kopia dostaje wlasna sesje: kopiowanie zakladek z obiektami OLE
    (Equation/Word.Document) zostawia w procesie Excela zasoby, ktorych on nie zwalnia.
    Przy kilku kopiach z wieloma punktami konczylo sie to padem Excela (RPC -2147023170).
    Restart procesu miedzy kopiami kosztuje kilka sekund i eliminuje kumulacje.
    """
    app = xw.App(visible=False, add_book=False)
    app.api.AutomationSecurity = 1   # msoAutomationSecurityLow — wlacza makra bez pytania
    app.api.DisplayAlerts = False
    app.api.AskToUpdateLinks = False
    app.api.Visible = False
    # Blokuj Workbook_Open/Worksheet_Calculate makr JUZ PRZED otwarciem plikow linkowanych
    # (ich makra siegaja \\plum4 i moga uruchamiac Worda).
    app.api.EnableEvents = False
    try:
        app.api.AutoRecover.Enabled = False  # nie twórz plików autoodzyskiwania (.xar)
    except Exception:
        pass

    linked_wbs = []
    sciezki_linkowane = {}
    for plik_link in PLIKI_LINKOWANE:
        sciezka_link = os.path.join(folder, plik_link)
        if os.path.exists(sciezka_link):
            try:
                lwb = _open_book_hidden(app, sciezka_link, update_links=False)
                linked_wbs.append(lwb)
                sciezki_linkowane[plik_link.lower()] = lwb.fullname
            except Exception as exc:
                _warn(f"Nie mozna otworzyc pliku linkowanego: {plik_link}\n"
                      f"      Sciezka lokalna: {sciezka_link}\n"
                      f"      Blad: {type(exc).__name__}: {exc}")
        else:
            _warn(f"Brak pliku linkowanego w folderze roboczym: {plik_link}\n"
                  f"      Sciezka serwerowa: {_info_serwer(plik_link)}\n"
                  f"      Oczekiwano w: {sciezka_link}")
    return app, linked_wbs, sciezki_linkowane

def _open_book_hidden(app, path, **kwargs):
    """
    Otwiera skoroszyt i przywraca ustawienia COM po evencie Workbook_Open.
    Makra moga resetowac Visible/DisplayAlerts — ustawiamy je z powrotem.

    Arkusz obliczeniowy (z 'Wyniki') otwierany jest w trybie RECZNYM, a jego zakladki
    bez pomiarow sa wylaczane z przeliczania, zanim tryb wroci (patrz
    _przeliczanie_zakladek_wg_danych).
    """
    try:
        tryb = app.api.Calculation
        if tryb != -4135:
            app.api.Calculation = -4135     # xlCalculationManual na czas Open()
    except Exception:
        tryb = None                     # bez otwartego skoroszytu Excel nie pozwala zmienic trybu
    try:
        wb = app.books.open(path, **kwargs)
        try:
            app.api.Visible = False
            app.api.DisplayAlerts = False
            app.api.AskToUpdateLinks = False
        except Exception:
            pass
        try:
            if ARKUSZ_WYNIKI in {s.name for s in wb.sheets}:
                _przeliczanie_zakladek_wg_danych(wb)
        except Exception:
            pass
    finally:
        if tryb not in (None, -4135):
            try:
                app.api.Calculation = tryb
            except Exception:
                pass
    return wb


def _przeliczanie_zakladek_wg_danych(wb):
    """
    Zakladki punktow BEZ pomiarow (E15:H19 puste — punkty z PZ do domierzenia)
    nie sa przeliczane: ich formuly (UDF-y z Wzory/Obliczenia) na pustych odczytach
    nie konczyly sie — zlecenie 239: krok 3 wisial >13 min na wlaczeniu trybu
    automatycznego. Zakladki z danymi — przeliczane. EnableCalculation nie jest
    zapisywane w pliku: po otwarciu i uzupelnieniu zakladka liczy sie normalnie.
    Zwraca nazwy wylaczonych zakladek.
    """
    wylaczone = []
    for ws in wb.sheets:
        if ws.name == ARKUSZ_WYNIKI:
            continue
        pusta = _zakladka_bez_pomiarow(ws)
        if ws.api.EnableCalculation == pusta:
            ws.api.EnableCalculation = not pusta
        if pusta:
            wylaczone.append(ws.name)
    return wylaczone

def _info_serwer(nazwa_pliku):
    """Zwraca sciezke serwerowa dla danego pliku (do wyswietlenia w logach)."""
    return LINKI_SERWEROWE.get(nazwa_pliku, LINKI_SERWEROWE.get(nazwa_pliku.lower(), "nieznana"))
# ---------------------------------------------------------------------------

try:
    from docx import Document as DocxDocument
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    _DOCX_OK = True
except ImportError:
    DocxDocument = None  # type: ignore
    _DOCX_OK = False

# =============================================================================
# KONFIGURACJA
#
# Wszystkie wartosci ponizej ustawia sie w PANELU (app_gui.py) — to, co widzisz
# w kodzie, to tylko wartosci DOMYSLNE uzywane przy recznym uruchomieniu skryptu.
# Panel podaje je przez zmienne srodowiskowe (nazwy w nawiasach przy C.*).
# =============================================================================

FOLDER           = os.environ.get("CC_FOLDER") or \
                   r"C:\Users\artisom.azhdzer\Desktop\Script protokoł - arkusz CC"   # folder z plikami xlsx; "." = ten sam co skrypt  r"."
                           # możesz podać pełną ścieżkę, np. r"C:\Moje\Pliki"

PROTOKOL_PLIK    = os.environ.get("CC_PROTOKOL") or "188_LA_TH_2026 - protokół CC_2.xlsx"
SZABLON_PLIK     = os.environ.get("CC_SZABLON") or "xxx_LA_TH_2026 - ILAJ 5.4_11#21 - Wzór ark. obl.Wer.12 z 17.06.2026 - 1 - RH (CC).xlsx"

# Uklad protokolu i szablonu opisuja stale w sekcji "UKLAD FORMULARZY" ponizej
# (nazwy arkuszy, wiersze, kolumny) — to nie sa opcje do zmiany.
PODPISUJACY_1    = C.tekst("GEN_PODPIS_1", "Artsiom Azhdzer")   # B230:C230 (scalona) — podpisujacy z lewej
PODPISUJACY_2    = C.tekst("GEN_PODPIS_2", "Marek Szpakowski")  # H230:I230 (scalona) — podpisujacy z prawej

# --- K18: higrometr punktu rosy w kazdej kopii-zakladce -----------------------
# Wartosc zalezy od KOMORY, w ktorej wykonano wzorcowanie, dlatego ustawia sie ja
# osobno dla kazdej komory. Klucz to typ protokolu:
#   "CC"    — komora CC        (protokol '... - protokół CC.xlsx')
#   "CC-04" — komora CC-04     (protokol '... - protokół CC-04.xlsx')
# Typowe wartosci: "S8000-02", "S8000", "OPTIDEW", "-".
#
# UWAGA: dla punktow TYLKO-TEMPERATURA (zakladka bez RH, np. nazwa '5, -') w K18
# ZAWSZE wpisywane jest "-", niezaleznie od tego ustawienia.
# Arkusza "Wyniki" to nie dotyczy (nie jest modyfikowany).
HIGROMETR_K18_WG_KOMORY = {
    "CC":    C.tekst("GEN_K18_CC", "S8000-02"),
    "CC-04": C.tekst("GEN_K18_CC04", "S8000"),
}
# Uzywane, gdy typ komory nie figuruje w slowniku powyzej.
HIGROMETR_K18_DOMYSLNY = C.tekst("GEN_K18_DOM", "S8000")


def _higrometr_k18(is_cc04):
    """Higrometr do K18 dla biezacego protokolu (CC albo CC-04)."""
    return HIGROMETR_K18_WG_KOMORY.get("CC-04" if is_cc04 else "CC",
                                       HIGROMETR_K18_DOMYSLNY)

# szablon Word, gdy brak aktywnej wilgotnosci
SZABLON_WORD_TYLKO_TEMP = C.tekst("GEN_WORD_TEMP", "xxx_yyy_LA_TH_2026 - tylko temp.docx")
# szablon Word, gdy WSZYSTKIE zakladki maja aktywna wilgotnosc
SZABLON_WORD_Z_RH       = C.tekst("GEN_WORD_RH", "xxx_yyy_LA_TH_2026 - zakres.docx")
# szablon Word, gdy CZESC zakladek ma wilgotnosc, a czesc nie (dwie tabele)
SZABLON_WORD_MIESZANY   = C.tekst("GEN_WORD_MIX", "xxx_yyy_LA_TH_2026 - zakres + temp.docx")
NR_SW_POCZATKOWY    = C.calk("GEN_NR_SW", 1047)   # numer świadectwa pierwszej kopii (rosnaco dla kolejnych)
# numery swiadectw w kolejnosci nr ewidencyjnego zamiast kolejnosci kopii (nr fabrycznego)
NR_SW_WG_EWID       = C.flaga("GEN_NR_SW_WG_EWID", False)

NR_POMIESZCZENIA = C.calk("GEN_NR_POM", 9)                  # numer pomieszczenia środowiskowego
MODEL_CZUJNIKA   = C.tekst("GEN_MODEL_CZUJ", "MX1101-02")   # model czujnika środowiskowego

# Sterowanie etapami:
# - GENERUJ_EXCEL=False: nie tworzy/nie modyfikuje kopii Excel,
#                       korzysta z juz istniejacych kopii (gdy GENERUJ_WORD=True).
# - GENERUJ_WORD=False : pomija Etap 7 (Word).
GENERUJ_EXCEL = True
GENERUJ_WORD  = True

# Pliki linkowane wymagane do przeliczenia formul kalibracyjnych (D246/F246/G246).
# Muszą być otwarte w tej samej sesji Excel — podaj dokładne nazwy z rozszerzeniem.
PLIKI_LINKOWANE     = C.lista("GEN_LINKOWANE", [
    "Obliczenia tdp, RH, C.xls",
    "Wzory.xls",
])

# Od ilu kopiowanych zakladek ostrzegac w logu, ze potrwa to dlugo. Czas jednej kopii
# NIE jest zakladany z gory — mierzymy pierwsza i na tej podstawie szacujemy reszte
# (zalezy od maszyny i od liczby obiektow OLE w szablonie).
PROG_OSTRZEZENIA_KOPII = C.calk("GEN_PROG_OSTRZ", 10)

# Szerokosc paska zakladek w zapisanej kopii (0.0-1.0; reszta miejsca idzie na poziomy
# pasek przewijania). Domyslne 0.6 Excela bywa za male przy wielu punktach i zakladki
# chowaja sie za strzalkami — 0.85 sprawia, ze po otwarciu widac cala liste.
TAB_RATIO = C.liczba("GEN_TAB_RATIO", 0.85)

# Warunki srodowiskowe (Pom. nr 9): maksymalna odleglosc czasowa rekordu czujnika od
# punktu pomiarowego. Gdy najblizszy rekord jest dalej — F/G zostaja PUSTE zamiast
# wpisywac warunki z zupelnie innej chwili (wczesniej brany byl ostatni rekord z pliku,
# przez co kilka punktow dostawalo te same wartosci).
# Czujnik Pom. nr 9 zapisuje co 60 s bez przerw (sprawdzone na pliku rocznym),
# wiec najblizszy rekord jest zawsze w granicach ~30 s. Zapas 2 min pokrywa
# ewentualna zmiane interwalu, a jednoczesnie nie pozwala wpisac warunkow
# sprzed pol godziny. Gdy nic nie miesci sie w tolerancji, F/G zostaja PUSTE.
TOLERANCJA_CZUJNIKA_MIN = C.liczba("GEN_TOL_CZUJ", 2.0)

# =============================================================================
# UKLAD FORMULARZY — stale wynikajace z wzorow PLUM (ILAJ 5.4/11).
# To NIE sa opcje do zmiany: inna wartosc wymagalaby przerobienia samych formularzy.
# Trzymane osobno, zeby nie mieszaly sie z konfiguracja powyzej.
# =============================================================================
ARKUSZ_STRONA2 = "Strona 2"   # protokol: tabela przyrzadow (= lista kopii do zrobienia)
ARKUSZ_STRONA3 = "Strona 3"   # protokol: punkty pomiarowe (= zakladki w kopii)
# Arkusz zbiorczy w kopii. NIE jest zakladka punktu pomiarowego, wiec nie podlega
# usuwaniu/przemianowaniu razem z nimi — ale skrypt go modyfikuje (tabele wynikow,
# formula histerezy, podpisy, F24/C28/C32).
ARKUSZ_WYNIKI  = "Wyniki"

START_ROW_S2   = 11   # pierwszy wiersz przyrzadu w Strona 2
START_ROW_S3   = 20   # pierwszy wiersz bloku punktu w Strona 3
BLOK_S3        = 5    # wierszy na jeden punkt pomiarowy w Strona 3

START_COL_E_S3 = 17   # kolumna Q — odczyty 1. przyrzadu (zrodlo dla E15:E19 w kopii)
START_COL_F_S3 = 18   # kolumna R — wilgotnosc 1. przyrzadu (zrodlo dla F15:F19)
KROK_COL_EF    = 2    # kazdy kolejny przyrzad to para kolumn dalej w prawo

# Docelowe sciezki serwerowe dla linkow zewnetrznych, ktore maja byc
# przywrocone na koncu (po wypelnieniu i odczycie kalibracji).
LINKI_SERWEROWE = {
    "Obliczenia tdp, RH, C.xls": C.tekst(
        "GEN_LINK_OBLICZENIA", r"\\plum4\LabPomiarowe\Obliczenia tdp, RH, C.xls"),
    "Wzory.xls": C.tekst("GEN_LINK_WZORY", r"\\plum4\LabPomiarowe\Wzory.xls"),
}

# --- Sprzatanie plikow autoodzyskiwania Excela (%AppData%\Microsoft\Excel) ---
# Te pliki (.xar + migawki .xlsb/.xls) zostaja po awariach Excela i potrafia sie
# nazbierac do setek MB, przez co Excel przy starcie probuje je odzyskac i pada.
# Skrypt czysci je PRZED uruchomieniem, ale tylko starsze niz prog ponizej —
# dzieki temu ewentualne dzisiejsze odzyskiwanie RECZNEJ pracy nie zostanie usuniete.
CZYSC_AUTORECOVER = True              # False = nie ruszaj folderu autoodzyskiwania (patrz GEN_AUTOREC nizej)
CZYSC_AUTORECOVER_STARSZE_NIZ_DNI = C.calk("GEN_AUTOREC_DNI", 1)  # usuwaj tylko starsze niz tyle dni; 0 = czysc wszystko

# Dla protokolow CC-04 dane E/F startuja od S/T zamiast Q/R.
PRZESUNIECIE_STARTU_KOL_CC04 = 2
WIERSZ_TYPU_CC04_S3 = 14

# Mapowanie typu z S14:T14 (kolejne kopie: U14:V14, W14:X14, ...)
# na stale wartosci zapisywane do K11/K12/K13/K17 w zakladkach roboczych.
_MAP_CC04_DOMYSLNA = [
    ["LG", "Pt100-09", "1586A-02", "101", "CC-04-LG"],
    ["LD", "Pt100-01", "1586A-02", "105", "CC-04-LD"],
    ["PD", "Pt100-18", "1586A-02", "107", "CC-04-PD"],
    ["PG", "Pt100-13", "1586A-02", "103", "CC-04-PG"],
]


def _mapowanie_cc04(wiersze):
    """Zamienia tabele [tag, K11, K12, K13, K17] na slownik uzywany w Etapie 5."""
    mapa = {}
    for w in wiersze:
        if not w or not str(w[0]).strip():
            continue
        pola = [str(x).strip() if x is not None else "" for x in w] + [""] * 5
        mapa[pola[0].upper()] = {"K11": pola[1], "K12": pola[2],
                                 "K13": pola[3], "K17": pola[4]}
    return mapa


MAPOWANIE_TYPU_CC04 = _mapowanie_cc04(C.tabela("GEN_MAP_CC04", _MAP_CC04_DOMYSLNA))

# Komora CC ma jeden czujnik wzorcowy. Do tej pory jego numer siedzial WYLACZNIE
# w szablonie arkusza obliczeniowego (K11 = 'Pt100-11'), wiec po wymianie czujnika
# w komorze kopie i tak dostawaly stary numer — nie bylo gdzie go zmienic.
# Wartosci domyslne sa takie jak w szablonie, wiec bez zmian w panelu kopie
# wygladaja dokladnie jak dotad (pilnuje tego testy/test_czujnik_komory.py).
PARAMETRY_CC = {
    "K11": C.tekst("GEN_CC_CZUJNIK", "Pt100-11"),
    "K12": C.tekst("GEN_CC_PRZYRZAD", "K2001"),
    "K13": C.tekst("GEN_CC_WEJSCIE", "-"),
    "K17": C.tekst("GEN_CC_KOMORA", "CC"),
}

# Dla CC-04:
# - C15:C19 bierzemy z kolumny zależnej od typu (LG/PG/LD/PD),
# - D15:D19 bierzemy z kolumny O (15).
MAPOWANIE_KOLUMNY_C_CC04 = {
    "LG": 11,  # K
    "PG": 12,  # L
    "LD": 13,  # M
    "PD": 14,  # N
}
KOLUMNA_D_CC04_S3 = 15  # O

# Filtr kolorow danych z arkusza Strona 3:
# - komorki zielone (#CCFFCC) sa brane,
# - komorki szare (#BFBFBF) sa pomijane,
# - pozostale kolory wg BIERZ_INNE_KOLORY_S3.
FILTRUJ_KOLOR_S3      = C.flaga("GEN_FILTR_KOLOR", True)
KOLOR_AKTYWNY_S3      = C.tekst("GEN_KOLOR_AKT", "#CCFFCC")
KOLOR_POMIJANY_S3     = C.tekst("GEN_KOLOR_POM", "#BFBFBF")
BIERZ_INNE_KOLORY_S3  = C.flaga("GEN_INNE_KOLORY", False)
# Jesli True, kopia dostaje tylko te zakladki, ktore maja dane E/F
# (po filtracji kolorow) dla konkretnej kopii.
USUWAJ_PUSTE_BLOKI_KOPII_S3 = C.flaga("GEN_PUSTE", True)
# Kazdy punkt z PZ przyrzadu dostaje zakladke, takze bez pomiarow w protokole —
# operator domierza go pozniej i nie musi recznie kopiowac zakladek.
ZAKLADKI_WSZYSTKICH_PUNKTOW_PZ = C.flaga("GEN_PUNKTY_PZ", True)
_PZ_PUNKTY_PRZYRZADOW_CACHE = None

# Przyrzad wyszarzony w CALOSCI na Stronie 3 (zaden blok E/F nie jest aktywny)
# nie dostaje ani kopii Excel, ani swiadectwa Word. Bez tego powstawal plik z
# samym arkuszem Wyniki i swiadectwo z pusta tabela kalibracji.
POMIJAJ_PRZYRZADY_BEZ_DANYCH = C.flaga("GEN_POMIJAJ_PUSTE", True)

# Przelaczniki dla kroku 6 (arkusz porownawczy, generuj_porownanie.py). Krok 3
# ich nie zmienia — wartosci ponizej to jego zwykle zachowanie.
#   * warunki srodowiskowe: krok 6 ich nie liczy — sluza swiadectwom, a liczenie
#     zapisuje F/G do protokolu kroku 3 po wierszach co 5 (protokol z przekladkami
#     ma bloki gdzie indziej),
#   * Wyniki: tabela temperatur bez wyboru reprezentanta — kazda zakladka ma wiersz.
OBLICZAJ_WARUNKI_SRODOWISKOWE = True
WYNIKI_WSZYSTKIE_ZAKLADKI = False
# Kolor karty zakladki zbudowanej z szarych (pomijanych) komorek protokolu.
KOLOR_KARTY_SZAREJ = 0xBFBFBF


# --- Nadpisania z panelu GUI (app_gui.py) przez zmienne srodowiskowe ---
GENERUJ_EXCEL = C.flaga("GEN_EXCEL", GENERUJ_EXCEL)
GENERUJ_WORD  = C.flaga("GEN_WORD", GENERUJ_WORD)
CZYSC_AUTORECOVER = C.flaga("GEN_AUTOREC", CZYSC_AUTORECOVER)
SPRZATAJ_ZAWIESZONE_EXCELE = C.flaga("GEN_SPRZATAJ_EXCEL", True)
# Przetworniki z panelu (tabela PRZETWORNIKI) — patrz pz_dane.przetworniki_z_tabeli.
TABELA_PRZETWORNIKOW = C.tabela("PRZETWORNIKI", [])
# Swiadectwo przetwornika z jednym wyjsciem — wilgotnosci (szablon z placeholderami
# [symbol_wy], [jedn_wy], [rh_min]..., kolumna Im: [prad_N_RH]).
SZABLON_WORD_PRZETW_RH = C.tekst("GEN_WORD_PRZETW_RH", "xxx_yyy_LA_TH_2026 - przetwornik RH.docx")
# ... z wyjsciem temperatury; z oboma wyjsciami (wszystkie punkty z RH); z oboma,
# gdy czesc punktow jest tylko temperaturowa (dwie tabele, jak 'zakres + temp').
SZABLON_WORD_PRZETW_T = C.tekst("GEN_WORD_PRZETW_T", "xxx_yyy_LA_TH_2026 - przetwornik T.docx")
SZABLON_WORD_PRZETW_TH = C.tekst("GEN_WORD_PRZETW_TH", "xxx_yyy_LA_TH_2026 - przetwornik TH.docx")
SZABLON_WORD_PRZETW_MIX = C.tekst("GEN_WORD_PRZETW_MIX",
                                  "xxx_yyy_LA_TH_2026 - przetwornik TH + temp.docx")
# Szablon arkusza dla przetwornikow ('Wyniki' z wiersza 253) — patrz cc_szablon_przetwornika.
SZABLON_PRZETWORNIKA = os.environ.get("CC_SZABLON_PRZETW") or (
    "xxx_LA_TH_2026 - ILAJ 5.4_11#21 - Wzór ark. obl.Wer.12 z 17.06.2026 - 1 - Przetwornik (CC).xlsx")
# Przetwornik tylko RH — 'Wyniki' 1:1 jak w recznie przygotowanych (230, 263051).
SZABLON_PRZETWORNIKA_RH = os.environ.get("CC_SZABLON_PRZETW_RH") or (
    "xxx_LA_TH_2026 - ILAJ 5.4_11#21 - Wzór ark. obl.Wer.12 z 17.06.2026 - 1 - Przetwornik RH (CC).xlsx")
# Przyrzad z wyswietlaczem i wyjsciem analogowym (zlecenie 239, PTU303 D4850103) —
# jeden arkusz; 'Wyniki' 1:1 jak w recznie przygotowanym (patrz _polacz_wyswietlacz_z_wyjsciem).
# Swiadectwo takiego przyrzadu — wzor 1276/239/LA/TH/2026 (ang.): piec tabel wynikow jak
# sekcje 'Wynikow' arkusza (patrz _wypelnij_swiadectwo_th_przetw).
SZABLON_WORD_TH_PRZETW = C.tekst("GEN_WORD_TH_PRZETW", "xxx_yyy_LA_TH_2026 - TH + przetwornik (ang).docx")
SZABLON_TH_PRZETWORNIKA = os.environ.get("CC_SZABLON_TH_PRZETW") or (
    "xxx_LA_TH_2026 - ILAJ 5.4_11#21 - Wzór ark. obl.Wer.12 z 17.06.2026 - 1 - TH + Przetwornik (CC).xlsx")

# =============================================================================
# WARUNKI ŚRODOWISKOWE — czujnik + Wzory.xls
# =============================================================================

def _sciezka_pliku_czujnika(nr_pom, model, rok):
    """Returns path to sensor file: local folder first, then network."""
    plik = f"Pom. nr {nr_pom} ({model}) - {rok}.xlsx"
    lokalna = os.path.join(FOLDER, plik)
    if os.path.exists(lokalna):
        return lokalna
    folder_siec = (
        rf"\\PLUM4\LabPomiarowe\Odczyty z rejestratorów środowiskowych"
        rf"\Pom. nr {nr_pom} (dom. {model})"
    )
    return os.path.join(folder_siec, plik)


def _wczytaj_dane_czujnika_miesiac(sciezka_pliku, rok, miesiac):
    """Reads (datetime, temp, hum) rows from sensor xlsx for given month/year sheet."""
    if not os.path.exists(sciezka_pliku):
        print(f"    [UWAGA] Brak pliku czujnika srodowiskowego: {sciezka_pliku}")
        return []
    try:
        wb_c = openpyxl.load_workbook(sciezka_pliku, read_only=True, data_only=True)
        nazwa_ark = f"{miesiac:02d}'{str(rok)[2:]}"
        if nazwa_ark not in wb_c.sheetnames:
            print(f"    [UWAGA] Brak arkusza '{nazwa_ark}' w pliku czujnika. Dostepne: {wb_c.sheetnames}")
            wb_c.close()
            return []
        ws_c = wb_c[nazwa_ark]
        wyniki = []
        for row in ws_c.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 3 or row[0] is None:
                continue
            a_val, b_val, c_val = row[0], row[1], row[2]
            if isinstance(a_val, datetime.datetime):
                dt = a_val
            elif isinstance(a_val, str):
                try:
                    dt = datetime.datetime.strptime(a_val.strip(), "%d.%m.%Y %H:%M:%S")
                except ValueError:
                    continue
            else:
                continue
            try:
                temp = float(b_val) if b_val is not None else None
                hum = float(c_val) if c_val is not None else None
            except (TypeError, ValueError):
                continue
            if temp is not None:
                wyniki.append((dt, temp, hum))
        wb_c.close()
        return wyniki
    except Exception as e:
        print(f"    [UWAGA] Blad odczytu pliku czujnika: {e}")
        return []


def _szukaj_th_w_danych_czujnika(dane, target_dt, tol_min=None):
    """
    Zwraca (temp, hum) z rekordu czujnika NAJBLIZSZEGO czasowo target_dt — ale tylko gdy
    miesci sie w tolerancji TOLERANCJA_CZUJNIKA_MIN.

    Bez tego ograniczenia, gdy czujnik nie ma danych na dany czas (np. wzorcowanie trwalo
    dluzej niz zapis czujnika), zwracany byl OSTATNI rekord z pliku — i te same warunki
    srodowiskowe trafialy do wielu roznych punktow. Teraz w takim wypadku zwracamy
    (None, None), a komorki F/G zostaja puste do recznego uzupelnienia.
    Zwraca dodatkowo odchylke w sekundach jako trzeci element (do logu).
    """
    if not dane:
        return None, None, None
    if tol_min is None:
        tol_min = TOLERANCJA_CZUJNIKA_MIN
    best = min(dane, key=lambda x: abs((x[0] - target_dt).total_seconds()))
    odchylka_s = abs((best[0] - target_dt).total_seconds())
    if odchylka_s > tol_min * 60:
        return None, None, odchylka_s
    return best[1], best[2], odchylka_s


def _parse_date_s3(val):
    """Parses date from Strona 3 E column value (datetime.datetime, date, or string)."""
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if isinstance(val, str):
        for fmt in ("%d.%m.%Y", "%Y-%m-%d"):
            try:
                return datetime.datetime.strptime(val.strip(), fmt).date()
            except ValueError:
                continue
    return None


def _parse_time_s3(val):
    """Parses time from Strona 3 E column value (datetime, time, float fraction, or string)."""
    if isinstance(val, datetime.datetime):
        return val.time()
    if isinstance(val, datetime.time):
        return val
    if isinstance(val, (int, float)):
        # Excel stores time as fraction of day (e.g. 0.375 = 09:00:00)
        total_sec = int(round(val * 86400))
        total_sec = total_sec % 86400
        h = total_sec // 3600
        m = (total_sec % 3600) // 60
        s = total_sec % 60
        return datetime.time(h, m, s)
    if isinstance(val, str):
        for fmt in ("%H:%M:%S", "%H:%M"):
            try:
                return datetime.datetime.strptime(val.strip(), fmt).time()
            except ValueError:
                continue
    return None


def _oblicz_warunki_srodowiskowe(app, wb, dane_zakladek, nr_pom, model, _cache_fg=None):
    """
    Uses dates/times from dane_zakladek (read from the PROTOCOL's Strona 3) to look
    up T/H from the environmental sensor file, writes T/H into F/G cells of the
    COPY's Strona 3 (wb), then uses Wzory.xls (already open in app) to compute
    min/max ranges.
    Returns: {"temp_min":..., "temp_max":..., "wilg_min":..., "wilg_max":...} or None.
    Wzory.xls is reverted to its original state after calculation (not saved).
    """
    # Pusta zakladka punktu z PZ nie ma bloku w protokole ani daty pomiaru.
    dane_zakladek = [zd for zd in dane_zakladek if not zd.get("bez_pomiarow")]
    # Warunki srodowiskowe (pomieszczenie) sa IDENTYCZNE dla wszystkich kopii — zaleza od
    # daty/godziny punktu, a nie od przyrzadu. Gdy komplet F/G jest juz w cache z pierwszej
    # kopii, nie ma po co otwierac protokolu ani pliku czujnika (16 MB) po raz kolejny.
    _bloki = [zd.get("block_idx", 0) for zd in dane_zakladek]
    _komplet_z_cache = bool(_cache_fg) and all(b in _cache_fg for b in _bloki)
    if _komplet_z_cache:
        print(f"    [Srodowisko] Komplet F/G z cache ({len(_bloki)} blokow) — "
              f"nie otwieram protokolu ani pliku czujnika.")

    ws_s3 = None
    if ARKUSZ_STRONA3 in {s.name for s in wb.sheets}:
        ws_s3 = wb.sheets[ARKUSZ_STRONA3]

    # Kopia pochodzi z szablonu bez Strona 3 — pisz F/G bezposrednio do protokolu.
    wb_protokol_s3 = None
    if ws_s3 is None and not _komplet_z_cache:
        protokol_sciezka = os.path.join(FOLDER, PROTOKOL_PLIK)
        try:
            for bk in app.books:
                if os.path.normcase(bk.fullname) == os.path.normcase(protokol_sciezka):
                    wb_protokol_s3 = bk
                    break
            if wb_protokol_s3 is None and os.path.exists(protokol_sciezka):
                wb_protokol_s3 = _open_book_hidden(app, protokol_sciezka, update_links=False)
            if wb_protokol_s3 is not None and ARKUSZ_STRONA3 in {s.name for s in wb_protokol_s3.sheets}:
                ws_s3 = wb_protokol_s3.sheets[ARKUSZ_STRONA3]
                print(f"    [Srodowisko] Brak Strona 3 w kopii — F/G zapisywane do protokolu.")
        except Exception as _e:
            _warn(f"Nie mozna otworzyc protokolu do zapisu F/G: {protokol_sciezka}\n"
                  f"        {type(_e).__name__}: {_e}", indent="    ")

    cache_czujnika = {}

    def _dane_miesiaca(rok, miesiac):
        key = (rok, miesiac)
        if key not in cache_czujnika:
            sciezka = _sciezka_pliku_czujnika(nr_pom, model, rok)
            cache_czujnika[key] = _wczytaj_dane_czujnika_miesiac(sciezka, rok, miesiac)
        return cache_czujnika[key]

    dane_th = []
    protokol_changed = False
    print(f"    [Srodowisko] Zakladki do przetworzenia: {len(dane_zakladek)}")
    for zd in dane_zakladek:
        data_val = zd.get("K4_val")
        czas_st_raw = zd.get("czas_start")
        czas_kon_raw = zd.get("czas_koniec")
        blk = zd.get("block_idx", "?")
        if data_val is None:
            print(f"      blok {blk}: brak daty, pomijam")
            continue
        data = _parse_date_s3(data_val)
        if data is None:
            print(f"      blok {blk}: nie mozna sparsowac daty, pomijam")
            continue
        block_idx = zd.get("block_idx", 0)
        row_base = START_ROW_S3 + block_idx * BLOK_S3

        # Jesli F/G juz wpisane w protokole — czytaj z nich i pomijaj wyszukiwanie czujnika.
        # Dane F/G sa identyczne dla wszystkich kopii — po pierwszym odczycie uzywamy cache.
        if _cache_fg is not None and block_idx in _cache_fg:
            f2, g2, f3, g3 = _cache_fg[block_idx]
            for t, h in [(f2, g2), (f3, g3)]:
                if t is not None:
                    dane_th.append((t, h))
            continue

        if ws_s3 is not None:
            f2 = ws_s3.range(f"F{row_base + 2}").value
            f3 = ws_s3.range(f"F{row_base + 3}").value
            g2 = ws_s3.range(f"G{row_base + 2}").value
            g3 = ws_s3.range(f"G{row_base + 3}").value
            if f2 is not None and f3 is not None:
                if _cache_fg is not None:
                    _cache_fg[block_idx] = (f2, g2, f3, g3)
                print(f"      blok {blk}: F/G juz wypelnione ({f2}/{g2}, {f3}/{g3}), pomijam czujnik")
                for t, h in [(f2, g2), (f3, g3)]:
                    if t is not None:
                        dane_th.append((t, h))
                continue

        rok_bloku = data.year
        mies_bloku = data.month
        dane = _dane_miesiaca(rok_bloku, mies_bloku)
        print(f"      blok {blk}: {data}  start={czas_st_raw!r}  koniec={czas_kon_raw!r}")
        print(f"        -> rekordow czujnika na {mies_bloku:02d}/{rok_bloku}: {len(dane)}")
        for czas_val, row_offset, etykieta in [
            (czas_st_raw, 2, "start"),
            (czas_kon_raw, 3, "koniec"),
        ]:
            czas = _parse_time_s3(czas_val)
            if czas is None:
                print(f"        -> {etykieta}: nie mozna sparsowac czasu ({czas_val!r}), pomijam")
                continue
            target_dt = datetime.datetime.combine(data, czas)
            temp, hum, odch_s = _szukaj_th_w_danych_czujnika(dane, target_dt)
            if temp is None and odch_s is not None:
                print(f"        -> {etykieta} {target_dt}: BRAK danych czujnika "
                      f"(najblizszy rekord {odch_s/60:.0f} min od punktu, limit "
                      f"{TOLERANCJA_CZUJNIKA_MIN} min) — F/G zostaja puste")
            else:
                print(f"        -> {etykieta} {target_dt}: T={temp}, H={hum}"
                      f"{f' (rekord {odch_s/60:.0f} min od punktu)' if odch_s else ''}")
            if ws_s3 is not None and temp is not None:
                ws_s3.range(f"F{row_base + row_offset}").value = temp
                protokol_changed = True
            if ws_s3 is not None and hum is not None:
                ws_s3.range(f"G{row_base + row_offset}").value = hum
            if temp is not None:
                dane_th.append((temp, hum))

    # Zapisz protokol tylko gdy cos zmieniono.
    if wb_protokol_s3 is not None and protokol_changed:
        try:
            wb_protokol_s3.save()
            print(f"    [Srodowisko] Zapisano F/G do Strona 3 protokolu.")
        except Exception as _e:
            print(f"    [UWAGA] Nie mozna zapisac protokolu po wpisaniu F/G: {_e}")

    if not dane_th:
        print("    [UWAGA] Brak danych T/H ze srodowiska — pomijam obliczenie zakresow.")
        return None

    return _zakresy_z_wzorow(app, dane_th, nr_pom, model, wb)


_WIERSZY_DANYCH_SROD = 103          # wiersze na pary (T, RH) w 'Srodowiskowe'
_ZAKRES_SZUKANIA_UKLADU = 400
# Uklad 'Srodowiskowe' sprzed 16.12.2026 — zapas, gdy etykiet nie da sie znalezc.
UKLAD_SROD_DAWNY = {"wiersz_danych": 115, "pom": "G116", "model": "G117",
                    "t_min": "L137", "t_max": "N137", "rh_min": "L138", "rh_max": "N138",
                    "z_etykiet": False}


def uklad_srodowiskowe(wartosci):
    """
    Adresy komorek arkusza 'Srodowiskowe' (Wzory.xls) znalezione po ETYKIETACH.

    Wzory.xls z 16.12.2026 przesunal caly blok o 18 wierszy (nowe przyrzady wyzej) i chroni
    arkusz — komorki wejsciowe sa jednak odblokowane, wiec ochrony nie zdejmujemy:
    dane od B133 (bylo B115), pomieszczenie G134 (G116), wyniki L155/N155 (L137/N137) —
    stale adresy wpisywaly T/H w scalona komorke i swiadectwa dostawaly '(— ÷ —)'.
    `wartosci` — wiersze A1:P.. (lista list). Szukane: 'DANE Z POMIAROW' (kolumna B;
    dane od wiersza pod '°C'), 'POMIESZCZENIE:' i 'POMIARY:' (F -> wartosc w G),
    'Temperatura otoczenia' i 'Wilgotnosc' (G -> min w L, max w N).
    Brak ktorejkolwiek etykiety -> UKLAD_SROD_DAWNY.
    """
    def tekst(v):
        return str(v or "").strip().lower()

    wiersze = [list(w) if isinstance(w, (list, tuple)) else [w] for w in (wartosci or [])]

    def komorka(r, c):
        return wiersze[r][c] if r < len(wiersze) and c < len(wiersze[r]) else None

    def znajdz(kol, poczatek, od=0):
        return next((r for r in range(od, len(wiersze)) if tekst(komorka(r, kol)).startswith(poczatek)), None)

    dane = znajdz(1, "dane z pomiar")
    st = znajdz(1, "°c", dane) if dane is not None else None
    pom, mod = znajdz(5, "pomieszczenie"), znajdz(5, "pomiary")
    t_ot = znajdz(6, "temperatura otocz", dane or 0)
    rh = znajdz(6, "wilgotno", t_ot) if t_ot is not None else None
    if None in (st, pom, mod, t_ot, rh):
        return dict(UKLAD_SROD_DAWNY)
    return {"wiersz_danych": st + 2, "pom": f"G{pom + 1}", "model": f"G{mod + 1}",
            "t_min": f"L{t_ot + 1}", "t_max": f"N{t_ot + 1}",
            "rh_min": f"L{rh + 1}", "rh_max": f"N{rh + 1}", "z_etykiet": True}


def _zakresy_z_wzorow(app, dane_th, nr_pom, model, wb=None):
    """
    Zakresy warunkow srodowiskowych z par (T, RH) przez Wzory.xls (otwarty w `app`).
    Wspolne dla kroku 3 i kroku 5 (swiadectwa z gotowych arkuszy). Wzory.xls wraca
    do stanu sprzed obliczen (bez zapisu).
    """
    # Find Wzory.xls in the currently open books
    wzory_wb = None
    for bk in app.books:
        if bk.name.lower() == "wzory.xls":
            wzory_wb = bk
            break
    if wzory_wb is None:
        print("    [UWAGA] Plik Wzory.xls nie jest otwarty — pomijam obliczenie zakresow srodowiskowych.")
        return None

    try:
        ws_env = wzory_wb.sheets["Środowiskowe"]
    except Exception:
        print("    [UWAGA] Brak arkusza 'Srodowiskowe' w Wzory.xls.")
        return None

    # Arkusz bywa chroniony (Wzory.xls z 16.12.2026) — ochrony NIE zdejmujemy: komorki
    # wejsciowe (dane T/RH, pomieszczenie, przyrzad) sa odblokowane, a wyniki to formuly
    # tylko do odczytu. Trzeba jedynie trafic w wlasciwe adresy (uklad_srodowiskowe).
    u = uklad_srodowiskowe(ws_env.range(f"A1:P{_ZAKRES_SZUKANIA_UKLADU}").value)
    if u["z_etykiet"]:
        print(f"    [Srodowisko] Wzory.xls: dane od B{u['wiersz_danych']}, pomieszczenie "
              f"{u['pom']}, wyniki {u['t_min']}..{u['rh_max']}.")
    zakres_b = f"B{u['wiersz_danych']}:B{u['wiersz_danych'] + _WIERSZY_DANYCH_SROD - 1}"
    zakres_c = zakres_b.replace("B", "C")

    # Save originals to revert after calculation
    g116_orig = ws_env.range(u["pom"]).value
    g117_orig = ws_env.range(u["model"]).value
    b_orig = ws_env.range(zakres_b).value
    c_orig = ws_env.range(zakres_c).value

    zakresy = None
    try:
        ws_env.range(u["pom"]).value = nr_pom
        ws_env.range(u["model"]).value = model
        ws_env.range(zakres_b).clear_contents()
        ws_env.range(zakres_c).clear_contents()
        dane_th_valid = [(t, h) for t, h in dane_th if t is not None]
        for i, (temp, hum) in enumerate(dane_th_valid[:_WIERSZY_DANYCH_SROD]):
            ws_env.range(f"B{u['wiersz_danych'] + i}").value = temp
            if hum is not None:
                ws_env.range(f"C{u['wiersz_danych'] + i}").value = hum
        app.api.DisplayAlerts = False
        app.api.AskToUpdateLinks = False
        app.api.EnableEvents = False
        for _ws in (wb or wzory_wb).sheets:
            _ws.api.Calculate()
        app.api.EnableEvents = True
        temp_min = ws_env.range(u["t_min"]).value
        temp_max = ws_env.range(u["t_max"]).value
        wilg_min = ws_env.range(u["rh_min"]).value
        wilg_max = ws_env.range(u["rh_max"]).value
        zakresy = {
            "temp_min": temp_min,
            "temp_max": temp_max,
            "wilg_min": wilg_min,
            "wilg_max": wilg_max,
        }
    except Exception as e:
        print(f"    [UWAGA] Blad obliczen srodowiskowych: {e}")
    finally:
        try:
            ws_env.range(u["pom"]).value = g116_orig
            ws_env.range(u["model"]).value = g117_orig
            ws_env.range(zakres_b).clear_contents()
            ws_env.range(zakres_c).clear_contents()
            if b_orig:
                ws_env.range(zakres_b).value = b_orig
            if c_orig:
                ws_env.range(zakres_c).value = c_orig
        except Exception:
            pass

    return zakresy


def _formatuj_zakres_srodowiskowy(v, miejsca=1):
    """
    Formatuje wartosc warunkow srodowiskowych do swiadectwa Word.

    miejsca=1 — temperatura otoczenia, np. '21,8' (przecinek dziesietny PL).
    miejsca=0 — wilgotnosc wzgledna, np. '30' — BEZ przecinka.

    Wilgotnosc w swiadectwach podaje sie w pelnych procentach; wczesniej kazda
    wartosc dostawala doklejone ',0' ('30,0 ÷ 54,0 %'), co nie odpowiada
    rozdzielczosci tego pomiaru.

    Zaokraglamy „w gore od polowy" (30,5 -> 31), a nie bankowo jak wbudowane
    round(), ktore dla 30,5 dalo by 30, a dla 31,5 — 32.
    """
    if v is None:
        return "—"
    try:
        f = float(v)
    except (TypeError, ValueError):
        return str(v)
    if miejsca == 0:
        return str(int(math.floor(f + 0.5)) if f >= 0 else -int(math.floor(-f + 0.5)))
    return f"{f:.{miejsca}f}".replace(".", ",")


def _oblicz_zakresy_srodowiskowe_z_istniejacych_kopii(folder, nazwy, dane_zakladek_per_kopia):
    """
    Computes per-copy environmental ranges for already-existing Excel copies
    (GENERUJ_EXCEL=False path). Opens each copy via xlwings, fills Strona 3
    F/G cells from sensor data, computes min/max via Wzory.xls, saves copy.
    Returns list of dicts (or None entries on failure).
    """
    n = len(nazwy)
    zakresy_per_kopia = []
    app = xw.App(visible=False, add_book=False)
    app.api.AutomationSecurity = 1
    app.api.DisplayAlerts = False
    app.api.AskToUpdateLinks = False
    app.api.Visible = False
    # Blokuj Workbook_Open/Worksheet_Calculate makr JUZ PRZED otwarciem plikow
    # linkowanych (Wzory.xls / Obliczenia tdp, RH, C.xls) — ich makra siegaja
    # \\plum4 i moga uruchamiac Worda, co zawiesza skrypt. UDF-y dzialaja i tak
    # (EnableEvents nie dotyczy funkcji, tylko zdarzen). Poszczegolne operacje
    # przywracaja EnableEvents wg potrzeby.
    app.api.EnableEvents = False
    try:
        app.api.AutoRecover.Enabled = False  # nie twórz plików autoodzyskiwania (.xar)
    except Exception:
        pass
    try:
        for plik_link in PLIKI_LINKOWANE:
            sciezka_link = os.path.join(folder, plik_link)
            if os.path.exists(sciezka_link):
                try:
                    _open_book_hidden(app, sciezka_link, update_links=False)
                    _ok(f"Otwarto plik linkowany: {plik_link}")
                except Exception as exc:
                    _warn(f"Nie mozna otworzyc pliku linkowanego: {plik_link}\n"
                          f"      Sciezka lokalna: {sciezka_link}\n"
                          f"      Blad: {type(exc).__name__}: {exc}")
        for j, nazwa in enumerate(nazwy):
            print(f"    [Srodowisko {j+1:>{len(str(n))}}/{n}] {nazwa}")
            sciezka = os.path.join(folder, nazwa)
            dane_zak = dane_zakladek_per_kopia[j] if j < len(dane_zakladek_per_kopia) else []
            wb = _open_book_hidden(app, sciezka, update_links=False)
            zakresy = None
            try:
                zakresy = _oblicz_warunki_srodowiskowe(app, wb, dane_zak, NR_POMIESZCZENIA, MODEL_CZUJNIKA)
                if zakresy is not None:
                    app.api.DisplayAlerts = False
                    app.api.AskToUpdateLinks = False
                    app.api.EnableEvents = False
                    for _ws in wb.sheets:
                        _ws.api.Calculate()
                    app.api.EnableEvents = True
                    wb.save()
            except Exception as e:
                print(f"    [UWAGA] Blad obliczen srodowiskowych dla '{nazwa}': {e}")
            finally:
                try:
                    wb.close()
                except Exception:
                    pass
            zakresy_per_kopia.append(zakresy)
    finally:
        cc_excel.zamknij_excel_xlwings(app)
    return zakresy_per_kopia


# =============================================================================
# FUNKCJE POMOCNICZE
# =============================================================================

def _cell_to_str(value):
    """
    Konwertuje wartość komórki do stringa.
    - None          → ""
    - float bez ułamka (np. 20.0) → "20"
    - float z ułamkiem (np. 20.3) → "20.3"
    - pozostałe     → str(value).strip()
    """
    if value is None:
        return ""
    if isinstance(value, float):
        return str(int(value)) if value == int(value) else str(value)
    return str(value).strip()


def _excel_color_to_hex(ole_color):
    """Konwertuje kolor COM Excela (OLE BGR int) do postaci #RRGGBB."""
    if ole_color in (None, ""):
        return None
    try:
        kolor = int(ole_color)
    except (TypeError, ValueError):
        return None

    r = kolor & 0xFF
    g = (kolor >> 8) & 0xFF
    b = (kolor >> 16) & 0xFF
    return f"#{r:02X}{g:02X}{b:02X}"


def _kolor_komorki_hex_xlwings(cell):
    """Zwraca kolor komorki jako #RRGGBB (DisplayFormat->Interior fallback)."""
    try:
        ole_color = cell.api.DisplayFormat.Interior.Color
    except Exception:
        try:
            ole_color = cell.api.Interior.Color
        except Exception:
            ole_color = None
    return _excel_color_to_hex(ole_color)


def _czy_bierz_dane_po_kolorze(hex_color):
    """Decyduje czy pobierac wartosc komorki na podstawie koloru."""
    if not FILTRUJ_KOLOR_S3:
        return True

    if hex_color is None:
        return BIERZ_INNE_KOLORY_S3

    kolor = str(hex_color).upper()
    if kolor == KOLOR_AKTYWNY_S3.upper():
        return True
    if kolor == KOLOR_POMIJANY_S3.upper():
        return False
    return BIERZ_INNE_KOLORY_S3


def _wartosc_s3_po_kolorze_xlwings(cell):
    """Zwraca wartosc komorki tylko gdy kolor jest dozwolony przez konfiguracje."""
    if _czy_bierz_dane_po_kolorze(_kolor_komorki_hex_xlwings(cell)):
        return cell.value
    return None


def _wartosc_z_scalonej_komorki_xlwings(cell):
    """Zwraca wartosc z obszaru scalonego (top-left), fallback: zwykla wartosc."""
    try:
        if cell.api.MergeCells:
            return cell.api.MergeArea.Cells(1, 1).Value
    except Exception:
        pass
    return cell.value


def _czy_wartosc_niepusta(value):
    """True dla wartosci, ktore traktujemy jako realne dane pomiarowe."""
    if value is None:
        return False
    if isinstance(value, str) and value.strip() == "":
        return False
    return True


def _get_number_format(cell):
    """Zwraca NumberFormat komorki xlwings; None dla General i @."""
    try:
        fmt = cell.api.NumberFormat
        if fmt and fmt.upper() not in ('GENERAL', '@'):
            return fmt
    except Exception:
        pass
    return None


def _czy_blok_ef_aktywny(ef_blok):
    """Sprawdza czy blok ma co najmniej jedna niepusta wartosc w E/F."""
    if not isinstance(ef_blok, dict):
        return False

    # G/H — wyjscie analogowe przyrzadu z wyswietlaczem (_polacz_wyswietlacz_z_wyjsciem).
    for key in ("E_dane", "F_dane", "G_dane", "H_dane"):
        for value in (ef_blok.get(key) or []):
            if _czy_wartosc_niepusta(value):
                return True
    return False


def _wybierz_aktywne_bloki_kopii(dane_zakladek, dane_ef_kopia):
    """
    Zwraca aktywne bloki dla jednej kopii.
    Aktywny blok = ma przynajmniej jedna wartosc E/F po filtracji kolorow.
    """
    aktywne_idx = [i for i, ef in enumerate(dane_ef_kopia) if _czy_blok_ef_aktywny(ef)]
    dane_zakladek_kopia = [dane_zakladek[i] for i in aktywne_idx if i < len(dane_zakladek)]
    dane_ef_kopia_aktywne = [dane_ef_kopia[i] for i in aktywne_idx]
    return aktywne_idx, dane_zakladek_kopia, dane_ef_kopia_aktywne


def _punkty_pz_przyrzadu(rekord):
    """Punkty zamowione w PZ dla przyrzadu (po nr fabrycznym albo ewidencyjnym); [] gdy brak."""
    global _PZ_PUNKTY_PRZYRZADOW_CACHE
    if _PZ_PUNKTY_PRZYRZADOW_CACHE is None:
        _PZ_PUNKTY_PRZYRZADOW_CACHE = pz_dane.wczytaj_punkty_przyrzadow(PZ_FOLDER_ARK)
    for numer in (rekord.get("E"), rekord.get("F")):
        numer = _cell_to_str(numer)
        for klucz in (numer, numer.split()[0] if numer.split() else ""):
            punkty = _PZ_PUNKTY_PRZYRZADOW_CACHE.get(pz_dane.normalizuj_serial(klucz))
            if punkty:
                return punkty
    return []


def _punkty_bez_zakladki(punkty, nazwy):
    """
    Punkty z PZ, ktorych nie pokrywa zadna z zakladek `nazwy`.

    Najpierw zgodnosc dokladna (zakladki maja nazwy z nominalow PZ), potem w tolerancji
    (zakladka nazwana od nastawy komory). Kazda zakladka pokrywa jeden punkt z RH i jeden
    punkt samej temperatury. Punkt samej temperatury pokrywa takze zakladka z wilgotnoscia
    ('30' zamowione, a komora szla 30/50) — i rozdzielany jest PO punktach z RH, inaczej
    zabieral im zakladke (zlecenie 239: '20' wzial '20, 15', a 20/15 dostawal pusta
    '20, 15 (2)').
    """
    zakladki = [(_t_z_nazwy_zakladki(n), _rh_z_nazwy_zakladki(n)) for n in nazwy]

    def _rozdziel(punkty_grupy, wolne, pasuje, klucz):
        brak = list(punkty_grupy)
        for tol_t, tol_rh in ((1e-6, 1e-6), (TOL_NAZWA_T, TOL_NAZWA_RH)):
            reszta = []
            for t, rh in brak:
                trafienia = [i for i in wolne if pasuje(t, rh, zakladki[i], tol_t, tol_rh)]
                if trafienia:
                    wolne.remove(min(trafienia, key=lambda i: klucz(t, i)))
                else:
                    reszta.append((t, rh))
            brak = reszta
        return brak

    def _pasuje_rh(t, rh, z, tol_t, tol_rh):
        return (z[0] is not None and abs(t - z[0]) <= tol_t
                and z[1] is not None and abs(rh - z[1]) <= tol_rh)

    def _pasuje_t(t, _rh, z, tol_t, _tol_rh):
        return z[0] is not None and abs(t - z[0]) <= tol_t

    wolne_rh = list(range(len(zakladki)))
    brak_rh = _rozdziel([p for p in punkty if p[1] is not None], wolne_rh, _pasuje_rh,
                        lambda t, i: abs(t - zakladki[i][0]))
    # Punkt samej temperatury: najpierw zakladka bez RH, potem wolna z RH, na koncu
    # zakladka z RH juz uzyta przez punkt wilgotnosci (temperatura i tak jest w niej mierzona).
    brak_t = _rozdziel([p for p in punkty if p[1] is None], list(range(len(zakladki))),
                       _pasuje_t,
                       lambda t, i: (zakladki[i][1] is not None, i not in wolne_rh,
                                     abs(t - zakladki[i][0])))
    brak = Counter(brak_rh) + Counter(brak_t)
    wynik = []
    for p in punkty:                  # kolejnosc i krotnosc jak w PZ
        if brak[p] > 0:
            wynik.append(p)
            brak[p] -= 1
    return wynik


def _pusta_zakladka(t, rh):
    """
    Zakladka punktu z PZ bez pomiarow tego przyrzadu — sama nazwa, reszta do domierzenia.
    Bez odczytow komory i daty z tego wsadu: po domierzeniu stary wzorzec i data
    falszowalyby wynik, gdyby operator nadpisal tylko odczyty przyrzadu.
    """
    nazwa = f"{_cell_to_sheet_name_part(t)}, {_cell_to_sheet_name_part(rh) if rh is not None else '-'}"
    ZAKLADKI_Z_PZ.add(nazwa)
    return {
        "nazwa": nazwa, "bez_pomiarow": True,
        "L_dane": [None] * BLOK_S3, "L_fmt": [], "M_dane": [None] * BLOK_S3, "M_fmt": [],
        "K4_val": None, "czas_start": None, "czas_koniec": None,
        # Jak przy pustej komorce protokolu; punkt z wilgotnoscia zostaje z szablonem.
        "o25_val": "N/A" if rh is None else None,
        "nast_t": t, "nast_rh": rh,
    }


def _indeks_wg_temperatury(temperatury, t):
    """Gdzie wstawic t, zeby zachowac kierunek zakladek (domyslnie malejaco); zaburzony -> koniec."""
    pary = list(zip(temperatury, temperatury[1:]))
    if any(a is None for a in temperatury):
        return len(temperatury)
    if all(a >= b for a, b in pary):
        return next((i for i, x in enumerate(temperatury) if x < t), len(temperatury))
    if all(a <= b for a, b in pary):
        return next((i for i, x in enumerate(temperatury) if x > t), len(temperatury))
    return len(temperatury)


def _nazwy_zakladek_przyrzadu(zakladki, punkty):
    """
    Nazwy zakladek KOPII wg punktow zamowionych dla jej przyrzadu (PZ jego zlecenia).

    W jednym wsadzie komory bywaja przyrzady kilku zlecen, a kazde zamawia swoje punkty:
    nastawa 22,9 / 81,5 to dla zlecenia 244 punkt 23/80, a dla 242 — 23/85. Bloki bez
    pasujacego punktu zostaja z nazwa z protokolu. Zwraca nowa liste (zmienione bloki
    jako kopie — wspolne slowniki protokolu zostaja nietkniete).
    """
    if not punkty or not zakladki:
        return zakladki
    wynik = []
    for zd, nazwa in zip(zakladki, _dopasuj_nazwy_do_punktow(zakladki, punkty)):
        if nazwa and nazwa != zd.get("nazwa"):
            zd = dict(zd, nazwa=nazwa)
            ZAKLADKI_Z_PZ.add(nazwa)
        wynik.append(zd)
    return wynik


def _dolacz_punkty_z_pz(zakladki, ef, punkty):
    """
    Dokleja puste zakladki dla punktow z PZ, ktorych przyrzad nie ma w protokole
    (brak odczytow albo szare), w kolejnosci zakladek.
    Zwraca (zakladki, ef, nazwy_dodanych).
    """
    zakladki, ef, dodane = list(zakladki), list(ef), []
    for t, rh in _punkty_bez_zakladki(punkty, [zd["nazwa"] for zd in zakladki]):
        zd = _pusta_zakladka(t, rh)
        i = _indeks_wg_temperatury([_t_z_nazwy_zakladki(z["nazwa"]) for z in zakladki], t)
        zakladki.insert(i, zd)
        ef.insert(i, {"E_dane": [None] * BLOK_S3, "F_dane": [None] * BLOK_S3})
        dodane.append(zd["nazwa"])
    return zakladki, ef, dodane


def _odfiltruj_przyrzady_bez_danych(dane_s2, dane_ef, f24_per_kopia):
    """
    Usuwa z obiegu przyrzady, ktore nie maja ANI JEDNEGO aktywnego bloku pomiarow.

    Lista kopii do zrobienia pochodzi ze Strony 2 (tabela przyrzadow), a nie z
    kolorow na Stronie 3. Gdy uzytkownik wyszarzy wszystkie pomiary przyrzadu,
    zeby go pominac, przyrzad nadal siedzi na Stronie 2 — bez tego filtra
    powstawala pusta kopia (sam arkusz Wyniki) i do tego bezuzyteczne
    swiadectwo Word z zerowa tabela kalibracji.

    Numer przyrzadu z protokolu jest zapamietywany w rekordzie, zeby nazwa
    pozostalej kopii dalej zgadzala sie z pozycja na Stronie 2 (np. '... - 4 -').

    Zwraca (dane_s2, dane_ef, f24_per_kopia, pominiete) po filtracji.
    """
    zachowane_s2, zachowane_ef, zachowane_f24, pominiete = [], [], [], []
    for j, rekord in enumerate(dane_s2):
        rekord["_nr_przyrzadu"] = j + 1          # pozycja w tabeli Strona 2
        ef_kopia = dane_ef[j] if j < len(dane_ef) else []
        ma_dane = any(_czy_blok_ef_aktywny(ef) for ef in ef_kopia)
        if ma_dane:
            zachowane_s2.append(rekord)
            zachowane_ef.append(ef_kopia)
            zachowane_f24.append(f24_per_kopia[j] if j < len(f24_per_kopia) else None)
        else:
            pominiete.append((j + 1, rekord))
    return zachowane_s2, zachowane_ef, zachowane_f24, pominiete


# Przyrzad wzorcowany jednoczesnie z wyswietlacza i z wyjscia analogowego (zlecenie 239,
# VAISALA PTU303 D4850103): na Stronie 2 dwa wiersze z tym samym nr fabrycznym —
# jeden z rozdzielczoscia odczytu (wyswietlacz, °C/%), drugi ze skalowaniem (wyjscie
# V/mA). To JEDEN przyrzad i jeden arkusz: E/F zakladek z wyswietlacza, G/H z wyjscia,
# K10 = 'TH/Przetwornik', 'Wyniki' z szablonu SZABLON_TH_PRZETWORNIKA.
K10_TH_PRZETWORNIK = "TH/Przetwornik"


def _polacz_wyswietlacz_z_wyjsciem(dane_s2, dane_ef, f24_per_kopia):
    """
    Laczy pary (wyswietlacz, wyjscie analogowe) o tym samym nr fabrycznym w jeden
    rekord — na miejscu wiersza wyswietlacza; wiersz wyjscia znika z obiegu.
    Dane wyjscia (jego E/F ze Strony 3) przechodza do blokow jako G_dane/H_dane.
    Zwraca (dane_s2, dane_ef, f24_per_kopia, pary[(rekord_wyswietlacza, rekord_wyjscia)]).
    """
    po_serialu = {}
    for j, rekord in enumerate(dane_s2):
        rekord.setdefault("_nr_przyrzadu", j + 1)
        klucz = pz_dane.normalizuj_serial(_cell_to_str(rekord.get("E")))
        if klucz:
            po_serialu.setdefault(klucz, []).append(j)

    usuniete, pary = set(), []
    dane_ef = list(dane_ef)
    for idx in po_serialu.values():
        wysw = [j for j in idx if not dane_s2[j].get("PRZETWORNIK")]
        wyj = [j for j in idx if dane_s2[j].get("PRZETWORNIK")]
        if len(wysw) != 1 or len(wyj) != 1:
            continue
        jd, ja = wysw[0], wyj[0]
        rd, ra = dane_s2[jd], dane_s2[ja]
        rd["PRZETWORNIK"] = dict(ra["PRZETWORNIK"], K10=K10_TH_PRZETWORNIK,
                                 _szablon=SZABLON_TH_PRZETWORNIKA)
        rd["POLACZONY"] = True
        ef_d = dane_ef[jd] if jd < len(dane_ef) else []
        ef_a = dane_ef[ja] if ja < len(dane_ef) else []
        bloki = []
        for i in range(max(len(ef_d), len(ef_a))):
            d = dict(ef_d[i]) if i < len(ef_d) and isinstance(ef_d[i], dict) else {
                "E_dane": [None] * BLOK_S3, "F_dane": [None] * BLOK_S3}
            a = ef_a[i] if i < len(ef_a) and isinstance(ef_a[i], dict) else {}
            d["G_dane"], d["G_fmt"] = list(a.get("E_dane") or []), list(a.get("E_fmt") or [])
            d["H_dane"], d["H_fmt"] = list(a.get("F_dane") or []), list(a.get("F_fmt") or [])
            bloki.append(d)
        if jd < len(dane_ef):
            dane_ef[jd] = bloki
        usuniete.add(ja)
        pary.append((rd, ra))

    zostaja = [j for j in range(len(dane_s2)) if j not in usuniete]
    return ([dane_s2[j] for j in zostaja],
            [dane_ef[j] for j in zostaja if j < len(dane_ef)],
            [f24_per_kopia[j] for j in zostaja if j < len(f24_per_kopia)],
            pary)


def _zbuduj_dane_zakladek_per_kopia(dane_zakladek, dane_ef, dane_s2=None):
    """Buduje liste zakladek roboczych osobno dla kazdej kopii."""
    wynik = []
    for j, dane_ef_kopia_surowe in enumerate(dane_ef):
        if USUWAJ_PUSTE_BLOKI_KOPII_S3:
            _, dane_zakladek_kopia, ef_kopia = _wybierz_aktywne_bloki_kopii(
                dane_zakladek,
                dane_ef_kopia_surowe,
            )
            punkty = _punkty_pz_przyrzadu(dane_s2[j]) if dane_s2 and j < len(dane_s2) else []
            dane_zakladek_kopia = _nazwy_zakladek_przyrzadu(dane_zakladek_kopia, punkty)
            if ZAKLADKI_WSZYSTKICH_PUNKTOW_PZ and punkty:
                dane_zakladek_kopia, _, _ = _dolacz_punkty_z_pz(
                    dane_zakladek_kopia, ef_kopia, punkty)
        else:
            dane_zakladek_kopia = _nazwy_zakladek_przyrzadu(
                list(dane_zakladek),
                _punkty_pz_przyrzadu(dane_s2[j]) if dane_s2 and j < len(dane_s2) else [])
        wynik.append(dane_zakladek_kopia)
    return wynik


def _formatuj_zakresy_wierszy_s3(indeksy, start_row, blok):
    """Formatuje indeksy blokow do postaci zakresow wierszy, np. 20-24."""
    zakresy = []
    for i in indeksy:
        r0 = start_row + i * blok
        zakresy.append(f"{r0}-{r0 + blok - 1}")
    return ", ".join(zakresy)



def _nazwa_pliku_z_linku(target):
    """
    Wyciaga nazwe pliku (basename) z dowolnej postaci sciezki/linku zewnetrznego
    Excela ('\\\\serwer\\...', 'C:\\...', 'file:///C:/...', wzgledna nazwa).
    Excel zapisuje spacje w Target jako %20 (a przecinki bez kodowania) —
    bez unquote() basename z plikow ze spacjami w nazwie ('Obliczenia tdp, RH, C.xls')
    nigdy nie trafi w klucz slownika linkow, mimo ze plik jest ten sam.
    """
    if not isinstance(target, str):
        return None
    baza = os.path.basename(target.replace("\\", "/"))
    try:
        baza = urllib.parse.unquote(baza)
    except Exception:
        pass
    return baza


def _przywroc_linki_w_xml(sciezka_pliku, linki_serwerowe, cicho=False):
    """
    Zmienia sciezki linkow zewnetrznych bezposrednio w XML pliku xlsx
    (bez otwierania przez Excel), dzieki czemu zakeszowane wartosci formul
    pozostaja nienaruszone i sa widoczne po otwarciu pliku bez aktualizacji linkow.

    Uzywane dwukierunkowo:
      - na koncu: sciezki serwerowe (UNC plum4) — przywrocenie do publikacji,
      - PRZED otwarciem kopii: sciezki lokalne — zeby Excel NIE szukal serwera
        (niedostepny serwer => zawieszenie SMB => RPC crash przy Open).

    Dlaczego nie uzywamy ChangeLink przez xlwings:
    ChangeLink() wymusza przeliczenie formul. Jesli nowa sciezka UNC jest
    niedostepna z maszyny ze skryptem, Excel zapisuje bledy jako cache —
    i inne osoby widza puste komorki po kliknieciu 'Nie' w dialogu linkow.
    cicho=True wycisza logowanie (przy masowym przepisywaniu przed otwarciem).
    """
    if not linki_serwerowe:
        return

    # Arkusz otwarty w Excelu (np. uzytkownik otworzyl go, gdy krok jeszcze konczyl):
    # os.replace nie przejdzie, linki zostaja lokalne, a obok zostaje '._xltmp_'.
    # Najpierw zapisujemy i zamykamy ten skoroszyt — jego zmiany wchodza do odczytu ponizej.
    if cc_excel.plik_blokady(sciezka_pliku):
        print(f"    [Excel] '{os.path.basename(sciezka_pliku)}' jest otwarty — zapisuje go i "
              f"zamykam, zeby przywrocic linki.")
        cc_excel.zapisz_i_zamknij_otwarty(sciezka_pliku)

    linki_po_nazwie = {k.lower(): v for k, v in linki_serwerowe.items()}
    sciezka_tmp = sciezka_pliku + "._xltmp_"
    zmienione_pliki = 0
    zmiany_log = []  # (stara_sciezka, nowa_sciezka)

    try:
        with zipfile.ZipFile(sciezka_pliku, 'r') as zin, \
             zipfile.ZipFile(sciezka_tmp, 'w', compression=zipfile.ZIP_DEFLATED) as zout:

            for item in zin.infolist():
                data = zin.read(item.filename)

                if (item.filename.startswith('xl/externalLinks/_rels/')
                        and item.filename.endswith('.rels')):
                    tekst = data.decode('utf-8')
                    oryg = tekst

                    def _podmien(m):
                        target = m.group(1)
                        t_basename = _nazwa_pliku_z_linku(target)
                        nowa = linki_po_nazwie.get(t_basename.lower()) if t_basename else None
                        if nowa:
                            zmiany_log.append((target, nowa))
                            return f'Target="{nowa}"'
                        return m.group(0)

                    tekst = re.sub(r'Target="([^"]+)"', _podmien, tekst)
                    if tekst != oryg:
                        zmienione_pliki += 1
                    data = tekst.encode('utf-8')

                zout.writestr(item, data)

        os.replace(sciezka_tmp, sciezka_pliku)
        if not cicho:
            if zmienione_pliki:
                _ok(f"Przywrocono linki zewnetrzne ({zmienione_pliki} rel) w: "
                    f"{os.path.basename(sciezka_pliku)}", indent="    ")
                for stara, nowa in zmiany_log:
                    print(f"        stara: {stara}")
                    print(f"        nowa:  {nowa}")
            else:
                print(f"    [XML] Brak linkow do zastapienia w: {os.path.basename(sciezka_pliku)}")
    except Exception as exc:
        for _ in range(10):               # antywirus potrafi chwile trzymac swiezy plik
            if not os.path.exists(sciezka_tmp):
                break
            try:
                os.remove(sciezka_tmp)
            except OSError:
                time.sleep(0.5)
        _warn(f"Nie mozna zmienic linkow XML w '{os.path.basename(sciezka_pliku)}' "
              f"(plik otwarty?) — linki zostaja jak byly.\n"
              f"      {type(exc).__name__}: {exc}"
              + (f"\n      Zostal plik tymczasowy do usuniecia: {os.path.basename(sciezka_tmp)}"
                 if os.path.exists(sciezka_tmp) else ""), indent="    ")


def _odczytaj_kalibracje_dla_istniejacych_kopii(folder, nazwy_kopii, ark_wyniki):
    """Czyta kalibracje z juz istniejacych kopii Excel (bez etapu tworzenia kopii)."""
    n = len(nazwy_kopii)
    dane_kalibracji = []
    klasa_wilg_per_kopia = []

    app = xw.App(visible=False, add_book=False)
    app.api.AutomationSecurity = 1
    app.api.DisplayAlerts = False
    app.api.AskToUpdateLinks = False
    app.api.Visible = False
    # Blokuj Workbook_Open/Worksheet_Calculate makr JUZ PRZED otwarciem plikow
    # linkowanych (Wzory.xls / Obliczenia tdp, RH, C.xls) — ich makra siegaja
    # \\plum4 i moga uruchamiac Worda, co zawiesza skrypt. UDF-y dzialaja i tak
    # (EnableEvents nie dotyczy funkcji, tylko zdarzen). Poszczegolne operacje
    # przywracaja EnableEvents wg potrzeby.
    app.api.EnableEvents = False
    try:
        app.api.AutoRecover.Enabled = False  # nie twórz plików autoodzyskiwania (.xar)
    except Exception:
        pass
    try:
        linked_wbs = []
        sciezki_linkowane = {}
        for plik_link in PLIKI_LINKOWANE:
            sciezka_link = os.path.join(folder, plik_link)
            if os.path.exists(sciezka_link):
                try:
                    lwb = _open_book_hidden(app, sciezka_link, update_links=False)
                    linked_wbs.append(lwb)
                    sciezki_linkowane[plik_link.lower()] = lwb.fullname
                    _ok(f"Otwarto plik linkowany: {plik_link}")
                except Exception as exc:
                    _warn(f"Nie mozna otworzyc pliku linkowanego: {plik_link}\n"
                          f"      Sciezka lokalna: {sciezka_link}\n"
                          f"      Blad: {type(exc).__name__}: {exc}")
            else:
                _warn(f"Brak pliku linkowanego w folderze roboczym: {plik_link}\n"
                      f"      Sciezka serwerowa: {_info_serwer(plik_link)}\n"
                      f"      Oczekiwano w: {sciezka_link}")

        for j, nazwa in enumerate(nazwy_kopii, start=1):
            sciezka = os.path.join(folder, nazwa)
            print(f"    [Kalibracja {j:>{len(str(n))}}/{n}] {nazwa}")
            kal, klasa = _odczytaj_kalibracje_xlwings(
                app, sciezka, ark_wyniki, enable_diag=(j == 1), sciezki_linkowane=sciezki_linkowane)
            dane_kalibracji.append(kal or [])
            klasa_wilg_per_kopia.append(klasa)

        for lwb in linked_wbs:
            try:
                lwb.close()
            except Exception:
                pass
    finally:
        cc_excel.zamknij_excel_xlwings(app)

    return dane_kalibracji, klasa_wilg_per_kopia


def _czy_protokol_cc04(sciezka):
    """Wykrywa nowy typ protokolu na podstawie nazwy pliku (CC-04)."""
    nazwa = os.path.basename(str(sciezka or ""))
    return "CC-04" in nazwa.upper()


def _wykryj_tag_cc04(wartosc):
    """Wykrywa tag typu CC-04: LG/LD/PD/PG."""
    if wartosc is None:
        return None

    tekst = str(wartosc).strip().upper()
    if not tekst:
        return None

    compact = "".join(ch for ch in tekst if ch.isalnum())
    dozwolone = ("LG", "LD", "PD", "PG")

    if compact in dozwolone:
        return compact

    if "CC04" in compact:
        tail = compact.split("CC04", 1)[1]
        for tag in dozwolone:
            if tail.startswith(tag):
                return tag

    for tag in dozwolone:
        if compact.endswith(tag) and len(compact) <= 8:
            return tag

    return None


def _parametry_typu_cc04(rekord):
    """Zwraca mapowanie komorek K11/K12/K13/K17 dla kopii CC-04."""
    if not isinstance(rekord, dict):
        return None

    tag = rekord.get("CC04_TAG")
    if not tag:
        tag = _wykryj_tag_cc04(rekord.get("CC04_RAW"))
    if not tag:
        return None

    return MAPOWANIE_TYPU_CC04.get(str(tag).upper())


def _round_half_away_from_zero(value):
    """Zaokragla do calkowitych jak w Excel ROUND(..., 0)."""
    if value >= 0:
        return int(math.floor(value + 0.5))
    return int(math.ceil(value - 0.5))


def _cell_to_sheet_name_part(value):
    """
    Konwertuje wartosc do fragmentu nazwy zakladki i zaokragla liczby do calosci.
    Przyklad: 24.9 -> "25", 48.5 -> "49", -19.9 -> "-20".
    """
    if value is None:
        return ""

    if isinstance(value, bool):
        return str(value)

    if isinstance(value, (int, float)):
        return str(_round_half_away_from_zero(float(value)))

    text = str(value).strip()
    if not text:
        return ""

    # Dla tekstow numerycznych (np. "24,9" lub "24.9")
    probe = text.replace(",", ".")
    try:
        num = float(probe)
    except ValueError:
        return text
    return str(_round_half_away_from_zero(num))


_EXCEL_NIEDOZWOLONE_ZNAKI = set(r'[]:*?/\\')


def _unikalne_nazwy_zakladek(dane_zakladek):
    """
    Buduje unikalne nazwy arkuszy zgodne z ograniczeniami Excela:
    - max 31 znakow
    - bez: []:*?/\\
    - bez duplikatow (case-insensitive)
    """
    wynik = []
    zajete = set()

    for i, zd in enumerate(dane_zakladek, start=1):
        raw = _cell_to_str((zd or {}).get("nazwa"))
        base = "".join("_" if ch in _EXCEL_NIEDOZWOLONE_ZNAKI else ch for ch in raw)
        base = base.strip().strip("'")
        if not base:
            base = f"Zakladka {i}"
        base = base[:31]

        candidate = base
        licznik = 2
        while candidate.lower() in zajete:
            suffix = f" ({licznik})"
            max_len = max(1, 31 - len(suffix))
            candidate = base[:max_len].rstrip() + suffix
            licznik += 1

        zajete.add(candidate.lower())
        wynik.append(candidate)

    return wynik


MIESIACE_GEN = {
    1: "stycznia",  2: "lutego",       3: "marca",     4: "kwietnia",
    5: "maja",      6: "czerwca",      7: "lipca",     8: "sierpnia",
    9: "września", 10: "października", 11: "listopada", 12: "grudnia",
}


# =============================================================================
# WCZYTYWANIE DANYCH Z PROTOKOŁU
# =============================================================================

def wczytaj_dane_z_protokolu_s2(sciezka, arkusz, start_row):
    """
    Czyta listę kopii do wygenerowania z Strona 2.

    Kolumna A (1)  – warunek zatrzymania (pusta = koniec)
    Kolumna E (5)  – wartość zastępująca 'RH (CC)' w nazwie kopii
    Kolumna O (15) – wartość zastępująca 'xxx' w nazwie kopii

    Zwraca: [{"O": "133", "E": "1010223"}, ...]
    """
    wb = openpyxl.load_workbook(sciezka, read_only=True, data_only=True)
    if arkusz not in wb.sheetnames:
        wb.close()
        raise ValueError(f"Brak arkusza '{arkusz}' w pliku '{sciezka}'")

    ws = wb[arkusz]
    dane = []
    row = start_row

    while True:
        val_a = ws.cell(row=row, column=1).value
        if val_a is None or str(val_a).strip() == "":
            break

        val_O = ws.cell(row=row, column=15).value   # kolumna O
        val_E = ws.cell(row=row, column=5).value    # kolumna E

        if val_O is None or val_E is None:
            print(f"  [OSTRZEŻENIE] Wiersz {row} w '{arkusz}': brak wartości O lub E — pomijam wiersz.")
            row += 1
            continue

        dane.append({"O": _cell_to_str(val_O), "E": _cell_to_str(val_E)})
        row += 1

    wb.close()
    return dane


def wczytaj_zakladki_z_protokolu_s3(sciezka, arkusz, start_row, blok):
    """
    Czyta definicje zakładek z Strona 3 w blokach po 5 wierszy.

    Dla każdego bloku (startowy wiersz r0):
      - Kolumna A (1) w r0 – warunek zatrzymania (pusta = koniec)
      - Kolumna B (2) w r0 – pierwsza część nazwy zakładki
      - Kolumna C (3) w r0 – druga część nazwy zakładki  → nazwa = "{B}, {C}"
      - Kolumna L (12), wiersze r0..r0+4 – dane dla C15:C19
      - Kolumna M (13), wiersze r0..r0+4 – dane dla D15:D19

    Zwraca: [{"nazwa": "20.3, -", "L_dane": [5 val], "M_dane": [5 val]}, ...]
    """
    wb = openpyxl.load_workbook(sciezka, read_only=True, data_only=True)
    if arkusz not in wb.sheetnames:
        wb.close()
        raise ValueError(f"Brak arkusza '{arkusz}' w pliku '{sciezka}'")

    ws = wb[arkusz]
    wynik = []
    blok_idx = 0

    while True:
        r0 = start_row + blok_idx * blok
        val_a = ws.cell(row=r0, column=1).value
        if val_a is None or str(val_a).strip() == "":
            break

        val_b = _cell_to_sheet_name_part(ws.cell(row=r0, column=2).value)
        val_c = _cell_to_sheet_name_part(ws.cell(row=r0, column=3).value)
        nazwa = f"{val_b}, {val_c}"

        L_dane = [ws.cell(row=r0 + k, column=12).value for k in range(blok)]
        M_dane = [ws.cell(row=r0 + k, column=13).value for k in range(blok)]

        wynik.append({"nazwa": nazwa, "L_dane": L_dane, "M_dane": M_dane})
        blok_idx += 1

    wb.close()
    return wynik


def wczytaj_dane_ef_z_protokolu_s3(sciezka, arkusz, n_kopii, n_zakladek,
                                    start_row, blok,
                                    start_col_e, start_col_f, krok):
    """
    Czyta dane E/F z Strona 3 dla każdej kopii i każdej zakładki.

    Kopia j (0-bazowany):
      kolumna E → start_col_e + j * krok   (Q dla j=0, S dla j=1, U dla j=2, …)
      kolumna F → start_col_f + j * krok   (R dla j=0, T dla j=1, V dla j=2, …)
    Zakładka i (0-bazowany):
      wiersze → start_row + i * blok  ..  start_row + i * blok + (blok-1)

    Zwraca: dane_ef[j][i] = {"E_dane": [5 val], "F_dane": [5 val]}
    """
    wb = openpyxl.load_workbook(sciezka, read_only=True, data_only=True)
    if arkusz not in wb.sheetnames:
        wb.close()
        raise ValueError(f"Brak arkusza '{arkusz}' w pliku '{sciezka}'")

    ws = wb[arkusz]
    dane_ef = []

    for j in range(n_kopii):
        col_e = start_col_e + j * krok
        col_f = start_col_f + j * krok
        zakl = []
        for i in range(n_zakladek):
            r0 = start_row + i * blok
            zakl.append({
                "E_dane": [ws.cell(row=r0 + k, column=col_e).value for k in range(blok)],
                "F_dane": [ws.cell(row=r0 + k, column=col_f).value for k in range(blok)],
            })
        dane_ef.append(zakl)

    wb.close()
    return dane_ef


def uzupelnij_przetworniki(dane_s2, multimetr_s1):
    """Parametry zakladek roboczych przetwornikow (tabela panelu / protokol) -> rekord['PRZETWORNIK']."""
    _tabela = pz_dane.przetworniki_z_tabeli(TABELA_PRZETWORNIKOW)
    for _rek in dane_s2:
        _komora = (MAPOWANIE_TYPU_CC04.get(str(_rek.get("CC04_TAG") or "").upper(), {})
                   if _rek.get("IS_CC04_PROTO") or _rek.get("CC04_TAG") else PARAMETRY_CC)
        _rek["PRZETWORNIK"] = parametry_przetwornika(
            _rek, _tabela, multimetr_s1,
            {"ogolny": SZABLON_PRZETWORNIKA, "rh": SZABLON_PRZETWORNIKA_RH},
            multimetr_komory=_komora.get("K12") if _rek.get("CC04_TAG") else None)
        _p = _rek["PRZETWORNIK"]
        if _p:
            print(f"  [Przetwornik] {_rek.get('E')}: {_p['L10']}, multimetr {_p['K14']}, "
                  f"kanaly t={_p['K15']} RH={_p['K16']}, wyjscie "
                  f"{_p.get('M22', '?')} ÷ {_p.get('O22', '?')} "
                  f"(zrodlo: {_p['_zrodlo']}) — dane do G/H, szablon: "
                  f"{_p['_szablon'] or '(standardowy)'}.")
            for _o in _p["_ostrzezenia"]:
                _warn(f"Przetwornik {_rek.get('E')}: {_o}")


def wczytaj_wszystko_xlwings(sciezka, ark_s2, ark_s3,
                              start_s2, start_s3, blok,
                              start_col_e, start_col_f, krok):
    """
    Otwiera plik protokołu RAZ przez xlwings (COM Excel) i odczytuje:
      - listę kopii z Strona 2
            - definicje zakładek + dane C/D z Strona 3
                (CC: L/M, CC-04: C z K/L/M/N wg typu i D z O)
      - dane E/F dla każdej kopii z Strona 3
    Używaj tej funkcji zamiast trzech osobnych wywołań opartych na openpyxl,
    gdy protokół zawiera formuły z niezakeszowanymi wartościami.
    Zwraca: (dane_s2, dane_zakladek, dane_ef)
    """
    app = xw.App(visible=False, add_book=False)
    app.api.AutomationSecurity = 1   # msoAutomationSecurityLow — wlacza makra bez pytania
    app.api.DisplayAlerts = False
    app.api.AskToUpdateLinks = False
    app.api.Visible = False
    # Blokuj Workbook_Open/Worksheet_Calculate makr JUZ PRZED otwarciem plikow
    # linkowanych (Wzory.xls / Obliczenia tdp, RH, C.xls) — ich makra siegaja
    # \\plum4 i moga uruchamiac Worda, co zawiesza skrypt. UDF-y dzialaja i tak
    # (EnableEvents nie dotyczy funkcji, tylko zdarzen). Poszczegolne operacje
    # przywracaja EnableEvents wg potrzeby.
    app.api.EnableEvents = False
    try:
        app.api.AutoRecover.Enabled = False  # nie twórz plików autoodzyskiwania (.xar)
    except Exception:
        pass
    try:
        wb = _open_book_hidden(app, sciezka, update_links=False)

        protokol_cc04 = _czy_protokol_cc04(sciezka)
        przesuniecie_cc04 = PRZESUNIECIE_STARTU_KOL_CC04 if protokol_cc04 else 0
        start_col_e_eff = start_col_e + przesuniecie_cc04
        start_col_f_eff = start_col_f + przesuniecie_cc04

        # --- Strona 2: lista kopii ---
        ws2 = wb.sheets[ark_s2]
        dane_s2 = []
        row = start_s2
        while True:
            val_a = ws2.cells(row, 1).value
            if val_a is None or str(val_a).strip() == "":
                break
            val_O = ws2.cells(row, 15).value   # kolumna O
            val_E = ws2.cells(row, 5).value    # kolumna E
            if val_O is None or val_E is None:
                print(f"  [OSTRZEŻENIE] Wiersz {row} w '{ark_s2}': brak O lub E — pomijam.")
                row += 1
                continue
            val_B = ws2.cells(row, 2).value   # kolumna B -> E5 kopii
            val_D = ws2.cells(row, 4).value   # kolumna D -> E6 kopii
            val_F = ws2.cells(row, 6).value   # kolumna F -> [nr_ewid] w Word
            val_K = ws2.cells(row, 11).value  # kolumna K -> H57 kopii (rozdz. temperatury)
            # Kolumna L to rozdzielczosc odczytu RH. Nie byla czytana, wiec H55 w
            # kopii zostawalo szablonowe (0,1) niezaleznie od tego, co stalo w
            # protokole — a od H55 zalezy niepewnosc wilgotnosci.
            val_L = ws2.cells(row, 12).value  # kolumna L -> H55 kopii (rozdz. RH)
            # M/N — skalowanie przetwornika, P — Uwagi (kanaly). Dla przetwornika
            # z nich bierzemy zakres i kanaly, gdy nie ma go w tabeli panelu.
            val_M = ws2.cells(row, 13).value
            val_N = ws2.cells(row, 14).value
            val_P = ws2.cells(row, 16).value
            dane_s2.append({
                "O": _cell_to_str(val_O),
                "E": _cell_to_str(val_E),
                "B": val_B,
                "D": val_D,
                "F": val_F,
                "K": val_K,
                "L": val_L,
                "M": val_M,
                "N": val_N,
                "P": val_P,
                "IS_CC04_PROTO": protokol_cc04,
                "CC04_RAW": "",
                "CC04_TAG": None,
            })
            row += 1

        # --- Strona 3: zakładki + dane L/M ---
        ws3 = wb.sheets[ark_s3]
        dane_zakladek = []
        blok_idx = 0
        while True:
            r0 = start_s3 + blok_idx * blok
            val_a = ws3.cells(r0, 1).value
            if val_a is None or str(val_a).strip() == "":
                break
            _raw_b = ws3.cells(r0, 2).value
            _raw_c = ws3.cells(r0, 3).value
            val_b = _cell_to_sheet_name_part(_raw_b)
            val_c = _cell_to_sheet_name_part(_raw_c)
            nazwa = f"{val_b}, {val_c}"
            # Surowe nastawy zostawiamy do dopasowania nazwy zakladki do punktu z PZ.
            _nast_t  = pz_dane._do_float(_raw_b)
            _nast_rh = pz_dane._do_float(_raw_c)
            # Dane L/M pobieramy tylko z komorek o dozwolonym kolorze.
            L_dane = []; L_fmt = []
            M_dane = []; M_fmt = []
            for k in range(blok):
                cl = ws3.cells(r0 + k, 12)
                L_dane.append(_wartosc_s3_po_kolorze_xlwings(cl))
                L_fmt.append(_get_number_format(cl))
                cm = ws3.cells(r0 + k, 13)
                M_dane.append(_wartosc_s3_po_kolorze_xlwings(cm))
                M_fmt.append(_get_number_format(cm))
            k4_val    = ws3.cells(r0 + 1, 5).value  # E(r0+1): data pomiaru -> K4 kopii
            czas_st   = ws3.cells(r0 + 2, 5).value  # E(r0+2): czas startu bloku
            czas_kon  = ws3.cells(r0 + 3, 5).value  # E(r0+3): czas konca bloku
            # O25: woda/szron — kol. P (16) dla CC, kol. R (18) dla CC-04
            _col_o25 = 18 if protokol_cc04 else 16
            _o25_raw = ws3.cells(r0, _col_o25).value
            _o25_str = str(_o25_raw).strip() if _o25_raw is not None else ""
            o25_val  = "N/A" if (_o25_str == "" or _o25_str == "-") else _o25_str
            dane_zakladek.append({
                "nazwa": nazwa,
                "block_idx": blok_idx,
                "L_dane": L_dane, "L_fmt": L_fmt,
                "M_dane": M_dane, "M_fmt": M_fmt,
                "K4_val": k4_val,
                "czas_start": czas_st,
                "czas_koniec": czas_kon,
                "o25_val": o25_val,
                "nast_t": _nast_t,      # surowa nastawa komory — do dopasowania punktu z PZ
                "nast_rh": _nast_rh,
            })
            blok_idx += 1

        # Nazwy zakladek wg punktow ZAMOWIONYCH w PZ (nastawa komory bywa inna niz nominal).
        # Tylko PZ zlecen przyrzadow z protokolu (Strona 2 kol. O).
        _nazwy_zakladek_z_pz(dane_zakladek, pz_dane.numery_zlecen(
            " ".join(str(r.get("O") or "") for r in dane_s2)))

        # --- Strona 3: dane E/F per kopia ---
        n_kopii = len(dane_s2)
        n_zakladek = len(dane_zakladek)
        dane_ef = []

        if n_kopii > 0 and n_zakladek > 0:
            for j in range(n_kopii):
                col_e = start_col_e_eff + j * krok
                col_f = start_col_f_eff + j * krok
                col_c_cc04 = None
                col_d_cc04 = KOLUMNA_D_CC04_S3

                if protokol_cc04 and j < len(dane_s2):
                    raw_typ = _wartosc_z_scalonej_komorki_xlwings(ws3.cells(WIERSZ_TYPU_CC04_S3, col_e))
                    dane_s2[j]["CC04_RAW"] = _cell_to_str(raw_typ)
                    dane_s2[j]["CC04_TAG"] = _wykryj_tag_cc04(raw_typ)
                    tag = dane_s2[j]["CC04_TAG"]
                    if tag:
                        col_c_cc04 = MAPOWANIE_KOLUMNY_C_CC04.get(str(tag).upper())

                # Jednostki odczytu przyrzadu (wiersz 19): 'mA' / 'V' = przetwornik.
                if j < len(dane_s2):
                    dane_s2[j]["JEDN_T"] = _cell_to_str(ws3.cells(WIERSZ_JEDNOSTEK_S3, col_e).value)
                    dane_s2[j]["JEDN_RH"] = _cell_to_str(ws3.cells(WIERSZ_JEDNOSTEK_S3, col_f).value)

                zakl = []
                for i in range(n_zakladek):
                    r0 = start_s3 + i * blok
                    e_dane = []; e_fmt = []
                    f_dane = []; f_fmt = []
                    for k in range(blok):
                        ce = ws3.cells(r0 + k, col_e)
                        e_dane.append(_wartosc_s3_po_kolorze_xlwings(ce))
                        e_fmt.append(_get_number_format(ce))
                        cf = ws3.cells(r0 + k, col_f)
                        f_dane.append(_wartosc_s3_po_kolorze_xlwings(cf))
                        f_fmt.append(_get_number_format(cf))

                    if protokol_cc04:
                        # Dla CC-04 C i D sa rowniez zalezne od kopii (po typie z wiersza 14).
                        # C/D bierzemy surowo z kolumn (bez filtrowania kolorem):
                        #   C <- K/L/M/N wg typu, D <- O.
                        c_dane = []; c_fmt = []
                        d_dane = []; d_fmt = []
                        col_src = col_c_cc04 if col_c_cc04 else 12
                        for k in range(blok):
                            cc = ws3.cells(r0 + k, col_src)
                            c_dane.append(cc.value)
                            c_fmt.append(_get_number_format(cc))
                            cd = ws3.cells(r0 + k, col_d_cc04)
                            d_dane.append(cd.value)
                            d_fmt.append(_get_number_format(cd))
                        zakl.append({
                            "C_dane": c_dane, "C_fmt": c_fmt,
                            "D_dane": d_dane, "D_fmt": d_fmt,
                            "E_dane": e_dane, "E_fmt": e_fmt,
                            "F_dane": f_dane, "F_fmt": f_fmt,
                        })
                    else:
                        zakl.append({
                            "E_dane": e_dane, "E_fmt": e_fmt,
                            "F_dane": f_dane, "F_fmt": f_fmt,
                        })
                dane_ef.append(zakl)

        # --- Przetworniki: parametry zakladek roboczych (tabela panelu / protokol) ---
        _multimetr_s1 = None
        try:
            if "Strona 1" in [s.name for s in wb.sheets]:
                _multimetr_s1 = wb.sheets["Strona 1"].range(KOMORKA_MULTIMETRU_S1).value
        except Exception:
            _multimetr_s1 = None
        uzupelnij_przetworniki(dane_s2, _multimetr_s1)

        # --- Strona 3: F24 dla arkusza Wyniki, per kopia (wiersz 17) ---
        # Wymaganie: czytaj wartosc ze scalonej komorki Q:R17 (lub S:T17 dla CC-04),
        # z kolejnymi kopiami co 2 kolumny w prawo.
        f24_per_kopia = []
        for j in range(n_kopii):
            col = start_col_e_eff + j * krok
            f24_per_kopia.append(_wartosc_z_scalonej_komorki_xlwings(ws3.cells(17, col)))

        wb.close()
        return dane_s2, dane_zakladek, dane_ef, f24_per_kopia
    finally:
        cc_excel.zamknij_excel_xlwings(app)


# =============================================================================
# GENEROWANIE NAZWY KOPII
# =============================================================================

# =============================================================================
# PRZETWORNIKI — parametry zakladek roboczych kopii
# =============================================================================
# Przetwornik (wyjscie pradowe/napieciowe mierzone multimetrem) liczy sie w tym
# samym arkuszu co termohigrometr, ale:
#   * dane ida do G/H (Itm/IRHm albo Utm/URHm), a nie do E/F (tm/RHm),
#   * K10 = 'Przetwornik', L10 = 'Prąd' / 'Napięcie' (jak jednostka na Stronie 3),
#   * K14 = multimetr mierzacy wyjscie, K15/K16 = jego kanaly (Itm / IRHm),
#   * M22/O22 = zakres wyjscia (np. 4 ÷ 20 mA), L27/O27 = tmin/tmax,
#     L28/O28 = RHmin/RHmax.
# Rozpoznanie: jednostka odczytu przyrzadu w wierszu 19 Strony 3 to 'mA' albo 'V'.
# Parametry: najpierw tabela 'Przetworniki' z panelu (po nr fabrycznym), a gdy
# jej brak — Strona 2 protokolu (M/N: skalowanie, P: kanaly) i Strona 1 (I53).

WIERSZ_JEDNOSTEK_S3 = 19
KOMORKA_MULTIMETRU_S1 = "I53"     # Strona 1, p. 1.5: multimetr mierzacy sygnal analogowy
MULTIMETR_PRZETWORNIKA_DOMYSLNY = "1586A"


def _sygnal_z_jednostki(jednostka):
    j = str(jednostka or "").strip().lower()
    if j == "ma":
        return "Prąd"
    if j in ("v", "mv"):
        return "Napięcie"
    return None


def _kanal_do_komorki(kanal):
    """'001' zostaje tekstem (zera wiodace), '105' -> 105 — jak lista w szablonie."""
    t = str(kanal or "").strip()
    if not t:
        return "-"
    try:
        n = int(t)
    except ValueError:
        return t
    return n if str(n) == t else t


def parametry_przetwornika(rekord, tabela=None, multimetr_s1=None, szablon_domyslny=None,
                           multimetr_komory=None):
    """
    Komorki zakladki roboczej dla kopii-przetwornika albo None (zwykly termohigrometr).
    Zwraca dict {'K10': ..., 'L10': ..., 'C6', 'K14', 'K15', 'K16', 'M22', 'O22',
    'L27', 'O27', 'L28', 'O28', '_ostrzezenia': [...]}; brakujace zakresy pomijane
    (zostaja z szablonu).

    multimetr_komory — multimetr czujnika wzorcowego komory (K12, CC-04: '1586A-02');
    ten sam skaner mierzy wyjscie przetwornika, wiec gdy tabela panelu i Strona 1 go
    nie podaja, K14 = multimetr komory (zlecenie 252), a dopiero potem domyslny.
    """
    sygnal_t = _sygnal_z_jednostki(rekord.get("JEDN_T"))
    sygnal_rh = _sygnal_z_jednostki(rekord.get("JEDN_RH"))
    sygnal = sygnal_t or sygnal_rh
    if not sygnal:
        return None
    ostrz = []
    serial = str(rekord.get("E") or "")
    tab = (tabela or {}).get(pz_dane.normalizuj_serial(serial))

    if tab is not None and tab.sygnal != sygnal:
        ostrz.append(f"w tabeli panelu sygnal '{tab.sygnal}', a jednostka na Stronie 3 "
                     f"wskazuje '{sygnal}' — przyjeto '{sygnal}'.")

    # Kanaly: tabela -> Uwagi (P) ze Strony 2.
    if tab is not None and (tab.kanal_t or tab.kanal_rh):
        kanal_t, kanal_rh = tab.kanal_t, tab.kanal_rh
    else:
        kanal_t, kanal_rh, reszta = pz_dane.kanaly_z_uwag(rekord.get("P"))
        for k in reszta:
            if sygnal_t and not kanal_t:
                kanal_t = k
            elif sygnal_rh and not kanal_rh:
                kanal_rh = k
        if not (kanal_t or kanal_rh):
            ostrz.append("brak kanalow multimetru (tabela 'Przetworniki' w panelu "
                         "albo Uwagi na Stronie 2) — K15/K16 = '-'.")

    # Multimetr: tabela -> Strona 1 I53 -> domyslny.
    multimetr = (tab.multimetr if tab is not None and tab.multimetr else "")
    if not multimetr:
        s1 = str(multimetr_s1 or "").strip()
        multimetr = s1 if s1 and s1 != "-" else ""
    if not multimetr and str(multimetr_komory or "").strip() not in ("", "-"):
        multimetr = str(multimetr_komory).strip()
    if not multimetr:
        multimetr = MULTIMETR_PRZETWORNIKA_DOMYSLNY
        ostrz.append(f"multimetr nieznany — przyjeto {multimetr} "
                     f"(uzupelnij tabele 'Przetworniki' w panelu).")

    # Zakresy: tabela -> skalowanie ze Strony 2 (M = temperatura, N = wilgotnosc).
    sk_t = pz_dane.zakresy_ze_skalowania(rekord.get("M"))
    sk_rh = pz_dane.zakresy_ze_skalowania(rekord.get("N"))
    wy = None
    if tab is not None and None not in (tab.wy_od, tab.wy_do):
        wy = (tab.wy_od, tab.wy_do)
    else:
        for sk in (sk_rh, sk_t):
            if sk:
                wy = sk[0][:2]
                break
    t_zakres = ((tab.t_od, tab.t_do) if tab is not None and None not in (tab.t_od, tab.t_do)
                else (sk_t[1] if sk_t else None))
    rh_zakres = ((tab.rh_od, tab.rh_do) if tab is not None and None not in (tab.rh_od, tab.rh_do)
                 else (sk_rh[1] if sk_rh else None))
    if wy is None:
        ostrz.append("brak zakresu wyjscia (M22/O22 zostaje z szablonu) — wpisz go "
                     "w tabeli 'Przetworniki' albo w skalowaniu na Stronie 2.")

    # Szablon arkusza: wlasny z karty panelu -> szablon przetwornika z ustawien
    # (tylko RH — osobny szablon z 'Wynikami' jak w recznie przygotowanych).
    if isinstance(szablon_domyslny, dict):
        szablon_domyslny = (szablon_domyslny.get("rh") if (sygnal_rh and not sygnal_t)
                            else szablon_domyslny.get("ogolny"))
    szablon = (tab.szablon if tab is not None and tab.szablon else "") or szablon_domyslny or ""

    # C6 — rodzaj przyrzadu (lista w szablonie): wyjscie t, RH albo oba. Kanal albo
    # zakres mowia, ktore wyjscie jest naprawde (jednostka 'mA' bywa w obu kolumnach).
    ma_t = bool(sygnal_t and (t_zakres or kanal_t))
    ma_rh = bool(sygnal_rh and (rh_zakres or kanal_rh))
    if not (ma_t or ma_rh):
        ma_t, ma_rh = bool(sygnal_t), bool(sygnal_rh)
    rodzaj = ("Przetwornik t i RH" if ma_t and ma_rh else
              "Przetwornik t" if ma_t else "Przetwornik RH")

    wynik = {
        "_szablon": szablon,
        "K10": "Przetwornik",
        "L10": sygnal,
        "C6": rodzaj,
        "K14": multimetr,
        "K15": _kanal_do_komorki(kanal_t),
        "K16": _kanal_do_komorki(kanal_rh),
        "_ostrzezenia": ostrz,
        "_zrodlo": "tabela panelu" if tab is not None else "protokol",
    }
    if wy:
        wynik["M22"], wynik["O22"] = wy
    if t_zakres:
        wynik["L27"], wynik["O27"] = t_zakres
    if rh_zakres:
        wynik["L28"], wynik["O28"] = rh_zakres
    return wynik


KOMORKI_PRZETWORNIKA = ("K10", "L10", "C6", "K14", "K15", "K16",
                        "M22", "O22", "L27", "O27", "L28", "O28")


def _zakladka_bez_pomiarow(ws):
    """Zakladka bez odczytow przyrzadu (E15:H19 puste) — punkt z PZ jeszcze nie domierzony."""
    wiersze = ws.range("E15:H19").value
    return all(v is None or (isinstance(v, str) and not v.strip())
               for wiersz in wiersze for v in wiersz)


def _zakres_rh_zakladki(ws):
    """
    Komorki z odczytami wilgotnosci zakladki: F15:F19 (termohigrometr) albo
    H15:H19 (przetwornik — IRHm/URHm). Zwraca liste wartosci z niepustego zakresu.
    """
    for adres in ("F15:F19", "H15:H19"):
        v = ws.range(adres).value
        v = v if isinstance(v, list) else [v]
        if any(x is not None and not (isinstance(x, str) and not x.strip()) for x in v):
            return adres, v
    return "F15:F19", [None] * 5


def _fmt_miejsca(v, miejsca):
    """
    Liczba -> tekst z ustalona liczba miejsc ('46.0'); tekst ('-') bez zmian.
    Zaokraglenie POLOWY W GORE jak ZAOKR w Excelu: 8,365 -> 8,37 (format '%.2f'
    dalby 8,36, bo 8.365 w dwojkowym zapisie to 8.36499...).
    """
    if isinstance(v, bool) or v is None:
        return v
    if isinstance(v, (int, float)):
        from decimal import Decimal, ROUND_HALF_UP
        return str(Decimal(repr(float(v))).quantize(Decimal(1).scaleb(-miejsca),
                                                      rounding=ROUND_HALF_UP))
    return v


# Wiersze wynikow zakladki (blok 'Wyniki do umieszczenia na swiadectwie') -> pola punktu.
POLA_WIERSZY_PRZETWORNIKA = {
    253: dict(D="wartosc_odn", E="wartosc_odn_RH", F="prad", G="prad_RH", H="zmierzona",
              I="zmierzona_RH", J="poprawka", K="poprawka_RH", L="niepewnosc_prad",
              M="niepewnosc", N="niepewnosc_prad_RH", O="niepewnosc_RH"),
    260: dict(D="wartosc_odn", E="prad", F="zmierzona", G="poprawka", H="niepewnosc_prad",
              I="niepewnosc"),
    267: dict(D="wartosc_odn", E="wartosc_odn_RH", F="prad_RH", G="zmierzona_RH",
              H="poprawka_RH", I="niepewnosc_prad_RH", J="niepewnosc_RH"),
}
# Miejsca po przecinku, gdy wartosc przychodzi jako liczba bez formatu komorki.
_MIEJSCA_DOMYSLNE = dict(wartosc_odn=2, wartosc_odn_RH=1, prad=3, prad_RH=2, zmierzona=2,
                         zmierzona_RH=1, poprawka=2, poprawka_RH=1, niepewnosc=2,
                         niepewnosc_RH=1, niepewnosc_prad=3, niepewnosc_prad_RH=2)


def tekst_jak_w_komorce(wartosc, format_liczby):
    """
    Wartosc komorki tak, jak pokazuje ja Excel: liczba miejsc z formatu ('0.000' -> 3);
    'General' — liczba bez zbednych zer. Tekst ('-', bledy) bez zmian.
    """
    if isinstance(wartosc, bool) or wartosc is None:
        return wartosc
    if isinstance(wartosc, (int, float)):
        m = re.match(r"^0(?:[.,](0+))?$", str(format_liczby or "").strip())
        if m:
            return _fmt_miejsca(wartosc, len(m.group(1) or ""))
        return f"{float(wartosc):.10g}"
    return wartosc


def kalibracja_przetwornika(wartosci, nazwa, ma_rh=True, wiersz=253):
    """
    Wiersz 253 zakladki przetwornika (D..O) -> punkt do swiadectwa.
    wartosci: {'D': t, 'E': RH, 'F': Itm, 'G': IRHm, 'H': tm, 'I': RHm,
               'J': Δt, 'K': ΔRH, 'L': Ut [mA/V], 'M': Ut, 'N': URH [mA/V], 'O': URH}
    Formaty jak w wydanych swiadectwach i PLAJ 7.8#17: t 2 miejsca, RH 1, prad t 3, prad RH 2, niepewnosc
    wyjscia t 3, RH 2. Zakladka bez wilgotnosci (`ma_rh=False`) nie ma pol '*_RH'
    — trafia tylko do tabeli temperatury (szablon 'TH + temp').
    """
    if wiersz != 253 or any(isinstance(v, str) for v in (wartosci or {}).values()):
        # Wartosci odczytane z komorek (juz jako tekst wg formatu) albo inny wiersz.
        punkt = {"nazwa": nazwa, "przetwornik": True}
        for kol, pole in POLA_WIERSZY_PRZETWORNIKA[wiersz].items():
            v = (wartosci or {}).get(kol)
            punkt[pole] = (_fmt_miejsca(v, _MIEJSCA_DOMYSLNE[pole])
                           if isinstance(v, (int, float)) and not isinstance(v, bool) else v)
        if not ma_rh:
            punkt = {k: v for k, v in punkt.items() if not k.endswith("_RH")}
        return punkt
    w = wartosci
    punkt = {
        "nazwa":          nazwa,
        "przetwornik":    True,
        "wartosc_odn":    _fmt_miejsca(w.get("D"), 2),
        "wartosc_odn_RH": _fmt_miejsca(w.get("E"), 1),
        "prad":           _fmt_miejsca(w.get("F"), 3),
        # IRHm/URHm z 2 miejscami — jak w PLAJ 7.8#17 (13,60 mA) i swiadectwach 811/919/958.
        "prad_RH":        _fmt_miejsca(w.get("G"), 2),
        "zmierzona":      _fmt_miejsca(w.get("H"), 2),
        "zmierzona_RH":   _fmt_miejsca(w.get("I"), 1),
        "poprawka":       _fmt_miejsca(w.get("J"), 2),
        "poprawka_RH":    _fmt_miejsca(w.get("K"), 1),
        "niepewnosc":     _fmt_miejsca(w.get("M"), 2),
        "niepewnosc_RH":  _fmt_miejsca(w.get("O"), 1),
        "niepewnosc_prad":    _fmt_miejsca(w.get("L"), 3),
        "niepewnosc_prad_RH": _fmt_miejsca(w.get("N"), 2),
    }
    if not ma_rh:
        punkt = {k: v for k, v in punkt.items() if not k.endswith("_RH")}
    return punkt


_RE_ZASILANIE_UWAGI = re.compile(r'Uz\s*=\s*\([^)]*\)\s*V\s*DC\.?', re.I)


def _liczba_txt(v):
    if v is None:
        return ""
    return (f"{v:g}").replace(".", ",")


def placeholdery_przetwornika(rekord):
    """Teksty zalezne od przetwornika: rodzaj wyjscia, zakresy, zasilanie."""
    p = rekord.get("PRZETWORNIK") or {}
    prad = p.get("L10") != "Napięcie"
    uz = ""
    for zrodlo in (rekord.get("P"),):
        m = _RE_ZASILANIE_UWAGI.search(str(zrodlo or ""))
        if m:
            uz = re.sub(r'\s+', ' ', m.group(0)).strip()
            if not uz.endswith("."):
                uz += "."
            break
    ewid = _cell_to_str(rekord.get("F"))
    return {
        "[wyjscie_dopelniacz]": "prądu" if prad else "napięcia",
        "[wyjscie_przym]":      "prądowe" if prad else "napięciowe",
        "[symbol_wy]":          "I" if prad else "U",
        "[jedn_wy]":            "mA" if prad else "V",
        "[wy_min]":             _liczba_txt(p.get("M22")),
        "[wy_max]":             _liczba_txt(p.get("O22")),
        "[t_min]":              _liczba_txt(p.get("L27")),
        "[t_max]":              _liczba_txt(p.get("O27")),
        "[rh_min]":             _liczba_txt(p.get("L28")),
        "[rh_max]":             _liczba_txt(p.get("O28")),
        "[zasilanie]":          uz,
        "[nr_ewid_tekst]":      f", nr ewid.: {ewid}" if ewid and ewid != "-" else "",
    }


def szablon_word_przetwornika(przetw, klasa):
    """
    Szablon swiadectwa przetwornika wg jego wyjsc i punktow:
      tylko RH               -> 'przetwornik RH'
      tylko t (albo brak pkt z RH) -> 'przetwornik T'
      t + RH, wszystkie pkt z RH   -> 'przetwornik TH'
      t + RH, czesc pkt tylko t    -> 'przetwornik TH + temp' (dwie tabele)
    """
    ma_t = przetw.get("K15") not in (None, "", "-")
    ma_rh = przetw.get("K16") not in (None, "", "-")
    if ma_rh and not ma_t:
        return SZABLON_WORD_PRZETW_RH
    if not ma_rh or klasa == "brak":
        return SZABLON_WORD_PRZETW_T
    return SZABLON_WORD_PRZETW_MIX if klasa == "mieszana" else SZABLON_WORD_PRZETW_TH


def _liczba_lub_none(v):
    """Liczba z komorki (0.1 / '0,1'); tekst ('-', pusto) -> None."""
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return v
    try:
        return float(str(v).strip().replace(",", "."))
    except (TypeError, ValueError):
        return None


def _numer_do_nazwy(rekord):
    """
    Numer przyrzadu uzywany w NAZWIE kopii: nr fabryczny (Strona 2 kol. E), a gdy go brak
    ('-' albo pusto) — nr ewidencyjny (kol. F).

    Czesc przyrzadow nie ma nadanego numeru fabrycznego i identyfikuje sie je numerem
    ewidencyjnym; bez tego zapasu nazwa konczyla sie samym mysleikiem ('... - 3 - -.xlsx')
    i pliki roznych przyrzadow bylyby nierozroznialne.
    """
    fabr = _cell_to_str(rekord.get("E")).strip()
    if fabr and fabr != "-":
        return fabr
    ewid = _cell_to_str(rekord.get("F")).strip()
    return ewid if ewid and ewid != "-" else fabr


def _ewid_do_nazwy(rekord):
    """
    Nr ewidencyjny dopisywany na KONCU nazwy kopii ('... - 1 - 84186135 - 2122-DW-T.xlsx'):
    Strona 2 kol. F, a gdy pusta — z PZ (po nr fabrycznym), jak na swiadectwie.
    '' gdy brak nr ewidencyjnego albo gdy to on stoi juz w nazwie zamiast nr fabrycznego.
    """
    fabr = _cell_to_str(rekord.get("E")).strip()
    if not fabr or fabr == "-":
        return ""
    ewid = _cell_to_str(rekord.get("F")).strip()
    if not ewid or ewid == "-":
        try:
            _pzdev = _pz_mapa_arkusze().get(pz_dane.normalizuj_serial(fabr))
        except Exception:
            _pzdev = None
        ewid = str((_pzdev.nr_ewid if _pzdev else "") or "").strip()
    if not ewid or ewid == "-" or pz_dane.normalizuj_serial(ewid) == pz_dane.normalizuj_serial(fabr):
        return ""
    return ewid


# Lista rozwijana F6:F8 arkusza obliczeniowego (szablon, AK199:AK207) — rodzaj numeru
# przyrzadu. Etykieta numeru ewidencyjnego z PZ -> pozycja tej listy; pierwsza pasujaca.
# 'identification number' (PZ po angielsku) to nr ewidencyjny — tak tlumaczy go swiadectwo.
ETYKIETA_NR_EWID = "nr ewid.:"
_ETYKIETY_LISTY_NUMERU = (
    (re.compile(r'ewid|identification', re.I), "nr ewid.:"),
    (re.compile(r'wew', re.I), "nr wewn.:"),
    (re.compile(r'inw', re.I), "nr inwent.:"),
    (re.compile(r'ident', re.I), "nr ident.:"),
    (re.compile(r'porz', re.I), "nr porządkowy:"),
    (re.compile(r'nadan', re.I), "nr nadany:"),
    (re.compile(r'^\s*kod', re.I), "kod:"),
)


def etykieta_numeru_arkusza(etykieta_pz):
    """
    Pozycja listy F6:F8 dla etykiety numeru z PZ: 'nr wew.' -> 'nr wewn.:',
    'nr inw.' -> 'nr inwent.:'. Numer bez etykiety (w nawiasie za nr fabrycznym) i skroty
    wlasne zleceniodawcy ('nr CLDK') -> 'nr ewid.:', jak na swiadectwie.
    """
    for wzor, pozycja in _ETYKIETY_LISTY_NUMERU:
        if wzor.search(str(etykieta_pz or "")):
            return pozycja
    return ETYKIETA_NR_EWID


def _pz_przyrzad_rekordu(rekord):
    """Przyrzad z PZ dla rekordu Strony 2: po nr fabrycznym (kol. E), potem ewidencyjnym (F)."""
    try:
        mapa = _pz_mapa_arkusze()
    except Exception:
        return None
    for kol in ("E", "F"):
        klucz = pz_dane.normalizuj_serial(_cell_to_str(rekord.get(kol)))
        if klucz and klucz != "-" and klucz in mapa:
            return mapa[klucz]
    return None


def dane_przyrzadu_do_swiadectwa(rekord, nr_fab=""):
    """
    Wytworca, typ, nr fabryczny i ewidencyjny do swiadectwa -> dict (+ 'roznice' do logu).

    Gdy przyrzad jest w PZ (po nr z nazwy kopii, kol. E albo F Strony 2, takze bez
    ukosnikow) — dane z PZ, tak jak krok 2 wypelnia Strone 2. Strona 2 bywa wpisywana
    recznie (przyrzad odczytywany ze zdjec) i mylila sie: zlecenie 264, Dostmann H560 —
    w protokole wytworca 'GmbH' i nr ewid. 14952 wpisany jako nr fabryczny, a w PZ
    'typ: H560, nr ewid.: 14952, wytworca: Dostmann electronic GmbH' (bez nr fabr.).
    Bez przyrzadu w PZ — Strona 2, jak dawniej (pusta kolumna -> PZ nie ma czym uzupelnic).
    """
    s2 = {"wytworca": str(rekord.get("B") or "").strip(),
          "typ": str(rekord.get("D") or "").strip(),
          "nr_fabr": str(nr_fab or _cell_to_str(rekord.get("E"))).strip(),
          "nr_ewid": _cell_to_str(rekord.get("F")).strip()}
    pz = None
    try:
        mapa = _pz_mapa_arkusze()
        for numer in (nr_fab, rekord.get("E"), rekord.get("F")):
            klucz = pz_dane.normalizuj_serial(_cell_to_str(numer))
            if klucz and klucz != "-" and klucz in mapa:
                pz = mapa[klucz]
                break
    except Exception:
        pz = None
    if pz is None or not (pz.nr_fabr or pz.nr_ewid):
        return dict(s2, zrodlo="Strona 2", roznice=[])
    z_pz = {"wytworca": pz.wytworca or s2["wytworca"],
            "typ": pz_dane.typ_bez_producenta(pz.typ, pz.wytworca) if pz.typ else s2["typ"],
            "nr_fabr": pz.nr_fabr or "",
            "nr_ewid": pz.nr_ewid or ""}

    def _rowne(a, b):
        a, b = str(a or "").strip(), str(b or "").strip()
        if a in ("", "-") and b in ("", "-"):
            return True
        return a.lower() == b.lower()
    roznice = [(k, s2[k], z_pz[k]) for k in ("wytworca", "typ", "nr_fabr", "nr_ewid")
               if not _rowne(s2[k], z_pz[k])]
    return dict(z_pz, zrodlo="PZ", roznice=roznice)


def komorki_numeru_ewid(rekord):
    """
    Drugi numer przyrzadu w naglowku arkusza obliczeniowego -> {komorka: wartosc}.

    Wiersz 6 ma nr fabryczny (F6 'nr fabr.:', G6). Nr ewidencyjny (Strona 2 kol. F, a gdy
    pusta — z PZ) idzie wiersz nizej: F7 = etykieta z listy wg PZ ('nr ewid.:', 'nr wewn.:'
    ...), G7 = numer, C7 = '=C6' (rodzaj jak w wierszu 6 — wybrany pozniej w C6 przenosi sie
    sam, a formula E7 przestaje pokazywac '-'). Zlecenie 267: Testo 174T, nr fabr.: 86182455,
    nr ewid.: LA/P-A-1337-WS — wpisywane recznie.

    Przyrzad bez nr fabrycznego ma juz nr ewidencyjny w G6 (patrz _numer_do_nazwy) — wtedy
    zmienia sie tylko etykieta F6. {} gdy nr ewidencyjnego brak albo jest taki sam jak fabr.
    """
    fabr = _cell_to_str(rekord.get("E")).strip()
    ewid = _cell_to_str(rekord.get("F")).strip()
    przyrzad = _pz_przyrzad_rekordu(rekord)
    if not ewid or ewid == "-":
        ewid = str((przyrzad.nr_ewid if przyrzad else "") or "").strip()
    if not ewid or ewid == "-":
        return {}
    etykieta = etykieta_numeru_arkusza(
        getattr(przyrzad, "ewid_etykieta", "") if przyrzad and przyrzad.nr_ewid else "")
    if not fabr or fabr == "-":
        return {"F6": etykieta}
    if pz_dane.normalizuj_serial(ewid) == pz_dane.normalizuj_serial(fabr):
        return {}
    # Apostrof: numer zostaje tekstem ('001', '12-05' nie zamienia sie w liczbe/date).
    return {"C7": "=C6", "F7": etykieta, "G7": "'" + ewid}


def nazwa_kopii(szablon_nazwa, rekord, nr_przyrzadu=None):
    """Nazwa kopii przyrzadu: zlecenie, pozycja, nr fabryczny i (gdy jest) nr ewidencyjny."""
    return generuj_nazwe_pliku(szablon_nazwa, rekord["O"], _numer_do_nazwy(rekord),
                               nr_przyrzadu=nr_przyrzadu, nr_ewid=_ewid_do_nazwy(rekord))


def generuj_nazwe_pliku(szablon_nazwa, wartosc_O, wartosc_E, nr_przyrzadu=None, nr_ewid=None):
    """
    Zastępuje w nazwie pliku szablonu:
      'xxx'      → wartosc_O        (numer zlecenia)
      '- N -'    → numer przyrzadu  (gdy podano nr_przyrzadu)
      'RH (CC)'  → wartosc_E        (nr fabryczny przyrzadu)
                   + ' - nr_ewid'  (gdy podano nr ewidencyjny)

    Numer przyrzadu stoi w nazwie tuz PRZED nr fabrycznym ('... - 1 - RH (CC).xlsx')
    i musi odpowiadac pozycji przyrzadu w protokole (Przyrzady wzorcowane 1, 2, 3...).
    Wczesniej zostawala szablonowa '1' przy kazdej kopii, wiec pliki roznych przyrzadow
    mialy ten sam numer. Podmieniamy TYLKO liczbe przylegajaca do miejsca na nr fabryczny
    — inne liczby w nazwie (ILAJ 5.4_11#21, Wer.12, daty) zostaja nietkniete.
    """
    nazwa = szablon_nazwa
    if nr_przyrzadu is not None:
        nazwa = re.sub(r'-\s*\d+\s*-\s*(?=RH\s*\(CC\))',
                       f'- {nr_przyrzadu} - ', nazwa, count=1)
    nazwa = nazwa.replace("xxx", wartosc_O, 1)
    wstaw = f"{wartosc_E} - {nr_ewid}" if nr_ewid else wartosc_E
    nazwa = nazwa.replace("RH (CC)", wstaw, 1)
    return nazwa


def _bezpieczna_nazwa_pliku(nazwa):
    """Zastępuje znaki niedozwolone w nazwach plików Windows znakiem '_'."""
    for ch in r'\/:*?"<>|':
        nazwa = nazwa.replace(ch, "_")
    return nazwa


def _parsuj_nazwe_pliku(nowa_nazwa):
    """
    Parsuje nazwe pliku kopii i zwraca (prefiks, rok, numer_fabryczny, typ).
    Przyklad: '133_LA_TH_2026 - ILAJ 5.4_11#21 - ... - 1010223.xlsx'
              -> ('133', '2026', '1010223', 'ILAJ 5.4_11#21')
    Prefiks         : czesc przed '_LA_TH_'
    Rok             : 4 cyfry po '_LA_TH_'
    Numer fabryczny : segment po numerze przyrzadu (' - 1 - '); po nim moze stac
                      jeszcze nr ewidencyjny ('... - 1 - 84186135 - 2122-DW-T.xlsx').
                      Bez numeru przyrzadu w nazwie — ostatni segment po ' - '.
    Typ             : pierwszy segment po roku (model/typ przyrzadu pomiarowego)
    """
    nazwa = os.path.splitext(nowa_nazwa)[0]
    if "_LA_TH_" in nazwa:
        prefiks, reszta = nazwa.split("_LA_TH_", 1)
        rok = reszta[:4]
        czesci_po_roku = [p.strip() for p in reszta[4:].split(" - ") if p.strip()]
        typ = czesci_po_roku[0] if czesci_po_roku else ""
        poz = next((i for i, p in enumerate(czesci_po_roku[:-1]) if p.isdigit()), None)
        if poz is not None:
            return prefiks, rok, czesci_po_roku[poz + 1], typ
    else:
        prefiks = nazwa.split("_")[0]
        rok = str(datetime.datetime.now().year)
        typ = ""
    numer_fabryczny = nazwa.rsplit(" - ", 1)[-1]
    return prefiks, rok, numer_fabryczny, typ


# =============================================================================
# FORMATOWANIE DAT (POLSKIE) I OBSŁUGA DOKUMENTÓW WORD
# =============================================================================

def _formatuj_date(d):
    """Formatuje datetime/date jako 'DD miesiaca YYYY r.' (np. '04 maja 2026 r.')"""
    if isinstance(d, datetime.datetime):
        d = d.date()
    return f"{d.day:02d} {MIESIACE_GEN[d.month]} {d.year} r."


def _parsuj_date_dowolna(d):
    """
    Zwraca datetime.date z datetime/date albo ze STRINGA (np. '02.07.2026').
    None gdy nie da sie rozpoznac. Arkusze zapisuja date pomiaru w Strona 3 (kol. E)
    jako TEKST 'DD.MM.YYYY', dlatego musimy obsluzyc rowniez stringi.
    """
    if isinstance(d, datetime.datetime):
        return d.date()
    if isinstance(d, datetime.date):
        return d
    if isinstance(d, str):
        s = d.strip()
        if not s:
            return None
        for fmt in ('%d.%m.%Y', '%Y-%m-%d', '%d-%m-%Y', '%d.%m.%y', '%d/%m/%Y'):
            try:
                return datetime.datetime.strptime(s, fmt).date()
            except ValueError:
                continue
    return None


def _formatuj_daty_wzorcowania(daty_raw):
    """
    Formatuje liste dat jako polska date wzorcowania.
    Regula: ciagle 3+ dni → zakres (kreseczka); 1-2 dni → lista.
    Przy przejsciu miesiaca: nazwy obu miesiecy, rok tylko na koncu.

    Przyklady:
      [19.05, 20.05]         → '19, 20 maja 2026 r.'
      [10.05, 11.05, 12.05]  → '10 ÷ 12 maja 2026 r.'
      [29.04, 04.05]         → '29 kwietnia, 04 maja 2026 r.'
      [18.05, 19.05, 21.05]  → '18, 19, 21 maja 2026 r.'
    """
    daty = []
    for d in daty_raw:
        d = _parsuj_date_dowolna(d)
        if d is not None:
            daty.append(d)
    daty = sorted(set(daty))
    if not daty:
        return ""

    rok = daty[-1].year

    # Wyznacz segmenty: ciagle biegi >= 3 dni → zakres; reszta → pojedyncze daty
    segmenty = []
    i = 0
    while i < len(daty):
        j = i
        while j + 1 < len(daty) and (daty[j + 1] - daty[j]).days == 1:
            j += 1
        bieg = daty[i:j + 1]
        if len(bieg) >= 3:
            segmenty.append(("zakres", bieg))
        else:
            for d in bieg:
                segmenty.append(("pojedyncza", [d]))
        i = j + 1

    # Buduj pary (rok, miesiac, fragment_tekstowy)
    pary = []
    for typ_seg, daty_seg in segmenty:
        d0 = daty_seg[0]
        dN = daty_seg[-1]
        if typ_seg == "zakres" and d0.month == dN.month:
            pary.append((d0.year, d0.month, f"{d0.day:02d} ÷ {dN.day:02d}"))
        else:
            for d in daty_seg:
                pary.append((d.year, d.month, f"{d.day:02d}"))

    # Grupuj po (rok, miesiac) i scal fragmenty
    grupy = []
    for (yr, mo), grp in groupby(pary, key=lambda x: (x[0], x[1])):
        fragmenty = [item[2] for item in grp]
        grupy.append((yr, mo, ", ".join(fragmenty)))

    # Formatuj wynik: miesiac i rok tylko na ostatniej grupie
    czesci = []
    for idx, (yr, mo, dni_str) in enumerate(grupy):
        if idx < len(grupy) - 1:
            czesci.append(f"{dni_str} {MIESIACE_GEN[mo]}")
        else:
            czesci.append(f"{dni_str} {MIESIACE_GEN[mo]} {yr} r.")
    return ", ".join(czesci)


_FRAGMENTY_NR_FABR = (", nr fabr.: [nr_fabr]", ", nr fabr.: [nr_fabr]",
                      ", nr fabr.: [nr_fabr]", ", nr fabr.:[nr_fabr]",
                      ", serial number: [nr_fabr]")
_FRAGMENTY_NR_EWID = (", nr ewid.: [nr_ewid]", ", nr ewid.:\xa0[nr_ewid]",
                      ",\xa0nr ewid.: [nr_ewid]", ", nr ewid.:[nr_ewid]",
                      ", identification number: [nr_ewid]")


def _bez_nr_ewid(nr_ewid):
    """Pusty nr ewidencyjny — '-' to szara kreska pustego pola Strony 2."""
    return str(nr_ewid or "").strip() in ("", "-", "–", "—")


def _zastap_tekst_w_dok(doc, placeholder, value):
    """
    Zamienia placeholder we wszystkich paragrafach, tabelach i naglowkach/stopkach
    dokumentu Word. Obsluguje placeholder w pojedynczym runie jak i rozbity miedzy runami
    (skleja caly paragraf w pierwszym runie i podmienia tekst).
    """
    value = str(value) if value is not None else ""

    def _zastap_w_para(para):
        if placeholder not in para.text:
            return
        # Proba zamiany w pojedynczym runie (zachowuje formatowanie)
        for run in para.runs:
            if placeholder in run.text:
                run.text = run.text.replace(placeholder, value)
                return
        # Placeholder rozbity miedzy runami: znajdz minimalny zakres runow.
        # Uzywa mapowania pozycja-znaku -> indeks-runu, zeby nie niszczyc
        # elementow bez tekstu (np. <w:sym> dla symboli specjalnych).
        runs = para.runs
        texts = [r.text for r in runs]
        pelny = "".join(texts)
        pos = pelny.find(placeholder)
        if pos < 0:
            return
        pos_to_run = []
        for idx, t in enumerate(texts):
            pos_to_run.extend([idx] * len(t))
        if not pos_to_run or pos >= len(pos_to_run):
            return
        end_pos = pos + len(placeholder) - 1
        if end_pos >= len(pos_to_run):
            return
        i = pos_to_run[pos]
        j = pos_to_run[end_pos] + 1
        combined = "".join(texts[i:j])
        runs[i].text = combined.replace(placeholder, value)
        for r in runs[i + 1:j]:
            r.text = ""

    def _zastap_w_kontenerze(kontener):
        for para in kontener.paragraphs:
            _zastap_w_para(para)
        for table in kontener.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        _zastap_w_para(para)

    _zastap_w_kontenerze(doc)

    # Naglowki i stopki wszystkich sekcji dokumentu
    for section in doc.sections:
        for hdr_ftr in (
            section.header, section.footer,
            section.even_page_header, section.even_page_footer,
            section.first_page_header, section.first_page_footer,
        ):
            _zastap_w_kontenerze(hdr_ftr)


def _zastap_tekst_w_tabeli(table, placeholder, value):
    """
    Jak '_zastap_tekst_w_dok', ale ograniczone do jednej, konkretnej tabeli.
    Wymagane przez szablon 'zakres + temp.docx', ktory ma dwie niezalezne
    tabele kalibracyjne uzywajace tej samej numeracji placeholderow — podmiana
    w calym dokumencie nadpisalaby obie tabele tymi samymi wartosciami.
    """
    value = str(value) if value is not None else ""
    for row in table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                if placeholder not in para.text:
                    continue
                zmieniono = False
                for run in para.runs:
                    if placeholder in run.text:
                        run.text = run.text.replace(placeholder, value)
                        zmieniono = True
                        break
                if zmieniono:
                    continue
                pelny = "".join(r.text for r in para.runs)
                if placeholder in pelny and para.runs:
                    para.runs[0].text = pelny.replace(placeholder, value)
                    for r in para.runs[1:]:
                        r.text = ""


def _zastap_tekst_w_tabeli_z_sup_po(table, placeholder, value, sup_text):
    """Like _zastap_tekst_w_tabeli but appends sup_text as superscript run after replaced value."""
    value_str = str(value) if value is not None else ""

    def _dodaj_run_sup(after_run):
        new_r = OxmlElement('w:r')
        src_rPr = after_run._r.find(qn('w:rPr'))
        new_rPr = deepcopy(src_rPr) if src_rPr is not None else OxmlElement('w:rPr')
        for va in new_rPr.findall(qn('w:vertAlign')):
            new_rPr.remove(va)
        va_el = OxmlElement('w:vertAlign')
        va_el.set(qn('w:val'), 'superscript')
        new_rPr.append(va_el)
        new_r.append(new_rPr)
        wt = OxmlElement('w:t')
        wt.text = sup_text
        if sup_text and sup_text[0] == ' ':
            wt.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        new_r.append(wt)
        after_run._r.addnext(new_r)

    for row in table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                if placeholder not in para.text:
                    continue
                zmieniono = False
                for run in para.runs:
                    if placeholder in run.text:
                        run.text = run.text.replace(placeholder, value_str)
                        _dodaj_run_sup(run)
                        zmieniono = True
                        break
                if zmieniono:
                    continue
                pelny = "".join(r.text for r in para.runs)
                if placeholder in pelny and para.runs:
                    para.runs[0].text = pelny.replace(placeholder, value_str)
                    for r in para.runs[1:]:
                        r.text = ""
                    _dodaj_run_sup(para.runs[0])


def _zastap_histereza_w_dok(doc, punkty):
    """Replaces [histereza] with superscript '1)' + note text about hysteresis measurement.
    Finds the hysteresis point (nazwa ending in ' (N)') in punkty, rounds T to integer
    and RH to nearest 10, then builds: ^1) Punkt (T °C, H %rh) powtórzony...
    If no hysteresis point, removes the placeholder."""
    PLACEHOLDER = "[histereza]"
    hist = next((p for p in punkty if _to_jest_powtorka_kolizji(p.get("nazwa"))), None)

    if hist is None:
        _zastap_tekst_w_dok(doc, PLACEHOLDER, "")
        return

    try:
        temp_r = int(_round_half_away_from_zero(float(hist.get("wartosc_odn"))))
    except (TypeError, ValueError):
        temp_r = "?"
    try:
        rh_r = int(_round_half_away_from_zero(float(hist.get("wartosc_odn_RH")) / 10)) * 10
    except (TypeError, ValueError):
        rh_r = "?"
    # Punkt zamowiony w PZ (nazwa zakladki, np. '23, 60 (2)') ma pierwszenstwo przed
    # zaokraglonym odczytem: przy t = 23,83 °C wychodzilo '24 °C', a w PZ i w wydanym
    # swiadectwie (1129/230) stoi '(23 °C, 60 %rh)'.
    _baza = _WZORZEC_POWTORKI_NAZWY.sub('', str(hist.get("nazwa") or "")).strip()
    _z_pz = hist.get("nazwa") in ZAKLADKI_Z_PZ or _baza in ZAKLADKI_Z_PZ
    _t_nom = _t_z_nazwy_zakladki(hist.get("nazwa")) if _z_pz else None
    _rh_nom = _rh_z_nazwy_zakladki(hist.get("nazwa")) if _z_pz else None
    if _t_nom is not None:
        temp_r = int(_round_half_away_from_zero(float(_t_nom)))
    if _rh_nom is not None:
        rh_r = int(_round_half_away_from_zero(float(_rh_nom)))

    tekst_glowny = (
        f" Punkt ({temp_r} °C, {rh_r} %rh) powtórzony"
        f" w celu wyznaczenia wartości histerezy wskazań"
        f" wzorcowanego przyrządu."
    )

    def _podmien_w_para(para):
        if PLACEHOLDER not in para.text:
            return
        for run in para.runs:
            if PLACEHOLDER not in run.text:
                continue
            before = run.text[:run.text.index(PLACEHOLDER)]
            after = run.text[run.text.index(PLACEHOLDER) + len(PLACEHOLDER):]
            run.text = before + "1)"
            run.font.superscript = True
            main_r = OxmlElement('w:r')
            src_rPr = run._r.find(qn('w:rPr'))
            main_rPr = deepcopy(src_rPr) if src_rPr is not None else OxmlElement('w:rPr')
            for va in main_rPr.findall(qn('w:vertAlign')):
                main_rPr.remove(va)
            main_r.append(main_rPr)
            wt = OxmlElement('w:t')
            wt.text = tekst_glowny + after
            wt.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            main_r.append(wt)
            run._r.addnext(main_r)
            return
        pelny = "".join(r.text for r in para.runs)
        if PLACEHOLDER not in pelny or not para.runs:
            return
        pos = pelny.index(PLACEHOLDER)
        before = pelny[:pos]
        after = pelny[pos + len(PLACEHOLDER):]
        for r in para.runs:
            r.text = ""
        r0 = para.runs[0]
        r0.text = before + "1)"
        r0.font.superscript = True
        main_r = OxmlElement('w:r')
        src_rPr = r0._r.find(qn('w:rPr'))
        main_rPr = deepcopy(src_rPr) if src_rPr is not None else OxmlElement('w:rPr')
        for va in main_rPr.findall(qn('w:vertAlign')):
            main_rPr.remove(va)
        main_r.append(main_rPr)
        wt = OxmlElement('w:t')
        wt.text = tekst_glowny + after
        wt.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        main_r.append(wt)
        r0._r.addnext(main_r)

    def _zastap_w_kontenerze(kontener):
        for para in kontener.paragraphs:
            _podmien_w_para(para)
        for table in kontener.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        _podmien_w_para(para)

    _zastap_w_kontenerze(doc)
    for section in doc.sections:
        for hdr_ftr in (
            section.header, section.footer,
            section.even_page_header, section.even_page_footer,
            section.first_page_header, section.first_page_footer,
        ):
            _zastap_w_kontenerze(hdr_ftr)


_WZORZEC_PLACEHOLDER_PIERWSZY = re.compile(r'\[(?:wartość_odn|wartosc_odn)_1\]')
_WZORZEC_PLACEHOLDER_PIERWSZY_RH = re.compile(r'\[(?:wartość_odn|wartosc_odn)_1_RH\]')


def _znajdz_tabele_kalibracji(doc):
    """
    Zwraca liste tabel kalibracyjnych znalezionych w dokumencie (po obecnosci
    placeholdera '[wartość_odn_1]' w jednej z komorek). Szablony 'zakres.docx'
    i 'tylko temp.docx' maja jedna taka tabele; szablon 'zakres + temp.docx'
    (przypadek mieszany — czesc punktow z wilgotnoscia, czesc bez) ma dwie,
    niezalezne, kazda z wlasna numeracja placeholderow zaczynajaca sie od 1.
    """
    tabele = []
    for table in doc.tables:
        znaleziono = False
        for row in table.rows:
            for cell in row.cells:
                if _WZORZEC_PLACEHOLDER_PIERWSZY.search(cell.text):
                    znaleziono = True
                    break
            if znaleziono:
                break
        if znaleziono:
            tabele.append(table)
    return tabele


def _punkty_z_rh(punkty):
    """Tylko punkty odczytane z wilgotnoscia (osiem pol, w tym 'wartosc_odn_RH')."""
    return [p for p in punkty if "wartosc_odn_RH" in p]


def _punkty_temp_only_zdeduplikowane(punkty):
    """
    Wszystkie punkty zredukowane do jednego reprezentanta per zaokraglona
    temperatura — analogicznie do tabeli 'tylko temperatura' (O1:R9) w arkuszu
    Wyniki: gdy ten sam nominal wystepuje dla kilku zakladek (np. rozne celowe
    wilgotnosci przy tej samej temperaturze), wybierany jest jeden punkt:
    bez sufiksu ' (N)' (czyli nie powtorka histerezy), a z tych — najblizszy
    50% RH (lub pierwszy, gdy zaden punkt w grupie nie ma wilgotnosci).
    """
    wpisy = []
    for p in punkty:
        try:
            temp = _round_half_away_from_zero(float(p.get("wartosc_odn")))
        except (TypeError, ValueError):
            continue
        # Nominal RH z nazwy zakladki (pewniejszy niz odczyt) — do wyboru ~50%.
        rh = _rh_z_nazwy_zakladki(p.get("nazwa"))
        powtorka = _to_jest_powtorka_kolizji(p.get("nazwa"))
        wpisy.append((temp, rh, powtorka, p))
    return _wybierz_reprezentantow_temp(wpisy)


def _uzupelnij_tabele_kalibracji(doc, punkty):
    """
    Wyszukuje tabele kalibracyjna/e w dokumencie (po '[wartość_odn_1]') i wypelnia
    kazda znaleziona tabele odpowiednim podzbiorem 'punkty':
      - tabela z placeholderami '[..._1_RH]'  -> tylko punkty z wilgotnoscia
        ('_punkty_z_rh'),
      - tabela bez nich (tylko temperatura)   -> wszystkie punkty, zredukowane
        do jednego reprezentanta per temperatura ('_punkty_temp_only_zdeduplikowane').
    Szablony 'zakres.docx' / 'tylko temp.docx' maja jedna tabele (zachowanie
    jak dawniej — dla 'zakres.docx' wszystkie punkty mialy wilgotnosc, dla
    'tylko temp.docx' zaden punkt jej nie mial). Szablon 'zakres + temp.docx'
    (przypadek mieszany) ma dwie niezalezne tabele wypelniane oddzielnie.

    punkty = [{"nazwa": ..., "wartosc_odn": ..., "zmierzona": ..., "poprawka": ...,
               "niepewnosc": ..., "wartosc_odn_RH": ..., "zmierzona_RH": ...,
               "poprawka_RH": ..., "niepewnosc_RH": ...}, ...]
    Pola "*_RH" sa obecne tylko dla punktow odczytanych z zakladki majacej
    aktywna wilgotnosc.
    """
    tabele = _znajdz_tabele_kalibracji(doc)
    if not tabele:
        return  # brak tabeli kalibracyjnej w dokumencie

    for table in tabele:
        ma_rh_tabeli = any(
            _WZORZEC_PLACEHOLDER_PIERWSZY_RH.search(cell.text)
            for row in table.rows for cell in row.cells
        )
        punkty_tabeli = _punkty_z_rh(punkty) if ma_rh_tabeli else _punkty_temp_only_zdeduplikowane(punkty)
        _wypelnij_jedna_tabele_kalibracji(table, punkty_tabeli)


def _wypelnij_jedna_tabele_kalibracji(cal_table, punkty):
    """
    Dopasowuje liczbe wierszy placeholderow danej tabeli do liczby punktow
    pomiarowych (dodaje klonujac ostatni istniejacy wiersz placeholderow,
    usuwa nadmiarowe), a nastepnie wypelnia wszystkie jej komorki wartosciami
    z 'punkty'. Podmiana tekstu jest ograniczona do tej jednej tabeli (patrz
    '_zastap_tekst_w_tabeli') — przy szablonie z dwiema tabelami obie uzywaja
    tej samej numeracji placeholderow.

    Punkty sa sortowane rosnaco po wartosc_odn (zaokraglonej do stopnia) przed
    wypelnieniem; gdy dwa punkty zaokraglaja sie do tego samego stopnia, "wyzszy"
    jest ten z mniejsza wilgotnoscia (wartosc_odn_RH) — umieszczany nizej w tabeli.

    Wiersze placeholderow sa wykrywane dynamicznie (wg numeru w '[wartość_odn_N]'),
    a nie po stalym indeksie wiersza — szablon moze miec wiecej niz 3 wbudowane
    wiersze (np. po recznym powiekszeniu przez uzytkownika), a stary kod ze stalym
    indeksem 2 trafial w wiersz jednostek ('°C'), nie w trzeci wiersz danych.

    Pogrubiona ramka tabeli w szablonie jest ustawiona jako formatowanie
    bezposrednie (tcBorders/bottom) na komorkach fizycznie ostatniego wiersza,
    nie na poziomie calej tabeli:
      - przy USUWANIU wierszy jest ona przenoszona na nowy ostatni wiersz,
      - przy DODAWANIU wierszy (klonowanie) kazdy klon dziedziczy te ramke
        po zrodle — bez korekty zostalaby ona blednie na KAZDYM sklonowanym
        wierszu (w tym na oryginalnym, ktory przestal byc ostatni), wiec po
        dodaniu wszystkich wierszy jest usuwana ze wszystkich oprocz
        faktycznie ostatniego.
    """
    def _klucz_sortowania(p):
        v = p.get("wartosc_odn")
        try:
            temp = float(v)
        except (TypeError, ValueError):
            return (float('inf'), 1, float('inf'), float('inf'))
        rh = p.get("wartosc_odn_RH")
        try:
            rh_f = float(rh)
        except (TypeError, ValueError):
            rh_f = 0.0
        # Powtorki histerezy (sufiks ' (N)') na koncu grupy temperaturowej;
        # w ramach tej samej grupy RH rosnie (10 → 50 → 85 → 50(2)).
        is_dup = 1 if _to_jest_powtorka_kolizji(p.get("nazwa")) else 0
        return (_round_half_away_from_zero(temp), is_dup, rh_f, temp)

    punkty = sorted(punkty, key=_klucz_sortowania)

    n = len(punkty)

    # Znajdz wiersze placeholderow wg numeru w "[wartość_odn_<k>]" / "[wartosc_odn_<k>]"
    wzorzec_nr = re.compile(r'\[(?:wartość_odn|wartosc_odn)_(\d+)\]')
    wiersz_po_numerze = {}
    for ri, row in enumerate(cal_table.rows):
        for cell in row.cells:
            m = wzorzec_nr.search(cell.text)
            if m:
                wiersz_po_numerze[int(m.group(1))] = ri
                break
    if not wiersz_po_numerze:
        return  # brak wykrywalnych wierszy placeholderow

    numery = sorted(wiersz_po_numerze.keys())
    m_istniejace = len(numery)

    def _pobierz_dolne_obramowanie(row):
        """Zwraca per-komorkowa kopie elementu <w:bottom> z tcBorders danego wiersza
        (lub None, gdy komorka nie ma wlasnego bezposredniego obramowania dolnego)."""
        wynik = []
        for cell in row.cells:
            dolna = None
            tcPr = cell._tc.tcPr
            if tcPr is not None:
                tcBorders = tcPr.find(qn('w:tcBorders'))
                if tcBorders is not None:
                    el = tcBorders.find(qn('w:bottom'))
                    if el is not None:
                        dolna = deepcopy(el)
            wynik.append(dolna)
        return wynik

    def _ustaw_dolne_obramowanie(row, dolne_komorek):
        for cell, dolna in zip(row.cells, dolne_komorek):
            if dolna is None:
                continue
            tcPr = cell._tc.get_or_add_tcPr()
            tcBorders = tcPr.find(qn('w:tcBorders'))
            if tcBorders is None:
                tcBorders = OxmlElement('w:tcBorders')
                tcPr.insert_element_before(
                    tcBorders, 'w:shd', 'w:noWrap', 'w:tcMar', 'w:textDirection',
                    'w:tcFitText', 'w:vAlign', 'w:hideMark', 'w:headers',
                    'w:cellIns', 'w:cellDel', 'w:cellMerge', 'w:tcPrChange')
            istniejaca = tcBorders.find(qn('w:bottom'))
            if istniejaca is not None:
                tcBorders.remove(istniejaca)
            tcBorders.append(deepcopy(dolna))

    def _wyczysc_dolne_obramowanie(row):
        for cell in row.cells:
            tcPr = cell._tc.tcPr
            if tcPr is None:
                continue
            tcBorders = tcPr.find(qn('w:tcBorders'))
            if tcBorders is None:
                continue
            istniejaca = tcBorders.find(qn('w:bottom'))
            if istniejaca is not None:
                tcBorders.remove(istniejaca)

    # Dodaj brakujace wiersze (klonujac ostatni istniejacy wiersz placeholderow)
    if n > m_istniejace:
        wzorzec_przenumer_bazowy = lambda nr: re.compile(rf'_{nr}(_RH)?\]')
        ostatni_nr = numery[-1]
        ostatni_idx = wiersz_po_numerze[ostatni_nr]
        dolne_obramowanie_oryg = _pobierz_dolne_obramowanie(cal_table.rows[ostatni_idx])
        wiersze_do_oczyszczenia = []
        for k in range(m_istniejace, n):
            wiersze_do_oczyszczenia.append(ostatni_idx)
            src_tr = cal_table.rows[ostatni_idx]._tr
            new_tr = deepcopy(src_tr)
            cal_table._tbl.append(new_tr)
            new_row = cal_table.rows[-1]
            wzorzec_przenumer = wzorzec_przenumer_bazowy(ostatni_nr)
            for cell in new_row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        run.text = wzorzec_przenumer.sub(
                            lambda m: f"_{k + 1}{m.group(1) or ''}]", run.text)
            ostatni_idx = len(cal_table.rows) - 1
            ostatni_nr = k + 1
        # Ramka dolna sklonowala sie na kazdy nowy wiersz (i pozostala na
        # zrodlowym, ktory przestal byc ostatni) — usun ja wszedzie oprocz
        # faktycznie ostatniego wiersza, na ktorym przywracamy oryginalna wartosc.
        for idx in wiersze_do_oczyszczenia:
            _wyczysc_dolne_obramowanie(cal_table.rows[idx])
        _ustaw_dolne_obramowanie(cal_table.rows[-1], dolne_obramowanie_oryg)

    # Usun nadmiarowe wiersze placeholderow (gdy punktow jest mniej niz w szablonie).
    # Usuwamy od najwyzszego indeksu do najnizszego — usuniecie wiersza przesuwa
    # indeksy wszystkich pozniejszych wierszy o 1, wiec idac od konca unikamy
    # uzycia juz nieaktualnego (przestarzalego) indeksu.
    if n < m_istniejace:
        dolne_obramowanie_oryg = _pobierz_dolne_obramowanie(cal_table.rows[-1])
        indeksy_do_usuniecia = sorted((wiersz_po_numerze[nr] for nr in numery[n:]), reverse=True)
        for idx in indeksy_do_usuniecia:
            tr = cal_table.rows[idx]._tr
            tr.getparent().remove(tr)
        _ustaw_dolne_obramowanie(cal_table.rows[-1], dolne_obramowanie_oryg)

    def _fmt(v):
        if v is None:
            return ""
        if isinstance(v, float) and v == int(v):
            return str(int(v))
        return str(v).replace(".", ",")  # separator dziesiętny: przecinek (PL)

    for k, punkt in enumerate(punkty):
        idx = k + 1
        val_odn = _fmt(punkt.get("wartosc_odn"))
        val_zmi = _fmt(punkt.get("zmierzona"))
        val_pop = _fmt(punkt.get("poprawka"))
        val_nie = _fmt(punkt.get("niepewnosc"))
        val_odn_rh = _fmt(punkt.get("wartosc_odn_RH"))
        val_zmi_rh = _fmt(punkt.get("zmierzona_RH"))
        val_pop_rh = _fmt(punkt.get("poprawka_RH"))
        val_nie_rh = _fmt(punkt.get("niepewnosc_RH"))
        val_prad = _fmt(punkt.get("prad"))
        val_prad_rh = _fmt(punkt.get("prad_RH"))
        val_nie_prad = _fmt(punkt.get("niepewnosc_prad"))
        val_nie_prad_rh = _fmt(punkt.get("niepewnosc_prad_RH"))
        is_hist = _to_jest_powtorka_kolizji(punkt.get("nazwa"))
        # Probujemy obie wersje: z polskimi znakami i bez (ASCII), dla pewnosci
        for placeholder, wartosc in [
            (f"[wartość_odn_{idx}]", val_odn),
            (f"[wartosc_odn_{idx}]",  val_odn),
            (f"[zmierzona_{idx}]",    val_zmi),
            (f"[poprawka_{idx}]",     val_pop),
            (f"[niepewność_{idx}]",  val_nie),
            (f"[niepewnosc_{idx}]",   val_nie),
            (f"[wartość_odn_{idx}_RH]", val_odn_rh),
            (f"[wartosc_odn_{idx}_RH]",  val_odn_rh),
            (f"[zmierzona_{idx}_RH]",    val_zmi_rh),
            (f"[poprawka_{idx}_RH]",     val_pop_rh),
            (f"[niepewność_{idx}_RH]",  val_nie_rh),
            (f"[niepewnosc_{idx}_RH]",   val_nie_rh),
            (f"[prad_{idx}]",            val_prad),       # przetwornik: Itm / Utm
            (f"[prad_{idx}_RH]",         val_prad_rh),    # przetwornik: IRHm / URHm
            (f"[niepewnosc_prad_{idx}]",    val_nie_prad),     # przetwornik: Ut w mA / V
            (f"[niepewnosc_prad_{idx}_RH]", val_nie_prad_rh),  # przetwornik: URH w mA / V
        ]:
            # Dla punktu histerezy: wartość odn. RH dostaje 3 spacje + górny indeks " 1)"
            if is_hist and placeholder in (
                f"[wartość_odn_{idx}_RH]", f"[wartosc_odn_{idx}_RH]"
            ):
                _zastap_tekst_w_tabeli_z_sup_po(cal_table, placeholder, "   " + wartosc, " 1)")
            else:
                _zastap_tekst_w_tabeli(cal_table, placeholder, wartosc)


def generuj_nazwe_word(nr_sw, prefiks, rok):
    """Generuje nazwe pliku Word: '{nr_sw}_{prefiks}_LA_TH_{rok}.docx'"""
    return f"{nr_sw}_{prefiks}_LA_TH_{rok}.docx"


# PZ jako fallback danych przyrzadu (gdy Strona 2 pusta — np. protokol bez PZ-fill).
PZ_FOLDER_ARK = C.sciezka("CC_PZ_FOLDER", "PZ", FOLDER)
_PZ_CACHE = None

def _pz_mapa_arkusze():
    """Leniwie wczytuje mape PZ (po nr fabrycznym); cache na czas dzialania."""
    global _PZ_CACHE
    if _PZ_CACHE is None:
        _PZ_CACHE, _ = pz_dane.wczytaj_pz(PZ_FOLDER_ARK)
    return _PZ_CACHE


_PZ_PUNKTY_CACHE = None


def _pz_punkty_arkusze(zlecenia=None):
    """
    Leniwie wczytuje punkty ZAMOWIONE w PZ (wartosci nominalne, np. (25, 30));
    cache na czas dzialania. Sluza do nazywania zakladek arkusza obliczeniowego.

    `zlecenia` — numery zlecen protokolu (Strona 2 kol. O): tylko ich PZ, jak w kroku 2.
    Folder PZ zbiera PDF-y wielu zlecen; protokol 247 (SV-1962 ze zlecenia 242, nastawa
    22,9 / 81,5) dostal zakladke '23, 80' z PZ 244 zamiast '23, 85' z PZ 242. Gdy zaden
    PZ nie pasuje — wszystkie, jak dawniej.
    """
    global _PZ_PUNKTY_CACHE
    if not isinstance(_PZ_PUNKTY_CACHE, dict):
        _PZ_PUNKTY_CACHE = {}
    klucz = frozenset(zlecenia or ())
    if klucz not in _PZ_PUNKTY_CACHE:
        _PZ_PUNKTY_CACHE[klucz] = pz_dane.wczytaj_punkty(PZ_FOLDER_ARK, set(klucz) or None)
    return _PZ_PUNKTY_CACHE[klucz]


# Tolerancje dopasowania nastawy komory do punktu NOMINALNEGO z PZ
# (np. PZ '25 °C / 30 %' -> nastawa komory 25,0 / 28,0).
TOL_NAZWA_T  = 1.5    # [st.C]
TOL_NAZWA_RH = 4.0    # [%RH]


# Nazwy zakladek nadane wg punktow ZAMOWIONYCH w PZ — tylko dla nich nazwa jest
# nominalem punktu (np. w nocie o histerezie swiadectwa).
ZAKLADKI_Z_PZ = set()


def _dopasuj_nazwy_do_punktow(dane_zakladek, punkty):
    """
    Nazwa NOMINALNA z PZ dla kazdego bloku ('25, 30' dla nastawy 25 / 28) albo None.

    Dopasowanie jest PER BLOK — do kazdego bloku szukamy NAJBLIZSZEGO jeszcze nieuzytego
    punktu z PZ (w tolerancji TOL_NAZWA_T / TOL_NAZWA_RH).
    """
    nazwy, uzyte = [], set()
    for zd in dane_zakladek:
        nazwy.append(None)
        t_n, rh_n = zd.get("nast_t"), zd.get("nast_rh")
        if t_n is None or zd.get("bez_pomiarow"):
            continue
        najlepszy, najlepszy_dyst = None, None
        for idx, (t_pz, rh_pz) in enumerate(punkty):
            if idx in uzyte or t_pz is None:
                continue
            if abs(t_n - t_pz) > TOL_NAZWA_T:
                continue
            # punkt tylko-temperaturowy w PZ vs nastawa RH=0/'-' w protokole
            if rh_pz is None:
                if rh_n not in (None, 0.0):
                    continue
                dyst = abs(t_n - t_pz)
            else:
                if rh_n is None or abs(rh_n - rh_pz) > TOL_NAZWA_RH:
                    continue
                dyst = abs(t_n - t_pz) + abs(rh_n - rh_pz) / 10.0
            if najlepszy_dyst is None or dyst < najlepszy_dyst - 1e-9:
                najlepszy, najlepszy_dyst = idx, dyst
        if najlepszy is None:
            continue
        uzyte.add(najlepszy)
        t_pz, rh_pz = punkty[najlepszy]
        czesc_t  = _cell_to_sheet_name_part(t_pz)
        czesc_rh = _cell_to_sheet_name_part(rh_pz) if rh_pz is not None else "-"
        nazwy[-1] = f"{czesc_t}, {czesc_rh}"
    return nazwy


def _nazwy_zakladek_z_pz(dane_zakladek, zlecenia=None):
    """
    Podmienia nazwy zakladek na wartosci NOMINALNE z PZ ('25, 30' zamiast '25, 28').

    Nastawa komory bywa inna niz punkt zamowiony (25/28 zamiast 25/30, 24,9/48,5 zamiast
    25/50), a w dokumentach obowiazuje punkt z zamowienia.

    Liczby nie musza sie zgadzac: PZ obejmuje czesto wiecej punktow, niz odbyto w danym
    wsadzie komory (np. 13 zamowionych, 4 wykonane), a przyrzady z jednego PZ bywaja
    wzorcowane w kilku wsadach. Blok bez pasujacego punktu zachowuje nazwe z nastawy
    komory. `zlecenia` — patrz _pz_punkty_arkusze; kazda kopia dostaje potem nazwy wg
    punktow swojego przyrzadu (_nazwy_zakladek_przyrzadu).
    """
    punkty = _pz_punkty_arkusze(zlecenia)
    if not punkty or not dane_zakladek:
        return

    zmienione = 0
    for zd, nazwa in zip(dane_zakladek, _dopasuj_nazwy_do_punktow(dane_zakladek, punkty)):
        if nazwa:
            zd["nazwa"] = nazwa
            ZAKLADKI_Z_PZ.add(nazwa)
            zmienione += 1

    if zmienione:
        print(f"  Nazwy zakladek wg punktow z PZ ({zmienione}/{len(dane_zakladek)}): "
              + " | ".join(f"'{zd['nazwa']}'" for zd in dane_zakladek))
    else:
        _warn("Zadnego bloku protokolu nie udalo sie dopasowac do punktow z PZ — "
              "nazwy zakladek zostaja z nastaw komory.")


def _wariant_uzytkownik(nazwa_szablonu):
    """'... tylko temp.docx' -> '... tylko temp (uzytkownik).docx' (wariant z UZYTKOWNIKIEM)."""
    baza, ext = os.path.splitext(nazwa_szablonu)
    return f"{baza} (uzytkownik){ext}"


def _klucz_naturalny(tekst):
    """'U90337-9' < 'U90337-18' < 'U90337-100' — liczby porownywane jako liczby."""
    return [(0, int(c), "") if c.isdigit() else (1, 0, c.casefold())
            for c in re.findall(r'\d+|\D+', tekst)]


def numery_swiadectw(nr_ewid_kopii, nr_sw_poczatkowy, wg_ewid=False, nr_fabr_kopii=None):
    """
    Numer swiadectwa dla kazdej kopii (w kolejnosci kopii).
    wg_ewid=False: rosnaco wg nr fabrycznego (naturalnie: 9 < 10), gdy podano
                   nr_fabr_kopii; bez nich — w kolejnosci kopii.
    wg_ewid=True:  rosnaco wg nr ewidencyjnego (naturalnie: -18, -36, -41 ...);
                   kopie bez nr ewidencyjnego na koncu, wg nr fabrycznego.
    """
    n = len(nr_ewid_kopii)
    fabr = [str(f or "").strip() for f in (nr_fabr_kopii or [""] * n)]
    ewid = [str(e or "").strip() for e in nr_ewid_kopii] if wg_ewid else [""] * n
    kolejnosc = sorted(range(n), key=lambda j: (not ewid[j], _klucz_naturalny(ewid[j]),
                                                _klucz_naturalny(fabr[j]), j))
    numery = [0] * n
    for k, j in enumerate(kolejnosc):
        numery[j] = nr_sw_poczatkowy + k
    return numery


def _nr_ewid_kopii(rekord, nazwa_xlsx):
    """Nr ewidencyjny kopii: Strona 2 kol. F, a gdy pusta — z PZ (po nr fabrycznym)."""
    nr_ewid = _cell_to_str(rekord.get("F"))
    if nr_ewid:
        return nr_ewid
    _pzdev = _pz_mapa_arkusze().get(pz_dane.normalizuj_serial(_parsuj_nazwe_pliku(nazwa_xlsx)[2]))
    return (_pzdev.nr_ewid if _pzdev else "") or ""


def utworz_kopie_word(folder, szablon_word_tylko_temp, szablon_word_z_rh, szablon_word_mieszany, dane_s2, kopie_excel,
                      dane_zakladek, dane_kalibracji, nr_sw_poczatkowy,
                      dane_zakladek_per_kopia=None, klasa_wilg_per_kopia=None,
                      warunki_per_kopia=None, wg_ewid=False, folder_wyj=None):
    """
    Dla kazdej kopii Excel tworzy kopie dokumentu Word i wypelnia placeholdery:
      [data]             aktualna data ('DD miesiaca YYYY r.')
      [nr_sw]            numer swiadectwa (nr_sw_poczatkowy + j; przy wg_ewid —
                         kolejnosc wg nr ewidencyjnego, patrz numery_swiadectw)
      [nr_zl]            nr zamowienia (z rekordu Strona 2 kol. D → E6 kopii)
      [nr_fabr]          nr fabryczny  (z nazwy pliku → G6 kopii)
      [nr_ewid]          nr ewidencyjny (z rekordu Strona 2 kol. F)
      [wytworca]         wytworca      (z rekordu Strona 2 kol. B → E5 kopii)
      [typ]              typ/model     (segment po roku w nazwie pliku)
      [data_wzorcowania] daty pomiaru  (K4_val zakładek, sformatowane)
      [Podpis]           PODPISUJACY_2
      tabela/e kalibracyjna/e: per zakladka robocza, z D246:G246 (punkty bez
        wilgotnosci) i/lub D239:K239 (punkty z wilgotnoscia) — patrz
        '_uzupelnij_tabele_kalibracji'.
    Szablon Word jest wybierany per kopia wg klasa_wilg_per_kopia[j]:
      "brak"     -> szablon_word_tylko_temp (zadna zakladka nie ma wilgotnosci)
      "pelna"    -> szablon_word_z_rh       (wszystkie zakladki maja wilgotnosc)
      "mieszana" -> szablon_word_mieszany   (czesc zakladek ma wilgotnosc, czesc nie —
                    szablon z dwiema niezaleznymi tabelami kalibracyjnymi)
    Zwraca liste nazw utworzonych plikow Word.
    """
    if not _DOCX_OK:
        print("  [BLAD] Brak biblioteki 'python-docx'. Zainstaluj: pip install python-docx")
        return []

    n = len(kopie_excel)
    nazwy_word = []

    dzis = datetime.datetime.now()
    data_str = _formatuj_date(dzis)

    pary = list(zip(dane_s2, kopie_excel))
    numery_sw = numery_swiadectw(
        [_nr_ewid_kopii(r, x) for r, x in pary], nr_sw_poczatkowy, wg_ewid,
        [_parsuj_nazwe_pliku(x)[2] or _cell_to_str(r.get("E")) for r, x in pary])
    print("  [Word] Numery swiadectw rosnaco wg nr "
          + ("ewidencyjnego." if wg_ewid else "fabrycznego."))

    for j, (rekord, nowa_nazwa_xlsx) in enumerate(pary):
        nr_sw = numery_sw[j]
        # Wyswietlacz + wyjscie: swiadectwo jak termohigrometru (wyniki z wyswietlacza,
        # wiersze 239/246) — K10 'TH/Przetwornik', nie 'Przetwornik'.
        _przetw = None if rekord.get("POLACZONY") else rekord.get("PRZETWORNIK")
        prefiks, rok, nr_fab, typ = _parsuj_nazwe_pliku(nowa_nazwa_xlsx)

        # Dane przyrzadu z PZ (po nr fabrycznym): fallback pol Strony 2 + ew. UZYTKOWNIK.
        _pzdev = _pz_mapa_arkusze().get(pz_dane.normalizuj_serial(nr_fab))
        uzytkownik_v = (_pzdev.uzytkownik if _pzdev else "") or ""
        # Blok adresowy ZLECENIODAWCY z PZ (nazwa + ulica + kod/miasto), wieloliniowy.
        zleceniodawca_v = (getattr(_pzdev, "zleceniodawca", "") if _pzdev else "") or ""
        # Wytworca / typ / numery: z PZ, gdy przyrzad tam jest (Strona 2 bywa wpisywana
        # recznie z bledami) — patrz dane_przyrzadu_do_swiadectwa.
        _dane = dane_przyrzadu_do_swiadectwa(rekord, nr_fab)
        wytworca_v, typ_v, nr_ewid_v = _dane["wytworca"], _dane["typ"], _dane["nr_ewid"]
        nr_fab_sw = _dane["nr_fabr"]
        for _pole, _s2, _pz in _dane["roznice"]:
            print(f"  [Word] '{nowa_nazwa_xlsx}': {_pole} ze Strony 2 '{_s2 or '-'}' -> z PZ "
                  f"'{_pz or '(brak)'}'.")
        if _pzdev is None and _dane["zrodlo"] == "PZ":
            _pzdev = next((p for p in (_pz_mapa_arkusze().get(pz_dane.normalizuj_serial(n))
                                       for n in (nr_ewid_v, nr_fab_sw) if n) if p), None)
            uzytkownik_v = (_pzdev.uzytkownik if _pzdev else "") or ""
            zleceniodawca_v = (getattr(_pzdev, "zleceniodawca", "") if _pzdev else "") or ""

        klasa = klasa_wilg_per_kopia[j] if klasa_wilg_per_kopia and j < len(klasa_wilg_per_kopia) else "brak"
        if _przetw:
            szablon_word = szablon_word_przetwornika(_przetw, klasa)
            print(f"  [Word] '{nowa_nazwa_xlsx}': przetwornik -> szablon '{szablon_word}'.")
        elif klasa == "mieszana":
            szablon_word = szablon_word_mieszany or szablon_word_z_rh or szablon_word_tylko_temp
        elif klasa == "pelna":
            szablon_word = szablon_word_z_rh or szablon_word_tylko_temp
        else:
            szablon_word = szablon_word_tylko_temp or szablon_word_z_rh
        # Wyswietlacz + wyjscie: wlasne swiadectwo z tabelami jak sekcje 'Wynikow'.
        _sekcje_th = None
        if rekord.get("POLACZONY"):
            _sekcje_th = TABELE_WYNIKOW_POLACZONYCH.get(os.path.basename(nowa_nazwa_xlsx).lower())
            if not os.path.exists(os.path.join(folder, SZABLON_WORD_TH_PRZETW)):
                _warn(f"Brak szablonu '{SZABLON_WORD_TH_PRZETW}' — '{nowa_nazwa_xlsx}' dostaje "
                      f"swiadectwo termohigrometru (bez wynikow wyjscia).")
                _sekcje_th = None
            elif _sekcje_th is None:
                _warn(f"'{nowa_nazwa_xlsx}': nie odczytano 'Wynikow' (wyswietlacz + wyjscie) — "
                      f"swiadectwo termohigrometru (bez wynikow wyjscia).")
            else:
                szablon_word = SZABLON_WORD_TH_PRZETW
                print(f"  [Word] '{nowa_nazwa_xlsx}': wyswietlacz + wyjscie -> szablon "
                      f"'{szablon_word}'.")
        if not szablon_word:
            print(f"  [UWAGA] Brak skonfigurowanego szablonu Word dla kopii '{nowa_nazwa_xlsx}' — pomijam.")
            continue

        # Gdy PZ zawiera UZYTKOWNIKA — uzyj wariantu szablonu '(uzytkownik)', jesli istnieje.
        if uzytkownik_v and _sekcje_th is None:
            wariant = _wariant_uzytkownik(szablon_word)
            if os.path.exists(os.path.join(folder, wariant)):
                szablon_word = wariant
                print(f"  [Word] Kopia '{nowa_nazwa_xlsx}': UZYTKOWNIK obecny -> szablon '{wariant}'.")
            else:
                print(f"  [UWAGA] Brak szablonu '{wariant}' — uzywam standardowego (bez uzytkownika).")

        szablon_path = os.path.join(folder, szablon_word)
        if not os.path.exists(szablon_path):
            print(f"  [UWAGA] Plik szablonu Word nie istnieje: {szablon_word} — pomijam kopie '{nowa_nazwa_xlsx}'.")
            continue

        nowa_nazwa_docx = generuj_nazwe_word(nr_sw, prefiks, rok)
        sciezka_docx = os.path.join(folder_wyj or folder, nowa_nazwa_docx)   # krok 5: obok arkuszy

        if dane_zakladek_per_kopia is not None and j < len(dane_zakladek_per_kopia):
            zakladki_do_daty = dane_zakladek_per_kopia[j]
        else:
            zakladki_do_daty = dane_zakladek
        daty_k4 = [zd.get("K4_val") for zd in zakladki_do_daty]
        # Punkt domierzony recznie: data z jego zakladki (w protokole jej nie ma).
        _domierzone = {nazwa for nazwa, zd in zip(_unikalne_nazwy_zakladek(zakladki_do_daty), zakladki_do_daty)
                       if zd.get("bez_pomiarow")}
        daty_k4 += [p.get("K4_zakladki") for p in (dane_kalibracji[j] if j < len(dane_kalibracji) else [])
                    if p.get("nazwa") in _domierzone]
        data_wzorcowania = _formatuj_daty_wzorcowania(daty_k4)

        # Kopia zapasowa POPRZEDNIEGO swiadectwa — przed nadpisaniem go szablonem
        # (wczesniej robiona po skopiowaniu, wiec zachowywala pusty szablon).
        cc_kopia.kopia_przed_nadpisaniem(sciezka_docx)
        shutil.copy2(szablon_path, sciezka_docx)
        doc = DocxDocument(sciezka_docx)

        # Brak nr ewidencyjnego (pusty albo '-' ze Strony 2): caly fragment
        # ', nr ewid.: [nr_ewid]' znika, jak [nr_ewid_tekst] w szablonach przetwornikow.
        if _bez_nr_ewid(nr_ewid_v):
            for fragment in _FRAGMENTY_NR_EWID:
                _zastap_tekst_w_dok(doc, fragment, "")
        # Przyrzad bez nr fabrycznego (wg PZ): bez fragmentu ', nr fabr.: [nr_fabr]'.
        if _bez_nr_ewid(nr_fab_sw):
            for fragment in _FRAGMENTY_NR_FABR:
                _zastap_tekst_w_dok(doc, fragment, "")

        for placeholder, wartosc in {
            "[data]":             data_str,
            "[nr_sw]":            str(nr_sw),
            "[nr_zl]":            prefiks,          # prefiks z nazwy pliku (przed _LA_TH_)
            "[nr_fabr]":          nr_fab_sw,        # PZ (lub nazwa kopii / Strona 2)
            "[nr_ewid]":          nr_ewid_v,        # PZ (lub Strona 2 kol. F)
            "[wytworca]":         wytworca_v,       # PZ (lub Strona 2 kol. B)
            "[typ]":              typ_v,            # PZ (lub Strona 2 kol. D)
            "[data_wzorcowania]": data_wzorcowania,
            "[użytkownik]":       uzytkownik_v,     # blok adresowy z PZ (tylko szablon uzytkownika)
            "[zleceniodawca]":    zleceniodawca_v,  # blok adresowy ZLECENIODAWCY z PZ
            "[Podpis]":           PODPISUJACY_2,
            **({**placeholdery_przetwornika(rekord),
                "[zasilanie]": placeholdery_przetwornika(rekord)["[zasilanie]"]
                or "Uz = (UZUPEŁNIJ) V DC."} if _przetw else {}),
            **(placeholdery_th_przetw(rekord, data_str, data_wzorcowania,
                                      getattr(_pzdev, "rok_produkcji", "") if _pzdev else "")
               if _sekcje_th is not None else {}),
        }.items():
            _zastap_tekst_w_dok(doc, placeholder, wartosc)
        if _przetw and not placeholdery_przetwornika(rekord)["[zasilanie]"]:
            _warn(f"'{nowa_nazwa_xlsx}': brak napiecia zasilania (Uz) w Uwagach Strony 2 — "
                  f"w swiadectwie wpisano 'Uz = (UZUPEŁNIJ) V DC.', popraw recznie.")

        punkty = dane_kalibracji[j] if j < len(dane_kalibracji) else []
        if _sekcje_th is not None:
            _wypelnij_swiadectwo_th_przetw(doc, _sekcje_th)
            if not (getattr(_pzdev, "rok_produkcji", "") if _pzdev else ""):
                _warn(f"'{nowa_nazwa_docx}': brak roku produkcji w PZ — w swiadectwie "
                      f"'(UZUPEŁNIJ)', popraw recznie.")
        else:
            _uzupelnij_tabele_kalibracji(doc, punkty)
            _zastap_histereza_w_dok(doc, punkty)

        zakresy = warunki_per_kopia[j] if warunki_per_kopia and j < len(warunki_per_kopia) else None
        if zakresy is None:
            zakresy = {}
        # Temperatura otoczenia z jednym miejscem po przecinku, wilgotnosc —
        # w pelnych procentach (bez ',0').
        for placeholder, klucz, miejsca in [
            ("[temp_min]", "temp_min", 1),
            ("[temp_max]", "temp_max", 1),
            ("[wilg_min]", "wilg_min", 0),
            ("[wilg_max]", "wilg_max", 0),
        ]:
            _zastap_tekst_w_dok(doc, placeholder,
                                _formatuj_zakres_srodowiskowy(zakresy.get(klucz), miejsca))

        doc.save(sciezka_docx)
        nazwy_word.append(nowa_nazwa_docx)
        print(f"  [Word {j + 1:>{len(str(n))}}/{n}] {nowa_nazwa_docx}")

    return nazwy_word


# =============================================================================
# ZARZĄDZANIE ZAKŁADKAMI I WYPEŁNIANIE KOMÓREK
# =============================================================================

def _dopasuj_liczbe_zakładek(wb, working, n, ark_wyniki, first_ws_name):
    """
    Usuwa nadmiarowe zakładki robocze (od końca) lub dodaje kopie
    pierwszej zakładki roboczej gdy brakuje.
    Zwraca zaktualizowaną listę nazw zakładek roboczych.
    """
    if len(working) > n:
        # Usuń nadmiarowe od końca listy
        for ws_name in working[n:]:
            del wb[ws_name]
        working = working[:n]

    elif len(working) < n:
        # Dodaj kopie pierwszej zakładki roboczej
        first_ws = wb[first_ws_name]
        for _ in range(n - len(working)):
            new_ws = wb.copy_worksheet(first_ws)
            # Przesuń nową zakładkę o jedną pozycję w lewo (tuż przed Wyniki)
            if ark_wyniki in wb.sheetnames:
                wb.move_sheet(new_ws.title, offset=-1)
            working.append(new_ws.title)

    return working


def dostosuj_zakladki_i_wypelnij(sciezka_pliku, dane_zakladek, dane_ef_kopia, ark_wyniki):
    """
    Otwiera skopiowany plik xlsx i:
      1. Dopasowuje liczbę zakładek roboczych do len(dane_zakladek).
      2. Zmienia nazwy zakładek roboczych zgodnie z dane_zakladek[i]["nazwa"].
      3. Wypełnia w każdej zakładce roboczej:
           C15:C19 ← dane_zakladek[i]["L_dane"]
           D15:D19 ← dane_zakladek[i]["M_dane"]
           E15:E19 ← dane_ef_kopia[i]["E_dane"]
           F15:F19 ← dane_ef_kopia[i]["F_dane"]
      4. Zapisuje plik (jedno wb.save() na końcu).
    Zakładka ARKUSZ_WYNIKI ("Wyniki") nie jest nigdy modyfikowana.
    """
    wb = openpyxl.load_workbook(sciezka_pliku, keep_links=False)

    wyniki_ok = ark_wyniki in wb.sheetnames
    if not wyniki_ok:
        print(f"  [OSTRZEŻENIE] Brak zakładki '{ark_wyniki}' w pliku.")

    # Pobierz zakładki robocze (wszystkie poza chronioną)
    working = [s for s in wb.sheetnames if s != ark_wyniki]

    if not working:
        print(f"  [BŁĄD] Brak zakładek roboczych — pomijam plik.")
        wb.close()
        return

    if not dane_zakladek:
        print(f"  [OSTRZEŻENIE] Brak definicji zakładek — pomijam modyfikację zakładek.")
        wb.close()
        return

    N = len(dane_zakladek)
    first_ws_name = working[0]

    # --- Etap 2: dopasuj liczbę zakładek roboczych ---
    working = _dopasuj_liczbe_zakładek(wb, working, N, ark_wyniki, first_ws_name)

    # Odśwież listę po zmianach struktury
    working = [s for s in wb.sheetnames if s != ark_wyniki]

    # --- Etap 2: zmień nazwy przez tymczasowe (unika konfliktów między starymi a nowymi) ---
    for i, ws_name in enumerate(working):
        wb[ws_name].title = f"__tmp_{i}__"

    docelowe_nazwy = _unikalne_nazwy_zakladek(dane_zakladek)
    working_tmp = [s for s in wb.sheetnames if s != ark_wyniki]
    for i, ws_name in enumerate(working_tmp):
        wb[ws_name].title = docelowe_nazwy[i]

    # --- Etap 3 & 4: wypełnij komórki w każdej zakładce roboczej ---
    working_final = [s for s in wb.sheetnames if s != ark_wyniki]

    ADRESY_C = ["C15", "C16", "C17", "C18", "C19"]
    ADRESY_D = ["D15", "D16", "D17", "D18", "D19"]
    ADRESY_E = ["E15", "E16", "E17", "E18", "E19"]
    ADRESY_F = ["F15", "F16", "F17", "F18", "F19"]

    for i, ws_name in enumerate(working_final):
        ws = wb[ws_name]
        zd = dane_zakladek[i]
        ef = dane_ef_kopia[i] if i < len(dane_ef_kopia) else None

        # C15:C19 ← domyslnie L_dane; dla CC-04 per-kopia C_dane.
        for offset, addr in enumerate(ADRESY_C):
            val = None
            if isinstance(ef, dict) and "C_dane" in ef:
                c_dane = ef.get("C_dane")
                if isinstance(c_dane, list) and offset < len(c_dane):
                    val = c_dane[offset]
            elif val is None:
                val = zd["L_dane"][offset]
            if val is not None:
                ws[addr] = val

        # D15:D19 ← domyslnie M_dane; dla CC-04 per-kopia D_dane.
        for offset, addr in enumerate(ADRESY_D):
            val = None
            if isinstance(ef, dict) and "D_dane" in ef:
                d_dane = ef.get("D_dane")
                if isinstance(d_dane, list) and offset < len(d_dane):
                    val = d_dane[offset]
            elif val is None:
                val = zd["M_dane"][offset]
            if val is not None:
                ws[addr] = val

        # E15:E19 i F15:F19 ← dane zależne od numeru kopii
        if isinstance(ef, dict):
            for offset, addr in enumerate(ADRESY_E):
                val = ef.get("E_dane", [None] * len(ADRESY_E))[offset]
                if val is not None:
                    ws[addr] = val
            for offset, addr in enumerate(ADRESY_F):
                val = ef.get("F_dane", [None] * len(ADRESY_F))[offset]
                if val is not None:
                    ws[addr] = val

    wb.save(sciezka_pliku)


# =============================================================================
# ZAPIS DO KOPII PRZEZ XLWINGS (COM Excel) — zachowuje formuly
# =============================================================================

_COLS_BI = ["B", "C", "D", "E", "F", "G", "H", "I"]
_COLS_OR = ["O", "P", "Q", "R"]

# 'Wyniki' w szablonie PRZETWORNIKA (cc_szablon_przetwornika): tabele z blokow
# 'Wyniki do umieszczenia na swiadectwie' zakladek — 253 (t + RH, B:M),
# 260 (t, O:T), 267 (RH, V:AB). Krok 3 zostawia te, ktore pasuja do przetwornika.


def _uklad_wynikow(ws_w):
    """
    Tabele arkusza 'Wyniki': lista {'nazwa', 'kolumny', 'komorki', 'rodzaj'}
    ('rh' — tylko punkty z wilgotnoscia; 't' — reprezentant na temperature).
      termohigrometr — bi: B:I z wiersza 239, or: O:R z 246, histereza z E219,
      przetwornik    — tabele z cc_szablon_przetwornika.TABELE (253/260/267).
    """
    import cc_szablon_przetwornika as SZ

    def f(adres):
        try:
            return str(ws_w.range(adres).formula or "")
        except Exception:
            return ""
    # Wyswietlacz + wyjscie: sekcje z wierszy 239/246, 253/260, 274/279 jedna pod druga.
    try:
        _sekcje = _sekcje_wynikow(ws_w.range(ZAKRES_WYNIKOW_POLACZONYCH).formula)
    except Exception:
        _sekcje = []
    if len(_sekcje) >= 2:
        return {"przetwornik": False, "polaczony": True, "histereza": "E219",
                "sekcje": _sekcje, "tabele": []}
    # Szablon przetwornika RH: jedna tabela B:L z wiersza 253, kolumny t to '-'.
    if (re.search(r"!\$?D\$?253\b", f("B4")) and re.search(r"!\$?N\$?253\b", f("K4"))
            and f("D4").strip() == "-"):
        return {"przetwornik": True, "szablon_rh": True, "histereza": "I253", "tabele": [
            {"nazwa": "rh253", "kolumny": [k for k, _z in SZ.KOLUMNY_RH], "rodzaj": "rh",
             "komorki": [z for _k, z in SZ.KOLUMNY_RH]}]}
    if any(re.search(rf"!\$?D\$?{t['wiersz']}\b", f(f"{t['wyniki'][0]}4")) for t in SZ.TABELE):
        return {"przetwornik": True, "histereza": SZ.HISTEREZA["th"],
                "tabele": [{"nazwa": t["nazwa"], "kolumny": t["wyniki"], "rodzaj": t["rodzaj"],
                            "komorki": [f"{k}{t['wiersz']}" for k in t["zrodlo"]]}
                           for t in SZ.TABELE]}
    return {"przetwornik": False, "histereza": "E219", "tabele": [
        {"nazwa": "bi", "kolumny": _COLS_BI, "rodzaj": "rh",
         "komorki": ["D239", "E239", "F239", "G239", "H239", "I239", "J239", "K239"]},
        {"nazwa": "or", "kolumny": _COLS_OR, "rodzaj": "t",
         "komorki": ["D246", "E246", "F246", "G246"]}]}


def tabele_przetwornika(przetw):
    """
    Tabele 'Wynikow' dla przetwornika: t + RH -> {'th','t'}; RH -> {'th'} (z '-'
    w kolumnach temperatury, jak w recznie przygotowanych wynikach); t -> {'t'}.
    """
    ma_t = przetw.get("K15") not in (None, "", "-")
    ma_rh = przetw.get("K16") not in (None, "", "-")
    if ma_t and ma_rh:
        return {"th", "t"}
    return {"th"} if ma_rh else {"t"}


def _kreski_temperatury(ws_w, ostatni_wiersz):
    """
    Przetwornik tylko RH w tabeli 253: Itm, tm, Δt -> '-'; Ut (mA i °C) -> jedna
    scalona kolumna z '-' (jak 'Ut' w wynikach 263051).
    """
    import cc_szablon_przetwornika as SZ
    j, k = SZ.KOLUMNY_UT_TABELI_TH
    rng = ws_w.range(f"{j}3:{k}3")
    rng.api.UnMerge()
    ws_w.range(f"{k}3").clear_contents()
    rng.api.Merge()
    ws_w.range(f"{j}3").value = "°C"
    for r in range(4, ostatni_wiersz + 1):
        if ws_w.range(f"B{r}").formula in (None, ""):
            continue
        for kol in SZ.KOLUMNY_T_TABELI_TH:
            ws_w.range(f"{kol}{r}").value = "-"
        ws_w.range(f"{j}{r}:{k}{r}").clear_contents()
        ws_w.range(f"{j}{r}:{k}{r}").api.Merge()
        ws_w.range(f"{j}{r}").value = "-"


def klucz_histerezy(aktywne):
    """Komorka zakladki dla histerezy: RHm (I253 / G267), przetwornik t — tm (F260)."""
    import cc_szablon_przetwornika as SZ
    if not aktywne:
        return None
    for n in ("th", "t"):
        if n in aktywne:
            return SZ.HISTEREZA[n]


def _czytaj_wiersz_formul(ws_w, r, kolumny):
    return [ws_w.range(f"{c}{r}").formula for c in kolumny]


def _zapisz_wiersz_formul(ws_w, r, kolumny, formuly):
    for c, f in zip(kolumny, formuly):
        if f:
            ws_w.range(f"{c}{r}").formula = f
        else:
            ws_w.range(f"{c}{r}").clear_contents()


def _usun_tabele(ws_w, kolumny, do_wiersza):
    """Tabela 'Wynikow' niepotrzebna dla tego przyrzadu — usuwana razem z ramkami."""
    rng = ws_w.range(f"{kolumny[0]}1:{kolumny[-1]}{do_wiersza}")
    try:
        rng.api.UnMerge()
    except Exception:
        pass
    rng.api.Clear()


def _wyczysc_wiersz(ws_w, r, kolumny):
    if kolumny:
        ws_w.range(f"{kolumny[0]}{r}:{kolumny[-1]}{r}").clear_contents()


_WZORZEC_ARKUSZA_W_FORMULE = re.compile(r"^=(?:'([^']+)'|([^!'][^!]*))!")


def _arkusz_z_formuly(formula_text):
    if not isinstance(formula_text, str):
        return None
    m = _WZORZEC_ARKUSZA_W_FORMULE.match(formula_text)
    if not m:
        return None
    return m.group(1) or m.group(2)


def _podmien_arkusz_w_formule(formula_text, nowa_nazwa):
    if not isinstance(formula_text, str):
        return formula_text
    nazwa_escaped = nowa_nazwa.replace("'", "''")
    return _WZORZEC_ARKUSZA_W_FORMULE.sub(f"='{nazwa_escaped}'!", formula_text, count=1)


def _brak_wartosci(v):
    """True gdy wartość jest pusta (None lub pusty string)."""
    return v is None or (isinstance(v, str) and v.strip() == "")


_WZORZEC_POWTORKI_NAZWY = re.compile(r'\s\(\d+\)$')


def _to_jest_powtorka_kolizji(nazwa):
    """
    True, gdy nazwa zakladki ma sufiks ' (N)' dodany przez _unikalne_nazwy_zakladek
    z powodu kolizji nazw — co w praktyce oznacza powtorzony pomiar histerezy
    (ten sam nominalny punkt temp/RH zmierzony drugi raz).
    """
    return bool(nazwa) and bool(_WZORZEC_POWTORKI_NAZWY.search(nazwa))


def _t_z_nazwy_zakladki(nazwa):
    """
    NOMINALNA temperatura z nazwy zakladki 'temp, rh': '70, -' -> 70.0,
    '-10.3, -' -> -10.3, '25, 51 (2)' -> 25.0. None, gdy nie da sie sparsowac.
    """
    if not nazwa:
        return None
    baza = _WZORZEC_POWTORKI_NAZWY.sub('', str(nazwa)).strip()
    try:
        return float(baza.split(',')[0].strip().replace(',', '.'))
    except ValueError:
        return None


def _rh_z_nazwy_zakladki(nazwa):
    """
    Parsuje NOMINALNA wilgotnosc z nazwy zakladki 'temp, rh' (np. '25, 51' -> 51.0,
    '10, 52 (2)' -> 52.0). Zwraca None gdy brak RH ('5, -') lub nie da sie sparsowac.
    Nazwa zakladki to najpewniejsze zrodlo nominalu RH — komorki F15:F19 (odczyt
    wilgotnosci) bywaja puste w zapisanych kopiach, wiec nie nadaja sie do wyboru
    reprezentanta 'najblizszego 50%'.
    """
    if not nazwa:
        return None
    baza = _WZORZEC_POWTORKI_NAZWY.sub('', str(nazwa)).strip()   # usun sufiks ' (N)'
    czesci = baza.split(',')
    if len(czesci) < 2:
        return None
    try:
        return float(czesci[1].strip().replace(',', '.'))
    except ValueError:
        return None


def _wybierz_reprezentantow_temp(wpisy, tol_temp=1.0):
    """
    wpisy: lista (temp_zaokr, rh_lub_None, czy_powtorka, payload).

    Laczymy TYLKO zakladki Z WILGOTNOSCIA (wzorcowanie RH): kilka zakladek o tej samej
    (zblizonej, <= tol_temp °C) temperaturze, ale roznej wilgotnosci, to jeden punkt
    temperaturowy → jeden reprezentant (do tabel 'tylko temperatura': Excel O1:R9,
    Word bez kolumn RH). Z grupy preferowane sa zakladki bez sufiksu powtorki ' (N)',
    a z nich ta o wilgotnosci NAJBLIZSZEJ 50%.

    Zakladki BEZ wilgotnosci ('-', czyli wzorcowanie samej temperatury) to ODDZIELNE
    punkty i NIGDY nie sa laczone — kazda dostaje wlasny wiersz. Bez tego sasiednie
    punkty temp co ~1-2 °C (np. 41,6 i 42,3 -> zaokr. 42 i 42) bledy sie sklejaly i
    czesc punktow ginela w arkuszu Wyniki.
    Zwraca liste wybranych 'payload' (bez okreslonej kolejnosci).
    """
    # Klastrowanie po temperaturze z tolerancja (kotwica = najnizsza temp w grupie).
    # Grupa moze "wchlaniac" kolejne wpisy TYLKO gdy i ona, i nowy wpis maja wilgotnosc.
    posortowane = sorted(wpisy, key=lambda x: x[0])
    grupy = []   # lista [kotwica_temp, [wpisy...], czy_grupa_z_wilgotnoscia]
    for wp in posortowane:
        ma_rh = wp[1] is not None
        if (grupy and ma_rh and grupy[-1][2]
                and abs(wp[0] - grupy[-1][0]) <= tol_temp):
            grupy[-1][1].append(wp)
        else:
            grupy.append([wp[0], [wp], ma_rh])

    wynik = []
    for _kotwica, grupa, _hum in grupy:
        kandydaci = [(rh, powtorka, payload) for (_t, rh, powtorka, payload) in grupa]
        bez_powtorki = [k for k in kandydaci if not k[1]]
        pool = bez_powtorki if bez_powtorki else kandydaci
        z_rh = [k for k in pool if k[0] is not None]
        wybrany = min(z_rh, key=lambda k: abs(k[0] - 50)) if z_rh else pool[0]
        wynik.append(wybrany[2])
    return wynik


_RE_KOMORKA_HISTEREZY = re.compile(r"!\$?(?:E\$?219|I\$?253|G\$?267|F\$?260)\b")


def _znajdz_komorke_histerezy(ws_w, extra_rows=0):
    """
    Znajduje komorke z formula histerezy w arkuszu Wyniki (kolumna J, jedyna z 'E219').
    W szablonie jest to J23, ale tabela Wyniki moze dodac wiersze (>6 zakladek), przez
    co formula zjezdza w dol o `extra_rows` (np. do J26). Najpierw celujemy w
    J(23+extra_rows), a gdy tam nie ma formuly — skanujemy kolumne J.
    Zwraca (obiekt_komorki, tekst_formuly) albo (None, None).
    """
    r0 = 23 + int(extra_rows or 0)
    try:
        f = ws_w.range(f"J{r0}").formula
        if isinstance(f, str) and _RE_KOMORKA_HISTEREZY.search(f):
            return ws_w.range(f"J{r0}"), f
    except Exception:
        pass
    try:
        kol = ws_w.range("J1:J400").formula
    except Exception:
        return None, None
    for idx, val in enumerate(kol, start=1):
        f = val[0] if isinstance(val, (list, tuple)) else val
        if isinstance(f, str) and f.startswith("=") and _RE_KOMORKA_HISTEREZY.search(f):
            return ws_w.range(f"J{idx}"), f
    return None, None


def _aktualizuj_formule_histerezy(ws_w, working_final, extra_rows=0, klucz=None):
    """
    Ustawia komorke histerezy w arkuszu Wyniki (kolumna J; w szablonie J23,
    po dodaniu wierszy tabeli przesunieta o `extra_rows`).

    Regula:
      • jest punkt histerezy (arkusz z sufiksem ' (N)', np. '20, 44 (2)') →
        wpisujemy formule =ABS(VALUE('<baza>'!E219)-VALUE('<baza> (2)'!E219))
        (baza = nazwa arkusza bez ' (N)', np. '20, 44'); Excel pokaze ja jako
        MODUŁ.LICZBY(WARTOŚĆ(...)-WARTOŚĆ(...)) w polskim interfejsie;
      • brak powtorki (2) → w komorce wpisujemy liczbe 1 (zamiast formuly).
    """
    cell, _ = _znajdz_komorke_histerezy(ws_w, extra_rows)
    if cell is None:
        print("  [Wyniki] Nie znaleziono komorki formuly histerezy (J*, E219) — pomijam.")
        return

    rep = next((s for s in working_final if _to_jest_powtorka_kolizji(s)), None)
    if rep is None:
        try:
            cell.value = 1
            print(f"  [Wyniki] Histereza {cell.address}: brak punktu (2) → wpisano 1")
        except Exception as e:
            print(f"  [Wyniki] Nie udalo sie wpisac 1 do {cell.address}: {e}")
        return

    base = _WZORZEC_POWTORKI_NAZWY.sub('', rep).strip()
    k = klucz or _uklad_wynikow(ws_w)["histereza"]   # E219 termohigrometr / I253, G267, F260
    nowa = f"=ABS(VALUE('{base}'!{k})-VALUE('{rep}'!{k}))"
    try:
        cell.formula = nowa
        print(f"  [Wyniki] Histereza {cell.address}: '{base}' / '{rep}'")
    except Exception as e:
        print(f"  [Wyniki] Nie udalo sie zapisac formuly histerezy: {e}")


def _uporzadkuj_tabele_wyniki(app, ws_w, working_final, aktywne=None):
    """
    Porzadkuje dwie tabele wynikowe w arkuszu Wyniki: B1:I9 (temp+wilgotnosc)
    i O1:R9 (tylko temp). Usuwa/czysci wiersze z #REF!, sortuje rosnaco po
    temperaturze (kol. B) z tiebreakiem po wilgotnosci (kol. C, nizsza = "wyzsza",
    wiec umieszczana nizej), dodaje wiersze pod tabela gdy len(working_final) > 6
    (klonujac formuly wzorcowego wiersza i podmieniajac nazwe arkusza). Nie zmienia
    formul w obrebie wiersza — tylko przenosi cale wiersze.

    Tabela B1:I9 (z wilgotnoscia) zawiera WYLACZNIE zakladki, ktore faktycznie
    posiadaja wilgotnosc (kol. C — wartosc odniesienia RH — daje liczbe, nie blad
    formuly); zakladki bez wilgotnosci sa z niej wykluczone (kolumny czyszczone).
    Tabela O1:R9 (tylko temp) zawiera WSZYSTKIE zakladki, ale zdeduplikowane po
    zaokraglonej temperaturze: gdy kilka zakladek dzieli ta sama temperature
    (rozne cele wilgotnosci przy wzorcowaniu RH), wybierany jest jeden reprezentant
    — patrz _wybierz_reprezentantow_temp.
    Zwraca liczbe dodanych wierszy (przesuniecie dla F24/C28/C32/E28/E32).
    """
    FIRST_ROW = 4
    LAST_ROW_DEFAULT = 9
    last_row = LAST_ROW_DEFAULT
    uklad = _uklad_wynikow(ws_w)
    # Przetwornik: zostaja tylko tabele dla jego wyjsc (aktywne), reszta znika.
    tabele = [t for t in uklad["tabele"] if aktywne is None or t["nazwa"] in aktywne]
    for t in uklad["tabele"]:
        if t not in tabele:
            _usun_tabele(ws_w, t["kolumny"], LAST_ROW_DEFAULT)
    if not tabele:
        return 0

    def _arkusz_wiersza(f):
        for t in tabele:
            lst = f.get(t["nazwa"]) or []
            if lst and lst[0]:
                a = _arkusz_z_formuly(lst[0])
                if a:
                    return a
        return None

    wiersze = []
    for r in range(FIRST_ROW, last_row + 1):
        f = {t["nazwa"]: _czytaj_wiersz_formul(ws_w, r, t["kolumny"]) for t in tabele}
        blad = any(isinstance(x, str) and "#REF" in x.upper() for lst in f.values() for x in lst)
        wiersze.append({"f": f, "r": r, "blad": blad})

    valid = [w for w in wiersze if not w["blad"]]
    referenced = {a for a in (_arkusz_wiersza(w["f"]) for w in valid) if a}
    missing = [s for s in working_final if s not in referenced] if working_final else []

    nowe = []
    for nazwa in missing:
        r_nowy = last_row + 1
        ws_w.api.Rows(r_nowy).Insert()
        last_row = r_nowy
        nazwa_esc = nazwa.replace("'", "''")
        f = {}
        for t in tabele:
            if valid:
                f[t["nazwa"]] = [_podmien_arkusz_w_formule(x, nazwa) for x in valid[0]["f"][t["nazwa"]]]
            else:
                # Brak wzorca do sklonowania — formuly wg stalego schematu ukladu.
                f[t["nazwa"]] = [("-" if k == "-" else f"='{nazwa_esc}'!{k}")
                                 for k in t["komorki"]]
            _zapisz_wiersz_formul(ws_w, r_nowy, t["kolumny"], f[t["nazwa"]])
        nowe.append({"f": f, "r": r_nowy, "blad": False})
        if not valid:
            print(f"    [Wyniki] Dodano wiersz z formulami dla arkusza '{nazwa}' (fallback).")
    if nowe:
        app.calculate()
    wiersze.extend(nowe)
    valid = [w for w in wiersze if not w["blad"]]

    # Temperatura (do sortowania) — pierwsza kolumna pierwszej tabeli; RH — druga
    # kolumna pierwszej tabeli 'rh' (jak B/C w ukladzie termohigrometru).
    t_rh = next((t for t in tabele if t["rodzaj"] == "rh"), None)
    for w in valid:
        w["formula_bi"] = w["f"][tabele[0]["nazwa"]]
        w["val_b"] = ws_w.range(f"{tabele[0]['kolumny'][0]}{w['r']}").value
        w["val_c"] = (ws_w.range(f"{t_rh['kolumny'][1]}{w['r']}").value if t_rh else None)

    n_rows = last_row - FIRST_ROW + 1

    def _czy_liczba(v):
        return isinstance(v, (int, float)) and not isinstance(v, bool)

    def _temp_zaokr(w):
        try:
            return _round_half_away_from_zero(float(w["val_b"]))
        except (TypeError, ValueError):
            return None

    # Sprawdzaj obecnosc wilgotnosci per zakladka przez F15:F19 — to samo zrodlo,
    # ktorego uzywa _odczytaj_kalibracje_xlwings. Nie polegamy na E239 (val_c
    # z Wyniki), bo formula E239 moze dac 0 lub byc niesprawdzona w momencie
    # odczytu. Nominal RH do sortowania: z nazwy zakladki, a gdy jej brak —
    # pierwszy niepusty odczyt F15 (_nominal_rh_wiersza).
    wb = ws_w.book
    sheet_names = {s.name for s in wb.sheets}
    for w in valid:
        arkusz = _arkusz_wiersza(w["f"])
        w["arkusz"] = arkusz
        if arkusz and arkusz in sheet_names and _zakladka_bez_pomiarow(wb.sheets[arkusz]):
            # Punkt z PZ do domierzenia: wiersz jak dla zwyklego punktu, wg nominalu z nazwy.
            w["val_b"] = _t_z_nazwy_zakladki(arkusz)
            w["rh_ref"] = _rh_z_nazwy_zakladki(arkusz)
            w["ma_rh"] = w["rh_ref"] is not None
        elif arkusz and arkusz in sheet_names:
            _adres_rh, rhm_vals = _zakres_rh_zakladki(wb.sheets[arkusz])
            non_puste = [v for v in rhm_vals if not _brak_wartosci(v)]
            w["ma_rh"] = bool(non_puste)
            w["rh_ref"] = _nominal_rh_wiersza(arkusz, _adres_rh, non_puste)
        else:
            w["ma_rh"] = _czy_liczba(w["val_c"])
            try:
                w["rh_ref"] = float(w["val_c"]) if w["ma_rh"] else None
            except (TypeError, ValueError):
                w["rh_ref"] = None
        w["powtorka"] = _to_jest_powtorka_kolizji(arkusz)

    _klucz_bi = _klucz_wiersza_rh

    # Tabele 'rh' — tylko zakladki z wilgotnoscia; tabele 't' — reprezentant na temperature.
    valid_rh_sorted = sorted((w for w in valid if w["ma_rh"]), key=_klucz_bi)

    wpisy_or = [
        (_temp_zaokr(w), _rh_z_nazwy_zakladki(w.get("arkusz")), w["powtorka"], w)
        for w in valid if _temp_zaokr(w) is not None
    ]
    if WYNIKI_WSZYSTKIE_ZAKLADKI:
        # Arkusz porownawczy (krok 6): kazda zakladka, takze powtorki ' (N)', ma swoj wiersz.
        reprezentanci_or_sorted = sorted((wp[3] for wp in wpisy_or), key=_klucz_bi)
    else:
        reprezentanci_or_sorted = sorted(_wybierz_reprezentantow_temp(wpisy_or), key=_temp_zaokr)

    for t in tabele:
        lista = valid_rh_sorted if t["rodzaj"] == "rh" else reprezentanci_or_sorted
        for i, w in enumerate(lista):
            _zapisz_wiersz_formul(ws_w, FIRST_ROW + i, t["kolumny"], w["f"][t["nazwa"]])
        for i in range(len(lista), n_rows):
            _wyczysc_wiersz(ws_w, FIRST_ROW + i, t["kolumny"])

    return last_row - LAST_ROW_DEFAULT


def _nominal_rh_wiersza(arkusz, adres_rh, odczyty):
    """
    Nominal RH wiersza 'Wynikow' do sortowania w grupie temperatury: z nazwy zakladki
    ('40, 25' -> 25.0), a gdy nazwa go nie ma — pierwszy odczyt RHm (F15:F19).
    Odczyty bywaja niemiarodajne (same 1, mA/V przetwornika w H15:H19) — wtedy
    o kolejnosci decydowala rzeczywista temperatura i 40/25 przy 40,1 °C trafialo
    za 40/60 i 40/95 zmierzone przy 40,0 °C.
    """
    rh = _rh_z_nazwy_zakladki(arkusz)
    if rh is None and adres_rh == "F15:F19" and odczyty:
        try:
            rh = float(odczyty[0])
        except (TypeError, ValueError):
            rh = None
    return rh


def _klucz_wiersza_rh(w):
    """
    Kolejnosc wierszy tabel z wilgotnoscia: temperatura (zaokraglona) rosnaco,
    powtorki histerezy (sufiks ' (N)') na koncu grupy, w grupie RH rosnaco
    (8 → 49 → 82 → 49(2)). w: {'val_b', 'rh_ref', 'powtorka'}.
    """
    temp = w["val_b"]
    try:
        temp = float(temp)
    except (TypeError, ValueError):
        return (float('inf'), 1, float('inf'), float('inf'))
    rounded = _round_half_away_from_zero(temp)
    rh_ref = w.get("rh_ref")
    rh_val = float(rh_ref) if rh_ref is not None else 0.0
    is_dup = 1 if w.get("powtorka") else 0
    return (rounded, is_dup, rh_val, temp)


# ─── 'Wyniki' przyrzadu z wyswietlaczem i wyjsciem (szablon 'TH + Przetwornik') ─────
# Wzor: arkusz 239/LA/TH/2026 - 1 - D4850103 przygotowany recznie. Trzy sekcje jedna pod
# druga, kazda z naglowkiem i wierszami punktow:
#   wyswietlacz      B:I <- wiersz 239 zakladki, W:Z  <- 246 (+ zgodnosc M:T / AF:AI)
#   wyjscie (°C/%)   B:K <- 253,                 W:AB <- 260
#   wyjscie (V/mA)   B:I <- 274,                 W:AD <- 279
# Logika wypelniania jest w szablonie: pierwszy wiersz kazdej sekcji jest wzorem
# (ktora komorka zakladki trafia do ktorej kolumny + formuly zgodnosci). Krok 3 zmienia
# tylko liczbe wierszy i nazwy zakladek — lewa czesc wg punktow z RH, prawa wg
# temperatur (reprezentanci), jak w zwyklym szablonie.
ZAKRES_WYNIKOW_POLACZONYCH = "A1:AJ400"
WIERSZE_ZAKLADKI_TYLKO_T = {246, 260, 279}
_RE_REF_ZAKLADKI = re.compile(r"^=(?:'(?:[^']|'')+'|[^!'=][^!]*)!\$?([A-Z]{1,3})\$?(\d+)$")


def _wiersze_formul(formuly):
    """Wynik range.formula -> lista wierszy (lista list), takze dla jednej kolumny/wiersza."""
    if not isinstance(formuly, (list, tuple)):
        return [[formuly]]
    if formuly and not isinstance(formuly[0], (list, tuple)):
        return [list(formuly)]
    return [list(w) for w in formuly]


def _kolumny_sekcji(wiersz):
    """
    Wiersz-wzor sekcji -> [(indeks_kolumny, rodzaj 'rh'/'t', komorka_zakladki albo None)].
    Formula zgodnosci (bez odwolania do zakladki) nalezy do tabeli z lewej.
    """
    wynik, rodzaj = [], None
    for c, f in enumerate(wiersz):
        f = f if isinstance(f, str) else ""
        m = _RE_REF_ZAKLADKI.match(f)
        if m:
            rodzaj = "t" if int(m.group(2)) in WIERSZE_ZAKLADKI_TYLKO_T else "rh"
            wynik.append((c, rodzaj, f"{m.group(1)}{m.group(2)}"))
        elif f.startswith("=") and rodzaj:
            wynik.append((c, rodzaj, None))
    return wynik


def _sekcje_wynikow(formuly):
    """
    Sekcje 'Wynikow' wyswietlacz + wyjscie: ciagi wierszy z odwolaniami do zakladek.
    Zwraca [{'start': nr_wiersza (od 1), 'koniec': ..., 'kolumny': _kolumny_sekcji}].
    """
    wiersze = _wiersze_formul(formuly)
    sekcje, start = [], None
    for i, w in enumerate(wiersze + [[]]):
        ma = any(isinstance(f, str) and _RE_REF_ZAKLADKI.match(f) for f in w)
        if ma and start is None:
            start = i
        elif not ma and start is not None:
            sekcje.append({"start": start + 1, "koniec": i,
                           "kolumny": _kolumny_sekcji(wiersze[start])})
            start = None
    return sekcje


def _numer_kolumny(litery):
    n = 0
    for ch in litery:
        n = n * 26 + ord(ch) - 64
    return n


def _wiersz_r1c1(wzor_r1c1, kolumny, nazwa_rh, nazwa_t, wiersz):
    """
    Formuly R1C1 wiersza `wiersz` sekcji (od kolumny A do ostatniej kolumny sekcji):
    odwolania do zakladki z wiersza-wzoru z nowa nazwa (wzgledne, jak we wzorze:
    ='20,45'!D239), formuly zgodnosci jak we wzorze; tabela bez punktu w tym
    wierszu — puste komorki.
    """
    ost = max(c for c, _r, _k in kolumny)
    wynik = [(wzor_r1c1[c] if c < len(wzor_r1c1) else "") or "" for c in range(ost + 1)]
    for c, rodzaj, komorka in kolumny:
        nazwa = nazwa_rh if rodzaj == "rh" else nazwa_t
        if nazwa is None:
            wynik[c] = ""
        elif komorka:
            m = re.match(r"([A-Z]+)(\d+)$", komorka)
            wynik[c] = (f"='{nazwa.replace(chr(39), chr(39) * 2)}'!"
                        f"R[{int(m.group(2)) - wiersz}]C[{_numer_kolumny(m.group(1)) - c - 1}]")
    return wynik


def _listy_wierszy_wynikow(wb, nazwy):
    """
    (punkty z RH posortowane, reprezentanci temperatur posortowani) — jak tabele
    zwyklego szablonu (B:I i O:R). Wilgotnosc: odczyty RHm wyswietlacza (F15:F19)
    albo nazwa zakladki (punkt z PZ jeszcze bez pomiarow).
    """
    wpisy = []
    for nazwa in nazwy:
        ws = wb.sheets[nazwa]
        rh_nazwy = _rh_z_nazwy_zakladki(nazwa)
        if _zakladka_bez_pomiarow(ws):
            ma_rh = rh_nazwy is not None
        else:
            _adres, rhm = _zakres_rh_zakladki(ws)
            ma_rh = any(not _brak_wartosci(v) for v in rhm)
        try:
            t = float(str(ws.range("D239").value).replace(",", "."))
        except (TypeError, ValueError):
            t = _t_z_nazwy_zakladki(nazwa)
        wpisy.append({"arkusz": nazwa, "val_b": t, "ma_rh": ma_rh,
                      "rh_ref": rh_nazwy if ma_rh else None,
                      "powtorka": _to_jest_powtorka_kolizji(nazwa)})
    return _kolejnosc_wierszy_wynikow(wpisy)


def _kolejnosc_wierszy_wynikow(wpisy):
    """wpisy {'arkusz','val_b','ma_rh','rh_ref','powtorka'} -> (nazwy z RH, nazwy temperatur)."""
    lista_rh = sorted((w for w in wpisy if w["ma_rh"]), key=_klucz_wiersza_rh)

    def _t(w):
        try:
            return _round_half_away_from_zero(float(w["val_b"]))
        except (TypeError, ValueError):
            return None
    lista_t = sorted(_wybierz_reprezentantow_temp(
        [(_t(w), _rh_z_nazwy_zakladki(w["arkusz"]), w["powtorka"], w)
         for w in wpisy if _t(w) is not None]), key=_t)
    return [w["arkusz"] for w in lista_rh], [w["arkusz"] for w in lista_t]


def _wyniki_polaczone(app, ws_w, nazwy):
    """
    'Wyniki' szablonu wyswietlacz + wyjscie: kazda sekcja dostaje tyle wierszy, ile
    punktow (wiersze usuwane/wstawiane w srodku sekcji, wiec ramki, formatowanie
    warunkowe i odwolania zakladek do stopki 'Wynikow' przesuwaja sie same), potem
    wiersze wg wzoru z nazwami zakladek. Zwraca nr wiersza 'ODLEGŁOŚĆ OD CZUJNIKA'
    (stopka) albo None.
    """
    lista_rh, lista_t = _listy_wierszy_wynikow(ws_w.book, nazwy)
    n = max(len(lista_rh), len(lista_t), 1)
    sekcje = _sekcje_wynikow(ws_w.range(ZAKRES_WYNIKOW_POLACZONYCH).formula)
    if not sekcje:
        _warn("'Wyniki' (wyswietlacz + wyjscie): nie znaleziono sekcji z odwolaniami "
              "do zakladek — tabele zostaja jak w szablonie.")
        return None
    for s in reversed(sekcje):            # od dolu — wyzsze sekcje nie przesuwaja sie
        dl = s["koniec"] - s["start"] + 1
        if n < dl:
            ws_w.api.Rows(f"{s['start'] + 1}:{s['start'] + dl - n}").Delete()
        for _ in range(n - dl):
            ws_w.api.Rows(s["start"]).Copy()
            ws_w.api.Rows(s["start"] + 1).Insert(Shift=-4121)    # xlShiftDown
        app.api.CutCopyMode = False

    sekcje = _sekcje_wynikow(ws_w.range(ZAKRES_WYNIKOW_POLACZONYCH).formula)
    for s in sekcje:
        kolumny = s["kolumny"]
        ost = max(c for c, _r, _k in kolumny)
        wzor = _wiersze_formul(
            ws_w.range((s["start"], 1), (s["start"], ost + 1)).api.FormulaR1C1)[0]
        for i in range(n):
            r = s["start"] + i
            wiersz = _wiersz_r1c1(wzor, kolumny,
                                  lista_rh[i] if i < len(lista_rh) else None,
                                  lista_t[i] if i < len(lista_t) else None, r)
            ws_w.range((r, 1), (r, ost + 1)).api.FormulaR1C1 = (tuple(wiersz),)
    print(f"  [Wyniki] Wyswietlacz + wyjscie: {len(sekcje)} sekcje po {n} wierszy "
          f"(z RH: {len(lista_rh)}, temperatury: {len(lista_t)}).")
    return _wiersz_stopki(ws_w)


def _wiersz_stopki(ws_w):
    """Wiersz 'ODLEGŁOŚĆ OD CZUJNIKA WZORCOWEGO' w kolumnie A 'Wynikow' (None gdy brak)."""
    for i, (v, *_r) in enumerate(_wiersze_formul(ws_w.range("A1:A400").formula), start=1):
        if isinstance(v, str) and v.strip().upper().startswith("ODLEG"):
            return i
    return None


# ─── Swiadectwo przyrzadu z wyswietlaczem i wyjsciem (wzor 1276/239/LA/TH/2026, ang.) ────
# Piec tabel wynikow = sekcje 'Wynikow' arkusza (lewa czesc 'rh', prawa 't'):
#   wyswietlacz t + RH, wyswietlacz t, wyjscie w °C/% (t + RH), wyjscie w V/mA (t + RH),
#   wyjscie w V/mA (t). Kolumny jak w arkuszu (odwolania do zakladek), na koncu
#   zgodnosc z wymaganiami ('tak'/'nie' -> 'pass'/'fail').
TABELE_SWIADECTWA_TH_PRZETW = ((0, "rh"), (0, "t"), (1, "rh"), (2, "rh"), (2, "t"))
WIERSZE_NAGLOWKA_SWIADECTWA = 3
ZGODNOSC_EN = {"tak": "pass", "nie": "fail"}
MIESIACE_EN = ("", "January", "February", "March", "April", "May", "June", "July",
               "August", "September", "October", "November", "December")
# Odczyt kalibracji (krok 3 i 5) -> tworzenie swiadectwa: {nazwa pliku (lower): sekcje}.
TABELE_WYNIKOW_POLACZONYCH = {}


def data_po_angielsku(tekst):
    """'05 ÷ 09 listopada 2026 r.' -> '05 ÷ 09 November 2026'."""
    tekst = str(tekst or "")
    for m in range(1, 13):
        tekst = re.sub(rf"\b{MIESIACE_GEN[m]}\b", MIESIACE_EN[m], tekst)
    return re.sub(r"\s*r\.\s*$", "", tekst)


def placeholdery_th_przetw(rekord, data_str, data_wzorcowania, rok_prod=""):
    """Teksty swiadectwa wyswietlacz + wyjscie (ang.): daty, rodzaj wyjscia, zakresy."""
    p = placeholdery_przetwornika(rekord)
    napiecie = (rekord.get("PRZETWORNIK") or {}).get("L10") == "Napięcie"
    return {
        **{k: v for k, v in p.items() if k != "[zasilanie]"},
        "[data]": data_po_angielsku(data_str),
        "[data_wzorcowania]": data_po_angielsku(data_wzorcowania),
        "[wyjscie_en]": "voltage" if napiecie else "current",
        "[symbol_en]": "V" if napiecie else "I",
        "[rok_produkcji]": rok_prod or "(UZUPEŁNIJ)",
    }


def _tekst_liczby_en(v, fmt):
    t = tekst_jak_w_komorce(v, fmt)
    return "" if t is None else str(t).strip().replace(",", ".")


def _czytaj_tabele_wynikow_polaczonych(ws_w):
    """
    Sekcje 'Wynikow' wyswietlacz + wyjscie jako teksty jak w komorkach:
    [{'rh': [wiersz...], 't': [wiersz...]}], wiersz = {'arkusz', 'dane', 'zgodnosc'}.
    """
    formuly = _wiersze_formul(ws_w.range(ZAKRES_WYNIKOW_POLACZONYCH).formula)
    wynik = []
    for s in _sekcje_wynikow(formuly):
        sekcja = {"rh": [], "t": []}
        for r in range(s["start"], s["koniec"] + 1):
            f_wiersza = formuly[r - 1]
            for rodzaj in ("rh", "t"):
                ref = [c for c, k, kom in s["kolumny"] if k == rodzaj and kom]
                if not ref or not str(f_wiersza[ref[0]] or "").startswith("="):
                    continue
                zgodnosc = [c for c, k, kom in s["kolumny"] if k == rodzaj and not kom
                            and '"tak"' in str(f_wiersza[c] or "")]

                def _t(c):
                    kom = ws_w.range((r, c + 1))
                    return _tekst_liczby_en(kom.value, kom.number_format)
                sekcja[rodzaj].append({
                    "arkusz": _arkusz_z_formuly(f_wiersza[ref[0]]),
                    "dane": [_t(c) for c in ref],
                    "zgodnosc": [ZGODNOSC_EN.get(_t(c), _t(c)) for c in zgodnosc],
                })
        wynik.append(sekcja)
    return wynik


def _komorki_wiersza(row):
    """Komorki wiersza tabeli Word bez powtorzen scalen (gridSpan)."""
    wynik, bylo = [], set()
    for c in row.cells:
        if id(c._tc) not in bylo:
            bylo.add(id(c._tc))
            wynik.append(c)
    return wynik


def _ustaw_tekst_komorki(cell, tekst, przypis=None):
    """Tekst komorki w formacie pierwszego runu; `przypis` — indeks gorny po tekscie."""
    para = cell.paragraphs[0]
    runy = para.runs
    if runy:
        runy[0].text = tekst
        for r in runy[1:]:
            r._r.getparent().remove(r._r)
        run = runy[0]
    else:
        run = para.add_run(tekst)
    if przypis:
        sup = deepcopy(run._r)
        run._r.addnext(sup)
        from docx.text.run import Run
        r2 = Run(sup, para)
        r2.text = przypis
        r2.font.superscript = True


def _dopasuj_wiersze_tabeli(table, n, naglowek=WIERSZE_NAGLOWKA_SWIADECTWA):
    """Tyle wierszy danych, ile punktow — ostatni wiersz (dolna ramka) zostaje ostatni."""
    dane = list(table.rows)[naglowek:]
    m = len(dane)
    if not m:
        return
    if n < m:
        for r in dane[max(n - 1, 0):m - 1]:
            r._tr.getparent().remove(r._tr)
        if n == 0:
            dane[-1]._tr.getparent().remove(dane[-1]._tr)
    for _ in range(n - m):
        wzor = dane[-2] if m >= 2 else dane[0]
        dane[-1]._tr.addprevious(deepcopy(wzor._tr))


def _tabele_wynikow_swiadectwa(doc):
    """Tabele wynikow szablonu: wiersz jednostek (3.) konczy sie 'pass/fail'."""
    wynik = []
    for t in doc.tables:
        if len(t.rows) > WIERSZE_NAGLOWKA_SWIADECTWA - 1:
            ost = _komorki_wiersza(t.rows[WIERSZE_NAGLOWKA_SWIADECTWA - 1])[-1].text
            if "pass" in ost.replace(" ", "").lower():
                wynik.append(t)
    return wynik


def _wypelnij_swiadectwo_th_przetw(doc, sekcje):
    """Tabele wynikow + przypis o histerezie (punkt powtorzony) wg sekcji 'Wynikow'."""
    tabele = _tabele_wynikow_swiadectwa(doc)
    if len(tabele) != len(TABELE_SWIADECTWA_TH_PRZETW):
        _warn(f"Szablon swiadectwa ma {len(tabele)} tabel wynikow (oczekiwano "
              f"{len(TABELE_SWIADECTWA_TH_PRZETW)}) — wypelniam po kolei.")
    hist = None
    for tabela, (nr, rodzaj) in zip(tabele, TABELE_SWIADECTWA_TH_PRZETW):
        wiersze = sekcje[nr][rodzaj] if nr < len(sekcje) else []
        _dopasuj_wiersze_tabeli(tabela, len(wiersze))
        for row, w in zip(list(tabela.rows)[WIERSZE_NAGLOWKA_SWIADECTWA:], wiersze):
            teksty = w["dane"] + w["zgodnosc"]
            powt = rodzaj == "rh" and _to_jest_powtorka_kolizji(w["arkusz"])
            if powt:
                hist = hist or w["arkusz"]
            for i, (cell, tekst) in enumerate(zip(_komorki_wiersza(row), teksty)):
                if powt and i == 1:
                    _ustaw_tekst_komorki(cell, f"   {tekst} ", przypis="1)")
                else:
                    _ustaw_tekst_komorki(cell, tekst)
    # Przypis: punkt z nazwy zakladki (nominal z PZ), jak w polskich swiadectwach.
    if hist:
        t, rh = _t_z_nazwy_zakladki(hist), _rh_z_nazwy_zakladki(hist)
        _zastap_tekst_w_dok(doc, "[hist_t]", f"{_round_half_away_from_zero(t):g}" if t is not None else "?")
        _zastap_tekst_w_dok(doc, "[hist_rh]", f"{_round_half_away_from_zero(rh):g}" if rh is not None else "?")
    else:
        for para in list(doc.paragraphs):
            if "[hist_t]" in para.text:
                para._p.getparent().remove(para._p)


def _dostosuj_xlwings(app, sciezka_pliku, dane_zakladek, dane_ef_kopia, rekord, nowa_nazwa, ark_wyniki, f24_val, sciezki_linkowane=None, _pierwsza_kopia=True, _cache_fg=None):
    """
    Otwiera kopie xlsx przez xlwings (COM Excel):
      1. Dopasowuje liczbe zakladek roboczych do len(dane_zakladek).
      2. Zmienia nazwy zakladek (przez tymczasowe, zeby uniknac konfliktow).
      3. Wypelnia C15:C19 / D15:D19 / E15:E19 / F15:F19 (dane z Strona 3).
      4. Wypelnia komorki naglowkowe i stopkowe w zakladkach roboczych (Etap 5).
      5. Wypelnia F24, C28, C32, E28:G28, E32:G32 w arkuszu Wyniki (Etap 6).
      6. Wypelnia F/G warunki srodowiskowe w Strona 3, oblicza zakresy przez Wzory.xls.
      7. Zapisuje plik.
    Uzycie COM Excel gwarantuje zachowanie wszystkich formul w arkuszu.
    Zwraca: slownik {"temp_min", "temp_max", "wilg_min", "wilg_max"} lub None.
    """
    # KLUCZOWE: przed otwarciem przepisujemy linki w XML na LOKALNE pliki.
    # Inaczej kopia wskazuje na \\plum4\... — Excel przy Open() szuka tego pliku
    # w sieci, a gdy serwer jest niedostepny SMB-lookup zawiesza sie i po kilku
    # kopiach RPC Excela pada (-2147023174). Lokalne pliki istnieja i sa otwarte
    # w tej sesji → Excel resolwuje natychmiast, bez dotykania serwera.
    # Linki serwerowe przywracamy na koncu (finally w utworz_kopie).
    if sciezki_linkowane:
        _przywroc_linki_w_xml(sciezka_pliku, sciezki_linkowane, cicho=True)

    # EnableEvents=False: blokuje Application.WorkbookOpen/SheetActivate/
    # BeforeSave/BeforeClose w Obliczenia.xls/Wzory.xls → \\plum4 → crash.
    # xlManual: na czas Open() ORAZ calej fazy STRUKTURALNEJ (kopiowanie zakladek,
    # zmiana nazw, wypelnianie komorek). Przy wielu punktach (np. 34 zakladki) kazde
    # kopiowanie/zapis w trybie automatycznym wymuszalo pelne przeliczenie rosnacego
    # skoroszytu z linkami zewnetrznymi — stad zawieszanie i pad Excela
    # (OLE 0x800a01a8 'Object required'). xlAutomatic przywracamy dopiero przed
    # etapem obliczen; miejsca, ktore potrzebuja wynikow, i tak wolaja Calculate().
    _t0 = time.time()
    app.api.EnableEvents = False
    app.api.Calculation = -4135  # xlCalculationManual
    _log_etap(f"otwieram kopie: {os.path.basename(sciezka_pliku)}", _t0)
    wb = _open_book_hidden(app, sciezka_pliku, update_links=False)
    _log_etap("otwarta (tryb przeliczania: RECZNY)", _t0)
    # Przekieruj linki zewnetrzne na lokalnie otwarte pliki (Obliczenia, Wzory).
    # Bez tego formuly lancuchujace do =[Obliczenia]!te_6(...) zwracaja None/blad
    # nawet gdy Obliczenia jest otwarte, bo Excel nie moze dopasowac zapisanej
    # sciezki serwerowej do lokalnego pliku — val_b w Wyniki byloby None, sortowanie
    # i zamrazanie wartosci w Wyniki nie dzialaloby poprawnie.
    # UWAGA: ChangeLink wywolujemy TYLKO dla znanych plikow z sciezki_linkowane.
    # UpdateLink (dla nieznanych) omijamy — moze powodowac nieoczekiwane otwarcia
    # plikow serwera lub zapis kopii do blednej sciezki.
    if sciezki_linkowane:
        try:
            sources = wb.api.LinkSources(1)  # 1 = xlLinkTypeExcelLinks
            if sources:
                for _src in sources:
                    _nazwa = _nazwa_pliku_z_linku(_src)
                    if not _nazwa:
                        continue
                    _nowa = sciezki_linkowane.get(_nazwa.lower())
                    if _nowa:
                        try:
                            wb.api.ChangeLink(Name=_src, NewName=_nowa, Type=1)
                            if _pierwsza_kopia:
                                print(f"    [ChangeLink] {_nazwa}: lokalny plik OK")
                        except Exception as _ce:
                            _warn(f"ChangeLink nie powiodl sie dla: {_nazwa}\n"
                                  f"        stary link: {_src}\n"
                                  f"        nowy  link: {_nowa}\n"
                                  f"        Blad: {type(_ce).__name__}: {_ce}", indent="    ")
                    else:
                        _warn(f"Link '{_nazwa}' — brak lokalnej kopii w folderze roboczym\n"
                              f"        Sciezka serwerowa: {_info_serwer(_nazwa)}\n"
                              f"        Pelny link w pliku: {_src}", indent="    ")
        except Exception as _le:
            _warn(f"LinkSources() — nie mozna odczytac linkow z pliku\n"
                  f"      {type(_le).__name__}: {_le}")
    try:
        # arkusz zbiorczy nie jest zakladka punktu — nie usuwamy go ani nie przemianowujemy
        wykluczone = {ark_wyniki}
        working = [s.name for s in wb.sheets if s.name not in wykluczone]
        N = len(dane_zakladek)

        if not working and N > 0:
            print("  [BLAD] Brak zakladek roboczych — pomijam.")
            return

        if N == 0:
            # Dla kopii bez aktywnych blokow usuwamy wszystkie zakladki robocze.
            wszystkie_nazwy = {s.name for s in wb.sheets}
            if ark_wyniki in wszystkie_nazwy:
                for ws_name in list(working):
                    wb.sheets[ws_name].delete()
            else:
                # Gdy brak arkusza chronionego, nie usuwamy ostatniej zakladki,
                # bo Excel nie pozwoli zapisac skoroszytu bez zadnego arkusza.
                for ws_name in list(working[:-1]):
                    wb.sheets[ws_name].delete()
            working_final = [s.name for s in wb.sheets if s.name not in wykluczone]
        else:
            first_ws_name = working[0]

            # --- Dopasuj liczbe zakladek ---
            if len(working) > N:
                for ws_name in working[N:]:
                    wb.sheets[ws_name].delete()
                working = working[:N]

            elif len(working) < N:
                do_dodania = N - len(working)
                _log_etap(f"kopiuje zakladki: {len(working)} -> {N} "
                          f"({do_dodania} operacji kopiowania)", _t0)
                for _i in range(do_dodania):
                    _t_kopii = time.time()
                    before = {s.name for s in wb.sheets}
                    src = wb.sheets[first_ws_name]
                    if ark_wyniki in {s.name for s in wb.sheets}:
                        src.api.Copy(Before=wb.sheets[ark_wyniki].api)
                    else:
                        src.api.Copy(After=wb.sheets[-1].api)
                    after = {s.name for s in wb.sheets}
                    new_name = (after - before).pop()
                    working.append(new_name)
                    if _i == 0 and do_dodania >= PROG_OSTRZEZENIA_KOPII:
                        # Czas MIERZYMY, nie zakladamy — zalezy od maszyny i od liczby
                        # obiektow OLE (Equation/Word) w zakladce szablonu.
                        _sek = time.time() - _t_kopii
                        _warn(f"Do wykonania {do_dodania} kopii zakladek (punktow: {N}).\n"
                              f"      Pierwsza trwala {_sek:.1f} s -> szacunkowo "
                              f"~{do_dodania * _sek / 60:.0f} min NA PLIK.\n"
                              f"      Kopiowanie jest wolne, bo zakladka szablonu zawiera obiekty\n"
                              f"      OLE (Equation/Word) — Excel duplikuje kazdy z nich i uruchamia\n"
                              f"      do tego Worda. Przy wielu punktach Word potrafi zglosic\n"
                              f"      'Za duzo otwartych plikow', a Excel padnac. Trwale rozwiazanie:\n"
                              f"      zamiana tych obiektow w szablonie na obrazki.")
                    if (_i + 1) % 5 == 0 or _i + 1 == do_dodania:
                        _log_etap(f"   skopiowano {_i + 1}/{do_dodania} zakladek", _t0)

            working = [s.name for s in wb.sheets if s.name not in wykluczone]

            # --- Zmien nazwy przez tymczasowe (unika konfliktow) ---
            _log_etap(f"zmieniam nazwy {len(working)} zakladek", _t0)
            for i, ws_name in enumerate(working):
                wb.sheets[ws_name].name = f"__tmp_{i}__"

            docelowe_nazwy = _unikalne_nazwy_zakladek(dane_zakladek)
            working_tmp = [s.name for s in wb.sheets if s.name not in wykluczone]
            for i, ws_name in enumerate(working_tmp):
                wb.sheets[ws_name].name = docelowe_nazwy[i]
            _log_etap(f"nazwy ustawione: {', '.join(docelowe_nazwy[:4])}"
                      f"{' ...' if len(docelowe_nazwy) > 4 else ''}", _t0)

            # --- Wypelnij komorki ---
            working_final = [s.name for s in wb.sheets if s.name not in wykluczone]

        prefiks, rok, nr_fab, _ = _parsuj_nazwe_pliku(nowa_nazwa)
        _nr_ewid_komorki = komorki_numeru_ewid(rekord)
        if _nr_ewid_komorki:
            _log_etap("numer ewidencyjny: " + ", ".join(
                f"{k}={str(v).lstrip(chr(39))!r}" for k, v in _nr_ewid_komorki.items()), _t0)
        # SAMA data, bez godziny — wartosc trafia do komorek dat przy podpisach
        # (B228/H228 oraz C28/C32 w 'Wyniki'). datetime.now() zapisywalby tam czas,
        # ktory byl widoczny na pasku formuly ('06.08.2026 10:14:42').
        dzis = datetime.date.today()
        parametry_cc04 = _parametry_typu_cc04(rekord)
        if rekord.get("IS_CC04_PROTO") and parametry_cc04 is None:
            raw = _cell_to_str(rekord.get("CC04_RAW"))
            print(f"  [UWAGA] Nieznany typ CC-04 dla kopii '{nowa_nazwa}': '{raw}'.")

        # Higrometr do K18 zalezy od komory (CC / CC-04) — patrz konfiguracja na gorze pliku.
        _k18_wartosc = _higrometr_k18(bool(rekord.get("IS_CC04_PROTO")))
        _log_etap(f"K18 (higrometr) dla komory "
                  f"{'CC-04' if rekord.get('IS_CC04_PROTO') else 'CC'}: '{_k18_wartosc}'", _t0)
        # Numer czujnika wzorcowego widoczny w logu — po wymianie czujnika latwo
        # sprawdzic, czy kopie dostaly nowy numer, czy stary z szablonu.
        if rekord.get("IS_CC04_PROTO"):
            if parametry_cc04:
                _log_etap(f"K11 (czujnik wzorcowy) CC-04: '{parametry_cc04['K11']}'", _t0)
        else:
            _log_etap(f"K11 (czujnik wzorcowy) CC: '{PARAMETRY_CC['K11']}'", _t0)

        _log_etap(f"wypelniam komorki w {len(working_final)} zakladkach...", _t0)
        for i, ws_name in enumerate(working_final):
            if (i + 1) % 5 == 0 or i == 0 or i + 1 == len(working_final):
                _log_etap(f"   zakladka {i + 1}/{len(working_final)}: '{ws_name}'", _t0)
            ws = wb.sheets[ws_name]
            zd = dane_zakladek[i]
            ef = dane_ef_kopia[i] if i < len(dane_ef_kopia) else None

            for offset in range(5):
                val = None
                fmt = None
                if isinstance(ef, dict) and "C_dane" in ef:
                    c_dane = ef.get("C_dane") or []
                    if offset < len(c_dane):
                        val = c_dane[offset]
                        c_fmt = ef.get("C_fmt") or []
                        fmt = c_fmt[offset] if offset < len(c_fmt) else None
                elif val is None:
                    val = zd["L_dane"][offset]
                    l_fmt = zd.get("L_fmt") or []
                    fmt = l_fmt[offset] if offset < len(l_fmt) else None
                if val is not None:
                    cell = ws.cells(15 + offset, 3)
                    cell.value = val
                    if fmt:
                        cell.api.NumberFormat = fmt

            for offset in range(5):
                val = None
                fmt = None
                if isinstance(ef, dict) and "D_dane" in ef:
                    d_dane = ef.get("D_dane") or []
                    if offset < len(d_dane):
                        val = d_dane[offset]
                        d_fmt = ef.get("D_fmt") or []
                        fmt = d_fmt[offset] if offset < len(d_fmt) else None
                elif val is None:
                    val = zd["M_dane"][offset]
                    m_fmt = zd.get("M_fmt") or []
                    fmt = m_fmt[offset] if offset < len(m_fmt) else None
                if val is not None:
                    cell = ws.cells(15 + offset, 4)
                    cell.value = val
                    if fmt:
                        cell.api.NumberFormat = fmt

            # Przetwornik: odczyty wyjsc (mA/V) ida do G/H (Itm/IRHm), nie do E/F.
            _przetw = rekord.get("PRZETWORNIK")
            # Wyswietlacz + wyjscie: E/F z wyswietlacza, G/H (G_dane/H_dane) z wyjscia.
            _polaczony = bool(rekord.get("POLACZONY"))
            _kol_t, _kol_rh = (7, 8) if (_przetw and not _polaczony) else (5, 6)
            if isinstance(ef, dict):
                e_dane = ef.get("E_dane") or []
                e_fmt_list = ef.get("E_fmt") or []
                f_dane = ef.get("F_dane") or []
                f_fmt_list = ef.get("F_fmt") or []
                for offset in range(5):
                    val = e_dane[offset] if offset < len(e_dane) else None
                    fmt = e_fmt_list[offset] if offset < len(e_fmt_list) else None
                    if _przetw and isinstance(val, str) and val.strip() in ("-", ""):
                        val = None          # wyjscie nieuzywane ('-' na Stronie 3)
                    if val is not None:
                        cell = ws.cells(15 + offset, _kol_t)
                        cell.value = val
                        if fmt:
                            cell.api.NumberFormat = fmt
                    if fmt:
                        ws.cells(15 + offset, 7).api.NumberFormat = fmt  # G15:G19
                for offset in range(5):
                    val = f_dane[offset] if offset < len(f_dane) else None
                    fmt = f_fmt_list[offset] if offset < len(f_fmt_list) else None
                    if _przetw and isinstance(val, str) and val.strip() in ("-", ""):
                        val = None
                    if val is not None:
                        cell = ws.cells(15 + offset, _kol_rh)
                        cell.value = val
                        if fmt:
                            cell.api.NumberFormat = fmt
                    if fmt:
                        ws.cells(15 + offset, 8).api.NumberFormat = fmt  # H15:H19
                if _polaczony:
                    for _kol, _klucz in ((7, "G"), (8, "H")):
                        _dane = ef.get(f"{_klucz}_dane") or []
                        _fmty = ef.get(f"{_klucz}_fmt") or []
                        for offset in range(5):
                            val = _dane[offset] if offset < len(_dane) else None
                            fmt = _fmty[offset] if offset < len(_fmty) else None
                            if isinstance(val, str) and val.strip() in ("-", ""):
                                val = None
                            cell = ws.cells(15 + offset, _kol)
                            if val is not None:
                                cell.value = val
                            if fmt:
                                cell.api.NumberFormat = fmt

            # --- Etap 5: naglowki i stopki ---
            ws.range("E4").value = f"{prefiks}/LA/TH/{rok}"
            ws.range("G6").value = nr_fab
            for _kom, _v in _nr_ewid_komorki.items():
                ws.range(_kom).value = _v
            k4 = zd.get("K4_val")
            if k4 is not None:
                ws.range("K4").value = k4
            if rekord.get("B") is not None:
                ws.range("E5").value = rekord["B"]
            if rekord.get("D") is not None:
                ws.range("E6").value = rekord["D"]
            if _przetw:
                for _kom in KOMORKI_PRZETWORNIKA:
                    if _kom == "C6" and _polaczony:
                        continue          # wyswietlacz + wyjscie: C6 jak w szablonie
                    if _kom in _przetw:
                        _v = _przetw[_kom]
                        # '001' jako TEKST — inaczej Excel zamienia go na 1.
                        if isinstance(_v, str) and _v.isdigit():
                            _v = "'" + _v
                        ws.range(_kom).value = _v
                # Bez wyjscia temperatury rozdzielczosc t nie dotyczy.
                if _przetw.get("K15") == "-" and not _polaczony:
                    ws.range("H57").value = "-"
                if _polaczony and _rh_z_nazwy_zakladki(zd.get("nazwa")) is None:
                    # Punkt samej temperatury: wyjscie RH nie jest wzorcowane (wzor 239).
                    ws.range("K16").value = "-"
            if rekord.get("K") is not None and (not _przetw or _polaczony):
                # Rozdzielczosc bywa podana osobno dla kazdej temperatury
                # ('dla 70°C t: 0,056 °C / dla 20°C t: 0,024 °C ...'). Zakladka
                # dostaje wtedy wartosc dla SWOJEJ temperatury — tekst wpisany
                # wprost do H57 psul obliczenia niepewnosci.
                _t_zakl = _t_z_nazwy_zakladki(zd.get("nazwa"))
                _rozdz_t, _opis_rozdz = pz_dane.rozdzielczosc_dla_temperatury(
                    rekord["K"], _t_zakl)
                if _rozdz_t is not None:
                    ws.range("H57").value = _rozdz_t
                    if _opis_rozdz:
                        print(f"      [Rozdzielczosc t] '{ws_name}': {_rozdz_t} "
                              f"({_opis_rozdz})")
                else:
                    _warn(f"'{ws_name}': rozdzielczosc t NIE wpisana — {_opis_rozdz}. "
                          f"H57 zostaje z szablonu; uzupelnij recznie.")
            # '-' w kolumnie L = przyrzad bez wilgotnosci. Tekst w H55 psulby
            # formuly niepewnosci RH — H55 zostaje wtedy z szablonu.
            _rozdz_rh = _liczba_lub_none(rekord.get("L"))
            if _rozdz_rh is not None:
                ws.range("H55").value = _rozdz_rh

            # Dla protokolow CC-04 wpisz stale parametry przyrzadu. Protokol z
            # przekladkami (krok 6) zmienia czujnik wzorcowy w trakcie — wtedy blok
            # niesie wlasny tag (ef['CC04_TAG']) i to on decyduje dla tej zakladki.
            _param_zakl = parametry_cc04
            if isinstance(ef, dict) and ef.get("CC04_TAG"):
                _param_zakl = MAPOWANIE_TYPU_CC04.get(str(ef["CC04_TAG"]).upper(), parametry_cc04)
            if isinstance(ef, dict) and ef.get("SZARY"):
                try:
                    ws.api.Tab.Color = KOLOR_KARTY_SZAREJ
                except Exception:
                    pass
            if _param_zakl is not None:
                ws.range("K11").value = _param_zakl["K11"]
                ws.range("K12").value = _param_zakl["K12"]
                ws.range("K13").value = _param_zakl["K13"]
                ws.range("K17").value = _param_zakl["K17"]
            elif not rekord.get("IS_CC04_PROTO"):
                # Komora CC — jeden czujnik wzorcowy, tak samo z ustawien panelu.
                for _kom in ("K11", "K12", "K13", "K17"):
                    ws.range(_kom).value = PARAMETRY_CC[_kom]

            # K18 — higrometr punktu rosy: wartosc wg KOMORY (HIGROMETR_K18_WG_KOMORY),
            # ale dla punktow TYLKO-TEMPERATURA (brak RH w nazwie zakladki) zawsze "-".
            _rh_nom = _rh_z_nazwy_zakladki(zd.get("nazwa"))
            ws.range("K18").value = "-" if _rh_nom is None else _k18_wartosc

            o25 = zd.get("o25_val")
            if o25 is not None:
                try:
                    ws.range("O25").value = o25
                except Exception:
                    pass

            ws.range("B228").value = dzis
            ws.range("H228").value = dzis
            ws.range("B230").value = PODPISUJACY_1
            ws.range("H230").value = PODPISUJACY_2

        # Faza STRUKTURALNA skonczona — wracamy do trybu automatycznego, zeby UDF-y
        # z Wzory.xls/Obliczenia liczyly sie tak jak dotad podczas Calculate() ponizej.
        _wylaczone = _przeliczanie_zakladek_wg_danych(wb)
        if _wylaczone:
            _log_etap(f"zakladki bez pomiarow — bez przeliczania: {', '.join(_wylaczone)}", _t0)
        _log_etap("tryb przeliczania: AUTOMATYCZNY (Excel przelicza caly skoroszyt)...", _t0)
        try:
            app.api.Calculation = -4105  # xlCalculationAutomatic
        except Exception:
            pass
        _log_etap("tryb automatyczny wlaczony", _t0)
        app.api.DisplayAlerts = False
        app.api.AskToUpdateLinks = False
        app.api.EnableEvents = False
        _log_etap(f"przeliczam {len(wb.sheets)} zakladek (1. przebieg)...", _t0)
        for _ws in wb.sheets:
            _ws.api.Calculate()   # przelicz tylko kopie (nie Obliczenia/Wzory) — blokuje Worksheet_Calculate w .xls
        app.api.EnableEvents = True
        _log_etap("przeliczono", _t0)

        # --- Etap 6: arkusz Wyniki ---
        extra_rows = 0
        if ark_wyniki in {s.name for s in wb.sheets}:
            _log_etap(f"arkusz '{ark_wyniki}': porzadkuje tabele wynikow...", _t0)
            ws_w = wb.sheets[ark_wyniki]
            _przetw_w = rekord.get("PRZETWORNIK")
            _uklad_w = _uklad_wynikow(ws_w)
            if _uklad_w.get("polaczony"):
                # Wyswietlacz + wyjscie: 'Wyniki' jak we wzorze, zmienia sie liczba wierszy.
                _stopka = _wyniki_polaczone(app, ws_w, working_final)
                _aktualizuj_formule_histerezy(ws_w, working_final, klucz="E219")
                if _stopka:
                    if f24_val is not None:
                        ws_w.range(f"F{_stopka}").value = f24_val
                    for _dr, _kto in ((4, PODPISUJACY_1), (8, PODPISUJACY_2)):
                        ws_w.range(f"C{_stopka + _dr}").value = dzis
                        ws_w.range(f"E{_stopka + _dr}").value = _kto
                else:
                    _warn("'Wyniki': brak wiersza 'ODLEGŁOŚĆ OD CZUJNIKA' — daty i podpisy "
                          "nie wpisane.")
            else:
                # Szablon RH ma 'Wyniki' gotowe 1:1 — zmieniaja sie tylko formuly (punkty).
                _aktywne = (tabele_przetwornika(_przetw_w)
                            if _przetw_w and _uklad_w["przetwornik"]
                            and not _uklad_w.get("szablon_rh") else None)
                extra_rows = _uporzadkuj_tabele_wyniki(app, ws_w, working_final, aktywne=_aktywne)
                _aktualizuj_formule_histerezy(ws_w, working_final, extra_rows,
                                              klucz=klucz_histerezy(_aktywne))
                if _aktywne and working_final:
                    # Naglowki tabel z zakladki (L10 ustawione) — 'pradu/napiecia', I/U, mA/V.
                    import cc_szablon_przetwornika as SZ
                    _z0 = wb.sheets[working_final[0]]
                    _z0.api.Calculate()
                    SZ.przepisz_naglowki(ws_w.api, _z0.api, [SZ.tabela(n) for n in sorted(_aktywne)])
                    if len(_aktywne) == 1:
                        # Jedna tabela (przetwornik t albo RH) — od kolumny B, jak w zwyklym szablonie.
                        _t = SZ.tabela(next(iter(_aktywne)))
                        if _t["wyniki"][0] != "B":
                            _szer = [ws_w.range(f"{k}1").column_width for k in _t["wyniki"]]
                            _cel = SZ._kolumny("B", SZ._litera(1 + len(_t["wyniki"])))
                            ws_w.range(f"{_t['wyniki'][0]}1:{_t['wyniki'][-1]}{9 + extra_rows}").api.Cut(
                                ws_w.range("B1").api)
                            for _k, _w in zip(_cel, _szer):
                                ws_w.range(f"{_k}1").column_width = _w
                    if _przetw_w.get("K15") in (None, "", "-"):
                        _kreski_temperatury(ws_w, 9 + extra_rows)
                    print(f"  [Wyniki] Przetwornik — tabele: "
                          f"{', '.join(sorted(_aktywne))} (pozostale usuniete).")
                elif _przetw_w:
                    _warn(f"Kopia '{nowa_nazwa}': przetwornik, ale szablon ma 'Wyniki' "
                          f"termohigrometru (wiersz 239) — wskaz szablon przetwornika.")
                if f24_val is not None:
                    ws_w.range(f"F{24 + extra_rows}").value = f24_val
                ws_w.range(f"C{28 + extra_rows}").value = dzis
                ws_w.range(f"C{32 + extra_rows}").value = dzis
                ws_w.range(f"E{28 + extra_rows}").value = PODPISUJACY_1   # scalone E28:G28
                ws_w.range(f"E{32 + extra_rows}").value = PODPISUJACY_2   # scalone E32:G32

        # --- Etap 7: warunki środowiskowe (Strona 3 F/G + Wzory.xls) ---
        if OBLICZAJ_WARUNKI_SRODOWISKOWE:
            _log_etap("licze warunki srodowiskowe (Pom. nr 9 + Wzory.xls)...", _t0)
            zakresy_srodowiskowe = _oblicz_warunki_srodowiskowe(
                app, wb, dane_zakladek, NR_POMIESZCZENIA, MODEL_CZUJNIKA, _cache_fg=_cache_fg
            )
            _log_etap("warunki srodowiskowe policzone", _t0)
        else:
            zakresy_srodowiskowe = None
            _log_etap("warunki srodowiskowe pominiete (arkusz porownawczy)", _t0)

        # Przelicz i zapisz — wb.save() utrwala obliczone wartosci jako cache Excela.
        # Dzieki temu po otwarciu kopii bez plikow linkowanych (Obliczenia, Wzory)
        # i odrzuceniu aktualizacji linkow Excel pokazuje te zakeszowane wartosci.
        app.api.DisplayAlerts = False
        app.api.AskToUpdateLinks = False
        _log_etap("przeliczam przed zapisem (2. przebieg)...", _t0)
        for _ws in wb.sheets:
            _ws.api.Calculate()   # przelicz tylko kopie przed zapisem
        # EnableEvents pozostaje False (ustawione przed open, przywrocone w finally)

        # Pasek zakladek: po otwarciu pliku maja byc widoczne WSZYSTKIE zakladki punktow,
        # a aktywny arkusz zbiorczy. KOLEJNOSC MA ZNACZENIE — activate() sam przewija pasek
        # do aktywnego arkusza, wiec przewijanie musi byc PO aktywacji (wczesniej bylo
        # odwrotnie i po otwarciu widac bylo tylko 'Wyniki').
        try:
            if ark_wyniki in {s.name for s in wb.sheets}:
                wb.sheets[ark_wyniki].activate()
            okno = wb.api.Windows(1)
            try:
                okno.TabRatio = TAB_RATIO      # szerszy pasek zakladek kosztem paska przewijania
            except Exception:
                pass
            okno.ScrollWorkbookTabs(Sheets=-wb.api.Sheets.Count)   # na sam poczatek
        except Exception:
            pass

        app.api.DisplayAlerts = False
        app.api.AskToUpdateLinks = False
        # EnableEvents pozostaje False — BeforeSave/AfterSave nie strzela
        _log_etap("zapisuje plik...", _t0)
        try:
            wb.save()
        except Exception:
            wb.api.Save()
        _log_etap("ZAPISANO — kopia gotowa", _t0)
    except Exception as _exc:
        # Najczestszy przypadek: Excel padl w trakcie (OLE 0x800a01a8 'Object required'
        # albo RPC -2147023174). Log mowi, na ktorym etapie i po ilu sekundach.
        _err(f"Przerwano prace nad kopia '{nowa_nazwa}' po {time.time() - _t0:.1f}s\n"
             f"      {type(_exc).__name__}: {_exc}\n"
             f"      (jesli to pad Excela — zamknij wszystkie okna Excela i uruchom ponownie)")
        raise
    finally:
        try:
            wb.close()
        except Exception:
            pass
        try:
            app.api.Calculation = -4105  # xlCalculationAutomatic
        except Exception:
            pass
        try:
            app.api.EnableEvents = True
        except Exception:
            pass
    return zakresy_srodowiskowe


def _odczytaj_kalibracje_xlwings(app, sciezka_pliku, ark_wyniki, enable_diag=False, sciezki_linkowane=None):
    """
    Czyta dane kalibracyjne z zakladek roboczych po pelnym przeliczeniu formul.
    Wykrywa obecnosc aktywnych danych wilgotnosci (RHm w F15:F19) NIEZALEZNIE
    dla kazdej zakladki — zakladki z wilgotnoscia maja czytane 8 wartosci z wiersza
    239 (t/RH/tm/RHm/Δt/ΔRH/Ut/URH), zakladki bez wilgotnosci maja czytane 4
    wartosci z wiersza 246 (t/tm/Δt/U). Pozwala to na mieszane kopie (czesc
    zakladek z wilgotnoscia, czesc bez).
    sciezki_linkowane: opcjonalny slownik {nazwa_pliku.lower(): pelna_lokalna_sciezka}
    plikow linkowanych (PLIKI_LINKOWANE) aktualnie otwartych w tej samej sesji
    Excela — uzywany do jawnego przekierowania linku (ChangeLink) na lokalnie
    otwarty plik, niezalegle od tego, jaka (czasem zniekszalcona/nieaktualna)
    sciezke ma zapisana plik na dysku.
    Zwraca: (kalibracja, klasa_wilgotnosci), gdzie klasa_wilgotnosci to jedna z:
      "brak"     — zadna zakladka nie ma wilgotnosci (szablon Word: tylko temp)
      "pelna"    — wszystkie zakladki maja wilgotnosc (szablon Word: zakres)
      "mieszana" — czesc zakladek ma wilgotnosc, czesc nie (szablon Word: zakres + temp)
    Kazdy wpis 'kalibracja' zawiera dodatkowo "nazwa" (nazwa zakladki) — uzywane
    przy wyborze reprezentantow tej samej temperatury w tabeli 'tylko temp'.
    """
    # Przed otwarciem przepisujemy linki na LOKALNE pliki — tak samo jak w
    # _dostosuj_xlwings. Zapobiega szukaniu \\plum4 w sieci podczas Open()
    # (niedostepny serwer => zawieszenie SMB => RPC crash).
    if sciezki_linkowane:
        _przywroc_linki_w_xml(sciezka_pliku, sciezki_linkowane, cicho=True)

    # Application.WorkbookOpen/BeforeClose w Obliczenia.xls strzela przy kazdej
    # operacji na dowolnym workbooku i probuje dostac sie do \\plum4 → RPC crash.
    # xlManual tylko na czas Open() — po otwarciu natychmiast przywracamy xlAutomatic
    # zeby UDF dzialaly normalnie podczas pozniejszego Calculate().
    app.api.EnableEvents = False
    app.api.Calculation = -4135  # xlCalculationManual — tylko na czas Open()
    wb = _open_book_hidden(app, sciezka_pliku, update_links=False)
    try:
        app.api.Calculation = -4105  # przywroc xlAutomatic natychmiast po otwarciu
    except Exception:
        pass
    kalibracja = []
    try:
        # Przekieruj linki zewnetrzne na lokalnie otwarte pliki PLIKI_LINKOWANE
        # (po nazwie pliku, niezaleznie od sciezki zapisanej w pliku — Excel
        # zapisuje spacje w Target jako %20, co psuje dopasowanie po prostej
        # sciezce, a po przywroceniu sciezek serwerowych ten link i tak nie
        # jest dostepny z tej maszyny). Bez tego CalculateFullRebuild ponizej
        # moze pozostawic powiazane komorki puste/None.
        try:
            sources = wb.api.LinkSources(1)  # 1 = xlLinkTypeExcelLinks
            if sources:
                for src in sources:
                    nowa_sciezka = None
                    nazwa = None
                    if sciezki_linkowane:
                        nazwa = _nazwa_pliku_z_linku(src)
                        if nazwa:
                            nowa_sciezka = sciezki_linkowane.get(nazwa.lower())
                    try:
                        if nowa_sciezka:
                            wb.api.ChangeLink(Name=src, NewName=nowa_sciezka, Type=1)
                            if enable_diag:
                                print(f"    [ChangeLink] {nazwa}: lokalny plik OK")
                        else:
                            # Brak lokalnej kopii — pomijamy (serwer niedostepny,
                            # wartosci z _dostosuj_xlwings sa juz w cache pliku).
                            _warn(f"Link '{nazwa or src}' — brak lokalnej kopii\n"
                                  f"        Sciezka serwerowa: {_info_serwer(nazwa or '')}\n"
                                  f"        Pelny link w pliku: {src}\n"
                                  f"        (pomijamy — cache z _dostosuj_xlwings wystarczy)", indent="    ")
                    except Exception as exc:
                        _warn(f"ChangeLink nie powiodl sie dla: {nazwa or src}\n"
                              f"        Nowa sciezka: {nowa_sciezka}\n"
                              f"        Blad: {type(exc).__name__}: {exc}", indent="    ")
        except Exception as exc:
            _warn(f"LinkSources() — nie mozna odczytac linkow z pliku\n"
                  f"      {type(exc).__name__}: {exc}")

        # arkusz zbiorczy nie jest zakladka punktu — nie usuwamy go ani nie przemianowujemy
        wykluczone = {ark_wyniki}

        app.api.DisplayAlerts = False
        app.api.AskToUpdateLinks = False
        for _ws in wb.sheets:
            _ws.api.Calculate()
        # EnableEvents pozostaje False (ustawione przed open, przywrocone w finally)

        def _brak_wartosci(v):
            return v is None or (isinstance(v, str) and v.strip() == "")

        working_final_list = [s.name for s in wb.sheets if s.name not in wykluczone]

        # Wyswietlacz + wyjscie: tabele swiadectwa = sekcje 'Wynikow' (tak jak je widac).
        try:
            if ark_wyniki in {s.name for s in wb.sheets}:
                _ws_w = wb.sheets[ark_wyniki]
                if _uklad_wynikow(_ws_w).get("polaczony"):
                    TABELE_WYNIKOW_POLACZONYCH[os.path.basename(sciezka_pliku).lower()] = (
                        _czytaj_tabele_wynikow_polaczonych(_ws_w))
        except Exception as _e:
            _warn(f"'Wyniki' (wyswietlacz + wyjscie) — nie odczytano tabel: "
                  f"{type(_e).__name__}: {_e}", indent="    ")

        # Punkty z PZ jeszcze nie domierzone: bez wartosci w swiadectwie i bez wplywu na
        # wybor szablonu Word. Po uzupelnieniu zakladki wejda przy generowaniu samego Worda.
        _bez_pomiarow = [n for n in working_final_list if _zakladka_bez_pomiarow(wb.sheets[n])]
        if _bez_pomiarow:
            _warn(f"Zakladki bez pomiarow — punkty NIE trafia do swiadectwa: "
                  f"{', '.join(_bez_pomiarow)}. Po uzupelnieniu uruchom krok 3 z wylaczonym "
                  f"'Generuj arkusze Excel'.", indent="    ")
            working_final_list = [n for n in working_final_list if n not in _bez_pomiarow]

        # --- Wykryj obecnosc aktywnych danych wilgotnosci (RHm, F15:F19) per zakladka ---
        wilgotnosc_per_zakladka = {}
        for ws_name in working_final_list:
            _adres, rhm_vals = _zakres_rh_zakladki(wb.sheets[ws_name])
            wilgotnosc_per_zakladka[ws_name] = any(not _brak_wartosci(v) for v in rhm_vals)

        liczba_z_wilgotnoscia = sum(1 for v in wilgotnosc_per_zakladka.values() if v)
        if liczba_z_wilgotnoscia == 0:
            klasa_wilgotnosci = "brak"
        elif liczba_z_wilgotnoscia == len(wilgotnosc_per_zakladka):
            klasa_wilgotnosci = "pelna"
        else:
            klasa_wilgotnosci = "mieszana"

        _diag_done = False
        for ws_name in working_final_list:
            ws_cal = wb.sheets[ws_name]

            # Przetwornik: wyniki w bloku 'PRZETWORNIK ...' (wiersz 253), nie 239/246.
            if str(ws_cal.range("K10").value or "").strip() == "Przetwornik":
                # Wiersz wg wyjsc przetwornika: t + RH -> 253 (punkt bez RH -> 260),
                # tylko t -> 260, tylko RH -> 267. Wartosci jak w komorkach (format).
                _ma_t = str(ws_cal.range("K15").value or "-").strip() != "-"
                _ma_rh = str(ws_cal.range("K16").value or "-").strip() != "-"
                _rh_tu = wilgotnosc_per_zakladka[ws_name]
                if _ma_rh and not _ma_t:
                    _wiersz = 267
                elif _ma_t and _ma_rh and _rh_tu:
                    _wiersz = 253
                else:
                    _wiersz = 260
                _wart = {}
                for _k in POLA_WIERSZY_PRZETWORNIKA[_wiersz]:
                    _c = ws_cal.range(f"{_k}{_wiersz}")
                    _wart[_k] = tekst_jak_w_komorce(_c.value, _c.number_format)
                punkt = kalibracja_przetwornika(_wart, ws_name, ma_rh=_rh_tu and _ma_rh,
                                                wiersz=_wiersz)
                print(f"    [Kalibracja {ws_name}] przetwornik (wiersz {_wiersz}): "
                      f"t={punkt['wartosc_odn']} "
                      f"I={punkt.get('prad')} tm={punkt.get('zmierzona')} "
                      f"RH={punkt.get('wartosc_odn_RH')} I_RH={punkt.get('prad_RH')} "
                      f"RHm={punkt.get('zmierzona_RH')} U={punkt.get('niepewnosc_RH')}")
                kalibracja.append(punkt)
                continue

            if wilgotnosc_per_zakladka[ws_name]:
                d = ws_cal.range("D239").value
                e = ws_cal.range("E239").value
                f = ws_cal.range("F239").value
                g = ws_cal.range("G239").value
                h = ws_cal.range("H239").value
                ii = ws_cal.range("I239").value
                jj = ws_cal.range("J239").value
                kk = ws_cal.range("K239").value

                if enable_diag and not _diag_done and _brak_wartosci(d):
                    print(f"      [DIAG D239:K239] {ws_cal.range('D239:K239').value!r}")
                    _diag_done = True

                if any(_brak_wartosci(v) for v in (d, f, h, jj)):
                    pas = ws_cal.range("C239:N239").value
                    if isinstance(pas, list):
                        kandydaci = [v for v in pas if not _brak_wartosci(v)]
                        if len(kandydaci) >= 8:
                            d, e, f, g, h, ii, jj, kk = kandydaci[:8]

                print(f"    [Kalibracja {ws_name}] t={d!r} RH={e!r} tm={f!r} RHm={g!r} "
                      f"dt={h!r} dRH={ii!r} Ut={jj!r} URH={kk!r}")
                kalibracja.append({
                    "nazwa":          ws_name,
                    "wartosc_odn":    d,
                    "wartosc_odn_RH": e,
                    "zmierzona":      f,
                    "zmierzona_RH":   g,
                    "poprawka":       h,
                    "poprawka_RH":    ii,
                    "niepewnosc":     jj,
                    "niepewnosc_RH":  kk,
                })
            else:
                d = ws_cal.range("D246").value
                e = ws_cal.range("E246").value
                f = ws_cal.range("F246").value
                g = ws_cal.range("G246").value

                # Diagnostyka posrednich komorek (tylko pierwsza kopia, gdy enable_diag=True).
                if enable_diag and not _diag_done and (d is None or f is None or g is None):
                    print(f"      [DIAG D246] formula={ws_cal.range('D246').formula!r}  value={ws_cal.range('D246').value!r}")
                    print(f"      [DIAG F246] formula={ws_cal.range('F246').formula!r}  value={ws_cal.range('F246').value!r}")
                    print(f"      [DIAG G246] formula={ws_cal.range('G246').formula!r}  value={ws_cal.range('G246').value!r}")
                    for cell_addr in ('H57', 'G137', 'E220', 'G220', 'J220'):
                        rng = ws_cal.range(cell_addr)
                        print(f"      [DIAG {cell_addr}] formula={rng.formula!r}  value={rng.value!r}")
                    _diag_done = True

                # Fallback: szukaj 4 niepustych wartosci w szerszym pasie,
                # bo przy scaleniach dane moga wpasc nie w D:E:F:G.
                if _brak_wartosci(d) or _brak_wartosci(f) or _brak_wartosci(g):
                    pas = ws_cal.range("C246:J246").value
                    if isinstance(pas, list):
                        kandydaci = [v for v in pas if not _brak_wartosci(v)]
                        if len(kandydaci) >= 4:
                            d, e, f, g = kandydaci[:4]

                print(f"    [Kalibracja {ws_name}] REF={d!r}  ZM={e!r}  POP={f!r}  NIEP={g!r}")
                kalibracja.append({
                    "nazwa":       ws_name,
                    "wartosc_odn": d,
                    "zmierzona":   e,
                    "poprawka":    f,
                    "niepewnosc":  g,
                })
        # Data z zakladki — dla punktu domierzonego recznie nie ma jej w protokole.
        for _p in kalibracja:
            _p["K4_zakladki"] = wb.sheets[_p["nazwa"]].range("K4").value
    finally:
        wb.close()
        try:
            app.api.Calculation = -4105  # xlCalculationAutomatic
        except Exception:
            pass
        try:
            app.api.EnableEvents = True
        except Exception:
            pass
    return kalibracja, klasa_wilgotnosci


# =============================================================================
# TWORZENIE KOPII
# =============================================================================

def utworz_kopie(folder, szablon_plik, dane, dane_zakladek, dane_ef, ark_wyniki, f24_per_kopia,
                 folder_wyj=None, odczyt_kalibracji=True):
    """
    Dla każdego rekordu z Strona 2:
      1. Generuje nazwę kopii i kopiuje szablon (shutil.copy2).
      2. Modyfikuje kopie przez xlwings (jeden proces Excel dla wszystkich).
            3. Przywraca w kopiach sciezki linkow zewnetrznych do serwera.
    Zwraca listę nazw utworzonych kopii.

    folder_wyj — gdzie zapisac kopie (domyslnie `folder`); pliki linkowane i tak
    z `folder`. odczyt_kalibracji=False pomija odczyt wynikow do swiadectw
    (krok 6 — arkusz porownawczy swiadectw nie robi).
    """
    sciezka_szablonu = os.path.join(folder, szablon_plik)
    folder_kopii = folder_wyj or folder
    n = len(dane)
    kopie = []
    dane_zakladek_per_kopia = []
    zakresy_per_kopia = []

    # Krok 1: utwórz wszystkie kopie (szybkie kopiowanie pliku)
    for j, rekord in enumerate(dane):
        # numer przyrzadu = jego pozycja w protokole (Przyrzady wzorcowane 1, 2, 3...).
        # Bierzemy go z rekordu, bo po odfiltrowaniu przyrzadow bez pomiarow
        # indeks w petli nie odpowiada juz pozycji na Stronie 2.
        nowa_nazwa = nazwa_kopii(szablon_plik, rekord,
                                 nr_przyrzadu=rekord.get("_nr_przyrzadu", j + 1))
        sciezka_kopii = os.path.join(folder_kopii, _bezpieczna_nazwa_pliku(nowa_nazwa))
        if os.path.exists(sciezka_kopii):
            print(f"  [UWAGA] Plik już istnieje, nadpisuję: {nowa_nazwa}")
        # Przetwornik: kopia z SZABLONU PRZETWORNIKA ('Wyniki' z wiersza 253) —
        # wlasnego z tabeli panelu albo domyslnego. Nazwa kopii zostaje wg szablonu
        # standardowego, wiec nazwa pliku szablonu przetwornika jest dowolna.
        zrodlo = sciezka_szablonu
        _sz = (rekord.get("PRZETWORNIK") or {}).get("_szablon")
        if _sz:
            _sz_sciezka = _sz if os.path.isabs(_sz) else os.path.join(folder, _sz)
            if os.path.exists(_sz_sciezka):
                zrodlo = _sz_sciezka
            else:
                _warn(f"Brak szablonu przetwornika '{_sz}' — kopia '{nowa_nazwa}' "
                      f"z szablonu standardowego ('Wyniki' trzeba poprawic recznie).")
        cc_kopia.kopia_przed_nadpisaniem(sciezka_kopii)
        shutil.copy2(zrodlo, sciezka_kopii)
        kopie.append((j, nowa_nazwa, sciezka_kopii, rekord))

    print(f"  Skopiowano {n} plików. Modyfikuję zakładki i komórki przez Excel COM...")

    # Krok 2: modyfikuj kopie — KAZDA w swiezej sesji Excela.
    # Kopiowanie zakladek z obiektami OLE zostawia w procesie Excela zasoby, ktorych on
    # nie zwalnia; przy kilku kopiach konczylo sie to padem (RPC -2147023170) w trakcie
    # drugiej kopii. Restart procesu miedzy kopiami kosztuje kilka sekund.
    app = None
    linked_wbs = []
    sciezki_linkowane = {}
    dane_kalibracji = []
    klasa_wilg_per_kopia = []
    try:
        _cache_fg = {}
        for j, nowa_nazwa, sciezka_kopii, rekord in kopie:
            print(f"[{j+1:>{len(str(n))}}/{n}] {nowa_nazwa}")
            _zamknij_sesje_excel(app, linked_wbs)
            app, linked_wbs, sciezki_linkowane = _nowa_sesja_excel(folder)
            dane_ef_kopia_surowe = dane_ef[j] if j < len(dane_ef) else []

            if USUWAJ_PUSTE_BLOKI_KOPII_S3:
                aktywne_idx, dane_zakladek_kopia, dane_ef_kopia = _wybierz_aktywne_bloki_kopii(
                    dane_zakladek,
                    dane_ef_kopia_surowe,
                )
                if aktywne_idx and all("wiersz_s3" in zd for zd in dane_zakladek_kopia):
                    # Protokol z przekladkami: bloki nie leza co 5 wierszy — wiersz z odczytu.
                    print("    Aktywne bloki Strona 3 (wiersze): " + ", ".join(
                        f"{zd['wiersz_s3']}-{zd['wiersz_s3'] + BLOK_S3 - 1}"
                        for zd in dane_zakladek_kopia))
                elif aktywne_idx:
                    zakresy = _formatuj_zakresy_wierszy_s3(aktywne_idx, START_ROW_S3, BLOK_S3)
                    print(f"    Aktywne bloki Strona 3 (wiersze): {zakresy}")
                else:
                    print("    [UWAGA] Brak aktywnych blokow Strona 3 dla tej kopii — zostanie tylko arkusz Wyniki.")
                _punkty_przyrzadu = _punkty_pz_przyrzadu(rekord)
                _przed = [zd["nazwa"] for zd in dane_zakladek_kopia]
                dane_zakladek_kopia = _nazwy_zakladek_przyrzadu(dane_zakladek_kopia, _punkty_przyrzadu)
                _zmiany = [f"'{a}' -> '{zd['nazwa']}'" for a, zd in zip(_przed, dane_zakladek_kopia)
                           if a != zd["nazwa"]]
                if _zmiany:
                    print("    Nazwy zakladek wg PZ tego przyrzadu: " + ", ".join(_zmiany))
                if ZAKLADKI_WSZYSTKICH_PUNKTOW_PZ:
                    dane_zakladek_kopia, dane_ef_kopia, _dodane = _dolacz_punkty_z_pz(
                        dane_zakladek_kopia, dane_ef_kopia, _punkty_przyrzadu)
                    if _dodane:
                        _warn(f"Punkty z PZ bez pomiarow tego przyrzadu — puste zakladki do "
                              f"uzupelnienia: {', '.join(_dodane)}", indent="    ")
            else:
                dane_zakladek_kopia = _nazwy_zakladek_przyrzadu(
                    list(dane_zakladek), _punkty_pz_przyrzadu(rekord))
                dane_ef_kopia = list(dane_ef_kopia_surowe)

            dane_zakladek_per_kopia.append(dane_zakladek_kopia)
            f24_val = f24_per_kopia[j] if j < len(f24_per_kopia) else None
            zakresy_srod = _dostosuj_xlwings(app, sciezka_kopii, dane_zakladek_kopia, dane_ef_kopia, rekord, nowa_nazwa, ark_wyniki, f24_val, sciezki_linkowane=sciezki_linkowane, _pierwsza_kopia=(j == 0), _cache_fg=_cache_fg)
            zakresy_per_kopia.append(zakresy_srod)

        if odczyt_kalibracji:
            print("  Odczyt kalibracji po zakonczeniu wypelniania wszystkich kopii...")
        # Swieza sesja rowniez na odczyt kalibracji (poprzednia obrobila ostatnia kopie).
        # Kopie sa juz zapisane — pad Excela tutaj (RPC, np. gdy rownolegle dziala drugi
        # krok 3 i sprzata 'zawieszone' Excele) nie moze konczyc kroku bez swiadectw:
        # swieza sesja i jeszcze jedna proba.
        _zamknij_sesje_excel(app, linked_wbs)
        app = None
        for j, nowa_nazwa, sciezka_kopii, _ in (kopie if odczyt_kalibracji else []):
            print(f"    [Kalibracja {j+1:>{len(str(n))}}/{n}] {nowa_nazwa}")
            for _proba in range(2):
                try:
                    if app is None or _proba:
                        _zamknij_sesje_excel(app, linked_wbs)
                        app, linked_wbs, sciezki_linkowane = _nowa_sesja_excel(folder)
                    kal, klasa = _odczytaj_kalibracje_xlwings(
                        app, sciezka_kopii, ark_wyniki, enable_diag=(j == 0),
                        sciezki_linkowane=sciezki_linkowane)
                    break
                except Exception as _e:
                    if _proba:
                        raise
                    _warn(f"Excel padl przy odczycie kalibracji ({type(_e).__name__}: {_e}) — "
                          f"nowa sesja Excela i ponowna proba.", indent="    ")
            dane_kalibracji.append(kal or [])
            klasa_wilg_per_kopia.append(klasa)
    finally:
        # Zamkniecie sesji odporne na pad Excela — inaczej maskowaloby oryginalny blad
        # i uniemozliwialo przywrocenie linkow ponizej.
        _zamknij_sesje_excel(app, linked_wbs)

        # Przywracanie linkow przez XML — tutaj w finally, żeby wykonało się
        # zawsze (nawet przy crash Excel podczas odczytu kalibracji).
        # ChangeLink() przez xlwings wymuszałoby przeliczenie z nową ścieżką UNC;
        # jeśli serwer jest niedostępny, Excel zapisuje błędy jako cache
        # i inne osoby nie widzą wartości po kliknięciu "Nie" w dialogu aktualizacji.
        if LINKI_SERWEROWE:
            serwery = list(LINKI_SERWEROWE.values())
            print(f"  === Przywracam linki serwerowe w {len(kopie)} plik(ach) ===")
            for s in serwery:
                print(f"      -> {s}")
            for j, nowa_nazwa, sciezka_kopii, _ in kopie:
                print(f"    [{j+1:>{len(str(n))}}/{n}] {nowa_nazwa}")
                try:
                    _przywroc_linki_w_xml(sciezka_kopii, LINKI_SERWEROWE)
                except Exception as exc:
                    _warn(f"Blad przywracania linkow w: {nowa_nazwa}\n"
                          f"        {type(exc).__name__}: {exc}", indent="    ")

    nazwy = [nazwa for (_, nazwa, _, _) in kopie]
    return nazwy, dane_kalibracji, dane_zakladek_per_kopia, klasa_wilg_per_kopia, zakresy_per_kopia


# =============================================================================
# GŁÓWNY PUNKT WEJŚCIA
# =============================================================================

def _main_impl():
    protokol = os.path.join(FOLDER, PROTOKOL_PLIK)
    szablon  = os.path.join(FOLDER, SZABLON_PLIK)

    SEP = "=" * 65

    # --- Walidacja plików wejściowych ---
    if not GENERUJ_EXCEL and not GENERUJ_WORD:
        print("[UWAGA] GENERUJ_EXCEL=False i GENERUJ_WORD=False — brak etapow do wykonania.")
        return

    if not os.path.exists(protokol):
        print(f"[BŁĄD] Plik protokołu nie istnieje:\n  {protokol}")
        return 1
    if GENERUJ_EXCEL and not os.path.exists(szablon):
        print(f"[BŁĄD] Plik szablonu nie istnieje:\n  {szablon}")
        return 1

    # --- Etapy 1-4: odczyt wszystkich danych przez xlwings (Excel COM) ---
    # xlwings uruchamia Excel i odczytuje prawdziwe wyliczone wartości formuł,
    # co rozwiązuje problem None przy data_only=True w openpyxl.
    print(SEP)
    print("ETAP 1-4  Odczyt danych z protokołu (przez Excel COM / xlwings)")
    print(SEP)
    print("  Uruchamiam Excel w tle — proszę czekać…")
    try:
        dane_s2, dane_zakladek, dane_ef, f24_per_kopia = wczytaj_wszystko_xlwings(
            protokol,
            ark_s2=ARKUSZ_STRONA2,
            ark_s3=ARKUSZ_STRONA3,
            start_s2=START_ROW_S2,
            start_s3=START_ROW_S3,
            blok=BLOK_S3,
            start_col_e=START_COL_E_S3,
            start_col_f=START_COL_F_S3,
            krok=KROK_COL_EF,
        )
    except Exception as e:
        print(f"[BŁĄD] Odczyt przez xlwings nie powiódł się: {e}")
        return 1        # panel ma pokazac blad, a nie 'zakonczono OK'

    print(f"  Znaleziono kopii: {len(dane_s2)}")
    if not dane_s2:
        print("[BŁĄD] Brak danych w Strona 2 — skrypt kończy pracę.")
        return 1

    # Przyrzady wyszarzone w calosci na Stronie 3 nie maja po co dostawac kopii
    # ani swiadectwa — wypadaja z obiegu tutaj, zanim ruszy Excel.
    if POMIJAJ_PRZYRZADY_BEZ_DANYCH:
        dane_s2, dane_ef, f24_per_kopia, pominiete = _odfiltruj_przyrzady_bez_danych(
            dane_s2, dane_ef, f24_per_kopia)
        if pominiete:
            print(f"  Pomijam {len(pominiete)} przyrzad(ow) bez aktywnych pomiarow "
                  f"(wszystkie bloki Strona 3 wyszarzone):")
            for nr, rekord in pominiete:
                print(f"    • przyrzad {nr}: {_numer_do_nazwy(rekord) or '(brak nr)'}")
            print(f"  Do przetworzenia zostaje: {len(dane_s2)} przyrzad(ow).")
        if not dane_s2:
            print("[BŁĄD] Zaden przyrzad nie ma aktywnych pomiarow na Stronie 3 — "
                  "nie ma czego generowac. Sprawdz kolory komorek E/F.")
            return

    # Wyswietlacz + wyjscie analogowe tego samego przyrzadu -> jeden arkusz.
    dane_s2, dane_ef, f24_per_kopia, _pary = _polacz_wyswietlacz_z_wyjsciem(
        dane_s2, dane_ef, f24_per_kopia)
    for _rd, _ra in _pary:
        print(f"  [Wyswietlacz + wyjscie] {_numer_do_nazwy(_rd)}: przyrzady "
              f"{_rd['_nr_przyrzadu']} (wyswietlacz) i {_ra['_nr_przyrzadu']} "
              f"({_rd['PRZETWORNIK']['L10']}) ze Strony 2 to jeden przyrzad — jeden arkusz, "
              f"szablon '{SZABLON_TH_PRZETWORNIKA}'.")

    if not dane_zakladek:
        print("[OSTRZEŻENIE] Brak definicji zakładek w Strona 3.")
    else:
        print(f"  Zakładki ({len(dane_zakladek)}):")
        for zd in dane_zakladek:
            print(f"    • {zd['nazwa']}")

    print(f"  Wczytano dane E/F: {len(dane_ef)} kopii × {len(dane_zakladek)} zakładek.")
    print(f"  Wczytano dane F24 (Wyniki): {len(f24_per_kopia)} wartości.")

    dane_zakladek_per_kopia = _zbuduj_dane_zakladek_per_kopia(dane_zakladek, dane_ef, dane_s2)
    nazwy = []
    dane_kalibracji = []
    klasa_wilg_per_kopia = []
    zakresy_per_kopia = []

    # --- Tworzenie i przetwarzanie kopii Excel ---
    if GENERUJ_EXCEL:
        print(SEP)
        print("ETAP 1+2+3+4  Tworzenie kopii i dostosowanie zakładek")
        print(SEP)

        nazwy, dane_kalibracji, dane_zakladek_per_kopia, klasa_wilg_per_kopia, zakresy_per_kopia = utworz_kopie(
            FOLDER, SZABLON_PLIK,
            dane_s2, dane_zakladek, dane_ef,
            ARKUSZ_WYNIKI,
            f24_per_kopia,
        )

        if USUWAJ_PUSTE_BLOKI_KOPII_S3:
            liczby_zakladek = [len(z) for z in dane_zakladek_per_kopia]
            if liczby_zakladek:
                min_z = min(liczby_zakladek)
                max_z = max(liczby_zakladek)
                print(f"  Aktywne zakladki robocze per kopia: min={min_z}, max={max_z}.")

        print(SEP)
        print(
            f"Zakończono etapy Excel. Utworzono {len(nazwy)} kopii. "
            f"Liczba zakładek roboczych jest dobierana per kopia + {ARKUSZ_WYNIKI}."
        )
        print(SEP)
    else:
        print(SEP)
        print("ETAP Excel pominięty (GENERUJ_EXCEL=False)")
        print(SEP)

        nazwy = [nazwa_kopii(SZABLON_PLIK, rekord,
                             nr_przyrzadu=rekord.get("_nr_przyrzadu", j + 1))
                 for j, rekord in enumerate(dane_s2)]
        brakujace = [nazwa for nazwa in nazwy if not os.path.exists(os.path.join(FOLDER, nazwa))]
        if brakujace:
            print("[BŁĄD] Brak gotowych kopii Excel wymaganych do dalszych etapów:")
            for nazwa in brakujace:
                print(f"  - {nazwa}")
            return

        print("  Odczyt kalibracji z istniejacych kopii Excel...")
        dane_kalibracji, klasa_wilg_per_kopia = _odczytaj_kalibracje_dla_istniejacych_kopii(
            FOLDER,
            nazwy,
            ARKUSZ_WYNIKI,
        )

        if GENERUJ_WORD and (SZABLON_WORD_TYLKO_TEMP or SZABLON_WORD_Z_RH or SZABLON_WORD_MIESZANY):
            print("  Obliczam warunki srodowiskowe z istniejacych kopii...")
            zakresy_per_kopia = _oblicz_zakresy_srodowiskowe_z_istniejacych_kopii(
                FOLDER, nazwy, dane_zakladek_per_kopia)

    # --- Etap 7: dokumenty Word (świadectwa wzorcowania) ---
    if not GENERUJ_WORD:
        print("[INFO] Etap 7 pominięty (GENERUJ_WORD=False).")
    elif SZABLON_WORD_TYLKO_TEMP or SZABLON_WORD_Z_RH or SZABLON_WORD_MIESZANY:
        print(SEP)
        print("ETAP 7  Tworzenie świadectw wzorcowania (dokumenty Word)")
        print(SEP)
        nazwy_word = utworz_kopie_word(
            FOLDER, SZABLON_WORD_TYLKO_TEMP, SZABLON_WORD_Z_RH, SZABLON_WORD_MIESZANY,
            dane_s2, nazwy,
            dane_zakladek, dane_kalibracji, NR_SW_POCZATKOWY,
            dane_zakladek_per_kopia=dane_zakladek_per_kopia,
            klasa_wilg_per_kopia=klasa_wilg_per_kopia,
            warunki_per_kopia=zakresy_per_kopia,
            wg_ewid=NR_SW_WG_EWID,
        )
        print(SEP)
        print(f"Zakończono Etap 7. Utworzono {len(nazwy_word)} dokumentów Word.")
        print(SEP)

    # --- Widok paska zakladek — ZAWSZE na koncu, po wszystkich zapisach -------
    # Excel przy zapisie przez COM potrafi skasowac tabRatio z protokolu, a
    # przewijanie paska ustawiane na zywym oknie bywalo nieskuteczne (czesc kopii
    # dostawala firstSheet=6, czyli widoczna tylko zakladka 'Wyniki'). Tutaj
    # poprawiamy to juz w gotowym pliku — patrz cc_widok.py.
    do_poprawy = [protokol] + [os.path.join(FOLDER, n) for n in (nazwy or [])]
    poprawione = sum(1 for p in do_poprawy
                     if cc_widok.wymus_widok(p, TAB_RATIO, pierwszy=0))
    print(f"  [Widok] Pasek zakladek ustawiony w {poprawione} z {len(do_poprawy)} plikow "
          f"(tabRatio={TAB_RATIO}, od pierwszej zakladki).")

def _excel_options_subkey():
    """Zwraca podklucz rejestru Excel\\Options dla zainstalowanej wersji Office."""
    import winreg
    for wer in ("16.0", "15.0", "14.0"):
        sub = rf"Software\Microsoft\Office\{wer}\Excel\Options"
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, sub):
                return sub
        except OSError:
            continue
    return None


def _czytaj_autorecover():
    """Globalne ustawienie AutoRecover Excela: True/False (None = nie udalo sie odczytac)."""
    import winreg
    sub = _excel_options_subkey()
    if not sub:
        return None
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, sub) as k:
            val, _ = winreg.QueryValueEx(k, "AutoRecoverEnabled")
            return bool(val)
    except FileNotFoundError:
        return True   # brak wartosci = Excel domyslnie ma AutoRecover wlaczone
    except OSError:
        return None


def _ustaw_autorecover(wlaczone):
    """Ustawia globalne AutoRecover Excela (rejestr). Cicho ignoruje bledy."""
    import winreg
    sub = _excel_options_subkey()
    if not sub:
        return
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, sub, 0, winreg.KEY_SET_VALUE) as k:
            winreg.SetValueEx(k, "AutoRecoverEnabled", 0, winreg.REG_DWORD, 1 if wlaczone else 0)
    except OSError:
        pass


def _rozmiar_sciezki(p):
    """Rozmiar pliku lub calego folderu w bajtach (bledy -> 0)."""
    if os.path.isfile(p):
        try:
            return os.path.getsize(p)
        except OSError:
            return 0
    total = 0
    for root, _dirs, files in os.walk(p):
        for f in files:
            try:
                total += os.path.getsize(os.path.join(root, f))
            except OSError:
                pass
    return total


def _wyczysc_autorecover_folder():
    """
    Usuwa stare pliki autoodzyskiwania Excela z %AppData%\\Microsoft\\Excel,
    zostawiajac XLSTART (dodatki) oraz pliki *.xlb (ustawienia paskow narzedzi).
    Usuwa tylko elementy starsze niz CZYSC_AUTORECOVER_STARSZE_NIZ_DNI
    (0 = bez ograniczenia wieku). Pliki zablokowane (otwarty Excel) sa pomijane.
    """
    folder = os.path.join(os.environ.get("APPDATA", ""), "Microsoft", "Excel")
    if not os.path.isdir(folder):
        return

    granica = None
    if CZYSC_AUTORECOVER_STARSZE_NIZ_DNI and CZYSC_AUTORECOVER_STARSZE_NIZ_DNI > 0:
        granica = datetime.datetime.now() - datetime.timedelta(days=CZYSC_AUTORECOVER_STARSZE_NIZ_DNI)

    usuniete = 0
    zwolnione = 0
    pominiete_swieze = 0
    for nazwa in os.listdir(folder):
        if nazwa.upper() == "XLSTART" or nazwa.lower().endswith(".xlb"):
            continue
        pelna = os.path.join(folder, nazwa)
        try:
            mtime = datetime.datetime.fromtimestamp(os.path.getmtime(pelna))
        except OSError:
            continue
        if granica is not None and mtime >= granica:
            pominiete_swieze += 1
            continue  # zbyt swieze — moze byc potrzebne (reczne odzyskiwanie)
        try:
            rozmiar = _rozmiar_sciezki(pelna)
            if os.path.isdir(pelna):
                shutil.rmtree(pelna, ignore_errors=True)
            else:
                os.remove(pelna)
            usuniete += 1
            zwolnione += rozmiar
        except OSError:
            pass  # plik zablokowany przez otwarty Excel — pomijamy

    if usuniete:
        print(f"  [AutoRecover] Usunieto {usuniete} starych elementow odzyskiwania "
              f"({zwolnione // (1024 * 1024)} MB).")
    if pominiete_swieze:
        print(f"  [AutoRecover] Zachowano {pominiete_swieze} swiezych elementow "
              f"(< {CZYSC_AUTORECOVER_STARSZE_NIZ_DNI} dni — mozliwe reczne odzyskiwanie).")


def main():
    # Skrypt wylacza AutoRecover tylko NA CZAS swojej pracy (instancje Excela nie
    # tworza plikow .xar — nawet przy ewentualnej awarii nie zostaje smieci w
    # %AppData%\Microsoft\Excel). Preferencje uzytkownika dla RECZNEJ pracy w
    # Excelu zapamietujemy tutaj i przywracamy w finally.
    _ar_user = _czytaj_autorecover()

    # Sprzatanie nagromadzonych plikow autoodzyskiwania PRZED uruchomieniem Excela
    # (inaczej Excel probuje je odzyskac przy starcie i potrafi paść).
    if CZYSC_AUTORECOVER:
        try:
            _wyczysc_autorecover_folder()
        except Exception as e:
            print(f"  [AutoRecover] Sprzatanie pominieto: {type(e).__name__}: {e}")

    # Excele bez okna, ktore zostaly po przerwanym/zawieszonym przebiegu, blokuja
    # protokol i kopie. Excel uzytkownika ma okno — nie jest ruszany (cc_excel).
    if SPRZATAJ_ZAWIESZONE_EXCELE:
        cc_excel.sprzataj_zawieszone_excele()

    try:
        return _main_impl()
    finally:
        if _ar_user is not None:
            _ustaw_autorecover(_ar_user)


if __name__ == "__main__":
    sys.exit(main())
