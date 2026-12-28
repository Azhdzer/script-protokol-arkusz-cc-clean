# -*- coding: utf-8 -*-
"""
generuj_obserwacje.py

Tworzy arkusz obserwacji CC na podstawie pliku TXT z danymi pomiarowymi.

1. Nazwa pliku TXT  → numer pomiaru (po dacie i czasie) → nazwa kopii szablonu
2. Kopia szablonu: xxx → numer pomiaru
3. Parsowanie pliku TXT:
       A8  – czujnik wzorcowy (tekst po ':')
       A15+ – dane pomiarowe (sep: Tab / Średnik / Przecinek), kolumny A:L
4. Dane A15:L(ostatni) → kopia szablonu A2:L(ostatni)
5. J1  – podmiana wzorca "Pt100-XX" na czujnik z pliku
6. N92 – aktualna data
7. O92 – podpis
8. Analiza stabilności:
       - szuka okna po 1.5h stabilnym B+C (rozgrzewka)
       - filtruje wiersze wg kryteriów K (punkt rosy) i L (temperatura)
       - wybiera 5-minutowe okno z najmniejszym rozrzutem K
       - koloruje okno na zielono (#E2EFDA)
       - wybiera 5 wierszy reprezentacyjnych (1/min, blisko granicy minutowej)
         i oznacza je ciemniejszą zielenią (#A9D08E) + pogrubienie
"""

import os
import re
import math
import bisect
import shutil
import zipfile
import datetime
import statistics
from copy import copy as _copy_obj
import openpyxl
from openpyxl.styles import PatternFill, Font, Border
from openpyxl.styles.numbers import is_date_format
from openpyxl.utils import get_column_letter, column_index_from_string

import pz_dane   # wspolny modul: dane przyrzadow z PZ + Zestawienie
import cc_config as C   # rejestr ustawien + odczyt zmiennych srodowiskowych z panelu
import cc_widok   # widok paska zakladek w gotowych plikach .xlsx
import cc_wykresy   # mini-wykresy punktow obok punktow i na zakladce 'Wykresy'
import cc_excel
import cc_kopia   # kopia zapasowa przed nadpisaniem protokolu / obserwacji   # wlasne instancje Excela — zamykamy tylko je

# =============================================================================
# KONFIGURACJA
#
# Wszystkie wartosci ponizej ustawia sie w PANELU (app_gui.py) — to, co widzisz
# w kodzie, to tylko wartosci DOMYSLNE uzywane przy recznym uruchomieniu skryptu.
# Panel podaje je przez zmienne srodowiskowe (nazwy w nawiasach przy C.*).
# =============================================================================

FOLDER           = os.environ.get("CC_FOLDER") or \
                   r"C:\Users\artisom.azhdzer\Desktop\Script protokoł - arkusz CC"
TXT_FILENAME     = ""
# Wiele plikow TXT jednego (przerwanego) pomiaru — zostana rozparsowane i
# sklejone w jeden ciag. Pusta lista => uzywany jest pojedynczy TXT_FILENAME.
# Panel GUI podaje liste przez zmienna OBS_TXT_FILES (rozdzielona ';').
TXT_FILENAMES    = []
TEMPLATE         = C.tekst("OBS_TEMPLATE",   "xxx_LA_TH_2026 - obserwacje CC.xlsx")
CC04_TEMPLATE    = C.tekst("OBS_CC04_TEMPLATE", "szablon_LA_TH_2026 - obserwacje.xlsx")
PROTOKOL_CC_TEMPLATE   = C.tekst("OBS_PROT_CC",   "xxx_LA_TH_2026 - protokół CC.xlsx")
PROTOKOL_CC04_TEMPLATE = C.tekst("OBS_PROT_CC04", "xxx_LA_TH_2026 - protokół CC-04.xlsx")
PODPIS           = C.tekst("OBS_PODPIS", "Artsiom Azhdzer")      # 'Pomiary wykonal(a)'
PODPIS_SPRAWDZIL = C.tekst("OBS_PODPIS_SPR", "Marek Szpakowski") # 'Protokol sprawdzil(a)'
# rozgrzewka: gdy odczyty nie wejda w widelki, okno od tego czasu od poczatku punktu
STABILIZACJA_MIN  = C.minuty("OBS_STAB_MIN", datetime.timedelta(hours=2))

# Dobor okna analizy: liczymy od momentu, gdy ODCZYTY komory wejda w widelki wokol nastaw:
#   • temperatura: |Todczytana - Tzadana| <= PROG_WEJSCIA_TEMP  (°C, bezwzglednie),
#   • wilgotnosc  : |RHodczytana - RHzadana| w granicach PROG_WEJSCIA_RH_PROC %  (wzglednie),
# i odliczamy STABILIZACJA_PO_RH (2h). Okno = od tego czasu do konca punktu (tam 5 reprezentantow).
# WAZNE: gdy punkt trzymany jest ~2h, samo 2h "zjadloby" caly punkt — dlatego start
# jest cofany tak, by na koncu punktu zostal zawsze ogon pomiarowy MIN_OKNO_ANALIZY.
# Punkt tylko-temperatura: liczy sie samo wejscie temperatury w widelki.
STABILIZACJA_PO_RH    = C.minuty("OBS_STAB_PO_RH", datetime.timedelta(hours=2))
PROG_WEJSCIA_TEMP     = C.liczba("OBS_PROG_T", 0.4)   # +-0.4 °C (bezwzglednie) od Tzadana
PROG_WEJSCIA_RH_PROC  = C.liczba("OBS_PROG_RH", 3.0)  # +-3% (wzglednie) od RHzadana
# gwarantowany ogon pomiarowy na koncu punktu (nigdy 0)
MIN_OKNO_ANALIZY      = C.minuty("OBS_MIN_OKNO", datetime.timedelta(minutes=15))
# Odstep 5 reprezentantow od KONCA punktu (zmiany nastawy). Na styku komora
# zaczyna juz przechodzic do kolejnego punktu, a 15-minutowe rozrzuty lapia
# probki zza granicy — odczyty wychodza rozmazane. 5 min, bo zegary przyrzadow potrafia
# spozniac sie o ~2 min wzgledem komory (ich "14:10" to juz przejscie z 14:12).
ODSTEP_OD_KONCA_PUNKTU = C.minuty("OBS_ODSTEP_KONIEC", datetime.timedelta(minutes=5))
# Korekta nastawy T w trakcie punktu (37 -> 37,4, by lepiej trafic w punkt) nie zaczyna
# nowego punktu, gdy miesci sie w tej tolerancji od nastawy poczatkowej. 0 = kazda zmiana.
TOL_KOREKTY_NASTAWY_T = C.liczba("OBS_KOREKTA_T", 0.5)
# Nastawa trzymana krocej to krok rampy komory (co ~35 s), a nie punkt — nie moze byc
# nastawa odniesienia dla korekty (zlecenie 233/240: rampa -26,6 -> -27,0 -> -27,3, potem
# korekta -27,6 liczona od -27,0 = 0,6 °C rozcinala punkt na dwa).
MIN_CZAS_NASTAWY_ODNIESIENIA = datetime.timedelta(minutes=5)
# Zerwanie stabilnosci PRZED zmiana nastawy (zlecenie 243, 25 °C / 94 %): komora uciekla
# o 14:10, zmiana nastawy dopiero o 14:28. Rozrzuty 15-minutowe patrza tylko wstecz, wiec
# o 14:10 byly jeszcze w kryterium i okno 14:06-14:10 lapalo poczatek ucieczki. Dlatego
# okno ocenia sie RAZEM z tym, co stalo sie tyle minut PO nim, a kryterium musi byc
# wtedy caly czas spelnione. 7 min = 5 min jak przy zmianie nastawy + 2 min, o ktore
# spozniaja sie zegary przyrzadow (zerwanie widac w rozrzucie z opoznieniem).
SPOKOJ_PO_OKNIE = C.minuty("OBS_SPOKOJ_PO", datetime.timedelta(minutes=7))
# Ocena okna = jego najgorszy rozrzut w % kryterium (K do progu, L do 0,1 °C). Okna do
# SPOKOJNE_OKNO_PROC sa wszystkie dobre — z nich bierzemy NAJPOZNIEJSZE, bo przyrzad mial
# wiecej czasu, zeby dojsc do nastaw. Gdy punkt jest niespokojny i takich okien nie ma:
# najpozniejsze z ocena najwyzej o ZAPAS_STABILNOSCI_PROC gorsza od najlepszej.
# Oba 0 = dokladnie najstabilniejsze okno punktu.
SPOKOJNE_OKNO_PROC = C.liczba("OBS_SPOKOJNE_OKNO", 50.0)
ZAPAS_STABILNOSCI_PROC = C.liczba("OBS_ZAPAS_STAB", 20.0)
# Okno na poczatku zmiany: rozrzut w oknie i 7 min po nim wiekszy niz na starcie okna
# (15 min przed nim) o wiecej niz tyle % kryterium = komora juz schodzi z nastaw.
# Takie okna odpadaja, gdy sa inne (zlecenie 243, 01.12, 60,4 °C / 91,5 %: rowno do 22:05,
# potem dolek RH — wybrane bylo 22:06-22:10, na zboczu).
NARASTANIE_PROC = C.liczba("OBS_NARASTANIE", 20.0)
# Najrowniejszy wzorzec (zlecenie 243, 03.12, 25 °C / 92 %): trzy okna mialy ta sama ocene
# K/L (60 %), a najpozniejsze konczylo sie juz na poczatku dolka — w 5 wierszach 96,3..97,0 %RH,
# minute wczesniej 96,7..96,9. K i L patrza 15 min wstecz, wiec takiego dolka jeszcze nie widza.
# Ze spokojnych okien (SPOKOJNE_OKNO_PROC / ZAPAS_STABILNOSCI_PROC) bierzemy wiec to, w ktorym
# wzorzec w 5 wierszach jest najrowniejszy — jak na wykresie punktu: wilgotnosc wzorcowa (%rh),
# w punkcie tylko-temperatura czujniki Pt100 (0,1 %RH / 0,01 °C).
# Wylaczone = najpozniejsze spokojne okno, jak wczesniej.
ROWNE_OKNO = C.flaga("OBS_ROWNE_OKNO", True)
# Rozrzut wiekszy od najmniejszego najwyzej o tyle to nadal 'rowno' — z takich okien bierzemy
# NAJPOZNIEJSZE (przyrzady dluzej dochodza do nastaw). Jeden krok wskazania wzorca: bez tego
# roznica 0,0 / 0,1 %RH (szum ostatniej cyfry) cofala okno nawet o godzine (22.11, 35 °C).
# 0 = scisle najrowniejsze okno.
ROWNE_TOL_RH = C.liczba("OBS_ROWNE_TOL_RH", 0.1)
ROWNE_TOL_T = C.liczba("OBS_ROWNE_TOL_T", 0.01)
# zakres T [°C] charakterystyczny dla suszenia
SUSZENIE_T_ZAKRES = (C.liczba("OBS_SUSZ_T_MIN", 21.0), C.liczba("OBS_SUSZ_T_MAX", 27.0))
SUSZENIE_RH_MAX   = C.liczba("OBS_SUSZ_RH_MAX", 50.0)  # max RH [%] — ponizej tej wartosci punkt moze byc suszeniem

# Wybor punktow wg PZ ('Zakres wzorcowania'). Jeden wsad komory obsluguje czesto KILKA
# zlecen, wiec w obserwacji sa tez punkty z innych PZ. Gdy znamy liste punktow zamowionych,
# bierzemy do protokolu WYLACZNIE je (z powtorzeniami — np. drugi punkt 50 % na histereze),
# a reszte pomijamy. Ponizsze tolerancje dopasowuja nastawy komory do wartosci z PZ
# (np. PZ '25 C / 30 %' -> nastawa komory 25,0 / 28,0).
WYBIERAJ_PUNKTY_WG_PZ = C.flaga("OBS_PZ_PUNKTY", True)
# Wszystkie punkty wsadu, nie po jednym na punkt z PZ (zlecenie 242/262, 17-21.12: zakres
# przejechany dwa razy — 23/10, 30, 60, 84,5, 60 i drugi raz 23/15, 60, 84,5, 60, potem
# 10 i 35 °C; protokol mial 6 z 11 punktow, a przyrzady ze zdjec bywaja odczytane tylko
# w niektorych przejsciach). Pomijane tylko suszenie (_indeksy_suszenia).
WSZYSTKIE_PUNKTY = C.flaga("OBS_WSZYSTKIE_PUNKTY", True)
TOL_PUNKT_T  = C.liczba("OBS_TOL_PUNKT_T", 1.5)    # [st.C] dopuszczalna roznica nastawy od punktu z PZ
TOL_PUNKT_RH = C.liczba("OBS_TOL_PUNKT_RH", 4.0)   # [%RH]  dopuszczalna roznica nastawy od punktu z PZ

# Folder z zunifikowanymi plikami wynikow (z analizuj_excele.py)
WYNIKI_FOLDER = C.sciezka("ANL_OUTPUT", "wyniki", FOLDER)

# Dane przyrzadow: PDFy "Potwierdzenie zamowienia" (PZ/) + Zestawienie rozdzielczosci.
PZ_FOLDER        = C.sciezka("CC_PZ_FOLDER", "PZ", FOLDER)
# Przetworniki z panelu (tabela PRZETWORNIKI) — patrz pz_dane.przetworniki_z_tabeli.
TABELA_PRZETWORNIKOW = C.tabela("PRZETWORNIKI", [])
# Pliki multimetru z wyjsciami przetwornikow (np. eksport 1586A 'dat00001.csv').
PLIKI_PRZETWORNIKOW = C.lista("OBS_PRZETW_PLIKI", [])
# Folder logow kroku 1 — tam tez bywa eksport multimetru przetwornikow.
FOLDER_LOGOW = C.sciezka("ANL_INPUT", "excel_do_analizy", FOLDER)
ZESTAWIENIE_PLIK = C.sciezka("CC_ZESTAWIENIE",
                             "Zestawienie wzorcowanych przyrządów.xlsx", FOLDER)

# --- ZDJECIA (foto) punktow pomiarowych --------------------------------------
# KOPIUJ_FOTO=True: dla KAZDEGO wybranego punktu kopiujemy zdjecia odpowiadajace
# czasom jego 5 wierszy reprezentacyjnych (te podswietlone w obserwacji).
# Czas zdjecia czytany z NAZWY pliku (np. '2026-07-23_16.12.51.jpg'); gdy nazwa nie
# zawiera czasu — z daty modyfikacji pliku.
KOPIUJ_FOTO      = C.flaga("OBS_FOTO", False)
FOTO_ZRODLO      = C.tekst("OBS_FOTO_ZRODLO", r"\\83b\Zdjęcia")  # folder ZRODLOWY ze zdjeciami
FOTO_FOLDER      = C.sciezka("OBS_FOTO_CEL", "foto", FOLDER)  # folder DOCELOWY
FOTO_TOLERANCJA  = C.minuty("OBS_FOTO_TOL", datetime.timedelta(minutes=1))  # max odchylka czasu zdjecia od wiersza
FOTO_ROZSZERZENIA = ('.jpg', '.jpeg', '.png', '.bmp')

# Kolumna startowa dla danych srodowiskowych z wynikow w Strona 3
#   CC:   Q = 17  (temperatura=Q, wilgotnosc=R)
#   CC04: S = 19  (temperatura=S, wilgotnosc=T)
WYNIKI_START_COL_CC   = 17   # Q
WYNIKI_START_COL_CC04 = 19   # S

# Pierwszy wiersz tabeli przyrzadow na Stronie 2 (przyrzad i -> wiersz 11+i).
# Naglowek pary kolumn w Stronie 3 (wiersz 12) pokazuje nr fabryczny tego przyrzadu:
#   para 1 -> ='Strona 2'!$E$11,  para 2 -> $E$12, ...
WIERSZ_1_PRZYRZADU_S2 = 11

# Maksymalna tolerancja przy dopasowaniu timestampow [minuty; ulamki dozwolone,
# np. 0.5 = 30 s]. To PROG ODRZUCENIA, nie okno wyszukiwania: algorytm zawsze
# bierze najblizszy rekord loggera, a ta wartosc decyduje, kiedy uznac, ze plik
# nie pasuje do tego wzorcowania. Faktyczna odchylke widac w logu.
#
# Loggery ustawiane sa na zapis co 1 min, wiec typowa odchylka to sekundy.
# Zapas do 3 min pokrywa przerwy w zapisie (Aranet / Efento potrafia pominac
# 2-3 probki pod rzad). Wczesniej bylo tu 30 min — przy punkcie trwajacym 2 h
# pozwalalo to po cichu wziac odczyt z zupelnie innej fazy punktu.
WYNIKI_TOLERANCJA_MIN = C.liczba("OBS_TOL", 3.0)

# Kolumny bez zadnych danych (nieuzyte kanaly multimetru) nie sa w ogole
# wpisywane do arkusza obserwacji — tabela jest ciagla, bez dziur. Analizy ani
# protokolu to nie dotyczy: obie pracuja na sparsowanych wierszach w pamieci,
# a nie na kolumnach arkusza. Odwolania wykresow sa przeliczane po przesunieciu.
POMIJAJ_PUSTE_KOLUMNY = C.flaga("OBS_POMIJAJ_PUSTE_KOL", True)

# Mini-wykres obok kazdego punktu i komplet wykresow na zakladce 'Wykresy'.
WYKRESY_PUNKTOW = C.flaga("OBS_WYKRESY", True)

# Szerokosc paska zakladek w zapisanych plikach — ta sama zasada co w kroku 3
# (jedno ustawienie panelu). Szczegoly: cc_widok.py.
TAB_RATIO_ZAKLADEK = C.liczba("GEN_TAB_RATIO", cc_widok.TAB_RATIO_DOMYSLNY)

# Maksymalna roznica miedzy odczytem przyrzadu a nastawa komory [st.C].
# Sam czas NIE wystarcza do przypisania pliku wynikow do pomiaru: w tej samej dobie
# moze trwac inne wzorcowanie w DRUGIEJ komorze (inne zlecenie). Przyrzad lezacy w
# NASZEJ komorze musi pokazywac mniej wiecej jej nastawe — pliki, ktore tego nie
# spelniaja, sa odrzucane (inaczej do protokolu trafiaja obce dane).
MAX_ROZNICA_PRZYRZAD_C = C.liczba("OBS_MAX_ROZN_PRZYRZAD", 5.0)

# Korekta ZEGARA loggera. Tanie loggery (np. Tempmate) bywaja rozjechane w czasie o
# godziny — wtedy dane trafialyby do zlego punktu. Gdy odczyty nie zgadzaja sie z
# nastawami, skrypt porownuje PROFIL temperatury loggera z profilem komory, wykrywa
# przesuniecie i koryguje je (glosno raportujac w logu). Wartosci pozostaja oryginalne
# — korygowany jest wylacznie czas dopasowania.
KOREKTA_ZEGARA          = C.flaga("OBS_KOREKTA_ZEGARA", True)
KOREKTA_ZEGARA_MAX_MIN  = C.calk("OBS_KZ_MAX", 360)   # maksymalne szukane przesuniecie [min] (+/-)
KOREKTA_ZEGARA_KROK_MIN = C.calk("OBS_KZ_KROK", 5)    # rozdzielczosc szukania [min]

# Filtr zgodnosci NASTAWY z ODCZYTEM komory:
#   B = Tzadana  vs  D = Todczytana   (temperatura)
#   C = RHzadana vs  E = RHodczytana  (wilgotnosc)
# Gdy komora NIE osiagnela nastawy, to nie jest punkt pomiarowy tylko przejscie/
# suszenie (np. 10h schladzania 35->24 st.C przy nastawie 23) — taki segment jest
# POMIJANY (nie trafia ani do obserwacji jako punkt, ani do protokolu).
# Uwaga: sam prog wzgledny [%] jest zbyt ostry przy malych nastawach (np. RH 8%:
# 10% = zaledwie 0,8 %RH), dlatego odczyt uznajemy za zgodny, gdy miesci sie w
# progu WZGLEDNYM **albo** w tolerancji BEZWZGLEDNEJ ponizej.
FILTR_NASTAWA_ODCZYT = C.flaga("OBS_FILTR", True)
MAX_ROZNICA_PROCENT  = C.liczba("OBS_PROG", 10.0)   # dozwolona wzgledna roznica |nastawa-odczyt|/nastawa * 100
TOL_ABS_TEMP = C.liczba("OBS_TOL_ABS_T", 1.0)   # [st.C]  odczyt w tych granicach od nastawy = zgodny
TOL_ABS_RH   = C.liczba("OBS_TOL_ABS_RH", 2.0)  # [%RH]   odczyt w tych granicach od nastawy = zgodny

# =============================================================================

FILL_LIGHT = PatternFill(fill_type='solid', fgColor='E2EFDA')  # jasna zieleń
FILL_DARK  = PatternFill(fill_type='solid', fgColor='A9D08E')  # ciemna zieleń
# Punkt, ktory NIE przeszedl kryterium (wybrany awaryjnie „najblizej po czasie"):
FILL_WARN_LIGHT = PatternFill(fill_type='solid', fgColor='FCE4D6')  # jasny pomaranczowy (blok)
FILL_WARN_DARK  = PatternFill(fill_type='solid', fgColor='F4B183')  # pomaranczowy (reprezentanci)


_RE_TXT_DATA_PRZED = re.compile(r'\d{4}-\d{2}-\d{2} \d{2}\.\d{2}[ _](.+)')
# OdczytTH 2.13: numer zlecenia PRZED data — '243_LA_TH_2026-12-15 13.16'
_RE_TXT_NUMER_PRZED = re.compile(
    r'\s*(.+?)_LA_[A-Z]+_?\d{4}-\d{2}-\d{2}[ _]\d{2}\.\d{2}(?:\.\d{2})?\b', re.I)
_RE_TXT_ZLECENIE = re.compile(r'^\s*"?Zlecenie\s*:\s*([^\t"\r\n]+)', re.I)
_RE_TXT_DATA = re.compile(r'\d{4}-\d{2}-\d{2}[ _]\d{2}\.\d{2}')


def parse_measurement_id(filename: str) -> str:
    """
    Numer pomiaru z nazwy pliku TXT:
      '2026-12-11 13.13_263.txt'              -> '263'      (OdczytTH do 2.12)
      '2026-10-01 08.00 119_141_147.txt'      -> '119_141_147'
      '243_LA_TH_2026-12-15 13.16.txt'        -> '243'      (OdczytTH 2.13)
      '242, 265_LA_TH_2026-12-15 13.16.txt'   -> '242, 265'
    """
    base = os.path.splitext(filename)[0]
    # Najpierw uklad 2.13 — inaczej '243_LA_TH_2026-12-15 13.16 (2)' dawalo numer '(2)'.
    m = _RE_TXT_NUMER_PRZED.match(base) or _RE_TXT_DATA_PRZED.search(base)
    if not m:
        raise ValueError(f"Nierozpoznany format nazwy pliku: {filename!r} — oczekiwane "
                         f"'RRRR-MM-DD GG.MM_<zlecenie>.txt' albo "
                         f"'<zlecenie>_LA_TH_RRRR-MM-DD GG.MM.txt'")
    return m.group(1).strip()


def numer_pomiaru(path: str) -> str:
    """
    Numer pomiaru pliku TXT: z nazwy (parse_measurement_id), a gdy nazwa ma inny uklad —
    z linii 'Zlecenie: 243' w naglowku pliku (OdczytTH zapisuje ja w kazdym pliku).
    """
    try:
        return parse_measurement_id(os.path.basename(path))
    except ValueError as blad:
        try:
            for linia in open_txt(path)[:5]:
                m = _RE_TXT_ZLECENIE.match(linia)
                if m and m.group(1).strip():
                    print(f"  [TXT] Nazwa '{os.path.basename(path)}' bez numeru pomiaru w znanym "
                          f"ukladzie — numer z naglowka pliku: {m.group(1).strip()}")
                    return m.group(1).strip()
        except OSError:
            pass
        raise blad


def _klucz_chronologiczny_txt(path):
    """Sortowanie TXT wg daty i godziny z nazwy — w obu ukladach nazw (patrz parse_measurement_id)."""
    nazwa = os.path.basename(path).lower()
    m = _RE_TXT_DATA.search(nazwa)
    return (m.group(0).replace("_", " ") if m else "", nazwa)


def open_txt(path: str):
    """Otwiera plik TXT próbując kolejnych kodowań."""
    for enc in ('cp1250', 'utf-8-sig', 'utf-8', 'latin-1'):
        try:
            with open(path, encoding=enc) as f:
                return f.readlines()
        except UnicodeDecodeError:
            continue
    with open(path, encoding='utf-8', errors='replace') as f:
        return f.readlines()


def parse_txt(path: str):
    """
    Zwraca (sensor_name, rows):
      sensor_name – tekst po ':' z linii 8 (indeks 7)
      rows        – lista list[str] z linii 15+ (indeks 14+), pierwsze 12 kolumn (A:L)
    """
    lines = open_txt(path)

    # Linia 8 (indeks 7): "Czujnik wzorcowy: Pt100-11" albo — gdy stanowisko podaje
    # takze wejscie multimetru — "Czujnik wzorcowy: Pt100-31; Wejscie pomiarowe Ch: 001".
    # Nazwa czujnika trafia do J1 i do naglowkow kolumn przez podmiane wzorca
    # 'Pt100-XX', wiec musi byc SAMYM numerem czujnika, bez ogona z kanalem.
    if len(lines) > 7:
        sensor_line = lines[7].strip()
        m_pt = re.search(r'Pt100-\d+', sensor_line)
        if m_pt:
            sensor_name = m_pt.group(0)
        else:
            sensor_name = (sensor_line.split(':', 1)[1].strip()
                           if ':' in sensor_line else sensor_line)
    else:
        sensor_name = ''

    # Linia 15 i niżej (indeks 14+): dane pomiarowe
    rows = []
    for line in lines[14:]:
        line = line.strip()
        if not line:
            continue
        parts = re.split(r'[;\t,]', line)
        row = parts[:12]
        while len(row) < 12:
            row.append('')
        rows.append(row)

    return sensor_name, rows


_RE_KOLUMNA_KANALU = re.compile(r'^Ch\s*(\d{1,4})$', re.I)


def kanaly_z_naglowka(lines):
    """
    Oznaczenia kanalow multimetru z wiersza naglowka kolumn, DOKLADNIE tak jak
    zapisano je w pliku (z zerami wiodacymi) i w kolejnosci wystapienia:
        'Ch101;...;Ch108' -> ['101', ..., '108']
        'Ch001'           -> ['001']
    Pisownia jest potrzebna, bo tak samo nazywaja sie kolumny 'tempCh001'
    i 'roztempCh001' — po niej szukamy ich w pliku.
    """
    for line in lines:
        if line.strip().lower().startswith('data czas'):
            nazwy = [c.strip() for c in re.split(r'[;\t,]', line.strip())]
            return [m.group(1) for m in
                    (_RE_KOLUMNA_KANALU.match(n) for n in nazwy) if m]
    return []


# Przetwornik wzorcowany przez wyjscie analogowe, mierzone multimetrem:
#   'Przetwornik U; Wejscie pomiarowe Ch: 105'   (U — napiecie, I — prad)
# To PRZYRZAD WZORCOWANY, a nie czujnik wzorcowy. Zlecenie 219: PTU303 rejestruje
# swoje odczyty (plik logera) i jednoczesnie ma wyjscia 0-5 V — Ch105 temperatura,
# Ch115 wilgotnosc. Kanal 105 zajmowal miejsce czujnika wzorcowego Pt100, a 115
# (spoza ukladu 101-108) przepadal.
_RE_PRZETWORNIK = re.compile(r'Przetwornik\s*([UI])?\b[^\n]*?Ch\s*:\s*(\d{1,4})', re.I)


def kanaly_przetwornikow(lines):
    """
    Kanaly przetwornikow z naglowka pliku, w kolejnosci linii:
        [('105', 'U'), ('115', 'U')]
    Oznaczenie kanalu — dokladnie jak w naglowku kolumn ('Ch105'), zeby po nim
    znalezc kolumne. Plik bez linii 'Przetwornik' -> [].
    """
    w_pliku = {}
    for surowy in kanaly_z_naglowka(lines):
        try:
            w_pliku.setdefault(int(surowy), surowy)
        except ValueError:
            continue
    wynik, widziane = [], set()
    for line in lines:
        if line.strip().lower().startswith('data czas'):
            break
        m = _RE_PRZETWORNIK.search(line)
        if not m:
            continue
        nr = int(m.group(2))
        if nr in widziane:
            continue
        widziane.add(nr)
        wynik.append((w_pliku.get(nr, m.group(2)), (m.group(1) or 'U').upper()))
    return wynik


# Eksport multimetru 1586A (i podobnych): 'Record #;Time;Ch 001 (ADC);Ch 221 (ADC);...'
# ADC = prad w AMPERACH (0.00672924 A = 6.72924 mA), VDC = napiecie w V. Kolumna
# '(mA)' — gdy operator juz przeliczyl — brana wprost (ma pierwszenstwo przed ADC).
_RE_KOL_MULTIMETRU = re.compile(r'^Ch\s*(\d{1,4})\s*\(\s*(ADC|mADC|mA|VDC|V|A)\s*\)$', re.I)
_NAZWY_KOLUMNY_CZASU = ('time', 'czas', 'date/time', 'data czas', 'datetime', 'data i czas')


def wczytaj_plik_multimetru(path):
    """
    Plik multimetru z wyjsciami przetwornikow -> (czasy, kanaly):
      czasy  — lista datetime (None dla nieczytelnych),
      kanaly — {'001': ([wartosci w mA albo V], 'I' | 'U'), ...}
    """
    lines = open_txt(path)
    naglowek_i, komorki, sep = None, None, ';'
    for i, line in enumerate(lines):
        for sep_k in (';', '\t', ','):
            c = [x.strip().strip('"') for x in line.rstrip('\r\n').split(sep_k)]
            if any(_RE_KOL_MULTIMETRU.match(x) for x in c):
                naglowek_i, komorki, sep = i, c, sep_k
                break
        if naglowek_i is not None:
            break
    if naglowek_i is None:
        return [], {}

    kol_czasu = next((j for j, x in enumerate(komorki)
                      if x.lower() in _NAZWY_KOLUMNY_CZASU), None)
    # kanal -> (indeks kolumny, mnoznik, typ); '(mA)' wygrywa z '(ADC)'
    zrodla = {}
    for j, x in enumerate(komorki):
        m = _RE_KOL_MULTIMETRU.match(x)
        if not m:
            continue
        kanal, jedn = m.group(1), m.group(2).lower()
        if jedn in ('adc', 'a'):
            zr, prior = (j, 1000.0, 'I'), 1
        elif jedn in ('madc', 'ma'):
            zr, prior = (j, 1.0, 'I'), 2
        else:
            zr, prior = (j, 1.0, 'U'), 1
        if kanal not in zrodla or prior > zrodla[kanal][1]:
            zrodla[kanal] = (zr, prior)

    czasy = []
    kanaly = {k: ([], zr[2]) for k, (zr, _p) in zrodla.items()}
    for line in lines[naglowek_i + 1:]:
        c = [x.strip().strip('"') for x in line.rstrip('\r\n').split(sep)]
        if len(c) < 2 or not any(c):
            continue
        t = None
        if kol_czasu is not None and kol_czasu < len(c):
            t = _s_to_dt(c[kol_czasu])
        if t is None:
            t = next((d for d in (_s_to_dt(x) for x in c[:3]) if d is not None), None)
        if t is None:
            continue
        czasy.append(t)
        for k, ((j, mnoznik, _typ), _p) in zrodla.items():
            v = _s_to_float(c[j]) if j < len(c) else None
            kanaly[k][0].append(None if v is None else v * mnoznik)
    return czasy, kanaly


def dolacz_przetworniki_z_plikow(rows, sciezki, tol_min=None):
    """
    Dokleja do `rows` kolumny z plikow multimetru (po jednej na kanal), dopasowane
    po czasie do wierszy obserwacji. Plik z czasem co do MINUTY (bez sekund) —
    wiersz bierze probke z NAJBLIZSZEJ minuty (13:21:59 -> 13:22, jak przy recznym
    przepisywaniu w zleceniu 230); z sekundami — najblizsza w tolerancji.
    Zwraca liste (kanal, 'I'|'U', indeks w rows, nazwa pliku).
    """
    import bisect
    if not rows or not sciezki:
        return []
    tol_s = (WYNIKI_TOLERANCJA_MIN if tol_min is None else tol_min) * 60.0
    baza = max(len(r) for r in rows)
    for r in rows:
        r.extend([''] * (baza - len(r)))
    czasy_w = [_s_to_dt(r[0]) for r in rows]
    wynik = []
    for sciezka in sciezki:
        nazwa = os.path.basename(sciezka)
        if not os.path.exists(sciezka):
            print(f"  [Przetworniki] Brak pliku multimetru: {sciezka}")
            continue
        czasy, kanaly = wczytaj_plik_multimetru(sciezka)
        if not kanaly:
            print(f"  [Przetworniki] '{nazwa}': nie znalazlem kolumn 'Ch NNN (ADC/VDC/mA)' — pomijam.")
            continue
        pary = sorted((t, i) for i, t in enumerate(czasy))
        ts = [t.timestamp() for t, _i in pary]
        co_minute = all(t.second == 0 for t in czasy)
        po_minucie = {}
        if co_minute:
            for t, i in pary:
                po_minucie.setdefault(t.replace(second=0, microsecond=0), i)

        def indeks(t):
            if t is None:
                return None
            if co_minute:
                # najblizsza minuta (13:21:59 -> 13:22) — tak dobieral operator recznie
                return po_minucie.get((t + datetime.timedelta(seconds=30)).replace(
                    second=0, microsecond=0))
            x = t.timestamp()
            j = bisect.bisect_left(ts, x)
            best = min((k for k in (j - 1, j) if 0 <= k < len(ts)),
                       key=lambda k: abs(ts[k] - x), default=None)
            return pary[best][1] if best is not None and abs(ts[best] - x) <= tol_s else None

        idx_wierszy = [indeks(t) for t in czasy_w]
        trafione = sum(1 for i in idx_wierszy if i is not None)
        if not trafione:
            print(f"  [Przetworniki] '{nazwa}': czasy pliku ({min(czasy):%d.%m %H:%M} - "
                  f"{max(czasy):%d.%m %H:%M}) nie pokrywaja sie z pomiarem — pomijam plik.")
            continue
        for kanal, (wartosci, typ) in kanaly.items():
            kol = len(rows[0])
            for r, i in zip(rows, idx_wierszy):
                v = wartosci[i] if i is not None else None
                r.append('' if v is None else f"{v:.6f}")
            wynik.append((kanal, typ, kol, nazwa))
        print(f"  [Przetworniki] '{nazwa}': kanaly "
              + ", ".join(f"Ch {k} ({'mA' if t == 'I' else 'V'})" for k, (_w, t) in kanaly.items())
              + f" — dopasowano {trafione}/{len(rows)} wierszy obserwacji"
              + (" (czas co do minuty)" if co_minute else ""))
    return wynik


_RE_EKSPORT_MULTIMETRU = re.compile(r'Ch\s*\d{1,4}\s*\(\s*(?:ADC|VDC|mADC|mA)\s*\)', re.I)


def _czy_eksport_multimetru(sciezka):
    try:
        with open(sciezka, encoding='utf-8', errors='replace') as f:
            return bool(_RE_EKSPORT_MULTIMETRU.search(f.read(4096)))
    except OSError:
        return False


def _sciezki_plikow_przetwornikow():
    """
    Pliki multimetru wybrane w panelu (wzgledem folderu roboczego). Gdy nic nie
    wybrano — eksporty multimetru (.csv z kolumnami 'Ch NNN (ADC/VDC)') z folderu roboczego
    i folderu logow kroku 1; plik spoza czasu pomiaru i tak jest potem pomijany.
    """
    if PLIKI_PRZETWORNIKOW:
        return [p if os.path.isabs(p) else os.path.join(FOLDER, p) for p in PLIKI_PRZETWORNIKOW]
    znalezione = []
    for folder in dict.fromkeys((FOLDER, FOLDER_LOGOW)):
        try:
            nazwy = sorted(os.listdir(folder))
        except OSError:
            continue
        for n in nazwy:
            p = os.path.join(folder, n)
            if (n.lower().endswith('.csv') and not n.startswith('~$')
                    and os.path.isfile(p) and _czy_eksport_multimetru(p)):
                znalezione.append(p)
    if znalezione:
        print("  [Przetworniki] W kroku 2a nie wybrano plikow multimetru — znalazlem sam: "
              + ", ".join(os.path.basename(p) for p in znalezione))
    return znalezione


def _numery(kanaly):
    """{105, 115} z [('105', 'U'), ...] albo z ['105', ...]."""
    wynik = set()
    for k in kanaly:
        surowy = k[0] if isinstance(k, tuple) else k
        try:
            wynik.add(int(surowy))
        except (TypeError, ValueError):
            continue
    return wynik


def detect_file_type(lines) -> str:
    """Zwraca 'CC04' jesli linia 5 zawiera 'CC-04', inaczej 'CC'."""
    if len(lines) > 4 and 'CC-04' in lines[4]:
        return 'CC04'
    return 'CC'


# --- CC-04: kanaly czujnikow wzorcowych ------------------------------------
# Multimetr rejestruje np. 8 kanalow (Ch101..Ch108). W OBSERWACJI pokazujemy WSZYSTKIE
# (pelna struktura pliku, kolejnosc jak w pliku), a do ANALIZY i PROTOKOLU bierzemy tylko
# GLOWNE (typowo „co drugi": 101,103,105,107). Numery Pt100 (09/13/01/18) czytane sa
# z pliku PO NUMERZE KANALU — nie wpisujemy ich recznie.
CC04_KANALY_WSZYSTKIE = [101, 102, 103, 104, 105, 106, 107, 108]   # kolejnosc jak w pliku
CC04_KANALY_GLOWNE    = [101, 103, 105, 107]                       # -> analiza + protokol
CC04_KANALY_ZAPASOWE  = [c for c in CC04_KANALY_WSZYSTKIE if c not in CC04_KANALY_GLOWNE]

# Pelny uklad kolumn CC-04 — DOKLADNIE jak w pliku multimetru (wszystkie kanaly po kolei:
# najpierw odczyty ChNNN, potem tempChNNN, na koncu roztempChNNN). Kolumny dobierane
# PO NAZWIE z naglowka pliku, wiec odporne na dodatkowe/inne kanaly.
CC04_KOLUMNY = (
    ['Data Czas', 'Tzadana', 'RHzadana', 'Todczytana', 'RHodczytana']
    + [f'Ch{ch}' for ch in CC04_KANALY_WSZYSTKIE]
    + ['tdp', 'thigro', '%rh']
    + [f'tempCh{ch}' for ch in CC04_KANALY_WSZYSTKIE]
    + ['roztdp(15min)']
    + [f'roztempCh{ch}' for ch in CC04_KANALY_WSZYSTKIE]
)


def _kolumny_z_danymi(rows, n_kol, chronione=5):
    """
    Indeksy (0-based) kolumn, w ktorych JEST cokolwiek — patrzac od 2. wiersza w dol.

    Multimetr zapisuje komplet kanalow, a pracuje sie czesto na dwoch. Kolumny
    nieuzytych kanalow byly wpisywane do arkusza puste, z samym naglowkiem.

    Pierwsze `chronione` kolumn (czas, nastawy, odczyty komory) zostaja zawsze:
    to ramka arkusza, a pusta RHzadana przy pomiarze tylko-temperatura jest
    normalna. Sprawdzamy tylko kolumny objete ukladem (dlugosc `n_kol`) — dalej,
    gdzie naglowki sie koncza, nie zagladamy.
    """
    uzyte = set(range(min(chronione, n_kol)))
    do_sprawdzenia = set(range(chronione, n_kol))
    for row in rows:
        if not do_sprawdzenia:
            break                          # wszystko juz ma dane — nie ma po co czytac dalej
        znalezione = [i for i in do_sprawdzenia
                      if i < len(row) and str(row[i]).strip() not in ("", "None")]
        for i in znalezione:
            uzyte.add(i)
            do_sprawdzenia.discard(i)
    return sorted(uzyte)


def _wyczysc_pozostalosci_szablonu(ws, pierwsza_pusta, ostatnia_kolumna,
                                   wiersze_podpisow=()):
    """
    Czysci to, co zostalo po szablonie na prawo od zapisanych danych.

    Szablon ma naglowki dla PELNEGO ukladu (wszystkie kanaly) i wlasny blok
    podpisow. Dopoki zapisywalismy komplet kolumn, dane po prostu je nadpisywaly.
    Gdy puste kanaly wypadaja, po prawej zostawaly osierocone naglowki
    ('RozrzutTemperatura_Pt100(15min)' nad pusta kolumna) i drugi, stary komplet
    podpisow. Usuwamy je, zeby arkusz konczyl sie tam, gdzie koncza sie dane.
    """
    wyczyszczone = 0
    for kol in range(pierwsza_pusta, ostatnia_kolumna + 1):
        komorka = ws.cell(row=1, column=kol)
        if komorka.value is not None:
            komorka.value = None
            wyczyszczone += 1
    # Podpisy z szablonu (np. X92/X93) — tylko gdy leza juz poza danymi.
    for wiersz, kol in wiersze_podpisow:
        if kol >= pierwsza_pusta:
            komorka = ws.cell(row=wiersz, column=kol)
            if komorka.value is not None:
                komorka.value = None
                komorka.border = Border()
                komorka.number_format = "General"
                wyczyszczone += 1
    return wyczyszczone


def _formaty_kolumn_szablonu(ws, n_kol, wiersz=2):
    """
    Format liczbowy kazdej kolumny szablonu (z pierwszego wiersza danych).

    Czytamy PRZED zapisem danych — pozniej kolumny sa juz nadpisane.
    """
    return [ws.cell(row=wiersz, column=i).number_format
            for i in range(1, n_kol + 1)]


def _przenies_formaty_kolumn(ws, kolumny, formaty, ile_wierszy):
    """
    Przenosi format liczbowy razem z danymi po przesunieciu kolumn.

    Kazda kolumna szablonu ma wlasny format (np. 'Wskazania multimetru' ->
    '0.0000', reszta -> 'General'). Gdy pominiemy nieuzyte kanaly, dane wjezdzaja
    w kolumny o CUDZYM formacie i liczby dostaja obce miejsca po przecinku —
    'TPunktuRosy' 16,07 pokazywalo sie jako 16,0700, bo wyladowalo w kolumnie
    sformatowanej dla wskazan multimetru.

    Format bierzemy z kolumny ZRODLOWEJ, czyli tej, z ktorej pochodza dane.
    """
    if not formaty or ile_wierszy <= 0:
        return 0

    przeniesione = 0
    for nowy, stary in enumerate(kolumny):
        if stary >= len(formaty) or nowy >= len(formaty):
            continue
        format_zrodla = formaty[stary]
        if format_zrodla == formaty[nowy]:
            continue                      # kolumna nie zmienila miejsca albo format ten sam
        for wiersz in range(2, ile_wierszy + 2):
            ws.cell(row=wiersz, column=1 + nowy).number_format = format_zrodla
        przeniesione += 1

    if przeniesione:
        print(f"  Przeniesiono format liczbowy dla {przeniesione} przesunietych kolumn.")
    return przeniesione


def _formaty_jak_pierwszy_wiersz(ws, n_kol, ile_wierszy):
    """
    Kazdy wiersz danych dostaje format liczbowy pierwszego wiersza swojej kolumny.

    Szablon obserwacji ma formaty tylko do wiersza 7421; nizej Excel pokazywal date
    domyslnie 'm/d/yy h:mm' — dlugi pomiar (zlecenie 239, 4 doby) gubil w widoku
    sekundy ('08.11.2026 20:16' zamiast '2026/11/08 20:16:06'). Zwraca liczbe
    poprawionych komorek.
    """
    poprawione = 0
    for kol in range(1, n_kol + 1):
        fmt = ws.cell(row=2, column=kol).number_format
        for wiersz in range(3, ile_wierszy + 2):
            c = ws.cell(row=wiersz, column=kol)
            if c.number_format != fmt:
                c.number_format = fmt
                poprawione += 1
    return poprawione


def _raport_pominietych_kolumn(kolumny, naglowki, n_kol):
    """
    Wypisuje, ktore kolumny wypadly, i zwraca mape 'stary indeks -> nowy indeks'
    (0-based). Mapa sluzy pozniej do przeliczenia odwolan w wykresach.
    """
    mapa = {stary: nowy for nowy, stary in enumerate(kolumny)}
    pominiete = [i for i in range(n_kol) if i not in mapa]
    if pominiete:
        opis = ", ".join(
            f"{get_column_letter(i + 1)} ({naglowki[i]})" if i < len(naglowki)
            else get_column_letter(i + 1)
            for i in pominiete[:6])
        print(f"  Pominieto {len(pominiete)} pustych kolumn (nieuzyte kanaly): {opis}"
              + (" …" if len(pominiete) > 6 else ""))
        print(f"  Arkusz ma {len(kolumny)} kolumn zamiast {n_kol}.")
    return mapa



def _rola_kolumny(naglowek):
    """
    (baza, czy_dotyczy_czujnika) — znaczenie kolumny bez numeru czujnika.

    'Temperatura Pt100-13' -> ('temperatura', True)
    'Temperatura'          -> ('temperatura', False)

    Flaga jest istotna: bez niej temperatura KONKRETNEGO czujnika zlewala sie
    z wyliczona temperatura komory i wykres czujnika trafial w zla kolumne.
    """
    tekst = str(naglowek or "")
    czujnik = bool(re.search(r"Pt100|Ch\s*\d{3}", tekst, re.I))
    baza = re.sub(r"Pt100[-\s]*\d*", "", tekst, flags=re.I)
    baza = re.sub(r"Ch\s*\d{3}", "", baza, flags=re.I)
    baza = re.sub(r"[\s_]+", " ", baza).strip().lower()
    return baza, czujnik


def _mapa_liter_wykresow(naglowki_szablonu, naglowki_wyniku):
    """
    Mapa 'litera kolumny w SZABLONIE' -> 'litera w gotowym arkuszu'.

    Wykresy szablonu celuja w konkretne litery ($J, $N). Po pominieciu nieuzytych
    kanalow te same wielkosci stoja gdzie indziej, wiec odwolania trzeba przeliczyc.

    KLUCZOWE: dopasowujemy po ZNACZENIU kolumny, nie po pozycji. Arkusz szablonu
    (21 kolumn dla 4 kanalow) to inna przestrzen niz wewnetrzny uklad danych
    (33 kolumny dla 8 kanalow); mieszanie ich sprawialo, ze wykres punktu rosy
    pokazywal wskazania multimetru.

    Trzy przebiegi, od najpewniejszego:
      1) identyczny naglowek ('Temperatura Pt100-01'),
      2) ta sama rola wsrod niewykorzystanych kolumn (czujnik dobierany do czujnika),
      3) ta sama rola gdziekolwiek — gdy kanal z szablonu nie byl uzywany, wykres
         pokazuje pierwszy dostepny kanal zamiast trafiac w obca kolumne.
    """
    wynik = [(i, str(n)) for i, n in enumerate(naglowki_wyniku) if n]
    szablon = [(i, str(n)) for i, n in enumerate(naglowki_szablonu) if n]
    wolne = list(wynik)
    mapa, zastapione = {}, []

    def litera(i):
        return get_column_letter(i + 1)

    # 1) identyczne naglowki
    do_dopasowania = []
    for i_szab, nag in szablon:
        trafienie = next((x for x in wolne if x[1] == nag), None)
        if trafienie is not None:
            wolne.remove(trafienie)
            mapa[litera(i_szab)] = litera(trafienie[0])
        else:
            do_dopasowania.append((i_szab, nag))

    # 2) ta sama rola wsrod wolnych — czujnik dobierany do czujnika
    pozostale = []
    for i_szab, nag in do_dopasowania:
        baza, czujnik = _rola_kolumny(nag)
        kandydaci = [x for x in wolne if _rola_kolumny(x[1])[0] == baza]
        kandydaci.sort(key=lambda x: _rola_kolumny(x[1])[1] != czujnik)
        if kandydaci:
            wolne.remove(kandydaci[0])
            mapa[litera(i_szab)] = litera(kandydaci[0][0])
        else:
            pozostale.append((i_szab, nag))

    # 3) rola gdziekolwiek — kanal z szablonu nie byl uzyty w tym pomiarze
    for i_szab, nag in pozostale:
        baza, czujnik = _rola_kolumny(nag)
        kandydaci = [x for x in wynik if _rola_kolumny(x[1])[0] == baza]
        kandydaci.sort(key=lambda x: _rola_kolumny(x[1])[1] != czujnik)
        if not kandydaci:
            continue                       # takiej wielkosci nie ma w wyniku
        mapa[litera(i_szab)] = litera(kandydaci[0][0])
        zastapione.append((nag, kandydaci[0][1]))

    for stary, nowy in zastapione:
        print(f"    [WYKRES] '{stary}' nie wystepuje w tym pomiarze — "
              f"seria pokazuje '{nowy}'.")
    return mapa


def _przelicz_odwolania_wykresu(xml, mapa_kolumn):
    """
    Przepisuje odwolania do kolumn w XML wykresu wg mapy 'stary -> nowy' (0-based).

    Wykresy w szablonie celuja w konkretne litery kolumn (np. $J = Ch105). Gdy
    puste kanaly wypadaja z arkusza, dane przesuwaja sie w lewo i bez przeliczenia
    wykres pokazywalby sasiednia kolumne. Podmieniamy tylko fragmenty '$LITERA$',
    jednym przebiegiem — dzieki temu zamiany nie nakladaja sie na siebie.
    """
    if not mapa_kolumn:
        return xml, []

    zgubione = []

    def zamien(m):
        litera = m.group(1)
        nowa = mapa_kolumn.get(litera)
        if nowa is None:
            zgubione.append(litera)
            return m.group(0)
        return f"${nowa}$"

    return re.sub(r"\$([A-Z]{1,3})\$", zamien, xml), sorted(set(zgubione))


def _przywroc_wykresy_z_szablonu(sciezka_szablonu, sciezka_wyniku, mapa_kolumn=None):
    """
    Przywraca w zapisanym arkuszu obserwacji definicje wykresow z szablonu.

    openpyxl czyta wykresy tylko czesciowo: po cyklu wczytaj-zapisz z pliku
    znikaja WSZYSTKIE serie danych (<c:ser>) i odwolania do kolumn (<c:f>).
    W arkuszu zostaja same ramki z osiami — wykresy przestaja cokolwiek
    pokazywac. Dotyczy to kazdego wygenerowanego arkusza obserwacji, niezaleznie
    od pozostalych ustawien.

    Naprawa jest chirurgiczna: po zapisie podmieniamy w gotowym .xlsx (to zwykle
    archiwum ZIP) czesci 'xl/charts/*' na oryginalne z szablonu. Reszta pliku —
    dane, kolorowanie, kotwice wykresow — zostaje taka, jaka zapisal openpyxl.

    Zwraca liczbe przywroconych czesci; 0 gdy nie bylo czego przywracac.
    Bledy sa wylapywane: brak wykresow nie moze zablokowac generowania arkusza.
    """
    try:
        with zipfile.ZipFile(sciezka_szablonu) as zs:
            czesci = {n: zs.read(n) for n in zs.namelist()
                      if n.startswith("xl/charts/")}
        if not czesci:
            return 0

        # Kolumny mogly sie przesunac (pominiete puste kanaly) — odwolania
        # wykresow trzeba przeliczyc, inaczej celowalyby w sasiednie dane.
        if mapa_kolumn:
            zgubione_lacznie = set()
            for nazwa, dane in list(czesci.items()):
                if not nazwa.endswith(".xml"):
                    continue
                xml = dane.decode("utf-8", "replace")
                xml, zgubione = _przelicz_odwolania_wykresu(xml, mapa_kolumn)
                czesci[nazwa] = xml.encode("utf-8")
                zgubione_lacznie.update(zgubione)
            if zgubione_lacznie:
                print(f"  [UWAGA] Wykres odwoluje sie do kolumn, ktorych nie ma "
                      f"w tym pomiarze: {', '.join(sorted(zgubione_lacznie))} — "
                      f"ta seria bedzie pusta.")

        with zipfile.ZipFile(sciezka_wyniku) as zw:
            zawartosc = [(i, zw.read(i.filename)) for i in zw.infolist()]
        obecne = {i.filename for i, _d in zawartosc}

        tymczasowy = sciezka_wyniku + ".tmp"
        with zipfile.ZipFile(tymczasowy, "w", zipfile.ZIP_DEFLATED) as out:
            for info, dane in zawartosc:
                out.writestr(info, czesci.get(info.filename, dane))
            for nazwa, dane in czesci.items():
                if nazwa not in obecne:
                    out.writestr(nazwa, dane)
        os.replace(tymczasowy, sciezka_wyniku)

        print(f"  Przywrocono wykresy z szablonu ({len(czesci)} czesci) — "
              f"openpyxl gubi serie danych przy zapisie.")
        return len(czesci)
    except Exception as exc:                      # noqa: BLE001 — wykresy sa dodatkiem
        print(f"  [UWAGA] Nie udalo sie przywrocic wykresow: "
              f"{type(exc).__name__}: {exc}")
        return 0



def _znajdz_naglowek(lines):
    """
    Znajduje wiersz naglowka kolumn (zaczyna sie od 'Data Czas') niezaleznie od
    dlugosci bloku metadanych. Zwraca (index_naglowka, mapa nazwa->pozycja) albo
    (None, None) gdy nie znaleziono.
    """
    for idx, line in enumerate(lines):
        if line.strip().lower().startswith('data czas'):
            names = [c.strip() for c in re.split(r'[;\t,]', line.strip())]
            return idx, {n: i for i, n in enumerate(names) if n}
    return None, None


def przypisz_kanaly_pliku(kanaly_pliku, wyklucz=()):
    """
    Mapa kanal UKLADU (101..108) -> oznaczenie kanalu W PLIKU ('101', '001', ...).

    Multimetr CC-04 zwykle zapisuje komplet Ch101..Ch108 i wtedy mapa jest
    tozsamoscia — nic sie nie zmienia. Ale czujnik bywa wpiety w INNE wejscie:
    w zleceniu 221 pomiar szedl na jednym czujniku podlaczonym do Ch001. Kolumn
    Ch101.. w pliku wtedy nie ma, wiec do obserwacji nie trafialy ani wskazania
    multimetru, ani temperatura czujnika — caly kanal przepadal.

    Kanaly nienalezace do ukladu sadzamy po kolei na sloty GLOWNE (101, 103, 105,
    107), a nadmiar na zapasowe. Dzieki temu reszta skryptu — analiza, protokol,
    nazwy czujnikow — pracuje na niezmienionym ukladzie kolumn.

    `wyklucz` — kanaly PRZETWORNIKOW (kanaly_przetwornikow): to przyrzady
    wzorcowane, nie czujniki wzorcowe, wiec nie zajmuja zadnego slotu.
    """
    pomin = _numery(wyklucz)
    kanaly_pliku = [k for k in kanaly_pliku if not (_numery([k]) & pomin)]
    wg_numeru = {}
    for surowy in kanaly_pliku:
        try:
            wg_numeru.setdefault(int(surowy), surowy)
        except (TypeError, ValueError):
            continue

    standardowe = {ch: wg_numeru[ch] for ch in CC04_KANALY_WSZYSTKIE if ch in wg_numeru}
    if standardowe:
        return standardowe                        # uklad typowy — bez zmian

    wolne = CC04_KANALY_GLOWNE + CC04_KANALY_ZAPASOWE
    return {slot: surowy for slot, surowy in zip(wolne, kanaly_pliku)}


_RE_NAZWA_Z_KANALEM = re.compile(r'^(tempCh|roztempCh|Ch)(\d{1,4})$', re.I)


def _nazwa_kolumny_w_pliku(nazwa_ukladu, slot_do_pliku, przetworniki=()):
    """
    Zamienia nazwe kolumny UKLADU ('Ch101', 'tempCh101') na te, ktora naprawde
    stoi w naglowku pliku ('Ch001', 'tempCh001'). Kolumny bez numeru kanalu
    ('Tzadana', 'tdp', ...) zostaja bez zmian.

    Slot, ktory w pliku jest kanalem PRZETWORNIKA (`przetworniki` — numery),
    zostaje pusty (None): przetwornik nie jest czujnikiem wzorcowym.
    """
    m = _RE_NAZWA_Z_KANALEM.match(nazwa_ukladu)
    if not m:
        return nazwa_ukladu
    slot = int(m.group(2))
    surowy = slot_do_pliku.get(slot)
    if surowy is None:
        return None if slot in przetworniki else nazwa_ukladu
    return f"{m.group(1)}{surowy}"


def sloty_z_danymi(rows):
    """
    Sloty GLOWNE (101, 103, 105, 107), na ktorych w pomiarze naprawde byl czujnik —
    czyli w kolumnie 'Ch<slot>' jest choc jeden odczyt. Na tej podstawie protokol
    wypisuje tylko uzyte czujniki, a reszte wierszy zastepuje kreska.
    """
    uzywane = set()
    for slot in CC04_KANALY_GLOWNE:
        nazwa = f'Ch{slot}'
        if nazwa not in CC04_KOLUMNY:
            continue
        i = CC04_KOLUMNY.index(nazwa)
        if any(i < len(r) and _s_to_float(r[i]) is not None for r in rows):
            uzywane.add(slot)
    return uzywane


def kanal_do_komorki(surowy):
    """
    Numer kanalu do wpisania w protokol: '101' -> 101 (liczba, jak w szablonie),
    '001' -> '001' (tekst — inaczej Excel zgubilby zera wiodace).
    """
    tekst = str(surowy).strip()
    try:
        liczba = int(tekst)
    except ValueError:
        return tekst
    return liczba if str(liczba) == tekst else tekst


def mapa_slot_pt(lines, wyklucz=()):
    """
    Nazwa czujnika ('Pt100-31') dla kazdego SLOTU ukladu (101..108).

    Dla pliku standardowego to dokladnie _mapa_kanal_pt. Gdy czujnik byl na innym
    wejsciu (Ch001), nazwa trafia na slot, na ktory przypisano ten kanal — inaczej
    naglowki obserwacji mowilyby 'Ch101' zamiast 'Pt100-31'.
    """
    po_kanale = _mapa_kanal_pt(lines)
    wynik = dict(po_kanale)
    for slot, surowy in przypisz_kanaly_pliku(kanaly_z_naglowka(lines), wyklucz).items():
        if slot in wynik:
            continue
        try:
            nazwa = po_kanale.get(int(surowy))
        except (TypeError, ValueError):
            nazwa = None
        if nazwa:
            wynik[slot] = nazwa
    return wynik


def _mapa_kanal_pt(lines):
    """
    Mapa numer_kanalu -> 'Pt100-XX' z linii naglowka pliku CC-04, np.:
      "Czujnik wzorcowy: Pt100-09; Wejscie pomiarowe Ch: 101"  ->  {101: 'Pt100-09'}
    Uzywana do przypisania POPRAWNYCH numerow czujnikow do kanalow (glownych i zapasowych).
    """
    mapa = {}
    for line in lines:
        m = re.search(r'(Pt100-\d+).*?Ch:\s*0*(\d+)', line)
        if m:
            mapa[int(m.group(2))] = m.group(1)
    return mapa


def _naglowki_cc04(kanal_pt):
    """
    Naglowki (rzad 1) obserwacji CC-04 dla PELNEGO ukladu CC04_KOLUMNY — z nazwami
    czujnikow (Pt100-XX) zamiast surowych 'ChNNN'. Kolejnosc dokladnie jak CC04_KOLUMNY.
    """
    def et(ch):
        return kanal_pt.get(ch) or f'Ch{ch}'
    return (
        ['Data Czas', 'Tzadana', 'RHzadana', 'Todczytana', 'RHodczytana']
        + [f'Wskazania multimetru {et(ch)}' for ch in CC04_KANALY_WSZYSTKIE]
        + ['TPunktuRosy', 'Temperatura', '%RH']
        + [f'Temperatura {et(ch)}' for ch in CC04_KANALY_WSZYSTKIE]
        + ['RozrzutTPunktuRosy(15min)']
        + [f'RozrzutTemperatura_{et(ch)}(15min)' for ch in CC04_KANALY_WSZYSTKIE]
    )


def _styl_komorki(c):
    """Wyglad komorki do przeniesienia (font, ramka, wypelnienie, format, wyrownanie)."""
    return (_copy_obj(c.font), _copy_obj(c.border), _copy_obj(c.fill),
            c.number_format, _copy_obj(c.alignment))


def _nadaj_styl(c, styl):
    c.font, c.border, c.fill, c.number_format, c.alignment = (
        _copy_obj(styl[0]), _copy_obj(styl[1]), _copy_obj(styl[2]), styl[3], _copy_obj(styl[4]))


def _styl_podpisow_cc04(ws):
    """Wyglad i szerokosc bloku podpisow szablonu CC-04 (X92:Y93) — czytane PRZED zapisem danych."""
    return (_styl_komorki(ws.cell(row=92, column=24)), _styl_komorki(ws.cell(row=92, column=25)),
            [ws.column_dimensions[get_column_letter(c)].width for c in (24, 25)])


def _przenies_podpisy_cc04(ws, nazwiska, data, kol_podpisu, styl):
    """
    Blok podpisow CC-04 na prawo od danych: nazwisko w kol_podpisu, data obok.

    Stare komorki (X92:Y93) dostaja wyglad wiersza danych nad nimi, ale NAJPIERW:
    przy 21 kolumnach danych blok trafia dokladnie w X:Y i czyszczenie po zapisie
    zdzieralo z daty format i ramke (w obserwacji '46328' zamiast daty).
    """
    styl_nazwiska, styl_daty, szerokosci = styl
    for wiersz in (92, 93):
        for kol in (24, 25):
            _nadaj_styl(ws.cell(row=wiersz, column=kol), _styl_komorki(ws.cell(row=90, column=kol)))
    for i, nazwisko in enumerate(nazwiska):
        cn = ws.cell(row=92 + i, column=kol_podpisu)
        _nadaj_styl(cn, styl_nazwiska)
        cn.number_format = "General"
        cn.value = nazwisko
        cd = ws.cell(row=92 + i, column=kol_podpisu + 1)
        _nadaj_styl(cd, styl_daty)
        if not is_date_format(cd.number_format):
            cd.number_format = "dd.mm.yyyy"
        cd.value = data
    for i, szerokosc in enumerate(szerokosci):
        if szerokosc:
            ws.column_dimensions[get_column_letter(kol_podpisu + i)].width = szerokosc


def _naglowki_przetwornikow(przetworniki):
    """
    Naglowki kolumn przetwornikow w obserwacji:
      'Wskazania multimetru Przetwornik U Ch105 [V]'
      'Wskazania multimetru Przetwornik I Ch001 [mA] (dat00001.csv)'  — z pliku multimetru
    """
    wynik = []
    for p in przetworniki:
        k, typ = p[0], p[1]
        plik = p[3] if len(p) > 3 and p[3] else None
        wynik.append(f'Wskazania multimetru Przetwornik {typ} Ch{k} '
                     f'[{"mA" if typ == "I" else "V"}]' + (f' ({plik})' if plik else ''))
    return wynik


def _kolejnosc_z_przetwornikami(kolumny, n=None, za_kanalami=None):
    """
    Kolumny przetwornikow (indeksy za ukladem kolumn pliku) stawiamy w arkuszu
    zaraz za wskazaniami multimetru — obok kanalow, z ktorymi byly mierzone.
    Dane w `rows` zostaja w swoim ukladzie; zmienia sie tylko kolejnosc w arkuszu.
    Domyslnie uklad CC-04; dla CC: n=12, za_kanalami=5.5 (za Ch001).
    """
    if n is None:
        n = len(CC04_KOLUMNY)
    if za_kanalami is None:
        za_kanalami = CC04_KOLUMNY.index('tdp') - 0.5
    return sorted(kolumny, key=lambda i: i if i < n else za_kanalami + (i - n) / 1000)


def parse_txt_cc04(path: str):
    """
    Format CC-04:
      Linie 8-11 (ind. 7-10) : 4 czujniki, np. 'Czujnik wzorcowy: Pt100-09; Wejscie...'
      Naglowek kolumn        : wiersz zaczynajacy sie od 'Data Czas' (pozycja zmienna!)
      Dane pomiarowe         : wiersze ponizej naglowka

    Kolumny dobierane sa PO NAZWIE do ukladu kanonicznego CC04_KOLUMNY (21 kol.),
    co czyni parser odpornym na pliki z dodatkowymi kanalami (np. Przetwornik U) —
    kluczowe przy sklejaniu wielu plikow o roznej liczbie kolumn.
    Zwraca (sensor_names: list[str], rows: list[list[str]]).
    """
    lines = open_txt(path)

    # Numer Pt100 kazdego czujnika bierzemy PO NUMERZE KANALU (nie po kolejnosci linii,
    # bo dane sa z „co drugiego" kanalu). Nazwy do protokolu/obserwacji = kanaly GLOWNE
    # (101,103,105,107 -> Pt100-09,-13,-01,-18).
    # Czujnik bywa wpiety w inne wejscie niz zwykle (zlecenie 221: jeden czujnik
    # na Ch001). Kanaly z pliku sadzamy wtedy na sloty ukladu — patrz
    # przypisz_kanaly_pliku — zeby reszta skryptu widziala znajome kolumny.
    przetworniki = kanaly_przetwornikow(lines)
    slot_do_pliku = przypisz_kanaly_pliku(kanaly_z_naglowka(lines), przetworniki)
    kanal_do_pt = mapa_slot_pt(lines, przetworniki)
    sensor_names = [kanal_do_pt.get(ch, '') for ch in CC04_KANALY_GLOWNE]
    while len(sensor_names) < len(CC04_KANALY_GLOWNE):
        sensor_names.append('')

    n_kol = len(CC04_KOLUMNY)
    hdr_idx, colmap = _znajdz_naglowek(lines)
    rows = []

    if colmap is not None:
        nazwy_pliku = [_nazwa_kolumny_w_pliku(n, slot_do_pliku, _numery(przetworniki))
                       for n in CC04_KOLUMNY]
        # Przetworniki — za ukladem CC04_KOLUMNY, po jednej kolumnie (wskazanie
        # multimetru: V albo mA). tempChNNN / roztempChNNN sa dla nich zawsze 'brak'.
        nazwy_pliku += [f'Ch{surowy}' for surowy, _typ in przetworniki]
        # Mapowanie po nazwach kolumn — pelny uklad pliku (wszystkie kanaly po kolei).
        for line in lines[hdr_idx + 1:]:
            line = line.strip()
            if not line:
                continue
            parts = re.split(r'[;\t,]', line)
            row = []
            for name in nazwy_pliku:
                ci = colmap.get(name)
                row.append(parts[ci] if (ci is not None and ci < len(parts)) else '')
            rows.append(row)
    else:
        # Fallback (stary tryb staloindeksowy) — gdy nie rozpoznano naglowka.
        for line in lines[17:]:
            line = line.strip()
            if not line:
                continue
            parts = re.split(r'[;\t,]', line)
            row = parts[:n_kol]
            while len(row) < n_kol:
                row.append('')
            rows.append(row)

    return sensor_names, rows


def _dostepne_txt():
    """Lista plikow .txt w FOLDER (bez plikow tymczasowych)."""
    try:
        return sorted(f for f in os.listdir(FOLDER)
                      if f.lower().endswith('.txt') and not f.startswith('~$'))
    except OSError:
        return []


def _znajdz_txt(nazwa):
    """
    Znajduje plik TXT tolerancyjnie (typowe pomylki w konfiguracji):
      - dokladna nazwa, z dodanym '.txt', ze spacja przed '.txt',
      - dopasowanie po nazwie bez rozszerzenia i nadmiaru spacji (rowne lub 'zaczyna sie od').
    Zwraca sciezke albo None.
    """
    if os.path.isabs(nazwa):
        return nazwa if os.path.exists(nazwa) else None
    baza = nazwa.strip()
    for k in (baza, baza + '.txt', baza.rstrip() + ' .txt'):
        p = os.path.join(FOLDER, k)
        if os.path.exists(p):
            return p

    def _norm(s):
        return re.sub(r'\s+', ' ', os.path.splitext(s)[0]).strip().lower()

    cel = _norm(baza)
    if cel:
        for f in _dostepne_txt():
            if _norm(f) == cel or _norm(f).startswith(cel):
                return os.path.join(FOLDER, f)
    return None


def resolve_txt_files():
    """
    Zwraca liste sciezek plikow TXT wejsciowych (posortowana chronologicznie).

    Zrodlo (wg priorytetu):
      1) zmienna OBS_TXT_FILES  — nazwy rozdzielone ';' (z panelu GUI),
      2) lista TXT_FILENAMES    — jesli niepusta,
      3) pojedynczy TXT_FILENAME.

    Nazwy wzgledne sa rozwiazywane wzgledem FOLDER. Sortowanie po dacie i godzinie
    z nazwy pliku ('YYYY-MM-DD HH.MM' na poczatku albo za '<zlecenie>_LA_TH_').
    """
    env = os.environ.get("OBS_TXT_FILES")
    if env:
        names = [n.strip() for n in env.split(';') if n.strip()]
    else:
        # TXT_FILENAMES (jesli zdefiniowane i niepuste) ma pierwszenstwo, w
        # przeciwnym razie TXT_FILENAME. globals().get() sprawia, ze zakomentowanie
        # TXT_FILENAMES nie wywala skryptu. Oba moga byc stringiem (jeden plik)
        # albo lista (wiele plikow) — normalizujemy do listy.
        src = globals().get("TXT_FILENAMES") or TXT_FILENAME
        names = [src] if isinstance(src, str) else list(src)
    names = [str(n).strip() for n in names if str(n).strip()]
    # Gdy lista pusta (np. TXT_FILENAMES = ["", ""]) — wroc do pojedynczego TXT_FILENAME.
    if not names and isinstance(TXT_FILENAME, str) and TXT_FILENAME.strip():
        names = [TXT_FILENAME.strip()]

    dostepne = _dostepne_txt()
    lista_txt = "\n".join(f"    • {f}" for f in dostepne) or "    (brak plikow .txt w folderze)"

    if not names:
        raise FileNotFoundError(
            "Nie podano pliku TXT — ustaw TXT_FILENAME = \"nazwa.txt\" (albo TXT_FILENAMES / "
            "OBS_TXT_FILES).\n  Dostepne pliki .txt:\n" + lista_txt)

    paths = []
    for n in names:
        p = _znajdz_txt(n)
        if p is None:
            raise FileNotFoundError(
                f"Nie znaleziono pliku TXT: '{n}'.\n  Dostepne pliki .txt:\n" + lista_txt)
        paths.append(p)

    paths.sort(key=_klucz_chronologiczny_txt)
    return paths


def combine_txt(paths, parse_one):
    """
    Parsuje wiele plikow TXT (przerwany pomiar) i skleja je w jeden ciag.

    - naglowek (czujnik/czujniki) bierzemy z PIERWSZEGO pliku,
    - wiersze laczymy w kolejnosci plikow (juz posortowanych chronologicznie),
    - duplikaty po znaczniku czasu (kolumna A) sa pomijane — usuwa to
      nakladajace sie probki na styku dwoch plikow.

    parse_one to parse_txt (CC) albo parse_txt_cc04 (CC-04); obie zwracaja
    (header, rows), wiec ta funkcja dziala dla obu formatow.
    """
    header = None
    combined = []
    seen_ts = set()
    for i, p in enumerate(paths):
        h, rows = parse_one(p)
        if i == 0:
            header = h
        added = 0
        for row in rows:
            ts = row[0].strip() if row and row[0] else ''
            if ts and ts in seen_ts:
                continue          # duplikat czasu (styk plikow) — pomijamy
            if ts:
                seen_ts.add(ts)
            combined.append(row)
            added += 1
        if len(paths) > 1:
            print(f"  + {os.path.basename(p)}: {len(rows)} wierszy, dodano {added}")
    return header, combined


_ILLEGAL_CHARS_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')

def to_value(s: str):
    """Konwertuje string na odpowiedni typ Pythona (dla zapisu do Excela).
    Usuwa znaki kontrolne niedozwolone przez openpyxl."""
    s = _ILLEGAL_CHARS_RE.sub('', str(s).strip())
    if not s:
        return None
    if ':' in s:
        # Data z godzina w kazdym ukladzie _DT_FORMATS — OdczytTH 2.13 pisze
        # '15.12.2026 13:17' (wczesniej '2026-12-11 13:15:11'). Jako tekst w arkuszu
        # obserwacji nie dawala wykresow punktow (os czasu przyjmuje tylko daty).
        dt = _s_to_dt(s)
        if dt is not None:
            return dt
    try:
        return int(s)
    except ValueError:
        pass
    try:
        return float(s.replace(',', '.'))
    except ValueError:
        pass
    return s


# =============================================================================
# ANALIZA I KOLOROWANIE
# =============================================================================

def _s_to_float(s):
    """Konwertuje string na float; None jeśli niemożliwe (np. 'brak') albo NaN/inf (zerwany kanał)."""
    try:
        v = float(str(s).strip().replace(',', '.'))
    except (ValueError, AttributeError):
        return None
    return v if math.isfinite(v) else None


# Ulamki sekund ('13:53:35.191') — eksport multimetru 1586A.
_DT_FORMATS = ('%Y-%m-%d %H:%M:%S', '%d.%m.%Y %H:%M:%S', '%d.%m.%Y %H:%M',
               '%Y-%m-%d %H:%M:%S.%f', '%d.%m.%Y %H:%M:%S.%f', '%Y-%m-%d %H:%M')

def _s_to_dt(s):
    """Parsuje string daty na datetime; obsługuje kilka formatów i podwójne spacje."""
    text = re.sub(r'\s+', ' ', str(s).strip())
    for fmt in _DT_FORMATS:
        try:
            return datetime.datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def get_k_threshold(temp, rh):
    """
    Zwraca maksymalne dozwolone K (roztdp) dla zadanych T i RH.
      0.2  — warunki dobrze kontrolowane (srodkowa wilgotnosc w typowym zakresie T),
      0.45 — wartosc MAKSYMALNA / domyslna dla wszystkich pozostalych przypadkow
             (skrajna wilgotnosc, wysoka/nietypowa temperatura itd.),
      None — tylko gdy brak danych T lub RH.

    Zaostrzony prog 0.2 obowiazuje dla:
      ~10 C (5-15)  : 40 < RH < 75
      ~23 C (15-30) : 30 <= RH <= 75
      ~35 C (30-45) : 40 <= RH <= 75
    """
    if temp is None or rh is None:
        return None

    if 5 <= temp <= 15:          # ~10 C
        if 40 < rh < 75:
            return 0.2
    elif 15 < temp <= 30:        # ~23 C
        if 30 <= rh <= 75:
            return 0.2
    elif 30 < temp <= 45:        # ~35 C
        if 40 <= rh <= 75:
            return 0.2

    return 0.45   # domyslnie — jesli nic innego nie pasuje (wartosc maksymalna)


def _prepare_data(rows):
    """
    Przetwarza wiersze str na listę krotek (dt, temp, rh, k, l, d, e).
    Indeks na liście = Excel_row - 2.
    d, e = odczyt komory (Todczytana, RHodczytana) — do filtru zgodnosci.
    """
    result = []
    for row in rows:
        result.append((
            _s_to_dt(row[0]),       # A – czas
            _s_to_float(row[1]),    # B – Tzadana
            _s_to_float(row[2]),    # C – RHzadana
            _s_to_float(row[10]),   # K – roztdp(15min)
            _s_to_float(row[11]),   # L – roztempCh001
            _s_to_float(row[3]),    # D – Todczytana (odczyt komory)
            _s_to_float(row[4]),    # E – RHodczytana (odczyt komory)
        ))
    return result


def _prepare_data_cc04(rows):
    """
    CC-04: krotka (dt, Tzad, RHzad, roztdp, l1, l2, l3, l4, Todcz, RHodcz)
    gdzie l1..l4 = rozrzuty 15-min czterech kanalow GLOWNYCH (do kryterium L).
    Indeksy w `rows` dobierane PO NAZWIE z CC04_KOLUMNY (pelny uklad pliku), by dzialalo
    niezaleznie od liczby/kolejnosci kanalow (obserwacja pokazuje wszystkie, analiza — glowne).
    """
    idx = {name: i for i, name in enumerate(CC04_KOLUMNY)}
    i_dt   = idx['Data Czas']
    i_tz   = idx['Tzadana']
    i_rhz  = idx['RHzadana']
    i_tod  = idx['Todczytana']
    i_rho  = idx['RHodczytana']
    i_rtdp = idx['roztdp(15min)']
    i_rl   = [idx[f'roztempCh{ch}'] for ch in CC04_KANALY_GLOWNE]   # 4 kanaly glowne

    def g(row, i):
        return row[i] if 0 <= i < len(row) else None

    result = []
    for row in rows:
        result.append((
            _s_to_dt(g(row, i_dt)),
            _s_to_float(g(row, i_tz)),
            _s_to_float(g(row, i_rhz)),
            _s_to_float(g(row, i_rtdp)),
            _s_to_float(g(row, i_rl[0])),
            _s_to_float(g(row, i_rl[1])),
            _s_to_float(g(row, i_rl[2])),
            _s_to_float(g(row, i_rl[3])),
            _s_to_float(g(row, i_tod)),   # Todczytana (odczyt komory)
            _s_to_float(g(row, i_rho)),   # RHodczytana (odczyt komory)
        ))
    return result


# Pomiar czesto zaczyna sie od komory juz stojacej na pierwszej nastawie —
# operator wlacza zapis, gdy punkt jest ustabilizowany. Odczyty sa wtedy
# w widelkach od pierwszych minut pliku.
PIERWSZY_STABILNY_OD_STARTU = datetime.timedelta(minutes=5)
# Ostatni, urwany segment pliku jest punktem, gdy odczyty komory sa w widelkach
# co najmniej tyle czasu az do konca zapisu.
MIN_W_WIDELKACH_KONIEC_PLIKU = datetime.timedelta(minutes=30)


def _oblicz_start_okna(data, i, j, idx_t_odcz, idx_rh_odcz, min_stable, min_po,
                       prog_temp, prog_rh, pierwszy_w_pliku=False, ostatni_w_pliku=False,
                       tylko_temp=False):
    """
    Zwraca start_idx okna analizy w segmencie stabilnym data[i:j] albo None.

    `tylko_temp=True` — punkt temperatury bez wzgledu na nastawe RH (pomiar bez
    higrometru, w ktorym nastawa RH zmienila sie w trakcie punktu).

    Zasada:
      1. Szukamy chwili wejscia ODCZYTOW komory w widelki wokol nastaw:
           • temperatura: |Todczytana - Tzadana| <= prog_temp (°C, bezwzglednie),
           • wilgotnosc (punkt z RH): |RHodczytana - RHzadana| w granicach prog_rh %.
         Punkt tylko-temperatura: liczy sie samo wejscie temperatury.
      2. Okno startuje min_po (2h) PO wejsciu. Gdy odczyty nie weszly w widelki —
         start liczony od min_stable (rozgrzewka) od poczatku punktu.
      3. Punkt trzymany jest zwykle ~2h, wiec samo "2h po wejsciu" czesto wypadaloby
         dokladnie na koncu punktu (okno = 0). Dlatego start jest cofany tak, by na
         koncu punktu zostal ZAWSZE ogon pomiarowy MIN_OKNO_ANALIZY (min. 5 minut do
         wyboru reprezentantow). To odtwarza dawne zachowanie (pomiar na koncu punktu).
      4. Punkty krotsze niz min_stable (przejsciowe/przerwane) sa pomijane (None).
         WYJATEK — pierwszy segment pliku, w ktorym odczyty sa w widelkach od
         samego poczatku zapisu: komora stala na tej nastawie juz przed wlaczeniem
         zapisu, wiec stabilizacja minela, zanim plik sie zaczal. Zlecenie 201:
         23 °C / 28 % (wzorzec 30,0 %) przez 97 min od startu pliku — krotsze niz
         2 h, wiec ten pierwszy punkt w ogole nie stawal sie oknem.
         WYJATEK 2 — ostatni segment pliku, w ktorym odczyty sa w widelkach co
         najmniej MIN_W_WIDELKACH_KONIEC_PLIKU az do konca zapisu: zapis urwal sie
         (kopia pliku w trakcie pomiaru), gdy komora trzymala punkt (zlecenie 243).
    """
    seg_dt0    = data[i][0]
    seg_end_dt = data[j - 1][0]
    seg_t      = data[i][1]                   # Tzadana (nastawa temperatury)
    seg_c      = data[i][2]                   # RHzadana (nastawa wilgotnosci)
    if seg_dt0 is None or seg_end_dt is None:
        return None

    temp_only = tylko_temp or (seg_c is None or seg_c == 0.0)

    def _w_widelkach(ki):
        t_odcz = data[ki][idx_t_odcz]
        t_zad = data[ki][1]                   # nastawa w TEJ chwili (po korekcie operatora)
        if t_zad is None or t_odcz is None or abs(t_zad - t_odcz) > prog_temp:
            return False
        if temp_only:
            return True
        rh = data[ki][idx_rh_odcz]
        return rh is not None and not _rozne_procent(seg_c, rh, prog_rh)

    za_krotki = seg_end_dt - seg_dt0 < min_stable
    if za_krotki:
        minut = (seg_end_dt - seg_dt0).total_seconds() / 60
        stabilny_od_startu = pierwszy_w_pliku and any(
            _w_widelkach(ki) for ki in range(i, j)
            if data[ki][0] is not None
            and data[ki][0] - seg_dt0 <= PIERWSZY_STABILNY_OD_STARTU)
        # Ostatni segment: zapis urwal sie (kopia pliku zrobiona w trakcie pomiaru),
        # gdy komora trzymala punkt. Zlecenie 243: histereza 40 °C / 60 % (poz. 6)
        # — 108 min na nastawie do konca pliku, odczyty od ~95 min w widelkach.
        w_widelkach_do_konca = None
        if ostatni_w_pliku:
            ki = j - 1
            while ki >= i and (data[ki][0] is None or _w_widelkach(ki)):
                ki -= 1
            if ki + 1 < j and data[ki + 1][0] is not None:
                w_widelkach_do_konca = seg_end_dt - data[ki + 1][0]
        if stabilny_od_startu and seg_end_dt - seg_dt0 >= MIN_OKNO_ANALIZY:
            print(f"  [Start pliku] Pierwszy segment T={seg_t} RH={seg_c} trwa tylko "
                  f"{minut:.0f} min, ale komora byla "
                  f"w nastawie od poczatku zapisu — traktuje go jako punkt.")
        elif (w_widelkach_do_konca is not None
              and w_widelkach_do_konca >= MIN_W_WIDELKACH_KONIEC_PLIKU):
            print(f"  [Koniec pliku] UWAGA: ostatni segment T={seg_t} RH={seg_c} trwa tylko "
                  f"{minut:.0f} min (zapis sie konczy), odczyty komory w widelkach od "
                  f"{w_widelkach_do_konca.total_seconds() / 60:.0f} min — traktuje go jako "
                  f"punkt. Sprawdz, czy plik TXT jest kompletny (kopia w trakcie pomiaru?).")
        else:
            return None                       # punkt zbyt krotki — pomijamy

    entry_dt = None
    for ki in range(i, j):
        t_odcz = data[ki][idx_t_odcz]         # Todczytana (odczyt komory)
        t_zad = data[ki][1]                   # nastawa w tej chwili
        if t_zad is None or t_odcz is None or abs(t_zad - t_odcz) > prog_temp:
            continue                          # temperatura poza widelkami
        if temp_only:
            entry_dt = data[ki][0]            # sama temperatura w widelkach
            break
        rh = data[ki][idx_rh_odcz]            # RHodczytana (odczyt komory)
        if rh is not None and not _rozne_procent(seg_c, rh, prog_rh):
            entry_dt = data[ki][0]            # OBA (T i RH) w widelkach
            break

    if entry_dt is not None:
        start_time = entry_dt + min_po        # 2h po wejsciu w widelki
    else:
        start_time = seg_dt0 + min_stable     # brak wejscia — rozgrzewka od poczatku

    # Nie "zjadaj" calego punktu: zostaw ogon pomiarowy na koncu.
    latest = seg_end_dt - MIN_OKNO_ANALIZY
    if start_time > latest:
        start_time = latest
    if start_time < seg_dt0:
        start_time = seg_dt0

    for ki in range(i, j):
        if data[ki][0] and data[ki][0] >= start_time:
            return ki
    return None


def _zmiana_trzymana(data, seg_dt0, j):
    """
    Zmiana nastawy T w wierszu j jest korekta (nie krokiem rampy), gdy nastawa
    odniesienia stala od seg_dt0 i nowa nastawa stoi co najmniej
    MIN_CZAS_NASTAWY_ODNIESIENIA (albo do konca pliku).
    """
    dt_j = data[j][0]
    if dt_j is None or seg_dt0 is None or dt_j - seg_dt0 < MIN_CZAS_NASTAWY_ODNIESIENIA:
        return False
    b, c = data[j][1], data[j][2]
    for k in range(j + 1, len(data)):
        if data[k][1] != b or data[k][2] != c:
            return data[k][0] is not None and data[k][0] - dt_j >= MIN_CZAS_NASTAWY_ODNIESIENIA
    return True


def _rh_bez_znaczenia(t, rh):
    """
    Czy nastawa RH (t, rh) jest dla punktu bez znaczenia, gdy w pliku nie ma
    higrometru wzorcowego — wilgotnosci i tak nie da sie wtedy wzorcowac.

    Zlecenie 258 (same termometry Efento): 8,3 °C najpierw z RH 30 % (99 min),
    potem z wylaczona wilgotnoscia, RH 0 (82 min). Zmiana RH dzielila punkt na dwa
    krotsze niz 2 h i zaden nie trafial do obserwacji, choc temperatura stala 3 h.

    Wyjatek jak w _process_segment: strefa SUSZENIA/postoju (T ~ pokojowa, niska
    nastawa RH) — komora zaparkowana po pomiarze nie moze doklejac sie do punktu.
    """
    if t is None or rh is None:
        return False
    return not (rh > 0 and SUSZENIE_T_ZAKRES[0] <= t <= SUSZENIE_T_ZAKRES[1]
                and rh <= SUSZENIE_RH_MAX)


def _find_all_analysis_windows(data, min_stable, idx_t_odcz=5, idx_rh_odcz=6,
                               min_po=None, prog_temp=None, prog_rh=None):
    """
    Dla każdego segmentu stabilnego B+C wyznacza okno analizy (start_idx, end_idx),
    gdzie end_idx = pierwszy wiersz ze zmianą B lub C (wyłącznie).

    Start okna liczy _oblicz_start_okna: okno rusza min_po (2h) od wejścia odczytów w
    widełki (T: |Todczytana-Tzadana| <= prog_temp °C; RH: prog_rh % od RHzadana). Dla
    tylko-temp liczy się sama temperatura. Fallback: po min_stable od początku.
    idx_t_odcz / idx_rh_odcz = indeksy Todczytana / RHodczytana w krotce (5/6 dla CC, 8/9 dla CC-04).
    """
    if min_po is None:
        min_po = STABILIZACJA_PO_RH
    if prog_temp is None:
        prog_temp = PROG_WEJSCIA_TEMP
    if prog_rh is None:
        prog_rh = PROG_WEJSCIA_RH_PROC

    windows = []
    n = len(data)
    i = 0
    pierwszy = True          # pierwszy segment z nastawami w pliku
    bez_higrometru = bool(data) and all(w[3] is None for w in data)
    while i < n:
        seg_b, seg_c, seg_dt0 = data[i][1], data[i][2], data[i][0]
        if seg_b is None or seg_c is None or seg_dt0 is None:
            i += 1
            continue

        # Koniec bieżącego segmentu stabilnego (stałe B i C). Korekta nastawy T o kilka
        # dziesiatych (37 -> 37,3 -> 37,4, zeby lepiej trafic w punkt) to nadal ten sam
        # punkt — liczona od nastawy na poczatku punktu. Zmiana RH konczy punkt —
        # chyba ze w calym pliku nie ma higrometru wzorcowego (patrz _rh_bez_znaczenia).
        # Korekta to zmiana TRZYMANA: nastawa przed nia i po niej stoi co najmniej
        # MIN_CZAS_NASTAWY_ODNIESIENIA. Krok rampy (nastawa zmienia sie co kilkadziesiat
        # sekund) konczy segment — inaczej rampa wejscia byla nastawa odniesienia,
        # a poczatek rampy wyjscia doklejal sie do konca punktu.
        j = i + 1
        zmiany_rh = []
        while j < n:
            b, c = data[j][1], data[j][2]
            if b is None or abs(b - seg_b) > TOL_KOREKTY_NASTAWY_T + 1e-9:
                break
            if c != data[j - 1][2]:
                if not (bez_higrometru and _rh_bez_znaczenia(data[j - 1][1], data[j - 1][2])
                        and _rh_bez_znaczenia(b, c)):
                    break
                zmiany_rh.append(j)
            if b != data[j - 1][1] and not _zmiana_trzymana(data, seg_dt0, j):
                break
            j += 1

        for k in zmiany_rh:
            print(f"  [Tylko temperatura] T={data[k][1]}: nastawa RH {data[k - 1][2]:g} -> "
                  f"{data[k][2]:g} o {data[k][0]:%H:%M} nie dzieli punktu — w pliku nie ma "
                  f"higrometru wzorcowego, mierzona jest sama temperatura.")
        start_idx = _oblicz_start_okna(data, i, j, idx_t_odcz, idx_rh_odcz,
                                       min_stable, min_po, prog_temp, prog_rh,
                                       pierwszy_w_pliku=pierwszy, ostatni_w_pliku=j >= n,
                                       tylko_temp=bool(zmiany_rh))
        pierwszy = False
        if start_idx is not None:
            windows.append((start_idx, j))

        i = j  # następny segment

    return windows


MAKS_ROZRZUT_T = 0.1      # [°C] kryterium L: rozrzut 15-minutowy kazdego czujnika


def _niestabilnosc(wiersz, idx_l, temp_only):
    """
    Najgorszy rozrzut 15-minutowy wiersza jako ulamek kryterium (1.0 = granica):
    L kazdego uzytego czujnika do MAKS_ROZRZUT_T, a w punkcie z wilgotnoscia takze K
    (punkt rosy) do get_k_threshold. None, gdy brakuje danych do oceny.
    """
    ls = [wiersz[j] for j in idx_l]
    if not ls or any(l is None for l in ls):
        return None
    wynik = max(ls) / MAKS_ROZRZUT_T
    if not temp_only:
        prog_k = get_k_threshold(wiersz[1], wiersz[2])
        if wiersz[3] is None or not prog_k:
            return None
        wynik = max(wynik, wiersz[3] / prog_k)
    return wynik


def _wybierz_okno(kandydaci, zapas, alternatywa=None, spokojne=0.0, rownosc=None,
                  zmiana_rownosci=None, tol_rownosci=0.0):
    """
    kandydaci: [(ocena, [5 indeksow]), ...] w kolejnosci czasu.

    kandydaci: ocena okna = jego NAJGORSZY rozrzut (mniej = stabilniej).
    Najpozniejsze okno z ocena <= max(najlepsza + zapas, spokojne): przyrzady dochodza
    do nastaw wolniej niz komora, a wszystkie kandydaty i tak spelniaja kryterium.
    Zapas i spokojne 0 = najlepsza ocena (remis -> pozniejsze okno). Gdy wybrane okno nie jest
    najlepszym — najlepsze trafia do `alternatywa` jako (ocena_najl, okno, ocena_wybr).

    rownosc(okno) -> rozrzut wzorca w 5 wierszach (zaokraglony) albo None: wsrod okien
    w granicy wygrywa najpozniejsze z rozrzutem najwyzej o `tol_rownosci` wiekszym od
    najmniejszego (patrz ROWNE_OKNO). Gdy to zmienia wybor, do `zmiana_rownosci` trafia
    (okno_najpozniejsze, jego_rozrzut, rozrzut_wybr).
    """
    if not kandydaci:
        return None
    najlepsza = min(s for s, _o in kandydaci)
    najlepsze = [o for s, o in kandydaci if s == najlepsza][-1]
    granica = max(najlepsza + zapas, spokojne)
    w_granicy = [(s, o) for s, o in kandydaci if s <= granica + 1e-9]
    wybrana, wybrane = w_granicy[-1]
    if rownosc is not None:
        znane = [(r, s, o) for (s, o), r in zip(w_granicy, map(rownosc, (o for _s, o in w_granicy)))
                 if r is not None]
        if znane:
            r_min = min(r for r, _s, _o in znane)
            r_wybr, s_wybr, o_wybr = [x for x in znane
                                      if x[0] <= r_min + (tol_rownosci or 0.0) + 1e-9][-1]
            if o_wybr != wybrane and zmiana_rownosci is not None:
                zmiana_rownosci.append((wybrane, rownosc(wybrane), r_wybr))
            wybrana, wybrane = s_wybr, o_wybr
    if alternatywa is not None and wybrane != najlepsze:
        alternatywa.append((najlepsza, najlepsze, wybrana))
    return wybrane


def _wzorce(rows, file_type='CC'):
    """
    Wskazania wzorca dla kazdego wiersza pliku: (%rh higrometru, (T czujnikow Pt100, ...)).
    CC: kolumna I (%rh) i J (tempCh001); CC-04: '%rh' i tempCh czterech kanalow glownych —
    tak jak na wykresie punktu. Brak/'brak'/NaN = None.
    """
    if file_type == 'CC04':
        i_rh = CC04_KOLUMNY.index('%rh')
        i_t = [CC04_KOLUMNY.index(f'tempCh{ch}') for ch in CC04_KANALY_GLOWNE]
    else:
        i_rh, i_t = 8, [9]

    def g(row, i):
        return _s_to_float(row[i]) if i < len(row) else None
    return [(g(row, i_rh), tuple(g(row, i) for i in i_t)) for row in rows]


def _rozrzut_wzorca(wzorce, okno, temp_only, kanaly=(0,)):
    """
    Rozrzut wzorca w wierszach okna, zaokraglony jak w podpisie wykresu punktu: wilgotnosc
    wzorcowa do 0,1 %RH, a w punkcie tylko-temperatura najwiekszy rozrzut uzytych czujnikow
    Pt100 do 0,01 °C. None, gdy brakuje wskazan (np. kanal 'brak').
    """
    if temp_only:
        rozrzuty = []
        for k in kanaly:
            v = [wzorce[i][1][k] if k < len(wzorce[i][1]) else None for i in okno]
            if all(x is not None for x in v):
                rozrzuty.append(max(v) - min(v))
        return round(max(rozrzuty), 2) if rozrzuty else None
    v = [wzorce[i][0] for i in okno]
    if any(x is None for x in v):
        return None
    return round(max(v) - min(v), 1)


def _bez_narastania(kandydaci, score_fn, data):
    """
    Odrzuca okna na zboczu: ocena (okno + SPOKOJ_PO_OKNIE) wyzsza od rozrzutu na
    starcie okna o wiecej niz NARASTANIE_PROC % kryterium. Rozrzut na starcie patrzy
    15 min wstecz, wiec w rownym (nawet szumiacym) odcinku obie wartosci sa podobne,
    a gdy komora zaczyna uciekac — ocena rosnie. Gdy odpadlyby wszystkie, zostaja wszystkie.
    """
    if not kandydaci or NARASTANIE_PROC is None or NARASTANIE_PROC < 0:
        return kandydaci
    rowne = [(s, o) for s, o in kandydaci
             if s - (score_fn(o[0]) or 0.0) <= NARASTANIE_PROC / 100.0 + 1e-9]
    if rowne and len(rowne) < len(kandydaci):
        ost = max((o for s, o in kandydaci if (s, o) not in rowne), key=lambda o: o[0])
        print(f"      [Stabilnosc] pomijam okna na zboczu (rozrzut rosnie o > {NARASTANIE_PROC:g} % "
              f"kryterium), ostatnie od {data[ost[0]][0]:%H:%M}.")
    return rowne or kandydaci


def _find_best_minute_reps(data, valid_indices, start_idx, end_idx, score_fn, alternatywa=None,
                           prog=None, rownosc=None, tol_rownosci=0.0, wg_rownosci=False):
    """
    Bezposrednia optymalizacja po wyniku score_fn.

    score_fn(i) -> float|None: niestabilnosc wiersza i jako ulamek kryterium
    (0 = idealnie, 1 = granica; patrz _niestabilnosc). None = brak danych.
    prog — wartosc score_fn, powyzej ktorej kryterium nie jest spelnione (None: nie
    sprawdzamy — sciezka awaryjna, w ktorej kryterium i tak nie bylo spelnione).

    1. Dla kazdej pelnej minuty szuka najblizszego waznego wiersza (max 30s od :00).
    2. Okno (5 kolejnych minut) ocenia NAJGORSZYM rozrzutem w oknie i przez
       SPOKOJ_PO_OKNIE po nim — rozrzuty patrza 15 min wstecz, wiec dopiero te
       wiersze mowia, czy w oknie nie zaczela sie juz ucieczka komory.
    3. Odpadaja okna, po ktorych w tym czasie kryterium przestaje byc spelnione (prog).
    4. Z pozostalych: najpozniejsze spokojne, a gdy takich nie ma — najpozniejsze
       z ocena w zapasie od najlepszej (patrz _wybierz_okno). Z `rownosc` (rozrzut wzorca
       w oknie) — sposrod nich to z najrowniejszym wzorcem (ROWNE_OKNO).
    wg_rownosci=True (punkt pomaranczowy): wszystkie okna z odstepem od konca punktu (bez
    filtra zbocza i zapasu K/L), wygrywa najrowniejszy wzorzec; okna spelniajace kryterium
    z 7 min po nich maja pierwszenstwo.

    Zwraca liste 5 indeksow (0-based do `data`) lub None.
    """
    MAX_SEC = 30
    ONE_MIN = datetime.timedelta(minutes=1)

    if not valid_indices:
        return None

    dt_start = data[start_idx][0]
    dt_end   = data[end_idx - 1][0]
    if dt_start is None or dt_end is None:
        return None

    # Posortowane wazne wiersze: (datetime, score, data_idx)
    vrows = sorted(
        [(data[i][0], score_fn(i), i) for i in valid_indices
         if data[i][0] is not None and score_fn(i) is not None],
        key=lambda x: x[0]
    )
    vtimes = [vr[0] for vr in vrows]

    # Dla kazdej pelnej minuty szukamy najblizszego waznego wiersza
    cur = dt_start.replace(second=0, microsecond=0)
    minute_reps = {}   # minute_dt -> (score, data_idx)

    while cur <= dt_end + ONE_MIN:
        lo = bisect.bisect_left(vtimes,  cur - datetime.timedelta(seconds=MAX_SEC))
        hi = bisect.bisect_right(vtimes, cur + datetime.timedelta(seconds=MAX_SEC))
        if lo < hi:
            best = min(vrows[lo:hi], key=lambda x: abs((x[0] - cur).total_seconds()))
            minute_reps[cur] = (best[1], best[2])
        cur += ONE_MIN

    # Wybieramy 5 kolejnych minut z minimalna srednia score
    all_minutes = sorted(minute_reps.keys())
    if len(all_minutes) < 5:
        return None

    # Odstep od konca punktu. Przy plaskich odczytach wszystkie okna maja te sama
    # srednia, a remis rozstrzygany jest na korzysc POZNIEJSZEGO okna — reprezentanci
    # ladowali wiec tuz przed zmiana nastawy. Na takim styku komora zaczyna juz
    # przechodzic do kolejnego punktu, a 15-minutowe rozrzuty lapia probki zza
    # granicy — odczyty wychodza "rozmazane". Cofamy dozwolony koniec okna.
    granica = dt_end - ODSTEP_OD_KONCA_PUNKTU

    # Wszystkie wiersze punktu z ocena (nie tylko wazne) — do tego, co PO oknie.
    oceny = [(data[i][0], s) for i, s in ((i, score_fn(i)) for i in range(start_idx, end_idx))
             if data[i][0] is not None and s is not None]
    oceny_t = [t for t, _s in oceny]

    def _po_oknie(okno):
        lo = bisect.bisect_left(oceny_t, data[okno[0]][0])
        hi = bisect.bisect_right(oceny_t, data[okno[-1]][0] + SPOKOJ_PO_OKNIE)
        return max([s for _t, s in oceny[lo:hi]] + [score_fn(i) for i in okno])

    def _kandydaci(z_odstepem, z_prog=True):
        wynik = []
        for pos in range(len(all_minutes) - 4):
            group = [all_minutes[pos + j] for j in range(5)]
            if any(group[j + 1] - group[j] != ONE_MIN for j in range(4)):
                continue
            if z_odstepem and group[4] > granica:
                continue          # okno siega zbyt blisko zmiany nastawy
            okno = [minute_reps[m][1] for m in group]
            ocena = _po_oknie(okno)
            if z_prog and prog is not None and ocena > prog + 1e-9:
                continue          # zaraz po oknie komora traci stabilnosc
            wynik.append((ocena, okno))
        return wynik

    def hm(o):
        return (f"{data[o[0]][0] + datetime.timedelta(seconds=30):%H:%M}–"
                f"{data[o[-1]][0] + datetime.timedelta(seconds=30):%H:%M}")

    if wg_rownosci and rownosc is not None:
        # Punkt pomaranczowy: K/L nie wskaze tu dobrego okna (patrz _fallback_reprezentanci).
        # Okna, po ktorych kryterium jest spelnione, maja pierwszenstwo, gdy sa.
        pula = [(s, o) for s, o in (_kandydaci(True, z_prog=False)
                                    or _kandydaci(False, z_prog=False))
                if rownosc(o) is not None]
        if not pula:
            return None
        pula = [(s, o) for s, o in pula if s <= 1.0 + 1e-9] or pula
        wybrane = _wybierz_okno(pula, float("inf"), rownosc=rownosc, tol_rownosci=tol_rownosci)
        print(f"      [Rownosc] punkt pomaranczowy: okno {hm(wybrane)} wg rownosci wzorca "
              f"(rozrzut 5 wierszy {rownosc(wybrane):g}), a nie najmniejszego K/L.")
        return wybrane

    kandydaci = _kandydaci(True)
    kandydaci = _bez_narastania(kandydaci, score_fn, data)
    if not kandydaci and prog is not None:
        # Nie ma okna, po ktorym komora stala spokojnie — najspokojniejsze z reszty.
        kandydaci = _kandydaci(True, z_prog=False)
        if kandydaci:
            print(f"      [UWAGA] W zadnym momencie punktu stabilnosc nie trzyma sie "
                  f"{int(SPOKOJ_PO_OKNIE.total_seconds() // 60)} min po oknie — "
                  f"sprawdz ten punkt w obserwacji.")
            return min(kandydaci, key=lambda k: (k[0], -k[1][-1]))[1]
    if not kandydaci and ODSTEP_OD_KONCA_PUNKTU:
        # Punkt za krotki, by zachowac odstep — bierzemy najlepsze okno mimo
        # wszystko, ale glosno o tym mowimy (odczyty moga byc z okolic styku).
        print(f"      [UWAGA] Punkt jest za krotki na odstep "
              f"{int(ODSTEP_OD_KONCA_PUNKTU.total_seconds() // 60)} min od zmiany "
              f"nastawy — reprezentanci wybrani az do konca punktu.")
        kandydaci = _kandydaci(False) or _kandydaci(False, z_prog=False)

    zmiana_rownosci = []
    wybrane = _wybierz_okno(kandydaci, ZAPAS_STABILNOSCI_PROC / 100.0, alternatywa,
                            spokojne=SPOKOJNE_OKNO_PROC / 100.0, rownosc=rownosc,
                            zmiana_rownosci=zmiana_rownosci, tol_rownosci=tol_rownosci)
    if zmiana_rownosci:
        okno_p, r_p, r_w = zmiana_rownosci[0]
        print(f"      [Rownosc] okno {hm(wybrane)}: rozrzut wzorca w 5 wierszach {r_w:g}; "
              f"najpozniejsze spokojne {hm(okno_p)} mialo "
              f"{'-' if r_p is None else format(r_p, 'g')}.")
    if wybrane and prog is not None:
        zerwanie = next((t for t, s in oceny if t > data[wybrane[-1]][0] and s > prog + 1e-9), None)
        if zerwanie is not None:
            print(f"      [Stabilnosc] komora traci stabilnosc o {zerwanie:%H:%M:%S}, zmiana nastawy "
                  f"{dt_end:%H:%M:%S} — okno wybrane przed zerwaniem.")
    return wybrane


def _szerokosc_danych(ws, domyslna):
    """
    Ile kolumn arkusz NAPRAWDE ma — liczone po naglowkach w wierszu 1.

    Nie mozna tu uzyc ani stalej z ukladu, ani ws.max_column:
      • stala (np. 33 kolumny CC-04) nie wie o kolumnach pominietych, bo kanal
        nie byl uzywany — kolorowanie ciagnelo sie wtedy daleko poza dane,
        a znacznik numeru punktu ladowal kilkanascie kolumn na prawo,
      • ws.max_column zwraca szerokosc SZABLONU, bo wyczyszczone komorki nadal
        istnieja (maja jedynie wartosc None).
    """
    szerokosc = 0
    for kol in range(1, (ws.max_column or domyslna) + 1):
        if ws.cell(row=1, column=kol).value in (None, ""):
            break
        szerokosc = kol
    return szerokosc or domyslna


def _apply_fill(ws, excel_row, fill, n_cols=12):
    for col in range(1, n_cols + 1):
        ws.cell(row=excel_row, column=col).fill = fill


def _apply_bold(ws, excel_row, n_cols=12):
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=excel_row, column=col)
        f = cell.font
        cell.font = Font(
            name=f.name, size=f.size, italic=f.italic,
            underline=f.underline, strike=f.strike, color=f.color,
            bold=True,
        )


def _rozne_procent(nastawa, odczyt, prog_proc):
    """
    True, gdy odczyt komory rozni sie od nastawy o wiecej niz prog_proc [%].
    Brak ktorejkolwiek wartosci -> False (nie filtrujemy). Nastawa ~0 -> porownanie
    bezwzgledne (prog traktowany jako wartosc), by uniknac dzielenia przez zero.
    """
    if nastawa is None or odczyt is None:
        return False
    baza = abs(nastawa)
    if baza < 1e-9:
        return abs(odczyt) > prog_proc
    return abs(nastawa - odczyt) / baza * 100.0 > prog_proc


def _poza_nastawa(nastawa, odczyt, prog_proc, tol_abs):
    """
    True, gdy komora NIE osiagnela nastawy: odczyt jest poza progiem WZGLEDNYM
    (prog_proc [%]) I JEDNOCZESNIE poza tolerancja BEZWZGLEDNA (tol_abs).
    Podwojny warunek chroni przed falszywym odrzuceniem przy malych nastawach
    (np. RH 8% vs 7,1% to 11% wzglednie, ale tylko 0,9 %RH — punkt jest poprawny).
    """
    if nastawa is None or odczyt is None:
        return False
    if abs(nastawa - odczyt) <= tol_abs:
        return False
    return _rozne_procent(nastawa, odczyt, prog_proc)


def _reps_ostatnie_minuty(data, start_idx, end_idx, k=5):
    """
    Awaryjny wybor reprezentantow: po jednym wierszu na minute, k OSTATNICH minut
    okna (najblizej konca punktu). Uzywane gdy nie ma 5 kolejnych minut spelniajacych
    kryteria — bierzemy po prostu najblizsze po czasie (koniec punktu = najstabilniej).
    """
    by_min = {}
    for i in range(start_idx, end_idx):
        dt = data[i][0]
        if dt is None:
            continue
        m = dt.replace(second=0, microsecond=0)
        cur = by_min.get(m)
        if cur is None or dt.second < data[cur][0].second:
            by_min[m] = i
    minuty = sorted(by_min)
    if not minuty:
        return None
    return [by_min[m] for m in minuty[-k:]]


def _fallback_reprezentanci(data, start_idx, end_idx, score_fn, rownosc=None, tol_rownosci=0.0):
    """
    Wybor reprezentantow BEZ twardych kryteriow (K/L, filtr nastawy) — dla punktow,
    ktore kryterium NIE przeszly, ale i tak chcemy je pokazac/wpisac (na pomaranczowo).

    Z `rownosc` (ROWNE_OKNO): okno z najrowniejszym wzorcem. Zlecenie 244, 07.12, 23 °C /
    7,5 %RH: komora kolysala wilgotnoscia fala ~25 min (12,4..13,2 %RH), K przez caly punkt
    0,53..0,78 przy progu 0,45. 'Najmniej zle K' lapalo zbocze fali (12,8 -> 12,5), bo K patrzy
    15 min wstecz i na dnie fali widzi cale zejscie — a tam wzorzec stoi, a przyrzady,
    spoznione wzgledem komory, maja najmniejszy blad.
    Bez `rownosc` albo bez wskazan wzorca: najlepsze 5 kolejnych minut wg score_fn;
    gdy sie nie da — 5 ostatnich minut.
    """
    valid = [i for i in range(start_idx, end_idx)
             if data[i][0] is not None and score_fn(i) is not None]
    if rownosc is not None:
        reps = _find_best_minute_reps(data, valid, start_idx, end_idx, score_fn, rownosc=rownosc,
                                      tol_rownosci=tol_rownosci, wg_rownosci=True)
        if reps:
            return reps
    reps = _find_best_minute_reps(data, valid, start_idx, end_idx, score_fn)
    if reps:
        return reps
    return _reps_ostatnie_minuty(data, start_idx, end_idx, 5)


def _oznacz_blok(ws, data, start_idx, end_idx, rep_indices, n_cols,
                 fill_light, fill_dark, powod=None):
    """
    Koloruje 5-minutowy blok (fill_light) + reprezentantow (fill_dark, pogrubienie).
    Gdy podano `powod` (punkt nie przeszedl kryterium) — dopisuje komentarz w komorce
    NA PRAWO od bloku (kolumna n_cols+2, wiersz pierwszego reprezentanta).
    Zwraca liste wierszy jasnego bloku.
    """
    rep_times  = [data[i][0] for i in rep_indices]
    blok_start = rep_times[0].replace(second=0, microsecond=0)
    blok_end   = blok_start + datetime.timedelta(minutes=5)
    blok = [i for i in range(start_idx, end_idx)
            if data[i][0] is not None and blok_start <= data[i][0] <= blok_end]
    for i in blok:
        _apply_fill(ws, 2 + i, fill_light, n_cols)
    for i in rep_indices:
        _apply_fill(ws, 2 + i, fill_dark, n_cols)
        _apply_bold(ws, 2 + i, n_cols)
    if powod:
        kom = ws.cell(row=2 + rep_indices[0], column=n_cols + 2)   # +1 zajmuje znacznik nr punktu
        kom.value = (f"UWAGA (nie na zielono): {powod}. Wybrano 5 wierszy "
                     + ("z najrowniejszym wzorcem." if ROWNE_OKNO else "najblizszych czasowo."))
        kom.fill  = fill_dark
        fo = kom.font
        kom.font = Font(name=fo.name, size=fo.size, bold=True, italic=True, color='9C5700')
    return blok


def _oznacz_alternatywe(ws, alternatywa, n_cols):
    """
    Najlepsze wg kryterium okno, gdy wybrano pozniejsze: jasna zielen, bez pogrubienia —
    do recznej zamiany. Nie idzie do protokolu. W arkuszu sam kolor (bez dopisku obok),
    procenty kryterium sa w logu.
    """
    najlepsza, okno, wybrana = alternatywa
    for i in okno:
        _apply_fill(ws, 2 + i, FILL_LIGHT, n_cols)
    print(f"    Alternatywa (najstabilniejsze okno, {najlepsza:.0%} kryterium): wiersze Excel "
          f"{2 + okno[0]}–{2 + okno[-1]}; wybrano pozniejsze okno ({wybrana:.0%} kryterium).")


def _process_segment(ws, data, start_idx, end_idx, seg_num, file_type='CC',
                     punkt_z_pz=False, wzorce=None):
    """
    Analizuje jeden segment i koloruje go w arkuszu obserwacji:
      • komora NIE osiagnela nastawy  -> POMIJAMY (to nie punkt, tylko przejscie/suszenie),
      • kryterium stabilnosci spelnione   -> ZIELONY (jasny blok + ciemni reprezentanci),
      • kryterium stabilnosci niespelnione -> POMARANCZOWY + komentarz z POWODEM
        (punkt jest realny, wiec go NIE gubimy — bierzemy najblizsze po czasie).

    `punkt_z_pz=True` — segment zostal DOPASOWANY do punktu zamowionego w PZ. Wtedy nie
    zgadujemy juz, czy to punkt pomiarowy: PZ o tym przesadza. Rozbieznosc nastawy z
    odczytem komory (np. nastawa 7,5 %RH, a komora trzyma ~13,7 % — przy tak niskiej
    wilgotnosci to normalne) daje wtedy POMARANCZOWY z uwaga, a nie pominiecie punktu.

    `wzorce` — wynik _wzorce(rows): wskazania wzorca do wyboru najrowniejszego okna
    (ROWNE_OKNO). None = najpozniejsze spokojne okno.

    Zwraca krotke (rep_indices, powod):
      powod = None  -> punkt zielony (OK),
      powod = tekst -> punkt pomaranczowy (przyczyna),
      (None, None)  -> segment pominiety (nie jest punktem pomiarowym).
    """
    t0 = data[start_idx][0]
    t1 = data[end_idx - 1][0]
    # Nastawa z konca punktu — po ewentualnej korekcie operatora (37 -> 37,4).
    b  = data[end_idx - 1][1]
    c  = data[start_idx][2]
    print(f"  Segment {seg_num}: Excel row {2+start_idx}–{2+end_idx-1}  "
          f"T={b} RH={c}  ({t0} – {t1})")

    is_cc04    = (file_type == 'CC04')
    temp_only  = (c is not None and c == 0.0)
    # Bez higrometru wzorcowego (rozrzut punktu rosy pusty w CALYM segmencie)
    # wilgotnosci nie da sie wzorcowac, wiec nastawa RH komory nic tu nie znaczy.
    # Zlecenie 221: pomiar bez higrometru, punkt -10 °C z nastawa RH 30 %, a komora
    # ponizej zera wilgotnosci nie reguluje (~68 %). Porownanie nastawy z odczytem
    # odrzucalo przez to idealnie stabilny punkt temperatury jako 'przejscie'.
    #
    # Wyjatek: strefa SUSZENIA/postoju (T ~ pokojowa, niska nastawa RH). Tak wyglada
    # komora zaparkowana po pomiarze — w zleceniu 221 to 25 godzin 23 °C / 30 %.
    # Tam zostaje dotychczasowe zachowanie: rozjazd nastawy RH z odczytem odrzuca
    # segment, inaczej postoj trafilby do protokolu jako punkt.
    w_strefie_suszenia = (
        b is not None and c is not None and c > 0
        and SUSZENIE_T_ZAKRES[0] <= b <= SUSZENIE_T_ZAKRES[1]
        and c <= SUSZENIE_RH_MAX)
    if (not temp_only and not w_strefie_suszenia
            and all(data[i][3] is None for i in range(start_idx, end_idx))):
        print(f"    [Tylko temperatura] brak danych higrometru wzorcowego w segmencie — "
              f"nastawa RH {c}% nie jest wzorcowana, jej nie sprawdzam.")
        temp_only = True
    n_cols     = _szerokosc_danych(ws, len(CC04_KOLUMNY) if is_cc04 else 12)
    n_l        = '4L' if is_cc04 else 'L'
    crit_label = n_l if temp_only else f"K+{n_l}"   # skrot techniczny (do konsoli)
    # Opis warunku stabilnosci po polsku (do komentarza w arkuszu — zrozumialy dla operatora)
    if temp_only:
        warunek_txt = "rozrzut temperatury czujnikow w 15 min <= 0,1 st.C"
    else:
        warunek_txt = "rozrzut temperatury czujnikow w 15 min <= 0,1 st.C oraz rozrzut punktu rosy w normie"

    # Kanaly czujnikow FAKTYCZNIE uzyte w tym pomiarze. Multimetr zapisuje kolumny tylko
    # dla podlaczonych czujnikow (np. 2 z 4: Ch105 i Ch107), reszta jest pusta. Kryterium
    # rozrzutu wolno sprawdzac WYLACZNIE na uzytych kanalach — inaczej brak danych z
    # niepodlaczonego wejscia dyskwalifikuje kazdy wiersz i punkt zawsze wychodzi
    # 'niestabilny', mimo ze rozrzut realnych czujnikow wynosi 0.
    if is_cc04:
        idx_l = [j for j in range(4, 8)
                 if any(data[i][j] is not None for i in range(start_idx, end_idx))]
    else:
        idx_l = [4]

    # Score function (wspolna dla sciezki normalnej i awaryjnej): ulamek kryterium
    score_fn = lambda i: _niestabilnosc(data[i], idx_l, temp_only)
    rownosc = None
    tol_rownosci = ROWNE_TOL_T if temp_only else ROWNE_TOL_RH
    if ROWNE_OKNO and wzorce:
        kanaly = [j - 4 for j in idx_l]     # pozycje kanalow w krotce T wzorca
        rownosc = lambda okno: _rozrzut_wzorca(wzorce, okno, temp_only, kanaly)

    powod       = None    # None => zielony (OK); tekst => pomaranczowy (przyczyna)
    rep_indices = None
    alternatywa = []      # najlepsze okno, gdy wybrano pozniejsze w granicach zapasu

    # 1) Czy komora w ogole osiagnela nastawe? Jesli NIE — to nie jest punkt pomiarowy,
    #    tylko przejscie/suszenie (np. wielogodzinne schladzanie) → POMIJAMY segment.
    if FILTR_NASTAWA_ODCZYT:
        d_idx, e_idx = (8, 9) if is_cc04 else (5, 6)
        d_vals = [data[i][d_idx] for i in range(start_idx, end_idx) if data[i][d_idx] is not None]
        e_vals = [data[i][e_idx] for i in range(start_idx, end_idx) if data[i][e_idx] is not None]
        d_med  = statistics.median(d_vals) if d_vals else None
        e_med  = statistics.median(e_vals) if e_vals else None
        odrzuc_t  = _poza_nastawa(b, d_med, MAX_ROZNICA_PROCENT, TOL_ABS_TEMP)
        odrzuc_rh = (not temp_only) and _poza_nastawa(c, e_med, MAX_ROZNICA_PROCENT, TOL_ABS_RH)
        if odrzuc_t or odrzuc_rh:
            czesci = []
            if odrzuc_t:
                czesci.append(f"T: nastawa {b} st.C, komora ~{round(d_med, 2) if d_med is not None else '-'} st.C")
            if odrzuc_rh:
                czesci.append(f"RH: nastawa {c}%, komora ~{round(e_med, 2) if e_med is not None else '-'}%")
            opis = "; ".join(czesci)

            if punkt_z_pz:
                # Punkt zamowiony w PZ — nie pomijamy go. Komora bywa fizycznie
                # niezdolna utrzymac nastawy (zwlaszcza przy bardzo niskiej wilgotnosci),
                # co jest informacja do protokolu, a nie powodem do skasowania punktu.
                powod = f"komora nie utrzymala nastawy — {opis}"
                print(f"    [UWAGA] {powod} — punkt z PZ, wiec zostaje (pomaranczowy).")
            else:
                print(f"    [POMINIETO — nie punkt pomiarowy] komora nie osiagnela nastawy: "
                      + opis + " (przejscie/suszenie).")
                return None, None

    # 2) Wiersze spelniajace kryteria K/L (tylko jesli filtr nie odrzucil)
    if powod is None:
        valid_indices = []
        for i in range(start_idx, end_idx):
            row = data[i]
            dt, temp, rh, k = row[0], row[1], row[2], row[3]
            ls = [row[j] for j in idx_l]     # rozrzut tylko z UZYTYCH kanalow
            if None in (dt, temp, rh):
                continue
            if not ls or any(l is None for l in ls):
                continue
            if any(l > MAKS_ROZRZUT_T for l in ls):
                continue
            if not temp_only:
                if k is None:
                    continue
                threshold = get_k_threshold(temp, rh)
                if threshold is None or k > threshold:
                    continue
            valid_indices.append(i)

        print(f"    Wiersze spelniajace kryteria {crit_label} "
              f"(kanaly uzyte: {len(idx_l)}): {len(valid_indices)}")
        if not idx_l:
            powod = ("brak danych rozrzutu z jakiegokolwiek czujnika — nie da sie ocenic "
                     "stabilnosci punktu")
        elif not valid_indices:
            powod = f"punkt niestabilny — w zadnym momencie nie spelniono warunku: {warunek_txt}"
        else:
            rep_indices = _find_best_minute_reps(data, valid_indices, start_idx, end_idx, score_fn,
                                                 alternatywa=alternatywa, prog=1.0,
                                                 rownosc=rownosc, tol_rownosci=tol_rownosci)
            if rep_indices is None:
                powod = f"komora za malo stabilna — brak 5 kolejnych minut, gdzie {warunek_txt}"

    # 3a) ZIELONY — kryteria spelnione
    if powod is None:
        rep_times = [data[i][0] for i in rep_indices]
        print(f"    Wiersze reprezentacyjne: {[str(t) for t in rep_times]}")
        if not temp_only:
            rep_k = [round(data[i][3], 4) for i in rep_indices]
            print(f"    K (roztdp)  : {rep_k}  srednia={round(sum(rep_k)/5, 4)}")
        if is_cc04:
            for off, lbl in enumerate(['R', 'S', 'T', 'U']):
                vals = [round(data[i][4 + off], 4) for i in rep_indices
                        if data[i][4 + off] is not None]
                if vals:
                    print(f"    L{lbl} (roztemp): {vals}  srednia={round(sum(vals)/len(vals),4)}")
        else:
            rep_l = [round(data[i][4], 4) for i in rep_indices]
            print(f"    L (roztemp) : {rep_l}  srednia={round(sum(rep_l)/5, 4)}")

        if alternatywa:
            _oznacz_alternatywe(ws, alternatywa[0], n_cols)
        blok = _oznacz_blok(ws, data, start_idx, end_idx, rep_indices, n_cols,
                            FILL_LIGHT, FILL_DARK, powod=None)
        if blok:
            print(f"    Wiersze jasno-zielone: {len(blok)} (Excel {2+blok[0]}–{2+blok[-1]})")
        return rep_indices, None

    # 3b) POMARANCZOWY — kryterium niespelnione: nie pomijamy, wybieramy najblizsze po czasie
    fb = _fallback_reprezentanci(data, start_idx, end_idx, score_fn, rownosc=rownosc,
                                 tol_rownosci=tol_rownosci)
    if not fb:
        print(f"    [POMINIETO] {powod} — brak nawet danych zastepczych.")
        return None, None
    _oznacz_blok(ws, data, start_idx, end_idx, fb, n_cols,
                 FILL_WARN_LIGHT, FILL_WARN_DARK, powod=powod)
    print(f"    [POMARANCZOWY] {powod} — oznaczono {len(fb)} reprezentantow (komentarz w kol. {n_cols+2}).")
    return fb, powod


def _oznacz_numery_punktow(ws, segments, file_type):
    """
    Znaczniki nawigacyjne: NUMER punktu (1,2,3...) w kolumnie z prawej, przy pierwszym
    wierszu okna kazdego punktu. Kolumna zawiera liczbe tylko w punktach, wiec w Excelu
    mozna szybko skakac miedzy nimi (Ctrl+strzalka w dol) albo znalezc po numerze.
    Numer = pozycja punktu w protokole. Kolor = stan (zielony / pomaranczowy).
    """
    n_cols_mark = _szerokosc_danych(ws, len(CC04_KOLUMNY) if file_type == 'CC04' else 12)
    marker_col  = n_cols_mark + 1
    ws.cell(row=1, column=marker_col).value = "Nr"
    for i, (rep_idx, powod, *_) in enumerate(segments, 1):
        cell = ws.cell(row=2 + rep_idx[0], column=marker_col)
        cell.value = i
        cell.fill  = FILL_WARN_DARK if powod else FILL_DARK
        fo = cell.font
        cell.font = Font(name=fo.name, size=fo.size, bold=True)


def _mediana_odczytow(data, si, ei, idx):
    """Mediana ODCZYTU komory w oknie (None, gdy brak danych)."""
    wartosci = [data[i][idx] for i in range(si, ei)
                if idx < len(data[i]) and data[i][idx] is not None]
    return statistics.median(wartosci) if wartosci else None


def okna_suszenia(data, windows, tol_t=None):
    """
    Okna, ktore wygladaja na SUSZENIE, a nie na punkt pomiarowy.

    Niska nastawa wilgotnosci (strefa suszenia, np. 23 °C / 28-30 %) bywa i punktem,
    i suszeniem — rozroznia je KOLEJNOSC:
      * punkt  — niska wilgotnosc ROZPOCZYNA serie przy tej temperaturze
                 (23 °C: 30 -> 60 -> 85 -> 60 %); czesto pierwszy w pliku,
      * suszenie — niska wilgotnosc PO serii wyzszych wilgotnosci przy tej samej
                 temperaturze; komora wysusza sie przed przejsciem do 10 / 35 °C.
    Zwraca zbior indeksow okien uznanych za suszenie.
    """
    tol_t = TOL_PUNKT_T if tol_t is None else tol_t
    t_min, t_max = SUSZENIE_T_ZAKRES
    suszenie = set()
    for k, (si, _ei) in enumerate(windows):
        b, c = data[si][1], data[si][2]
        if b is None or c is None or c <= 0 or c > SUSZENIE_RH_MAX:
            continue
        if not (t_min <= b <= t_max):
            continue
        for wcz_si, _wcz_ei in windows[:k]:
            b2, c2 = data[wcz_si][1], data[wcz_si][2]
            if b2 is not None and c2 is not None and abs(b2 - b) <= tol_t and c2 > c + 10:
                suszenie.add(k)
                break
    return suszenie


def _indeksy_suszenia(data, windows, powtorzenie_tylko_na_koncu=False, log=True):
    """
    Indeksy okien bedacych SUSZENIEM (T w SUSZENIE_T_ZAKRES, 0 < RH <= SUSZENIE_RH_MAX):
      * pierwsze okno po powrocie z histerezy (23/60 -> 23/85 -> 23/60 -> [suszenie])
        albo po punkcie tylko-temperatura (RH = 0),
      * powtorzona para (T, RH) — z `powtorzenie_tylko_na_koncu` tylko w OSTATNIM oknie
        pliku (postoj komory po pomiarze). Drugie przejscie zakresu (23/15, 60, 85, 60 po
        pierwszym) to punkty, nie suszenie — tryb WSZYSTKIE_PUNKTY.

    Histereza: (T, RH) pojawia sie ponownie, a miedzy wystapieniami byl segment o tej
    samej T (tolerancja < 1 °C — poprawka czujnika) i innej RH.
    """
    def _t_key(t_val, t_map):
        for k in t_map:
            if abs(k - t_val) < 1.0:
                return k
        return t_val

    t_min, t_max = SUSZENIE_T_ZAKRES
    if powtorzenie_tylko_na_koncu:
        return _indeksy_suszenia_po_kolei(data, windows, _t_key, log)

    last_rh_for_t, seen_tr, post_histereza = {}, set(), set()
    for i, (si, _) in enumerate(windows):
        b, c = data[si][1], data[si][2]
        t = round(b, 1) if b is not None else None
        rh = round(c, 1) if c is not None else None
        if t is None or rh is None:
            continue
        if rh == 0:
            if i + 1 < len(windows):
                post_histereza.add(i + 1)
            if log:
                print(f"  [TYLKO-TEMP] T~{t} RH=0 (seg {i+1}), nastepny seg {i+2} jest po-suszeniowy")
        tk = _t_key(t, last_rh_for_t)
        prev_rh = last_rh_for_t.get(tk)
        if (tk, rh) in seen_tr and prev_rh is not None and prev_rh != rh:
            if i + 1 < len(windows):
                post_histereza.add(i + 1)
            if log:
                print(f"  [HISTEREZA] T~{tk}: ...-> {prev_rh} -> {rh} (seg {i+1}), "
                      f"nastepny seg {i+2} jest po-histerezowy")
        seen_tr.add((tk, rh))
        last_rh_for_t[tk] = rh

    seen_bc, suszenie = set(), set()
    for idx, (start_idx, _end_idx) in enumerate(windows):
        b, c = data[start_idx][1], data[start_idx][2]
        bc = (round(b, 1) if b is not None else None, round(c, 1) if c is not None else None)
        powtorzenie = bc in seen_bc and (not powtorzenie_tylko_na_koncu or idx == len(windows) - 1)
        if (b is not None and c is not None and c > 0 and t_min <= b <= t_max
                and c <= SUSZENIE_RH_MAX and (powtorzenie or idx in post_histereza)):
            suszenie.add(idx)
            if log:
                reason = 'po-histereza' if idx in post_histereza and bc not in seen_bc else 'powtorzenie'
                print(f"  [SUSZENIE/{reason}] Pomijam segment T={b} RH={c}  (start: {data[start_idx][0]})")
        seen_bc.add(bc)
    return suszenie


def _indeksy_suszenia_po_kolei(data, windows, _t_key, log=True):
    """
    Suszenie w trybie WSZYSTKIE_PUNKTY, okno po oknie:
      * histereza = powrot W DOL do pary (T, RH), ktora juz byla, z wyzszej wilgotnosci
        (23/60 -> 23/85 -> 23/60); okno zaraz po niej w strefie suszenia to suszenie,
      * samo suszenie nie jest histereza — zlecenie 242/262: suszenie 23/10 po pierwszym
        przejsciu 'wracalo' do 23/10 z poczatku pliku i gubilo nastepny punkt 23/15,
      * po punkcie tylko-temperatura (RH = 0) tak samo,
      * ostatnie okno pliku powtarzajace pare (T, RH) w strefie suszenia — postoj.
    """
    t_min, t_max = SUSZENIE_T_ZAKRES
    last_rh_for_t, seen_tr, seen_bc, suszenie = {}, set(), set(), set()
    nastepne_suszenie = False
    for i, (si, _) in enumerate(windows):
        b, c = data[si][1], data[si][2]
        t = round(b, 1) if b is not None else None
        rh = round(c, 1) if c is not None else None
        w_strefie = (b is not None and c is not None and 0 < c <= SUSZENIE_RH_MAX
                     and t_min <= b <= t_max)
        bc = (t, rh)
        po_hist, nastepne_suszenie = nastepne_suszenie, False
        koniec = i == len(windows) - 1 and bc in seen_bc
        if w_strefie and (po_hist or koniec):
            suszenie.add(i)
            if log:
                print(f"  [SUSZENIE/{'po-histereza' if po_hist else 'postoj na koncu'}] Pomijam "
                      f"segment T={b} RH={c}  (start: {data[si][0]})")
        if t is not None and rh is not None:
            seen_bc.add(bc)
            if i in suszenie:
                continue                  # suszenie nie zmienia historii punktow
            if rh == 0:
                nastepne_suszenie = True
            tk = _t_key(t, last_rh_for_t)
            prev_rh = last_rh_for_t.get(tk)
            if (tk, rh) in seen_tr and prev_rh is not None and prev_rh > rh:
                nastepne_suszenie = True
                if log:
                    print(f"  [HISTEREZA] T~{tk}: ...-> {prev_rh} -> {rh} (seg {i+1}), "
                          f"nastepny seg {i+2} jest po-histerezowy")
            seen_tr.add((tk, rh))
            last_rh_for_t[tk] = rh
    return suszenie


def _okna_wszystkie_z_pz(data, windows, punkty_pz, idx_t_odcz=5, idx_rh_odcz=6):
    """
    Tryb WSZYSTKIE_PUNKTY: kazde okno poza suszeniem idzie do protokolu, z punktem z PZ
    najblizszym ODCZYTOWI komory (w tolerancji nastawy, bez wylacznosci — powtorzone
    przejscie 23/60 dostaje ten sam punkt). Okno bez punktu z PZ dostaje wlasna nastawe
    (T, RH): zaden przyrzad jej nie zamowil, wiec jego odczyty beda w protokole szare.
    Punkt z PZ, ktory pasuje TYLKO do suszenia, bierze to okno z ostrzezeniem.
    Zwraca [(okno, punkt)] chronologicznie.
    """
    suszenie = _indeksy_suszenia(data, windows, powtorzenie_tylko_na_koncu=True)

    def _pasujace(idx, punkt):
        si, ei = windows[idx]
        b, c = data[si][1], data[si][2]
        t_exp, rh_exp = punkt
        if b is None or abs(b - t_exp) > TOL_PUNKT_T:
            return None
        if rh_exp is not None and (c is None or abs(c - rh_exp) > TOL_PUNKT_RH):
            return None
        t_f = _mediana_odczytow(data, si, ei, idx_t_odcz)
        rh_f = _mediana_odczytow(data, si, ei, idx_rh_odcz)
        dyst = abs((t_f if t_f is not None else b) - t_exp)
        if rh_exp is not None:
            rh_p = rh_f if rh_f is not None else c
            if rh_p is not None:
                dyst += abs(rh_p - rh_exp) / 10.0
        return dyst

    wybrane = {}
    for idx, (si, _ei) in enumerate(windows):
        if idx in suszenie:
            continue
        oceny = [(d, p) for p in dict.fromkeys(punkty_pz or [])
                 if (d := _pasujace(idx, p)) is not None]
        b, c = data[si][1], data[si][2]
        if oceny:
            punkt = min(oceny, key=lambda x: x[0])[1]
            opis = f"punkt z PZ {punkt[0]:g}/{'-' if punkt[1] is None else format(punkt[1], 'g')}"
        else:
            punkt = (round(b, 1) if b is not None else None, round(c, 1) if c is not None else None)
            opis = "spoza PZ — przyrzady z PZ beda tu szare"
        wybrane[idx] = punkt
        print(f"  [PUNKT] Segment {idx + 1} (nastawa {b}/{c}, start {data[si][0]}) — {opis}.")

    for punkt in dict.fromkeys(punkty_pz or []):
        if any(p == punkt for p in wybrane.values()):
            continue
        susz = [i for i in suszenie if _pasujace(i, punkt) is not None]
        etykieta = f"{punkt[0]:g}/{'-' if punkt[1] is None else format(punkt[1], 'g')}"
        if susz:
            i = min(susz, key=lambda i: _pasujace(i, punkt))
            wybrane[i] = punkt
            print(f"  [PZ] UWAGA: punkt {etykieta} pasuje tylko do segmentu {i + 1}, ktory "
                  f"wyglada na suszenie — biore go, sprawdz w obserwacji.")
        else:
            print(f"  [PZ] Punkt {etykieta}: BRAK pasujacego segmentu w obserwacji "
                  f"(sprawdz nastawy komory albo tolerancje TOL_PUNKT_*).")
    return [(windows[i], wybrane[i]) for i in sorted(wybrane)]


def _wybierz_okna_wg_pz(data, windows, punkty_pz, idx_t_odcz=5, idx_rh_odcz=6):
    """
    Wybiera z wykrytych okien te, ktore odpowiadaja punktom ZAMOWIONYM w PZ.

    Kandydatow zawezamy po NASTAWIE komory (tolerancje TOL_PUNKT_T/RH), ale o
    wyborze decyduje ODCZYT — to, co komora naprawde utrzymywala.

    Powod: nastawa bywa celowo przesunieta, zeby uzyskac zadany punkt (operator
    ustawia 28 %, bo komora „przestrzeliwuje" do 30 %). Ranking po samej nastawie
    wybieral wtedy segment o nastawie rownej punktowi — nawet gdy byl to etap
    suszenia, na ktorym komora punktu nie utrzymala (nastawa 30 %, odczyt ~45 %),
    a prawdziwy pomiar (nastawa 28 %, odczyt ~30 %) ladowal w koszu jako
    „spoza zamowienia".

    Gdy odczytow brak, wracamy do porownania po nastawie — jak dawniej.

    Suszenie (patrz okna_suszenia) przegrywa z kazdym innym kandydatem: gdy ten
    sam punkt pasuje i do pierwszego 23 °C / 28 %, i do suszenia 23 °C / 28 % po
    serii 60 / 85 / 60 %, wybieramy pierwszy. Gdy pasuje TYLKO suszenie — bierzemy
    je z ostrzezeniem (punkt jest zamowiony, wiec nie gubimy go po cichu).
    Zwraca liste okien w kolejnosci chronologicznej.
    """
    suszenie = okna_suszenia(data, windows)
    KARA_SUSZENIA = 1000.0
    uzyte = set()
    dopasowane = []
    for t_exp, rh_exp in punkty_pz:
        etykieta = (f"{t_exp:g} st.C / {rh_exp:g} %RH" if rh_exp is not None
                    else f"{t_exp:g} st.C (tylko temperatura)")
        # Wybieramy okno NAJBLIZSZE nastawa (a nie pierwsze pasujace w tolerancji) —
        # przy sasiednich punktach (np. 4 i 5 st.C przy nastawach 4,3 i 5,3) reguła
        # „pierwsze pasujace" krzyzowala przypisania.
        wybrany, najlepszy_dyst = None, None
        for idx, (si, _ei) in enumerate(windows):
            if idx in uzyte:
                continue
            b, c = data[si][1], data[si][2]
            if b is None or abs(b - t_exp) > TOL_PUNKT_T:
                continue
            if rh_exp is not None and (c is None or abs(c - rh_exp) > TOL_PUNKT_RH):
                continue
            # Ranking po ODCZYCIE komory; nastawa tylko jako zapasowe kryterium.
            t_fakt = _mediana_odczytow(data, si, _ei, idx_t_odcz)
            rh_fakt = _mediana_odczytow(data, si, _ei, idx_rh_odcz)
            t_por = t_fakt if t_fakt is not None else b
            rh_por = rh_fakt if rh_fakt is not None else c

            dyst = abs(t_por - t_exp)
            if rh_exp is not None and rh_por is not None:
                dyst += abs(rh_por - rh_exp) / 10.0   # RH wazona slabiej (inna skala)
            if idx in suszenie:
                dyst += KARA_SUSZENIA                 # suszenie przegrywa z punktem
            if najlepszy_dyst is None or dyst < najlepszy_dyst - 1e-9:
                wybrany, najlepszy_dyst = idx, dyst
        if wybrany is None:
            print(f"  [PZ] Punkt {etykieta}: BRAK pasujacego segmentu w obserwacji "
                  f"(sprawdz nastawy komory albo tolerancje TOL_PUNKT_*).")
            continue
        if wybrany in suszenie:
            print(f"  [PZ] UWAGA: punkt {etykieta} pasuje tylko do segmentu, ktory "
                  f"wyglada na suszenie (niska wilgotnosc po serii wyzszych przy tej "
                  f"samej temperaturze) — sprawdz w obserwacji.")
        uzyte.add(wybrany)
        si = windows[wybrany][0]
        print(f"  [PZ] Punkt {etykieta} -> segment {wybrany + 1} "
              f"(nastawa {data[si][1]}/{data[si][2]}, start {data[si][0]})")
        dopasowane.append((wybrany, (t_exp, rh_exp)))

    pominiete = [i for i in range(len(windows)) if i not in uzyte]
    for i in pominiete:
        si = windows[i][0]
        print(f"  [PZ] Segment {i + 1} (nastawa {data[si][1]}/{data[si][2]}, "
              f"start {data[si][0]}) — spoza zamowienia, pomijam.")

    dopasowane.sort(key=lambda x: x[0])
    # (okno, punkt_z_PZ) — punkt jest potrzebny pozniej, by wiedziec, ktore przyrzady
    # faktycznie zamowily ten punkt (reszta odczytow idzie na szaro).
    return [(windows[i], punkt) for i, punkt in dopasowane]


def analyze_and_highlight(ws, rows, file_type='CC', punkty_pz=None):
    """
    Dla każdego segmentu stabilnego B+C (>= STABILIZACJA_MIN):
      - koloruje najlepsze 5-minutowe okno na #E2EFDA
      - oznacza 5 wierszy reprezentacyjnych (#A9D08E + bold)
    """
    data = _prepare_data_cc04(rows) if file_type == 'CC04' else _prepare_data(rows)
    wzorce = _wzorce(rows, file_type)   # do wyboru najrowniejszego okna (ROWNE_OKNO)

    # pozycje odczytow komory w krotce: Todczytana / RHodczytana
    idx_t_odcz  = 8 if file_type == 'CC04' else 5
    idx_rh_odcz = 9 if file_type == 'CC04' else 6
    windows = _find_all_analysis_windows(data, STABILIZACJA_MIN, idx_t_odcz, idx_rh_odcz)
    if not windows:
        print(f"  ANALIZA: brak segmentow stabilnych >= {STABILIZACJA_MIN} — pomijam kolorowanie.")
        return

    # Gdy znamy punkty zamowione w PZ — one decyduja, ktore segmenty ida do protokolu.
    # Regula „suszenie/powtorzenie" jest wtedy zbedna (a wrecz szkodliwa: gubila punkt
    # powtorzony na histereze, ktory PZ jawnie zamawia).
    if WYBIERAJ_PUNKTY_WG_PZ and punkty_pz:
        if WSZYSTKIE_PUNKTY:
            print(f"\n  Wszystkie punkty wsadu ({len(windows)} segmentow w obserwacji, "
                  f"{len(punkty_pz)} punktow w PZ) — pomijane tylko suszenie:")
            filtered = _okna_wszystkie_z_pz(data, windows, punkty_pz, idx_t_odcz, idx_rh_odcz)
        else:
            print(f"\n  Wybor punktow wg PZ ({len(punkty_pz)} zamowionych, "
                  f"{len(windows)} segmentow w obserwacji):")
            filtered = _wybierz_okna_wg_pz(data, windows, punkty_pz,
                                           idx_t_odcz, idx_rh_odcz)
        print(f"  Do protokolu: {len(filtered)} punktow.")
        segments = []
        found = ostrzezenia = 0
        for num, ((start_idx, end_idx), punkt_pz) in enumerate(filtered, 1):
            rep_idx, powod = _process_segment(ws, data, start_idx, end_idx, num, file_type,
                                              punkt_z_pz=True, wzorce=wzorce)
            if rep_idx is not None:
                found += 1
                if powod:
                    ostrzezenia += 1
                segments.append((rep_idx, powod, punkt_pz))
        print(f"  Oznaczono segmentow: {found}/{len(filtered)} "
              f"(zielonych: {found - ostrzezenia}, pomaranczowych: {ostrzezenia})")
        _oznacz_numery_punktow(ws, segments, file_type)
        return segments

    # Suszenie: pierwszy segment po histerezie / po tylko-temperaturze albo powtorzona
    # para (T, RH) w strefie suszenia — patrz _indeksy_suszenia.
    suszenie = _indeksy_suszenia(data, windows)
    filtered = [w for idx, w in enumerate(windows) if idx not in suszenie]

    print(f"  Segmentow lacznie: {len(windows)},  po odfiltrowaniu suszenia: {len(filtered)}")

    segments = []
    found = 0
    ostrzezenia = 0
    for num, (start_idx, end_idx) in enumerate(filtered, 1):
        rep_idx, powod = _process_segment(ws, data, start_idx, end_idx, num, file_type,
                                          wzorce=wzorce)
        if rep_idx is not None:
            found += 1
            if powod:
                ostrzezenia += 1
            segments.append((rep_idx, powod, None))   # bez PZ nie znamy punktu zamowionego
    print(f"  Oznaczono segmentow: {found}/{len(filtered)} "
          f"(zielonych: {found - ostrzezenia}, pomaranczowych: {ostrzezenia})")

    _oznacz_numery_punktow(ws, segments, file_type)
    return segments


# =============================================================================
# DANE ŚRODOWISKOWE Z WYNIKÓW (wyniki/*.xlsx → Strona 3)
# =============================================================================

def _zaladuj_wyniki_xlsx(path):
    """
    Wczytuje zunifikowany plik wynikow. Kolumny wykrywane po NAGLOWKU (wiersz 1):
      - Czas         : kolumna 1,
      - Temperatura  : pierwsza kolumna z 'Temperatura' (dla xTHERM = wewnetrzna),
      - Temperatura2 : druga kolumna z 'Temperatura' (xTHERM = zewnetrzna; inaczej None),
      - Wilgotnosc   : kolumna z 'Wilgotn'/'%rh'.
    Gdy naglowkow brak — fallback pozycyjny (kol. 2 = temp, kol. 3 = RH),
    zgodny ze starym 3-kolumnowym formatem.
    Zwraca liste krotek (dt, temp, rh, row_1based, temp2).
    """
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb.active

        header = [str(c.value).lower() if c.value is not None else '' for c in ws[1]]
        temp_cols = [i for i, h in enumerate(header) if 'temperatura' in h]
        temp_idx  = temp_cols[0] if temp_cols else 1
        temp2_idx = temp_cols[1] if len(temp_cols) > 1 else None
        rh_idx    = next((i for i, h in enumerate(header) if 'wilgot' in h or '%rh' in h), 2)

        result = []
        for r_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if not row or row[0] is None:
                continue
            dt_val   = row[0]
            temp_val = row[temp_idx] if len(row) > temp_idx else None
            rh_val   = row[rh_idx]   if len(row) > rh_idx else None
            temp2_val = row[temp2_idx] if (temp2_idx is not None and len(row) > temp2_idx) else None

            if isinstance(dt_val, datetime.datetime):
                dt = dt_val
            else:
                dt = _s_to_dt(str(dt_val))
            if dt is None:
                continue

            def _to_f(v):
                try:
                    return float(str(v).replace(',', '.')) if v is not None else None
                except (ValueError, TypeError):
                    return None

            result.append((dt, _to_f(temp_val), _to_f(rh_val), r_idx, _to_f(temp2_val)))
        wb.close()
        return result
    except Exception as exc:
        print(f"  [WYNIKI] Blad odczytu '{os.path.basename(path)}': {exc}")
        return []


_CACHE_WYNIKI = {}   # (sciezka, mtime) -> dane; pliki wynikow czytamy raz na uruchomienie

# Zbiorcze zestawienie (z analizuj_excele.py) lezy w tym samym folderze co pliki wynikow,
# ale NIE jest przyrzadem — trzeba je wykluczyc, inaczej zajmuje pare kolumn w protokole.
ZESTAWIENIE_WYNIKI_NAZWA = "zestawienie_pomiarow.xlsx"

# ── Pliki kroku 1 po opracowaniu ────────────────────────────────────────────
# Krok 1 zapisuje '<serial>_wynik.xlsx' — nie zna jeszcze zlecenia. Krok 2 zna je
# z pliku TXT multimetru, wiec po zaznaczeniu punktow nadaje plikom nazwe zlecenia
# i dopisuje podpis 'Opracowal / Data':
#     10705098_wynik.xlsx       ->  221_LA_TH_2026_10705098_opracowanie danych.xlsx
#     zestawienie_pomiarow.xlsx ->  221_LA_TH_2026_zestawienie_pomiarow.xlsx
# Dostaja ja TYLKO pliki dopasowane do punktow tego pomiaru — pliki z innego
# wzorcowania zostaja nietkniete.
PRZYROSTEK_OPRACOWANIA = pz_dane.PRZYROSTEK_OPRACOWANIA
_RE_PLIK_OPRACOWANIA = pz_dane._RE_PLIK_OPRACOWANIA
_RE_PLIK_ZESTAWIENIA = re.compile(r'(?:^|_)zestawienie_pomiarow\.xlsx$', re.I)

# Pliki wynikow zaznaczone w tym przebiegu (nazwy w WYNIKI_FOLDER) — tylko one
# dostaja nazwe zlecenia i podpis.
_PLIKI_ZAZNACZONE = []


def prefiks_zlecenia(nr_zlecenia, obs_type):
    """'221_LA_TH_2026' — dokladnie ten sam przedrostek, co w nazwie protokolu."""
    szablon = PROTOKOL_CC04_TEMPLATE if obs_type == 'CC04' else PROTOKOL_CC_TEMPLATE
    return pz_dane.prefiks_z_szablonu(szablon, nr_zlecenia)


nazwa_pliku_opracowania = pz_dane.nazwa_pliku_opracowania


def _nadpisz_szablonem(szablon, cel):
    """
    Kopia zapasowa celu i nadpisanie go szablonem. Gdy cel (protokol / obserwacja
    z poprzedniego przebiegu) jest otwarty w Excelu uzytkownika, ten skoroszyt jest
    najpierw ZAPISYWANY i zamykany (Excel i inne skoroszyty zostaja) — wczesniej krok
    padal PermissionError dopiero po calej analizie.
    """
    nazwa = os.path.basename(cel)
    if cc_excel.plik_blokady(cel):
        print(f"  [Excel] '{nazwa}' jest otwarty — zapisuje go i zamykam, zeby nadpisac.")
        if not cc_excel.zapisz_i_zamknij_otwarty(cel):
            print(f"  [UWAGA] Nie znalazlem '{nazwa}' w otwartym Excelu (otwarty na innym "
                  f"komputerze albo stara blokada) — probuje nadpisac.")
    cc_kopia.kopia_przed_nadpisaniem(cel)
    try:
        shutil.copy2(szablon, cel)
    except PermissionError:
        print(f"[BŁĄD] Nie moge nadpisac '{nazwa}' — plik jest uzywany przez inny proces. "
              f"Zamknij go i uruchom krok ponownie.")
        raise SystemExit(1)


def nazwa_pliku_zestawienia(prefiks):
    return f"{prefiks}_{ZESTAWIENIE_WYNIKI_NAZWA}"


_ROZSZERZENIA_LOGOW = (".csv", ".xls", ".xlsx", ".txt", ".pdf", ".log")


def logi_bez_wyniku(pz_mapa):
    """
    Logi z folderu kroku 1, ktorych przyrzad jest w PZ, a w 'wyniki' nie ma jego pliku.
    Lista plikow kroku 1 pamieta poprzedni wybor, a nowe pliki sa niezaznaczone —
    przyrzad wypadal z protokolu po cichu (zlecenie 232: 14 logow, 11 w protokole).
    """
    if not pz_mapa or not os.path.isdir(FOLDER_LOGOW):
        return []
    try:
        wyniki = {pz_dane.normalizuj_serial(_serial_z_wyniku(f))
                  for f in os.listdir(WYNIKI_FOLDER) if not f.startswith('~$')}
    except OSError:
        wyniki = set()
    return sorted(
        n for n in os.listdir(FOLDER_LOGOW)
        if n.lower().endswith(_ROZSZERZENIA_LOGOW) and not n.startswith('~$')
        and pz_dane.normalizuj_serial(pz_dane.serial_z_nazwy_pliku(n)) in pz_mapa
        and pz_dane.normalizuj_serial(pz_dane.serial_z_nazwy_pliku(n)) not in wyniki)


def _pliki_wynikow():
    """
    Pliki wynikow POJEDYNCZYCH przyrzadow z WYNIKI_FOLDER (posortowane).
    Pomija zestawienie zbiorcze (takze z przedrostkiem zlecenia) i pliki
    tymczasowe Excela ('~$').

    Gdy dla tego samego przyrzadu leza DWA pliki — '<serial>_wynik.xlsx' i
    '..._<serial>_opracowanie danych.xlsx' — bierzemy NOWSZY. Bywa nim jeden albo
    drugi: ponowny krok 1 bez PZ kladzie swiezy '_wynik' obok opracowanego, a krok 1
    z PZ od razu zapisuje nazwe zlecenia obok starego '_wynik'. Inaczej ten sam
    przyrzad trafilby do protokolu dwa razy.
    """
    if not os.path.isdir(WYNIKI_FOLDER):
        return []
    wszystkie = [
        f for f in os.listdir(WYNIKI_FOLDER)
        if f.lower().endswith('.xlsx')
        and not f.startswith('~$')
        and not _RE_PLIK_ZESTAWIENIA.search(f)
    ]

    def _czas(f):
        try:
            return os.path.getmtime(os.path.join(WYNIKI_FOLDER, f))
        except OSError:
            return 0.0

    najnowszy = {}
    for f in wszystkie:
        klucz = pz_dane.normalizuj_serial(_serial_z_wyniku(f))
        para = [g for g in wszystkie
                if pz_dane.normalizuj_serial(_serial_z_wyniku(g)) == klucz]
        # Dwa ZWYKLE pliki tego samego numeru (np. dwa eksporty) to nie ten przypadek —
        # zostawiamy je jak dotad; rozstrzygamy tylko 'surowy' vs 'opracowany'.
        surowe = [g for g in para if not _RE_PLIK_OPRACOWANIA.match(g)]
        opracowane = [g for g in para if _RE_PLIK_OPRACOWANIA.match(g)]
        if surowe and opracowane:
            najnowszy[klucz] = max(para, key=_czas)
    return sorted(
        f for f in wszystkie
        if pz_dane.normalizuj_serial(_serial_z_wyniku(f)) not in najnowszy
        or najnowszy[pz_dane.normalizuj_serial(_serial_z_wyniku(f))] == f)


def _szerokosc_tabeli_wynikow(ws):
    """
    Liczba kolumn DANYCH (Czas, Temperatura, Wilgotnosc...) — kolejne niepuste
    naglowki od kolumny A. Nie ws.max_column: po pierwszym opracowaniu w arkuszu
    stoja jeszcze 'Nr punktu' i podpis, a przy ponownym przebiegu znacznik
    punktow wedrowalby za kazdym razem o dwie kolumny w prawo.
    """
    n = 0
    for kol in range(1, ws.max_column + 1):
        if ws.cell(row=1, column=kol).value in (None, ''):
            break
        n = kol
    return n or ws.max_column


def podpisz_arkusz_wynikow(ws, kolumna, podpis, data):
    """
    Podpis 'Opracowal / Data' w dwoch wierszach na gorze, z prawej strony tabeli —
    poza kolumnami danych i znacznikiem punktow, wiec niczego nie zaslania:

        Opracowal:          Data:
        Artsiom Azhdzer     05.10.2026
    """
    from openpyxl.styles import Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    krawedz = Side(style='thin', color='000000')
    ramka = Border(left=krawedz, right=krawedz, top=krawedz, bottom=krawedz)
    srodek = Alignment(horizontal='center', vertical='center')
    for i, (naglowek, wartosc) in enumerate((("Opracował:", podpis), ("Data:", data))):
        k = kolumna + i
        g = ws.cell(row=1, column=k)
        g.value = naglowek
        g.font = Font(bold=True)
        g.alignment = srodek
        g.border = ramka
        d = ws.cell(row=2, column=k)
        d.value = wartosc
        d.alignment = srodek
        d.border = ramka
        d.font = Font(bold=False)
        if isinstance(wartosc, (datetime.date, datetime.datetime)):
            d.number_format = 'dd.mm.yyyy'
    ws.column_dimensions[get_column_letter(kolumna)].width = max(
        ws.column_dimensions[get_column_letter(kolumna)].width or 0, len(str(podpis)) + 4)
    ws.column_dimensions[get_column_letter(kolumna + 1)].width = max(
        ws.column_dimensions[get_column_letter(kolumna + 1)].width or 0, 12)


def _zaladuj_wyniki_xlsx_cache(path):
    """_zaladuj_wyniki_xlsx z pamiecia (ten sam plik czytany raz)."""
    try:
        klucz = (path, os.path.getmtime(path))
    except OSError:
        return _zaladuj_wyniki_xlsx(path)
    if klucz not in _CACHE_WYNIKI:
        _CACHE_WYNIKI[klucz] = _zaladuj_wyniki_xlsx(path)
    return _CACHE_WYNIKI[klucz]


def _policz_potrzebne_przyrzady(rep_groups, rows_obs):
    """
    Ile PAR kolumn przyrzadow bedzie potrzebnych w Stronie 3 — liczone tak samo jak
    w _wypelnij_wyniki_srodowiskowe (tylko pliki pasujace czasowo do punktow; plik
    xTHERM z temperatura zewnetrzna liczy sie jako DWA przyrzady).
    Wywolywane PRZED otwarciem protokolu, zeby w razie potrzeby dolozyc kolumny.
    """
    pliki = _pliki_wynikow()
    if not pliki:
        return 0

    punkty = []
    nastawy = []
    for rep_indices, _powod, *_ in rep_groups:
        tts = _minuty_punktu([_s_to_dt(rows_obs[i][0]) for i in rep_indices])
        punkty.append(None if any(t is None for t in tts) else tts)
        r0 = rows_obs[rep_indices[0]]
        nastawy.append(_s_to_float(r0[1]) if len(r0) > 1 else None)
    tol_s = datetime.timedelta(minutes=WYNIKI_TOLERANCJA_MIN).total_seconds()

    ile = 0
    for fname in pliki:
        dane = _zaladuj_wyniki_xlsx_cache(os.path.join(WYNIKI_FOLDER, fname))
        if not dane:
            continue
        # Ta sama logika co przy wypelnianiu (czas + zgodnosc z nastawa + korekta zegara),
        # tylko po cichu — tu liczymy wylacznie ILE par kolumn bedzie potrzebnych.
        dop, _shift = _dopasuj_plik_do_punktow(dane, punkty, nastawy, tol_s,
                                               fname=fname, cicho=True)
        if not dop:
            continue
        ile += 2 if any(row[4] is not None for row in dane) else 1   # xTHERM = 2 przyrzady
    return ile


def _wykryj_przesuniecie_zegara(dane, punkty, nastawy):
    """
    Wykrywa przesuniecie ZEGARA loggera wzgledem multimetru, porownujac jego profil
    temperatury z nastawami komory. Dla kazdego kandydata przesuniecia liczy medianowe
    |odczyt - nastawa| w srodkach punktow.

    Punkty trwaja godzinami, wiec „dobrych" przesuniec jest zwykle caly przedzial.
    Wybieramy jego SRODEK (mediane) — dopasowanie trafia wtedy w srodek plateau punktu,
    a nie na krawedz, gdzie temperatura jeszcze sie zmienia (tam odczyt bywa zanizony).
    Zwraca (timedelta, odchylka) albo (None, None).
    """
    czasy = [d[0] for d in dane]
    temps = [d[1] for d in dane]
    if not czasy:
        return None, None
    cele = [(tts[len(tts) // 2], nastawy[i])
            for i, tts in enumerate(punkty)
            if tts and i < len(nastawy) and nastawy[i] is not None]
    if not cele:
        return None, None

    wyniki = []
    for mins in range(-KOREKTA_ZEGARA_MAX_MIN, KOREKTA_ZEGARA_MAX_MIN + 1,
                      KOREKTA_ZEGARA_KROK_MIN):
        sh = datetime.timedelta(minutes=mins)
        odch = []
        for t_cel, nast in cele:
            cel = t_cel + sh
            poz = bisect.bisect_left(czasy, cel)
            kand = [i for i in (poz - 1, poz) if 0 <= i < len(czasy)]
            if not kand:
                continue
            i_best = min(kand, key=lambda i: abs((czasy[i] - cel).total_seconds()))
            if temps[i_best] is not None:
                odch.append(abs(temps[i_best] - nast))
        if odch:
            wyniki.append((statistics.median(odch), abs(mins), mins))
    if not wyniki:
        return None, None

    min_odch = min(w[0] for w in wyniki)
    prog = min_odch + 0.3          # rownie dobre = w granicach 0,3 st.C od najlepszego
    dobre = sorted(w[2] for w in wyniki if w[0] <= prog)
    if not dobre:
        return None, None
    wybor = int(statistics.median(dobre))
    # zaokraglij mediane do siatki szukania i odczytaj jej faktyczna odchylke
    wybor = min(dobre, key=lambda m: abs(m - wybor))
    odch = next(w[0] for w in wyniki if w[2] == wybor)
    return datetime.timedelta(minutes=wybor), odch


def _czas_txt(sekundy):
    """'12 s' / '3,5 min' — odchylka czasu w czytelnej postaci."""
    if sekundy is None:
        return "?"
    if sekundy < 90:
        return f"{sekundy:.0f} s"
    return f"{sekundy / 60:.1f} min".replace(".", ",")


def _odchylki_dopasowania(dopasowania, punkty, shift=None):
    """
    Zwraca (srednia, maksymalna) odchylke czasu [s] dopasowanych wierszy.

    Sluzy do POKAZANIA, jak blisko naprawde trafilismy. Sam algorytm zawsze
    bierze NAJBLIZSZY rekord loggera, a tolerancja jest tylko progiem odrzucenia
    — bez tej liczby w logu nie widac roznicy miedzy trafieniem co do sekundy
    a wzieciem odczytu sprzed kwadransa.
    """
    przesun = shift or datetime.timedelta(0)
    odchylki = []
    for idx, matched in dopasowania.items():
        cele = punkty[idx] if idx < len(punkty) else None
        if not cele:
            continue
        for i, krotka in enumerate(matched):
            if i < len(cele) and krotka[0] is not None:
                odchylki.append(abs(((cele[i] + przesun) - krotka[0]).total_seconds()))
    if not odchylki:
        return None, None
    return sum(odchylki) / len(odchylki), max(odchylki)


def _ostrzez_o_odchylce(fname, odch_max, tol_s):
    """
    Glosno ostrzega, gdy najgorsze dopasowanie jest daleko od czasu pomiaru.

    Punkt pomiarowy trwa godzinami, wiec odczyt wziety kilkanascie minut obok
    moze pochodzic z zupelnie innej fazy punktu. Zwykle oznacza to rzadkie
    probkowanie loggera albo dziure w jego zapisie.
    """
    if odch_max is None:
        return
    prog = min(120.0, tol_s / 4) if tol_s else 120.0
    if odch_max > prog:
        _u = _czas_txt(odch_max)
        print(f"      [UWAGA] '{fname}': najdalszy dopasowany odczyt jest o {_u} "
              f"od czasu pomiaru. Sprawdz gestosc zapisu loggera albo zmniejsz "
              f"tolerancje dopasowania czasu.")


def _dopasuj_plik_do_punktow(dane, punkty, nastawy, tol_s, fname="", cicho=False):
    """
    Dopasowuje jeden plik wynikow do punktow pomiarowych.

    Dwa warunki: zgodnosc CZASU (5 najblizszych wierszy w tolerancji) oraz zgodnosc
    ODCZYTU z nastawa komory (przyrzad lezacy w komorze musi pokazywac to, co komora).
    Gdy odczyty nie pasuja, a KOREKTA_ZEGARA=True — szuka przesuniecia zegara loggera.

    Zwraca (dopasowania, przesuniecie) albo (None, None) gdy plik jest z innego wzorcowania.
    """
    def _dop(shift):
        dop = {}
        for idx, tts in enumerate(punkty):
            if tts is None:
                continue
            tt = [t + shift for t in tts] if shift else tts
            m = _znajdz_5_wierszy(dane, tt)
            if m is None:
                continue
            avg = sum(abs((tt[i] - m[i][0]).total_seconds()) for i in range(5)) / 5
            if avg <= tol_s:
                dop[idx] = m
        return dop

    def _odch(dop):
        o = []
        for idx, m in dop.items():
            nast = nastawy[idx] if idx < len(nastawy) else None
            vals = [k[1] for k in m if k[1] is not None]
            if nast is not None and vals:
                o.append(abs(statistics.median(vals) - nast))
        return statistics.median(o) if o else None

    zero = datetime.timedelta(0)
    dop0 = _dop(zero)
    od0  = _odch(dop0)
    if dop0 and (od0 is None or od0 <= MAX_ROZNICA_PRZYRZAD_C):
        return dop0, zero      # wszystko gra bez korekty

    if not KOREKTA_ZEGARA:
        if not cicho and dop0:
            print(f"  [WYNIKI] '{fname}' — ODRZUCONY: odczyty odbiegaja od nastaw komory "
                  f"o ~{od0:.1f} st.C (limit {MAX_ROZNICA_PRZYRZAD_C:g}).")
        return None, None

    shift, odch_sh = _wykryj_przesuniecie_zegara(dane, punkty, nastawy)
    if shift is None or odch_sh is None or odch_sh > MAX_ROZNICA_PRZYRZAD_C:
        if not cicho and dop0:
            print(f"  [WYNIKI] '{fname}' — ODRZUCONY: odczyty odbiegaja od nastaw komory "
                  f"o ~{od0:.1f} st.C i nie znaleziono sensownego przesuniecia zegara. "
                  f"To plik z INNEGO wzorcowania — usun go z folderu 'wyniki'.")
        return None, None

    dop = _dop(shift)
    od  = _odch(dop)
    if not dop or od is None or od > MAX_ROZNICA_PRZYRZAD_C:
        if not cicho and dop0:
            print(f"  [WYNIKI] '{fname}' — ODRZUCONY (po probie korekty zegara).")
        return None, None

    if not cicho:
        godz = shift.total_seconds() / 3600.0
        print(f"  [WYNIKI] '{fname}' — WYKRYTO PRZESUNIECIE ZEGARA loggera: "
              f"{godz:+.2f} h. Skorygowano czasy dopasowania "
              f"(odchylka {od0:.1f} -> {od:.1f} st.C). Wartosci pomiarowe bez zmian.")
    return dop, shift


def _miejsca_po_przecinku(res):
    """Ile miejsc po przecinku wynika z rozdzielczosci: 1->0, 0.1->1, 0.01->2, 0.001->3."""
    if not res or res <= 0:
        return None
    for dec, krok in ((0, 1.0), (1, 0.1), (2, 0.01), (3, 0.001)):
        if abs(res - krok) < 1e-9:
            return dec
    return min(4, max(0, int(round(-math.log10(res)))))


def _zaokr_do_rozdz(val, res):
    """
    Zaokragla wartosc do rozdzielczosci przyrzadu (np. 0.1 -> jedno miejsce po przecinku).
    Bez rozdzielczosci — awaryjnie 4 miejsca (jak dotad).
    """
    dec = _miejsca_po_przecinku(res)
    return round(val, 4 if dec is None else dec)


def _format_rozdz(res):
    """Format liczbowy Excela wg rozdzielczosci: 0.1 -> '0.0', 0.01 -> '0.00', 1 -> '0'."""
    dec = _miejsca_po_przecinku(res)
    if dec is None:
        return None
    return '0' if dec == 0 else '0.' + '0' * dec


def _minuty_punktu(czasy):
    """
    Pelne minuty punktu — cele doboru wierszy przyrzadow.

    Obserwacja wybiera 5 kolejnych PELNYCH minut, a kazda reprezentuje wiersz
    multimetru najblizszy :00 (18:19:47 -> 18:20, 18:20:46 -> 18:21, 18:22:14 -> 18:22).
    Szukajac loggera po sekundach tego wiersza, przy zapisie na :25 trafialo sie
    19:25, 20:25, 22:25 — minuta 21 wypadala, a 18:19 nie nalezala do punktu.

    Gdy minuty sie powtarzaja (awaryjny wybor wierszy) albo brak czasu — czasy bez zmian.
    """
    if any(t is None for t in czasy):
        return czasy
    pol_minuty = datetime.timedelta(seconds=30)
    pelne = [(t + pol_minuty).replace(second=0, microsecond=0) for t in czasy]
    return pelne if len(set(pelne)) == len(pelne) else czasy


def _znajdz_5_wierszy(wyniki_rows, target_times):
    """
    Dla listy 5 docelowych dat/czasow zwraca liste 5 najblizszych wpisow
    z wyniki_rows [(dt, temp, rh, row_idx, temp2)].
    Zwraca liste 5 krotek lub None jesli wyniki_rows jest puste.
    """
    if not wyniki_rows:
        return None
    matched = []
    for t_target in target_times:
        best = min(wyniki_rows, key=lambda e: abs((e[0] - t_target).total_seconds()))
        matched.append(best)
    return matched


# Krok 2b (protokol z poprawionej obserwacji) przestawia na True: punkty sa inne niz
# przy pierwszym przebiegu kroku 2, wiec stare oznaczenia (kolor, pogrubienie, numer
# punktu) trzeba zdjac — inaczej zostalyby punkty, ktore operator odrzucil.
CZYSC_STARE_OZNACZENIA = False
_BEZ_WYPELNIENIA = PatternFill(fill_type=None)


def _wyczysc_oznaczenia_punktow(ws, n_cols, marker_col, pogrubienie=True):
    """Zdejmuje oznaczenia punktow z tabeli (wiersze 2+): wypelnienie, pogrubienie, numer."""
    for r in range(2, ws.max_row + 1):
        for col in range(1, n_cols + 1):
            cell = ws.cell(row=r, column=col)
            if cell.fill is not None and cell.fill.fill_type:
                cell.fill = _BEZ_WYPELNIENIA
            if pogrubienie and cell.font is not None and cell.font.b:
                f = cell.font
                cell.font = Font(name=f.name, size=f.size, italic=f.italic,
                                 underline=f.underline, strike=f.strike, color=f.color,
                                 bold=False)
        m = ws.cell(row=r, column=marker_col)
        if m.value is not None or (m.fill is not None and m.fill.fill_type):
            m.value = None
            m.fill = _BEZ_WYPELNIENIA


def _oznacz_wyniki_xlsx(path, wiersze_wg_punktu, powody=None):
    """
    Koloruje w pliku wynikow (krok 1) wiersze wybrane przez obserwacje.

    Zasada jest ta sama, co w arkuszu obserwacji i w zestawieniu zbiorczym:
      • punkt spelniajacy kryteria  -> ZIELONY,
      • punkt z ostrzezeniem        -> POMARANCZOWY (ten sam powod co w obserwacji).
    Wczesniej kazdy punkt byl tu zielony, wiec plik wynikow pokazywal jako dobre
    takze te punkty, ktore w obserwacji byly pomaranczowe.

    Dodatkowo w kolumnie z prawej wpisujemy NUMER punktu (jak w zestawieniu) —
    po nim mozna skakac po pliku w Excelu zamiast szukac wzrokiem.

    `wiersze_wg_punktu`: {indeks_punktu (0-based) -> set(numer wiersza Excela)}
    `powody`:            {indeks_punktu -> powod ostrzezenia albo None}
    """
    if not wiersze_wg_punktu:
        return
    powody = powody or {}
    try:
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        n_cols = _szerokosc_tabeli_wynikow(ws)
        marker_col = n_cols + 2          # jedna kolumna odstepu, jak w zestawieniu
        if CZYSC_STARE_OZNACZENIA:
            _wyczysc_oznaczenia_punktow(ws, n_cols, marker_col, pogrubienie=True)
        ws.cell(row=1, column=marker_col).value = "Nr punktu"

        ile_wierszy = 0
        ostrzezenia = 0
        for punkt_idx in sorted(wiersze_wg_punktu):
            wiersze = sorted(wiersze_wg_punktu[punkt_idx])
            if not wiersze:
                continue
            powod = powody.get(punkt_idx)
            fill = FILL_WARN_DARK if powod else FILL_DARK
            for r_idx in wiersze:
                for col in range(1, n_cols + 1):
                    cell = ws.cell(row=r_idx, column=col)
                    cell.fill = fill
                    f = cell.font
                    cell.font = Font(
                        name=f.name, size=f.size, italic=f.italic,
                        underline=f.underline, strike=f.strike, color=f.color,
                        bold=True,
                    )
            mcell = ws.cell(row=wiersze[0], column=marker_col)
            mcell.value = punkt_idx + 1
            mcell.fill = fill
            fo = mcell.font
            mcell.font = Font(name=fo.name, size=fo.size, bold=True)
            ile_wierszy += len(wiersze)
            if powod:
                ostrzezenia += 1

        wb.save(path)
        _PLIKI_ZAZNACZONE.append(os.path.basename(path))
        ogon = f", w tym {ostrzezenia} pomaranczowych" if ostrzezenia else ""
        print(f"    [WYNIKI] Oznaczono {ile_wierszy} wierszy w {len(wiersze_wg_punktu)} "
              f"punktach{ogon}: {os.path.basename(path)}")
    except PermissionError:
        print(f"    [WYNIKI] '{os.path.basename(path)}' jest OTWARTY w Excelu — "
              f"nie moge nanieść oznaczen punktow. Zamknij plik i uruchom krok 2 ponownie.")
    except Exception as exc:
        print(f"    [WYNIKI] Blad oznaczania '{os.path.basename(path)}': {exc}")


def _wypelnij_wyniki_srodowiskowe(proto_ws, rep_groups, rows_obs, obs_type):
    """
    Wpisuje dane srodowiskowe (Temperatura+Wilgotnosc) z plikow WYNIKI_FOLDER do
    Strona 3.

    UKLAD: kazdy przyrzad (logger) = osobna PARA kolumn idaca w PRAWO —
      CC   : Q/R, S/T, U/V, ...      (start_col = 17)
      CC04 : S/T, U/V, W/X, Y/Z, AA/AB (start_col = 19, max 5 par)
    Wiersze (bloki po 5) = kolejne punkty pomiarowe.

    Pliki przypisywane do przyrzadow po KOLEJNOSCI NAZW; brane sa tylko te, ktore
    pasuja czasowo do punktow (stare/niepasujace pliki pomijamy automatycznie).

    PRZYPADEK SPECJALNY (rzadki) — plik z 4 kolumnami (xTHERM: Czas | Temp wewn |
    Temp zewn | Wilgotnosc) liczy sie jako DWA przyrzady:
      - para N   : temperatura WEWNETRZNA + wilgotnosc,
      - para N+1 : temperatura ZEWNETRZNA, BEZ wilgotnosci (kolumna RH pusta).
    """
    if not os.path.exists(WYNIKI_FOLDER):
        print(f"  [WYNIKI] Brak folderu '{WYNIKI_FOLDER}' — pomijam dane srodowiskowe.")
        return

    pliki = _pliki_wynikow()
    if not pliki:
        print(f"  [WYNIKI] Brak plikow .xlsx w '{WYNIKI_FOLDER}' — pomijam.")
        return

    print(f"  [WYNIKI] Wczytuje {len(pliki)} plik(ow) wynikow...")
    baza = {}
    for fname in pliki:
        dane = _zaladuj_wyniki_xlsx_cache(os.path.join(WYNIKI_FOLDER, fname))
        if dane:
            baza[fname] = dane
    if not baza:
        print(f"  [WYNIKI] Zadne pliki wynikow nie zawieraja danych — pomijam.")
        return

    start_col = WYNIKI_START_COL_CC04 if obs_type == 'CC04' else WYNIKI_START_COL_CC
    BLOCK_START_ROW = 20
    BLOCK_SIZE      = 5
    tol_s = datetime.timedelta(minutes=WYNIKI_TOLERANCJA_MIN).total_seconds()

    # Liczba par kolumn przyrzadow — wykrywana z naglowka szablonu (wiersz 10 ma
    # numery 1,2,3,... co 2 kolumny: S=1, U=2, W=3, ...). Dzieki temu nie zależymy
    # od stalej — szablon CC04 ma ich 10 (S/T..AK/AL), dalej sa kolumny 'rozrzut'.
    MAX_PRZYRZADY = 0
    _c = start_col
    while _c <= proto_ws.max_column:
        _v = proto_ws.cell(row=10, column=_c).value
        if isinstance(_v, (int, float)) and int(_v) == MAX_PRZYRZADY + 1:
            MAX_PRZYRZADY += 1
            _c += 2
        else:
            break
    if MAX_PRZYRZADY == 0:
        MAX_PRZYRZADY = 5   # fallback, gdy nie udalo sie odczytac naglowka
    print(f"  [WYNIKI] Szablon ma {MAX_PRZYRZADY} par kolumn przyrzadow (od "
          f"{get_column_letter(start_col)}).")

    # Docelowe czasy dla kazdego punktu (None gdy brak timestampow) + nastawa temperatury
    # punktu (kolumna B) — sluzy do sprawdzenia, czy plik wynikow pochodzi z NASZEJ komory.
    punkty = []
    nastawy = []
    for rep_indices, _powod, *_ in rep_groups:
        tts = _minuty_punktu([_s_to_dt(rows_obs[i][0]) for i in rep_indices])
        punkty.append(None if any(t is None for t in tts) else tts)
        r0 = rows_obs[rep_indices[0]]
        nastawy.append(_s_to_float(r0[1]) if len(r0) > 1 else None)

    # fname -> {indeks_punktu -> set(numer wiersza Excela)}. Zbierane dla KAZDEGO
    # pliku, ktory pasuje czasowo do punktow — takze wtedy, gdy jego danych nie ma
    # gdzie wpisac w protokole (limit kolumn przyrzadow). Wczesniej oznaczenia
    # powstawaly przy okazji wpisywania do protokolu, wiec nadmiarowe pliki
    # zostawaly bez zielonego zaznaczenia.
    oznaczenia_per_plik = {}
    powody_punktow = {i: powod for i, (_rep, powod, *_) in enumerate(rep_groups)}
    dev = 0                    # numer przyrzadu (0-based) -> para kolumn w prawo
    uzyte = []                 # per przyrzad (w kolejnosci dev): (serial, temps, rhs)

    def _wpisz(col, matched_per_punkt, val_idx, z_wilgotnoscia, res_t=None, res_rh=None):
        """
        Wpisuje jedna kolumne (temp z val_idx) + opc. wilgotnosc do blokow punktow.
        Wartosci sa ZAOKRAGLANE do rozdzielczosci przyrzadu (res_t/res_rh, np. 0.1) i
        dostaja odpowiedni format liczbowy ('0.0'), zeby nie pokazywac zer na setnych.
        """
        for punkt_idx, matched in matched_per_punkt.items():
            r0 = BLOCK_START_ROW + punkt_idx * BLOCK_SIZE
            for off, krotka in enumerate(matched):
                er = r0 + off
                temp_v = krotka[val_idx]
                rh_v   = krotka[2]
                row_idx = krotka[3]
                if temp_v is not None:
                    c = proto_ws.cell(row=er, column=col)
                    c.value = _zaokr_do_rozdz(temp_v, res_t)
                    fmt = _format_rozdz(res_t)
                    if fmt:
                        c.number_format = fmt
                if z_wilgotnoscia and rh_v is not None:
                    c = proto_ws.cell(row=er, column=col + 1)
                    c.value = _zaokr_do_rozdz(rh_v, res_rh)
                    fmt = _format_rozdz(res_rh)
                    if fmt:
                        c.number_format = fmt
                _ = row_idx        # oznaczenia zbieramy wyzej, dla kazdego pliku

    for fname in pliki:
        if fname not in baza:
            continue
        dane = baza[fname]

        # Dopasowanie pliku do punktow: zgodnosc CZASU + zgodnosc odczytow z nastawami
        # komory (chroni przed doklejeniem plikow z innego wzorcowania), a gdy zegar
        # loggera jest rozjechany — automatyczna korekta przesuniecia.
        dopasowania, _shift = _dopasuj_plik_do_punktow(dane, punkty, nastawy, tol_s,
                                                       fname=fname)
        if not dopasowania:
            continue

        # Zielone (albo pomaranczowe) zaznaczenie wybranych okien nalezy sie
        # kazdemu dopasowanemu plikowi wynikow — niezaleznie od tego, czy jego
        # dane zmieszcza sie pozniej w kolumnach przyrzadow protokolu.
        for punkt_idx, matched in dopasowania.items():
            wiersze = {k[3] for k in matched if k[3] is not None}
            if wiersze:
                oznaczenia_per_plik.setdefault(fname, {}).setdefault(
                    punkt_idx, set()).update(wiersze)

        odch_sr, odch_max = _odchylki_dopasowania(dopasowania, punkty, _shift)

        ma_zewn = any(row[4] is not None for row in dane)   # temp2 -> xTHERM = 2 przyrzady

        if dev >= MAX_PRZYRZADY:
            print(f"  [WYNIKI] '{fname}' — brak wolnej kolumny przyrzadu "
                  f"(max {MAX_PRZYRZADY}) — pomijam.")
            continue

        # Rozdzielczosc przyrzadu z JEGO danych (np. 0.1) — do zaokraglenia i formatu
        # komorek. Liczona z calego pliku, wiec odporna na pojedyncze rowne wartosci.
        res_t  = pz_dane.rozdzielczosc_z_kolumny([r[1] for r in dane])
        res_rh = pz_dane.rozdzielczosc_z_kolumny([r[2] for r in dane])
        res_t2 = pz_dane.rozdzielczosc_z_kolumny([r[4] for r in dane]) if ma_zewn else None

        # Przyrzad: temperatura (wewnetrzna) + wilgotnosc
        col = start_col + dev * 2
        punkty_txt = ', '.join(str(p + 1) for p in sorted(dopasowania))
        print(f"  [WYNIKI] Przyrzad {dev+1} ({get_column_letter(col)}/{get_column_letter(col+1)})"
              f" <- '{fname}'  (punkty: {punkty_txt}; rozdz. t={res_t} rh={res_rh};"
              f" odchylka czasu sr. {_czas_txt(odch_sr)}, max {_czas_txt(odch_max)})")
        _ostrzez_o_odchylce(fname, odch_max, tol_s)
        _wpisz(col, dopasowania, val_idx=1, z_wilgotnoscia=True, res_t=res_t, res_rh=res_rh)
        temps = [k[1] for m in dopasowania.values() for k in m if k[1] is not None]
        rhs   = [k[2] for m in dopasowania.values() for k in m if k[2] is not None]
        uzyte.append((_serial_z_wyniku(fname), temps, rhs))
        dev += 1

        # Przyrzad 2 (tylko xTHERM): temperatura zewnetrzna, BEZ wilgotnosci
        if ma_zewn:
            if dev >= MAX_PRZYRZADY:
                print(f"  [WYNIKI] '{fname}' (zewn.) — brak wolnej kolumny — pomijam czesc zewn.")
            else:
                col = start_col + dev * 2
                print(f"  [WYNIKI] Przyrzad {dev+1} ({get_column_letter(col)}, temp zewn., bez RH)"
                      f" <- '{fname}'")
                _wpisz(col, dopasowania, val_idx=4, z_wilgotnoscia=False, res_t=res_t2)
                temps2 = [k[4] for m in dopasowania.values() for k in m if k[4] is not None]
                uzyte.append((_serial_z_wyniku(fname), temps2, []))
                dev += 1

    if dev == 0:
        print(f"  [WYNIKI] Zaden plik nie pasowal czasowo do punktow — brak danych srodowiskowych.")

    # Oznacz wiersze w plikach wynikow
    for fname, wg_punktu in oznaczenia_per_plik.items():
        _oznacz_wyniki_xlsx(os.path.join(WYNIKI_FOLDER, fname), wg_punktu,
                            powody_punktow)

    return uzyte


# Numer fabryczny z nazwy pliku wynikow — wspolny dla kroku 1 i 2, wiec
# siedzi w pz_dane (tam opis wszystkich obslugiwanych nazw).
_RE_TS_W_NAZWIE = pz_dane._RE_TS_W_NAZWIE
_RE_TS_NA_POCZATKU = pz_dane._RE_TS_NA_POCZATKU
_serial_z_wyniku = pz_dane.serial_z_nazwy_pliku


# Kolumny Strony 2 (tabela przyrzadow, od wiersza 11):
#  B=2 wytworca(obiekt) C=3 wytworca(czujnik) D=4 typ E=5 nr fabr F=6 nr ewid
#  G=7 adres H=8 typ(czujnik) I=9 nr fabr(czujnik) J=10 nr ewid(czujnik)
#  K=11 rozdz. t  L=12 rozdz. RH  O=15 nr zlecenia
STRONA2_PIERWSZY_WIERSZ = 11

# Strona 1: przyrzady uzywane tylko przy wilgotnosci — higrometr wzorcowy (D12)
# i rotametr (F64). Przy pomiarze samej temperatury dostaja '-'.
STRONA1_TYLKO_RH = ((12, 4), (64, 6))

# Blok podpisow po PRAWEJ stronie Strony 2 (T = data, V = podpis; komorki scalone):
#   wiersz 4  — '4. Pomiary wykonal(a)'      (wiersze 5-8 to miejsce na kolejne osoby)
#   wiersz 10 — '5. Protokol sprawdzil(a)'
STRONA2_KOL_DATA   = 20   # T
STRONA2_KOL_PODPIS = 22   # V
STRONA2_W_WYKONAL  = 4
STRONA2_W_SPRAWDZIL = 10


def wypelnij_podpisy_strona2(ws2, data_pomiaru=None):
    """
    Wpisuje date i podpis w bloku po prawej stronie Strony 2:
      'Pomiary wykonal(a)'    -> data POMIARU (z ostatniego punktu) + PODPIS,
      'Protokol sprawdzil(a)' -> data dzisiejsza + PODPIS_SPRAWDZIL.
    Szablon ma tam '-' w komorkach; komorki sa scalone, wiec piszemy przez _ustaw_komorke.
    """
    dzis = datetime.date.today().strftime('%d.%m.%Y')
    data_wyk = data_pomiaru.strftime('%d.%m.%Y') if data_pomiaru else dzis

    _ustaw_komorke(ws2, STRONA2_W_WYKONAL,   STRONA2_KOL_DATA,   data_wyk)
    _ustaw_komorke(ws2, STRONA2_W_WYKONAL,   STRONA2_KOL_PODPIS, PODPIS)
    _ustaw_komorke(ws2, STRONA2_W_SPRAWDZIL, STRONA2_KOL_DATA,   dzis)
    _ustaw_komorke(ws2, STRONA2_W_SPRAWDZIL, STRONA2_KOL_PODPIS, PODPIS_SPRAWDZIL)
    print(f"    podpisy: wykonal '{PODPIS}' ({data_wyk}), "
          f"sprawdzil '{PODPIS_SPRAWDZIL}' ({dzis})")


def _ostrzez_o_brakujacych_plikach(pz_lista, uzyte):
    """
    Przyrzad z PZ wzorcowany w komorze, dla ktorego nie ma pliku wynikow, nie
    trafia ani na Strone 2, ani na Strone 3 — mowimy o tym wprost, bo w protokole
    po prostu brakuje wiersza (zlecenie 229: 12 przyrzadow w PZ, 11 plikow).
    """
    # Plik bywa nazwany nr fabrycznym albo ewidencyjnym, a ukosnika w nazwie pliku nie ma
    # ('DNWPP007WS' dla 'DNW/PP/007/WS') — porownujemy numery bez znakow.
    mamy = set()
    for wpis in uzyte:
        serial = str(wpis[0] or "")
        mamy.add(pz_dane.klucz_bez_znakow(serial))
        if serial.split():
            mamy.add(pz_dane.klucz_bez_znakow(serial.split()[0]))
    mamy.discard("")
    brak, widziane = [], set()
    for p in pz_lista:
        if not getattr(p, 'komora', False) or not p.nr_fabr:
            continue
        klucz = pz_dane.normalizuj_serial(p.nr_fabr)
        if (klucz in widziane or pz_dane.klucz_bez_znakow(p.nr_fabr) in mamy
                or pz_dane.klucz_bez_znakow(p.nr_ewid) in mamy):
            continue
        widziane.add(klucz)
        brak.append(p)
    for p in brak:
        print(f"  [UWAGA] Przyrzad z PZ (komora) bez pliku pomiarowego: nr fabr. {p.nr_fabr}"
              f"{', nr ewid. ' + p.nr_ewid if p.nr_ewid else ''} — nie ma go w protokole. "
              f"Dodaj jego plik do analizy i uruchom kroki 1-2 ponownie.")
    return brak


def _rozdz_rh(z_zestawienia, rhs):
    """
    Rozdzielczosc RH do kolumny L: z Zestawienia, potem z odczytow wilgotnosci.
    Przyrzad bez jednego i drugiego (termometr, np. testo 175T2) dostaje '-'.
    Wczesniej wpisywana byla tu rozdzielczosc TEMPERATURY, co w protokole
    wygladalo jak prawdziwa rozdzielczosc RH.
    """
    if z_zestawienia is not None:
        return z_zestawienia
    rh = pz_dane.rozdzielczosc_z_kolumny(rhs) if rhs else None
    return rh if rh is not None else '-'


def _skalowanie_nie_dotyczy(ws2, w):
    """M, N 'Skalowanie przetwornika (jesli dotyczy)': pusta komorka -> '-'."""
    for kol in (13, 14):
        c = ws2.cell(row=w, column=kol)
        if c.value in (None, ""):
            c.value = '-'


def wypelnij_strone2_z_pz(ws2, uzyte, pz_mapa, zest, nr_zlecenia=""):
    """
    Wypelnia tabele przyrzadow na Stronie 2 protokolu na podstawie PZ.

    `uzyte` = lista (serial, temps, rhs) w kolejnosci kolumn pomiarowych Strony 3
    (i-ty przyrzad -> wiersz 11+i). Dopasowanie przyrzadu z PZ po nr fabrycznym
    (serial z nazwy pliku wyniku). Rozdzielczosc: z Zestawienia (po producencie+typie),
    a gdy brak — z wahania cyfr po przecinku w danych pomiarowych.
    Przyrzad BEZ dopasowania w PZ — np. zlecenie wewnetrzne, do ktorego PZ w ogole
    nie powstaje — dostaje to, co da sie ustalic z samych danych: numer fabryczny
    (z nazwy pliku wyniku), rozdzielczosc odczytu (z wahania cyfr po przecinku)
    oraz numer zlecenia. Wczesniej taki wiersz zostawal calkiem pusty, mimo ze
    kolumny pomiarowe Strony 3 byly juz jego danymi wypelnione. Producent i typ
    zostaja puste — tych z pomiaru wyczytac sie nie da.
    """
    if not uzyte:
        return
    print("\n  Wypelnianie tabeli przyrzadow (Strona 2) z PZ...")
    for i, wpis in enumerate(uzyte):
        serial, temps, rhs = wpis[:3]
        w = STRONA2_PIERWSZY_WIERSZ + i
        dev = None
        if pz_mapa:
            # Dopasowanie po pelnym kluczu, a gdy brak — po pierwszym czlonie nazwy
            # (pliki z niektorych programow maja w nazwie dodatki po nr seryjnym).
            for kandydat in (serial, serial.split()[0] if serial.split() else ""):
                if not kandydat:
                    continue
                dev = pz_mapa.get(pz_dane.normalizuj_serial(kandydat))
                if dev is not None:
                    break
        if dev is None:
            # Brak PZ (zlecenie wewnetrzne) albo przyrzad spoza zamowienia —
            # wpisujemy to, co wiadomo z pomiaru, reszte zostawiamy pusta.
            t_res = pz_dane.rozdzielczosc_z_kolumny(temps)
            rh_res = _rozdz_rh(None, rhs)
            if serial:
                ws2.cell(row=w, column=5).value = serial          # E — nr fabryczny
            if t_res is not None:
                ws2.cell(row=w, column=11).value = t_res          # K
            ws2.cell(row=w, column=12).value = rh_res             # L
            _skalowanie_nie_dotyczy(ws2, w)
            if nr_zlecenia:
                ws2.cell(row=w, column=15).value = nr_zlecenia    # O
            print(f"    wiersz {w}: brak dopasowania w PZ (serial '{serial}') — "
                  f"wpisano nr fabryczny i rozdzielczosc z danych "
                  f"(K={t_res} L={rh_res}); producenta i typ uzupelnij recznie.")
            for p in pz_dane.podobne_przyrzady(pz_mapa, serial):
                print(f"    [UWAGA] W PZ jest podobny numer: nr fabr. {p.nr_fabr}"
                      f"{', nr ewid. ' + p.nr_ewid if p.nr_ewid else ''} (zlecenie "
                      f"{p.nr_zlecenia}) — rozni sie od pliku '{serial}' jednym znakiem. "
                      f"Jesli to ten przyrzad, popraw nazwe pliku (albo PZ) i uruchom "
                      f"kroki 1-2 ponownie.")
            continue

        # Rozdzielczosc: Zestawienie -> fallback z danych
        t_res, rh_res = pz_dane.rozdzielczosc_zestawienie(zest, dev.wytworca, dev.typ)
        zrodlo = "Zestawienie"
        if t_res is None:
            t_res = pz_dane.rozdzielczosc_z_kolumny(temps); zrodlo = "dane"
        rh_res = _rozdz_rh(rh_res, rhs)

        def _set(col, val):
            ws2.cell(row=w, column=col).value = val if (val not in (None, "")) else "-"

        # Ten protokol dotyczy wzorcowania w KOMORZE KLIMATYCZNEJ — czujnik wewnetrzny
        # (kanal 1), wiec kolumny 'Czujnik pomiarowy' zostaja puste ('-'). Gdy przyrzad
        # trafil z pozycji PZ wzorcowanej w termostacie (czujnik zewnetrzny 0572 1001),
        # tych danych NIE przepisujemy — naleza do innego protokolu.
        w_komorze = getattr(dev, 'komora', True)
        czuj_w  = dev.czuj_wytworca if w_komorze else ""
        czuj_t  = dev.czuj_typ      if w_komorze else ""
        czuj_nf = dev.czuj_nr_fabr  if w_komorze else ""

        _set(2, dev.wytworca)            # B
        _set(3, czuj_w)                  # C
        _set(4, pz_dane.typ_bez_producenta(dev.typ, dev.wytworca))   # D
        _set(5, dev.nr_fabr)             # E
        _set(6, dev.nr_ewid)             # F
        _set(7, "")                      # G (adres) — brak w PZ
        _set(8, czuj_t)                  # H
        _set(9, czuj_nf)                 # I
        _set(10, "")                     # J (nr ewid czujnika) — brak w PZ
        ws2.cell(row=w, column=11).value = t_res    # K
        ws2.cell(row=w, column=12).value = rh_res   # L
        _skalowanie_nie_dotyczy(ws2, w)             # M, N
        ws2.cell(row=w, column=15).value = dev.nr_zlecenia   # O
        if getattr(dev, 'uwagi', ""):
            ws2.cell(row=w, column=16).value = dev.uwagi     # P — '– wzorcowanie czujnika ...'
        print(f"    wiersz {w}: {dev.wytworca} / {dev.typ} / {dev.nr_fabr} "
              f"(zlec {dev.nr_zlecenia}, K={t_res} L={rh_res} [{zrodlo}])")


# =============================================================================
# GENEROWANIE PROTOKOŁU
# =============================================================================

def _wyszarz_punkty_spoza_zamowienia(ws3, rep_groups, uzyte, obs_type,
                                     block_start_row, block_size, fill_grey, zlecenia=None):
    """
    Wyszarza odczyty przyrzadu w punktach, ktorych NIE zamowiono wlasnie dla niego.

    Jeden wsad komory obsluguje kilka zlecen, a w PZ kazda pozycja (przyrzad) ma wlasny
    zakres, np.:
        3) (2; 8) °C     -> 37025101, 37025108
        6) (24; 25; 26) °C -> 37025105
    Protokol zawiera SUME punktow, wiec kazdy przyrzad ma w nim rowniez punkty, na ktore
    nie byl zamowiony. Takie komorki dostaja SZARE tlo, ale ODCZYTY W NICH ZOSTAJA:
    przyrzad lezal w komorze przez caly wsad, wiec dane sa prawdziwe i przydatne
    informacyjnie — szare tlo mowi jedynie, ze punkt nie wchodzi do jego swiadectwa.

    Wymaga: punktu z PZ przypisanego do bloku (3. element rep_groups) oraz mapy
    przyrzad -> punkty. Gdy ktoregos brak, nic nie zmieniamy. `zlecenia` — numery
    zlecen pomiaru: przy tym samym przyrzadzie w kilku PZ wygrywaja punkty biezacego.
    """
    if not uzyte or not rep_groups:
        return
    mapa_punktow = pz_dane.wczytaj_punkty_przyrzadow(PZ_FOLDER, zlecenia)
    if not mapa_punktow:
        return

    start_col = WYNIKI_START_COL_CC04 if obs_type == 'CC04' else WYNIKI_START_COL_CC
    razem = 0
    for dev_idx, wpis in enumerate(uzyte):
        serial = wpis[0] if wpis else None
        if not serial:
            continue
        punkty_dev = (mapa_punktow.get(pz_dane.normalizuj_serial(serial))
                      or mapa_punktow.get(pz_dane.normalizuj_serial(str(serial).split()[0])))
        if not punkty_dev:
            continue                       # nie wiemy, co zamowiono — nie ruszamy
        zbedne = []
        col = start_col + dev_idx * 2
        for punkt_idx, wiersz in enumerate(rep_groups):
            punkt_pz = wiersz[2] if len(wiersz) > 2 else None
            if punkt_pz is None:
                continue                   # brak przypisania punktu z PZ — zostawiamy
            if punkt_pz in punkty_dev:
                continue                   # ten punkt byl zamowiony dla tego przyrzadu
            r0 = block_start_row + punkt_idx * block_size
            for row_off in range(block_size):
                for c in (col, col + 1):
                    # Odczyty ZOSTAJA — przyrzad byl w komorze, wiec dane istnieja i sa
                    # informacja pomocnicza. Szare tlo oznacza tylko, ze punkt nie byl
                    # zamowiony dla tego przyrzadu i nie wchodzi do jego swiadectwa.
                    ws3.cell(row=r0 + row_off, column=c).fill = fill_grey
            zbedne.append(punkt_idx + 1)
            razem += 1
        if zbedne:
            print(f"    [PZ] '{serial}' ({get_column_letter(col)}/{get_column_letter(col+1)}): "
                  f"punkty spoza zamowienia -> szare: {zbedne} "
                  f"(zamowiono {pz_dane._opis_punktow(punkty_dev)})")
    if razem:
        print(f"    [PZ] Wyszarzono {razem} blokow odczytow spoza zamowienia.")


def _delete_rows_via_excel(filepath, sheet_name, row_from, row_count):
    """
    Usuwa row_count wierszy od row_from przez Excel COM (przesuwa reszte w gore —
    odpowiednik zaznaczenia wierszy + Delete / Przesuniecie w gore).
    Zwraca True przy sukcesie, False jesli COM niedostepny.
    """
    try:
        import win32com.client
    except ImportError:
        return False

    xl = wb = None
    try:
        # WLASNY Excel. Dispatch podpinal sie pod Excela uzytkownika i na koniec
        # zamykal jego okna (bez pytania o niezapisane zmiany).
        xl = cc_excel.nowy_excel_com()
        xl.Visible        = False
        xl.DisplayAlerts  = False
        xl.ScreenUpdating = False

        wb = xl.Workbooks.Open(os.path.abspath(filepath))
        ws = None
        for idx in range(1, wb.Sheets.Count + 1):
            if wb.Sheets(idx).Name == sheet_name:
                ws = wb.Sheets(idx)
                break
        if ws is None:
            return False

        addr = f'{row_from}:{row_from + row_count - 1}'
        ws.Rows(addr).Delete(Shift=-4162)   # xlShiftUp

        wb.Save()
        return True

    except Exception as exc:
        print(f'  [Excel COM] Blad usuwania wierszy: {exc}')
        return False
    finally:
        cc_excel.zamknij_excel_com(xl, wb)


def _insert_blocks_via_excel(filepath, sheet_name, block_start, block_size, n_extra):
    """
    Otwiera plik w Excelu przez COM i wykonuje n_extra razy operacje
    'Kopiuj wiersze block_start..block_start+block_size-1 → Wstaw skopiowane komorki'
    (odpowiednik Ctrl+C / Wstaw z przesuniciem w dol).
    Zapisuje i zamyka plik.  Zwraca True przy sukcesie, False jesli COM niedostepny.
    """
    try:
        import win32com.client
    except ImportError:
        print('  [Excel COM] Brak pywin32 (win32com) — nie moge wstawic blokow.')
        return False

    xl = wb = None
    try:
        # DEDYKOWANA, nowa instancja Excela — NIE doczepiamy sie do otwartego Excela
        # uzytkownika (zajety/modalny -> wyjatek i tylko 6 punktow w protokole,
        # a na koncu Quit() zamykalby jego okna). Bez zapasowego Dispatch.
        xl = cc_excel.nowy_excel_com()
        xl.Visible         = False
        xl.DisplayAlerts   = False
        xl.ScreenUpdating  = False
        try:
            xl.AskToUpdateLinks = False
            xl.EnableEvents     = False
        except Exception:
            pass

        # UpdateLinks=0: nie aktualizuj linkow zewn. przy otwarciu (unika siegania do sieci).
        wb  = xl.Workbooks.Open(os.path.abspath(filepath), UpdateLinks=0, ReadOnly=False)
        ws  = None
        for idx in range(1, wb.Sheets.Count + 1):
            if wb.Sheets(idx).Name == sheet_name:
                ws = wb.Sheets(idx)
                break
        if ws is None:
            print(f'  [Excel COM] Brak arkusza "{sheet_name}" — nie wstawiam blokow.')
            return False

        addr = f'{block_start}:{block_start + block_size - 1}'
        for _ in range(n_extra):
            ws.Rows(addr).Copy()
            ws.Rows(addr).Insert(Shift=-4121)   # xlShiftDown
            xl.CutCopyMode = False

        wb.Save()
        return True

    except Exception as exc:
        print(f'  [Excel COM] Blad wstawiania blokow: {type(exc).__name__}: {exc}')
        return False
    finally:
        cc_excel.zamknij_excel_com(xl, wb)


def _rozszerz_kolumny_przyrzadow(filepath, sheet_name, start_col, potrzebne):
    """
    Dokłada PARY kolumn przyrzadow w Stronie 3, gdy przyrzadow jest wiecej niz w szablonie
    (szablon CC ma 10 par: Q/R … AI/AJ). Kopiuje PRZEDOSTATNIA pare i wstawia ja PRZED
    ostatnia — tak jak operator recznie. Wstawka lezy wewnatrz tabeli, wiec Excel sam
    rozciaga scalone naglowki 'Wskazania' / 'Przyrzady wzorcowane' (wiersze 8-9), obszar
    wydruku i podzial strony (niebieska linia), a ostatnia para z gruba ramka zostaje na
    koncu. Wstawianie ZA ostatnia para zostawialo naglowki i obszar wydruku na 10. parze.

    Po wstawieniu ustawia:
      - wiersz 10: numery przyrzadow 1..N (kopie maja numer wzoru),
      - wiersz 12: formule ='Strona 2'!$E$<kolejny wiersz przyrzadu> (wzor z ostatniej pary).
    Formuly w wierszu 18 (=CONCATENATE("t",AI10)) sa relatywne — przeliczaja sie same.

    Zwraca liczbe dodanych par (0 gdy nie bylo potrzeby lub COM niedostepny).
    """
    if potrzebne <= 0:
        return 0
    try:
        import win32com.client
    except ImportError:
        print('  [Excel COM] Brak pywin32 — nie moge dolozyc kolumn przyrzadow.')
        return 0

    xl = wb = None
    try:
        # Tylko WLASNY Excel — bez zapasowego Dispatch, ktory podpinalby sie pod
        # Excela uzytkownika (i zamykal go na koncu).
        xl = cc_excel.nowy_excel_com()
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.ScreenUpdating = False
        try:
            xl.AskToUpdateLinks = False
            xl.EnableEvents = False
        except Exception:
            pass

        wb = xl.Workbooks.Open(os.path.abspath(filepath), UpdateLinks=0, ReadOnly=False)
        ws = None
        for idx in range(1, wb.Sheets.Count + 1):
            if wb.Sheets(idx).Name == sheet_name:
                ws = wb.Sheets(idx)
                break
        if ws is None:
            print(f'  [Excel COM] Brak arkusza "{sheet_name}" — nie dokladam kolumn.')
            return 0

        # Ile par jest teraz? (wiersz 10: numery 1,2,3... co 2 kolumny od start_col)
        obecne = 0
        c = start_col
        while True:
            v = ws.Cells(10, c).Value
            if isinstance(v, (int, float)) and int(v) == obecne + 1:
                obecne += 1
                c += 2
            else:
                break
        if obecne == 0:
            print('  [Excel COM] Nie rozpoznano par kolumn przyrzadow — nie dokladam.')
            return 0

        # 1) Dokladanie brakujacych par: kopia PRZEDOSTATNIEJ pary wstawiana przed ostatnia.
        dodane = 0
        c_last = start_col + (obecne - 1) * 2
        for nr in range(obecne + 1, potrzebne + 1):
            c_wzor = c_last - 2 if obecne > 1 else c_last
            src = f"{get_column_letter(c_wzor)}:{get_column_letter(c_wzor + 1)}"
            dst = f"{get_column_letter(c_last)}:{get_column_letter(c_last + 1)}"
            ws.Columns(src).Copy()
            ws.Columns(dst).Insert(Shift=-4161)      # xlShiftToRight
            xl.CutCopyMode = False
            c_last += 2                              # ostatnia para przesunela sie w prawo
            dodane += 1
        if dodane:
            for nr in range(1, potrzebne + 1):       # numery przyrzadow w naglowku
                ws.Cells(10, start_col + (nr - 1) * 2).Value = nr

        # 2) Naglowek pary (wiersz 12) = nr fabryczny przyrzadu z tabeli na Stronie 2.
        #    Szablon ma te komorki puste, wiec wpisujemy je dla WSZYSTKICH uzywanych par
        #    (par nadmiarowych nie ruszamy, zeby nie pokazywac zer przy pustych przyrzadach).
        for nr in range(1, potrzebne + 1):
            cc = start_col + (nr - 1) * 2
            ws.Cells(12, cc).Formula = f"='Strona 2'!$E${WIERSZ_1_PRZYRZADU_S2 + nr - 1}"

        wb.Save()
        if dodane:
            print(f"  Dolozono {dodane} par kolumn przyrzadow ({obecne} -> {potrzebne}); "
                  f"ostatnia para: {get_column_letter(c_last)}/{get_column_letter(c_last + 1)}.")
        print(f"  Naglowki przyrzadow (wiersz 12) ustawione dla {potrzebne} par "
              f"(= nr fabryczne ze Strony 2).")
        return dodane

    except Exception as exc:
        print(f'  [Excel COM] Blad dokladania kolumn przyrzadow: {type(exc).__name__}: {exc}')
        return 0
    finally:
        cc_excel.zamknij_excel_com(xl, wb)


def _ustaw_komorke(ws, row, col, value):
    """
    Wpisuje wartosc, uwzgledniajac SCALENIA: gdy (row,col) lezy w scalonym zakresie,
    zapis idzie do jego lewego-gornego rogu (openpyxl nie pozwala pisac do MergedCell).
    """
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            row, col = rng.min_row, rng.min_col
            break
    ws.cell(row=row, column=col).value = value
    return row, col


def _kolumna_roku_s3(ws3, wiersz=5):
    """
    Kolumna na ROK w naglowku Strony 3 = pierwsza kolumna ZA etykieta '/LA/TH/'.
    Szablony maja rozny uklad (CC: O5 -> rok w P5; CC-04: Q5 -> rok w R5), wiec
    szukamy po etykiecie zamiast wpisywac stala kolumne.
    """
    for c in range(1, (ws3.max_column or 40) + 1):
        v = ws3.cell(row=wiersz, column=c).value
        if isinstance(v, str) and 'LA/TH' in v.replace(' ', '').upper():
            koniec = c
            for rng in ws3.merged_cells.ranges:
                if rng.min_row <= wiersz <= rng.max_row and rng.min_col <= c <= rng.max_col:
                    koniec = rng.max_col
                    break
            return koniec + 1
    return None


def _zapisz_bezpiecznie(wb, path, opis="plik", widok=True):
    """
    Zapisuje skoroszyt; gdy plik jest OTWARTY w Excelu (zablokowany) — daje czytelny
    komunikat zamiast surowego PermissionError. To najczestsza przyczyna „braku danych":
    plik otwarty w Excelu w trakcie pracy skryptu przerywa zapis.

    `widok=True` (domyslnie) porzadkuje po zapisie pasek zakladek — patrz
    cc_widok.py. To jedyne miejsce, w ktorym krok 2 zapisuje pliki, wiec zasada
    obowiazuje wszystkie nasze wyniki bez wyjatku. `widok=False` jest na wypadek
    zapisu pliku, ktory NALEZY DO UZYTKOWNIKA — tam widoku nie zmieniamy.
    """
    try:
        wb.save(path)
        if widok:
            cc_widok.wymus_widok(path, TAB_RATIO_ZAKLADEK, pierwszy=0)
    except PermissionError:
        raise PermissionError(
            f"\n  Nie moge zapisac ({opis}):\n    {path}\n"
            f"  >>> Plik jest OTWARTY w Excelu. ZAMKNIJ go i uruchom skrypt ponownie. <<<\n"
            f"  (Otwarcie pliku w trakcie pracy skryptu przerywa zapis danych — stad „pusty\" protokol.)"
        )


def _round_hm(dt):
    """Zaokrągla datetime do pelnej minuty i zwraca string HH:MM."""
    if dt is None:
        return None
    if dt.second >= 30:
        dt = dt + datetime.timedelta(minutes=1)
    return dt.strftime('%H:%M')


def _wsp_korelacji(xs, ys):
    """Wspolczynnik korelacji Pearsona (None, gdy za malo danych lub brak zmiennosci)."""
    if len(xs) < 3:
        return None
    mx, my = sum(xs) / len(xs), sum(ys) / len(ys)
    sxy = sum((x - mx) * (y - my) for x, y in zip(xs, ys))
    sxx = sum((x - mx) ** 2 for x in xs)
    syy = sum((y - my) ** 2 for y in ys)
    if sxx <= 0 or syy <= 0:
        return None
    return sxy / (sxx * syy) ** 0.5


def rola_przetwornika(rows, idx):
    """
    't' albo 'rh' — co mierzy wyjscie przetwornika w kolumnie `idx`. Naglowek pliku
    mowi tylko 'Przetwornik U', wiec rozstrzyga przebieg: napiecie idzie za
    temperatura komory (Todczytana) albo za jej wilgotnoscia (RHodczytana).
    Zlecenie 219: Ch105 (0-5 V = -40..60 °C) -> 't', Ch115 (0-5 V = 0..100 %) -> 'rh'.
    """
    xs_t, xs_rh, ys_t, ys_rh = [], [], [], []
    for r in rows:
        v = _s_to_float(r[idx]) if idx < len(r) else None
        if v is None:
            continue
        t = _s_to_float(r[3]) if len(r) > 3 else None
        rh = _s_to_float(r[4]) if len(r) > 4 else None
        if t is not None:
            xs_t.append(t)
            ys_t.append(v)
        if rh is not None:
            xs_rh.append(rh)
            ys_rh.append(v)
    k_t = _wsp_korelacji(xs_t, ys_t)
    k_rh = _wsp_korelacji(xs_rh, ys_rh)
    if k_rh is not None and (k_t is None or abs(k_rh) > abs(k_t)):
        return 'rh'
    return 't'


def urzadzenia_przetwornikow(przetworniki, rows, tabela=None):
    """
    Przyrzady wzorcowane przez wyjscia analogowe. Kanaly dzielimy na temperature
    i wilgotnosc (rola_przetwornika) i laczymy w pary w kolejnosci z naglowka:
    pierwszy kanal t + pierwszy kanal RH = jeden przyrzad (jedna para kolumn
    w protokole), itd. Zwraca liste {'t': (kanal, idx) | None, 'rh': (...) | None}.
    Indeks w `rows` — za ukladem CC04_KOLUMNY, w kolejnosci przetwornikow.
    Krotka kanalu: (oznaczenie, indeks w rows, 'U' | 'I').
    """
    n = len(CC04_KOLUMNY)
    kanaly = []
    for j, p in enumerate(przetworniki or []):
        idx = p[2] if len(p) > 2 else n + j
        kanaly.append((p[0], idx, p[1]))

    def nr(k):
        try:
            return int(str(k).strip())
        except ValueError:
            return None

    # 1) Tabela 'Przetworniki' z panelu: operator mowi, ktory kanal to t, a ktory RH,
    #    i do jakiego przyrzadu naleza.
    wynik, uzyte = [], set()
    for p in (tabela or {}).values():
        dev = {'serial': p.serial}
        for rola, kanal in (('t', p.kanal_t), ('rh', p.kanal_rh)):
            trafiony = next((k for k in kanaly
                             if kanal and nr(k[0]) == nr(kanal) and k[1] not in uzyte), None)
            dev[rola] = trafiony
            if trafiony:
                uzyte.add(trafiony[1])
        if dev['t'] or dev['rh']:
            wynik.append(dev)

    # 2) Reszta — rola z przebiegu (napiecie idzie za T albo za RH komory).
    t_k, rh_k = [], []
    for k in kanaly:
        if k[1] in uzyte:
            continue
        (rh_k if rola_przetwornika(rows, k[1]) == 'rh' else t_k).append(k)
    wynik += [{'t': t_k[i] if i < len(t_k) else None,
               'rh': rh_k[i] if i < len(rh_k) else None}
              for i in range(max(len(t_k), len(rh_k)))]
    return wynik


def opis_kanalow_przetwornika(urz):
    """
    Tekst do 'Uwag' na Stronie 2 — jak wpisywany recznie:
      dwa wyjscia: 'ch temp 105\nch humid 115';  jedno: 'CH 001'.
    """
    if bool(urz.get('t')) != bool(urz.get('rh')):
        return f"CH {(urz.get('t') or urz.get('rh'))[0]}"
    czesci = []
    if urz.get('t'):
        czesci.append(f"ch temp {urz['t'][0]}")
    if urz.get('rh'):
        czesci.append(f"ch humid {urz['rh'][0]}")
    return "\n".join(czesci)


WIERSZ_JEDNOSTEK_S3 = 19


def jednostka_przetwornika(urz, rola):
    """'V' / 'mA' dla wyjscia przetwornika, '-' gdy tego wyjscia nie ma."""
    k = urz.get(rola)
    if not k:
        return '-'
    return 'mA' if (k[2] if len(k) > 2 else 'U') == 'I' else 'V'


def _wpisz_przetwornik(ws3, rep_groups, rows, urz, col, block_start, block_size):
    """
    Wskazania multimetru z wyjsc przetwornika -> para kolumn przyrzadu (t, RH).
    Wiersz 19 (jednostki) dostaje 'V' / 'mA' — po nim krok 3 rozpoznaje
    przetwornik i ustawia rodzaj odczytu (L10 kopii).
    """
    ws3.cell(row=WIERSZ_JEDNOSTEK_S3, column=col).value = jednostka_przetwornika(urz, 't')
    ws3.cell(row=WIERSZ_JEDNOSTEK_S3, column=col + 1).value = jednostka_przetwornika(urz, 'rh')
    for punkt_idx, (rep_indices, _powod, *_r) in enumerate(rep_groups):
        r0 = block_start + punkt_idx * block_size
        for off, data_i in enumerate(rep_indices[:block_size]):
            r = rows[data_i]
            for rola, kol in (('t', col), ('rh', col + 1)):
                if not urz.get(rola):
                    continue
                idx = urz[rola][1]
                raw = r[idx] if idx < len(r) else ''
                c = ws3.cell(row=r0 + off, column=kol)
                c.value = (to_value(raw)
                           if raw and str(raw).strip().lower() != 'brak' else None)
                c.number_format = '0.0000'


def _serial_przetwornika(pz_lista):
    """Nr fabryczny przetwornika: jedyny przyrzad z PZ wzorcowany w komorze, inaczej ''."""
    seriale = {p.nr_fabr for p in (pz_lista or [])
               if getattr(p, 'komora', False) and p.nr_fabr}
    return seriale.pop() if len(seriale) == 1 else ''


def _uwagi_bez_tresci(ws2, n_przyrzadow, fill_grey):
    """Puste 'Uwagi' (kol. P) przyrzadu -> '-' na szarym tle, jak inne pola bez danych."""
    for w in range(WIERSZ_1_PRZYRZADU_S2, WIERSZ_1_PRZYRZADU_S2 + n_przyrzadow):
        kom = ws2.cell(row=w, column=16)
        if kom.value is None or not str(kom.value).strip():
            kom.value = '-'
            kom.fill = fill_grey


def _wypelnij_przetworniki_strona2(ws2, uzyte, tabela=None):
    """
    Wiersz przetwornika na Stronie 2: dane przyrzadu jak zwykle (z PZ), ale
    rozdzielczosc odczytu nie dotyczy ('-'), a skalowanie przetwornika zostaje
    PUSTE do uzupelnienia — zakresu wyjscia (np. 0-5 V = -40..60 °C) w PZ nie ma.
    W 'Uwagach' kanaly multimetru: 'ch temp 105' / 'ch humid 115'.
    """
    tabela = tabela or {}
    for i, wpis in enumerate(uzyte or []):
        urz = wpis[3].get('przetwornik') if len(wpis) > 3 and wpis[3] else None
        if not urz:
            continue
        w = STRONA2_PIERWSZY_WIERSZ + i
        ws2.cell(row=w, column=11).value = '-'                    # K
        ws2.cell(row=w, column=12).value = '-'                    # L
        tab = tabela.get(pz_dane.normalizuj_serial(str(wpis[0] or "")))
        brak = []
        for kol, wielkosc in ((13, 't'), (14, 'rh')):              # M, N
            opis_sk = pz_dane.opis_skalowania(tab, wielkosc) if tab else None
            if opis_sk:
                ws2.cell(row=w, column=kol).value = opis_sk
            elif urz.get(wielkosc):
                ws2.cell(row=w, column=kol).value = None
                brak.append("M" if kol == 13 else "N")
            else:
                ws2.cell(row=w, column=kol).value = '-'
        opis = opis_kanalow_przetwornika(urz)
        z_pz = ws2.cell(row=w, column=16).value                   # np. 'Uz = (24,0 ± 0,1) V DC.'
        ws2.cell(row=w, column=16).value = "\n".join(
            x for x in (opis, str(z_pz).strip() if z_pz else "") if x)   # P
        print(f"    wiersz {w}: przetwornik ({opis.replace(chr(10), ', ')})"
              + (f" — UZUPELNIJ skalowanie w {'/'.join(brak)} "
                 f"(albo wpisz przetwornik w tabeli 'Przetworniki' w panelu)." if brak
                 else " — skalowanie z tabeli 'Przetworniki'."))


# Strona 1, p. 1.5 'Multimetr mierzacy (sygnal analogowy)': D53 rodzaj sygnalu,
# I53 symbol multimetru, I58 kanal (kolejne kanaly — w Uwagach Strony 2).
STRONA1_SYGNAL, STRONA1_MULTIMETR, STRONA1_KANAL = (53, 4), (53, 9), (58, 9)


def multimetr_z_naglowka(lines):
    """'Multimetr wzorcowy Pt100: 1586A-02' -> '1586A-02' (None, gdy brak)."""
    for line in lines or []:
        if line.strip().lower().startswith('data czas'):
            break
        m = re.search(r'Multimetr\b[^:]*:\s*(\S+)', line, re.I)
        if m:
            return m.group(1).strip()
    return None


def _wypelnij_strone1_przetworniki(ws1, urz_przetw, multimetr, tabela, serial):
    """Przetworniki mierzone multimetrem -> Strona 1, p. 1.5 (D53, I53, I58)."""
    urz = urz_przetw[0]
    pierwszy = urz.get('t') or urz.get('rh')
    prad = pierwszy and len(pierwszy) > 2 and pierwszy[2] == 'I'
    tab = (tabela or {}).get(pz_dane.normalizuj_serial(serial or ""))
    symbol = (tab.multimetr if tab and tab.multimetr else None) or multimetr
    _ustaw_komorke(ws1, *STRONA1_SYGNAL,
                   'prąd wyjściowy przetwornika' if prad else 'napięcie wyjściowe przetwornika')
    if symbol:
        _ustaw_komorke(ws1, *STRONA1_MULTIMETR, symbol)
    if pierwszy:
        _ustaw_komorke(ws1, *STRONA1_KANAL, kanal_do_komorki(pierwszy[0]))
    print(f"  [Strona 1] Multimetr mierzacy sygnal analogowy: {symbol or '?'}, "
          f"{'prad' if prad else 'napiecie'}, kanal {pierwszy[0] if pierwszy else '-'}")


def generuj_protokol(rep_groups, rows, measurement_id, obs_type, sensor_names=None,
                     pz_mapa=None, zest=None, pz_lista=None, kanaly_slotow=None,
                     przetworniki=None, multimetr=None):
    """
    Tworzy plik protokolu na podstawie reprezentacyjnych wierszy z obserwacji.

    rep_groups : lista krotek (list[5 int], powod) – indeksy reprezentantow (0-based
                 do `rows`) dla kazdego punktu; powod=None => zielony (OK),
                 powod=tekst => pomaranczowy (kryterium niespelnione, wpisany mimo to)
    rows       : surowe wiersze danych z pliku TXT (list of list[str])
    obs_type   : 'CC' lub 'CC04'
    """
    TEMPLATE_BLOCKS = 6     # liczba blokow (punktow) w szablonie
    BLOCK_START_ROW = 20    # pierwszy wiersz Excel pierwszego bloku
    BLOCK_SIZE      = 5     # wierszy na jeden punkt

    if obs_type == 'CC04':
        tmpl_name   = PROTOKOL_CC04_TEMPLATE
        # Do protokolu ida TYLKO kanaly GLOWNE — indeksy odczytow ChNNN + tdp w rows[]
        # (dobierane po nazwie z pelnego ukladu CC04_KOLUMNY). K,L,M,N,O = 4 kanaly + tdp.
        _idx        = {name: i for i, name in enumerate(CC04_KOLUMNY)}
        src_indices = [_idx[f'Ch{ch}'] for ch in CC04_KANALY_GLOWNE] + [_idx['tdp']]
        dst_cols    = [11, 12, 13, 14, 15]  # K,L,M,N,O (1-based w Excel)
    else:
        tmpl_name   = PROTOKOL_CC_TEMPLATE
        src_indices = [5, 6]                # F,G
        dst_cols    = [12, 13]              # L,M

    tmpl_path = os.path.join(FOLDER, tmpl_name)
    out_name  = tmpl_name.replace('xxx', measurement_id, 1)
    out_path  = os.path.join(FOLDER, out_name)

    if not os.path.exists(tmpl_path):
        print(f"\n  PROTOKOL: Brak szablonu '{tmpl_name}' — pomijam generowanie protokolu.")
        return

    N = len(rep_groups)
    if N == 0:
        print("  PROTOKOL: Brak punktow pomiarowych — pomijam.")
        return

    _nadpisz_szablonem(tmpl_path, out_path)   # kopia zapasowa: reczne poprawki nie moga przepasc
    print(f"\nSkopiowano szablon protokolu: {tmpl_name}")

    # ── Dopasowanie liczby bloków przez Excel COM (przed zaladowaniem openpyxl) ─
    if N > TEMPLATE_BLOCKS:
        extra = N - TEMPLATE_BLOCKS
        print(f"  Wstawiam {extra} dodatkowych blokow przez Excel COM...")
        ok = _insert_blocks_via_excel(out_path, 'Strona 3', BLOCK_START_ROW, BLOCK_SIZE, extra)
        if ok:
            print(f"  Wstawiono {extra} blokow.")
        else:
            print(f"  UWAGA: Excel COM niedostepny (pip install pywin32). "
                  f"Ograniezam do {TEMPLATE_BLOCKS} punktow.")
            N          = TEMPLATE_BLOCKS
            rep_groups = rep_groups[:N]

    elif N < TEMPLATE_BLOCKS:
        extra     = TEMPLATE_BLOCKS - N
        del_from  = BLOCK_START_ROW + N * BLOCK_SIZE
        del_count = extra * BLOCK_SIZE
        print(f"  Usuwam {extra} nadmiarowych blokow przez Excel COM...")
        ok = _delete_rows_via_excel(out_path, 'Strona 3', del_from, del_count)
        if ok:
            print(f"  Usunieto {extra} blokow.")
        else:
            print(f"  UWAGA: Excel COM niedostepny — nadmiarowe bloki pozostana w pliku.")

    # ── Dolozenie PAR KOLUMN przyrzadow, gdy przyrzadow jest wiecej niz w szablonie ──
    # (szablon ma 10 par Q/R…AI/AJ; przy 12 przyrzadach dokladamy AK/AL i AM/AN)
    _start_col = WYNIKI_START_COL_CC04 if obs_type == 'CC04' else WYNIKI_START_COL_CC
    # Przetworniki mierzone multimetrem — kazdy przyrzad dostaje wlasna pare kolumn
    # ZA przyrzadami z plikow wynikow.
    urz_przetw = urzadzenia_przetwornikow(
        przetworniki, rows, pz_dane.przetworniki_z_tabeli(TABELA_PRZETWORNIKOW))
    _potrzebne = _policz_potrzebne_przyrzady(rep_groups, rows)
    if urz_przetw:
        _potrzebne = (_potrzebne or 0) + len(urz_przetw)
    if _potrzebne:
        _rozszerz_kolumny_przyrzadow(out_path, 'Strona 3', _start_col, _potrzebne)

    # ── Ładujemy plik (już z prawidłową liczbą bloków) z openpyxl ────────────
    proto_wb = openpyxl.load_workbook(out_path)

    if 'Strona 3' not in proto_wb.sheetnames:
        print(f"  PROTOKOL: Brak arkusza 'Strona 3' w '{tmpl_name}' — pomijam.")
        proto_wb.close()
        return
    ws3 = proto_wb['Strona 3']

    # ── Naglowek: P5 = rok wzorcowania, J6 = numer protokolu ─────────────────
    # Rok bierzemy z daty pomiaru (a nie z zegara systemowego) — protokol dotyczy
    # konkretnego wzorcowania; gdy brak daty, awaryjnie rok biezacy.
    _rok = None
    _dt_pierwszy = _s_to_dt(rows[rep_groups[0][0][0]][0]) if rep_groups else None
    if _dt_pierwszy is not None:
        _rok = _dt_pierwszy.year
    _rok = _rok or datetime.date.today().year
    _kol_rok = _kolumna_roku_s3(ws3)          # CC -> P5, CC-04 -> R5
    if _kol_rok:
        _w, _k = _ustaw_komorke(ws3, 5, _kol_rok, _rok)
        print(f"  Naglowek: rok = {_rok} ({get_column_letter(_k)}{_w}), nr protokolu = 1 (J6)")
    else:
        print(f"  [UWAGA] Nie znalazlem etykiety '/LA/TH/' w wierszu 5 — rok niewpisany.")
    _ustaw_komorke(ws3, 6, 10, 1)             # J6 (nr protokolu)

    # ── Zapis danych dla każdego punktu ───────────────────────────────────────
    FILL_GREY = PatternFill(fill_type='solid', fgColor='BFBFBF')
    punkty_z_rh = 0          # bloki z wilgotnoscia — gdy 0, higrometr i rotametr nieuzyte

    for punkt_idx, (rep_indices, powod, *_reszta) in enumerate(rep_groups):
        r0 = BLOCK_START_ROW + punkt_idx * BLOCK_SIZE

        # Numer punktu w kolumnie A (A20=1, A25=2, ...). Wstawianie blokow kopiuje
        # szablonowy „1" do kazdego bloku — nadpisujemy poprawnym numerem kolejnym.
        ws3.cell(row=r0, column=1).value = punkt_idx + 1

        first_i   = rep_indices[0]
        last_i    = rep_indices[-1]
        row_first = rows[first_i]

        # Dane pomiarowe (F,G[,H,I,J] z obserwacji) → kolumny docelowe protokolu
        # Jesli wartosc to "brak" — komorke zostawiamy pusta i zaznaczamy szarym
        for row_off, data_i in enumerate(rep_indices):
            r = rows[data_i]
            for src_ci, dst_col in zip(src_indices, dst_cols):
                raw  = r[src_ci] if src_ci < len(r) else ''
                cell = ws3.cell(row=r0 + row_off, column=dst_col)
                if str(raw).strip().lower() in ('brak', ''):
                    # Czujnik bez danych (np. multimetr bez podlaczonego czujnika,
                    # higrometr bez t) — szare jak w recznie robionych protokolach.
                    cell.value = None
                    cell.fill  = FILL_GREY
                else:
                    cell.value = to_value(raw)
        # Cala strefa czujnikow wzorcowych (multimetry + higrometr: K:P w CC-04, K:N w CC) —
        # takze kolumny, do ktorych nic nie piszemy (np. t higrometru): puste -> szare.
        for kol in range(11, 17 if obs_type == 'CC04' else 15):
            for row_off in range(BLOCK_SIZE):
                cell = ws3.cell(row=r0 + row_off, column=kol)
                if cell.value is None:
                    cell.fill = FILL_GREY

        # D i E z pierwszego wiersza punktu → I(r0) i J(r0)
        ws3.cell(row=r0, column=9).value  = (to_value(row_first[3])
                                              if len(row_first) > 3 else None)
        ws3.cell(row=r0, column=10).value = (to_value(row_first[4])
                                              if len(row_first) > 4 else None)

        # B (Tzadana) i C (RHzadana) z pierwszego wiersza → B(r0) i C(r0)
        rh_val  = _s_to_float(row_first[2]) if len(row_first) > 2 else None
        rh_zero = (rh_val is not None and rh_val == 0.0)

        ws3.cell(row=r0, column=2).value = (to_value(row_first[1])
                                             if len(row_first) > 1 else None)
        c_cell = ws3.cell(row=r0, column=3)
        if rh_zero:
            c_cell.value = '-'
            c_cell.fill  = FILL_GREY
        else:
            c_cell.value = rh_val
            punkty_z_rh += 1

        # Jesli RH=0 (tryb tylko temperatura): kolumna O na szaro + "-" w kolumnach bocznych
        if rh_zero:
            for row_off in range(BLOCK_SIZE):
                ws3.cell(row=r0 + row_off, column=15).fill = FILL_GREY  # O

            # Kolumny WILGOTNOSCI przyrzadow (druga kolumna kazdej pary: R, T, V, ...) —
            # w punkcie tylko-temperaturowym nie ma odczytu RH, wiec zaznaczamy je na szaro
            # (nie zostawiamy pustych bialych komorek).
            _par = _potrzebne or 0
            for _k in range(_par):
                _col_rh = _start_col + _k * 2 + 1
                for row_off in range(BLOCK_SIZE):
                    ws3.cell(row=r0 + row_off, column=_col_rh).fill = FILL_GREY

        # Dl. rurki i forma kondensacji (Q/R w CC-04, O/P w CC) dotycza higrometru S8000:
        # punkt tylko-temperatura albo higrometr bez odczytow tdp -> '-' na szarym tle.
        kol_rurka, kol_tdp = (17, 15) if obs_type == 'CC04' else (15, 13)
        if rh_zero or all(ws3.cell(row=r0 + k, column=kol_tdp).value is None
                          for k in range(BLOCK_SIZE)):
            for kol in (kol_rurka, kol_rurka + 1):
                ws3.cell(row=r0, column=kol).value = '-'
                for row_off in range(BLOCK_SIZE):
                    ws3.cell(row=r0 + row_off, column=kol).fill = FILL_GREY

        # Data i czasy z kolumny A obserwacji
        start_dt = _s_to_dt(row_first[0])
        end_dt   = _s_to_dt(rows[last_i][0])

        if start_dt:
            ws3.cell(row=r0 + 1, column=5).value = start_dt.strftime('%d.%m.%Y')
            ws3.cell(row=r0 + 2, column=5).value = _round_hm(start_dt)
        if end_dt:
            ws3.cell(row=r0 + 3, column=5).value = _round_hm(end_dt)

        # Punkt NIE przeszedl kryterium (w obserwacji pomaranczowy) — oznacz TAK SAMO
        # w protokole: kolumna B (nastawa T) calego bloku na pomaranczowo + nota z powodem
        # w kolumnie poza obszarem druku (widoczna operatorowi w Excelu).
        if powod:
            for row_off in range(BLOCK_SIZE):
                ws3.cell(row=r0 + row_off, column=2).fill = FILL_WARN_DARK
            nota = ws3.cell(row=r0, column=20)
            nota.value = f"UWAGA (nie na zielono): {powod}"
            fo = nota.font
            nota.font = Font(name=fo.name, size=fo.size, bold=True, italic=True, color='9C5700')
            print(f"    [PROTOKOL] Punkt {punkt_idx+1} oznaczony na pomaranczowo: {powod}")

    # ── Podmiana Pt100-XX w naglowkach na Stronie 3 ──────────────────────────
    def _subst(cell, sname):
        """Podmienia Pt100-XX w wartosci komorki lub wpisuje nazwe jesli brak wzorca."""
        if not sname:
            return
        if cell.value and re.search(r'Pt100-\d+', str(cell.value)):
            cell.value = re.sub(r'Pt100-\d+', sname, str(cell.value))
        else:
            cell.value = sname

    # Sloty z odczytami w tym pomiarze (CC-04) — tylko one dostaja czujnik
    # w naglowkach i w tabeli kanalow; pozostale — kreske zamiast czujnika z szablonu.
    sloty_uzyte = sloty_z_danymi(rows) if obs_type == 'CC04' else set()

    if sensor_names:
        if obs_type == 'CC04':
            # K9, L9, M9, N9 → czujniki 1-4. Tekst 'Multimetr wzorcowy (z czujnikiem
            # Pt100-XX)' MUSI zaczynac sie od 'Mult' — od tego zalezy formula w K18:N19
            # (Rs / Ω). Dla nieuzytego slotu podmieniamy wiec tylko sam numer czujnika.
            for col_off, slot in enumerate(CC04_KANALY_GLOWNE):
                cell = ws3.cell(row=9, column=11 + col_off)
                sname = sensor_names[col_off] if col_off < len(sensor_names) else ''
                if slot in sloty_uzyte and sname:
                    _subst(cell, sname)
                elif slot not in sloty_uzyte and cell.value and \
                        re.search(r'Pt100-\d+', str(cell.value)):
                    cell.value = re.sub(r'Pt100-\d+', '-', str(cell.value))
        else:
            # CC: L9 → jeden czujnik
            _subst(ws3.cell(row=9, column=12), sensor_names[0])

    # ── Strona 1: F10 = "1-N" oraz czujniki wzorcowe ─────────────────────────
    if 'Strona 1' in proto_wb.sheetnames:
        ws1 = proto_wb['Strona 1']
        ws1.cell(row=10, column=6).value = f"1-{N}"
        # Pomiar wylacznie temperatury: higrometr wzorcowy (D12) i rotametr (F64)
        # nie braly udzialu — w szablonie stoja tam symbole, ktore trzeba skreslic.
        if N and not punkty_z_rh:
            for wiersz, kol in STRONA1_TYLKO_RH:
                _ustaw_komorke(ws1, wiersz, kol, '-')
            print("  [Strona 1] Pomiar tylko temperatury — higrometr wzorcowy (D12) "
                  "i rotametr (F64): '-'")

        if obs_type == 'CC04':
            # Tabela kanalow skanera, wiersze 36-39 = sloty 101/103/105/107:
            #   C — kanal (jak w pliku: 101 albo '001'), G:H — czujnik, I:J — miejsce.
            # Szablon ma tu na sztywno cztery czujniki. Wiersze slotow BEZ odczytow
            # zostawaly z nimi, wiec protokol wymienial czujniki, ktorych w pomiarze
            # nie bylo. Teraz zostaja tylko uzyte, reszta dostaje kreski.
            for row_off, slot in enumerate(CC04_KANALY_GLOWNE):
                r = 36 + row_off
                if slot in sloty_uzyte:
                    surowy = (kanaly_slotow or {}).get(slot, str(slot))
                    ws1.cell(row=r, column=3).value = kanal_do_komorki(surowy)
                    sname = sensor_names[row_off] if (sensor_names and
                                                     row_off < len(sensor_names)) else ''
                    if sname:
                        _subst(ws1.cell(row=r, column=7), sname)
                    else:
                        ws1.cell(row=r, column=7).value = '-'
                    # I — miejsce w komorze zostaje z szablonu: to miejsce tego slotu.
                else:
                    for kol in (3, 7, 9):
                        ws1.cell(row=r, column=kol).value = '-'
            print(f"  [Strona 1] Czujniki wzorcowe: "
                  + ", ".join(f"{kanal_do_komorki((kanaly_slotow or {}).get(s, str(s)))}"
                              f"={sensor_names[CC04_KANALY_GLOWNE.index(s)] or '?'}"
                              for s in CC04_KANALY_GLOWNE if s in sloty_uzyte)
                  + f"  (nieuzyte wiersze: {4 - len(sloty_uzyte)} -> '-')")
        elif sensor_names:
            # CC: H:I43 → jeden czujnik  (piszemy do H=8)
            _subst(ws1.cell(row=43, column=8), sensor_names[0])

    # ── Dane srodowiskowe z wynikow (wyniki/*.xlsx → Q/S kolumny Strona 3) ──────
    print("\n  Szukam danych srodowiskowych w wynikach...")
    uzyte = _wypelnij_wyniki_srodowiskowe(ws3, rep_groups, rows, obs_type)
    uzyte_z_plikow = bool(uzyte)

    # Przyrzady BEZ pliku logera (np. reczny termohigrometr odczytywany multimetrem)
    # nie maja jak trafic do 'uzyte' — wtedy tabele przyrzadow budujemy WPROST z PZ:
    # bierzemy pozycje wzorcowane w komorze klimatycznej, w kolejnosci z PZ.
    # Przy przetwornikach przyrzad ma juz dane (wyjscia analogowe) — patrz nizej.
    if not uzyte and pz_lista and not urz_przetw:
        widziane, z_pz = set(), []
        for p in pz_lista:
            if not getattr(p, 'komora', False) or not p.nr_fabr:
                continue
            klucz = pz_dane.normalizuj_serial(p.nr_fabr)
            if klucz in widziane:
                continue          # ten sam przyrzad na kilku pozycjach — raz wystarczy
            widziane.add(klucz)
            z_pz.append((p.nr_fabr, [], []))
        if z_pz:
            uzyte = z_pz
            print(f"  [PZ] Brak plikow wynikow — tabele przyrzadow buduje z PZ "
                  f"({len(uzyte)} przyrzad(ow) z komory klimatycznej).")
    if urz_przetw and 'Strona 1' in proto_wb.sheetnames:
        _wypelnij_strone1_przetworniki(proto_wb['Strona 1'], urz_przetw, multimetr,
                                       pz_dane.przetworniki_z_tabeli(TABELA_PRZETWORNIKOW),
                                       urz_przetw[0].get('serial') or _serial_przetwornika(pz_lista))
    if urz_przetw:
        uzyte = list(uzyte or [])
        serial_dom = _serial_przetwornika(pz_lista)
        bez_numeru = False
        for urz in urz_przetw:
            serial_pr = urz.get('serial') or serial_dom
            bez_numeru = bez_numeru or not serial_pr
            col = _start_col + len(uzyte) * 2
            _wpisz_przetwornik(ws3, rep_groups, rows, urz, col, BLOCK_START_ROW, BLOCK_SIZE)
            uzyte.append((serial_pr, [], [], {'przetwornik': urz}))
            print(f"  [Przetwornik] {opis_kanalow_przetwornika(urz).replace(chr(10), ', ')}"
                  f" -> kolumny {get_column_letter(col)}/{get_column_letter(col + 1)}"
                  f" (przyrzad {len(uzyte)}, nr fabr. {serial_pr or '?'})")
        if bez_numeru:
            print("  [UWAGA] Nie wiem, do ktorego przyrzadu naleza przetworniki — wpisz "
                  "je w tabeli 'Przetworniki' (krok 2) albo uzupelnij Strone 2 recznie.")
    if pz_lista and (uzyte_z_plikow or urz_przetw):
        _ostrzez_o_brakujacych_plikach(pz_lista, uzyte)

    # Odczyty przyrzadu w punktach, ktorych NIE zamowiono wlasnie dla niego, sa zbedne —
    # protokol zawiera SUME punktow wszystkich zlecen, a kazdy przyrzad ma swoj zakres
    # (PZ: pozycja przyrzadu -> jego punkty). Takie komorki wyszarzamy.
    _wyszarz_punkty_spoza_zamowienia(ws3, rep_groups, uzyte, obs_type,
                                     BLOCK_START_ROW, BLOCK_SIZE, FILL_GREY,
                                     zlecenia=pz_dane.numery_zlecen(measurement_id))

    # Tabela przyrzadow (Strona 2) z PZ — dopasowanie po nr fabrycznym do kolumn Strony 3.
    if 'Strona 2' in proto_wb.sheetnames:
        wypelnij_strone2_z_pz(proto_wb['Strona 2'], uzyte, pz_mapa, zest,
                              nr_zlecenia=measurement_id)
        _wypelnij_przetworniki_strona2(
            proto_wb['Strona 2'], uzyte, pz_dane.przetworniki_z_tabeli(TABELA_PRZETWORNIKOW))
        _uwagi_bez_tresci(proto_wb['Strona 2'], len(uzyte or ()), FILL_GREY)
        # Data pomiaru = dzien OSTATNIEGO punktu (wtedy pomiary zostaly zakonczone).
        _dt_ost = _s_to_dt(rows[rep_groups[-1][0][-1]][0]) if rep_groups else None
        wypelnij_podpisy_strona2(proto_wb['Strona 2'],
                                 _dt_ost.date() if _dt_ost else None)
    else:
        print("  [PZ] Brak arkusza 'Strona 2' — pomijam tabele przyrzadow.")

    _zapisz_bezpiecznie(proto_wb, out_path, "protokol")
    print(f"Zapisano protokol: {out_name}")


def _podpisz_i_nazwij(sciezka, nowa_nazwa, podpis, data):
    """
    Dopisuje podpis do pliku i nadaje mu nazwe zlecenia. Zwraca nowa nazwe albo None.
    Plik o docelowej nazwie z poprzedniego przebiegu jest ZASTEPOWANY — to te same
    dane, tylko swiezo przeliczone.
    """
    try:
        wb = openpyxl.load_workbook(sciezka)
        ws = wb.active
        kolumna_znacznika = _szerokosc_tabeli_wynikow(ws) + 2
        podpisz_arkusz_wynikow(ws, kolumna_znacznika + 2, podpis, data)
        wb.save(sciezka)
        wb.close()
        cel = os.path.join(os.path.dirname(sciezka), nowa_nazwa)
        if os.path.abspath(cel) != os.path.abspath(sciezka):
            os.replace(sciezka, cel)
        return nowa_nazwa
    except PermissionError:
        print(f"    [WYNIKI] '{os.path.basename(sciezka)}' jest OTWARTY w Excelu — "
              f"nie moge go podpisac ani przemianowac. Zamknij plik i uruchom krok 2 ponownie.")
    except Exception as exc:
        print(f"    [WYNIKI] Nie udalo sie opracowac '{os.path.basename(sciezka)}': "
              f"{type(exc).__name__}: {exc}")
    return None


def opracuj_pliki_wynikow(prefiks, podpis=None, data=None, pz_mapa=None, obs_type='CC'):
    """
    Ostatni krok obrobki plikow z kroku 1: podpis 'Opracowal / Data' i nazwa zlecenia.

    Tylko pliki dopasowane do punktow TEGO pomiaru (zaznaczone w tym przebiegu) oraz
    zestawienie zbiorcze. Pozostale pliki w 'wyniki' zostaja tak, jak byly.

    Numer zlecenia przyrzadu bierzemy z PZ (po nr fabrycznym albo ewidencyjnym),
    a gdy go tam nie ma — numer pomiaru. Jeden wsad komory obejmuje czasem kilka
    zlecen; krok 3 nazywa kopie i swiadectwa wg zlecenia PRZYRZADU, wiec plik
    opracowania musi nosic ten sam numer. Zestawienie dotyczy calego wsadu —
    dostaje numer pomiaru.
    """
    podpis = podpis or PODPIS
    data = data or datetime.date.today()
    nowe = []
    for fname in sorted(set(_PLIKI_ZAZNACZONE)):
        sciezka = os.path.join(WYNIKI_FOLDER, fname)
        if not os.path.exists(sciezka):
            continue
        serial = _serial_z_wyniku(fname)
        zlecenie = pz_dane.zlecenie_przyrzadu(pz_mapa, serial)
        prefiks_pliku = prefiks_zlecenia(zlecenie, obs_type) if zlecenie else prefiks
        nazwa = _podpisz_i_nazwij(sciezka, nazwa_pliku_opracowania(prefiks_pliku, serial),
                                  podpis, data)
        if nazwa:
            nowe.append(nazwa)

    zest = sciezka_zestawienia(prefiks)
    if os.path.exists(zest):
        nazwa = _podpisz_i_nazwij(zest, nazwa_pliku_zestawienia(prefiks), podpis, data)
        if nazwa:
            nowe.append(nazwa)

    for n in nowe:
        print(f"    [WYNIKI] Opracowano: {n}")
    return nowe


def sciezka_zestawienia(prefiks=None):
    """
    Zestawienie zbiorcze do zaznaczania: swieze z kroku 1 ('zestawienie_pomiarow.xlsx'),
    a gdy go nie ma — juz opracowane dla tego zlecenia (ponowny przebieg kroku 2).
    """
    swieze = os.path.join(WYNIKI_FOLDER, ZESTAWIENIE_WYNIKI_NAZWA)
    if os.path.exists(swieze) or not prefiks:
        return swieze
    return os.path.join(WYNIKI_FOLDER, nazwa_pliku_zestawienia(prefiks))


def oznacz_zestawienie_punkty(rep_groups, rows, prefiks=None):
    """
    W pliku wyniki/zestawienie_pomiarow.xlsx (wszystkie przyrzady na wspolnej osi czasu)
    zaznacza okna WYBRANYCH punktow: koloruje wiersze mieszczace sie w oknie punktu i
    wpisuje NUMER punktu (ten sam co w protokole) w kolumnie z prawej — do szybkiej
    nawigacji w Excelu (Ctrl+strzalka w dol / wyszukanie numeru).
    Dopasowanie po kolumnie 'Czas' do okna [pierwszy..ostatni reprezentant] punktu.
    """
    zest_path = sciezka_zestawienia(prefiks)
    if not os.path.exists(zest_path):
        print(f"  [Zestawienie] Brak {os.path.basename(zest_path)} — pomijam znaczniki punktow.")
        return
    try:
        wb = openpyxl.load_workbook(zest_path)
    except Exception as e:
        print(f"  [Zestawienie] Nie moge otworzyc pliku: {type(e).__name__}: {e}")
        return
    ws = wb.active
    n_col = _szerokosc_tabeli_wynikow(ws)

    # (czas, wiersz) z kolumny 1 ('Czas')
    czas_rows = []
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        dt = v if isinstance(v, datetime.datetime) else (_s_to_dt(str(v)) if v else None)
        if dt is not None:
            czas_rows.append((dt, r))
    if not czas_rows:
        print("  [Zestawienie] Nie znaleziono kolumny czasu — pomijam.")
        return

    marker_col = n_col + 2            # kolumna na numer punktu (1 kolumna odstepu)
    if CZYSC_STARE_OZNACZENIA:
        _wyczysc_oznaczenia_punktow(ws, n_col, marker_col, pogrubienie=False)
    ws.cell(row=1, column=marker_col).value = "Nr punktu"
    czasy_zest = [dt for dt, _ in czas_rows]
    oznaczone = 0
    for i, (rep_idx, powod, *_) in enumerate(rep_groups, 1):
        # Dla KAZDEGO z 5 wierszy punktu bierzemy NAJBLIZSZY czasowo wiersz zestawienia.
        # (Dopasowanie „po zakresie czasu" dawalo mniej wierszy niz 5, bo siatka czasu
        # zestawienia jest przesunieta wzgledem probek multimetru.)
        matched = []
        for cel in _minuty_punktu([_s_to_dt(rows[idx_r][0]) for idx_r in rep_idx]):
            if cel is None:
                continue
            poz = bisect.bisect_left(czasy_zest, cel)
            kand = []
            if poz > 0:
                kand.append(czas_rows[poz - 1])
            if poz < len(czas_rows):
                kand.append(czas_rows[poz])
            if not kand:
                continue
            _dt, r = min(kand, key=lambda x: abs(x[0] - cel))
            if r not in matched:
                matched.append(r)
        if not matched:
            continue
        matched.sort()
        fill_l = FILL_WARN_LIGHT if powod else FILL_LIGHT
        fill_d = FILL_WARN_DARK  if powod else FILL_DARK
        for r in matched:
            for c in range(1, n_col + 1):
                ws.cell(row=r, column=c).fill = fill_l
        mcell = ws.cell(row=matched[0], column=marker_col)
        mcell.value = i
        mcell.fill  = fill_d
        fo = mcell.font
        mcell.font = Font(name=fo.name, size=fo.size, bold=True)
        oznaczone += 1

    _zapisz_bezpiecznie(wb, zest_path, "zestawienie")
    print(f"  [Zestawienie] Oznaczono {oznaczone}/{len(rep_groups)} punktow "
          f"({os.path.basename(zest_path)}).")


# =============================================================================
# ZDJECIA PUNKTOW (foto/)
# =============================================================================

_FOTO_WZORCE_CZASU = (
    # 2026-07-23_16.12.51 / 2026-07-23 16.12.51 / 2026-07-23T16:12:51
    re.compile(r'(\d{4})-(\d{2})-(\d{2})[ _T]+(\d{2})[.:_-](\d{2})[.:_-](\d{2})'),
    # 20260723_161251
    re.compile(r'(\d{4})(\d{2})(\d{2})[ _T-]+(\d{2})(\d{2})(\d{2})'),
)


def _czas_z_nazwy_foto(nazwa):
    """Czas zdjecia z NAZWY pliku (np. '2026-07-23_16.12.51.jpg'). None gdy brak."""
    for wz in _FOTO_WZORCE_CZASU:
        m = wz.search(nazwa)
        if m:
            try:
                y, mo, d, h, mi, s = (int(g) for g in m.groups())
                return datetime.datetime(y, mo, d, h, mi, s)
            except ValueError:
                continue
    return None


def _indeks_zdjec(folder):
    """
    Indeks zdjec: posortowana lista (czas, sciezka). Czas z nazwy pliku, a gdy nazwa
    go nie zawiera — z daty modyfikacji pliku (mtime).
    """
    idx = []
    bez_czasu_w_nazwie = 0
    try:
        pliki = os.listdir(folder)
    except OSError as e:
        print(f"  [FOTO] Nie moge odczytac folderu zrodlowego:\n    {folder}\n    {e}")
        return []
    for nazwa in pliki:
        if not nazwa.lower().endswith(FOTO_ROZSZERZENIA):
            continue
        sciezka = os.path.join(folder, nazwa)
        dt = _czas_z_nazwy_foto(nazwa)
        if dt is None:
            try:
                dt = datetime.datetime.fromtimestamp(os.path.getmtime(sciezka))
                bez_czasu_w_nazwie += 1
            except OSError:
                continue
        idx.append((dt, sciezka))
    idx.sort(key=lambda x: x[0])
    if bez_czasu_w_nazwie:
        print(f"  [FOTO] {bez_czasu_w_nazwie} plikow bez czasu w nazwie — uzyto daty modyfikacji.")
    return idx


def _zdjecia_minut(idx, czasy, cele):
    """
    Zdjecie dla kazdej minuty punktu -> [(czas, sciezka, odchylka)] (sciezka None = brak).

    Aparat robi zdjecie co minute, np. na :31. Wiersze multimetru maja swoje sekundy,
    wiec szukanie najblizszego zdjecia do WIERSZA dawalo dwa razy to samo zdjecie, a
    duplikat odpadal — punkt 7 zlecenia 242/262 mial 4 zdjecia zamiast 5. Teraz celem
    jest pelna minuta punktu (_minuty_punktu, jak przy loggerach): najpierw zdjecie
    zrobione W TEJ minucie, a gdy go brak — najblizsze w FOTO_TOLERANCJA, ktorego nie
    wziela jeszcze inna minuta.
    """
    jedna_min = datetime.timedelta(minutes=1)
    wynik, uzyte = [], set()
    for cel in cele:
        if cel is None:
            wynik.append((None, None, None))
            continue
        lo = bisect.bisect_left(czasy, cel - FOTO_TOLERANCJA - jedna_min)
        hi = bisect.bisect_right(czasy, cel + FOTO_TOLERANCJA + jedna_min)
        wolne = [(dt, sc) for dt, sc in idx[lo:hi] if sc not in uzyte]
        m0 = cel.replace(second=0, microsecond=0)
        w_minucie = [(dt, sc) for dt, sc in wolne if m0 <= dt < m0 + jedna_min]
        if w_minucie:
            dt, sc = w_minucie[0]
        else:
            blisko = [(dt, sc) for dt, sc in wolne if abs(dt - cel) <= FOTO_TOLERANCJA]
            if not blisko:
                wynik.append((None, None, None))
                continue
            dt, sc = min(blisko, key=lambda x: abs(x[0] - cel))
        uzyte.add(sc)
        wynik.append((dt, sc, abs(dt - cel)))
    return wynik


def _nazwa_folderu_punktu(nr, row_first):
    """Nazwa podfolderu punktu, np. 'punkt_01_50,0C' albo 'punkt_07_23,0C_60RH'."""
    t = _s_to_float(row_first[1]) if len(row_first) > 1 else None
    rh = _s_to_float(row_first[2]) if len(row_first) > 2 else None
    czesci = [f"punkt_{nr:02d}"]
    if t is not None:
        czesci.append(f"{t:.1f}C".replace('.', ','))
    if rh is not None and rh > 0:
        czesci.append(f"{rh:.0f}RH")
    nazwa = "_".join(czesci)
    return re.sub(r'[\\/:*?"<>|]', '_', nazwa)


def kopiuj_foto_punktow(rep_groups, rows):
    """
    Kopiuje zdjecia odpowiadajace WYBRANYM punktom: dla kazdego z 5 wierszy
    reprezentacyjnych punktu szuka zdjecia najblizszego czasowo i kopiuje je do
    FOTO_FOLDER/punkt_NN_<nastawa>/ (oryginalne nazwy plikow).
    Zdjecia dalej niz FOTO_TOLERANCJA od wiersza sa pomijane (z ostrzezeniem).
    """
    print(f"\nZdjecia punktow (foto):")
    print(f"  Zrodlo : {FOTO_ZRODLO}")
    print(f"  Cel    : {FOTO_FOLDER}")
    if not os.path.isdir(FOTO_ZRODLO):
        print(f"  [FOTO] Folder zrodlowy nie istnieje — pomijam kopiowanie.")
        return

    idx = _indeks_zdjec(FOTO_ZRODLO)
    if not idx:
        print("  [FOTO] Brak zdjec w folderze zrodlowym — pomijam.")
        return
    czasy = [dt for dt, _ in idx]
    print(f"  Znaleziono {len(idx)} zdjec ({czasy[0]} … {czasy[-1]}).")

    os.makedirs(FOTO_FOLDER, exist_ok=True)
    razem = pominiete = 0
    max_odchylka = datetime.timedelta(0)

    for nr, (rep_idx, _powod, *_) in enumerate(rep_groups, 1):
        row_first = rows[rep_idx[0]]
        pod = os.path.join(FOTO_FOLDER, _nazwa_folderu_punktu(nr, row_first))
        skopiowane = set()
        braki = 0
        cele = _minuty_punktu([_s_to_dt(rows[i][0]) for i in rep_idx])
        for _dt, sciezka, odchylka in _zdjecia_minut(idx, czasy, cele):
            if sciezka is None:
                braki += 1
                continue
            os.makedirs(pod, exist_ok=True)
            try:
                shutil.copy2(sciezka, os.path.join(pod, os.path.basename(sciezka)))
            except OSError as e:
                print(f"    [FOTO] Nie moge skopiowac {os.path.basename(sciezka)}: {e}")
                continue
            skopiowane.add(sciezka)
            max_odchylka = max(max_odchylka, odchylka)
        razem += len(skopiowane)
        pominiete += braki
        status = f"{len(skopiowane)} zdjec"
        if braki:
            status += f"  [UWAGA] {braki} wierszy bez zdjecia w tolerancji {FOTO_TOLERANCJA}"
        print(f"  punkt {nr:>2}: {status}  -> {os.path.basename(pod)}")

    print(f"  Skopiowano lacznie {razem} zdjec dla {len(rep_groups)} punktow "
          f"(max odchylka czasu: {max_odchylka}).")
    if pominiete:
        print(f"  [FOTO] {pominiete} wierszy bez pasujacego zdjecia — sprawdz zgodnosc "
              f"zegara aparatu z multimetrem albo zwieksz FOTO_TOLERANCJA.")


# =============================================================================
# MAIN
# =============================================================================

# =============================================================================
# KROK 2b — PROTOKOL Z POPRAWIONEJ OBSERWACJI
# =============================================================================
# Operator poprawia wybor punktow recznie w arkuszu obserwacji: 5 wierszy
# reprezentantow punktu oznacza wypelnieniem i POGRUBIENIEM (jak skrypt: ciemna
# zielen + bold; kolor dowolny — zwykle 'zielony, akcent 6, jasniejszy 40%'),
# a niechciany wybor skryptu zdejmuje (bez pogrubienia). Krok 2b czyta te
# oznaczenia i buduje protokol od nowa — z danymi przyrzadow dla TYCH punktow.

# Reprezentanci jednego punktu leza w jednym segmencie nastaw, co ok. 1 min —
# przerwa wieksza niz ta zaczyna kolejny punkt.
MAKS_PRZERWA_REPREZENTANTOW = datetime.timedelta(minutes=10)
# Wybor z panelu (strona 2b). Pusta obserwacja = ta z TXT zaznaczonych w kroku 2;
# puste TXT = dobrane po czasie obserwacji.
OBSERWACJA_POPR = C.tekst("POPR_OBSERWACJA", "")
TXT_POPR = C.lista("POPR_TXT", [])
_KOLORY_OSTRZEZENIA = {'F4B183'}   # pomaranczowy reprezentant kroku 2 (kryterium niespelnione)


def _kolor_hex(fill):
    fg = fill.fgColor if fill is not None else None
    if fg is not None and fg.type == 'rgb' and isinstance(fg.rgb, str):
        return fg.rgb[-6:].upper()
    return None


def _wiersz_oznaczony(cell):
    """Reprezentant punktu: komorka A wypelniona (nie na bialo) i pogrubiona."""
    f, font = getattr(cell, 'fill', None), getattr(cell, 'font', None)
    if f is None or f.fill_type in (None, 'none') or not (font is not None and font.b):
        return False
    fg = f.fgColor
    if fg.type == 'rgb' and isinstance(fg.rgb, str) and fg.rgb[-6:].upper() == 'FFFFFF':
        return False
    if fg.type == 'theme' and fg.theme == 0 and not (fg.tint or 0):
        return False                               # 'Tlo 1' bez odcienia = bialy
    return True


def punkty_z_obserwacji(ws, data):
    """
    Grupy reprezentantow oznaczonych w obserwacji -> (grupy, problemy).

    grupy: [(indeksy_danych[5], powod)] chronologicznie; indeks = pozycja w `data`
    (wiersz TXT), znaleziona po CZASIE z kol. A, nie po numerze wiersza — wstawione
    czy usuniete recznie wiersze nie przesuwaja punktow.
    problemy: opisy grup, ktore nie maja dokladnie 5 wierszy albo nie pasuja do TXT.
    """
    po_czasie = {}
    for i, d in enumerate(data):
        if d[0] is not None:
            po_czasie.setdefault(d[0], i)
    oznaczone, problemy = [], []
    for row in ws.iter_rows(min_row=2, max_col=1):
        cell = row[0]
        if not _wiersz_oznaczony(cell):
            continue
        v = cell.value
        dt = v if isinstance(v, datetime.datetime) else (_s_to_dt(str(v)) if v else None)
        idx = po_czasie.get(dt) if dt is not None else None
        if idx is None:
            problemy.append(f"wiersz {cell.row} ({v}) — brak takiego czasu w plikach TXT "
                            f"(obserwacja z innego pomiaru?)")
            continue
        oznaczone.append((idx, cell.row, _kolor_hex(getattr(cell, 'fill', None))))
    oznaczone.sort()

    grupy_surowe = []
    for idx, r, kolor in oznaczone:
        if grupy_surowe:
            p_idx = grupy_surowe[-1][-1][0]
            ten_sam_segment = (data[p_idx][1], data[p_idx][2]) == (data[idx][1], data[idx][2])
            if ten_sam_segment and data[idx][0] - data[p_idx][0] <= MAKS_PRZERWA_REPREZENTANTOW:
                grupy_surowe[-1].append((idx, r, kolor))
                continue
        grupy_surowe.append([(idx, r, kolor)])

    grupy = []
    for nr, g in enumerate(grupy_surowe, 1):
        wiersze = [r for _i, r, _k in g]
        if len(g) != 5:
            problemy.append(f"punkt {nr} (wiersze {wiersze[0]}–{wiersze[-1]}, nastawa "
                            f"{data[g[0][0]][1]}/{data[g[0][0]][2]}): {len(g)} wierszy "
                            f"pogrubionych zamiast 5")
            continue
        ostrz = any(k in _KOLORY_OSTRZEZENIA for _i, _r, k in g)
        grupy.append(([i for i, _r, _k in g],
                      "punkt pomaranczowy w obserwacji (kryterium niespelnione)" if ostrz else None))
    return grupy, problemy


def przypisz_punkty_pz(data, grupy, punkty_pz, idx_t_odcz, idx_rh_odcz):
    """
    Punkt z PZ dla kazdej grupy (albo None) — jak w _wybierz_okna_wg_pz: kandydaci po
    nastawie w tolerancji TOL_PUNKT_*, wybor najblizszy ODCZYTOWI komory. Grupa bez
    punktu z PZ zostaje w protokole (wybral ja operator) — tylko nie wyszarza przyrzadow.
    """
    wynik = [None] * len(grupy)
    uzyte = set()
    for punkt in punkty_pz or []:
        t_exp, rh_exp = punkt
        najlepsza = None
        for g_i, (idx, _p) in enumerate(grupy):
            if g_i in uzyte:
                continue
            b, c = data[idx[0]][1], data[idx[0]][2]
            if b is None or abs(b - t_exp) > TOL_PUNKT_T:
                continue
            if rh_exp is not None and (c is None or abs(c - rh_exp) > TOL_PUNKT_RH):
                continue
            t_f = _mediana_odczytow(data, idx[0], idx[-1] + 1, idx_t_odcz)
            rh_f = _mediana_odczytow(data, idx[0], idx[-1] + 1, idx_rh_odcz)
            dyst = abs((t_f if t_f is not None else b) - t_exp)
            if rh_exp is not None:
                rh_p = rh_f if rh_f is not None else c
                if rh_p is not None:
                    dyst += abs(rh_p - rh_exp) / 10.0
            if najlepsza is None or dyst < najlepsza[0] - 1e-9:
                najlepsza = (dyst, g_i)
        if najlepsza is not None:
            uzyte.add(najlepsza[1])
            wynik[najlepsza[1]] = punkt
    return wynik


def nazwa_obserwacji(measurement_id, file_type):
    """Plik obserwacji kroku 2 dla pomiaru (ta sama nazwa, ktora krok 2 nadaje)."""
    if file_type == 'CC04':
        return CC04_TEMPLATE.replace('szablon', measurement_id, 1)
    return TEMPLATE.replace('xxx', measurement_id, 1)


def numer_pomiaru_z_obserwacji(nazwa):
    """'243_LA_TH_2026 - obserwacje.xlsx' -> '243' (tak nazywa obserwacje krok 2)."""
    m = re.match(r"^(.+?)_LA_TH_", os.path.basename(str(nazwa)))
    return m.group(1) if m else None


def zakres_czasu_obserwacji(path):
    """(pierwszy, ostatni) czas z kol. A obserwacji albo (None, None)."""
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        czasy = []
        for row in wb.worksheets[0].iter_rows(min_row=2, max_col=1, values_only=True):
            v = row[0]
            dt = v if isinstance(v, datetime.datetime) else (_s_to_dt(str(v)) if v else None)
            if dt is not None:
                czasy.append(dt)
        return (min(czasy), max(czasy)) if czasy else (None, None)
    finally:
        wb.close()


def txt_dla_obserwacji(t0, t1):
    """
    Pliki TXT z folderu, z ktorych powstala obserwacja: czas ich pomiarow zachodzi
    na zakres [t0, t1] obserwacji. Pliki nie-pomiarowe (logi) sa pomijane.
    """
    wynik = []
    for nazwa in _dostepne_txt():
        p = os.path.join(FOLDER, nazwa)
        try:
            parse = parse_txt_cc04 if detect_file_type(open_txt(p)) == 'CC04' else parse_txt
            _h, rows = parse(p)
            czasy = [d for d in (_s_to_dt(r[0]) for r in rows if r and r[0]) if d is not None]
        except Exception:
            continue
        if czasy and min(czasy) <= t1 and max(czasy) >= t0:
            wynik.append(p)
    return sorted(wynik, key=lambda p: os.path.basename(p).lower())


def main_z_obserwacji():
    """Krok 2b: protokol od nowa z punktow oznaczonych recznie w obserwacji."""
    global CZYSC_STARE_OZNACZENIA
    if OBSERWACJA_POPR:
        obs_name = os.path.basename(OBSERWACJA_POPR)
        obs_path = (OBSERWACJA_POPR if os.path.isabs(OBSERWACJA_POPR)
                    else os.path.join(FOLDER, OBSERWACJA_POPR))
        measurement_id = numer_pomiaru_z_obserwacji(obs_name)
        if not measurement_id:
            print(f"[BLAD] Z nazwy '{obs_name}' nie da sie odczytac numeru pomiaru "
                  f"(oczekiwano '<nr>_LA_TH_...').")
            return 1
        if not os.path.exists(obs_path):
            print(f"[BLAD] Brak obserwacji '{obs_name}'.")
            return 1
        if TXT_POPR:
            txt_files = sorted((_znajdz_txt(n) or os.path.join(FOLDER, n) for n in TXT_POPR),
                               key=_klucz_chronologiczny_txt)
        else:
            t0, t1 = zakres_czasu_obserwacji(obs_path)
            if t0 is None:
                print(f"[BLAD] '{obs_name}': brak czasow w kolumnie A.")
                return 1
            txt_files = txt_dla_obserwacji(t0, t1)
            if not txt_files:
                print(f"[BLAD] Zaden plik TXT w folderze nie obejmuje czasu obserwacji "
                      f"({t0:%Y-%m-%d %H:%M} – {t1:%Y-%m-%d %H:%M}). Zaznacz pliki recznie.")
                return 1
            print(f"Pliki TXT dobrane po czasie obserwacji ({t0:%Y-%m-%d %H:%M} – "
                  f"{t1:%Y-%m-%d %H:%M}).")
        brak = [p for p in txt_files if not os.path.exists(p)]
        if brak:
            print(f"[BLAD] Brak plikow TXT: {', '.join(os.path.basename(p) for p in brak)}")
            return 1
        raw_lines = open_txt(txt_files[0])
        file_type = detect_file_type(raw_lines)
    else:
        txt_files = resolve_txt_files()
        measurement_id = numer_pomiaru(txt_files[0])
        raw_lines = open_txt(txt_files[0])
        file_type = detect_file_type(raw_lines)
        obs_name = nazwa_obserwacji(measurement_id, file_type)
        obs_path = os.path.join(FOLDER, obs_name)
    print(f"Numer pomiaru : {measurement_id}  ({file_type})")
    print(f"Pliki TXT     : {', '.join(os.path.basename(p) for p in txt_files)}")
    print(f"Obserwacja    : {obs_name}")
    if not os.path.exists(obs_path):
        print(f"[BLAD] Brak obserwacji '{obs_name}' — najpierw krok 2 dla tego pomiaru.")
        return 1
    if cc_excel.plik_blokady(obs_path):
        print(f"[UWAGA] '{obs_name}' jest otwarta w Excelu — czytam ostatnio ZAPISANA wersje. "
              f"Niezapisane poprawki nie wejda do protokolu.")

    if file_type == 'CC04':
        sensor_names, rows = combine_txt(txt_files, parse_txt_cc04)
        przetworniki = [(k, t, len(CC04_KOLUMNY) + j, None)
                        for j, (k, t) in enumerate(kanaly_przetwornikow(raw_lines))]
        przetworniki += dolacz_przetworniki_z_plikow(rows, _sciezki_plikow_przetwornikow())
        data = _prepare_data_cc04(rows)
        idx_t_odcz, idx_rh_odcz = 8, 9
    else:
        sensor_name, rows = combine_txt(txt_files, parse_txt)
        sensor_names = [sensor_name]
        przetworniki = dolacz_przetworniki_z_plikow(rows, _sciezki_plikow_przetwornikow())
        data = _prepare_data(rows)
        idx_t_odcz, idx_rh_odcz = 5, 6
    print(f"Wierszy danych: {len(rows)}")

    wb = openpyxl.load_workbook(obs_path, read_only=True)
    try:
        grupy, problemy = punkty_z_obserwacji(wb.worksheets[0], data)
    finally:
        wb.close()
    if problemy:
        print(f"\n[BLAD] Oznaczenia w obserwacji do poprawienia ({len(problemy)}):")
        for p in problemy:
            print(f"    • {p}")
        print("  Kazdy punkt = 5 wierszy z wypelnieniem i POGRUBIENIEM w kolumnie A. "
              "Protokol NIE zostal zmieniony.")
        return 1
    if not grupy:
        print("[BLAD] W obserwacji nie ma oznaczonych punktow (wypelnienie + pogrubienie).")
        return 1

    print("\nWczytywanie danych przyrzadow (PZ + Zestawienie)...")
    # Tylko PZ zlecen TEGO pomiaru — folder PZ zbiera PDF-y kolejnych zlecen.
    zlecenia = pz_dane.numery_zlecen(measurement_id)
    pz_mapa, pz_lista = pz_dane.wczytaj_pz(PZ_FOLDER, zlecenia)
    punkty_pz = pz_dane.wczytaj_punkty(PZ_FOLDER, zlecenia) if WYBIERAJ_PUNKTY_WG_PZ else []
    zest = pz_dane.wczytaj_zestawienie(ZESTAWIENIE_PLIK)
    przypisane = przypisz_punkty_pz(data, grupy, punkty_pz, idx_t_odcz, idx_rh_odcz)

    print(f"\nPunkty z obserwacji ({len(grupy)}):")
    for nr, ((idx, powod), pz) in enumerate(zip(grupy, przypisane), 1):
        d0 = data[idx[0]]
        t_f = _mediana_odczytow(data, idx[0], idx[-1] + 1, idx_t_odcz)
        rh_f = _mediana_odczytow(data, idx[0], idx[-1] + 1, idx_rh_odcz)
        opis_pz = ("bez punktu z PZ (powtorzenie albo spoza zamowienia) — przyrzady "
                   "nie sa wyszarzane" if pz is None else
                   f"PZ {pz[0]:g}" + (f"/{pz[1]:g}" if pz[1] is not None else " (t)"))
        print(f"  {nr:>2}. {d0[0]:%Y-%m-%d %H:%M}–{data[idx[-1]][0]:%H:%M}  nastawa "
              f"{d0[1]}/{d0[2]}  odczyt komory {t_f}/{rh_f}  -> {opis_pz}"
              + ("  [pomaranczowy]" if powod else ""))
    if punkty_pz:
        brak = [p for p in punkty_pz if p not in przypisane]
        if brak:
            print("  Punkty z PZ bez punktu w tej obserwacji (inny wsad?): "
                  + ", ".join(f"{t:g}" + (f"/{rh:g}" if rh is not None else "") for t, rh in brak))

    segments = [(idx, powod, pz) for (idx, powod), pz in zip(grupy, przypisane)]
    kanaly_slotow = (przypisz_kanaly_pliku(kanaly_z_naglowka(raw_lines),
                                           kanaly_przetwornikow(raw_lines))
                     if file_type == 'CC04' else None)
    prefiks = prefiks_zlecenia(measurement_id, file_type)
    CZYSC_STARE_OZNACZENIA = True
    del _PLIKI_ZAZNACZONE[:]
    generuj_protokol(segments, rows, measurement_id, file_type,
                     sensor_names=sensor_names, pz_mapa=pz_mapa, zest=zest,
                     pz_lista=pz_lista, kanaly_slotow=kanaly_slotow,
                     przetworniki=przetworniki,
                     multimetr=multimetr_z_naglowka(raw_lines))
    oznacz_zestawienie_punkty(segments, rows, prefiks=prefiks)
    print("\n  Opracowanie plikow wynikow (podpis, nazwa zlecenia)...")
    opracuj_pliki_wynikow(prefiks, pz_mapa=pz_mapa, obs_type=file_type)
    print("\nGotowe — protokol zbudowany z punktow oznaczonych w obserwacji. "
          "Warunki srodowiskowe (krok 4) trzeba wpisac ponownie.")
    return 0


def _dodaj_wykresy_punktow(wb, ws, rows, rep_groups, file_type, kolumny):
    """
    Wykresy punktow (cc_wykresy). `kolumny` — ktore kolumny pliku TXT stoja w kolejnych
    kolumnach arkusza. Wykresy sa dodatkiem: blad nie moze zablokowac obserwacji.
    """
    if not (WYKRESY_PUNKTOW and rep_groups):
        return 0
    try:
        if file_type == 'CC04':
            i_rh = CC04_KOLUMNY.index('%rh')
            i_t = [CC04_KOLUMNY.index(f'tempCh{ch}') for ch in CC04_KANALY_GLOWNE]
            data = _prepare_data_cc04(rows)
        else:
            i_rh, i_t = 8, [9]
            data = _prepare_data(rows)

        def w_arkuszu(i):
            return kolumny.index(i) + 1 if i in kolumny else None
        kol_t = []
        for k in filter(None, map(w_arkuszu, i_t)):
            nazwa = str(ws.cell(row=1, column=k).value or "").strip()
            kol_t.append((re.sub(r'^Temperatura\s+', '', nazwa) or "temperatura", k))
        ile = cc_wykresy.dodaj_wykresy(wb, ws, data, rep_groups, w_arkuszu(i_rh), kol_t,
                                       len(kolumny), tol_t=TOL_KOREKTY_NASTAWY_T)
        print(f"  Wykresy punktow: {ile} — obok punktow i na zakladce '{cc_wykresy.ZAKLADKA}'.")
        return ile
    except Exception as exc:                      # noqa: BLE001 — wykresy sa dodatkiem
        print(f"  [UWAGA] Nie udalo sie dodac wykresow punktow: {type(exc).__name__}: {exc}")
        return 0


def main():
    txt_files = resolve_txt_files()
    first_name = os.path.basename(txt_files[0])
    measurement_id = numer_pomiaru(txt_files[0])

    # Typ pliku i naglowek wyznaczamy z pierwszego pliku (przerwany pomiar to
    # ten sam typ i ten sam czujnik we wszystkich czesciach).
    raw_lines = open_txt(txt_files[0])
    file_type = detect_file_type(raw_lines)

    # Dane przyrzadow z PZ wczytujemy NA STARCIE (przed analiza), zeby byly gotowe
    # do wypelnienia Strony 2 przy budowie protokolu.
    print("Wczytywanie danych przyrzadow (PZ + Zestawienie)...")
    # Tylko PZ zlecen TEGO pomiaru (numery z nazwy TXT) — folder PZ zbiera PDF-y
    # kolejnych zlecen, a pomiar 244 bral punkty i przyrzady takze z 242/243/245/256.
    zlecenia = pz_dane.numery_zlecen(measurement_id)
    pz_mapa, _pz_lista = pz_dane.wczytaj_pz(PZ_FOLDER, zlecenia)
    # Punkty ZAMOWIONE w PZ ('Zakres wzorcowania') — decyduja, ktore segmenty obserwacji
    # trafia do protokolu (jeden wsad komory obsluguje czesto kilka zlecen).
    punkty_pz = pz_dane.wczytaj_punkty(PZ_FOLDER, zlecenia) if WYBIERAJ_PUNKTY_WG_PZ else []
    zest = pz_dane.wczytaj_zestawienie(ZESTAWIENIE_PLIK)
    bez_wyniku = logi_bez_wyniku(pz_dane.klucze_przyrzadow(_pz_lista))
    if bez_wyniku:
        print(f"  [UWAGA] {len(bez_wyniku)} log(i) przyrzadow z PZ nie ma wyniku w '{WYNIKI_FOLDER}' "
              f"— nie przeszly przez krok 1 (niezaznaczone?) i NIE trafia do protokolu: "
              f"{', '.join(bez_wyniku)}")

    print(f"Numer pomiaru : {measurement_id}")
    if len(txt_files) == 1:
        print(f"Plik wejsciowy: {first_name}")
    else:
        print(f"Pliki wejsciowe ({len(txt_files)}):")
        for p in txt_files:
            print(f"    • {os.path.basename(p)}")
    print(f"Typ pliku     : {file_type}")

    today        = datetime.date.today()
    sensor_names = None   # wypelniane w galezi CC04

    if file_type == 'CC04':
        # ── CC-04 ──────────────────────────────────────────────────────────────
        template_path = os.path.join(FOLDER, CC04_TEMPLATE)
        output_name   = CC04_TEMPLATE.replace('szablon', measurement_id, 1)
        output_path   = os.path.join(FOLDER, output_name)

        print(f"Szablon       : {CC04_TEMPLATE}")
        print(f"Plik wyjsciowy: {output_name}")

        if not os.path.exists(template_path):
            raise FileNotFoundError(f"Nie znaleziono szablonu: {template_path}")
        _nadpisz_szablonem(template_path, output_path)
        print("Skopiowano szablon.")

        sensor_names, rows = combine_txt(txt_files, parse_txt_cc04)
        print(f"Czujniki wzorcowe: {sensor_names}")
        print(f"Wierszy danych   : {len(rows)}")

        wb = openpyxl.load_workbook(output_path)
        ws = wb.active

        # PELNY uklad jak w pliku multimetru: WSZYSTKIE kanaly po kolei (A..AG = 33 kol).
        # Analiza i protokol biora tylko kanaly GLOWNE (po nazwie); reszta jest do wgladu.
        przetworniki_txt = kanaly_przetwornikow(raw_lines)
        kanal_pt = mapa_slot_pt(raw_lines, przetworniki_txt)
        if przetworniki_txt:
            print("  Przetworniki (przyrzad wzorcowany, wyjscie analogowe): "
                  + ", ".join(f"Ch{k} ({t})" for k, t in przetworniki_txt))
        przetworniki = [(k, t, len(CC04_KOLUMNY) + j, None)
                        for j, (k, t) in enumerate(przetworniki_txt)]
        przetworniki += dolacz_przetworniki_z_plikow(rows, _sciezki_plikow_przetwornikow())
        N_KOL = len(CC04_KOLUMNY) + len(przetworniki)

        # Podpisy z szablonu (X92/X93) + ich STYL (ramka, format daty) czytamy PRZED
        # nadpisaniem danymi. W pelnym ukladzie kol. 24-25 to juz dane, wiec podpisy,
        # ramke i date przenosimy na PRAWO od danych, a stare komorki czyscimy (inaczej
        # zostaje pusta ramka i data pokazuje np. „19.02.1900" na miejscu danych).
        sig1 = ws.cell(row=92, column=24).value
        sig2 = ws.cell(row=93, column=24).value
        sig_styl = _styl_podpisow_cc04(ws)

        # Kolumny nieuzytych kanalow (pomiar np. na 2 czujnikach zamiast 4) nie
        # trafiaja do arkusza — inaczej zostawaly puste, z samym naglowkiem.
        naglowki = _naglowki_cc04(kanal_pt) + _naglowki_przetwornikow(przetworniki)
        # Formaty liczbowe czytamy PRZED zapisem — potem kolumny sa nadpisane.
        # Naglowki arkusza SZABLONU — potrzebne, by przeliczyc odwolania
        # wykresow po pominieciu nieuzytych kanalow.
        naglowki_szablonu_ark = [ws.cell(row=1, column=i).value
                                 for i in range(1, ws.max_column + 1)]
        formaty_szablonu = (_formaty_kolumn_szablonu(ws, len(CC04_KOLUMNY))
                            + ['0.0000'] * len(przetworniki))
        kolumny = _kolumny_z_danymi(rows, N_KOL) if POMIJAJ_PUSTE_KOLUMNY \
            else list(range(N_KOL))
        kolumny = _kolejnosc_z_przetwornikami(kolumny)
        mapa_kolumn = _raport_pominietych_kolumn(kolumny, naglowki, N_KOL)

        # Dane pomiarowe — tylko kolumny, w ktorych cokolwiek jest
        for r_i, row in enumerate(rows):
            for nowy, stary in enumerate(kolumny):
                if stary < len(row):
                    ws.cell(row=2 + r_i, column=1 + nowy).value = to_value(row[stary])

        # Naglowki (rzad 1) — z nazwami czujnikow (Pt100-XX) zamiast surowych 'ChNNN'
        for nowy, stary in enumerate(kolumny):
            if stary < len(naglowki):
                ws.cell(row=1, column=1 + nowy).value = naglowki[stary]
        print(f"  Czujniki glowne : {sensor_names}")
        _przenies_formaty_kolumn(ws, kolumny, formaty_szablonu, len(rows))
        _formaty_jak_pierwszy_wiersz(ws, len(kolumny), len(rows))
        print(f"  Czujniki zapasowe: {[kanal_pt.get(c) or c for c in CC04_KANALY_ZAPASOWE]}")

        # Osierocone naglowki i stary blok podpisow z szablonu — na prawo od danych.
        _wyczysc_pozostalosci_szablonu(
            ws, len(kolumny) + 1, max(N_KOL, ws.max_column),
            wiersze_podpisow=((92, 24), (93, 24), (92, 25), (93, 25)))

        naglowki_wyniku = [ws.cell(row=1, column=i).value
                           for i in range(1, len(kolumny) + 1)]
        mapa_kolumn = _mapa_liter_wykresow(naglowki_szablonu_ark, naglowki_wyniku)

        # Podpisy + data PRZENIESIONE na prawo od danych (z ramka jak w oryginale)
        SIG_COL = len(kolumny) + 3
        _przenies_podpisy_cc04(ws, (sig1, sig2), today, SIG_COL, sig_styl)

        print("\nAnaliza stabilnosci...")
        rep_groups = analyze_and_highlight(ws, rows, file_type='CC04', punkty_pz=punkty_pz)
        _dodaj_wykresy_punktow(wb, ws, rows, rep_groups, 'CC04', kolumny)

    else:
        # ── CC (oryginalny) ────────────────────────────────────────────────────
        template_path = os.path.join(FOLDER, TEMPLATE)
        output_name   = TEMPLATE.replace('xxx', measurement_id, 1)
        output_path   = os.path.join(FOLDER, output_name)

        print(f"Szablon       : {TEMPLATE}")
        print(f"Plik wyjsciowy: {output_name}")

        if not os.path.exists(template_path):
            raise FileNotFoundError(f"Nie znaleziono szablonu: {template_path}")
        _nadpisz_szablonem(template_path, output_path)
        print("Skopiowano szablon.")

        sensor_name, rows = combine_txt(txt_files, parse_txt)
        sensor_names = [sensor_name]   # ujednolicamy z formatem CC04
        print(f"Czujnik wzorcowy: {sensor_name}")
        print(f"Wierszy danych  : {len(rows)}")

        wb = openpyxl.load_workbook(output_path)
        ws = wb.active

        # Etykiety bloku podpisu szablonu (N91 'Data', O91 'Wykonał/a:') — czytane przed
        # zapisem danych: przy kolumnach przetwornikow dane wchodza na N/O.
        _etyk_podpisu = (ws.cell(row=91, column=14).value, ws.cell(row=91, column=15).value)
        # ...razem z WYGLADEM bloku (pogrubienie, ramki, format daty) i szerokosciami N/O.
        _styl_podpisu = {(r, c): _styl_komorki(ws.cell(row=r, column=c))
                         for r in (91, 92) for c in (14, 15)}
        _szer_podpisu = [ws.column_dimensions[get_column_letter(c)].width for c in (14, 15)]

        # Przetworniki z pliku multimetru (np. 1586A) — kolumny za ukladem pliku TXT.
        n_kol_txt = max((len(r) for r in rows), default=0)
        przetworniki = dolacz_przetworniki_z_plikow(rows, _sciezki_plikow_przetwornikow())

        # A2:L(ostatni) – dane pomiarowe, z pominieciem kolumn calkiem pustych
        n_kol_cc = max((len(r) for r in rows), default=0)
        kolumny = _kolumny_z_danymi(rows, n_kol_cc) if POMIJAJ_PUSTE_KOLUMNY \
            else list(range(n_kol_cc))
        kolumny = _kolejnosc_z_przetwornikami(kolumny, n=n_kol_txt, za_kanalami=5.5)
        naglowki_cc = ([ws.cell(row=1, column=1 + i).value for i in range(n_kol_txt)]
                       + _naglowki_przetwornikow(przetworniki))
        formaty_szablonu = (_formaty_kolumn_szablonu(ws, n_kol_txt)
                            + ['0.0000'] * len(przetworniki))
        mapa_kolumn = _raport_pominietych_kolumn(kolumny, naglowki_cc, n_kol_cc)
        for r_i, row in enumerate(rows):
            for nowy, stary in enumerate(kolumny):
                if stary < len(row):
                    ws.cell(row=2 + r_i, column=1 + nowy).value = to_value(row[stary])
        for nowy, stary in enumerate(kolumny):
            ws.cell(row=1, column=1 + nowy).value = naglowki_cc[stary]
        _wyczysc_pozostalosci_szablonu(ws, len(kolumny) + 1, n_kol_cc)
        naglowki_wyniku = [ws.cell(row=1, column=i).value
                           for i in range(1, len(kolumny) + 1)]
        mapa_kolumn = _mapa_liter_wykresow(naglowki_cc, naglowki_wyniku)
        _przenies_formaty_kolumn(ws, kolumny, formaty_szablonu, len(rows))
        _formaty_jak_pierwszy_wiersz(ws, len(kolumny), len(rows))

        # J1 – aktualizacja czujnika wzorcowego
        j1 = ws.cell(row=1, column=10)
        if j1.value and isinstance(j1.value, str):
            new_val = re.sub(r'Pt100-\d+', sensor_name, j1.value)
            if new_val == j1.value and sensor_name:
                print(f"  UWAGA: Nie znaleziono wzorca 'Pt100-XX' w J1: {j1.value!r}")
            j1.value = new_val
        else:
            j1.value = sensor_name
        print(f"J1 -> {j1.value!r}")

        # N92 – data,  O92 – podpis. Przy kolumnach przetwornikow dane siegaja dalej —
        # podpis przesuwamy na prawo od danych, zeby nie nadpisal pomiaru.
        _kol_podpisu = max(14, len(kolumny) + 3)
        if _kol_podpisu != 14:
            # Stary blok N91:O92 — pozostalosc szablonu. Gdzie wchodza dane, komorka
            # dostaje wyglad wiersza danych nad nia (bez ramki i pogrubienia).
            for _r, _c in ((91, 14), (91, 15), (92, 14), (92, 15)):
                _kom = ws.cell(row=_r, column=_c)
                if _c > len(kolumny):
                    _kom.value = None
                _nadaj_styl(_kom, _styl_komorki(ws.cell(row=90, column=_c)))
            for (_r, _c), _st in _styl_podpisu.items():
                _nadaj_styl(ws.cell(row=_r, column=_kol_podpisu + _c - 14), _st)
            for _i, _w in enumerate(_szer_podpisu):
                if _w:
                    ws.column_dimensions[get_column_letter(_kol_podpisu + _i)].width = _w
            ws.cell(row=91, column=_kol_podpisu).value = _etyk_podpisu[0]
            ws.cell(row=91, column=_kol_podpisu + 1).value = _etyk_podpisu[1]
        ws.cell(row=92, column=_kol_podpisu).value = today
        ws.cell(row=92, column=_kol_podpisu + 1).value = PODPIS

        print("\nAnaliza stabilnosci...")
        rep_groups = analyze_and_highlight(ws, rows, file_type='CC', punkty_pz=punkty_pz)
        _dodaj_wykresy_punktow(wb, ws, rows, rep_groups, 'CC', kolumny)

    _zapisz_bezpiecznie(wb, output_path, "obserwacje")
    _przywroc_wykresy_z_szablonu(template_path, output_path, mapa_kolumn)
    print(f"\nZapisano: {output_name}")

    if rep_groups:
        # Kanal multimetru tak, jak zapisano go w pliku (np. '001') — do tabeli
        # czujnikow na Stronie 1.
        kanaly_slotow = (przypisz_kanaly_pliku(kanaly_z_naglowka(raw_lines),
                                               kanaly_przetwornikow(raw_lines))
                         if file_type == 'CC04' else None)
        prefiks = prefiks_zlecenia(measurement_id, file_type)
        del _PLIKI_ZAZNACZONE[:]
        generuj_protokol(rep_groups, rows, measurement_id, file_type,
                         sensor_names=sensor_names, pz_mapa=pz_mapa, zest=zest,
                         pz_lista=_pz_lista, kanaly_slotow=kanaly_slotow,
                         przetworniki=przetworniki,
                         multimetr=multimetr_z_naglowka(raw_lines))
        # Znaczniki punktow w zestawieniu przyrzadow (nawigacja po czasie)
        oznacz_zestawienie_punkty(rep_groups, rows, prefiks=prefiks)
        # Pliki kroku 1 po opracowaniu: podpis i nazwa zlecenia.
        print("\n  Opracowanie plikow wynikow (podpis, nazwa zlecenia)...")
        opracuj_pliki_wynikow(prefiks, pz_mapa=pz_mapa, obs_type=file_type)
        # Zdjecia punktow (gdy wlaczone w konfiguracji)
        if KOPIUJ_FOTO:
            kopiuj_foto_punktow(rep_groups, rows)

    print("Gotowe!")


if __name__ == '__main__':
    main()
