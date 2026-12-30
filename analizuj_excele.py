#!/usr/bin/env python3
"""
Universal Excel/CSV parser for temperature & humidity data loggers.

Supported formats:
  • Rotronic HW4  (.xls text disguised as Excel, [#D]Measurements)
  • ALMEMO        (.xls Excel with repeated metadata blocks)
  • ElogVis PL   (.xls/.xlsx Polish logger, Data/Godzina header)
  • HOBO          (.csv with title row, LGR S/N columns)
  • Aranet        (.csv multi-sensor, Temperature (°C) / Humidity (%) columns)
  • Comet / TFA  (.xlsx single-column packed data: NNNN YYYY-MM-DD HH:MM:SS val1 val2)
  • Astozi        (.csv, Temperatura_... / Wilgotnosc_... columns)
  • Generic tabular CSV/Excel (keyword-based column detection, 20+ languages)

Output: wyniki/<source_name>_wynik.xlsx
Columns: Czas | Temperatura [°C] | Wilgotność [%RH]  (humidity only when available)

Usage:
  python analizuj_excele.py                        # processes excel_do_analizy/
  python analizuj_excele.py my_folder/             # custom input folder
  python analizuj_excele.py file.xlsx              # single file
  python analizuj_excele.py --debug                # show full tracebacks
"""

import os, re, sys, io, warnings, traceback
from pathlib import Path
import pandas as pd
from datetime import datetime, date, time as dtime

# PDF (raporty tempmate. i podobne loggery) — opcjonalna zaleznosc.
try:
    import logging
    from pypdf import PdfReader
    # Wyciszenie halasliwych ostrzezen pypdf (np. 'incorrect startxref pointer')
    # dla lekko niepoprawnych, ale czytelnych plikow — pypdf i tak je naprawia.
    logging.getLogger('pypdf').setLevel(logging.ERROR)
    _PDF_OK = True
except ImportError:
    _PDF_OK = False

# Force UTF-8 output so special characters print correctly on Windows
if hasattr(sys.stdout, 'buffer'):
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', line_buffering=True)
if hasattr(sys.stderr, 'buffer'):
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', line_buffering=True)

warnings.filterwarnings('ignore', category=UserWarning)
warnings.filterwarnings('ignore', category=FutureWarning)
warnings.filterwarnings('ignore', category=DeprecationWarning)

# ─── CONSTANTS ────────────────────────────────────────────────────────────────

# Foldery wejscia/wyjscia — panel (app_gui.py) podaje je przez ANL_INPUT / ANL_OUTPUT,
# a folder roboczy przez CC_FOLDER. Przy recznym uruchomieniu dzialaja wartosci domyslne
# wzgledem biezacego katalogu, dokladnie jak wczesniej.
import cc_config as _C

# xlrd wypisuje na stdout 'WARNING *** file size (...) not 512 + multiple of sector size'
# dla .xls z programow loggerow (niestandardowy rozmiar pliku OLE) — przy KAZDYM otwarciu,
# czyli kilka razy na plik. Dane czyta poprawnie, wiec ten komunikat tylko zasmieca log.
_XLRD_LOG = open(os.devnull, 'w')


def _ek(engine):
    return {'logfile': _XLRD_LOG} if engine == 'xlrd' else {}

_BAZA          = os.environ.get("CC_FOLDER") or os.getcwd()
DEFAULT_INPUT  = Path(_C.sciezka("ANL_INPUT", "excel_do_analizy", _BAZA))
DEFAULT_OUTPUT = Path(_C.sciezka("ANL_OUTPUT", "wyniki", _BAZA))
SUPPORTED_EXT  = {'.csv', '.xls', '.xlsx', '.txt', '.pdf', '.log'}

# Gdy w folderze PZ jest potwierdzenie zamowienia z tym przyrzadem (po nr
# fabrycznym albo ewidencyjnym), plik wynikow od razu dostaje nazwe zlecenia:
#     10705098.csv  ->  221_LA_TH_2026_10705098_opracowanie danych.xlsx
# Bez PZ (zlecenie wewnetrzne) zostaje '<serial>_wynik.xlsx' — nazwe zlecenia
# nada mu krok 2, ktory zna numer pomiaru z pliku TXT multimetru.
PZ_FOLDER         = _C.sciezka("CC_PZ_FOLDER", "PZ", _BAZA)
SZABLON_PROTOKOLU = _C.tekst("OBS_PROT_CC", "xxx_LA_TH_2026 - protokół CC.xlsx")
_PZ_MAPA = None


def _mapa_pz():
    """Przyrzady z PZ (wczytywane raz, przy pierwszym zapisie wyniku)."""
    global _PZ_MAPA
    if _PZ_MAPA is None:
        try:
            import pz_dane
            _PZ_MAPA, _lista = pz_dane.wczytaj_pz(PZ_FOLDER)
        except Exception as e:                      # PZ jest dodatkiem — nie blokuje kroku 1
            print(f"  [PZ] Nie udalo sie wczytac PZ: {type(e).__name__}: {e}")
            _PZ_MAPA = {}
    return _PZ_MAPA


def sciezka_wyniku(output_dir, stem, suffix=''):
    """
    Docelowy plik wynikow przyrzadu. Z nazwa zlecenia, gdy przyrzad jest w PZ;
    inaczej dotychczasowe '<stem><suffix>_wynik.xlsx'.

    Gdy plik dostaje nazwe zlecenia, stary '<stem>_wynik.xlsx' tego samego zrodla
    (z wczesniejszego przebiegu bez PZ) jest usuwany — inaczej ten sam przyrzad
    lezalby w 'wyniki' dwa razy.
    """
    domyslna = Path(output_dir) / f"{stem}{suffix}_wynik.xlsx"
    if suffix:                      # czesc pliku (np. osobny arkusz) — bez zmian
        return domyslna
    import pz_dane
    serial = pz_dane.serial_z_nazwy_pliku(stem)
    zlecenie = pz_dane.zlecenie_przyrzadu(_mapa_pz(), serial)
    if not zlecenie:
        return domyslna
    nazwa = pz_dane.nazwa_pliku_opracowania(
        pz_dane.prefiks_z_szablonu(SZABLON_PROTOKOLU, zlecenie), serial)
    try:
        if domyslna.exists():
            domyslna.unlink()
            print(f"    → usunieto stary '{domyslna.name}' (zastapiony nazwa zlecenia)")
    except OSError:
        pass
    print(f"    → zlecenie {zlecenie} z PZ (nr {serial})")
    return Path(output_dir) / nazwa

# Zawezenie wsadu do wybranych nazw plikow (panel: lista z zaznaczaniem).
# Pusta lista = bierz wszystko z folderu, czyli zachowanie sprzed panelu.
WYBRANE_PLIKI  = _C.lista("ANL_PLIKI", [])

# Angielskie skroty miesiecy → numer. Uzywane do parsowania dat 'DD-MMM-YY'
# niezaleznie od locale systemu (tempmate zawsze zapisuje miesiac po angielsku,
# a strptime('%b') zawiodloby na np. polskiej lokalizacji).
_MONTHS_EN = {m: i for i, m in enumerate(
    ['jan', 'feb', 'mar', 'apr', 'may', 'jun',
     'jul', 'aug', 'sep', 'oct', 'nov', 'dec'], start=1)}
DEBUG = ('--debug' in sys.argv) or _C.flaga("ANL_DEBUG", False)

# Zebrane wyniki biezacego przebiegu (label, DataFrame) — do zestawienia zbiorczego.
_ZEBRANE = []

# Multi-language keyword patterns for column detection
TEMP_KW = re.compile(
    r'temp'                   # EN/DE/PL: temp(erature/eratur/eratura)
    r'|[°º]\s*c'             # °C unit in header
    r'|\[.{0,5}[Cc]\]'       # [°C], [ÂC], [*C] etc.
    r'|celsius'
    r'|wärme|ciepł'
    r'|[Tt]emperatur'        # DE: Temperatur
    r'|m\d+:.*°c'            # ALMEMO channel e.g. M04: °C
    r'|ntc',                  # NTC sensor
    re.I | re.UNICODE
)
HUM_KW = re.compile(
    r'wilgotn|wilg\b'        # PL: wilgotność / wilg wzgl
    r'|humid'                 # EN: humidity
    r'|feuchte|feucht'        # DE: Feuchtigkeit
    r'|\brh\b'                # RH (relative humidity)
    r'|%rh|%ww'              # units
    r'|%\s*h\b'              # %H, % H
    r'|hcrh'                  # ALMEMO humidity channel name
    r'|m\d+:.*%h',           # ALMEMO channel e.g. M14: %H
    re.I | re.UNICODE
)
TIME_KW = re.compile(
    r'\bczas\b'              # PL: czas (time)
    r'|data\s*/\s*godzina'   # PL: Data/Godzina (date/time combined)
    r'|\bdata\b'             # PL: data (date)
    r'|\bgodzina\b'          # PL: godzina (hour/time)
    r'|\btime\b'             # EN
    r'|\bdate\b'             # EN
    r'|datum'                 # DE
    r'|zeit\b'               # DE: Zeit
    r'|timestamp'
    r'|data\s+czas',         # PL: Data Czas
    re.I | re.UNICODE
)

# ─── UTILITIES ────────────────────────────────────────────────────────────────

def clean_num(val):
    """Convert to float. Handles comma decimals and '--' sentinel values."""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return None if pd.isna(val) else float(val)
    s = str(val).strip().replace(',', '.')
    if re.fullmatch(r'[-–—]+\.?[-–—]*', s):
        return None
    try:
        return float(s)
    except:
        return None

def parse_dt(val):
    """Parse datetime from various string formats or native pandas/datetime types."""
    if val is None:
        return None
    if isinstance(val, pd.Timestamp):
        return val if not pd.isna(val) else None
    if isinstance(val, datetime):
        return pd.Timestamp(val)
    s = str(val).strip()
    if not s or s.lower() in ('nan', 'nat', 'none', ''):
        return None
    # Try specific formats first (faster, more reliable)
    for fmt in (
        '%Y-%m-%d %H:%M:%S', '%Y-%m-%d %H:%M',
        '%d.%m.%Y %H:%M:%S', '%d.%m.%Y %H:%M',
        '%d-%m-%Y %H:%M:%S', '%d-%m-%Y %H:%M',
        '%d.%m.%y %H:%M:%S', '%d.%m.%y %H:%M',
        # Ukosniki: NAJPIERW europejskie DD/MM (jak w reszcie skryptu i jak zaklada
        # detect_dayfirst). Data '05/08/2026' to 5 sierpnia, nie 8 maja — wczesniej
        # wygrywal wariant amerykanski i dane ladowaly o kilka miesiecy obok.
        # Zapisy jednoznacznie amerykanskie (np. '12/25/2026') nie pasuja do %d/%m
        # (miesiac 25 nie istnieje), wiec spadaja nizej do %m/%d i nadal dzialaja.
        '%d/%m/%Y %H:%M:%S', '%d/%m/%Y %H:%M',
        '%d/%m/%y %H:%M:%S', '%d/%m/%y %H:%M',
        '%m/%d/%y %H:%M:%S', '%m/%d/%Y %H:%M:%S',
        '%Y-%m-%dT%H:%M:%S',
        # Date-only fallbacks
        '%Y-%m-%d', '%d.%m.%Y', '%d.%m.%y',
    ):
        try:
            return pd.Timestamp(datetime.strptime(s, fmt))
        except ValueError:
            pass
    try:
        return pd.to_datetime(s, dayfirst=True)
    except Exception:
        return None

def find_cols(columns, pattern):
    """Return column names matching keyword pattern."""
    return [c for c in columns if pattern.search(str(c))]

def col_has_time_component(series):
    """Return True if a column already has complete datetime values (not date-only)."""
    for val in series.dropna().head(10):
        if isinstance(val, (pd.Timestamp, datetime)):
            return True
        if re.search(r'\d{2}:\d{2}', str(val)):
            return True
    return False

def detect_dayfirst(series):
    """
    Detect whether dot/slash-separated dates are DD.MM.YY or MM.DD.YY.
    Scans the full column for any component > 12 (impossible month → must be day).
    Returns True = day-first (European/PL), False = month-first (US/HOBO).
    """
    pat = re.compile(r'^(\d{1,2})[./](\d{1,2})[./]')
    first_gt12 = False
    second_gt12 = False
    for val in series.dropna():
        m = pat.match(str(val).strip())
        if not m:
            continue
        first, second = int(m.group(1)), int(m.group(2))
        if first > 12:
            first_gt12 = True
        if second > 12:
            second_gt12 = True
        if first_gt12 or second_gt12:
            break  # Early exit once we have enough evidence
    if first_gt12:
        return True   # DD.MM — first part is day
    if second_gt12:
        return False  # MM.DD — second part is day
    return True  # Default: European day-first

def build_times(df, t_cols):
    """
    Build a datetime Series from detected time columns.
    Merges separate date + time columns only when the first column
    contains date-only values (not already complete datetimes).
    """
    if not t_cols:
        return pd.Series([None] * len(df))
    if len(t_cols) >= 2 and not col_has_time_component(df[t_cols[0]]):
        return pd.to_datetime(
            df[t_cols[0]].astype(str) + ' ' + df[t_cols[1]].astype(str),
            dayfirst=True, errors='coerce'
        )
    return df[t_cols[0]].apply(parse_dt)

# Kolumna czasu podana DWA razy: raz w UTC, raz w czasie lokalnym
# ('Timestamp (UTC+0)' obok 'Timestamp (Local)'). Do protokolu idzie czas
# LOKALNY — pomiar opisujemy zegarem laboratorium, a nie UTC.
_CZAS_LOKALNY_KW = re.compile(r'local|lokaln|czas\s*lokalny', re.I)
_CZAS_UTC_KW = re.compile(r'\butc\b|\bgmt\b', re.I)


def preferuj_czas_lokalny(t_cols):
    """
    Porzadkuje kolumny czasu tak, by pierwsza byla ta w czasie LOKALNYM.

    Gdy zadna nie jest opisana jako lokalna, kolejnosc zostaje bez zmian —
    dla plikow z jedna kolumna czasu nic sie nie dzieje.
    """
    lokalne = [c for c in t_cols if _CZAS_LOKALNY_KW.search(str(c))]
    if not lokalne:
        return list(t_cols)
    reszta = [c for c in t_cols if c not in lokalne]
    return lokalne + reszta


def znajdz_wiersz_naglowka(filepath, sep, enc, limit=40):
    """
    Numer wiersza z PRAWDZIWYM naglowkiem danych — dla plikow, ktore zaczynaja sie
    od bloku opisowego. Przyklad (logger KH30):

        Local Timezone is UTC +02:00:00;;;;;;;
        Device Name;First Timestamp (UTC+0);...
        KH30-03AA;15.09.2026 12:21:58;...
        ...
        ID;Imprecise time;...;Timestamp (Local);Temperature (°C);Humidity (%RH)
        0;Inactive;...;15.09.2026 14:21;26.179;47.949

    Szukamy wiersza, ktory ma NARAZ slowo czasu i slowo temperatury/wilgotnosci —
    blok opisowy takiego kompletu nie ma. Zwraca None, gdy nic nie pasuje.
    """
    try:
        with open(filepath, 'r', encoding=enc, errors='replace') as f:
            for i, linia in enumerate(f):
                if i >= limit:
                    break
                pola = [p.strip().strip('"') for p in linia.split(sep)]
                if len(pola) < 2:
                    continue
                ma_czas = any(TIME_KW.search(p) for p in pola)
                ma_wart = any(TEMP_KW.search(p) or HUM_KW.search(p) for p in pola)
                if ma_czas and ma_wart:
                    return i
    except Exception:
        pass
    return None


def read_csv_z_blokiem_opisowym(filepath):
    """
    Czyta CSV, w ktorym naglowek danych stoi NIZEJ niz pierwszy wiersz pliku.

    Uzywane jako OSTATNIA proba w parse_csv_generic — pliki, ktore czytaja sie
    normalnie, tu nie trafiaja. Zwraca DataFrame albo None.
    """
    for enc in ('utf-8-sig', 'utf-8', 'cp1250', 'latin-1'):
        for sep in (';', ',', '\t', '|'):
            wiersz = znajdz_wiersz_naglowka(filepath, sep, enc)
            if wiersz is None:
                continue
            try:
                df = pd.read_csv(filepath, sep=sep, encoding=enc, skiprows=wiersz,
                                 on_bad_lines='skip', index_col=False)
            except Exception:
                continue
            if len(df.columns) >= 2 and find_cols(df.columns, TIME_KW):
                print(f"    → naglowek danych w wierszu {wiersz + 1} "
                      f"(nad nim blok opisowy loggera)")
                return df
    return None


def pierwsza_kolumna_z_liczbami(df, cols):
    """
    Pierwsza z dopasowanych kolumn, ktora naprawde zawiera liczby.

    Slowo kluczowe potrafi zlapac kolumne statusu: logger KH30 ma obok
    'Temperature (°C)' takze 'Temperature Alert' z wartosciami 'Inactive'.
    Alfabetycznie/pozycyjnie pierwsza jest ta druga — i to ona trafiala do
    wyniku, przez co plik konczyl sie komunikatem 'brak prawidlowych danych'.

    Kolejnosc ma znaczenie: gdy pierwsza kolumna ma dane, zostaje wybrana —
    zachowanie plikow czytanych dotad poprawnie sie nie zmienia.
    """
    if not cols:
        return None
    for c in cols:
        if _licz_liczby(df, c) > 0:
            return c
    return cols[0]


def kolumny_czasu_z_datami(df, t_cols):
    """
    Odsiewa kolumny czasu, w ktorych nie da sie odczytac ani jednej daty.

    'Imprecise time' (wartosci 'Inactive'/'Active') pasuje do slowa 'time', a
    stoi przed prawdziwym znacznikiem czasu. Gdy ZADNA kolumna nie daje dat,
    zwracamy liste bez zmian — niech blad zglosi sie dalej, jak dotad.
    """
    z_datami = [c for c in t_cols
                if df[c].head(20).map(lambda v: parse_dt(v) is not None).any()]
    return z_datami or list(t_cols)


def read_csv_robust(filepath):
    """
    Try multiple separator + encoding combinations, return best DataFrame.

    index_col=False: wiersze danych bywaja zakonczone separatorem, ktorego nie ma w
    naglowku ('...;"15.5";"---";' — TFA Dostmann 30.3039.IT, zlecenie 265, plik 085153).
    Bez tego pandas robi z pierwszej kolumny (czasu) indeks i przesuwa reszte o jedna:
    w 'Timestamp' laduje temperatura, czasu nie ma i plik byl pomijany jako pusty.
    """
    best = None
    for enc in ('utf-8-sig', 'utf-8', 'cp1250', 'latin-1'):
        for sep in (';', ',', '\t', '|'):
            try:
                df = pd.read_csv(filepath, sep=sep, encoding=enc, on_bad_lines='skip',
                                 index_col=False)
                if len(df.columns) >= 2 and (best is None or len(df.columns) > len(best.columns)):
                    best = df
            except Exception:
                pass
        if best is not None and len(best.columns) >= 3:
            break
    return best

# Identyfikator przyrzadu w naglowku arkusza — najczestsze zapisy:
#   '1: 28:2C:02:40:30:A9'      (adres MAC, np. loggery Efento) -> '282C024030A9'
#   'Numer seryjny: 37025101', 'Nr fabryczny: ...', 'S/N: ...'
_RE_ID_MAC   = re.compile(r'\b((?:[0-9A-F]{2}:){5}[0-9A-F]{2})\b', re.I)
_RE_ID_ETYK  = re.compile(
    r'(?:numer\s+seryjny|nr\s*seryjny|nr\s*fabr\w*|serial\s*(?:no\.?|number)?|s/n)'
    r'\s*[:\-]\s*([A-Za-z0-9][A-Za-z0-9._/-]{2,})', re.I)


def _id_przyrzadu_z_arkusza(df_raw, max_wierszy=8):
    """
    Szuka identyfikatora przyrzadu w naglowku arkusza i zwraca go w postaci pasujacej
    do numeru z PZ (bez dwukropkow i spacji), albo None.

    Dzieki temu plik wynikowy nazywa sie numerem przyrzadu (jak przy innych loggerach),
    a nie nazwa raportu — inaczej nie da sie go dopasowac do PZ i tabela przyrzadow
    na Stronie 2 protokolu zostaje pusta.
    """
    try:
        naglowek = df_raw.head(max_wierszy).astype(str)
    except Exception:
        return None
    for _, wiersz in naglowek.iterrows():
        for komorka in wiersz:
            tekst = str(komorka).strip()
            if not tekst or tekst.lower() in ('nan', 'none'):
                continue
            m = _RE_ID_MAC.search(tekst)
            if m:
                return m.group(1).replace(':', '').upper()
            m = _RE_ID_ETYK.search(tekst)
            if m:
                return m.group(1).strip()
    return None


def _na_datetime_auto(seria):
    """
    Konwersja czasu z AUTOMATYCZNYM rozpoznaniem 'DD/MM' vs 'MM/DD'.

    Loggery zapisuja date w formacie lokalnym: '05/08/2026' to u nas 5 sierpnia, ale pandas
    domyslnie czyta to jako 8 maja — dane laduja wtedy o kilka miesiecy obok i nie da sie
    ich dopasowac do punktow pomiarowych.

    Kolejnosc rozstrzygania:
      1. gdy ktorys skladnik > 12, format jest jednoznaczny (pandas sam sobie radzi),
      2. gdy oba warianty sie parsuja — wybieramy ten o REGULARNIEJSZYCH odstepach:
         bledna interpretacja rozrywa ciag zapisow na kilkudziesieciodniowe przeskoki
         (np. 5 sie -> 4 sie to 3 min, ale 8 maj -> 8 kwi to 30 dni).
    """
    s = pd.Series(seria)
    if pd.api.types.is_datetime64_any_dtype(s):
        return pd.to_datetime(s, errors='coerce')

    warianty = {}
    # Kolejnosc ma znaczenie: przy remisie wygrywa pierwszy, a domyslnie chcemy
    # europejskie DD/MM (tak samo jak detect_dayfirst).
    for dayfirst in (True, False):
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                warianty[dayfirst] = pd.to_datetime(s, errors='coerce', dayfirst=dayfirst)
        except Exception:
            continue
    if not warianty:
        return pd.to_datetime(s, errors='coerce')

    def _ocena(k):
        """(liczba_bledow, nieregularnosc) — mniej = lepiej."""
        braki = int(k.isna().sum())
        czasy = k.dropna().sort_values()
        if len(czasy) < 3:
            return (braki, 0.0)
        odstepy = czasy.diff().dropna().dt.total_seconds()
        odstepy = odstepy[odstepy > 0]
        if odstepy.empty:
            return (braki, 0.0)
        mediana = odstepy.median()
        return (braki, (odstepy.max() / mediana) if mediana > 0 else 0.0)

    najlepszy = min(warianty, key=lambda df: _ocena(warianty[df]))
    return warianty[najlepszy]


# ─── WYGLAD ARKUSZA WYNIKOW ───────────────────────────────────────────────────
# Pliki wynikow oglada sie recznie (sprawdzenie, z czego powstal punkt protokolu),
# wiec maja wygladac jak tabela, a nie jak surowy zrzut: czas w calosci widoczny
# (bez '########'), naglowek wyrozniony i przyklejony przy przewijaniu.

FORMAT_CZASU = 'yyyy-mm-dd hh:mm:ss'
SZEROKOSC_CZASU = 21          # tyle miesci 'yyyy-mm-dd hh:mm:ss' z zapasem
SZEROKOSC_MIN = 14            # kolumny wartosci — naglowek '[°C]' ma sie zmiescic
# Naglowki w zestawieniu zbiorczym zawieraja nazwe pliku przyrzadu i bywaja bardzo
# dlugie. Powyzej tej szerokosci nie rozpychamy kolumny — naglowek sie zawija.
SZEROKOSC_MAX = 24

# Tlo naglowka zalezy od WIELKOSCI, ktora opisuje — w zestawieniu zbiorczym stoi
# obok siebie kilkanascie kolumn Temp/Wilg roznych przyrzadow i sam szary kolor
# niczego nie rozdziela.
KOLOR_NAGL_CZAS = 'D9D9D9'    # szary   — os czasu
KOLOR_NAGL_TEMP = 'FCE4D6'    # brzoskwiniowy — temperatura
KOLOR_NAGL_WILG = 'DDEBF7'    # blekitny — wilgotnosc
KOLOR_NAGL_INNE = 'E2EFDA'    # jasnozielony — pozostale wielkosci


def kolor_naglowka(tekst):
    """Tlo naglowka dobrane po jego tresci (dwujezycznie, jak reszta parserow)."""
    opis = str(tekst or '')
    if TIME_KW.search(opis):
        return KOLOR_NAGL_CZAS
    if HUM_KW.search(opis) or re.search(r'\bwilg', opis, re.I):
        return KOLOR_NAGL_WILG
    if TEMP_KW.search(opis):
        return KOLOR_NAGL_TEMP
    return KOLOR_NAGL_INNE


def sformatuj_arkusz_wynikow(ws, kolumna_czasu=1):
    """
    Nadaje arkuszowi wyglad tabeli: pogrubiony i wysrodkowany naglowek na szarym
    tle, ramki, wysrodkowane dane, szerokosci kolumn dobrane do tresci i czas
    pokazany w calosci.

    Zwraca liczbe sformatowanych kolumn.
    """
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    n_kol = ws.max_column
    n_wier = ws.max_row
    if not n_kol or not n_wier:
        return 0

    krawedz = Side(style='thin', color='B0B0B0')
    ramka = Border(left=krawedz, right=krawedz, top=krawedz, bottom=krawedz)
    srodek = Alignment(horizontal='center', vertical='center')

    for kol in range(1, n_kol + 1):
        komorka = ws.cell(row=1, column=kol)
        komorka.font = Font(bold=True)
        komorka.alignment = Alignment(horizontal='center', vertical='center',
                                      wrap_text=True)
        komorka.fill = PatternFill(fill_type='solid',
                                   fgColor=kolor_naglowka(komorka.value))
        komorka.border = ramka

        dlugosc = len(str(komorka.value or ''))
        szerokosc = (SZEROKOSC_CZASU if kol == kolumna_czasu
                     else min(max(SZEROKOSC_MIN, dlugosc + 2), SZEROKOSC_MAX))
        ws.column_dimensions[get_column_letter(kol)].width = szerokosc

    for wiersz in range(2, n_wier + 1):
        for kol in range(1, n_kol + 1):
            komorka = ws.cell(row=wiersz, column=kol)
            komorka.alignment = srodek
            komorka.border = ramka
            if kol == kolumna_czasu:
                komorka.number_format = FORMAT_CZASU

    ws.row_dimensions[1].height = 30
    ws.freeze_panes = 'A2'        # naglowek zostaje widoczny przy przewijaniu
    return n_kol


def _zapisz_z_formatem(df, sciezka):
    """Zapis DataFrame do .xlsx razem z formatowaniem tabeli."""
    with pd.ExcelWriter(sciezka, engine='openpyxl') as w:
        df.to_excel(w, index=False)
        arkusz = next(iter(w.sheets.values()))
        sformatuj_arkusz_wynikow(arkusz)


def save_result(times, temps, hums, source_name, output_dir, suffix=''):
    """Standardize and save output Excel file."""
    data = {'Czas': times, 'Temperatura [°C]': temps}
    has_hum = bool(hums) and any(h is not None for h in hums)
    if has_hum:
        data['Wilgotność [%RH]'] = hums

    df = pd.DataFrame(data)
    df['Czas'] = _na_datetime_auto(df['Czas'])
    df['Temperatura [°C]'] = pd.to_numeric(df['Temperatura [°C]'], errors='coerce')
    if has_hum:
        df['Wilgotność [%RH]'] = pd.to_numeric(df['Wilgotność [%RH]'], errors='coerce')

    df = df.dropna(subset=['Czas', 'Temperatura [°C]'])
    df = df.drop_duplicates(subset=['Czas']).sort_values('Czas').reset_index(drop=True)

    if df.empty:
        print(f"    ⚠  Brak prawidłowych danych — plik pominięty")
        return df

    stem = Path(source_name).stem
    out_path = sciezka_wyniku(output_dir, stem, suffix)
    _zapisz_z_formatem(df, out_path)
    _ZEBRANE.append((f"{stem}{suffix}", df))

    cols_desc = 'Czas + Temp' + (' + Wilg' if has_hum else ' (brak wilgotności)')
    print(f"    ✓  {len(df)} pomiarów  [{cols_desc}]  →  {out_path.name}")
    return df

# ─── FORMAT DETECTION ─────────────────────────────────────────────────────────

def sniff_format(filepath):
    """Detect file format from first 1 KB of raw content."""
    filepath = Path(filepath)
    ext = filepath.suffix.lower()

    try:
        with open(filepath, 'rb') as f:
            raw = f.read(1024)
    except Exception:
        raw = b''

    text = raw.decode('latin-1', errors='replace')

    if ext == '.pdf' or raw[:4] == b'%PDF':
        return 'pdf_logger'

    # Log z terminala (PuTTY) — czujniki Vaisala/PTU: linie 'data time ... T= .. RH= ..'
    if b'PuTTY log' in raw:
        return 'putty'

    # Eksport multimetru (np. 1586A: 'Record #,Time,Ch 001 (ADC),Ch 221 (ADC)') — to
    # wyjscia PRZETWORNIKOW (prad/napiecie), nie loger temperatury i wilgotnosci.
    if re.search(rb'Ch\s*\d{1,4}\s*\((?:ADC|VDC|mADC|mA)\)', raw, re.I):
        return 'multimetr_przetworniki'

    if b'[#I]Device Name' in raw or b'[#D]Measurements' in raw:
        return 'rotronic_hw4'

    if b'ALMEMO' in raw:
        return 'almemo'

    if ext == '.txt':
        # Comet/TFA text export (header: Nazwa:, Numer seryjny:, Start:, ...)
        if b'Numer seryjny' in raw or b'Nazwa:' in raw:
            return 'comet_txt'
        # Termostat xTHERM (log przez COM): naglowek zaczyna sie od 'czas odbioru'
        # i zawiera 2 czujniki temperatury (wewn. + zewn.) oraz wilgotnosc.
        if b'czas odbioru' in raw:
            return 'xtherm_com'
        return 'txt_generic'

    if ext == '.csv':
        # HOBO data logger
        if (b'LGR S/N' in raw or b'GMT+' in raw) and b'"Nr"' in raw:
            return 'hobo'
        # Aranet multi-sensor cloud logger
        if b'Aranet' in raw:
            return 'aranet'
        return 'csv_generic'

    if ext in ('.xls', '.xlsx'):
        return 'excel_inspect'

    return 'unknown'

# ─── FORMAT-SPECIFIC PARSERS ──────────────────────────────────────────────────

def parse_rotronic_hw4(filepath, output_dir):
    """Rotronic HW4 - INI-style text masquerading as .xls."""
    content = None
    for enc in ('utf-8', 'latin-1', 'cp1250'):
        try:
            with open(filepath, 'r', encoding=enc) as f:
                content = f.read()
            break
        except Exception:
            pass
    if content is None:
        raise ValueError("Cannot decode file")

    # Column headers from [#H] section
    m = re.search(r'\[#H\]Column Headers\r?\n(.+?)(?:\r?\n)', content)
    headers = [h.strip() for h in m.group(1).split('\t')] if m else []

    # Measurements from [#D] section
    m = re.search(r'\[#D\]Measurements\r?\n(.*)', content, re.DOTALL)
    if not m:
        raise ValueError("No [#D]Measurements section")

    rows = []
    for line in m.group(1).strip().split('\n'):
        parts = [p.strip() for p in line.strip().split('\t')]
        if len(parts) >= 3:
            rows.append(parts)
    if not rows:
        raise ValueError("No data rows in [#D] section")

    n_cols = max(len(r) for r in rows)
    while len(headers) < n_cols:
        headers.append(f'col{len(headers)}')
    df = pd.DataFrame(rows, columns=headers[:n_cols])

    # Combine Date + Time into single datetime
    if 'Date' in df.columns and 'Time' in df.columns:
        times = pd.to_datetime(df['Date'] + ' ' + df['Time'], dayfirst=True, errors='coerce')
    else:
        t_cols = find_cols(df.columns, TIME_KW)
        times = df[t_cols[0]].apply(parse_dt) if t_cols else pd.Series([None] * len(df))

    t_cols = find_cols(df.columns, TEMP_KW)
    h_cols = find_cols(df.columns, HUM_KW)

    if not t_cols:
        raise ValueError("No temperature column detected")

    temps = df[t_cols[0]].apply(clean_num)
    hums  = df[h_cols[0]].apply(clean_num).tolist() if h_cols else None

    save_result(times.tolist(), temps.tolist(), hums, filepath.name, output_dir)


def parse_almemo(filepath, output_dir):
    """ALMEMO - Excel with repeated metadata blocks; filter rows by datetime in col 0."""
    df_raw = pd.read_excel(filepath, header=None, engine='xlrd', engine_kwargs=_ek('xlrd'))

    # Find column mapping from DATE:/TIME: header rows
    header_rows = df_raw[df_raw.iloc[:, 0].astype(str).str.contains('DATE:', na=False)].index
    if len(header_rows) == 0:
        raise ValueError("No DATE: header found")

    hdr = df_raw.iloc[header_rows[0]]
    # Default: col2=Temp, col3=Humidity (ALMEMO standard layout)
    temp_idx = next(
        (i for i, v in enumerate(hdr) if pd.notna(v) and TEMP_KW.search(str(v))), 2
    )
    hum_idx = next(
        (i for i, v in enumerate(hdr) if pd.notna(v) and HUM_KW.search(str(v))), 3
    )

    times, temps, hums = [], [], []
    seen = set()

    for _, row in df_raw.iterrows():
        val0 = row.iloc[0]
        # Skip metadata/header rows
        if pd.isna(val0) or str(val0).strip().upper().startswith('DATE'):
            continue
        dt = parse_dt(val0)
        if dt is None:
            continue
        t = clean_num(row.iloc[temp_idx]) if len(row) > temp_idx else None
        if t is None:
            continue
        key = dt.isoformat()
        if key in seen:
            continue
        seen.add(key)
        h = clean_num(row.iloc[hum_idx]) if len(row) > hum_idx else None
        times.append(dt)
        temps.append(t)
        hums.append(h)

    save_result(times, temps, hums, filepath.name, output_dir)


def _wiersz_tabeli_tempmate(df_raw):
    """
    Indeks wiersza naglowka 'No. | Time | Temperature°C' w raporcie Tempmate M1 (.xls)
    albo None, gdy to nie ten format. Przed tabela sa metadane i blok 'Summary', w ktorym
    'Start Time ... Mean Kinetic Temperature' wyglada jak naglowek — szukamy wiersza 'No.'.
    """
    kol0 = df_raw.iloc[:, 0].astype(str).str.strip()
    if not kol0.eq('Device Information').any() or not kol0.eq('Summary').any():
        return None
    for i in kol0.index[kol0.str.lower().isin(('no.', 'no'))]:
        wiersz = ' '.join(str(v) for v in df_raw.loc[i] if pd.notna(v))
        if TIME_KW.search(wiersz) and TEMP_KW.search(wiersz):
            return i
    return None


def _parse_tempmate_sheet(df_raw, header_idx, filepath, output_dir, sheet_tag=''):
    """Raport Tempmate M1: nazwa wyniku z 'Serial Number', jak dla innych loggerow."""
    hdr  = df_raw.loc[header_idx]
    data = df_raw.loc[header_idx + 1:]
    data = data[data.iloc[:, 0].astype(str).str.strip().str.fullmatch(r'\d+(\.0)?')]

    t_idx    = next(i for i, v in enumerate(hdr) if pd.notna(v) and TIME_KW.search(str(v)))
    temp_idx = next(i for i, v in enumerate(hdr) if pd.notna(v) and TEMP_KW.search(str(v)))
    hum_idx  = next((i for i, v in enumerate(hdr) if pd.notna(v) and HUM_KW.search(str(v))), None)
    if re.search(r'°\s*F', str(hdr.iloc[temp_idx]), re.I):
        raise ValueError(f"temperatura w stopniach Fahrenheita ({hdr.iloc[temp_idx]})")

    times = data.iloc[:, t_idx].apply(parse_dt)
    temps = data.iloc[:, temp_idx].apply(clean_num)
    hums  = data.iloc[:, hum_idx].apply(clean_num).tolist() if hum_idx is not None else None

    # Zdarzenia zamiast pomiaru ('Low Voltage') i dziury w zapisie — logger tracil zasilanie;
    # operator musi to zobaczyc, zanim punkt protokolu wypadnie w takim miejscu.
    zdarzenia = data.iloc[:, t_idx][times.isna()].astype(str).str.strip().value_counts()
    for tekst, ile in zdarzenia.items():
        print(f"    ⚠  {ile} wierszy bez pomiaru: '{tekst}'")
    czasy = times.dropna()
    odstepy = czasy.diff()
    typowy = odstepy.mode()
    if len(typowy):
        for koniec, odstep in odstepy[odstepy > typowy.iloc[0] * 5].items():
            print(f"    ⚠  Dziura w zapisie: {czasy[koniec] - odstep} → {czasy[koniec]} ({odstep})")

    kol0 = df_raw.iloc[:, 0].astype(str).str.strip()
    wiersze_sn = kol0.index[kol0.str.lower() == 'serial number']
    serial = str(df_raw.loc[wiersze_sn[0]].iloc[1]).strip() if len(wiersze_sn) else ''
    if serial and serial.lower() != 'nan':
        save_result(times.tolist(), temps.tolist(), hums, serial, output_dir, '')
    else:
        save_result(times.tolist(), temps.tolist(), hums, filepath.name, output_dir, sheet_tag)


def _parse_elogvis_sheet(df_raw, filepath, output_dir, sheet_tag=''):
    """Core ElogVis parser given a raw DataFrame."""
    header_idx = None
    for i, row in df_raw.iterrows():
        row_str = ' '.join(str(v) for v in row if pd.notna(v))
        if 'Data/Godzina' in row_str:
            header_idx = i
            break
        # Fallback: row with 'id' + data/time keyword + temp/hum keyword
        if (re.search(r'\bid\b', row_str, re.I)
                and TIME_KW.search(row_str)
                and (TEMP_KW.search(row_str) or HUM_KW.search(row_str))):
            header_idx = i
            break

    if header_idx is None:
        raise ValueError("No Data/Godzina header found")

    hdr  = df_raw.iloc[header_idx]
    data = df_raw.iloc[header_idx + 1:].reset_index(drop=True)

    # Col 0 = row id, Col 1 = datetime
    times = data.iloc[:, 1].apply(parse_dt)

    temp_idx = next(
        (i for i, v in enumerate(hdr) if pd.notna(v) and TEMP_KW.search(str(v))), 2
    )
    hum_idx = next(
        (i for i, v in enumerate(hdr) if pd.notna(v) and HUM_KW.search(str(v))), None
    )

    temps = data.iloc[:, temp_idx].apply(clean_num)
    hums  = data.iloc[:, hum_idx].apply(clean_num).tolist() if hum_idx is not None else None

    save_result(times.tolist(), temps.tolist(), hums, filepath.name, output_dir, sheet_tag)


def _parse_comet_tfa_sheet(df_raw, filepath, output_dir, sheet_tag=''):
    """Core Comet/TFA parser given a raw DataFrame (all data in col 0 as packed string)."""
    pat = re.compile(
        r'^\d+\s+(\d{4}[-/]\d{2}[-/]\d{2})\s+(\d{2}:\d{2}:\d{2})\s+'
        r'([\d.,]+)\s+([\d.,]+)'
    )
    times, temps, hums = [], [], []
    for _, row in df_raw.iterrows():
        s = str(row.iloc[0]).strip()
        m = pat.match(s)
        if not m:
            continue
        dt = parse_dt(f"{m.group(1)} {m.group(2)}")
        t  = clean_num(m.group(3))
        h  = clean_num(m.group(4))
        if dt and t is not None:
            times.append(dt)
            temps.append(t)
            hums.append(h)

    if not times:
        raise ValueError("No Comet/TFA pattern rows found")

    save_result(times, temps, hums, filepath.name, output_dir, sheet_tag)


def parse_hobo(filepath, output_dir):
    """HOBO CSV - skip title row, detect columns by keyword."""
    df = None
    for enc in ('utf-8-sig', 'utf-8', 'cp1250', 'latin-1'):
        try:
            candidate = pd.read_csv(filepath, encoding=enc, skiprows=1, on_bad_lines='skip')
            if len(candidate.columns) >= 2:
                df = candidate
                break
        except Exception:
            pass
    if df is None:
        raise ValueError("Cannot read HOBO file")

    t_cols    = find_cols(df.columns, TIME_KW)
    temp_cols = find_cols(df.columns, TEMP_KW)
    hum_cols  = find_cols(df.columns, HUM_KW)

    if not t_cols or not temp_cols:
        raise ValueError(f"Could not identify time/temp columns. Found: {list(df.columns)}")

    dayfirst = detect_dayfirst(df[t_cols[0]].dropna())
    times = pd.to_datetime(df[t_cols[0]], dayfirst=dayfirst, errors='coerce')
    temps = df[temp_cols[0]].apply(clean_num)
    hums  = df[hum_cols[0]].apply(clean_num).tolist() if hum_cols else None

    save_result(times.tolist(), temps.tolist(), hums, filepath.name, output_dir)


def parse_aranet(filepath, output_dir):
    """
    Aranet multi-sensor CSV - one output file per sensor.
    Columns: Time | SENSOR_ID ... Temperature (°C) [SENSOR_ID] | ... Humidity (%) [SENSOR_ID]
    """
    df = None
    for enc in ('utf-8-sig', 'utf-8', 'latin-1'):
        try:
            df = pd.read_csv(filepath, encoding=enc, on_bad_lines='skip')
            break
        except Exception:
            pass
    if df is None:
        raise ValueError("Cannot read Aranet file")

    time_col  = df.columns[0]
    temp_cols = find_cols(df.columns, TEMP_KW)
    hum_cols  = find_cols(df.columns, HUM_KW)

    if not temp_cols:
        raise ValueError("No temperature columns found in Aranet file")

    # Extract unique sensor IDs from column bracket suffixes: [...Temperature... [SENSOR_ID]]
    sensor_ids = []
    for col in temp_cols:
        m = re.search(r'\[([^\]]+)\]$', col)
        if m:
            sid = m.group(1)
            if sid not in sensor_ids:
                sensor_ids.append(sid)

    if not sensor_ids:
        # No sensor IDs in brackets — treat all temp cols as one combined sensor
        sensor_ids = [None]

    for sid in sensor_ids:
        if sid:
            tc_list = [c for c in temp_cols if c.endswith(f'[{sid}]')]
            hc_list = [c for c in hum_cols  if c.endswith(f'[{sid}]')]
            tag = f'_{sid}'
        else:
            tc_list = temp_cols
            hc_list = hum_cols
            tag = ''

        if not tc_list:
            continue

        times, temps, hums = [], [], []
        for _, row in df.iterrows():
            dt = parse_dt(row[time_col])
            if dt is None:
                continue
            t = clean_num(row[tc_list[0]])
            if t is None:
                continue
            h = clean_num(row[hc_list[0]]) if hc_list else None
            times.append(dt)
            temps.append(t)
            hums.append(h)

        if not times:
            print(f"    ⚠  Sensor {sid}: brak danych")
            continue

        save_result(times, temps, hums, filepath.name, output_dir, tag)


def parse_csv_generic(filepath, output_dir):
    """Generic CSV - smart separator/encoding detection + keyword column mapping."""
    df = read_csv_robust(filepath)
    if df is None:
        raise ValueError("Cannot parse CSV file with any separator/encoding")

    if not find_cols(df.columns, TIME_KW):
        # Ostatnia proba: plik zaczyna sie od bloku opisowego loggera, a naglowek
        # danych stoi nizej. Pliki czytane dotad poprawnie tu nie trafiaja.
        df_nizej = read_csv_z_blokiem_opisowym(filepath)
        if df_nizej is not None:
            df = df_nizej

    zapisz_tabele_tekstowa(df, filepath.name, output_dir)


def zapisz_tabele_tekstowa(df, source_name, output_dir, suffix=''):
    """
    Tabela z naglowkiem (czas / temperatura / wilgotnosc) -> plik wynikow.

    Wspolne dla CSV i dla CSV spakowanego w jednej kolumnie Excela: kolumny
    rozpoznawane slowami kluczowymi, z pozycyjnym zapasem dla temperatury.
    """
    t_cols    = find_cols(df.columns, TIME_KW)
    temp_cols = find_cols(df.columns, TEMP_KW)
    hum_cols  = find_cols(df.columns, HUM_KW)
    if not t_cols:
        raise ValueError(
            f"No time column detected. Available columns: {list(df.columns)}"
        )
    # Gdy czas podany jest i w UTC, i lokalnie — bierzemy LOKALNY.
    t_cols = preferuj_czas_lokalny(kolumny_czasu_z_datami(df, t_cols))
    times = build_times(df, t_cols)

    # Fallback for temperature/humidity: use numeric columns after the time columns
    if not temp_cols:
        last_t_pos = max(df.columns.get_loc(c) for c in t_cols) if t_cols else -1
        numeric_cols = [
            c for c in df.columns
            if df.columns.get_loc(c) > last_t_pos
            and pd.to_numeric(df[c], errors='coerce').notna().sum() > len(df) * 0.4
        ]
        if not numeric_cols:
            raise ValueError(
                f"No temperature column detected. Columns: {list(df.columns)}"
            )
        temp_cols = [numeric_cols[0]]
        if len(numeric_cols) >= 2:
            hum_cols = [numeric_cols[1]]
        print(f"    ⚠  Brak słów kluczowych temp/wilg — użyto kolumn pozycyjnych: "
              f"T={temp_cols}, RH={hum_cols or '—'}")

    # Sposrod kolumn dopasowanych slowem bierzemy pierwsza, ktora ma liczby —
    # slowo 'Temperature' lapie tez kolumne statusu ('Temperature Alert').
    temp_col = pierwsza_kolumna_z_liczbami(df, temp_cols)
    hum_col  = pierwsza_kolumna_z_liczbami(df, hum_cols)

    temps = df[temp_col].apply(clean_num)
    hums  = df[hum_col].apply(clean_num).tolist() if hum_col else None

    save_result(times.tolist(), temps.tolist(), hums, source_name, output_dir, suffix)


# Excel, w ktorym kazdy wiersz CSV lezy w JEDNEJ komorce kolumny A — eksport
# Milesight EM320-TH ('Historical Data'):
#   'Time,Temp/℃,RH/%'
#   '2026-11-11 09:35:11,26.7,31'      (najnowszy zapis na gorze)
_SEPARATORY_SPAKOWANE = (';', '\t', '|', ',')


def rozpakuj_csv_z_kolumny(df_raw, max_wierszy_naglowka=40, min_wierszy=3):
    """
    Rozkłada CSV wpisany w jedna kolumne arkusza na tabele z naglowkiem.

    Zwraca DataFrame albo None, gdy arkusz tak nie wyglada: dane poza kolumna A,
    brak naglowka z czasem i temperatura/wilgotnoscia albo wiersze danych o innej
    liczbie pol niz naglowek. Separator ',' sprawdzany jako ostatni — przy ';'
    przecinek bywa znakiem dziesietnym.
    """
    if df_raw is None or df_raw.empty:
        return None
    if df_raw.shape[1] > 1 and df_raw.iloc[:, 1:].notna().any().any():
        return None
    kol = [str(v).strip() for v in df_raw.iloc[:, 0].tolist()
           if pd.notna(v) and str(v).strip()]
    naglowek_idx = next(
        (i for i, s in enumerate(kol[:max_wierszy_naglowka])
         if TIME_KW.search(s) and (TEMP_KW.search(s) or HUM_KW.search(s))), None)
    if naglowek_idx is None:
        return None
    for sep in _SEPARATORY_SPAKOWANE:
        naglowek = [p.strip() for p in kol[naglowek_idx].split(sep)]
        if len(naglowek) < 2:
            continue
        wiersze = [[p.strip() for p in s.split(sep)] for s in kol[naglowek_idx + 1:]]
        pasujace = [w for w in wiersze if len(w) == len(naglowek)]
        if len(pasujace) < min_wierszy or len(pasujace) * 2 < len(wiersze):
            continue
        return pd.DataFrame(pasujace, columns=naglowek)
    return None


def _sama_data(v):
    """Data bez godziny (datetime o polnocy, date albo tekst 'RRRR-MM-DD')."""
    if isinstance(v, (datetime, pd.Timestamp)):
        return v.hour == 0 and v.minute == 0 and v.second == 0
    if isinstance(v, date):
        return True
    return bool(re.fullmatch(r'\d{4}-\d{2}-\d{2}|\d{1,2}[./-]\d{1,2}[./-]\d{2,4}', str(v).strip()))


def _sama_godzina(v):
    if isinstance(v, dtime):
        return True
    return bool(re.fullmatch(r'\d{1,2}:\d{2}(?::\d{2})?', str(v).strip()))


def _nazwy_ze_spakowanego_naglowka(tekst):
    """'Time,Temp/℃,RH/%' w jednej komorce -> ['Time', 'Temp/℃', 'RH/%'] albo None."""
    for sep in _SEPARATORY_SPAKOWANE:
        czesci = [p.strip() for p in str(tekst).split(sep)]
        if len(czesci) >= 2 and TIME_KW.search(czesci[0]) and all(czesci):
            return czesci
    return None


def scal_rozdzielona_date_i_godzine(df, probka=20):
    """
    Wyrownuje naglowek eksportu Milesight rozbitego recznie 'Tekstem jako kolumny'.

    Spotykane warianty (dane zawsze: data | godzina | T | RH, bo spacja w
    '2026-11-17 12:37:47' tez dzieli komorke):
      * naglowek rozbity: 'Time | Temp | RH | (pusto)' — o kolumne za waski,
      * naglowek NIE rozbity: 'Time,Temp/℃,RH/%' w A1, reszta pusta.
    Bez korekty temperatura byla czytana z kolumny godziny i plik konczyl sie
    'Brak prawidlowych danych'.

    Gdy rozbite sa tylko dane, a czas jest w jednej komorce, wystarczy nadac
    kolumnom nazwy ze spakowanego naglowka.

    Zwraca DataFrame z czasem w pierwszej kolumnie i naglowkami nad swoimi
    danymi — albo df bez zmian, gdy arkusz tak nie wyglada.
    """
    if df.shape[1] < 2:
        return df
    kolumny = list(df.columns)
    if _licz_liczby(df, kolumny[-1]) == 0:
        return df
    puste = [str(c).startswith('Unnamed') for c in kolumny]
    nazwy = _nazwy_ze_spakowanego_naglowka(kolumny[0]) if all(puste[1:]) else None
    spakowany = nazwy is not None
    if not spakowany:
        if not puste[-1] or any(puste[:-1]):
            return df
        nazwy = kolumny[:-1]
    if not nazwy or not TIME_KW.search(str(nazwy[0])) or len(set(map(str, nazwy))) < len(nazwy):
        return df

    if spakowany and len(nazwy) == len(kolumny):
        print(f"      ⚠  Naglowek w jednej komorce ('{kolumny[0]}') — rozdzielono nazwy kolumn")
        return df.set_axis(nazwy, axis=1)

    if len(nazwy) != len(kolumny) - 1 or TIME_KW.search(str(nazwy[1])):
        return df
    c0, c1 = kolumny[0], kolumny[1]
    para = df[[c0, c1]].dropna().head(probka)
    if para.empty or not (para[c0].map(_sama_data).all() and para[c1].map(_sama_godzina).all()):
        return df

    def _tekst_daty(v):
        if isinstance(v, (datetime, pd.Timestamp, date)):
            return v.strftime('%Y-%m-%d')
        return str(v).strip()

    czas = [parse_dt(f"{_tekst_daty(d)} {g}") if pd.notna(d) and pd.notna(g) else None
            for d, g in zip(df[c0], df[c1])]
    nowy = pd.DataFrame({nazwy[0]: czas})
    for i in range(1, len(nazwy)):
        nowy[nazwy[i]] = df.iloc[:, i + 1].values
    print(f"      ⚠  Data i godzina w osobnych kolumnach, naglowek przesuniety o kolumne "
          f"— scalono czas i wyrownano naglowki")
    return nowy


def bloki_przyrzadow_obok_siebie(kolumny):
    """
    Kilka przyrzadow OBOK SIEBIE na jednym arkuszu — raport Efento 'Wzorcowanie
    rejestratorow' (arkusz '1 - 2'):

        1: 28:2C:02:40:72:92 |                  | | 2: 28:2C:02:40:E1:E8 |
        Czas pomiaru         | Temperatura [°C] | | Czas pomiaru         | Temperatura [°C]

    Zwraca zakresy kolumn [(od, do), ...] — po jednym na przyrzad — albo [] gdy to
    zwykla tabela jednego przyrzadu. Nowy blok zaczyna kolumna czasu stojaca ZA
    kolumna wartosci; kilka kolumn czasu tuz obok siebie (data + godzina, UTC +
    czas lokalny) to wciaz jeden przyrzad.
    """
    nazwy = ['' if str(k).startswith('Unnamed') else str(k) for k in kolumny]
    bloki, od, ma_wartosc = [], None, False
    for i, nazwa in enumerate(nazwy):
        if TIME_KW.search(nazwa):
            if od is None:
                od = i
            elif ma_wartosc:
                bloki.append((od, i))
                od, ma_wartosc = i, False
        elif od is not None and (TEMP_KW.search(nazwa) or HUM_KW.search(nazwa)):
            ma_wartosc = True
    if od is not None and ma_wartosc:
        bloki.append((od, len(nazwy)))
    return bloki if len(bloki) >= 2 else []


_RE_NUMER_W_KANALE = re.compile(r'^\s*([A-Za-z0-9][A-Za-z0-9/_.:-]{3,})\s+(.+?)\s*$')


def kanaly_wg_numerow_przyrzadow(kolumny):
    """
    Kilka sond w JEDNEJ tabeli ze wspolna kolumna czasu, numer sondy na poczatku
    naglowka kanalu — Comet Multilogger (COMET Vision, arkusz 'Measured_Values'):

        Data i czas | 24830439 RH % | 24830441 RH % | ... | 24830439 T °C | ...

    Zwraca {numer: [kolumny tej sondy]} (kolejnosc jak w pliku) albo {} gdy w tabeli
    jest jeden przyrzad. Kazda sonda musi miec kanal temperatury.
    """
    grupy = {}
    for k in kolumny:
        nazwa = str(k)
        if TIME_KW.search(nazwa):
            continue
        m = _RE_NUMER_W_KANALE.match(nazwa)
        if not m or not any(ch.isdigit() for ch in m.group(1)):
            continue
        reszta = m.group(2)
        if TEMP_KW.search(reszta) or HUM_KW.search(reszta) or re.match(r'T\b', reszta):
            grupy.setdefault(m.group(1), []).append(k)
    if len(grupy) < 2:
        return {}
    for numer, kol in grupy.items():
        if not any(TEMP_KW.search(_RE_NUMER_W_KANALE.match(str(c)).group(2)) for c in kol):
            return {}
    return grupy


def _litera_kolumny(i):
    """0 -> 'A', 25 -> 'Z', 26 -> 'AA' (do komunikatow w logu)."""
    litery = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        litery = chr(65 + r) + litery
    return litery


def _zapisz_tabele_przyrzadu(df, id_dev, filepath, output_dir, tag, sheet):
    """
    Tabela JEDNEGO przyrzadu (naglowek juz jako nazwy kolumn) -> plik wynikow.

    Plik nazywa sie numerem przyrzadu z arkusza (id_dev), gdy go znaleziono —
    inaczej '<raport><tag>'.
    """
    df = scal_rozdzielona_date_i_godzine(df)
    t_cols    = find_cols(df.columns, TIME_KW)
    temp_cols = find_cols(df.columns, TEMP_KW)
    hum_cols  = find_cols(df.columns, HUM_KW)

    if not t_cols:
        print(f"      ✗ Brak kolumny czasu w arkuszu '{sheet}'")
        return

    times = build_times(df, t_cols)

    if not temp_cols:
        # Positional fallback
        last_t_pos = max(df.columns.get_loc(c) for c in t_cols) if t_cols else -1
        numeric_cols = [
            c for c in df.columns
            if df.columns.get_loc(c) > last_t_pos
            and pd.to_numeric(df[c], errors='coerce').notna().sum() > len(df) * 0.4
        ]
        if not numeric_cols:
            print(f"      ✗ Brak kolumny temperatury w arkuszu '{sheet}'")
            return
        temp_cols = [numeric_cols[0]]
        if len(numeric_cols) >= 2:
            hum_cols = [numeric_cols[1]]
        print(f"      ⚠  Kolumny pozycyjne: T={temp_cols}, RH={hum_cols or '—'}")

    temps = df[temp_cols[0]].apply(clean_num)
    hums  = df[hum_cols[0]].apply(clean_num).tolist() if hum_cols else None
    if id_dev:
        print(f"      → identyfikator przyrzadu z arkusza: {id_dev}")
        save_result(times.tolist(), temps.tolist(), hums, id_dev, output_dir, '')
    else:
        save_result(times.tolist(), temps.tolist(), hums, filepath.name, output_dir, tag)


def parse_excel_inspect(filepath, output_dir):
    """Excel file: auto-detect sub-format per sheet."""
    ext    = filepath.suffix.lower()
    engine = 'openpyxl' if ext == '.xlsx' else 'xlrd'

    try:
        xl = pd.ExcelFile(filepath, engine=engine, engine_kwargs=_ek(engine))
    except Exception as e:
        raise ValueError(f"Cannot open Excel: {e}")

    multi = len(xl.sheet_names) > 1

    for sheet in xl.sheet_names:
        tag = f'_{sheet}' if multi else ''
        print(f"    sheet: '{sheet}'")

        try:
            df_raw = pd.read_excel(filepath, header=None, engine=engine, sheet_name=sheet,
                                   engine_kwargs=_ek(engine))
        except Exception as e:
            print(f"      ✗ Nie można odczytać arkusza: {e}")
            continue

        # Pusty arkusz (np. 'Graph' z samym wykresem): nie ma czego czytac
        if df_raw.empty:
            print(f"      → pusty arkusz — pomijam")
            continue

        full_text = df_raw.to_string()

        # ── ALMEMO (Excel with repeated metadata blocks) ─────────────────────
        has_almemo = 'ALMEMO' in full_text
        has_date_hdr = df_raw.iloc[:, 0].astype(str).str.contains('DATE:', na=False).any()
        if has_almemo and has_date_hdr:
            print(f"      → ALMEMO format")
            try:
                parse_almemo(filepath, output_dir)
                return  # One ALMEMO file = one output, no more sheets to process
            except Exception as e:
                print(f"      ✗ ALMEMO parse error: {e}")
                if DEBUG:
                    traceback.print_exc()

        # ── ElogVis (Polish logger) ──────────────────────────────────────────
        if 'Data/Godzina' in full_text:
            print(f"      → ElogVis PL format")
            try:
                _parse_elogvis_sheet(df_raw, filepath, output_dir, tag)
                continue
            except Exception as e:
                print(f"      ✗ ElogVis parse error: {e}")
                if DEBUG:
                    traceback.print_exc()

        # ── Comet / TFA (single-column packed strings) ──────────────────────
        comet_re = re.compile(r'^\d{3,4}\s+\d{4}[-/]\d{2}[-/]\d{2}\s+\d{2}:\d{2}:\d{2}')
        sample   = df_raw.iloc[:, 0].dropna().astype(str)
        if sample.str.match(comet_re).sum() > 3:
            print(f"      → Comet/TFA packed format")
            try:
                _parse_comet_tfa_sheet(df_raw, filepath, output_dir, tag)
                continue
            except Exception as e:
                print(f"      ✗ Comet/TFA parse error: {e}")
                if DEBUG:
                    traceback.print_exc()

        # ── CSV spakowany w kolumnie A (Milesight 'Historical Data') ────────
        df_csv = rozpakuj_csv_z_kolumny(df_raw)
        if df_csv is not None:
            print(f"      → CSV w jednej kolumnie arkusza "
                  f"({len(df_csv)} wierszy, kolumny: {', '.join(map(str, df_csv.columns))})")
            try:
                zapisz_tabele_tekstowa(df_csv, filepath.name, output_dir, tag)
                continue
            except Exception as e:
                print(f"      ✗ CSV w kolumnie — blad: {e}")
                if DEBUG:
                    traceback.print_exc()

        # ── Tempmate M1 (metadane + 'Summary' przed tabela) ─────────────────
        tempmate_idx = _wiersz_tabeli_tempmate(df_raw)
        if tempmate_idx is not None:
            print(f"      → Tempmate M1 (header @ row {tempmate_idx})")
            try:
                _parse_tempmate_sheet(df_raw, tempmate_idx, filepath, output_dir, tag)
            except Exception as e:
                print(f"      ✗ Tempmate parse error: {e}")
                if DEBUG:
                    traceback.print_exc()
            continue

        # ── Generic tabular Excel — search for a proper header row ──────────
        header_idx = None
        for i, row in df_raw.iterrows():
            row_str = ' '.join(str(v) for v in row if pd.notna(v))
            if TIME_KW.search(row_str) and (TEMP_KW.search(row_str) or HUM_KW.search(row_str)):
                header_idx = i
                break

        if header_idx is not None:
            print(f"      → Generic tabular Excel (header @ row {header_idx})")
            try:
                df = pd.read_excel(
                    filepath, header=int(header_idx), engine=engine, sheet_name=sheet,
                    engine_kwargs=_ek(engine)
                )
                bloki = bloki_przyrzadow_obok_siebie(df.columns)
                if bloki:
                    print(f"      → {len(bloki)} przyrzady obok siebie na arkuszu "
                          f"— kazdy do osobnego pliku")
                    uzyte = set()
                    for nr, (od, do) in enumerate(bloki, start=1):
                        czesc = df.iloc[:, od:do].dropna(axis=1, how='all').dropna(how='all')
                        # Numer przyrzadu nad JEGO blokiem ('2: 28:2C:02:40:E1:E8' w D1),
                        # a nie pierwszy z arkusza — inaczej wszystkie dostalyby ten sam.
                        _id_dev = _id_przyrzadu_z_arkusza(df_raw.iloc[:int(header_idx), od:do])
                        if _id_dev in uzyte:
                            _id_dev = None
                        uzyte.add(_id_dev)
                        ost = df.columns.get_loc(czesc.columns[-1]) if len(czesc.columns) else do - 1
                        print(f"      · przyrzad {nr}: kolumny {_litera_kolumny(od)}–"
                              f"{_litera_kolumny(ost)}")
                        _zapisz_tabele_przyrzadu(czesc, _id_dev, filepath, output_dir,
                                                 f"{tag}_{nr}", sheet)
                    continue
                sondy = kanaly_wg_numerow_przyrzadow(df.columns)
                if sondy:
                    t_kol = find_cols(df.columns, TIME_KW)
                    print(f"      → {len(sondy)} sondy w jednej tabeli (numer w naglowku "
                          f"kanalu): {', '.join(sondy)} — kazda do osobnego pliku")
                    for numer, kol in sondy.items():
                        _zapisz_tabele_przyrzadu(df[t_kol + kol], numer, filepath,
                                                 output_dir, f"{tag}_{numer}", sheet)
                    continue
                # Gdy w naglowku arkusza jest numer przyrzadu (np. adres MAC loggera
                # Efento), nazywamy nim plik wynikowy — tak jak dla innych loggerow.
                # Bez tego nazwa to '<raport>_<arkusz>' i nie da sie dopasowac do PZ.
                _zapisz_tabele_przyrzadu(df, _id_przyrzadu_z_arkusza(df_raw), filepath,
                                         output_dir, tag, sheet)
                continue
            except Exception as e:
                print(f"      ✗ Generic Excel parse error: {e}")
                if DEBUG:
                    traceback.print_exc()

        print(f"      ✗ Nierozpoznany format arkusza '{sheet}' — pomijam")

def parse_comet_txt(filepath, output_dir):
    """
    Comet/TFA text export (.txt) — two sub-formats after a metadata header block:

    Format A  (tab-separated):
      1\\t20.02.2026\\t11:16:00\\t24.08\\t44.14
      2\\t20.02.2026\\t11:17:00\\t24.17\\t41.81

    Format B  (space-padded):
      0001      20.02.2026    11:15:15           23.91     42.63
      0002      20.02.2026    11:16:15           24.08     39.40

    Both share the same regex — flexible whitespace between fields.
    Date is always DD.MM.YYYY (European), time HH:MM:SS.
    """
    content = None
    for enc in ('utf-8', 'utf-8-sig', 'cp1250', 'latin-1'):
        try:
            with open(filepath, 'r', encoding=enc) as f:
                content = f.read()
            break
        except Exception:
            pass
    if content is None:
        raise ValueError("Cannot decode .txt file")

    # Flexible pattern — handles both date formats:
    #   DD.MM.YYYY  (e.g. 20.02.2026)
    #   YYYY-MM-DD  (e.g. 2026-06-24)
    pat = re.compile(
        r'^\d+[\s\t]+(\d{2}\.\d{2}\.\d{4}|\d{4}-\d{2}-\d{2})[\s\t]+(\d{2}:\d{2}:\d{2})[\s\t]+'
        r'([\d.,]+)(?:[\s\t]+([\d.,]+))?',
        re.MULTILINE
    )

    times, temps, hums = [], [], []
    for m in pat.finditer(content):
        dt = parse_dt(f"{m.group(1)} {m.group(2)}")
        t  = clean_num(m.group(3))
        h  = clean_num(m.group(4)) if m.group(4) else None
        if dt and t is not None:
            times.append(dt)
            temps.append(t)
            hums.append(h)

    if not times:
        raise ValueError("No data rows found in .txt file")

    save_result(times, temps, hums, filepath.name, output_dir)


# Jednostki rozpoznawane w kolumnie obok wartosci ('ChN_Unit') — to one, a nie
# nazwa kolumny, mowia jaka wielkosc stoi w kolumnie poprzedniej.
JEDN_TEMP = re.compile(r'^(?:deg(?:ree)?s?\s*c|[°º]\s*c|℃|grad\s*c|c)$', re.I)
JEDN_TEMP_F = re.compile(r'^(?:deg(?:ree)?s?\s*f|[°º]\s*f|℉)$', re.I)
JEDN_WILG = re.compile(r'^(?:%\s*r\.?h\.?|r\.?h\.?\s*%|%\s*h|%)$', re.I)


def _licz_liczby(df, kolumna):
    """Ile wartosci w kolumnie da sie odczytac jako liczbe (z przecinkiem tez)."""
    return int(pd.to_numeric(
        df[kolumna].map(lambda v: str(v).replace(',', '.')), errors='coerce'
    ).notna().sum())


def _dominujaca_jednostka(seria):
    """
    Jednostka kolumny — o ile kolumna JEST kolumna jednostki: ten sam krotki,
    nieliczbowy napis w co najmniej 80% wierszy. Inaczej None.
    """
    from collections import Counter
    wartosci = [str(v).strip() for v in seria.dropna()]
    wartosci = [v for v in wartosci if v and v.lower() != 'nan']
    if len(wartosci) < 3:
        return None
    napis, ile = Counter(wartosci).most_common(1)[0]
    if ile < 0.8 * len(wartosci) or len(napis) > 12:
        return None
    return None if clean_num(napis) is not None else napis


def _kolumny_wg_jednostek(df):
    """
    Uklad 'wartosc + jednostka obok'. Logger zapisuje kanaly ogolnie, wiec nazwa
    kolumny nie mowi nic o wielkosci — mowi ja dopiero TRESC kolumny jednostki:

        Ch1_Value   Ch1_Unit   Ch2_Value   Ch2_unit   Ch3_Value   Ch3_unit
          000046,9      %RH      000024,5   DEGREE C   001005,0      hpa

    Zwraca {'temp': kolumna, 'wilg': kolumna} — tylko role rozpoznane.
    Cisnienie ('hpa') zostaje pominiete: protokol go nie uzywa.

    Stopnie Fahrenheita rozpoznajemy po to, by ich NIE wziac za Celsjusze —
    taki kanal pomijamy z ostrzezeniem zamiast cicho przepisac zla wartosc.
    """
    role = {}
    kolumny = list(df.columns)
    for i, kol in enumerate(kolumny):
        if i == 0:
            continue                       # kolumna jednostki ma cos po lewej
        jedn = _dominujaca_jednostka(df[kol])
        if not jedn:
            continue
        kol_wart = kolumny[i - 1]
        if _licz_liczby(df, kol_wart) == 0:
            continue                       # obok nie ma liczb — to nie ta para
        if JEDN_TEMP_F.fullmatch(jedn):
            print(f"    ⚠  Kanal '{kol_wart}' w stopniach Fahrenheita "
                  f"({jedn}) — pomijam")
        elif JEDN_TEMP.fullmatch(jedn):
            role.setdefault('temp', kol_wart)
        elif JEDN_WILG.fullmatch(jedn):
            role.setdefault('wilg', kol_wart)
    return role


def _best_numeric_col(df, cols):
    """
    Spośród podanych kolumn zwróć (nazwa, liczba_wartości) tej z największą liczbą
    prawidłowych wartości liczbowych. Komórki 'NAN'/puste się nie liczą.
    Pozwala wybrać kolumnę z realnymi danymi, gdy część kandydatów jest pusta
    (np. EMC_currTemp=NAN → wybierze EMC_analogTemp).
    """
    best, best_count = None, 0
    for c in cols:
        cnt = _licz_liczby(df, c)
        if cnt > best_count:
            best, best_count = c, cnt
    return best, best_count


def parse_txt_generic(filepath, output_dir):
    """
    Generyczny .txt z separatorem (np. log termostatu xTHERM przez COM:
    nagłówek 'czas odbioru;...;EMC_currTemp;EMC_analogTemp;EMC_humidity;...').

    Wykrywa kolumny czasu/temperatury/wilgotności po słowach kluczowych, a wśród
    kandydatów temp/wilg wybiera tę z REALNYMI danymi (pomija puste/NAN — np. gdy
    EMC_currTemp=NAN, użyje EMC_analogTemp; gdy wilgotność same NAN — pomija ją).

    Gdy ani słowa kluczowe, ani pozycja niczego nie dają, zostaje jeszcze układ
    'wartość + jednostka obok' (`Ch1_Value | Ch1_Unit | Ch2_Value | ...`) —
    tam rolę kolumny określa treść sąsiedniej kolumny jednostki.
    """
    df = read_csv_robust(filepath)
    if df is None:
        raise ValueError("Cannot parse .txt file with any separator/encoding")

    t_cols    = find_cols(df.columns, TIME_KW)
    temp_cols = find_cols(df.columns, TEMP_KW)
    hum_cols  = find_cols(df.columns, HUM_KW)

    if not t_cols:
        raise ValueError(f"No time column detected. Columns: {list(df.columns)}")
    times = build_times(df, t_cols)

    # Temperatura: kolumna z najlepszym pokryciem danych spośród dopasowanych słowem.
    temp_col, tcount = _best_numeric_col(df, temp_cols)
    if temp_col is None or tcount == 0:
        # Fallback pozycyjny: pierwsza kolumna liczbowa po kolumnach czasu.
        last_t_pos = max(df.columns.get_loc(c) for c in t_cols)
        numeric_cols = [
            c for c in df.columns
            if df.columns.get_loc(c) > last_t_pos
            and pd.to_numeric(df[c], errors='coerce').notna().sum() > len(df) * 0.4
        ]
        if not numeric_cols:
            # Ostatnia proba: uklad 'wartosc + jednostka obok' (kanaly nazwane
            # ogolnie, np. 'Ch1_Value | Ch1_Unit'). Wchodzi dopiero tutaj, zeby
            # niczego nie zmieniac plikom, ktore rozpoznaja sie po nazwach.
            wg_jedn = _kolumny_wg_jednostek(df)
            if wg_jedn.get('temp'):
                temp_col = wg_jedn['temp']
                hum_col  = wg_jedn.get('wilg')
                print(f"    → kanaly rozpoznane po jednostkach: "
                      f"T={temp_col}, RH={hum_col or '—'}")
                temps = df[temp_col].apply(clean_num)
                hums = df[hum_col].apply(clean_num).tolist() if hum_col else None
                save_result(times.tolist(), temps.tolist(), hums,
                            filepath.name, output_dir)
                return
            raise ValueError(
                f"No temperature column with data. Columns: {list(df.columns)}"
            )
        temp_col = numeric_cols[0]
        print(f"    ⚠  Brak kolumny temp ze słowem kluczowym — użyto pozycyjnej: {temp_col}")

    # Wilgotność: tylko jeśli któraś dopasowana kolumna ma realne dane.
    hum_col, hcount = _best_numeric_col(df, hum_cols)
    if hcount == 0:
        hum_col = None

    temps = df[temp_col].apply(clean_num)
    hums  = df[hum_col].apply(clean_num).tolist() if hum_col else None

    save_result(times.tolist(), temps.tolist(), hums, filepath.name, output_dir)


def _find_col(columns, *names):
    """Znajdź kolumnę po dokładnej nazwie (lub zawieraniu), bez względu na wielkość liter."""
    norm = [(str(c).strip().lower(), c) for c in columns]
    for name in names:                       # najpierw dokladne dopasowanie
        nl = name.lower()
        for low, orig in norm:
            if low == nl:
                return orig
    for name in names:                       # potem zawieranie
        nl = name.lower()
        for low, orig in norm:
            if nl in low:
                return orig
    return None


def _save_xtherm(times, t_wewn, t_zewn, hums, source_name, output_dir, suffix=''):
    """
    Zapis wyniku termostatu xTHERM: dwie kolumny temperatury (wewn. + zewn.)
    plus opcjonalna wilgotność. Obie kolumny temperatury zostaja zawsze (cecha
    tego typu); wilgotnosc tylko gdy ma dane.
    """
    L_INT, L_EXT, L_HUM = 'Temperatura wewn. [°C]', 'Temperatura zewn. [°C]', 'Wilgotność [%RH]'
    n = len(times)
    def _col(s):
        return list(s) if s is not None else [None] * n

    df = pd.DataFrame({'Czas': list(times), L_INT: _col(t_wewn), L_EXT: _col(t_zewn), L_HUM: _col(hums)})
    df['Czas'] = pd.to_datetime(df['Czas'], errors='coerce')
    for c in (L_INT, L_EXT, L_HUM):
        df[c] = pd.to_numeric(df[c], errors='coerce')

    # Wymagamy czasu i przynajmniej jednej temperatury w wierszu.
    df = df.dropna(subset=['Czas'])
    df = df[df[[L_INT, L_EXT]].notna().any(axis=1)]
    # Wilgotnosc usuwamy tylko gdy calkowicie pusta (zachowujemy 2 kolumny temp.).
    if df[L_HUM].notna().sum() == 0:
        df = df.drop(columns=[L_HUM])

    df = df.drop_duplicates(subset=['Czas']).sort_values('Czas').reset_index(drop=True)
    if df.empty:
        print(f"    ⚠  Brak prawidłowych danych — plik pominięty")
        return df

    stem = Path(source_name).stem
    out_path = sciezka_wyniku(output_dir, stem, suffix)
    _zapisz_z_formatem(df, out_path)
    _ZEBRANE.append((f"{stem}{suffix}", df))

    cols_desc = ' + '.join(c for c in df.columns if c != 'Czas')
    print(f"    ✓  {len(df)} pomiarów  [Czas + {cols_desc}]  →  {out_path.name}")
    return df


def parse_xtherm_com(filepath, output_dir):
    """
    Termostat xTHERM (log przez COM, naglowek 'czas odbioru;...').
    Czujnik WEWNĘTRZNY: temperatura = EMC_currTemp, wilgotnosc = EMC_humidity.
    Czujnik ZEWNĘTRZNY: temperatura = EMC_analogTemp.
    Zapis: Czas | Temperatura wewn. | Temperatura zewn. | Wilgotność.
    Gdy plik nie ma tych kolumn — przechodzi do zwyklego parse_txt_generic.
    """
    df = read_csv_robust(filepath)
    if df is None:
        raise ValueError("Cannot parse .txt file with any separator/encoding")

    t_cols  = find_cols(df.columns, TIME_KW)
    col_int = _find_col(df.columns, 'EMC_currTemp')
    col_ext = _find_col(df.columns, 'EMC_analogTemp')
    col_hum = _find_col(df.columns, 'EMC_humidity')

    if not t_cols or (col_int is None and col_ext is None):
        # Nie wyglada jak xTHERM — uzyj zwyklego parsera generycznego.
        return parse_txt_generic(filepath, output_dir)

    times  = build_times(df, t_cols)
    t_wewn = df[col_int].apply(clean_num) if col_int else None
    t_zewn = df[col_ext].apply(clean_num) if col_ext else None
    hums   = df[col_hum].apply(clean_num) if col_hum else None

    _save_xtherm(times, t_wewn, t_zewn, hums, filepath.name, output_dir)


# ─── DISPATCH TABLE ───────────────────────────────────────────────────────────

def parse_pdf_logger(filepath, output_dir):
    """
    Raporty PDF loggerow temperatury/wilgotnosci (np. tempmate. Data Report).

    Odporny na uklad kolumn: kazdy pomiar to samodzielna trojka
    'DD-MMM-YY HH:MM:SS wartosc °C', wiec zbieramy wszystkie dopasowania regexem
    z calego tekstu i sortujemy po czasie w save_result (kolejnosc czytania
    kolumn nie ma znaczenia). Obsluguje °C i °F oraz opcjonalna kolumne
    wilgotnosci (%). Wiersze podsumowania (bez daty+godziny) sa ignorowane.
    """
    if not _PDF_OK:
        print("    ✗ Brak biblioteki 'pypdf' — zainstaluj: pip install pypdf")
        return

    reader = PdfReader(str(filepath))
    text = "\n".join((page.extract_text() or "") for page in reader.pages)

    row_re = re.compile(
        r'(\d{1,2})-([A-Za-z]{3})-(\d{2,4})\s+'      # data: DD-MMM-YY(YY)
        r'(\d{1,2}:\d{2}:\d{2})\s+'                   # czas: HH:MM:SS
        r'(-?\d+(?:[.,]\d+)?)\s*°?\s*([CF])'          # temperatura + jednostka
        r'(?:\s+(-?\d+(?:[.,]\d+)?)\s*%)?',           # opcjonalna wilgotnosc
        re.I,
    )

    times, temps, hums = [], [], []
    for m in row_re.finditer(text):
        day, mon, year, hms, val, unit, hum = m.groups()
        mon_num = _MONTHS_EN.get(mon.lower())
        if mon_num is None:
            continue                       # nie miesiac (np. przypadkowy tekst)
        yr = int(year) + 2000 if len(year) == 2 else int(year)
        try:
            ts = pd.Timestamp(datetime.strptime(
                f"{yr:04d}-{mon_num:02d}-{int(day):02d} {hms}", '%Y-%m-%d %H:%M:%S'))
        except ValueError:
            continue
        t = clean_num(val)
        if t is None:
            continue
        if unit.upper() == 'F':            # °F → °C
            t = (t - 32.0) * 5.0 / 9.0
        times.append(ts)
        temps.append(round(t, 2))
        hums.append(clean_num(hum))

    if not times:
        print("    ⚠  Nie znaleziono wierszy pomiarowych w PDF "
              "(moze skan bez warstwy tekstowej?)")
        return

    save_result(times, temps, hums, filepath.name, output_dir)


def parse_putty(filepath, output_dir):
    """
    Log z terminala PuTTY z czujnika P/T/RH (Vaisala i pokrewne). Linie danych maja
    znacznik czasu na poczatku oraz pola T= i RH= w DOWOLNEJ kolejnosci (P= ignorujemy):
        2026-07-02 12:10:13 P=  998.2 hPa T= 24.0 'C RH= 55.5 %RH
        2026-07-02 11:20:26 T=   23.4 RH=    60.3 P=  998.1
    Linie-echa polecen, znaki kontrolne oraz wpisy z domyslna data przyrzadu
    (rok < 2015, np. 2000-01-01) sa pomijane.

    Drugi uklad — wartosci BEZ etykiet, rozpoznawane po jednostkach (cisnienie
    pomijamy):
        2026-10-19 11:22:07    1012.9 mbar   22.4 'C   54 %RH
    Czytany tylko wtedy, gdy w linii nie ma 'T=' / 'RH=' — uklad z etykietami
    dziala jak dotad.
    """
    dt_re = re.compile(r'(\d{4}-\d{2}-\d{2})[ T](\d{2}:\d{2}:\d{2})')
    t_re  = re.compile(r'\bT\s*=\s*(-?\d+(?:[.,]\d+)?)', re.I)
    rh_re = re.compile(r'\bRH\s*=\s*(-?\d+(?:[.,]\d+)?)', re.I)
    # Wartosc z jednostka: 22.4 'C / 22.4 °C / 22.4 ºC  oraz  54 %RH
    t_jedn_re  = re.compile(r"(-?\d+(?:[.,]\d+)?)\s*['°º]\s*C\b")
    rh_jedn_re = re.compile(r'(-?\d+(?:[.,]\d+)?)\s*%\s*RH\b', re.I)

    try:
        with open(filepath, encoding='utf-8', errors='replace') as f:
            lines = f.readlines()
    except Exception:
        with open(filepath, encoding='latin-1', errors='replace') as f:
            lines = f.readlines()

    times, temps, hums = [], [], []
    for line in lines:
        mdt = dt_re.search(line)
        mt  = t_re.search(line)
        mrh = rh_re.search(line)
        if mdt and not (mt and mrh):
            # bez etykiet — wartosci po jednostkach
            mt  = t_jedn_re.search(line[mdt.end():])
            mrh = rh_jedn_re.search(line[mdt.end():])
        if not (mdt and mt and mrh):
            continue
        ts = parse_dt(f"{mdt.group(1)} {mdt.group(2)}")
        if ts is None or ts.year < 2015:   # pomijamy domyslna date przyrzadu (2000-01-01)
            continue
        t = clean_num(mt.group(1))
        rh = clean_num(mrh.group(1))
        if t is None:
            continue
        times.append(ts)
        temps.append(t)
        hums.append(rh)

    if not times:
        print("    ⚠  Nie znaleziono linii pomiarowych (T=/RH= ani wartosci z jednostkami 'C i %RH) w logu PuTTY")
        return

    save_result(times, temps, hums, filepath.name, output_dir)


def parse_multimetr_przetworniki(filepath, output_dir):
    """
    Eksport multimetru z wyjsciami PRZETWORNIKOW (zlecenie 230: 1586A, kolumny
    'Ch 001 (ADC)', 'Ch 221 (ADC)' — prad w A). To nie loger temperatury
    i wilgotnosci: kazdy kanal to wyjscie innego przyrzadu (albo inna wielkosc),
    wiec NIE robimy z niego pliku wynikow '<plik>_wynik.xlsx' — wczesniej Ch 001
    ladowal jako 'temperatura', a Ch 221 jako 'wilgotnosc' jednego przyrzadu.
    Plik czyta krok 2 (2a · Przetworniki). Stary wynik z poprzednich przebiegow
    jest usuwany, zeby krok 2 nie wzial go za loger.
    """
    with open(filepath, encoding='utf-8', errors='replace') as f:
        naglowek = f.readline()
    kanaly = re.findall(r'Ch\s*(\d{1,4})\s*\(\s*(ADC|VDC|mADC|mA)\s*\)', naglowek, re.I)
    opis = ", ".join(f"Ch {k} ({'mA' if j.lower() in ('adc', 'madc', 'ma') else 'V'})"
                     for k, j in kanaly)
    print(f"    Kanaly: {opis or '?'} — to wyjscia przetwornikow, nie loger.")
    print("    Pliku wynikow nie tworze. Krok 2 wczyta go sam (2a · Przetworniki) —"
          " wpisz tam, ktory kanal nalezy do ktorego przyrzadu.")
    stary = Path(output_dir) / f"{Path(filepath).stem}_wynik.xlsx"
    try:
        if stary.exists():
            stary.unlink()
            print(f"    → usunieto '{stary.name}' z poprzedniego przebiegu (kanaly jako T/RH).")
    except OSError as e:
        print(f"    [UWAGA] Nie udalo sie usunac '{stary.name}': {e}")


PARSERS = {
    'rotronic_hw4':  parse_rotronic_hw4,
    'almemo':        parse_almemo,
    'hobo':          parse_hobo,
    'aranet':        parse_aranet,
    'csv_generic':   parse_csv_generic,
    'excel_inspect': parse_excel_inspect,
    'comet_txt':     parse_comet_txt,
    'xtherm_com':    parse_xtherm_com,
    'txt_generic':   parse_txt_generic,
    'pdf_logger':    parse_pdf_logger,
    'putty':         parse_putty,
    'multimetr_przetworniki': parse_multimetr_przetworniki,
}

# ─── ENTRY POINT ─────────────────────────────────────────────────────────────

# Czytelne nazwy formatow do logu (klucze techniczne zostaja bez zmian).
# 'comet_txt' obsluguje ten sam uklad naglowka ('Nazwa:', 'Numer seryjny:', 'Start:')
# uzywany zarowno przez Comet/TFA, jak i przez LogSoft — stad wspolna etykieta.
OPISY_FORMATOW = {
    'comet_txt': 'comet/logsoft_txt',
    'multimetr_przetworniki': 'multimetr — wyjscia przetwornikow (krok 2a)',
}


def process_file(filepath, output_dir):
    filepath = Path(filepath)
    fmt      = sniff_format(filepath)
    print(f"\n  [{filepath.name}]")
    print(f"    Format: {OPISY_FORMATOW.get(fmt, fmt)}")

    parser = PARSERS.get(fmt)
    if parser is None:
        print(f"    ✗ Format nieobsługiwany: '{fmt}'")
        return

    try:
        parser(filepath, output_dir)
    except Exception as e:
        print(f"    ✗ Błąd: {e}")
        if DEBUG:
            traceback.print_exc()


def _glowna_sesja(d, min_przerwa_s=3600, mnoznik=20):
    """
    Zwraca NAJDLUZSZY ciagly blok pomiarow z ramki `d` (posortowanej po 'Czas').

    Pliki z loggerow potrafia zawierac kilka sesji — np. resztki poprzedniego wdrozenia
    sprzed roku (wpisy co 24 h) przed wlasciwym pomiarem (co 1 min). Taki „ogon" rozciaga
    os czasu zestawienia o setki dni i wymusza rzadsza siatke. Blok konczy sie tam, gdzie
    przerwa przekracza max(mnoznik * mediana_odstepu, min_przerwa_s).
    """
    if len(d) < 3:
        return d
    odstepy = d['Czas'].diff().dt.total_seconds()
    med = odstepy[odstepy > 0].median()
    if not med or med <= 0:
        return d
    prog = max(med * mnoznik, min_przerwa_s)
    grupy = (odstepy > prog).cumsum()
    if grupy.nunique() <= 1:
        return d
    najliczniejsza = grupy.value_counts().idxmax()
    return d[grupy == najliczniejsza]


def zbuduj_zestawienie(zebrane, output_dir):
    """
    Laczy pomiary WSZYSTKICH przetworzonych przyrzadow w jeden plik, wyrownane po czasie:
        Czas | Temp <p1> | Wilg <p1> | Temp <p2> | Wilg <p2> | ...
    Wartosci dopasowywane sa do wspolnej siatki czasu metoda 'najblizszy w czasie'
    (tolerancja = krok siatki). Krok siatki = mediana odstepu najliczniejszego przyrzadu.
    Zapisuje: wyniki/zestawienie_pomiarow.xlsx.
    """
    wpisy = [(lab, df) for (lab, df) in zebrane if df is not None and not df.empty]
    if not wpisy:
        return

    przygotowane = []
    tmin = tmax = None
    krok_ref_s = None
    max_len = -1
    for lab, df in wpisy:
        d = df.copy()
        d['Czas'] = pd.to_datetime(d['Czas'], errors='coerce')
        d = d.dropna(subset=['Czas']).drop_duplicates(subset=['Czas']).sort_values('Czas')
        if d.empty:
            continue

        # Loggery czesto maja w pamieci resztki POPRZEDNIEGO wdrozenia (np. wpisy sprzed
        # roku, co 24 h). Rozciagaja one os czasu zestawienia o setki dni, przez co
        # zabezpieczenie przed ogromna siatka rozrzedza krok (60 s -> 120 s) i punkty
        # przestaja sie pokrywac z minutowymi probkami. Bierzemy najdluzsza ciagla sesje.
        przed = len(d)
        d = _glowna_sesja(d)
        if len(d) < przed:
            print(f"    [Zestawienie] {lab}: pominieto {przed - len(d)} wierszy spoza glownej "
                  f"sesji (stare zapisy w pamieci loggera).")
        if d.empty:
            continue
        # Nazwy kolumn wartosci z etykieta przyrzadu (unikalne miedzy przyrzadami).
        ren = {}
        for c in d.columns:
            if c == 'Czas':
                continue
            baza = c.split('[')[0].strip().replace('Temperatura', 'Temp').replace('Wilgotność', 'Wilg')
            ren[c] = f"{baza} {lab}".strip()
        przygotowane.append(d.rename(columns=ren))
        tmin = d['Czas'].min() if tmin is None else min(tmin, d['Czas'].min())
        tmax = d['Czas'].max() if tmax is None else max(tmax, d['Czas'].max())
        if len(d) > max_len and len(d) > 1:
            diffs = d['Czas'].diff().dropna().dt.total_seconds()
            med = diffs[diffs > 0].median()
            if med and med > 0:
                krok_ref_s = med
            max_len = len(d)

    if not przygotowane or tmin is None or tmax is None:
        return

    krok_s = int(round(krok_ref_s or 60)) or 60
    while (tmax - tmin).total_seconds() / krok_s > 300000:   # ochrona przed ogromna siatka
        krok_s *= 2
    krok = pd.Timedelta(seconds=krok_s)

    wynik = pd.DataFrame({'Czas': pd.date_range(tmin, tmax, freq=krok)})
    for d in przygotowane:
        wynik = pd.merge_asof(wynik, d, on='Czas', direction='nearest', tolerance=krok)

    kol_wart = [c for c in wynik.columns if c != 'Czas']
    wynik = wynik.dropna(how='all', subset=kol_wart).reset_index(drop=True)
    if wynik.empty:
        return

    out_path = Path(output_dir) / 'zestawienie_pomiarow.xlsx'
    _zapisz_z_formatem(wynik, out_path)
    print(f"\n    ✓  Zestawienie zbiorcze: {len(wynik)} wierszy × {len(przygotowane)} przyrzadow "
          f"(krok {krok_s}s)  →  {out_path.name}")


def main():
    _ZEBRANE.clear()
    args = [a for a in sys.argv[1:] if not a.startswith('--')]

    if args:
        target = Path(args[0])
        if target.is_file():
            output_dir = DEFAULT_OUTPUT
            output_dir.mkdir(exist_ok=True)
            print(f"Przetwarzam pojedynczy plik: {target}")
            print(f"Wyniki → '{output_dir}/'")
            process_file(target, output_dir)
            zbuduj_zestawienie(_ZEBRANE, output_dir)
            return
        if target.is_dir():
            input_dir = target
        else:
            print(f"Błąd: '{target}' nie istnieje")
            sys.exit(1)
    else:
        input_dir = DEFAULT_INPUT

    output_dir = DEFAULT_OUTPUT
    output_dir.mkdir(exist_ok=True)

    files = sorted(
        f for f in input_dir.iterdir()
        if f.is_file() and f.suffix.lower() in SUPPORTED_EXT
        # '~$plik.xlsx' to plik blokady Excela (ktos ma oryginal otwarty) — nie dane.
        and not f.name.startswith('~$')
    )

    # Wybor z panelu zawezajacy wsad. Bez niego (uruchomienie reczne) bierzemy
    # cala zawartosc folderu — tak jak dzialalo to wczesniej.
    pominiete = []
    if WYBRANE_PLIKI:
        wybrane = {n.lower() for n in WYBRANE_PLIKI}
        pominiete = [f for f in files if f.name.lower() not in wybrane]
        files = [f for f in files if f.name.lower() in wybrane]
        brakujace = wybrane - {f.name.lower() for f in files}
        if brakujace:
            print(f"  [UWAGA] Zaznaczono pliki, ktorych nie ma w folderze: "
                  f"{', '.join(sorted(brakujace))}")

    print("=" * 60)
    print(f"  Folder wejściowy : {input_dir}/")
    print(f"  Folder wyjściowy : {output_dir}/")
    print(f"  Znaleziono plików: {len(files) + len(pominiete)}")
    if pominiete:
        print(f"  Do przetworzenia : {len(files)} (wybrane w panelu)")
        print(f"  Pominięto        : {len(pominiete)} "
              f"— {', '.join(f.name for f in pominiete)}")
    print("=" * 60)

    for f in files:
        process_file(f, output_dir)

    zbuduj_zestawienie(_ZEBRANE, output_dir)

    # Summary
    out_files = (list(output_dir.glob('*_wynik.xlsx'))
                 + list(output_dir.glob('*_opracowanie danych.xlsx')))
    print("\n" + "=" * 60)
    print(f"  Gotowe! Zapisano {len(out_files)} pliku(ów) wynikowego(ych).")
    print(f"  Sprawdź folder: {output_dir}/")
    print("=" * 60)


if __name__ == '__main__':
    main()
