# -*- coding: utf-8 -*-
"""
porownaj_wyniki.py — KROK 6b: porownanie wynikow arkuszy obliczeniowych.

Te same przyrzady policzone dwa (albo wiecej) razy, np. zlecenie 243: arkusze
z protokolu komory CC-04 i z protokolu komory CC. Kazdy komplet arkuszy uzytkownik
wklada do OSOBNEGO podfolderu folderu kroku 6b:

    Etap_6b_porownanie_wynikow/
        1 CC-04/   243_... - 7 - 84189719 - 2125-DW-T.xlsx, ...
        2 CC/      243_... - 3 - 84189719 - 2125-DW-T.xlsx, ...

Podfolder = jedna kolumna porownania (nazwa podfolderu = podpis kolumny,
kolejnosc alfabetyczna). Podfoldery, a nie protokoly: dwa protokoly tego samego
zlecenia daja te same nazwy kopii ('... - 3 - 84189719 - 2125-DW-T.xlsx' z CC-04_t
i z CC), wiec krok 3 drugiego nadpisuje w folderze glownym arkusze pierwszego —
po samej nazwie nie da sie ustalic, z ktorego liczenia pochodzi plik.

Wynik: JEDEN skoroszyt '<zlecenie> - porównanie wyników.xlsx' w folderze kroku 6b.
Kazdy przyrzad ma pasek z nr fabrycznym i ewidencyjnym, a pod nim tabele z zakladki
'Wyniki' arkuszy obok siebie. Przyrzady laczone sa po nr fabrycznym (komorka G6
zakladek punktow, ktora wpisuje krok 3; bez niej — z nazwy pliku). Wiersze sa
wyrownane po punkcie (nazwa zakladki, np. '25, 60'); wiersze z samymi bledami
(#ARG! — tego punktu w arkuszu nie ma) sa pominiete. Przyrzady leza jeden pod
drugim, na A4 pionowo po kilka na strone — przyrzad nie jest dzielony miedzy strony.

Arkusze czytane sa przez openpyxl: wartosci, ktore Excel zapisal w pliku przy
ostatnim zapisie — bez uruchamiania Excela. Arkusz otwarty w Excelu tylko czytamy
(ostatnio zapisana wersja).
"""

import datetime
import math
import os
import re
import sys
import zipfile

import openpyxl
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break

import cc_config as C
import cc_excel
import cc_kopia
import generuj_arkusze as G
import pz_dane

FOLDER = G.FOLDER
# Folder kroku 6b: podfoldery z kompletami arkuszy + wynik porownania.
FOLDER_POROWNANIA = C.sciezka("PW_FOLDER", "Etap_6b_porownanie_wynikow", FOLDER)
# Ktore tabele 'Wynikow' wchodza do porownania. Obie = jak w arkuszu; sama wilgotnosc
# (B:I) albo sama temperatura (O:R) — krotsze bloki, wiecej przyrzadow na stronie.
TABELA_RH = C.flaga("PW_WILGOTNOSC", True)
TABELA_T = C.flaga("PW_TEMPERATURA", True)

ARKUSZ_WYNIKI = G.ARKUSZ_WYNIKI
NAZWA_WYNIKU = "porównanie wyników"
# Zakres czytany z 'Wynikow' — wystarcza takze na sekcje arkusza wyswietlacz + wyjscie.
MAKS_WIERSZ, MAKS_KOL = 400, 40

# ─── Wyglad i wydruk ─────────────────────────────────────────────────────────
CZCIONKA = "Calibri"
SZER_PUNKT = 8.5        # kolumna A: nazwa punktu (zakladki)
SZER_WART = 6.6         # kolumna wartosci
SZER_PRZERWA = 1.7      # przerwa miedzy tabelami sasiednich kompletow
MIN_SZEROKOSC_TABELI = 6
WYS_TYTULU, WYS_ZRODEL = 18.0, 15.0
WYS_PASKA, WYS_DANYCH, WYS_NAGL, WYS_LINII_GRUPY = 15.0, 12.0, 12.0, 11.25
WYS_UWAG, WYS_ODSTEPU_TABEL, WYS_ODSTEPU_PRZYRZADOW = 10.5, 4.5, 7.0

# A4 pionowo [cale]; marginesy waskie, zeby zmiescilo sie kilka przyrzadow na stronie.
A4_SZER, A4_WYS = 8.27, 11.69
MARG_LP, MARG_GORA, MARG_DOL = 0.35, 0.5, 0.55
# Zapas na zaokraglenia Excela (wysokosci wierszy, szerokosci kolumn w pikselach).
ZAPAS_WYSOKOSCI, ZAPAS_SZEROKOSCI = 0.97, 0.98

KOLOR_PASKA = "DDEBF7"
KOLOR_SIATKI = "BFBFBF"
KOLOR_OPISU = "595959"
KOLOR_BRAKU = "C55A11"

_CIENKA = Side(style="thin", color="000000")
_GRUBA = Side(style="medium", color="000000")
_SZARA = Side(style="thin", color=KOLOR_SIATKI)


# ═════════════════════════════════════════════════════════════════════════════
# Komplety arkuszy (podfoldery)
# ═════════════════════════════════════════════════════════════════════════════

def _klucz_naturalny(s):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


def czy_komplet(nazwa):
    """
    Podfolder z kompletem arkuszy? Nie: ukryte/robocze ('_...') i 'kopie_zapasowe',
    gdzie trafia poprzedni wynik porownania przy kolejnym uruchomieniu.
    """
    return (not nazwa.startswith((".", "~", "_"))
            and nazwa.lower() != cc_kopia.FOLDER_KOPII.lower())


def komplety(folder):
    """Podfoldery folderu kroku 6b (kolumny porownania): [(nazwa, sciezka)] alfabetycznie."""
    if not os.path.isdir(folder):
        return []
    wynik = [(e.name, e.path) for e in os.scandir(folder) if e.is_dir() and czy_komplet(e.name)]
    return sorted(wynik, key=lambda x: _klucz_naturalny(x[0]))


def pliki_kompletu(folder):
    """Pliki Excela podfolderu (bez plikow blokady '~$'), w kolejnosci nazw."""
    pliki = [e.path for e in os.scandir(folder)
             if e.is_file() and e.name.lower().endswith((".xlsx", ".xlsm"))
             and not e.name.startswith("~$")]
    return sorted(pliki, key=lambda p: _klucz_naturalny(os.path.basename(p)))


def _bez_kreski(s):
    s = str(s or "").strip()
    return "" if s in ("-", "–", "—") else s


_RE_ARKUSZ = re.compile(r"^(?P<zl>.+?)_LA_TH_(?P<rok>\d{4}) - (?P<reszta>.+)\.xls[xm]$",
                        re.IGNORECASE)
# Kopia z folderu 'kopie_zapasowe': '... - 2125-DW-T (2026-12-02 10.42.01).xlsx'
_RE_ZNACZNIK_KOPII = re.compile(
    r"\s*\(\d{4}-\d{2}-\d{2} \d{2}\.\d{2}\.\d{2}\)(?=\.xls[xm]$)", re.IGNORECASE)


def opis_arkusza(nazwa):
    """
    '243_LA_TH_2026 - ILAJ ... - 7 - 84189719 - 2125-DW-T.xlsx' ->
    {'zlecenie': '243', 'rok': '2026', 'poz': 7, 'nr': '84189719', 'ewid': '2125-DW-T'};
    None, gdy nazwa nie jest nazwa kopii arkusza z kroku 3.
    """
    if nazwa.startswith("~$"):
        return None
    m = _RE_ARKUSZ.match(_RE_ZNACZNIK_KOPII.sub("", nazwa))
    if not m:
        return None
    czesci = [c.strip() for c in m.group("reszta").split(" - ")]
    i = next((k for k, c in enumerate(czesci[:-1]) if c.isdigit()), None)
    if i is None:
        return None
    return {"zlecenie": m.group("zl").strip(), "rok": m.group("rok"), "poz": int(czesci[i]),
            "nr": czesci[i + 1], "ewid": " - ".join(czesci[i + 2:]).strip()}


# ═════════════════════════════════════════════════════════════════════════════
# Zakladka 'Wyniki'
# ═════════════════════════════════════════════════════════════════════════════

_RE_REF = re.compile(r"^=\s*(?:'((?:[^']|'')+)'|([^!'=\s(][^!]*))!\$?[A-Z]{1,3}\$?\d+\s*$")


def nazwa_zakladki(formula):
    """"='25, 60 (2)'!D239" -> '25, 60 (2)'; inna formula / wartosc -> None."""
    if not isinstance(formula, str):
        return None
    m = _RE_REF.match(formula)
    if not m:
        return None
    return m.group(1).replace("''", "'") if m.group(1) is not None else m.group(2).strip()


def tekst_wartosci(v, fmt=None):
    """Wartosc komorki jak w Excelu (liczba wg formatu); tekst bez zmian; pusta -> ''."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "PRAWDA" if v else "FAŁSZ"
    if isinstance(v, (int, float)):
        return str(G.tekst_jak_w_komorce(v, fmt))
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%d.%m.%Y")
    return str(v).strip()


def czy_blad(t):
    return isinstance(t, str) and t.startswith("#")


def _naglowek(wart, r0, c0, c1):
    """
    Naglowek tabeli z 3 wierszy nad danymi: grupa ('Poprawka'), symbol ('Δt'),
    jednostka ('°C'). Pusta komorka grupy/symbolu = czesc scalonej z lewej.
    """
    def tekst(r, c):
        return tekst_wartosci(wart(r, c)) if r >= 0 else ""

    kolumny, poprz = [], None
    for c in range(c0, c1 + 1):
        k = {"grupa": tekst(r0 - 3, c), "symbol": tekst(r0 - 2, c), "jedn": tekst(r0 - 1, c),
             "scal_grupa": False, "scal_symbol": False}
        if poprz is not None:
            if not k["grupa"] and poprz["grupa"]:
                k["grupa"], k["scal_grupa"] = poprz["grupa"], True
            if not k["symbol"] and poprz["symbol"] and k["scal_grupa"]:
                k["symbol"], k["scal_symbol"] = poprz["symbol"], True
        kolumny.append(k)
        poprz = k
    return kolumny


def uklad_wynikow(formuly, wartosci, formaty):
    """
    Tabele zakladki 'Wyniki' z siatek komorek (formuly / zapisane wartosci / formaty).

    Wiersze danych to wiersze z odwolaniami do zakladek punktow ("='25, 60'!D239");
    kolejne takie wiersze tworza sekcje, a w sekcji tabele to ciagi sasiednich
    kolumn (zwykly szablon: B:I wilgotnosc i O:R temperatura; przetwornik:
    B:M i O:T). Kolumny wyliczane bez odwolan do zakladek (zgodnosc z wymaganiami)
    sa pomijane.

    Zwraca {'tabele': [{'kolumny': [...], 'wiersze': [(punkt, [teksty])]}],
             'histereza', 'odleglosc', 'bez_wartosci'}.
    """
    def komorka(siatka):
        def f(r, c):
            if 0 <= r < len(siatka) and 0 <= c < len(siatka[r]):
                return siatka[r][c]
            return None
        return f

    f, w, fm = komorka(formuly), komorka(wartosci), komorka(formaty)
    n_w = max(len(formuly), len(wartosci))
    n_k = max([len(x) for x in formuly] + [len(x) for x in wartosci] + [0])

    zakl = {}
    for r, wiersz in enumerate(formuly):
        for c, formula in enumerate(wiersz):
            nazwa = nazwa_zakladki(formula)
            if nazwa:
                zakl[(r, c)] = nazwa

    sekcje = []
    for r in sorted({r for r, _c in zakl}):
        if sekcje and r == sekcje[-1][1] + 1:
            sekcje[-1][1] = r
        else:
            sekcje.append([r, r])

    tabele, policzone = [], False
    for r0, r1 in sekcje:
        zajete = [any(f(r, c) not in (None, "") for r in range(r0, r1 + 1)) for c in range(n_k)]
        ciagi, c = [], 0
        while c < n_k:
            if zajete[c]:
                c1 = c
                while c1 + 1 < n_k and zajete[c1 + 1]:
                    c1 += 1
                ciagi.append((c, c1))
                c = c1 + 1
            else:
                c += 1
        for c0, c1 in ciagi:
            if not any((r, c) in zakl for r in range(r0, r1 + 1) for c in range(c0, c1 + 1)):
                continue
            wiersze = []
            for r in range(r0, r1 + 1):
                kol_ref = [c for c in range(c0, c1 + 1) if (r, c) in zakl]
                if not kol_ref:
                    continue
                teksty = [tekst_wartosci(w(r, c), fm(r, c)) for c in range(c0, c1 + 1)]
                istotne = [teksty[c - c0] for c in kol_ref]
                if any(t != "" for t in istotne):
                    policzone = True
                if all(t == "" or czy_blad(t) for t in istotne):
                    continue
                wiersze.append((zakl[(r, kol_ref[0])], teksty))
            tabele.append({"kolumny": _naglowek(w, r0, c0, c1), "wiersze": wiersze})

    histereza = odleglosc = None
    for r in range(n_w):
        for c in range(n_k):
            v = w(r, c)
            if not isinstance(v, str):
                continue
            etyk = v.strip().lower()
            if histereza is None and etyk.startswith("histereza"):
                histereza = _obok(w, fm, r, c, n_k)
            elif odleglosc is None and etyk.startswith("odległość od czujnika"):
                odleglosc = _obok(w, fm, r, c, n_k)
    return {"tabele": tabele, "histereza": histereza, "odleglosc": odleglosc,
            "bez_wartosci": bool(zakl) and not policzone}


def _obok(w, fm, r, c, n_k):
    """Pierwsza niepusta wartosc na prawo od etykiety (etykieta 'histereza:' -> J28)."""
    for k in range(c + 1, n_k):
        t = tekst_wartosci(w(r, k), fm(r, k))
        if t:
            return None if czy_blad(t) else t
    return None


def rodzaj_tabeli(tabela):
    """'rh' — tabela z wilgotnoscia (symbol z 'RH' albo jednostka '%'), 't' — sama temperatura."""
    for k in tabela["kolumny"]:
        if "RH" in k["symbol"].upper() or "%" in k["jedn"]:
            return "rh"
    return "t"


def wybierz_tabele(uklad, rodzaje):
    """
    Uklad 'Wynikow' tylko z tabelami wybranych rodzajow ('rh', 't'). Histereza (RH
    w punkcie powtorzonym) i odleglosc od czujnika zostaja tylko przy wilgotnosci.
    """
    if uklad is None:
        return None
    wynik = dict(uklad)
    wynik["tabele"] = [t for t in uklad["tabele"] if rodzaj_tabeli(t) in rodzaje]
    if "rh" not in rodzaje:
        wynik["histereza"] = wynik["odleglosc"] = None
    return wynik


def czytaj_arkusz(sciezka):
    """
    Arkusz obliczeniowy -> {'wyniki': uklad_wynikow, 'nr_fabr' (G6 zakladki punktu),
    'zlecenie' (E4, np. '243/LA/TH/2026')}; None, gdy nie ma zakladki 'Wyniki'.
    """
    wb = openpyxl.load_workbook(sciezka, read_only=True)
    try:
        if ARKUSZ_WYNIKI not in wb.sheetnames:
            return None
        formuly = [list(r) for r in wb[ARKUSZ_WYNIKI].iter_rows(
            min_row=1, max_row=MAKS_WIERSZ, max_col=MAKS_KOL, values_only=True)]
    finally:
        wb.close()
    wb = openpyxl.load_workbook(sciezka, read_only=True, data_only=True)
    try:
        wartosci, formaty = [], []
        for wiersz in wb[ARKUSZ_WYNIKI].iter_rows(min_row=1, max_row=MAKS_WIERSZ,
                                                  max_col=MAKS_KOL):
            wartosci.append([c.value for c in wiersz])
            formaty.append([getattr(c, "number_format", None) for c in wiersz])
        # Krok 3 wpisuje na kazdej zakladce punktu: E4 zlecenie, G6 nr fabryczny.
        naglowek = [[None] * 7] * 6
        zakladka = next((n for n in wb.sheetnames if n != ARKUSZ_WYNIKI), None)
        if zakladka:
            naglowek = [list(r) + [None] * 7 for r in wb[zakladka].iter_rows(
                min_row=1, max_row=6, max_col=7, values_only=True)] + [[None] * 7] * 6
    finally:
        wb.close()
    return {"wyniki": uklad_wynikow(formuly, wartosci, formaty),
            "zlecenie": G._cell_to_str(naglowek[3][4]),
            "nr_fabr": G._cell_to_str(naglowek[5][6])}


def scal_kolejnosc(listy):
    """
    Wspolna kolejnosc punktow kilku tabel: kolejnosc pierwszej, a punkty, ktorych
    w niej nie ma, wstawione przed nastepnym wspolnym punktem (na koncu, gdy
    wspolnego juz nie ma).
    """
    wynik = []
    for lista in listy:
        nowe = []
        for k in lista:
            if k in wynik:
                i = wynik.index(k)
                wynik[i:i] = nowe
                nowe = []
            else:
                nowe.append(k)
        wynik.extend(nowe)
    return wynik


def _klucze_wierszy(wiersze):
    """Klucz wiersza: punkt bez spacji + numer wystapienia (ten sam punkt dwa razy)."""
    ile, wynik = {}, []
    for punkt, _t in wiersze:
        k = re.sub(r"\s+", "", punkt).lower()
        ile[k] = ile.get(k, 0) + 1
        wynik.append((k, ile[k]))
    return wynik


# ═════════════════════════════════════════════════════════════════════════════
# Skoroszyt porownania
# ═════════════════════════════════════════════════════════════════════════════

def _czcionka(rozmiar=10, **kw):
    return Font(name=CZCIONKA, size=rozmiar, **kw)


def _ramka(lewa=_CIENKA, prawa=_CIENKA, gora=_CIENKA, dol=_CIENKA):
    return Border(left=lewa, right=prawa, top=gora, bottom=dol)


def _wpisz(ws, r, c1, c2, wartosc, czcionka=None, wyrownanie=None, ramka=None, tlo=None):
    """Wartosc w komorkach c1..c2 wiersza r (scalonych, gdy c2 > c1)."""
    kom = ws.cell(r, c1)
    kom.value = wartosc
    if czcionka is not None:
        kom.font = czcionka
    if wyrownanie is not None:
        kom.alignment = wyrownanie
    if ramka is not None:
        kom.border = ramka
    if tlo is not None:
        for c in range(c1, c2 + 1):
            ws.cell(r, c).fill = tlo
    if c2 > c1:
        # Krawedzie scalonego zakresu biora ramke z lewej gornej komorki (openpyxl).
        ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
    return kom


def _symbol(s):
    """'tm' / 'RHm' z indeksem dolnym 'm', jak w naglowku 'Wynikow'."""
    if s in ("tm", "RHm"):
        return CellRichText([TextBlock(InlineFont(rFont=CZCIONKA, sz=10, i=True), s[:-1]),
                             TextBlock(InlineFont(rFont=CZCIONKA, sz=10, i=True,
                                                  vertAlign="subscript"), "m")])
    return s


def _odcinki(kolumny, klucz_scal):
    """[(j0, j1)] — kolejne kolumny tabeli scalone w jednym polu naglowka."""
    wynik = []
    for j, k in enumerate(kolumny):
        if wynik and k[klucz_scal]:
            wynik[-1][1] = j
        else:
            wynik.append([j, j])
    return wynik


def _linie(tekst, szer_znakow):
    """Szacowana liczba linii zawinietego tekstu w polu o szerokosci `szer_znakow`."""
    if not tekst:
        return 1
    na_linie = max(4, int(szer_znakow * 1.3))   # naglowek 9 pt jest wezszy niz 11 pt
    linie, biezaca = 1, 0
    for slowo in str(tekst).split():
        dl = len(slowo)
        if biezaca == 0:
            biezaca = dl
        elif biezaca + 1 + dl <= na_linie:
            biezaca += 1 + dl
        else:
            linie += 1
            biezaca = dl
    return linie


class Porownanie:
    """Buduje arkusz 'Porównanie'; zrodla = podpisy kolumn (lewa -> prawa)."""

    def __init__(self, zrodla, szerokosc_tabeli, tytul):
        self.zrodla = zrodla
        self.W = max(MIN_SZEROKOSC_TABELI, szerokosc_tabeli)
        self.kol0 = [2 + i * (self.W + 1) for i in range(len(zrodla))]
        self.ost_kol = self.kol0[-1] + self.W - 1
        self.wb = openpyxl.Workbook()
        self.ws = self.wb.active
        self.ws.title = "Porównanie"
        self.wysokosci = {}
        self.bloki = []          # (pierwszy, ostatni wiersz przyrzadu)
        self._kolumny()
        self.r = 1
        self._tytul(tytul)

    # ── siatka ────────────────────────────────────────────────────────────
    def _kolumny(self):
        ws = self.ws
        ws.column_dimensions["A"].width = SZER_PUNKT
        for i, k0 in enumerate(self.kol0):
            for c in range(k0, k0 + self.W):
                ws.column_dimensions[get_column_letter(c)].width = SZER_WART
            if i + 1 < len(self.kol0):
                ws.column_dimensions[get_column_letter(k0 + self.W)].width = SZER_PRZERWA

    def szerokosci(self):
        return [SZER_PUNKT] + [SZER_PRZERWA if (c - 2) % (self.W + 1) == self.W else SZER_WART
                               for c in range(2, self.ost_kol + 1)]

    def _wiersz(self, wys):
        r = self.r
        self.ws.row_dimensions[r].height = wys
        self.wysokosci[r] = wys
        self.r += 1
        return r

    # ── naglowek strony (powtarzany na kazdej stronie wydruku) ─────────────
    def _tytul(self, tytul):
        r = self._wiersz(WYS_TYTULU)
        _wpisz(self.ws, r, 1, self.ost_kol, tytul, _czcionka(12, bold=True),
               Alignment(horizontal="left", vertical="center"))
        r = self._wiersz(WYS_ZRODEL)
        for k0, etyk in zip(self.kol0, self.zrodla):
            _wpisz(self.ws, r, k0, k0 + self.W - 1, etyk, _czcionka(10, bold=True),
                   Alignment(horizontal="center", vertical="center"),
                   Border(bottom=_GRUBA))
        self.wiersze_tytulu = r
        self._wiersz(6.0)

    # ── przyrzad ──────────────────────────────────────────────────────────
    def dodaj_przyrzad(self, nr_fabr, nr_ewid, arkusze, wyniki):
        """
        arkusze: [{'poz', 'mtime', ...} albo None] dla kazdej kolumny;
        wyniki: [uklad_wynikow albo None].
        """
        pierwszy = self.r
        self._pasek(nr_fabr, nr_ewid, arkusze)
        n_tab = max([len(x["tabele"]) for x in wyniki if x] + [0])
        wstawiono = False
        for t in range(n_tab):
            tabele = [(x["tabele"][t] if x and t < len(x["tabele"]) else None) for x in wyniki]
            if not any(tb and tb["wiersze"] for tb in tabele):
                continue
            if wstawiono:
                self._wiersz(WYS_ODSTEPU_TABEL)
            self._tabela(tabele)
            wstawiono = True
        if not wstawiono:
            r = self._wiersz(WYS_DANYCH)
            _wpisz(self.ws, r, self.kol0[0], self.ost_kol,
                   "brak wyników w zakładce 'Wyniki' (arkusze niepoliczone albo bez punktów)",
                   _czcionka(9, italic=True, color=KOLOR_BRAKU))
        self._uwagi(wyniki)
        ostatni = self._wiersz(WYS_ODSTEPU_PRZYRZADOW)
        self.bloki.append((pierwszy, ostatni))

    def _pasek(self, nr_fabr, nr_ewid, arkusze):
        ws, r = self.ws, self._wiersz(WYS_PASKA)
        tlo = PatternFill("solid", fgColor=KOLOR_PASKA)
        info = 3
        opis = CellRichText([
            TextBlock(InlineFont(rFont=CZCIONKA, sz=10, color=KOLOR_OPISU), "nr fabr.: "),
            TextBlock(InlineFont(rFont=CZCIONKA, sz=11, b=True), nr_fabr or "-"),
            TextBlock(InlineFont(rFont=CZCIONKA, sz=10, color=KOLOR_OPISU), "      nr ewid.: "),
            TextBlock(InlineFont(rFont=CZCIONKA, sz=11, b=True), nr_ewid or "-"),
        ])
        _wpisz(ws, r, 1, self.kol0[0] + self.W - 1 - info, opis, None,
               Alignment(horizontal="left", vertical="center"), tlo=tlo)
        for i, (k0, ark) in enumerate(zip(self.kol0, arkusze)):
            if i > 0:
                _wpisz(ws, r, k0 - 1, k0 + self.W - 1 - info, None, tlo=tlo)
            if ark:
                data = f"{datetime.datetime.fromtimestamp(ark['mtime']):%d.%m.%Y}"
                tekst = f"ark. {ark['poz']} · {data}" if ark.get("poz") else data
                czc = _czcionka(8, color=KOLOR_OPISU)
            else:
                tekst, czc = "brak arkusza", _czcionka(8, bold=True, color=KOLOR_BRAKU)
            _wpisz(ws, r, k0 + self.W - info, k0 + self.W - 1, tekst, czc,
                   Alignment(horizontal="right", vertical="center"), tlo=tlo)

    def _tabela(self, tabele):
        ws = self.ws
        kolumny = [tb["kolumny"] if tb else None for tb in tabele]
        rozpietosci = [max(1, self.W // len(k)) if k else 1 for k in kolumny]
        # Wysokosc wiersza grup: najdluzszy opis w swoim polu.
        linie = 1
        for k, sp in zip(kolumny, rozpietosci):
            for j0, j1 in _odcinki(k or [], "scal_grupa"):
                linie = max(linie, _linie(k[j0]["grupa"], (j1 - j0 + 1) * sp * SZER_WART))
        r_g = self._wiersz(WYS_LINII_GRUPY * linie + 3)
        r_s = self._wiersz(WYS_NAGL)
        r_j = self._wiersz(WYS_NAGL)
        _wpisz(ws, r_s, 1, 1, "punkt", _czcionka(8, italic=True, color=KOLOR_OPISU),
               Alignment(horizontal="left", vertical="center"))
        for k0, k, sp in zip(self.kol0, kolumny, rozpietosci):
            if not k:
                continue
            ost = len(k) - 1

            def kraw(j0, j1, gora=_CIENKA, dol=_CIENKA):
                return _ramka(_GRUBA if j0 == 0 else _CIENKA, _GRUBA if j1 == ost else _CIENKA,
                              gora, dol)
            for j0, j1 in _odcinki(k, "scal_grupa"):
                _wpisz(ws, r_g, k0 + j0 * sp, k0 + (j1 + 1) * sp - 1, k[j0]["grupa"] or None,
                       _czcionka(9), Alignment(horizontal="center", vertical="center",
                                               wrap_text=True),
                       kraw(j0, j1, gora=_GRUBA))
            for j0, j1 in _odcinki(k, "scal_symbol"):
                _wpisz(ws, r_s, k0 + j0 * sp, k0 + (j1 + 1) * sp - 1,
                       _symbol(k[j0]["symbol"]) or None, _czcionka(10, italic=True),
                       Alignment(horizontal="center", vertical="center"), kraw(j0, j1))
            for j in range(len(k)):
                _wpisz(ws, r_j, k0 + j * sp, k0 + (j + 1) * sp - 1, k[j]["jedn"] or None,
                       _czcionka(10, italic=True),
                       Alignment(horizontal="center", vertical="center"),
                       kraw(j, j, dol=_GRUBA))

        # Wiersze wyrownane po punkcie.
        klucze = [_klucze_wierszy(tb["wiersze"]) if tb else [] for tb in tabele]
        kolejnosc = scal_kolejnosc(klucze)
        mapy = [dict(zip(kl, tb["wiersze"])) if tb else {} for kl, tb in zip(klucze, tabele)]
        for klucz in kolejnosc:
            r = self._wiersz(WYS_DANYCH)
            punkt = next(m[klucz][0] for m in mapy if klucz in m)
            _wpisz(ws, r, 1, 1, punkt, _czcionka(8, color=KOLOR_OPISU),
                   Alignment(horizontal="left", vertical="center"))
            for k0, m, k, sp in zip(self.kol0, mapy, kolumny, rozpietosci):
                if klucz not in m:
                    continue
                for j, t in enumerate(m[klucz][1]):
                    _wpisz(ws, r, k0 + j * sp, k0 + (j + 1) * sp - 1, t if t != "" else None,
                           _czcionka(10), Alignment(horizontal="center", vertical="center"),
                           _ramka(_SZARA, _SZARA, _SZARA, _SZARA))

    def _uwagi(self, wyniki):
        teksty = []
        for x in wyniki:
            czesci = []
            if x and x.get("histereza"):
                czesci.append(f"histereza: {x['histereza']}")
            if x and x.get("odleglosc"):
                czesci.append(f"odległość od czujnika: {x['odleglosc']}")
            teksty.append("   ·   ".join(czesci))
        if not any(teksty):
            return
        r = self._wiersz(WYS_UWAG)
        for k0, t in zip(self.kol0, teksty):
            if t:
                _wpisz(self.ws, r, k0, k0 + self.W - 1, t, _czcionka(8, color=KOLOR_OPISU),
                       Alignment(horizontal="left", vertical="center"))

    # ── wydruk ────────────────────────────────────────────────────────────
    def skala_wydruku(self):
        """Procent wydruku, przy ktorym cala szerokosc miesci sie na A4 pionowo."""
        px = sum(7.2 * w + 2 for w in self.szerokosci())
        szer_pt = px * 0.75
        dostepne = (A4_SZER - 2 * MARG_LP) * 72 * ZAPAS_SZEROKOSCI
        return max(10, min(100, int(math.floor(100 * dostepne / szer_pt))))

    def podzial_stron(self, skala):
        """
        Wiersze, po ktorych zaczyna sie nowa strona: przyrzad, ktory nie zmiesci sie
        do konca strony, idzie w calosci na nastepna (zamiast byc rozcietym przez
        automatyczny podzial Excela). Recznych podzialow Excel nie ignoruje, bo skala
        jest stala (bez 'Dopasuj do').
        """
        tytul = sum(self.wysokosci[r] for r in range(1, self.wiersze_tytulu + 1))
        strona = (A4_WYS - MARG_GORA - MARG_DOL) * 72 / (skala / 100.0) * ZAPAS_WYSOKOSCI - tytul
        podzialy = []
        # Odstep pod naglowkiem strony (przed pierwszym przyrzadem).
        poczatek = self.bloki[0][0] if self.bloki else self.wiersze_tytulu + 1
        zajete = sum(self.wysokosci[r] for r in range(self.wiersze_tytulu + 1, poczatek))
        for pierwszy, ostatni in self.bloki:
            wys = sum(self.wysokosci[r] for r in range(pierwszy, ostatni + 1))
            # Odstep konczacy przyrzad moze wypasc za krawedzia strony.
            if zajete > 0 and zajete + wys - self.wysokosci[ostatni] > strona:
                podzialy.append(pierwszy - 1)
                zajete = 0
            zajete += wys
        return podzialy, strona

    def ustaw_wydruk(self):
        ws = self.ws
        skala = self.skala_wydruku()
        podzialy, _strona = self.podzial_stron(skala)
        for r in podzialy:
            ws.row_breaks.append(Break(id=r))
        ps = ws.page_setup
        ps.paperSize = ws.PAPERSIZE_A4
        ps.orientation = ws.ORIENTATION_PORTRAIT
        ps.scale = skala
        ws.page_margins.left = ws.page_margins.right = MARG_LP
        ws.page_margins.top, ws.page_margins.bottom = MARG_GORA, MARG_DOL
        ws.page_margins.header, ws.page_margins.footer = 0.2, 0.25
        ws.print_options.horizontalCentered = True
        ws.print_title_rows = f"1:{self.wiersze_tytulu}"
        ws.print_area = f"A1:{get_column_letter(self.ost_kol)}{max(1, self.r - 1)}"
        ws.oddFooter.center.text = "Strona &P z &N"
        ws.oddFooter.center.size = 8
        ws.oddFooter.left.text = "&F"
        ws.oddFooter.left.size = 7
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = f"A{self.wiersze_tytulu + 1}"
        return skala, podzialy


def _bez_bledu_tekstu_liczby(sciezka):
    """
    Wartosci sa tekstem jak w 'Wynikach' ('24.9' z kropka) — Excel zaznaczalby kazda
    komorke zielonym trojkatem 'liczba zapisana jako tekst'. openpyxl nie zapisuje
    <ignoredErrors>, wiec dopisujemy je do XML arkusza.
    """
    tymczasowy = sciezka + ".tmp"
    with zipfile.ZipFile(sciezka) as zr, zipfile.ZipFile(tymczasowy, "w",
                                                         zipfile.ZIP_DEFLATED) as zw:
        for wpis in zr.infolist():
            dane = zr.read(wpis.filename)
            if wpis.filename == "xl/worksheets/sheet1.xml":
                xml = dane.decode("utf-8")
                znacznik = ('<ignoredErrors><ignoredError sqref="A1:XFD1048576" '
                            'numberStoredAsText="1"/></ignoredErrors>')
                poz = min([i for i in (xml.find(t) for t in ("<drawing", "<legacyDrawing",
                                                              "<tableParts", "<extLst"))
                           if i >= 0] + [xml.rfind("</worksheet>")])
                dane = (xml[:poz] + znacznik + xml[poz:]).encode("utf-8")
            zw.writestr(wpis, dane)
    os.replace(tymczasowy, sciezka)


def zapisz(wb, sciezka):
    """Zapis wyniku; plik otwarty w Excelu uzytkownika jest najpierw zapisywany i zamykany."""
    if cc_excel.plik_blokady(sciezka):
        print(f"  '{os.path.basename(sciezka)}' jest otwarty w Excelu — zapisuje go i zamykam.")
        if not cc_excel.zapisz_i_zamknij_otwarty(sciezka):
            rdzen, rozsz = os.path.splitext(sciezka)
            sciezka = f"{rdzen} ({datetime.datetime.now():%H.%M.%S}){rozsz}"
            print(f"  [UWAGA] Nie udalo sie go zamknac — zapisuje obok: "
                  f"{os.path.basename(sciezka)}")
    cc_kopia.kopia_przed_nadpisaniem(sciezka)
    wb.save(sciezka)
    _bez_bledu_tekstu_liczby(sciezka)
    return sciezka


# ═════════════════════════════════════════════════════════════════════════════
# Przebieg
# ═════════════════════════════════════════════════════════════════════════════

def wczytaj_komplet(folder):
    """
    Arkusze jednego podfolderu: {klucz nr fabrycznego: arkusz} + lista ostrzezen.
    Arkusz: {'sciezka', 'nazwa', 'mtime', 'poz', 'nr_fabr', 'nr_ewid', 'zlecenie',
             'wyniki'}. Pliki bez zakladki 'Wyniki' (protokoly itp.) sa pomijane.
    """
    arkusze, uwagi = {}, []
    for sciezka in pliki_kompletu(folder):
        nazwa = os.path.basename(sciezka)
        try:
            dane = czytaj_arkusz(sciezka)
        except Exception as e:
            uwagi.append(f"nie moge odczytac '{nazwa}': {type(e).__name__}: {e}")
            continue
        if dane is None:
            uwagi.append(f"'{nazwa}' — brak zakladki 'Wyniki', pomijam")
            continue
        opis = opis_arkusza(nazwa) or {}
        nr_fabr = _bez_kreski(dane["nr_fabr"]) or opis.get("nr", "")
        klucz = pz_dane.normalizuj_serial(nr_fabr)
        if not klucz:
            uwagi.append(f"'{nazwa}' — brak nr fabrycznego (G6 zakladki ani w nazwie), pomijam")
            continue
        ark = {"sciezka": sciezka, "nazwa": nazwa, "mtime": os.path.getmtime(sciezka),
               "poz": opis.get("poz"), "nr_fabr": nr_fabr, "nr_ewid": opis.get("ewid", ""),
               "zlecenie": dane["zlecenie"] or (f"{opis['zlecenie']}/LA/TH/{opis['rok']}"
                                                if opis else ""),
               "wyniki": dane["wyniki"]}
        inny = arkusze.get(klucz)
        if inny is not None:
            nowszy, starszy = sorted((ark, inny), key=lambda a: a["mtime"], reverse=True)
            uwagi.append(f"{nr_fabr}: dwa arkusze w jednym podfolderze — biore nowszy "
                         f"'{nowszy['nazwa']}', pomijam '{starszy['nazwa']}'")
            ark = nowszy
        arkusze[klucz] = ark
    return arkusze, uwagi


def kolejnosc_przyrzadow(komplety_arkuszy):
    """Klucze przyrzadow: kolejnosc pierwszego kompletu (wg pozycji), potem pozostale."""
    wynik = []
    for arkusze in komplety_arkuszy:
        for klucz, ark in sorted(arkusze.items(), key=lambda x: (
                x[1]["poz"] is None, x[1]["poz"] or 0, _klucz_naturalny(x[1]["nazwa"]))):
            if klucz not in wynik:
                wynik.append(klucz)
    return wynik


def podpis_kolumny(nazwa_podfolderu):
    """'1 CC-04' -> 'CC-04': numer z przodu sluzy tylko do ustawienia kolejnosci."""
    return (re.sub(r"^\s*\d+(?:\s*[.)_-]\s*|\s+)", "", nazwa_podfolderu).strip()
            or nazwa_podfolderu)


_TYLKO = {("rh",): "wilgotność", ("t",): "temperatura"}


def nazwa_wyniku(zlecenie, rodzaje=("rh", "t")):
    """
    '243/LA/TH/2026' -> '243_LA_TH_2026 - porównanie wyników.xlsx'; sama wilgotnosc
    -> '... - porównanie wyników (wilgotność).xlsx' (nie nadpisuje pelnego porownania).
    """
    rdzen = re.sub(r"[\\/:*?\"<>|]+", "_", (zlecenie or "").strip()) or "porownanie"
    tylko = _TYLKO.get(tuple(sorted(rodzaje)))
    return f"{rdzen} - {NAZWA_WYNIKU}" + (f" ({tylko})" if tylko else "") + ".xlsx"


def _main_impl():
    SEP = "=" * 65
    print(SEP)
    print("KROK 6b  Porownanie wynikow arkuszy obliczeniowych")
    print(SEP)
    rodzaje = tuple(r for r, wl in (("rh", TABELA_RH), ("t", TABELA_T)) if wl)
    if not rodzaje:
        print("[BLAD] Wylaczone obie tabele (wilgotnosc i temperatura) — nie ma czego porownac.")
        return 1
    tylko = _TYLKO.get(rodzaje)
    if tylko:
        print(f"  Tabele: tylko {tylko}")
    if not os.path.isdir(FOLDER_POROWNANIA):
        os.makedirs(FOLDER_POROWNANIA, exist_ok=True)
        print(f"[BLAD] Utworzono folder kroku 6b: {FOLDER_POROWNANIA}\n"
              "       Zrob w nim podfolder na kazdy komplet arkuszy (np. '1 CC-04', '2 CC'),"
              " wloz do nich arkusze i uruchom krok ponownie.")
        return 1
    zestawy = komplety(FOLDER_POROWNANIA)
    if not zestawy:
        print(f"[BLAD] W folderze {FOLDER_POROWNANIA} nie ma podfolderow.\n"
              "       Kazdy komplet arkuszy (np. z protokolu CC-04 i z protokolu CC) wloz do "
              "osobnego podfolderu — podfolder = kolumna porownania.")
        return 1

    dane_kompletow = []
    for nazwa, sciezka in zestawy:
        arkusze, uwagi = wczytaj_komplet(sciezka)
        for ark in arkusze.values():
            ark["wyniki"] = wybierz_tabele(ark["wyniki"], rodzaje)
        print(f"  Kolumna '{nazwa}': arkuszy {len(arkusze)}")
        for u in uwagi:
            print(f"    [UWAGA] {u}")
        dane_kompletow.append(arkusze)
    if not any(dane_kompletow):
        print("[BLAD] W podfolderach nie ma arkuszy obliczeniowych (pliki z zakladka 'Wyniki').")
        return 1
    if len(zestawy) == 1:
        print("  [UWAGA] Jeden podfolder — wynik to samo zestawienie wynikow, bez porownania.")

    etykiety = [podpis_kolumny(n) for n, _s in zestawy]
    klucze = kolejnosc_przyrzadow(dane_kompletow)
    print(f"  Przyrzady ({len(klucze)}):")
    szer, wiersze, bez_tabeli = MIN_SZEROKOSC_TABELI, [], []
    for klucz in klucze:
        arkusze = [k.get(klucz) for k in dane_kompletow]
        pierwszy = next(a for a in arkusze if a)
        if tylko and not any(a and any(t["wiersze"] for t in a["wyniki"]["tabele"])
                             for a in arkusze):
            # Np. termometr przy porownaniu samej wilgotnosci — nie ma czego pokazac.
            bez_tabeli.append(pierwszy["nr_fabr"])
            continue
        nr_ewid = next((a["nr_ewid"] for a in arkusze if a and a["nr_ewid"]), "")
        opisy = []
        for ark, etyk in zip(arkusze, etykiety):
            if ark is None:
                opisy.append(f"{etyk}: brak arkusza")
                continue
            uk = ark["wyniki"]
            if uk["bez_wartosci"]:
                opis = "BRAK policzonych wartosci (otworz arkusz w Excelu i zapisz)"
            else:
                opis = "punkty " + (" + ".join(str(len(t["wiersze"])) for t in uk["tabele"])
                                    or "0")
            if cc_excel.plik_blokady(ark["sciezka"]):
                opis += " (otwarty w Excelu — biore ostatnio zapisana wersje)"
            opisy.append(f"{etyk}" + (f" ark. {ark['poz']}" if ark["poz"] else "") + f": {opis}")
            for t in uk["tabele"]:
                szer = max(szer, len(t["kolumny"]))
        print(f"    • {pierwszy['nr_fabr']}" + (f" ({nr_ewid})" if nr_ewid else "")
              + ": " + " | ".join(opisy))
        wiersze.append((pierwszy["nr_fabr"], nr_ewid, arkusze))

    if bez_tabeli:
        print(f"  Pominiete — bez wynikow ({tylko}): {', '.join(bez_tabeli)}")
    if not wiersze:
        print(f"[BLAD] Zaden przyrzad nie ma wynikow ({tylko}).")
        return 1

    zlecenie = next((a["zlecenie"] for k in dane_kompletow for a in k.values()
                     if a["zlecenie"]), "")
    nazwa = nazwa_wyniku(zlecenie, rodzaje)
    tytul = (f"Porównanie wyników — {zlecenie or 'arkusze obliczeniowe'}"
             + (f" · tylko {tylko}" if tylko else ""))
    por = Porownanie(etykiety, szer, tytul)
    for nr_fabr, nr_ewid, arkusze in wiersze:
        por.dodaj_przyrzad(nr_fabr, nr_ewid, arkusze,
                           [a["wyniki"] if a else None for a in arkusze])
    skala, podzialy = por.ustaw_wydruk()
    sciezka = zapisz(por.wb, os.path.join(FOLDER_POROWNANIA, nazwa))
    print(SEP)
    print(f"Zakonczono krok 6b: {sciezka}")
    print(f"  {len(wiersze)} przyrzadow, wydruk A4 pionowo w skali {skala}%, "
          f"stron: {len(podzialy) + 1}.")
    print(SEP)
    return 0


def main():
    return _main_impl()


if __name__ == "__main__":
    sys.exit(main())
