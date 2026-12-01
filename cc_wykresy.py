# -*- coding: utf-8 -*-
"""
cc_wykresy.py — mini-wykresy punktow pomiarowych w arkuszu obserwacji (krok 2).

Na prawo od kazdego punktu, pod wierszem z jego numerem, stoi wykres: co dzialo sie
w komorze przed wybranym oknem i po nim. Te same wykresy sa zebrane na osobnej
zakladce 'Wykresy' — cale wzorcowanie widac wtedy na jednym ekranie, bez skakania
miedzy punktami.

    punkt z wilgotnoscia     -> wilgotnosc wzorcowa %RH,
    punkt tylko-temperatura  -> temperatury czujnikow glownych Pt100
                                (takze gdy nie bylo higrometru wzorcowego).

Wykresy sa natywne (Excel) i wskazuja na komorki arkusza obserwacji. 5 wierszy do
protokolu to kropki na linii: zielone, a dla punktu pomaranczowego — pomaranczowe.
Linia przerywana = zmiana nastawy komory.

Kropki pokazuja wybor kroku 2. Reczna zmiana oznaczen (pod krok 2b) ich nie przesuwa:
Excel nie umie zrobic serii wykresu z koloru komorek.
"""

import datetime
import math

from openpyxl.chart import ScatterChart
from openpyxl.chart.data_source import AxDataSource, NumData, NumDataSource, NumRef, NumVal
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.marker import DataPoint, Marker
from openpyxl.chart.series import SeriesLabel, XYSeries
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText, Text
from openpyxl.chart.title import Title
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.spreadsheet_drawing import AbsoluteAnchor, AnchorMarker, OneCellAnchor
from openpyxl.drawing.text import CharacterProperties, Font, Paragraph, ParagraphProperties, RegularTextRun
from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.utils.datetime import to_excel
from openpyxl.utils.units import cm_to_EMU
from openpyxl.worksheet.properties import PageSetupProperties

ZAKLADKA = "Wykresy"

# Ile czasu widac przed wybranym oknem i po nim; za zmiana nastawy juz tylko chwile.
PRZED = datetime.timedelta(minutes=35)
PO = datetime.timedelta(minutes=30)
PO_ZMIANIE = datetime.timedelta(minutes=5)
# Os Y ma objac odejscia z tego otoczenia okna; dalsze moga wyjsc poza wykres — dzieki
# temu zerwanie stabilnosci nie splaszcza calej reszty do prostej.
OTOCZENIE_OSI_Y = (datetime.timedelta(minutes=15), datetime.timedelta(minutes=7))
# Najmniejsza polowa osi Y: 1% odczytu, ale nie mniej niz 0,5 %RH; temperatura 0,1 st.C.
MIN_POL_RH, MIN_POL_RH_WZGL, MIN_POL_T = 0.5, 0.01, 0.1

SZER_CM, WYS_CM, ODSTEP_CM = 21.0, 8.0, 0.5
KOLUMN_NA_ZAKLADCE = 3
PIERWSZY_WIERSZ = 95          # wyzej stoja duze wykresy szablonu i blok podpisu

KOLORY = ("2A78D6", "EB6834", "1BAF7A", "EDA100")
ZIELONY, POMARANCZ = "2E7D32", "C55A11"
TUSZ, SZARY, SIATKA, RAMKA = "262626", "7F7F7F", "E4E4E1", "D9D9D9"

# Excel nie otworzy wykresu ze zbyt dlugim odwolaniem; przy tylu przerwach w danych
# (komorki 'brak') bierzemy zakres ciagly.
MAKS_CZESCI_ODWOLANIA = 60


def _znaki(sz, kolor=TUSZ, b=False):
    return CharacterProperties(sz=sz, b=b, solidFill=kolor, latin=Font(typeface="Calibri"))


def _tekst(sz=1100, kolor=SZARY):
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=_znaki(sz, kolor)),
                                 endParaRPr=_znaki(sz, kolor))])


def _tytul(linie):
    akapity = [Paragraph(pPr=ParagraphProperties(algn="l", defRPr=_znaki(sz, kolor, b)),
                         r=[RegularTextRun(rPr=_znaki(sz, kolor, b), t=tekst)])
               for tekst, sz, kolor, b in linie]
    t = Title(tx=Text(rich=RichText(p=akapity)), overlay=False)
    t.layout = Layout(manualLayout=ManualLayout(xMode="edge", yMode="edge", x=0.02, y=0.02))
    return t


def odwolanie(arkusz, kolumna, wiersze):
    """
    Odwolanie do podanych wierszy kolumny; przerwy ('brak' zamiast liczby) sa pomijane,
    bo Excel rysuje tekst jako 0 — wykres spadalby w tych miejscach do zera.
    """
    ark, lit = quote_sheetname(arkusz), get_column_letter(kolumna)
    ciagi = []
    for r in wiersze:
        if ciagi and r == ciagi[-1][1] + 1:
            ciagi[-1][1] = r
        else:
            ciagi.append([r, r])
    if len(ciagi) > MAKS_CZESCI_ODWOLANIA:
        ciagi = [[wiersze[0], wiersze[-1]]]
    czesci = [f"{ark}!${lit}${a}" + (f":${lit}${b}" if b > a else "") for a, b in ciagi]
    return czesci[0] if len(czesci) == 1 else "(" + ",".join(czesci) + ")"


def _linia(x, y, nazwa, kolor):
    s = XYSeries(xVal=AxDataSource(numRef=NumRef(f=x)), yVal=NumDataSource(numRef=NumRef(f=y)))
    s.tx = SeriesLabel(v=nazwa)
    s.smooth = False
    s.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill=kolor, w=22225, cap="rnd"))
    s.marker = Marker(symbol="none")
    return s


def _kropki(seria, pozycje, kolor, kolor_linii):
    """Kropki na samej linii — osobna seria dokladalaby wpis do legendy."""
    for p in pozycje:
        seria.dPt.append(DataPoint(
            idx=p, bubble3D=False,
            marker=Marker(symbol="circle", size=8, spPr=GraphicalProperties(
                solidFill=kolor, ln=LineProperties(solidFill="FFFFFF", w=9525))),
            spPr=GraphicalProperties(ln=LineProperties(solidFill=kolor_linii, w=22225, cap="rnd"))))


def _zmiana_nastawy(t, y0, y1):
    def stale(v):
        return NumData(formatCode="General", pt=[NumVal(idx=i, v=x) for i, x in enumerate(v)])
    s = XYSeries(xVal=AxDataSource(numLit=stale([t, t])), yVal=NumDataSource(numLit=stale([y0, y1])))
    s.tx = SeriesLabel(v="zmiana nastawy")
    s.smooth = False
    s.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill=SZARY, w=12700, prstDash="dash"))
    s.marker = Marker(symbol="none")
    return s


def os_y(dol, gora):
    """(min, max, krok) obejmujace [dol, gora] z zapasem, na okraglych kreskach."""
    c, pol = (dol + gora) / 2, max((gora - dol) / 2 * 1.1, 1e-6)
    kroki = (0.02, 0.05, 0.1, 0.2, 0.5, 1, 2, 5, 10, 20, 50, 100)
    krok = next((k for k in kroki if 2 * pol / k <= 5 + 1e-9), kroki[-1])
    return math.floor((c - pol) / krok + 1e-6) * krok, math.ceil((c + pol) / krok - 1e-6) * krok, krok


def _liczba(x, miejsca=1):
    t = f"{x:.{miejsca}f}"
    return t[:-2] if t.endswith(".0") else t


def opis_punktu(ws, data, nr, punkt, kol_rh, kol_t, tol_t=0.5):
    """
    Wszystko, co potrzebne do wykresu jednego punktu (dict) albo None, gdy nie ma czego
    narysowac. `data` — wiersze obserwacji (czas, Tzadana, RHzadana, ...), indeks i
    to wiersz arkusza i + 2. `punkt` = (5 indeksow, powod|None, ...).
    """
    rep, powod = punkt[0], punkt[1]
    t0, t1 = data[rep[0]][0], data[rep[-1]][0]
    tz, rhz = data[rep[-1]][1], data[rep[-1]][2]

    def wart(i, kol):
        v = ws.cell(row=2 + i, column=kol).value
        return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None

    def inna_nastawa(i):
        czas, t, rh = data[i][:3]
        return czas is not None and (rh != rhz or (t is not None and tz is not None
                                                   and abs(t - tz) > tol_t + 1e-9))

    zmiana = next((i for i in range(rep[-1] + 1, len(data)) if inna_nastawa(i)), None)
    koniec = t1 + PO
    if zmiana is not None:
        koniec = min(koniec, data[zmiana][0] + PO_ZMIANIE)
    # Tylko wiersze z data jako DATA: os czasu nie przyjmie tekstu.
    pola = [i for i, d in enumerate(data)
            if d[0] is not None and t0 - PRZED <= d[0] <= koniec
            and isinstance(ws.cell(row=2 + i, column=1).value, datetime.datetime)]

    z_rh = bool(rhz) and kol_rh is not None and any(wart(i, kol_rh) is not None for i in rep)
    if z_rh:
        kandydaci, jedn, miejsca = [("wilgotność wzorcowa", kol_rh)], "%RH", 1
    else:
        kandydaci, jedn, miejsca = kol_t, "°C", 2
    serie = []
    for nazwa, kol in kandydaci:
        wiersze = [i for i in pola if wart(i, kol) is not None]
        kropki = [wiersze.index(i) for i in rep if i in wiersze]
        if kropki:
            w_rep = [wart(i, kol) for i in rep if i in wiersze]
            serie.append({"nazwa": nazwa, "kol": kol, "wiersze": [2 + i for i in wiersze],
                          "kropki": kropki, "srednia": sum(w_rep) / len(w_rep),
                          "rozrzut": max(w_rep) - min(w_rep),
                          "otoczenie": [wart(i, kol) for i in wiersze
                                        if t0 - OTOCZENIE_OSI_Y[0] <= data[i][0] <= t1 + OTOCZENIE_OSI_Y[1]
                                        and (zmiana is None or i < zmiana)]})
    if not serie:
        return None

    srednie = [s["srednia"] for s in serie]
    pol = max([MIN_POL_T if not z_rh else max(MIN_POL_RH, MIN_POL_RH_WZGL * srednie[0])]
              + [abs(v - s["srednia"]) for s in serie for v in s["otoczenie"]])
    y0, y1, krok = os_y(min(srednie) - pol, max(srednie) + pol)
    if z_rh and y0 < 100 < y1 and all(v <= 100 for s in serie for v in s["otoczenie"]):
        y1 = 100                  # skala ponad 100 %RH nic nie znaczy
    widac_zmiane = zmiana is not None and data[zmiana][0] <= koniec
    return {
        "nr": nr, "powod": powod, "jedn": jedn, "miejsca": miejsca, "serie": serie,
        "co": "wilgotność" if z_rh else "temperatura",
        "nastawa": (f"{_liczba(tz)} °C" if tz is not None else "")
                   + (f" / {_liczba(rhz)} %RH" if rhz else ""),
        "t0": t0, "t1": t1, "wiersz": 2 + rep[0],
        "czas_od": data[pola[0]][0], "czas_do": data[pola[-1]][0],
        "zmiana": data[zmiana][0] if widac_zmiane else None,
        "os_y": (y0, y1, krok),
    }


def wykres(arkusz, p):
    """Wykres Excela punktu opisanego przez opis_punktu()."""
    ch = ScatterChart(scatterStyle="lineMarker")
    ch.style = 2
    ch.roundedCorners = False
    ch.varyColors = False         # inaczej pojedyncza seria dostaje legende po punktach
    kolor = POMARANCZ if p["powod"] else ZIELONY
    y0, y1, krok_y = p["os_y"]
    for j, s in enumerate(p["serie"]):
        kol_linii = KOLORY[j % len(KOLORY)]
        seria = _linia(odwolanie(arkusz, 1, s["wiersze"]), odwolanie(arkusz, s["kol"], s["wiersze"]),
                       s["nazwa"], kol_linii)
        _kropki(seria, s["kropki"], kolor, kol_linii)
        ch.series.append(seria)
    if p["zmiana"] is not None:
        ch.series.append(_zmiana_nastawy(to_excel(p["zmiana"]), y0, y1))

    def hm(t):
        return (t + datetime.timedelta(seconds=30)).strftime("%H:%M")
    rozrzut = max(s["rozrzut"] for s in p["serie"])
    ch.title = _tytul([
        (f"Punkt {p['nr']}:  {p['nastawa']}  —  {p['co']} [{p['jedn']}]", 1400, TUSZ, True),
        (f"{p['t0']:%d.%m.%Y}, {hm(p['t0'])}–{hm(p['t1'])}, rozrzut 5 wierszy: "
         f"{rozrzut:.{p['miejsca']}f} {p['jedn']}"
         + ("   UWAGA: punkt pomarańczowy" if p["powod"] else ""),
         1100, POMARANCZ if p["powod"] else SZARY, False)])

    ax, ay = ch.x_axis, ch.y_axis
    ax.delete = ay.delete = False
    krok_x = 5 / 1440
    ax.scaling.min = math.floor(to_excel(p["czas_od"]) / krok_x + 1e-6) * krok_x
    ax.scaling.max = math.ceil(to_excel(p["czas_do"]) / krok_x - 1e-6) * krok_x
    ax.majorUnit = krok_x
    ay.scaling.min, ay.scaling.max, ay.majorUnit = round(y0, 4), round(y1, 4), krok_y
    ax.number_format, ay.number_format = "hh:mm", "0.00" if krok_y < 0.1 else "0.0"
    ax.numFmt.sourceLinked = ay.numFmt.sourceLinked = False
    ax.majorGridlines = None
    ay.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=SIATKA, w=6350))
    ax.tickLblPos = ay.tickLblPos = "low"
    ax.majorTickMark, ay.majorTickMark = "out", "none"
    ax.crosses = ay.crosses = "min"
    ax.spPr = GraphicalProperties(ln=LineProperties(solidFill="BFBFBF", w=9525))
    ay.spPr = GraphicalProperties(ln=LineProperties(noFill=True))
    ax.txPr = ay.txPr = _tekst()
    if len(ch.series) == 1:
        ch.legend = None          # jedna linia — nazywa ja tytul
    else:
        ch.legend.position = "b"
        ch.legend.overlay = False
        ch.legend.txPr = _tekst(1100, "404040")
    ch.graphical_properties = GraphicalProperties(solidFill="FFFFFF",
                                                  ln=LineProperties(solidFill=RAMKA, w=9525))
    return ch


def dodaj_wykresy(wb, ws, data, punkty, kol_rh, kol_t, n_kol, tol_t=0.5):
    """
    Wykres na prawo od kazdego punktu + zakladka z kompletem wykresow.

    punkty — wynik analyze_and_highlight; kol_rh / kol_t — kolumny arkusza (1-based):
    %RH albo None oraz [(nazwa czujnika, kolumna)]; n_kol — ile kolumn zajmuja dane.
    Zakladka stoi ZA obserwacja: krok 2b czyta pierwszy arkusz pliku.
    Zwraca liczbe narysowanych punktow.
    """
    opisy = [o for o in (opis_punktu(ws, data, nr, p, kol_rh, kol_t, tol_t)
                         for nr, p in enumerate(punkty, 1)) if o]
    if not opisy:
        return 0
    rozmiar = (cm_to_EMU(SZER_CM), cm_to_EMU(WYS_CM))
    for p in opisy:
        ch = wykres(ws.title, p)
        # Kolumna za danymi to numer punktu, kolejna — uwaga; w niej tez alternatywne okno.
        ch.anchor = OneCellAnchor(
            _from=AnchorMarker(col=n_kol + 2, row=max(p["wiersz"] + 1, PIERWSZY_WIERSZ) - 1),
            ext=XDRPositiveSize2D(*rozmiar))
        ws.add_chart(ch)

    zak = wb.create_sheet(ZAKLADKA)
    zak.sheet_view.showGridLines = False
    zak.sheet_view.zoomScale = zak.sheet_view.zoomScaleNormal = 70
    zak.page_setup.orientation, zak.page_setup.paperSize = "landscape", 9
    rzedow = math.ceil(len(opisy) / KOLUMN_NA_ZAKLADCE)
    zak.page_setup.fitToWidth, zak.page_setup.fitToHeight = 1, math.ceil(rzedow / 5)   # 5 rzedow = strona A4
    zak.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    for j, p in enumerate(opisy):
        ch = wykres(ws.title, p)
        x = ODSTEP_CM + (j % KOLUMN_NA_ZAKLADCE) * (SZER_CM + ODSTEP_CM)
        y = ODSTEP_CM + (j // KOLUMN_NA_ZAKLADCE) * (WYS_CM + ODSTEP_CM)
        ch.anchor = AbsoluteAnchor(pos=XDRPoint2D(cm_to_EMU(x), cm_to_EMU(y)),
                                   ext=XDRPositiveSize2D(*rozmiar))
        zak.add_chart(ch)
    return len(opisy)
