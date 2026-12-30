# Generator arkuszy i protokołów wzorcowania (CC / CC‑04)

Zestaw skryptów **Python** automatyzujący pełny obieg wzorcowania termohigrometrów, termometrów
i przetworników w akredytowanym laboratorium pomiarowym: od surowych logów przyrządów, przez analizę
stabilności i protokoły, po arkusze obliczeniowe **Excel** i świadectwa **Word** — spięty
desktopowym panelem **PySide6** i spakowany w jeden plik `ProtokolCC.exe`.

> 📘 **Instrukcja użytkownika** (19 rozdziałów, 13 schematów, wszystkie ustawienia):
> [`DOKUMENTACJA/instrukcja-uzytkownika.html`](DOKUMENTACJA/instrukcja-uzytkownika.html) · [PDF](DOKUMENTACJA/instrukcja-uzytkownika.pdf)
>
> 🎞️ **Prezentacja** (19 slajdów A4, do pokazania zespołowi):
> [`DOKUMENTACJA/prezentacja-skrypty.html`](DOKUMENTACJA/prezentacja-skrypty.html) · [PDF](DOKUMENTACJA/prezentacja-skrypty.pdf)
>
> 🛠️ **Dokumentacja techniczna** (architektura, kontrakty danych, Excel COM, spis funkcji):
> [`DOKUMENTACJA/infografika-projektu.html`](DOKUMENTACJA/infografika-projektu.html)
>
> Tabele ustawień, modułów i funkcji generuje z kodu `DOKUMENTACJA/aktualizuj_dokumentacje.py` —
> uruchom go po zmianach (aktualizuje też tabelę modułów poniżej).

---

## 🗺️ Obieg — pięć kroków (+ arkusze porównawcze)

```mermaid
flowchart LR
  LOG["Logi przyrządów<br/>csv · xlsx · txt · pdf · log"] --> K1["1 · Analiza logów<br/>analizuj_excele.py"]
  K1 --> WYN[("wyniki/<br/>zlecenie_serial.xlsx")]
  TXT["TXT multimetru<br/>CC / CC-04"] --> K2["2 · Obserwacja<br/>generuj_obserwacje.py"]
  PZ["PZ (PDF)"] --> K2
  WYN --> K2
  K2 --> OBS[("Obserwacja")]
  K2 --> PROT[("Protokół<br/>Strona 1·2·3")]
  OBS -. poprawione ręcznie .-> K2b["2b · Protokół z obserwacji<br/>protokol_z_obserwacji.py"]
  K2b --> PROT
  POM["Pom. nr 9"] --> K4["4 · Warunki<br/>wypelnij_warunki.py"]
  K4 --> PROT
  PROT --> K3["3 · Arkusze i Word<br/>generuj_arkusze.py"]
  PZ --> K3
  K3 --> ARK[("Arkusze obliczeniowe")]
  K3 --> SW[("Świadectwa .docx")]
  ARK -. uzupełnione .-> K5["5 · Świadectwa z arkuszy<br/>generuj_swiadectwa.py"]
  K5 --> SW
  PROT -. z powtórzeniami .-> K6["6 · Arkusze porównawcze<br/>generuj_porownanie.py"]
  K6 --> POR[("Etap_6_porownanie/<br/>arkusze ze wszystkimi punktami")]
  ARK -. komplety w podfolderach .-> K6b["6b · Porównanie wyników<br/>porownaj_wyniki.py"]
  K6b --> PWY[("Etap_6b_porownanie_wynikow/<br/>porównanie wyników.xlsx")]
  classDef in fill:#dbeafe,stroke:#2563eb,color:#1e3a8a;
  classDef xf fill:#fef3c7,stroke:#d97706,color:#7c2d12;
  classDef out fill:#dcfce7,stroke:#16a34a,color:#14532d;
  class LOG,TXT,PZ,POM in
  class K1,K2,K2b,K3,K4,K5,K6,K6b xf
  class WYN,OBS,PROT,ARK,SW,POR,PWY out
```

| Krok | Wejście | Wynik |
|---|---|---|
| **1 · Analiza logów** | logi w `excel_do_analizy/` (11+ formatów) | `wyniki/<zlecenie>_<serial>…xlsx` — `Czas \| t \| RH`, zestawienie |
| **2 · Obserwacja** | TXT multimetru, `wyniki/`, PZ, Zestawienie, (pliki 1586A przetworników) | obserwacja z oknami punktów, protokół (Strona 1–3) |
| **2b · Protokół z obserwacji** | obserwacja z punktami poprawionymi ręcznie, te same TXT, `wyniki/`, PZ | protokół od nowa z TYCH punktów, oznaczenia w wynikach i zestawieniu na nowo |
| **3 · Arkusze i Word** | protokół, szablony, Wzory/Obliczenia, Pom. nr 9 | arkusz obliczeniowy na przyrząd, świadectwa Word |
| **4 · Warunki** | protokół, Pom. nr 9 | t/RH pomieszczenia (F/G) dla każdego punktu |
| **5 · Świadectwa z arkuszy** | uzupełnione arkusze w `Etap_5_ark_obl_to_word/` | świadectwa obok arkuszy |
| **6 · Arkusze porównawcze** | protokół(y) z powtórzeniami i przekładkami w `Etap_6_porownanie/`, szablon z kroku 3 | w tym samym folderze — arkusz na przyrząd z zakładką dla KAŻDEGO powtórzenia, bez świadectw |
| **6b · Porównanie wyników** | komplety gotowych arkuszy obliczeniowych, każdy w swoim podfolderze `Etap_6b_porownanie_wynikow/` (np. `1 CC-04`, `2 CC`) | `<zlecenie> - porównanie wyników.xlsx` — „Wyniki” każdego przyrządu obok siebie, kilka przyrządów na stronę A4 |

Typy przyrządów w kroku 3: **termohigrometr / termometr**, **przetwornik** (wyjście mA/V: t, RH, t + RH),
**przyrząd z wyświetlaczem i wyjściem** (jeden arkusz `TH + Przetwornik`, świadectwo z pięcioma tabelami).

---

## 🖥️ Panel sterujący — jak się go używa

Okno prowadzi przez obieg krok po kroku (lewa listwa), a każdy krok ma własny formularz:

| Strona | Co robisz |
|---|---|
| **Przygotowanie** | Lista kontrolna plików wejściowych z ich **wiekiem** — `Wzory.xls` sprzed wielu dni dostaje pomarańczowe „ZAKTUALIZUJ przed uruchomieniem”. |
| **1 · Analiza logów** | Zaznaczanie plików z `excel_do_analizy/` (wybór zapamiętywany, nowe pliki niezaznaczone). |
| **2 · Obserwacja** | Zaznaczanie plików TXT multimetru; podpisy, szablony, PZ, filtr, zdjęcia; **2a · Przetworniki** — pliki 1586A i karty przetworników. |
| **2b · Protokół z obserwacji** | Wybór obserwacji (lista tylko z plikami „obserwacje”), pliki TXT (puste = dobrane po czasie obserwacji), podgląd protokołu do przebudowy, instrukcja oznaczania. |
| **3 · Arkusze i Word** | Protokół, szablony, etapy, numer i numeracja świadectw, higrometr K18, podpisy, czujniki komór, szablony Word. |
| **4 · Warunki środowiskowe** | Protokół i czujnik pomieszczenia. |
| **5 · Świadectwa z arkuszy** | Folder arkuszy, numer początkowy, numeracja. |
| **6 · Arkusze porównawcze** | Folder kroku 6, zaznaczenie protokołu (lub kilku) z tego folderu, szablon, wybór przyrządów (`2, 5, 21-24`), szare komórki. |
| **Zaawansowane** | Okno analizy, suszenie, korekta zegara, filtr kolorów, pliki linkowane, stabilność Excela. |

Na dole: **Log** (na żywo, kolorowany, zapisywany do pliku) i **Utworzone pliki** (co powstało/zmieniło się,
jakie ma zakładki). Każdy krok uruchamia się **własnym przyciskiem**; przed startem panel pokazuje listę
zastrzeżeń (brak plików, niezaznaczone logi, istniejący protokół…). Nadpisywane pliki trafiają do
`kopie_zapasowe/`, a plik otwarty w Excelu jest najpierw zapisywany i zamykany. **Jeden krok naraz** —
dwa przebiegi kroku 3 zamykają sobie nawzajem Excele.

## ▶️ Uruchamianie — jeden exe, osiem trybów

Panel uruchamia kroki jako podprocesy. W zamrożonym `.exe` ten sam plik pełni rolę panelu i kroku —
o trybie decyduje `CC_WORKER`: puste = panel, `analiza`, `obserwacje`, `protokol_obs`, `arkusze`, `warunki`, `swiadectwa`, `porownanie`.

```mermaid
sequenceDiagram
  participant U as Uzytkownik
  participant G as Panel (app_gui)
  participant W as Krok (worker)
  U->>G: Uruchom krok N
  G->>G: cc_ustawienia.json + kontrola danych
  G->>W: QProcess, env = cc_config.do_env(...) + CC_WORKER
  W-->>G: stdout na zywo (Log)
  W-->>G: kod wyjscia (0 = OK, 1 = BLAD)
```

---

## 🔗 Interakcje danych — Strona 2 ↔ Strona 3

```mermaid
flowchart LR
  subgraph P["Protokol (jeden plik xlsx)"]
    S2["Strona 2<br/>tabela przyrzadow B:J, K/L, O"]
    S3["Strona 3<br/>pomiary + srodowisko Q/R lub S/T"]
  end
  WYN["wyniki/&lt;serial&gt;_wynik.xlsx"]
  PZ["PZ + Zestawienie"]
  TXT["TXT multimetru"]
  TXT --> S3
  WYN -->|"dopasowanie po czasie"| S3
  PZ -->|"match serial = nazwa pliku wyniku"| S2
  S3 -->|"serial - kolumna (kolejnosc)"| S2
  S2 --> KOP["Kopie: E5=wytworca, E6=typ, G6=serial, K18=higrometr"]
  S3 --> KOP
  S2 --> DOC["Word: [wytworca][typ][nr_fabr][nr_ewid][uzytkownik]"]
  S3 --> DOC

  classDef in fill:#dbeafe,stroke:#2563eb,color:#1e3a8a;
  classDef xf fill:#fef3c7,stroke:#d97706,color:#7c2d12;
  classDef out fill:#dcfce7,stroke:#16a34a,color:#14532d;
  class WYN,PZ,TXT in
  class KOP,DOC xf
  class S2,S3 out
```

**Reguła sprzężenia:** i‑ty przyrząd na Stronie 2 (wiersz 11+i) odpowiada i‑tej parze kolumn
pomiarowych na Stronie 3 (S:T, U:V… dla CC‑04). Liczba przyrządów = liczbie kolumn pomiarowych.
Rozdzielczość K/L: z Zestawienia (producent+typ), a gdy brak — z wahania cyfr po przecinku w danych.

---

## 📦 Moduły

<!-- AUTO:moduly_md -->
| Plik | Linie | Funkcje | Rola |
|---|---:|---:|---|
| `analizuj_excele.py` | 2067 | 61 | Universal Excel/CSV parser for temperature & humidity data loggers. |
| `app_entry.py` | 104 | 3 | punkt wejscia zamrozonej aplikacji (PyInstaller, jeden .exe). |
| `app_gui.py` | 1442 | 64 | panel sterujacy calym obiegiem wzorcowania (PySide6). |
| `cc_config.py` | 835 | 16 | jedno zrodlo prawdy o ustawieniach calego obiegu. |
| `cc_excel.py` | 360 | 19 | wlasne instancje Excela: uruchomienie i PEWNE zamkniecie. |
| `cc_kopia.py` | 57 | 2 | kopia zapasowa pliku PRZED jego nadpisaniem. |
| `cc_szablon_przetwornika.py` | 536 | 21 | szablon arkusza obliczeniowego dla PRZETWORNIKA. |
| `cc_widgets.py` | 1391 | 79 | elementy interfejsu panelu (app_gui.py). |
| `cc_widok.py` | 145 | 4 | jedno miejsce, w ktorym ustalamy WYGLAD OKNA gotowego pliku .xlsx. |
| `cc_wykresy.py` | 305 | 16 | mini-wykresy punktow pomiarowych w arkuszu obserwacji (krok 2). |
| `generuj_arkusze.py` | 5617 | 176 | Automatyczne tworzenie kopii arkuszy obliczeniowych na podstawie pliku protokołu. |
| `generuj_obserwacje.py` | 5406 | 166 | Tworzy arkusz obserwacji CC na podstawie pliku TXT z danymi pomiarowymi. |
| `generuj_porownanie.py` | 557 | 19 | KROK 6: arkusze obliczeniowe porownawcze. |
| `generuj_swiadectwa.py` | 449 | 20 | krok 5: swiadectwa Word z GOTOWYCH arkuszy obliczeniowych. |
| `porownaj_wyniki.py` | 899 | 47 | KROK 6b: porownanie wynikow arkuszy obliczeniowych. |
| `protokol_z_obserwacji.py` | 25 | 1 | KROK 2b: protokol z poprawionej obserwacji. |
| `pz_dane.py` | 1831 | 73 | wspolny modul do wczytywania danych przyrzadow z: |
| `wypelnij_warunki.py` | 177 | 4 | krok 4: warunki srodowiskowe w protokole. |
| `testy/` | — | 1202 testów | 72 plików `test_*.py` (unittest) |
<!-- /AUTO:moduly_md -->

## 📥 Obsługiwane formaty loggerów (`analizuj_excele.py`)

`tempmate (PDF)` · `PuTTY/Vaisala (.log)` · `Rotronic HW4` · `ALMEMO` · `Comet/TFA` ·
`xTHERM (COM)` · `HOBO` · `Aranet` · `ElogVis` · generyczny `CSV` / `TXT` / `Excel`.

Generyczny parser radzi sobie też z plikami, w których nagłówek danych stoi **pod blokiem
opisowym loggera** (np. `KH30`), oraz z kanałami nazwanymi ogólnie (`Ch1_Value | Ch1_Unit`),
gdzie wielkość rozpoznawana jest po **jednostce** w sąsiedniej kolumnie. Gdy czas podany jest
i w UTC, i lokalnie — do wyniku trafia **czas lokalny**.
Wynik zawsze znormalizowany: **`Czas | Temperatura [°C] | Wilgotność [%RH]`**.

## 🔌 Kontrakt env‑var (GUI ↔ workery)

**Nie ma już potrzeby edytowania skryptów w Notatniku.** Wszystkie ustawienia (94)
opisuje rejestr w [`cc_config.py`](cc_config.py) (typ, wartość domyślna, etykieta,
opis, krok obiegu, poziom podstawowy/zaawansowany). Panel buduje z niego formularze
automatycznie, zapisuje wybory do `cc_ustawienia.json` i przekazuje je workerowi
przez zmienne środowiskowe. Stałe w skryptach pełnią rolę **wartości domyślnych** —
uruchomienie `python generuj_obserwacje.py` bez panelu działa jak dawniej.

| Prefiks | Zakres | Przykłady |
|---|---|---|
| `CC_WORKER` | tryb exe | `analiza` / `obserwacje` / `protokol_obs` / `arkusze` / `warunki` / `swiadectwa` / `porownanie` / `porownanie_wynikow` / (puste = GUI) |
| `CC_*` | wspólne | `CC_FOLDER`, `CC_PROTOKOL`, `CC_SZABLON`, `CC_PZ_FOLDER`, `CC_ZESTAWIENIE` |
| `ANL_*` | krok 1 — analiza | `ANL_PLIKI`, `ANL_INPUT`, `ANL_OUTPUT`, `ANL_DEBUG` |
| `OBS_*` | krok 2 — obserwacja | `OBS_TXT_FILES`, `OBS_PODPIS`, `OBS_STAB_PO_RH`, `OBS_PROG_T`, `OBS_KOREKTA_ZEGARA`, `OBS_FOTO`, `OBS_FOTO_ZRODLO`, `OBS_FOTO_CEL`, … |
| `POR_*` | krok 6 — arkusze porównawcze | `POR_PROTOKOLY`, `POR_SZABLON`, `POR_PRZYRZADY`, `POR_SZARE`, `POR_FOLDER` |
| `PW_*` | krok 6b — porównanie wyników | `PW_FOLDER`, `PW_WILGOTNOSC`, `PW_TEMPERATURA` |
| `GEN_*` | krok 3 — arkusze/Word | `GEN_EXCEL`, `GEN_WORD`, `GEN_POMIJAJ_PUSTE`, `GEN_NR_SW`, `GEN_NR_SW_WG_EWID`, `GEN_K18_CC`, `GEN_PODPIS_1`, `GEN_MAP_CC04`, `GEN_KOLOR_AKT`, … |

Konwersję typów robią helpery `cc_config.flaga / liczba / calk / tekst / minuty /
lista / tabela / sciezka` — niepoprawna wartość cofa się do domyślnej zamiast wywalać skrypt.

---

## 🚀 Uruchomienie

```powershell
# Z źródła (panel GUI):
.venv\Scripts\python.exe app_gui.py

# Pojedyncze skrypty:
.venv\Scripts\python.exe analizuj_excele.py            # excel_do_analizy/ -> wyniki/
.venv\Scripts\python.exe generuj_obserwacje.py         # TXT -> obserwacja + protokol
.venv\Scripts\python.exe generuj_arkusze.py            # protokol -> kopie + Word

# Budowa jednego .exe:
powershell -ExecutionPolicy Bypass -File build.ps1     # -> dist\ProtokolCC.exe
```

### 🧪 Testy

```powershell
# Wszystko (z krokiem 3 — uruchamia Excel, ok. 3 min):
.venv\Scripts\python.exe -m unittest discover -s testy -t testy

# Szybko, bez Excela:
$env:CC_TESTY_SZYBKIE=1; .venv\Scripts\python.exe -m unittest discover -s testy -t testy
```

**1202 testów** na czystym `unittest` (bez dodatkowych zależności), w tym pełny
obieg 1 → 2 → 3 na prawdziwym pomiarze 188. Wszystko dzieje się w
`testy/_piaskownica/` — testy nie dotykają plików projektu. Szczegóły:
[`testy/README.md`](testy/README.md).

Najważniejszy jest `testy/test_kontrakt.py`: pilnuje, że **każde** ustawienie
widoczne w panelu naprawdę zmienia stałą w skrypcie (i że bez panelu obowiązuje
wartość domyślna). Dodanie ustawienia do rejestru bez podłączenia go do skryptu
wywala suite.

**Wymagania środowiska:** Windows 10/11, zainstalowany **Excel** (xlwings/COM),
dostęp do sieciowego `\\plum4\LabPomiarowe\Wzory.xls`. Zależności: `requirements.txt`
(`openpyxl · xlwings · python-docx · PySide6 · pandas · pypdf`).

### Sterowanie etapami (`generuj_arkusze.py`)

Przełączniki `Generuj arkusze Excel` / `Generuj swiadectwa Word` w kroku 3 panelu
(env `GEN_EXCEL` / `GEN_WORD`): `wł/wł` = pełny obieg · `wł/wył` = tylko Excel ·
`wył/wł` = Word z już istniejących kopii.

### Warianty protokołu CC‑04

- Kolumny E/F na Stronie 3: CC = `Q/R`, CC‑04 = `S/T` (kolejne kopie +2 w prawo).
- Typ CC‑04 z wiersza 14 (`S:T14`…): tagi `LG` / `LD` / `PD` / `PG` → stałe `K11–K17`
  (Pt100‑09/01/18/13, 1586A‑02, …).

### 👁️ Wygląd pliku wynikowego — pasek zakładek

> **Zasada: każdy `.xlsx`, który oddajemy użytkownikowi, przechodzi na końcu przez
> [`cc_widok.py`](cc_widok.py) → `wymus_widok()`.** Jedno wywołanie na plik,
> **po wszystkich zapisach — także tych przez Excel COM.**

Chodzi o trzy atrybuty w `xl/workbook.xml`:

| Atrybut | Znaczenie | Co ustawiamy |
|---|---|---|
| `tabRatio` | szerokość paska zakładek (0–1000) kosztem paska przewijania | `GEN_TAB_RATIO` × 1000 (domyślnie **850**) |
| `firstSheet` | od której zakładki zaczyna się widoczny pasek | **0** — zawsze od pierwszej |
| `activeTab` | zakładka otwarta po wczytaniu | bez zmian (kopia otwiera się na `Wyniki`) |

**Dlaczego tak, a nie przez okno Excela.** Objaw — po otwarciu pliku widać jedną
zakładkę, a resztę trzeba odsłonić przeciągając suwak w lewo — wracał dwiema drogami:

1. **Protokół gubił `tabRatio`.** Krok 3 otwiera protokół przez COM (wpisanie F/G do
   Strony 3) i przy zapisie Excel przepisuje `<workbookView>` po swojemu, kasując ten atrybut.
2. **Kopie gubiły `firstSheet`.** Przewijanie szło przez żywe okno
   (`Windows(1).ScrollWorkbookTabs`) i bywało nieskuteczne — w jednym przebiegu dwie
   kopie z czterech wychodziły z `firstSheet=6`, czyli paskiem przewiniętym na sam
   koniec, do zakładki `Wyniki`.

Dlatego poprawka jest **chirurgiczna i deterministyczna**: `.xlsx` to archiwum ZIP,
więc podmieniamy w nim jedną część — `xl/workbook.xml`. Reszta zostaje bajt w bajt,
razem z **zapamiętanymi wynikami formuł** (ponowny zapis przez `openpyxl` skasowałby
ten cache, a świadectwa Word czytają właśnie policzone wartości).

**Gdzie to jest wpięte** — dwa miejsca, oba „na końcu":

- `generuj_obserwacje.py` → `_zapisz_bezpiecznie()` — jedyny punkt zapisu kroku 2,
  więc obejmuje arkusz obserwacji, protokół i zestawienie pomiarów.
- `generuj_arkusze.py` → koniec `_main_impl()` — protokół + wszystkie kopie, po Etapie 7.
  W logu: `[Widok] Pasek zakładek ustawiony w N z M plików`.

**Dodając nowy plik wynikowy** — wywołaj `cc_widok.wymus_widok(ścieżka, TAB_RATIO)`
jako ostatni krok, po zapisie. Testy: [`testy/test_widok_zakladek.py`](testy/test_widok_zakladek.py)
oraz `test_obieg.py::test_3_pasek_zakladek_widoczny_w_kazdym_pliku`.

## 🆕 Ostatnie usprawnienia

- **Krok 1: Comet Multilogger — każda sonda do osobnego pliku** (zlecenie 269): eksport COMET Vision
  (arkusz `Measured_Values`) ma trzy sondy w jednej tabeli ze wspólną kolumną czasu, numer sondy na
  początku nagłówka kanału (`24830439 RH %`, `24830439 T °C`). Krok 1 robił z tego jeden plik
  (pierwsze kolumny T i RH) nazwany numerem loggera. Teraz kanały są grupowane po numerze sondy
  i każda sonda dostaje własny plik wyników nazwany swoim numerem — tak jak w PZ
  (`kanaly_wg_numerow_przyrzadow`, test `test_multilogger_sondy.py`).
- **Kroki 3 i 5: dane przyrządu w świadectwie z PZ** (zlecenie 264, Dostmann H560 odczytywany ze zdjęć):
  Strona 2 wpisana ręcznie miała wytwórcę „GmbH” i nr ewid. 14952 jako nr fabryczny, a świadectwo brało
  dane ze Strony 2 (PZ tylko do pustych pól). Teraz, gdy przyrząd jest w PZ (po numerze z nazwy kopii,
  kol. E albo F, także bez ukośników), wytwórca, typ, nr fabryczny i ewidencyjny idą z PZ — jak przy
  wypełnianiu Strony 2 w kroku 2 (typ bez nazwy producenta). Przyrząd bez nr fabrycznego traci fragment
  „, nr fabr.: …”. Każda różnica ze Stroną 2 w logu: `[Word] ...: wytworca ze Strony 2 'GmbH' -> z PZ ...`.
- **Kroki 3 i 5: warunki środowiskowe z nowego Wzory.xls** (wersja z 16.12.2026): arkusz „Środowiskowe”
  jest chroniony, a blok obliczeń przesunięty o 18 wierszy (dane od B133 zamiast B115, pomieszczenie
  G134, wyniki L155/N155 i L156/N156). Stałe adresy kończyły się błędem i świadectwa dostawały
  „Temperatura otoczenia: (— ÷ —) °C”. Ochrony nie zdejmujemy — komórki wejściowe (B/C od 133,
  G134, G135) są odblokowane, a wyniki L/N 155–156 to formuły; adresy szukane po etykietach („DANE Z POMIARÓW”, „POMIESZCZENIE:”, „POMIARY:”,
  „Temperatura otoczenia”, „Wilgotność”); bez etykiet — dawne adresy.
- **Krok 2: zdjęcia punktów — po jednym na każdą z 5 minut** (zlecenie 242/262, punkt 7): aparat robi
  zdjęcie co minutę na :31, a zdjęcie szukane było do czasu WIERSZA multimetru (z jego sekundami). Dwa
  wiersze trafiały w to samo zdjęcie, duplikat odpadał — w folderze punktu były 4 zdjęcia (02:21, 22, 24,
  26) zamiast 5. Teraz celem są pełne minuty punktu (jak przy loggerach): najpierw zdjęcie zrobione w tej
  minucie, inaczej najbliższe wolne w `OBS_FOTO_TOL`; jedno zdjęcie nie idzie do dwóch minut.
- **Krok 2: wszystkie punkty wsadu** (`OBS_WSZYSTKIE_PUNKTY`, domyślnie włączone; zlecenie 242/262,
  CC-04, 17–21.12): zakres był przejechany dwa razy (23/10, 30, 60, 84,5, 60 i drugi raz 23/15, 60,
  84,5, 60, potem 10 i 35 °C), a krok 2 brał po JEDNYM segmencie na punkt z PZ — protokół miał 6 z 11
  punktów, choć przyrządy odczytywane ze zdjęć bywają tylko w niektórych przejściach. Teraz do protokołu
  idą wszystkie stabilne punkty poza suszeniem: segment zaraz po powrocie z histerezy (23/60 → 23/85 →
  23/60 → suszenie) oraz postój na końcu pliku. Samo suszenie nie liczy się jako histereza (suszenie
  23/10 „wracało” do 23/10 z początku pliku i gubiło następny punkt 23/15). Każdy punkt dostaje punkt
  z PZ najbliższy odczytowi komory (także powtórzenia); punkt spoza PZ — własną nastawę, więc przyrządy
  z PZ mają tam szare odczyty. Wyłączone ustawienie = dawny wybór po jednym punkcie na punkt z PZ.
- **Krok 2: pliki TXT z OdczytTH 2.13** (`243_LA_TH_2026-12-15 13.16.txt`): numer zlecenia stoi teraz
  PRZED datą, a krok 2 znał tylko `2026-12-11 13.13_263.txt` i przerywał się na „Nierozpoznany format
  nazwy pliku”. Rozpoznawane są oba układy (także `242, 265_LA_TH_...` i kopie `... (2).txt`), a gdy
  nazwa ma jeszcze inny układ — numer z linii `Zlecenie:` w nagłówku pliku. Kilka TXT sortowane po
  dacie z nazwy w obu układach; panel tak samo rozpoznaje protokół do nadpisania. Treść 2.13 (tabulatory,
  czas bez sekund `15.12.2026 13:17`, kanały przetwornika Ch001/Ch221/Ch222) czytała się dobrze —
  kolumny idą po nagłówku — ale czas trafiał do arkusza obserwacji jako TEKST, przez co nie powstawały
  wykresy punktów. `to_value` zamienia teraz na datę każdy układ z `_DT_FORMATS`.
- **Krok 1: CSV z separatorem na końcu wiersza** (zlecenie 265, TFA Dostmann 30.3039.IT, plik
  `085153.csv`): wiersze danych kończą się `;`, a nagłówek nie — pandas robiła wtedy z kolumny czasu
  indeks i przesuwała resztę o jedną (w „Timestamp” lądowała temperatura), więc plik był pomijany jako
  „Brak prawidłowych danych”. Drugi eksport tego typu (`04-102.csv`, bez `;` na końcu) czytał się dobrze.
  `read_csv_robust` i odczyt CSV z blokiem opisowym czytają teraz z `index_col=False`.
- **Numery przyrządów bez ukośników w nazwie pliku** (zlecenie 263, LAB-EL LB-706B, nr ewid.:
  DNW/PP/007/WS): ukośnika nie da się wpisać w nazwę pliku, więc plik loggera nazywa się np.
  `DNWPP007WS` — i krok 2 nie znajdował przyrządu w PZ (Strona 2 tylko z numerem z nazwy pliku, bez
  wytwórcy i typu). Mapy PZ (`pz_dane.MapaNumerow`) przy braku dokładnego klucza szukają teraz po numerze
  bez znaków (`/`, `-`, `.`, `_`); gdy taki klucz pasuje do dwóch różnych przyrządów — nie zgadują.
  Ostrzeżenie „przyrząd z PZ bez pliku” też porównuje numery bez znaków (nr fabryczny i ewidencyjny).
  Numer różny o JEDEN znak (`DNWPP006WS` przy `DNW/PP/007/WS` w PZ) nie jest dopasowywany — to może być
  inny przyrząd klienta — ale log kroku 2 podpowiada: `[UWAGA] W PZ jest podobny numer: ...`.
- **Krok 3: nazwy zakładek wg PZ zlecenia przyrządu** (protokół 247, komora CC, SV-1962 ze zlecenia 242):
  nazwy zakładek szły z punktów WSZYSTKICH PZ w folderze. Dla nastawy 22,9 / 81,5 najbliższy był 23/80
  z PZ 244, więc zakładka dostała nazwę „23, 80”, a punkt 23/85 zamówiony w PZ 242 — pustą zakładkę
  „23, 85” (#ARG! w „Wynikach”). Teraz protokół bierze punkty tylko z PZ zleceń swoich przyrządów
  (Strona 2 kol. O; gdy żaden PZ nie pasuje — wszystkie, jak dawniej), a każda kopia dostaje nazwy wg
  punktów zamówionych dla SWOJEGO przyrządu: w jednym wsadzie nastawa 81,5 to dla zlecenia 244 punkt
  23/80, a dla 242 — 23/85. Log: `Nazwy zakladek wg PZ tego przyrzadu: '23, 80' -> '23, 85'`.
- **Krok 3: nr ewidencyjny w nagłówku arkusza obliczeniowego** (zlecenie 267, Testo 174T): wiersz 6 ma
  „nr fabr.:” i G6, a drugi numer przyrządu wpisywany był ręcznie. Teraz krok 3 wpisuje go wiersz niżej:
  G7 = numer ze Strony 2 (kol. F), a gdy pusta — z PZ; F7 = pozycja listy rozwijanej szablonu wg tego, jak
  numer nazywa PZ: „nr ewid.:” → `nr ewid.:`, „nr wew.:” → `nr wewn.:`, „nr inw.:” → `nr inwent.:`,
  „nr ident.”, „nr porządkowy”, „nr nadany”, „kod” — odpowiednio; numer w nawiasie i skróty własne
  zleceniodawcy („nr CLDK:”) → `nr ewid.:`, jak na świadectwie. C7 = `=C6`: rodzaj wybrany w C6
  przenosi się do wiersza 7. Przyrząd bez nr fabrycznego (nr ewidencyjny już w G6) — zmienia się tylko
  etykieta F6. Numer zapisywany jako tekst (`LA/P-A-1337-WS` z ukośnikami, nie `_` z nazwy pliku).
- **Krok 2: tylko PZ zleceń bieżącego pomiaru** (zlecenie 244, CC-04, 08–09.12): folder `PZ` zbierał
  PDF-y kolejnych zleceń (242, 243, 244, 245, 256), a krok 2 brał punkty i przyrządy ze WSZYSTKICH.
  Bez plików wyników protokół 244 dostał 47 przyrządów zamiast 2 (nagłówek „242; 243”, bo przyrządy 244
  były poza wierszami 11–50), punkt 23/30 z PZ 242 wszedł jako zamówiony, a przyrządy 242/243 w pierwszych
  kolumnach miały wyszarzone 23/10 i 23/80 — zamówione w PZ 244, ale nie dla nich. Teraz numer zlecenia
  z nazwy TXT (`..._244.txt`, `..._242, 245, 256.txt`) wybiera PZ: punkty, lista przyrządów i ostrzeżenia
  o brakujących plikach tylko z nich. PZ innych zleceń zostają do dopasowania plików wyników po numerze
  (przy wspólnym przyrządzie wygrywa PZ bieżącego zlecenia). Numer szukany w nazwie PDF i w linii „Numer(y)
  zleceń laboratorium”; gdy żaden PZ nie pasuje — wszystkie, jak dawniej. Log: `[PZ] Pomiar zlecenia 244:
  biore ...; pomijam PZ innych zlecen: ...`.
- **Krok 2: punkt pomarańczowy — okno wg równości wzorca** (`OBS_ROWNE_OKNO`; zlecenie 244, 07.12,
  23 °C / 7,5 %RH): komora kołysała wilgotnością falą ~25 min (12,4..13,2 %RH), K przez cały punkt
  0,53..0,78 przy progu 0,45 — kryterium nigdzie niespełnione. Dotąd brane było „najmniej złe K”, czyli
  zbocze fali 10:20–10:24 (12,8 → 12,5, rozrzut 0,3): K patrzy 15 min wstecz, więc na dnie fali widzi całe
  zejście i jest najgorsze, choć wzorzec tam stoi, a spóźnione przyrządy mają najmniejszy błąd. Teraz
  w punkcie pomarańczowym wygrywa okno z najrówniejszym wzorcem (z tolerancją `OBS_ROWNE_TOL_*`, bez filtra
  zbocza), a okna spełniające K/L z 7 min po nich mają pierwszeństwo → 10:23–10:27 (0,2 %RH). Komentarz
  w arkuszu: „Wybrano 5 wierszy z najrówniejszym wzorcem”. Na 39 punktach lokalnych TXT zmienia tylko ten.
  Log: `[Rownosc] punkt pomaranczowy`.
- **Krok 2: najrówniejszy wzorzec wśród spokojnych okien** (`OBS_ROWNE_OKNO`; zlecenie 243, 03.12,
  25 °C / 92 %): trzy okna miały tę samą ocenę K/L (60 % kryterium), a jako najpóźniejsze szło 02:50–02:54 —
  ostatni wiersz już na początku dołka, wilgotność wzorcowa 96,3..97,0 %RH. K i L patrzą 15 min wstecz,
  więc dołka zaczynającego się w samym oknie nie widzą. Teraz ze spokojnych okien bierzemy najpóźniejsze
  z tych, w których wzorzec w 5 wierszach (jak na wykresie punktu: %rh higrometru, w punkcie
  tylko‑temperatura Pt100) jest najrówniejszy z dokładnością do kroku wskazania (`OBS_ROWNE_TOL_RH` 0,1 %RH,
  `OBS_ROWNE_TOL_T` 0,01 °C) → 02:49–02:53, 0,3 %RH. Bez tolerancji szum ostatniej cyfry (0,0 / 0,1)
  cofał okno nawet o godzinę i zmieniał 34 z 71 punktów lokalnych TXT; z nią zmienia 7 (243 z 02.12:
  18:22–18:26, 02:49–02:53, 05:44–05:48; 20.11 23/15: 18:10 → 17:30, 0,3 → 0,1 %RH; trzy o 1–3 min).
  K i L dalej decydują, które okna są dopuszczalne — równe %rh przy K/L blisko granicy (05:57–06:10,
  temperatura i punkt rosy płyną razem) nie wygrywa. Log: `[Rownosc]`.
  Testy: [`testy/test_rowne_okno.py`](testy/test_rowne_okno.py).
- **Krok 6b · Porównanie wyników** ([`porownaj_wyniki.py`](porownaj_wyniki.py), zlecenie 243: te same
  przyrządy liczone z protokołu CC-04 i z protokołu CC). Każdy komplet arkuszy obliczeniowych idzie do
  osobnego podfolderu `Etap_6b_porownanie_wynikow/` (`1 CC-04`, `2 CC` — numer ustala kolejność kolumn).
  Wynik `243_LA_TH_2026 - porównanie wyników.xlsx`: dla każdego przyrządu pasek z nr fabrycznym
  i ewidencyjnym, pod nim tabele zakładki „Wyniki” (B:I i O:R) obu arkuszy obok siebie, wiersze wyrównane
  po punkcie (nazwa zakładki), bez wierszy #ARG!; histereza i odległość od czujnika pod tabelami. Przyrządy
  jeden pod drugim, A4 pionowo — 3 przyrządy na stronę, przyrząd nie jest dzielony między strony (stała
  skala + ręczne podziały). Przyrządy łączone po nr fabrycznym z G6 zakładki (bez niego — z nazwy pliku).
  Arkusze czytane bez Excela (wartości zapisane przy ostatnim zapisie). Podfoldery zamiast wyboru
  protokołów: CC-04_t i CC dają te same nazwy kopii (`… - 3 - 84189719 - 2125-DW-T.xlsx`), więc krok 3
  drugiego nadpisał w folderze głównym arkusze pierwszego — po nazwie nie da się ustalić, skąd jest plik.
  Przełączniki **Tabela wilgotności** / **Tabela temperatury** (`PW_WILGOTNOSC`, `PW_TEMPERATURA`): sama
  wilgotność (B:I) → `… porównanie wyników (wilgotność).xlsx`, 5 przyrządów na stronę (243: 15 przyrządów
  na 3 stronach); sama temperatura (O:R) → `… (temperatura).xlsx`. Przyrząd bez wybranej tabeli (np.
  termometr przy wilgotności) jest pomijany z wpisem w logu.
- **Krok 2: zmiana nastawy RH nie dzieli punktu, gdy nie ma higrometru** (zlecenie 258, same termometry Efento):
  8,3 °C najpierw z RH 30 % (99 min), potem z wyłączoną wilgotnością, RH 0 (82 min). Zmiana RH kończyła
  punkt, oba odcinki były krótsze niż 2 h i punkt 8 °C nie trafiał do obserwacji, choć temperatura stała 3 h.
  Gdy w całym pliku nie ma danych higrometru wzorcowego (`roztdp` = `brak`), zmiana RH przy tej samej
  temperaturze nie dzieli punktu, a punkt liczy się jako tylko‑temperatura (wejście w widełki po samej T) →
  okno 10:26–10:30. Wyjątek: postój/suszenie (T pokojowa, niska RH) nie dokleja się do punktu. Z higrometrem
  bez zmian. Na lokalnych TXT zmienia tylko plik 258. Log: `[Tylko temperatura] … nie dzieli punktu`.
- **Raport Efento „Wzorcowanie rejestratorów” `.xls` (zlecenie 258):** wszystkie przyrządy projektu stoją
  na jednym arkuszu (`1 - 2`) blokami obok siebie — `1: 28:2C:02:40:72:92` nad A, `2: 28:2C:02:40:E1:E8`
  nad D, pod każdym własne `Czas pomiaru | Temperatura [°C]`. Krok 1 brał pierwszą kolumnę czasu i
  temperatury → jeden przyrząd. Teraz każdy blok (kolumna czasu za kolumną wartości zaczyna nowy) idzie
  do osobnego pliku z numerem MAC znad **swojego** bloku. Data + godzina albo UTC + czas lokalny obok siebie
  to nadal jeden przyrząd. Log: `2 przyrzady obok siebie na arkuszu`, `przyrzad 2: kolumny D–E`.
- **Krok 2: okno nie na zboczu** (`OBS_NARASTANIE`, 20 % kryterium; zlecenie 243, 01.12, 60,4 °C / 91,5 %):
  równo do 22:07, potem dołek RH; rozrzuty do 22:17 mieściły się w 50 % kryterium, więc 22:06–22:10 uchodziło
  za spokojne i jako najpóźniejsze szło do protokołu. Okno, w którym ocena (okno + 7 min) przewyższa rozrzut
  na starcie okna o więcej niż 20 % kryterium, odpada, gdy są inne → 21:57–22:01. Na 70 punktach z lokalnych TXT
  zmienia 6: ten, dwa podobne dołki (18.11 60,6/93 i 01.12 60,4/25,5: okno 3–4 min wcześniej) i trzy o 1 min;
  25/25,5 z 11.11 bez zmian. Log: `[Stabilnosc] pomijam okna na zboczu`.
- **Wykresy punktów w obserwacji** ([`cc_wykresy.py`](cc_wykresy.py), `OBS_WYKRESY`): na prawo od każdego punktu
  mini‑wykres — 35 min przed oknem i do 30 min po nim (najwyżej 5 min za zmianą nastawy), 5 wierszy do protokołu
  to kropki (zielone / pomarańczowe), linia przerywana = zmiana nastawy. Punkt z wilgotnością → %RH wzorca,
  tylko‑temperatura albo bez higrometru → czujniki główne Pt100. Wszystkie wykresy razem na zakładce `Wykresy`
  (za obserwacją — krok 2b czyta pierwszy arkusz). Wykresy są natywne, `brak` jest pomijany (Excel rysuje tekst
  jako 0). Ręczna zmiana oznaczeń nie przesuwa kropek. Testy: [`testy/test_wykresy_punktow.py`](testy/test_wykresy_punktow.py).
- **Krok 2: okno nie na początku ucieczki komory** (zlecenie 243, 12.11, 25 °C / 94 %): komora traciła
  stabilność o 14:10, a nastawa zmieniała się o 14:28 — odstęp od zmiany nastawy tego nie widział, a rozrzuty
  15-minutowe patrzą tylko wstecz, więc 14:06–14:10 mieściło się w kryterium (przyrządy już rosły: 95,5 → 97,2 %).
  Okno ocenia się teraz RAZEM z 7 min po nim (`OBS_SPOKOJ_PO`): kryterium musi być wtedy cały czas spełnione,
  a oceną jest najgorszy rozrzut (K do progu i L do 0,1 °C, w % kryterium). Z okien do 50 %
  (`OBS_SPOKOJNE_OKNO`) brane jest NAJPÓŹNIEJSZE; gdy takich nie ma — najpóźniejsze najwyżej o 20 %
  (`OBS_ZAPAS_STAB`) gorsze od najlepszego. 243: 13:59–14:03 i (20/94) 08:36–08:40. Log: `[Stabilnosc]`.
  `NaN` w TXT (zerwany kanał) = brak danych — wcześniej przechodził kryterium i przerywał krok.
  Testy: [`testy/test_spokoj_po_oknie.py`](testy/test_spokoj_po_oknie.py), `testy/test_zapas_kryterium.py`.
- **Przetwornik: skalowanie `t: (-30 ÷ 80) °C    4mA - 20mA`** (zlecenie 252): zakres wyjścia rozpoznawany
  po jednostce mA/V (także przy obu liczbach) i w dowolnej kolejności — wcześniej zostawało 0 ÷ 5 i −40 ÷ 60
  z szablonu, a *Wyniki* pokazywały ~185 °C zamiast 20 °C. Multimetr wyjścia, gdy nie ma go w tabeli panelu
  ani na Stronie 1: ten sam co czujnika wzorcowego komory CC-04 (K12, `1586A-02`). C6 = rodzaj przyrządu
  (`Przetwornik t` / `Przetwornik RH` / `Przetwornik t i RH`). Testy: `testy/test_przetworniki_tabela.py`.
- **Krok 5: data wzorcowania z protokołu, nie z K4 arkusza** (zlecenie 243): zakładka trafia na blok
  Strony 3 po swoich odczytach (E/F przyrządu i Rs wzorca w C), a data i warunki środowiskowe są z tego
  bloku. W arkuszach składanych ręcznie K4 bywało złe (dane z 17.11 z K4 = 11.11 albo 18.11) i 17.11
  znikał ze świadectwa. K4 zostaje tylko dla zakładek bez pasującego bloku; w logu `[Data]` przy każdej
  zmianie. Krok 5 czyta też protokoły z przekładkami (`_mega`) i Stronę 2 bez numerów w kolumnie A.
  Testy: [`testy/test_swiadectwa_daty_z_protokolu.py`](testy/test_swiadectwa_daty_z_protokolu.py).
- **Nr ewidencyjny w nazwie arkusza obliczeniowego** (krok 3 i 6): po nr fabrycznym dopisywany jest
  nr ewidencyjny — `243_LA_TH_2026 - … - 1 - 84186135 - 2122-DW-T.xlsx` (Strona 2 kol. F, a gdy pusta —
  z PZ). Bez nr ewidencyjnego albo gdy jest taki sam jak fabryczny — nazwa jak dotąd. Nr fabryczny
  i numer przyrządu odczytywane z nazwy (G6, PZ, krok 5) działają dla nowych i starych nazw.
  Testy: [`testy/test_nazwa_kopii_ewid.py`](testy/test_nazwa_kopii_ewid.py).
- **Przyrząd z wyświetlaczem i wyjściem analogowym = jeden arkusz** (zlecenie 239, VAISALA PTU303
  D4850103): gdy na Stronie 2 są dwa wiersze z tym samym nr fabrycznym — jeden z rozdzielczością odczytu
  (wyświetlacz, °C/%), drugi ze skalowaniem (wyjście V/mA) — krok 3 robi jeden arkusz z szablonu
  `… - 1 - TH + Przetwornik (CC).xlsx` (ustawienie `CC_SZABLON_TH_PRZETW`): w zakładkach E/F z
  wyświetlacza, G/H z wyjścia, K10 `TH/Przetwornik`, kanały/zakres jak dla przetwornika (punkt samej
  temperatury: K16 `-`). *Wyniki* 1:1 jak w ręcznie przygotowanym arkuszu — trzy sekcje (wyświetlacz 239/246,
  wyjście w °C/% 253/260, wyjście w V 274/279) z kryteriami zgodności; krok 3 zmienia tylko liczbę wierszy
  i nazwy zakładek. Świadectwo jak termohigrometru (wyniki z wyświetlacza). Szablon z ręcznego wzoru:
  `python cc_szablon_przetwornika.py --th <arkusz wzorcowy>`.
- **Świadectwo przyrządu z wyświetlaczem i wyjściem** (`xxx_yyy_LA_TH_2026 - TH + przetwornik (ang).docx`,
  ustawienie `GEN_WORD_TH_PRZETW`, zbudowany z wydanego 1276/239/LA/TH/2026): pięć tabel wyników = sekcje
  *Wyników* arkusza (wyświetlacz t+RH i t, wyjście w °C/%, wyjście w V/mA t+RH i t) z kolumną zgodności
  pass/fail; przypis o punkcie powtórzonym, daty po angielsku, rok produkcji z PZ
  (`year of production` / `rok produkcji`), voltage/current i V/I/mA wg L10. Sprawdzone na 239: tabele
  i treść 1:1 z wydanym świadectwem. Szablon z innego świadectwa:
  `python cc_szablon_przetwornika.py --word <świadectwo.docx>`.
- **Krok 3: pad Excela przy odczycie kalibracji** (kopie już zapisane) — nowa sesja Excela i ponowna próba,
  zamiast kończyć krok bez świadectw.
- **Obserwacja: data z sekundami we wszystkich wierszach** — szablon ma formaty tylko do wiersza 7421,
  dłuższy pomiar pokazywał niżej `08.11.2026 20:16` zamiast `2026/11/08 20:16:06`; teraz każdy wiersz dostaje
  format pierwszego wiersza kolumny. **Krok 3: linki serwerowe w otwartym arkuszu** — arkusz otwarty w Excelu
  jest zapisywany i zamykany przed przywróceniem linków; nieudana podmiana nie zostawia `.xlsx._xltmp_`.
- **Krok 3 nie wisi na pustych zakładkach z PZ**: zakładki bez pomiarów (E15:H19 puste) mają wyłączone
  przeliczanie — ich formuły (UDF-y Wzory/Obliczenia) na pustych odczytach nie kończyły się (zlecenie 239: >13 min
  na włączeniu trybu automatycznego; z wyłączeniem 0,1 s). Po uzupełnieniu zakładka liczy się normalnie.
  Punkt samej temperatury z PZ nie zabiera już zakładki punktowi z RH (puste „20, 15 (2)”), a błąd odczytu
  protokołu kończy krok kodem błędu (panel nie pisze „zakończono OK”).
- **Krok 2 nadpisuje otwarty protokół / obserwację**: gdy plik z poprzedniego przebiegu jest otwarty
  w Excelu, ten jeden skoroszyt jest zapisywany i zamykany (Excel i inne skoroszyty zostają), a zapisana
  wersja trafia do `kopie_zapasowe`. Wcześniej krok padał `PermissionError` dopiero po całej analizie.
- **Rampa komory nie psuje tolerancji korekty nastawy**: nastawa odniesienia i korekta muszą być trzymane
  ≥ 5 min. Wcześniej krok rampy wejścia (−27,0) był nastawą odniesienia i korekta −27,3 → −27,6 rozcinała punkt;
  a pierwsze kroki rampy wyjścia (do 0,5 °C) doklejały się do końca punktu. Teraz punkt kończy się na początku rampy.
- **Ostrzeżenia o pominiętych logach**: lista plików kroku 1 pamięta poprzedni wybór, a nowe pliki są
  niezaznaczone (zlecenie 232: 14 logów, w protokole 11). Panel przed krokiem 1 wymienia niezaznaczone pliki,
  a krok 2 — logi przyrządów z PZ bez pliku w `wyniki` („NIE trafią do protokołu”).
- **Świadectwo bez nr ewidencyjnego**: gdy nr ewid. jest pusty albo `-` (brak w PZ), z opisu obiektu znika
  cały fragment `, nr ewid.: …` — „nr fabr.: 000007263, wytwórca: …” (jak już działało dla przetworników).
- **Nr fabryczny z nazwy `pomiar_000007263.xlsx`** (eksport Lascar EasyLog): słowo opisowe na początku nazwy
  (`pomiar_`, `dane_`, `eksport_`…) jest odcinane — wcześniej numer nie pasował do PZ i Strona 2 zostawała pusta.
  Plik opracowania z prefiksem kilku zleceń (`233, 240_LA_TH_2026_…`) jest rozpoznawany, więc ponowny krok 2
  nie dokleja już prefiksu drugi raz (a plik nazwany tak podwójnie wraca do właściwej nazwy).
- **Odstęp reprezentantów od zmiany nastawy: 5 min** (było 2, `OBS_ODSTEP_KONIEC`): zegary przyrządów
  spóźniają się czasem o ~2 min względem komory, więc okno kończące się 2 min przed zmianą łapało u nich
  już przejście do kolejnego punktu. Zmiana nastawy o 14:13 → ostatni reprezentant najpóźniej 14:08.
- **Krok 2b · Protokół z obserwacji** (`protokol_z_obserwacji.py` → `generuj_obserwacje.main_z_obserwacji`):
  gdy krok 2 wybrał punkty nie tak (np. 61,2/25 i 61/59 poza tolerancją nastaw, 70,2 zamiast 70,3 —
  zlecenie 243), operator poprawia wybór w obserwacji jak zwykle: **5 wierszy z wypełnieniem i
  pogrubieniem** (kolor dowolny — także kolor motywu „zielony, akcent 6”), a z odrzuconych zdejmuje
  pogrubienie. Obserwację wybiera się na stronie 2b (numer pomiaru i protokół — z jej nazwy), pliki TXT
  zaznacza się albo zostawia puste — wtedy dobierane są te, których czas obejmuje obserwację.
  Krok 2b czyta oznaczenia (dopasowanie po CZASIE, nie po numerze wiersza), buduje
  protokół od nowa z danymi przyrządów dla tych chwil i oznacza punkty w wynikach i zestawieniu
  **na nowo** (stare oznaczenia zdjęte). Punkt z PZ przypisany jak w kroku 2; punkt bez pary w PZ
  (powtórzenie) zostaje w protokole, tylko bez wyszarzania przyrządów. Zła liczba wierszy w grupie =
  błąd i protokół bez zmian. Warunki środowiskowe (krok 4) trzeba wpisać ponownie.
- **Krok 6 · Arkusze porównawcze** (`generuj_porownanie.py`, folder `Etap_6_porownanie/` — tu protokoły
  do porównania i tu powstają arkusze, jak w kroku 5): „mega protokół”
  (zlecenie 243, `protokół CC-04_1`) ma między blokami **przekładki** — wiersze bez numeru, w których
  przyrząd dostaje nowy czujnik wzorcowy (`CC-04-LG` …) i odległość; krok 3 kończył czytanie na pierwszej
  przekładce (bloki co 5 wierszy). Krok 6 czyta protokół bez Excela (bloki po numerze w kol. A), każda
  zakładka liczy się względem czujnika ważnego w JEJ bloku (K11–K17 i Rs z K/L/M/N), powtórzenia mają
  nazwę punktu z PZ i sufiks (`25, 60 (2)`, `60, 25 (3)`), a `Wyniki` mają wiersz dla każdej zakładki
  (także w tabeli temperatur). Szare komórki (punkt wyłączony dla przyrządu) też dostają zakładkę —
  z szarą kartą; szara wilgotność w punkcie samej temperatury jest pomijana. Bez warunków
  środowiskowych i odczytu kalibracji (to dane do świadectw). Kilka protokołów: przyrządy łączone po
  nr fabrycznym, zakładki z kolejnych protokołów dopisywane po kolei.
- **Krok 5 · Świadectwa z arkuszy** (`generuj_swiadectwa.py`, folder `Etap_5_ark_obl_to_word`): gotowe arkusze
  obliczeniowe (zrobione bez Worda, uzupełnione po kolejnych pomiarach) → świadectwa Word tak samo jak w kroku 3
  (te same funkcje). Wyniki z arkusza, producent/typ/serial z arkusza, nr ewid./użytkownik/zasilanie z PZ (folder PZ
  albo ten folder), data z K4 zakładek. Warunki środowiskowe — z protokołów z tego folderu oraz z folderu głównego
  (tam tylko protokoły tego samego zlecenia, np. `232_LA_TH_2026 - protokół_2 CC-04`): zakładka trafia
  na blok Strony 3 o tej samej dacie i nastawie — najpierw z protokołu, w którego Stronie 2 jest ten przyrząd
  (zlecenie rozbite na kilka protokołów z tymi samymi punktami jednego dnia), potem z dowolnego
  (kilka protokołów = kilka sesji, np. domiar; nazwy plików dowolne, byle z „protok”), t/RH z F/G albo
  z pliku czujnika. Własny numer początkowy i numeracja wg nr ewid. Świadectwa obok arkuszy; linki arkuszy wracają
  na serwer, poprzednia wersja w `kopie_zapasowe`. Zlecenie 234: 8/8 świadectw identycznych z krokiem 3.
- **Kopia zapasowa świadectwa** robiona teraz PRZED nadpisaniem — wcześniej po skopiowaniu szablonu, więc
  w `kopie_zapasowe` lądował pusty szablon zamiast poprzedniego świadectwa.
- **Krok 1 bez `WARNING *** file size … not 512 + multiple of sector size`:** komunikat xlrd dla `.xls`
  z programów loggerów (dane czytane poprawnie) nie zaśmieca już logu.
- **Puste pola protokołu na szaro:** Strona 2 — „Uwagi” bez treści dostają `-` na szarym tle; Strona 3 — puste
  komórki czujników wzorcowych (multimetry, t higrometru: K:P w CC-04, K:N w CC) szare, a „Dł. rurki tefl.”
  i „Forma kondensacji” w punkcie tylko-temperatura albo bez odczytów tdp (S8000 wyłączony) → `-` na szarym tle.
- **Nr ewidencyjne w nawiasach w PZ:** `nr fabr.: 36668832 (H1), 36679283 (H2), …` (PZ 232, 80 szt.) → nr ewid.
  H1, H2… Krótki kod z cyfrą bez spacji; dopisek `(kanał pomiarowy nr: 1)` zostaje dopiskiem, etykieta
  `nr ewid.:` ma pierwszeństwo. Sprawdzone na 272 PZ z serwera — zmienił się tylko PZ 232.
- **Ponad 10 przyrządów na Stronie 3:** nowa para kolumn to kopia przedostatniej pary wstawiana PRZED ostatnią
  (jak ręcznie), a nie za nią. Excel sam rozciąga scalone nagłówki „Wskazania” / „Przyrządy wzorcowane”
  (wiersze 8–9), obszar wydruku i podział strony (niebieska linia); ostatnia para z grubą ramką zostaje na końcu,
  wypełnienie do dołu obszaru wydruku jak w szablonie. Wcześniej wszystko kończyło się na 10. parze.
- **Zapas ponad najlepsze okno** (dawne `OBS_ZAPAS_KRYT`; dziś `OBS_SPOKOJNE_OKNO` i `OBS_ZAPAS_STAB`, patrz
  wyżej): z okien spełniających kryterium, których
  średni rozrzut (K, dla punktu temperatury L) jest najwyżej o zapas większy od najlepszego, brane jest
  NAJPÓŹNIEJSZE — przyrząd ma więcej czasu, by dojść do nastaw. Najlepsze okno zostaje jasno zaznaczone
  (bez pogrubienia, nie do protokołu) — sam kolor, procenty kryterium w logu. Zlecenie 232, 37 °C / 65 %: 13:53–13:57
  (K śr. 0,11) zamiast 12:15–12:19 (0,06). 0 = zachowanie sprzed zmiany.
- **Korekta nastawy T to nadal ten sam punkt** (`OBS_KOREKTA_T`, domyślnie 0,5 °C): operator podciąga nastawę
  (37 → 37,3 → 37,5 → 37,4), żeby lepiej trafić w punkt — wcześniej każda taka zmiana kończyła punkt i okno
  wypadało przed korektą (zlecenie 232: 07:23 zamiast 09:49). Tolerancja liczona od nastawy na początku punktu;
  zmiana nastawy RH zawsze zaczyna nowy punkt. Wejście w widełki i kontrola „komora nie utrzymała nastawy”
  liczone wg nastawy po korekcie. 0 = zachowanie sprzed zmiany.
- **Zakładki dla wszystkich punktów z PZ** (`GEN_PUNKTY_PZ`, domyślnie włączone): punkt zamówiony dla przyrządu,
  bez pomiarów w protokole (brak odczytów albo szare komórki), dostaje pustą zakładkę we właściwym miejscu
  i wiersz w *Wynikach* — wg nominału z nazwy, do domierzenia. Zakładka jest całkiem pusta: bez odczytów komory
  i daty z tego wsadu. Do świadectwa punkt wchodzi dopiero po uzupełnieniu (krok 3 z wyłączonym „Generuj arkusze
  Excel”), także z datą K4 zakładki; nie wpływa na wybór szablonu Word. Warunków środowiskowych domierzonego
  punktu skrypt nie liczy — zakres w świadectwie obejmuje tylko bloki protokołu.
- **Wiersze przyrządów dobierane do pełnych minut punktu:** obserwacja wybiera 5 kolejnych pełnych minut
  (18:19:47 → 18:20, 18:20:46 → 18:21, 18:22:14 → 18:22 …), a logger szukany był po sekundach wiersza multimetru —
  przy zapisie na :25 wychodziło 19:25, 20:25, 22:25 (minuta 21 wypadała). Teraz 20:25, 21:25, 22:25, 23:25, 24:25;
  to samo w oznaczeniach plików wyników i zestawienia.
- **Podpisy obserwacji CC-04:** przy 21 kolumnach danych blok podpisów trafiał w stare komórki X:Y i ich
  czyszczenie zdzierało z daty format i ramkę (`46328` zamiast daty). Teraz czyszczenie idzie przed zapisem,
  a blok przenosi pełny wygląd i szerokość kolumn z szablonu (wcześniej data bywała `########`).
- **Eksport Milesight EM320-TH „Historical Data” `.xlsx` (zlecenie 249):** cały wiersz CSV
  (`Time,Temp/℃,RH/%` → `2026-11-11 09:35:11,26.7,31`) leży w jednej komórce kolumny A — krok 1
  rozkłada go na kolumny. Pliki rozbite ręcznie „Tekstem jako kolumny” (data i godzina w osobnych
  kolumnach, nagłówek o kolumnę za wąski albo został w A1) są wyrównywane. Numer przyrządu = EUI
  z nazwy pliku: `21 - 24E124785075A40A-Historical Data-2026-11-17_12-33 (1).xlsx` → `24E124785075A40A`.
  Pliki blokady Excela `~$…` w folderze danych są pomijane.
- **Raport Tempmate M1 w `.xls` (zlecenie 234):** krok 1 szuka tabeli po wierszu `No. | Time | Temperature°C`
  (blok `Summary` uchodził za nagłówek), nazwa wyniku z `Serial Number`. Pusty arkusz (`Graph`) jest pomijany
  zamiast kończyć się błędem. Wiersze zdarzeń (`Low Voltage`) i dziury w zapisie → ostrzeżenie w logu,
  temperatura w °F → błąd zamiast cichego przepisania.
- **Dopisek `_LOG 66` w nazwie pliku** (nr ewid. `Q/LOG/66`) nie psuje już dopasowania do PZ:
  `40125624_LOG 66.xls` → serial `40125624`. Typ z PZ bez końcowego dwukropka (`typ: Tempmate M1:`).
- **Numeracja świadectw wg nr ewidencyjnego** (przełącznik w kroku 3, `GEN_NR_SW_WG_EWID`):
  świadectwo o numerze początkowym dostaje przyrząd z najmniejszym nr ewidencyjnym (U90337-18,
  potem -36, -41 …, liczby porównywane jak liczby), a nie z najmniejszym nr fabrycznym. Nr ewid.
  ze Strony 2 (kol. F), a gdy pusty — z PZ; przyrządy bez nr ewid. dostają numery na końcu.
  Wyłączone — numery rosnąco wg nr fabrycznego (liczby jak liczby: 9 < 10). Ten sam przełącznik
  jest w kroku 5 (`SW_NR_SW_WG_EWID`).
- **PZ 233 — przyrządy z PZ nie trafiały na Stronę 2:** nagłówek `Obiekty wzorcowania` bez
  dwukropka, numery rozerwane przez tekst PDF (`371 72104`, `U90337 -18` → `37172104`, `U90337-18`;
  `524000646 04/2025` — numer i data — zostaje rozdzielone) oraz **pozycje od 10)** wzwyż, które
  sklejały się z pozycją 9 i przepadały (PZ 07, 29, 48, 68, 99, 117 … — np. 68: 40 przyrządów zamiast 9).
  Dwucyfrowy numer otwiera pozycję tylko jako następny w kolejności. Sprawdzone na PZ z serwera —
  pozycje 1–8 bez zmian.
- **Excel użytkownika nie jest zamykany:** skrypty uruchamiają i zamykają WYŁĄCZNIE własne
  instancje Excela (`cc_excel.py`). Krok 2 przy usuwaniu bloków protokołu podpinał się pod
  otwartego Excela (`Dispatch`) i zamykał go bez pytania o niezapisane zmiany. Zawieszona
  przy dużym pliku instancja skryptu jest kończona po swoim PID — inne okna Excela zostają.
- **Punkty PZ zapisane bez nawiasu** — `5 °C, (37 °C, 35 %rh); …` (232), `2 °C, (10 °C, 70 %rh) …`,
  `1) 37 °C, z niepewnością …` — oraz lista z jednostką w nawiasie `(-15; -30 °C)`. Wcześniej te punkty
  przepadały i obserwacja ich nie wybierała. Opis niepewności (`Ut (0,2 ÷ 0,4) °C`) nie jest brany za punkt.
  Sprawdzone na 268 PZ z serwera — poza tymi zapisami wynik bez zmian.
- **Szablon przetwornika tylko RH** (`… - 1 - Przetwornik RH (CC).xlsx`, ustawienie `CC_SZABLON_PRZETW_RH`):
  *Wyniki* przeniesione 1:1 z ręcznie przygotowanego pliku (230, 263051 — wygląd, scalenia, szerokości,
  wysokości, formuły); krok 3 zmienia tylko formuły wg punktów. Z innego wzoru:
  `python cc_szablon_przetwornika.py --rh <plik z Wynikami>`.
- **Obserwacja CC z kolumnami przetworników:** blok podpisu (Data / Wykonał/a) przenoszony na prawo od danych
  razem z wyglądem (pogrubienie, ramki, format daty, szerokości), stare komórki dostają wygląd danych.
- **Eksport multimetru (1586A, `Ch NNN (ADC/VDC)`) w kroku 1** nie jest już traktowany jak loger (wcześniej
  Ch 001 stawał się „temperaturą”, a Ch 221 „wilgotnością” jednego przyrządu) — krok 1 go pomija i usuwa stary
  `…_wynik.xlsx`. Krok 2, gdy w 2a nic nie wybrano, sam znajduje takie pliki `.csv` (folder roboczy i folder logów)
  pokrywające się czasem z pomiarem; czyta czas z ułamkiem sekundy. Każdy kanał RH/t = osobny przyrząd.
- **Karty przetworników (krok 2a):** każdy przetwornik to osobna karta (`＋ Dodaj przetwornik`, `✕ Usuń`)
  z polami nazwanymi jak w zakładce arkusza obliczeniowego: rodzaj odczytu (L10), multimetr (K14),
  wejście Ch pomiar Itm/IRHm (K15/K16, `-` = brak wyjścia), zakres przetwornika (M22 ÷ O22),
  tmin/tmax (L27/O27), Rhmin/Rhmax (L28/O28), własny szablon (lista arkuszy `xxx_….xlsx` z folderu). Nowa karta kopiuje poprzednią (bez nr
  fabrycznego i kanału z numerem). Do skryptów trafia ten sam JSON co dawniej.
- **Krok 2a · Przetworniki (panel, krok 2):** plik(i) multimetru z wyjściami przetworników — eksport
  1586A (`dat00001.csv`, kolumny `Ch NNN (ADC)` w A → mA, `(VDC)` w V, `(mA)` wprost) — plus tabela,
  który kanał (t / RH) należy do którego przyrządu. Krok 2 dopasowuje odczyty do wierszy obserwacji
  (najbliższa minuta), dokłada je jako kolumny obserwacji i jako przyrządy na Stronach 2-3 (CC i CC-04).
  Zlecenie 230: 60/60 wartości zgodnych z ręcznie przepisanymi.
- **Świadectwa przetworników — cztery warianty** (szablony z wydanych świadectw, bez danych klientów,
  każdy także w wariancie `(uzytkownik)`): `przetwornik RH` (tylko wyjście RH), `przetwornik T` (tylko t),
  `przetwornik TH` (t + RH, wszystkie punkty z RH) i `przetwornik TH + temp` (t + RH oraz punkty tylko
  temperaturowe — dwie tabele). Krok 3 dobiera wariant wg wyjść przetwornika (K15/K16) i punktów;
  napisy I/U, mA/V, prądu/napięcia, zakresy t/RH/wyjścia i niepewności w mA/V wypełniane automatycznie.
  Brak Uz w Uwagach → w świadectwie `Uz = (UZUPEŁNIJ) V DC.` + ostrzeżenie.
- **Świadectwo przetwornika (tylko RH)** — szablon `xxx_yyy_LA_TH_2026 - przetwornik RH.docx`
  (`GEN_WORD_PRZETW_RH`): kolumna Im/Um, zakres wyjścia, zasilanie Uz z Uwag; wyniki z wiersza 253
  zakładek. Nota o histerezie bierze punkt z PZ (nazwa zakładki), nie zaokrąglony odczyt.
- **Wyniki przetwornika = bloki zakładki** („Wyniki do umieszczenia na świadectwie”): szablon przetwornika ma
  w *Wynikach* tabele z wierszy 253 (t + RH), 260 (t) i 267 (RH), wygląd skopiowany z bloków zakładki.
  Krok 3 zostawia tabele pasujące do przetwornika — t + RH: 253 i 260 (jak 239 + 246 termohigrometru),
  t: 260, tylko RH: 253 z `-` w kolumnach temperatury (Itm, tm, Δt, Ut) jak w ręcznie przygotowanych
  wynikach — nagłówki przepisuje z zakładki (prąd / napięcie), histereza z RHm (I253). Świadectwo bierze wartości z tego samego wiersza zakładki
  z liczbą miejsc wg formatu komórki — zaokrąglenie ustawione w zakładce trafia do świadectwa.
- **Szablon arkusza przetwornika** (`… - 1 - Przetwornik (CC).xlsx`, budowany z szablonu standardowego
  przez `python cc_szablon_przetwornika.py`): *Wyniki* zbierają wiersz 253 zakładek (Itm/IRHm, tm/RHm,
  Δ, U), nagłówki zależą od L10, histereza z RHm (I253). Krok 3 bierze go dla kopii-przetwornika
  (ustawienie `CC_SZABLON_PRZETW`); własny szablon dla konkretnego przetwornika — kolumna
  *Szablon arkusza* w tabeli Przetworniki. Brakujące wyjście (np. bez t) dostaje `-` w *Wynikach*.
  Świadectwo Word dla przetwornika nie jest jeszcze generowane.
- **Kopie zapasowe:** kroki 2–4 przed nadpisaniem protokołu, obserwacji, kopii arkusza i świadectwa
  zapisują poprzednią wersję w `kopie_zapasowe/` (20 najnowszych na plik). Przycisk „Uruchom cały
  obieg” usunięty.
- **Tabela „Przetworniki” w panelu (krok 2)** — wiersz na przetwornik: nr fabryczny, kanał t, kanał RH
  (osobno), multimetr, sygnał (Prąd/Napięcie), zakres wyjścia, tmin/tmax, RHmin/RHmax. Krok 2 wpisuje
  z niej skalowanie (Strona 2, M/N) i kanały (Uwagi), a na Stronie 1 multimetr sygnału analogowego
  (D53/I53/I58). Krok 3 rozpoznaje kopię-przetwornik po jednostce `mA`/`V` w wierszu 19 Strony 3 i
  ustawia: dane w **G/H** (Itm/IRHm) zamiast E/F, K10 `Przetwornik`, L10 `Prąd`/`Napięcie`, K14
  multimetr, K15/K16 kanały, M22/O22 zakres wyjścia, tmin/tmax, RHmin/RHmax. Bez wpisu w tabeli —
  z protokołu (skalowanie M/N, kanały z Uwag, multimetr z Strony 1 I53).
- **PZ jako skrót `.lnk`** w folderze PZ jest czytany; blok `UWAGA: 1) ÷ 6) …` nie tworzy już
  fikcyjnych przyrządów, a napięcie zasilania (`Uz = …`) trafia do Uwag przyrządu.
- **Przetworniki w pliku CC-04** (`Przetwornik U; Wejście pomiarowe Ch: 105`): kanał przetwornika nie
  zajmuje już miejsca czujnika wzorcowego Pt100 i nie ginie, gdy leży poza 101–108 (np. Ch115).
  W obserwacji — osobne kolumny `Wskazania multimetru Przetwornik U ChNNN [V]` obok wskazań
  multimetru. W protokole — osobny przyrząd: para kolumn t/RH na Stronie 3 (który kanał to t, a który
  RH, rozstrzyga przebieg komory), wiersz na Stronie 2 z `-` w rozdzielczości i kanałami w *Uwagach*;
  skalowanie (M/N) do uzupełnienia ręcznie — zakresu wyjścia w PZ nie ma.
- **Log PuTTY z wartościami opisanymi jednostkami** (`1012.9 mbar   22.4 'C   54 %RH`, bez `T=`/`RH=`)
  jest rozpoznawany po jednostkach; ciśnienie pomijane. Układ z etykietami działa jak dotąd.
- **Termometry z PZ (zlecenie 229):** dopisek za producentem (`Testo – wzorcowanie czujnika
  wewnętrznego`) trafia do kolumny *Uwagi*, w *Wytwórca* zostaje `Testo`; *Typ* bez powtórzonego
  producenta (`175T2`); ostatni podpunkt listy bez przecinka nie dokleja już `wytwórca: …` do nr
  ewidencyjnego. Przyrząd bez odczytów RH ma w *Rozdzielczość RH* `-` (zamiast rozdzielczości
  temperatury), *Skalowanie przetwornika* `-`. Pomiar samej temperatury: na Stronie 1 higrometr
  wzorcowy (D12) i rotametr (F64) `-`. Przyrząd z PZ (komora) bez pliku pomiarowego jest zgłaszany.
- **Zawieszone Excele z poprzednich przebiegów:** krok 3 na starcie kończy procesy `EXCEL.EXE`
  bez żadnego widocznego okna, działające dłużej niż minutę (blokowały protokół i kopie).
  Excel z oknem — także zminimalizowany — nie jest ruszany. Wyłącznik: `GEN_SPRZATAJ_EXCEL`
  (Zaawansowane → Stabilność Excela).
- **Krok 4 · Warunki środowiskowe (osobna zakładka):** wpisuje t i RH pomieszczenia z pliku
  `Pom. nr 9 (MX1101-02) - <rok>.xlsx` do Strony 3 wybranego protokołu (kolumny F/G) — dla
  **każdego** punktu, także takiego, w którym żaden przyrząd nie miał odczytów. Krok 3 robił to
  tylko dla bloków, które trafiły do jakiejś kopii arkusza. Nie uruchamia Excela; wypełnione
  wcześniej komórki zostawia, chyba że włączysz *Nadpisuj*. Nie wchodzi do „Uruchom cały obieg”.
- **Pliki kroku 1 z nazwą zlecenia i podpisem:** po zaznaczeniu punktów krok 2 nadaje im
  nazwę `221_LA_TH_2026_<nr fabryczny>_opracowanie danych.xlsx` (zestawienie:
  `221_LA_TH_2026_zestawienie_pomiarow.xlsx`) i dopisuje z prawej strony tabeli podpis
  *Opracował / Data*. Numer zlecenia przyrządu pochodzi z PZ (po nr fabrycznym albo
  ewidencyjnym), a bez PZ — z numeru pomiaru. Gdy PZ leży w folderze już przy kroku 1,
  plik od razu dostaje tę nazwę. Dotyczy tylko plików dopasowanych do punktów pomiaru.
- **Wybrane okna widać też w plikach kroku 1:** wiersze, z których powstał punkt protokołu, są podświetlane w `wyniki/<serial>_wynik.xlsx` — zielono, a przy ostrzeżeniu pomarańczowo (jak w obserwacji), z numerem punktu w kolumnie obok. Dostaje je **każdy** dopasowany czasowo plik, także ten, który nie zmieścił się w kolumnach przyrządów protokołu.
- **Pasek zakładek nie chowa się już po otwarciu pliku:** `tabRatio` i `firstSheet` ustawiane są na gotowym `.xlsx`, a nie na oknie Excela — patrz sekcja *Wygląd pliku wynikowego*.
- **Wybór pojedynczego przyrządu przez wyszarzenie:** przyrząd, którego wszystkie
  bloki na Stronie 3 są szare, nie dostaje już ani kopii Excel, ani świadectwa Word.
  Wcześniej powstawała pusta kopia (sam arkusz `Wyniki`) i świadectwo z zerową
  tabelą kalibracji — lista kopii idzie ze Strony 2, więc same kolory nie usuwały
  przyrządu z obiegu. Numer przyrządu z protokołu jest zachowany (`… - 4 - <serial>`).
- **Panel zamiast Notatnika:** wszystkie 74 ustawień z trzech skryptów ma teraz
  formularz w aplikacji (rejestr `cc_config.py`), zapisywany do `cc_ustawienia.json`.
  Doszły: lista kontrolna świeżości plików wejściowych, zaznaczanie plików TXT z listy,
  uruchamianie kroków po kolei z przerwaniem na błędzie, kolorowany log i panel
  „Utworzone pliki" pokazujący, co powstało i jakie ma zakładki.
- **PZ (Potwierdzenie zamówienia):** automatyczne wypełnianie tabeli przyrządów na Stronie 2
  (dwujęzycznie **PL/EN**), dopasowanie po nr fabrycznym **i** nr ewidencyjnym, blok `UŻYTKOWNIK/USER`
  → warianty szablonów Word `(uzytkownik)`.
- **analizuj_excele:** dodane formaty **PDF (tempmate)** i **PuTTY/Vaisala (.log)**.
- **generuj_obserwacje:** obsługa **wielu plików TXT** (przerwany pomiar, sklejanie + dedup),
  tolerancyjny wybór pliku, parser CC‑04 odporny na dodatkowe kanały.
- **generuj_arkusze:** konfigurowalny higrometr **`K18`** (temp‑only → „-"), automatyczna aktualizacja
  formuły histerezy **`Wyniki!J23`**, poprawka daty wzorcowania.

---

## 🤖 Agenty pomocnicze (`.claude/agents/`)

`python-pro` · `pyside6-desktop-expert` · `desktop-packager` · `debugger` ·
`code-reviewer` · `test-automator` · `project-visualizer` (analiza i wizualizacja architektury).

---

*Dokumentacja i diagramy generowane automatycznie z analizy kodu. Pełny opis każdej funkcji
i ustawienia: [`DOKUMENTACJA/infografika-projektu.html`](DOKUMENTACJA/infografika-projektu.html).*
