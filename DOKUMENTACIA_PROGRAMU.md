# 📘 Detailná Dokumentácia programu CSV → Excel Konvertor

## 📋 Obsah
1. [Úvod a účel programu](#úvod-a-účel-programu)
2. [Architektúra a štruktúra](#architektúra-a-štruktúra)
3. [Konfigurácia](#konfigurácia)
4. [Hlavné komponenty](#hlavné-komponenty)
5. [Funkčnosť programu](#funkčnosť-programu)
6. [Workflow a spracovanie dát](#workflow-a-spracovanie-dát)
7. [Formátovanie výstupu](#formátovanie-výstupu)
8. [Použitie programu](#použitie-programu)
9. [Technické detaily](#technické-detaily)

---

## 🎯 Úvod a účel programu

**Názov programu**: CSV → Excel Konvertor (Predaj energie - Converter)

**Hlavný účel**: 
Program slúži na konverziu CSV súborov s dátami o obchodovaní s elektrinou do Excel formátu s pokročilým mapovaním stĺpcov, filtrovaním riadkov podľa zložitých podmienok a automatickým výpočtom nových stĺpcov na základe špecifických pravidiel.

**Prečo bol program vytvorený**:
- Zjednodušenie práce s dátami o energii z rôznych CSV zdrojov
- Automatizácia zložitých transformácií dát
- Vytvorenie štandardizovaného Excel výstupu pre ďalšiu analýzu
- Podpora viacerých vstupných CSV súborov naraz
- Automatické vytváranie viacerých Excel hárkov s rôznymi filtrami
- Výpočet agregovaných a odvodených stĺpcov

---

## 🏗️ Architektúra a štruktúra

### Základné princípy

Program používa **modulárny prístup** s jasne oddelenými sekciami:

1. **Inicializácia a závislosti** - automatická inštalácia balíčkov
2. **Konfigurácia** - mapovania a pravidlá v globálnych premenných
3. **Pomocné funkcie** - utility pre prácu s dátami
4. **Výpočtové funkcie** - logika pre vytváranie nových stĺpcov
5. **Hlavná logika** - orcheštrácia celého procesu
6. **UI rozhranie** - GUI a CLI režim

### Technológie a knižnice

- **Python 3.8+** - programovací jazyk
- **pandas** - manipulácia s dátami (DataFrame)
- **openpyxl** - vytváranie a formátovanie Excel súborov
- **tkinter** - grafické používateľské rozhranie (voliteľné)

---

## ⚙️ Konfigurácia

Program používa **deklaratívnu konfiguráciu** cez Python dictionary a listy. Všetka konfigurácia je na začiatku súboru.

### 1. COLUMN_MAPPING

**Účel**: Mapuje rôzne varianty názvov stĺpcov z CSV súborov na štandardizované názvy.

**Ako to funguje**:
- Každý kľúč je štandardizovaný názov stĺpca
- Hodnota je zoznam možných variantov názvov, ktoré sa môžu vyskytovať v CSV súboroch

**Príklad**:
```python
"Čas": ["isp(utc)", "isp"]
```
To znamená, že stĺpec s názvom "isp(utc)" alebo "isp" v CSV bude namapovaný na štandardizovaný názov "Čas".

**Prečo je to potrebné**: 
Rôzni dodávatelia dát používajú rôzne názvy pre rovnaké stĺpce. Toto mapovanie zabezpečuje, že program správne rozpozná stĺpce bez ohľadu na ich presný názov.

### 2. OUTPUT_COLUMNS

**Účel**: Definuje poradie a zoznam stĺpcov vo finálnom Excel výstupe.

**Ako to funguje**:
- Zoznam názvov stĺpcov v presnom poradí, v akom sa majú zobraziť
- Program automaticky vytvorí tieto stĺpce vo výstupnom Exceli

**Prečo je to potrebné**: 
Zabezpečuje konzistentné poradie stĺpcov vo výstupe, čo je dôležité pre ďalšiu analýzu.

### 3. FIELD_COLUMN_CANDIDATES

**Účel**: Mapuje logické názvy polí (používané v pravidlách) na možné názvy stĺpcov v CSV.

**Ako to funguje**:
- Podobne ako COLUMN_MAPPING, ale pre polia používané pri filtrovaní
- Umožňuje flexibilné rozpoznávanie stĺpcov pre filtrovanie

**Príklad**:
```python
"ReserveType": ["reserve type", "reservetype", "reserve_type"]
```

### 4. ROW_VALUE_MAPPING

**Účel**: Mapuje logické hodnoty (používané v pravidlách) na možné varianty hodnôt v CSV súboroch.

**Ako to funguje**:
- Prvá úroveň = názov poľa (napr. "ReserveType")
- Druhá úroveň = logická hodnota (napr. "aFRR")
- Hodnota = zoznam možných variantov, ako môže byť táto hodnota zapísaná v CSV

**Príklad**:
```python
"ReserveType": {
    "aFRR": ["afrr", "a frr", "automatic frr", "automatic frequency restoration reserve (afrr)"]
}
```

**Prečo je to potrebné**: 
Hodnoty v CSV môžu byť zapísané rôznymi spôsobmi (malé/veľké písmená, s medzerami, plné názvy atď.). Toto mapovanie umožňuje správne rozpoznať hodnoty bez ohľadu na presný formát.

### 5. ROW_RULES

**Účel**: Definuje, aké riadky z CSV sa majú zahrnúť do ktorého Excel hárku.

**Ako to funguje**:
- Každý kľúč je názov Excel hárku
- Hodnota je dictionary s podmienkami filtrovania
- Riadky, ktoré spĺňajú všetky podmienky, sa zahrnú do daného hárku

**Príklad**:
```python
"CZ_PT60M": {
    "AreaCode": ["10YCZ-CEPS-----N"]
}
```
To znamená, že hárok "CZ_PT60M" bude obsahovať iba riadky, kde AreaCode je "10YCZ-CEPS-----N".

**Špeciálne prípad - prázdny hárok**:
```python
"Analýza": {}  # Prázdny hárok bez stĺpcov
```

---

## 🔧 Hlavné komponenty

### 1. Automatická inštalácia závislostí

**Funkcie**: `install_package()`, `ensure_package()`

**Čo robia**:
- Automaticky kontrolujú, či sú nainštalované potrebné Python balíčky
- Ak nie sú, automaticky ich nainštalujú pomocou `pip`
- Aktualizujú Python path a cache pre okamžité použitie

**Prečo je to dôležité**: 
Uľahčuje distribúciu programu - používateľ nemusí manuálne inštalovať závislosti.

**Ako to funguje**:
1. Skúša importovať modul
2. Ak zlyhá, zavolá `pip install`
3. Aktualizuje sys.path a site-packages
4. Skúša znova importovať

### 2. Pomocné funkcie

#### `_normalize(text: str) -> str`
- **Účel**: Normalizuje text pre porovnávanie
- **Čo robí**: 
  - Konvertuje na malé písmená
  - Odstráni extra medzery
  - Vytvorí jednotný formát
- **Prečo**: Umožňuje porovnávať názvy stĺpcov a hodnoty bez ohľadu na veľkosť písmen a medzery

#### `_build_reverse_lookup()`
- **Účel**: Vytvorí reverznú lookup tabuľku z COLUMN_MAPPING
- **Čo robí**: 
  - Pre každý štandardizovaný názov a jeho varianty vytvorí mapovanie na štandardizovaný názov
  - Umožňuje rýchle vyhľadávanie

#### `find_column()`
- **Účel**: Nájde stĺpec v DataFrame podľa zoznamu možných názvov
- **Ako funguje**: 
  - Skúša každý variant názvu
  - Vracia prvý nájdený stĺpec
  - Ak nič nenájde, vyhodí ValueError

#### `expand_allowed_values()`
- **Účel**: Rozšíri logické hodnoty z ROW_VALUE_MAPPING na všetky možné varianty
- **Ako funguje**: 
  - Prejde ROW_VALUE_MAPPING
  - Vráti zoznam všetkých možných variantov pre dané pole a logické hodnoty

#### `filter_df_for_rule()`
- **Účel**: Filtruje DataFrame podľa pravidiel z ROW_RULES
- **Ako funguje**: 
  - Pre každú podmienku v pravidle vytvorí masku
  - Kombinuje masky pomocou AND operátora
  - Vráti filtrovaný DataFrame

### 3. Výpočtové funkcie

Program obsahuje množstvo funkcií na výpočet nových stĺpcov. Všetky majú podobnú štruktúru:

#### Všeobecná štruktúra výpočtovej funkcie:

1. **Hľadanie potrebných stĺpcov** - pomocou `find_column()`
2. **Vytvorenie masiek pre podmienky** - pomocou `expand_allowed_values()` a porovnávania
3. **Kombinovanie masiek** - AND operácia pre všetky podmienky
4. **Vytvorenie výsledného Series** - pre riadky spĺňajúce podmienky kopíruje hodnoty zo zdrojového stĺpca
5. **Diagnostika a logovanie** - výpis informácií o tom, koľko riadkov spĺňa podmienky

#### Príklad funkcie: `calculate_afrr_volume()`

**Účel**: Vypočíta stĺpec `aFRR-_down_Volume(MW)`

**Podmienky**:
- TimeHorizon = 'Daily'
- ReserveType = 'Automatic Frequency Restoration Reserve (aFRR)'
- Direction = 'Down'

**Čo robí**: 
- Nájde riadky spĺňajúce všetky podmienky
- Pre tieto riadky zoberie hodnotu zo stĺpca Volume(MW)
- Pre ostatné riadky nastaví NA

**Podobné funkcie**:
- `calculate_afrr_price()` - pre ceny aFRR
- `calculate_mfrr_*()` - pre rôzne typy mFRR stĺpcov
- `calculate_afrr_average()` - pre priemerné hodnoty aFRR
- `calculate_afrr_average_down()` - pre priemerné hodnoty smerom nadol
- `calculate_mfrr_average_up()` - pre marginálne hodnoty mFRR smerom nahor

### 4. Hlavná funkcia: `convert_csv_to_excel()`

**Účel**: Orcheštrácia celého procesu konverzie

**Parametre**:
- `input_csv`: Jeden alebo viacero CSV súborov
- `output_excel`: Cesta k výstupnému Excel súboru

**Workflow**:

#### Fáza 1: Načítanie a validácia vstupov
1. Normalizácia vstupu (konverzia na zoznam súborov)
2. Validácia existencie súborov
3. Kontrola oprávnení na zápis

#### Fáza 2: Načítanie CSV súborov
1. Pre každý CSV súbor:
   - Automatická detekcia oddeľovača (`sep=None`)
   - Načítanie pomocou pandas
   - Kontrola chýb
2. Zlúčenie všetkých DataFrame-ov do jedného

#### Fáza 3: Mapovanie stĺpcov
1. Pre každý stĺpec v CSV:
   - Skúša nájsť v reverse lookup tabuľke
   - Ak nájde, premenuje na štandardizovaný názov
2. Výsledok: DataFrame so štandardizovanými názvami stĺpcov

#### Fáza 4: Vytvorenie Excel hárkov
Pre každý hárok definovaný v ROW_RULES:

1. **Filtrovanie riadkov**:
   - Použije `filter_df_for_rule()` s pravidlami pre hárok
   - Automaticky pridá filtrovanie podľa ResolutionCode (ak názov hárku obsahuje PT60M alebo PT15M)

2. **Výpočet nových stĺpcov**:
   - Volá všetky výpočtové funkcie
   - Každá funkcia vytvorí nový stĺpec na základe podmienok

3. **Špeciálne spracovanie pre CZ_PT15M**:
   - Použije iba prvé 3 stĺpce (Čas, AreaCode, ResolutionCode)
   - Pridá špeciálne vypočítané stĺpce:
     - `(aFRR)_Average_Up_Standard`
     - `(aFRR)_Average_down_Standard`
     - `(mFRR)_Marginal_Up`

4. **Zoskupovanie podľa času**:
   - Riadky s rovnakým časom sa zlúčia
   - Pre číselné stĺpce (aFRR, mFRR_Marginal_Up) sa hodnoty sčítajú
   - Pre ostatné stĺpce sa použije prvá hodnota
   - Optimalizované pomocou pandas `groupby()` s built-in funkciami

5. **Vytvorenie bezpečného názvu hárku**:
   - Obmedzenie na 31 znakov (Excel limit)
   - Odstránenie neplatných znakov: `[ ] * ? : / \`
   - Riešenie duplicít (pridanie čísla)

6. **Zápis do Excelu**:
   - Použije pandas `ExcelWriter` s openpyxl engine
   - Pre prázdne hárky vytvorí minimálny DataFrame (aby Excel súbor nebol poškodený)

#### Fáza 5: Formátovanie Excel súboru

Po uložení sa súbor znovu otvorí a aplikuje sa formátovanie:

1. **Formátovanie hlavičiek**:
   - Tmavozelené pozadie (`#538235`)
   - Čierny tučný text
   - Zarovnanie na stred s možnosťou zalomenia textu
   - Automatické rozdelenie dlhých názvov stĺpcov na dva riadky
   - Výška hlavičky: 30 bodov

2. **Rozdelenie názvov stĺpcov**:
   - Funkcia `split_column_name()` inteligentne rozdelí názvy
   - Hľadá "Volume" alebo "Price" v názve
   - Rozdelí pred nimi (napr. "aFRR+_up_Volume(MW)" → "aFRR+_up\nVolume(MW)")

3. **Formátovanie číselných stĺpcov**:
   - Všetky číselné stĺpce (okrem Čas, AreaCode, ResolutionCode) dostanú formát čísla
   - Formát: `#,##0.00` (tisícové oddeľovače, 2 desatinné miesta)
   - Konverzia stringových čísel na float

4. **Automatické nastavenie šírky stĺpcov**:
   - Pre každý stĺpec sa vypočíta maximálna dĺžka textu
   - Šírka sa nastaví s malou rezervou
   - Maximálna šírka: 60 znakov

---

## 📊 Workflow a spracovanie dát

### Úplný tok dát

```
CSV súbory
    ↓
Načítanie (pandas.read_csv)
    ↓
Zlúčenie do jedného DataFrame
    ↓
Mapovanie názvov stĺpcov (normalizácia)
    ↓
Pre každý hárok:
    ├─ Filtrovanie riadkov (ROW_RULES)
    ├─ Automatické pridanie ResolutionCode filtru
    ├─ Výpočet nových stĺpcov
    ├─ Zoskupovanie podľa času (ak je potrebné)
    └─ Zápis do Excel hárku
    ↓
Excel súbor
    ↓
Formátovanie (openpyxl)
    ├─ Hlavičky (farba, font, výška)
    ├─ Rozdelenie názvov stĺpcov
    ├─ Formátovanie čísel
    └─ Automatická šírka stĺpcov
    ↓
Finálny Excel súbor
```

### Detailný popis jednotlivých fáz

#### 1. Načítanie CSV

**Metóda**: `pandas.read_csv()` s `sep=None` a `engine="python"`

**Prečo `sep=None`**: 
Pandas automaticky deteguje oddeľovač (čiarka, bodkočiarka, tabulátor). To umožňuje spracovať CSV súbory s rôznymi formátmi.

**Spracovanie chýb**:
- Prázdne súbory sa preskočia s varovaním
- Iné chyby sa propagujú ako ValueError s detailnou správou

#### 2. Mapovanie stĺpcov

**Algoritmus**:
1. Pre každý stĺpec v CSV:
   - Normalizuje názov stĺpca (`_normalize()`)
   - Hľadá v reverse lookup tabuľke
   - Ak nájde, premenuje stĺpec
2. Výsledok: DataFrame so štandardizovanými názvami

**Prečo je to potrebné**: 
Umožňuje prácu s dátami z rôznych zdrojov, ktoré používajú rôzne názvy pre rovnaké stĺpce.

#### 3. Filtrovanie riadkov

**Pre každý hárok**:

1. **Základné filtrovanie z ROW_RULES**:
   - Každá podmienka vytvorí boolean masku
   - Všetky masky sa kombinujú pomocou AND operátora

2. **Automatické pridanie ResolutionCode**:
   - Ak názov hárku obsahuje "PT60M", automaticky sa pridá filtrovanie: ResolutionCode = PT60M
   - Ak obsahuje "PT15M", pridá sa: ResolutionCode = PT15M
   - **Prečo**: Zlepšuje flexibilitu - nemusí sa manuálne definovať v každom pravidle

**Príklad**:
```python
"CZ_PT60M": {
    "AreaCode": ["10YCZ-CEPS-----N"]
}
# Automaticky sa pridá: "ResolutionCode": ["PT60M"]
```

#### 4. Výpočet nových stĺpcov

**Každá výpočtová funkcia**:

1. Nájde potrebné stĺpce pomocou `find_column()`
2. Vytvorí masky pre každú podmienku:
   ```python
   # Príklad: TimeHorizon = 'Daily'
   allowed_values = expand_allowed_values("TimeHorizon", ["Daily"])
   # Výsledok: ["daily"] (normalizované)
   mask = df[timehorizon_col].astype(str).map(_normalize).isin(allowed_values)
   ```
3. Kombinuje masky: `combined_mask = mask1 & mask2 & mask3`
4. Vytvorí výsledný Series:
   ```python
   result = pd.Series(pd.NA, index=df.index)
   result.loc[combined_mask] = df.loc[combined_mask, source_column]
   ```

**Prečo pd.NA namiesto None**: 
Pandas NA je lepšie pre prácu s dátami - zachováva typy stĺpcov a lepšie sa spracúva v Exceli.

#### 5. Zoskupovanie podľa času

**Účel**: Riadky s rovnakým časom sa zlúčia do jedného riadku.

**Ako funguje**:
1. Identifikuje stĺpce, ktoré sa majú agregovať súčtom:
   - aFRR stĺpce
   - (mFRR)_Marginal_Up
2. Použije pandas `groupby("Čas")`:
   ```python
   agg_dict = {
       'numeric_column': 'sum',  # Pre číselné stĺpce
       'other_column': 'first'   # Pre ostatné stĺpce
   }
   grouped = df.groupby("Čas", as_index=False).agg(agg_dict)
   ```

**Optimalizácia**: 
Používa pandas built-in funkcie (`'sum'`, `'first'`) namiesto custom funkcií, čo je výrazne rýchlejšie.

**Prečo je to potrebné**: 
V CSV môžu byť viaceré riadky pre rovnaký čas (rôzne produkty, smer atď.). V Exceli chceme mať jeden riadok pre každý čas s agregovanými hodnotami.

#### 6. Špeciálne spracovanie pre CZ_PT15M

**Čo sa deje**:
1. Normálne sa vypočítajú všetky stĺpce
2. Potom sa vyberú iba:
   - Prvé 3 stĺpce (Čas, AreaCode, ResolutionCode)
   - Špeciálne vypočítané stĺpce:
     - `(aFRR)_Average_Up_Standard`
     - `(aFRR)_Average_down_Standard`
     - `(mFRR)_Marginal_Up`

**Prečo**: 
Tento hárok má špeciálnu štruktúru - obsahuje iba základné informácie a špecifické agregované stĺpce.

---

## 🎨 Formátovanie výstupu

### Formátovanie hlavičiek

**Vizuálne vlastnosti**:
- **Pozadie**: Tmavozelená (`#538235`) - profesionálny vzhľad
- **Text**: Čierny tučný (`Font(bold=True, color="000000")`)
- **Zarovnanie**: Na stred, vertikálne aj horizontálne
- **Zalomenie textu**: Povolené (`wrap_text=True`)
- **Výška riadku**: 30 bodov

**Rozdelenie názvov stĺpcov**:

Funkcia `split_column_name()` inteligentne rozdelí dlhé názvy:

1. Hľadá "Volume" alebo "Price" v názve
2. Ak nájde, rozdelí pred nimi:
   - `"aFRR+_up_Volume(MW)"` → `"aFRR+_up\nVolume(MW)"`
3. Ak nenájde, rozdelí na poslednom podčiarkovníku:
   - `"mFRR+_Up_Price(MW/ISP)_Specific"` → `"mFRR+_Up_Price(MW/ISP)\nSpecific"`

**Prečo**: 
Dlhé názvy stĺpcov sú menej čitateľné v jednom riadku. Rozdelenie na dva riadky zlepšuje čitateľnosť.

### Formátovanie čísel

**Formát**: `#,##0.00`

**Čo to znamená**:
- `#,##0` - tisícové oddeľovače, celé čísla
- `.00` - 2 desatinné miesta

**Ktoré stĺpce**: 
Všetky číselné stĺpce okrem:
- `Čas`
- `AreaCode`
- `ResolutionCode`

**Ako sa identifikuje číselný stĺpec**:
1. Názov stĺpca nie je v excluded zozname
2. Obsahuje číselné hodnoty (int, float alebo string reprezentujúci číslo)

**Konverzia stringových čísel**:
- Stringové hodnoty, ktoré reprezentujú čísla, sa konvertujú na float
- Potom sa aplikuje formát čísla

### Automatické nastavenie šírky stĺpcov

**Algoritmus**:
1. Pre každý stĺpec:
   - Prejde všetky bunky (vrátane hlavičky)
   - Nájde maximálnu dĺžku textu
2. Nastaví šírku: `min(max_length + 2, 60)`
   - `+ 2` = rezerva pre pohodlné čítanie
   - `max 60` = obmedzenie, aby sa stĺpce nestali príliš širokými

---

## 💻 Použitie programu

### Spustenie programu

Program podporuje dva režimy:

#### 1. GUI režim (grafické rozhranie)

**Spustenie**:
```bash
python Main.py
```
alebo bez argumentov

**Funkcie**:
- Výber jedného alebo viacerých CSV súborov
- Výber výstupného Excel súboru (predvolene: `Predaj_energie_Výstup.xlsx`)
- Spustenie konverzie jedným kliknutím
- Zobrazenie chybových správ v dialógu

**Kedy použiť**: 
Pre bežných používateľov, ktorí preferujú grafické rozhranie.

#### 2. CLI režim (príkazový riadok)

**Spustenie**:
```bash
python Main.py input.csv output.xlsx
```

alebo viacero vstupných súborov:
```bash
python Main.py file1.csv file2.csv file3.csv output.xlsx
```

**Výhody**:
- Automatizácia (môže sa použiť v skriptoch)
- Batch spracovanie
- Logovanie do konzoly

**Kedy použiť**: 
Pre pokročilých používateľov a automatizáciu.

### Príklad použitia

1. **Príprava dát**:
   - Máte CSV súbory s dátami o energii
   - Môžu mať rôzne názvy stĺpcov
   - Môžu obsahovať dáta z rôznych časových období

2. **Spustenie programu**:
   - Vyberte CSV súbory (GUI) alebo zadajte cesty (CLI)
   - Zadajte výstupný Excel súbor
   - Spustite konverziu

3. **Výsledok**:
   - Excel súbor s viacerými hárkami
   - Každý hárok obsahuje filtrované dáta podľa pravidiel
   - Formátované hlavičky a čísla
   - Automaticky vypočítané stĺpce

---

## 🔬 Technické detaily

### Spracovanie chýb

Program má robustné spracovanie chýb:

1. **Chyby pri načítaní CSV**:
   - Prázdne súbory sa preskočia s varovaním
   - Iné chyby sa propagujú s detailnou správou

2. **Chyby pri mapovaní stĺpcov**:
   - Ak stĺpec nie je namapovaný, zostáva s pôvodným názvom
   - Výpočtové funkcie vyhodia ValueError, ak potrebný stĺpec chýba

3. **Chyby pri zápise do Excelu**:
   - Kontrola, či súbor nie je otvorený (PermissionError)
   - Validácia vytvoreného súboru
   - Kontrola veľkosti súboru (aby nebol prázdny)

4. **Chyby pri formátovaní**:
   - Formátovanie je v try-except bloku
   - Ak zlyhá, vypíše varovanie, ale súbor zostane použiteľný

### Optimalizácia výkonu

1. **Zoskupovanie riadkov**:
   - Používa pandas built-in funkcie namiesto custom funkcií
   - `sort=False` v groupby pre rýchlejšie spracovanie

2. **Efektívne maskovanie**:
   - Vektorizované operácie pandas
   - Minimalizácia iterácií cez riadky

3. **Načítanie CSV**:
   - Automatická detekcia oddeľovača (rýchlejšia ako manuálne nastavenie)
   - Batch spracovanie (všetky súbory naraz)

### Obmedzenia a poznámky

1. **Excel obmedzenia**:
   - Maximálna dĺžka názvu hárku: 31 znakov
   - Neplatné znaky v názvoch hárkov: `[ ] * ? : / \`
   - Program automaticky rieši tieto obmedzenia

2. **Pamäťové obmedzenia**:
   - Všetky CSV súbory sa načítajú do pamäti naraz
   - Pre veľmi veľké súbory (>1GB) môže byť problém

3. **Dátové typy**:
   - Program sa snaží zachovať pôvodné dátové typy
   - Čísla môžu byť stringy alebo čísla
   - Pri formátovaní sa konvertujú stringové čísla na float

### Rozšíriteľnosť

Program je navrhnutý tak, aby bol ľahko rozšíriteľný:

1. **Pridanie nových stĺpcov**:
   - Pridať do `COLUMN_MAPPING`
   - Pridať do `OUTPUT_COLUMNS`

2. **Pridanie nových výpočtových stĺpcov**:
   - Vytvoriť novú funkciu podľa existujúceho vzoru
   - Volať ju v `convert_csv_to_excel()`

3. **Pridanie nových hárkov**:
   - Pridať pravidlá do `ROW_RULES`
   - Automaticky sa vytvorí nový hárok

4. **Pridanie nových filtrov**:
   - Pridať do `FIELD_COLUMN_CANDIDATES`
   - Pridať hodnoty do `ROW_VALUE_MAPPING`

---

## 📝 Zhrnutie

Program je **komplexný nástroj na transformáciu dát o energii** z CSV formátu do štrukturovaného Excel súboru. Používa pokročilé mapovanie, filtrovanie a výpočty na vytvorenie presne formátovaného výstupu. Jeho hlavné prednosti sú:

- **Flexibilita**: Funguje s rôznymi formátmi CSV súborov
- **Automatizácia**: Minimalizuje manuálnu prácu
- **Robustnosť**: Má dobré spracovanie chýb
- **Rozšíriteľnosť**: Ľahko sa pridávajú nové funkcie
- **Použiteľnosť**: Podporuje GUI aj CLI režim

Program je vhodný pre pravidelnú prácu s dátami o energii, kde je potrebné:
- Spracovať viacero CSV súborov naraz
- Vytvoriť štandardizovaný výstup
- Automaticky vypočítať agregované hodnoty
- Vytvoriť profesionálne formátovaný Excel súbor

---

*Dokumentácia vytvorená: 2025-12-15*
*Verzia programu: V_01*

